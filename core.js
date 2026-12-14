"use strict";

/* =========================================================
   core.js — 纯计算 / 解析内核（classic script，非 ES module）
   ---------------------------------------------------------
   这里只放不依赖 DOM、Plotly、XLSX，也不读写 app.js 全局可变
   状态（columns / dataRows / 设置项）的函数，便于在 Node 中直
   接测试。浏览器端由 index.html 在 app.js 之前加载，函数仍为
   全局声明，app.js 的调用方式不变。
   ========================================================= */

/* =========================================================
   基础数值工具
========================================================= */

function clampNumber(v, min, max) {
    return Math.max(min, Math.min(max, v));
}

function finiteNumbers(arr) {
    if (!Array.isArray(arr)) return [];

    return arr
        .flat(Infinity)
        .map(v => Number(v))
        .filter(v => Number.isFinite(v));
}

function uniqueSortedNumbers(values) {
    return Array.from(new Set(values))
        .filter(v => Number.isFinite(v))
        .sort((a, b) => a - b);
}

function roundToPrecision(value, precision = 12) {
    return Number(Number(value).toPrecision(precision));
}

function niceStep(rawStep) {
    if (!Number.isFinite(rawStep) || rawStep <= 0) return 1;

    const exponent = Math.floor(Math.log10(rawStep));
    const base = Math.pow(10, exponent);
    const fraction = rawStep / base;

    let niceFraction;

    if (fraction <= 1) {
        niceFraction = 1;
    } else if (fraction <= 2) {
        niceFraction = 2;
    } else if (fraction <= 2.5) {
        niceFraction = 2.5;
    } else if (fraction <= 5) {
        niceFraction = 5;
    } else {
        niceFraction = 10;
    }

    return niceFraction * base;
}

function buildNiceTicks(values, targetCount = 6) {
    const nums = finiteNumbers(values);
    if (!nums.length) return null;

    const unique = uniqueSortedNumbers(nums);

    /*
       如果真实数据点数量不多，直接用真实数据点作为刻度。
       例如 X = 1.6, 1.7, 1.8, 1.9...
       这样最有数字意义。
    */
    if (unique.length >= 2 && unique.length <= 12) {
        return {
            tickmode: "array",
            tickvals: unique,
            ticktext: unique.map(v => String(roundToPrecision(v, 8)))
        };
    }

    const min = Math.min(...nums);
    const max = Math.max(...nums);

    if (min === max) {
        return {
            tickmode: "array",
            tickvals: [min],
            ticktext: [String(roundToPrecision(min, 8))]
        };
    }

    const span = max - min;
    const step = niceStep(span / Math.max(targetCount - 1, 1));

    const start = Math.ceil(min / step) * step;
    const end = Math.floor(max / step) * step;

    const ticks = [];

    for (let v = start; v <= end + step * 0.5; v += step) {
        ticks.push(roundToPrecision(v, 10));
    }

    /*
       确保最小值和最大值附近不会完全没有刻度
    */
    if (!ticks.length) {
        ticks.push(roundToPrecision(min, 10));
        ticks.push(roundToPrecision(max, 10));
    }

    return {
        tickmode: "array",
        tickvals: ticks,
        ticktext: ticks.map(v => String(roundToPrecision(v, 8)))
    };
}


/* =========================================================
   数据解析（纯函数：只接收参数，返回 { columns, rows }）
========================================================= */

/*
    表头去重：重复的列名从第二个起命名为 "原名 (2)"、"原名 (3)"。
*/
function dedupeColumnNames(names) {
    const seen = new Map();

    return names.map(raw => {
        const name = String(raw || "").trim() || "列";
        const count = (seen.get(name) || 0) + 1;
        seen.set(name, count);

        return count === 1 ? name : `${name} (${count})`;
    });
}

/*
    短行补齐：不足 width 列时用空串补齐后保留（不再整行丢弃）。
    数据统一以字符串存储，预览表展示原文。
*/
function normalizeRowWidth(row, width) {
    const out = row.slice(0, width);

    while (out.length < width) {
        out.push("");
    }

    return out;
}

/*
    带引号感知的行拆分（状态机）：
    - "a,b" 引号内的分隔符不拆分
    - "" 两个连续引号转义为一个 "
    仅用于逗号 / 分号分隔；tab 和空白分隔保持原生 split。
*/
function splitQuotedLine(line, delimiter) {
    const out = [];
    let cur = "";
    let inQuotes = false;

    for (let i = 0; i < line.length; i++) {
        const ch = line[i];

        if (inQuotes) {
            if (ch === '"') {
                if (line[i + 1] === '"') {
                    cur += '"';
                    i++;
                } else {
                    inQuotes = false;
                }
            } else {
                cur += ch;
            }
        } else if (ch === '"' && cur === "") {
            inQuotes = true;
        } else if (ch === delimiter) {
            out.push(cur.trim());
            cur = "";
        } else {
            cur += ch;
        }
    }

    out.push(cur.trim());
    return out;
}

/*
    文本 → 表：沿用原有分隔符探测、表头判定、去重与短行补齐逻辑。
    错误消息与原先 parseTextData 完全一致。
*/
function parseDelimitedText(text) {
    const lines = String(text ?? "")
        .replace(/\r/g, "")
        .split("\n")
        .map(line => line.trim())
        .filter(Boolean);

    if (lines.length < 2) {
        throw new Error("数据行数不足。");
    }

    const first = lines[0];

    let delimiter = ",";
    if (first.includes("\t")) delimiter = "\t";
    else if (first.includes(";")) delimiter = ";";
    else if (first.includes(",")) delimiter = ",";
    else delimiter = /\s+/;

    const splitLine = line => {
        if (delimiter instanceof RegExp) {
            return line.split(delimiter).map(v => v.trim());
        }
        if (delimiter === "," || delimiter === ";") {
            return splitQuotedLine(line, delimiter);
        }
        return line.split(delimiter).map(v => v.trim());
    };

    let raw = lines.map(splitLine);

    const firstRow = raw[0];
    const firstRowNumbers = firstRow.map(v => Number(v));
    const hasHeader = firstRowNumbers.some(v => !Number.isFinite(v));

    let columns;
    let rows;

    if (hasHeader) {
        columns = dedupeColumnNames(firstRow.map((v, i) => v || `列 ${i + 1}`));
        rows = raw.slice(1);
    } else {
        columns = firstRow.map((_, i) => `列 ${i + 1}`);
        rows = raw;
    }

    const width = columns.length;

    rows = rows.map(row => normalizeRowWidth(row, width));

    if (rows.length === 0) {
        throw new Error("没有有效数据。");
    }

    return { columns, rows };
}

/*
    Excel 二维数组 → 表：表头判定、去重、短行补齐。
    行数校验（"Excel 数据行数不足。"）留在 app.js 的读取流程里。
*/
function parseSheetRows(rawRows) {
    const rows = Array.isArray(rawRows) ? rawRows : [];

    if (!rows.length) {
        return { columns: [], rows: [] };
    }

    const firstRow = rows[0].map(v => String(v).trim());
    const firstRowNumbers = firstRow.map(v => Number(v));
    const hasHeader = firstRowNumbers.some(v => !Number.isFinite(v));

    let columns;
    let dataRows;

    if (hasHeader) {
        columns = dedupeColumnNames(firstRow.map((v, i) => v || `列 ${i + 1}`));
        dataRows = rows.slice(1);
    } else {
        columns = firstRow.map((_, i) => `列 ${i + 1}`);
        dataRows = rows;
    }

    const width = columns.length;

    dataRows = dataRows.map(row => normalizeRowWidth(row, width));

    return { columns, rows: dataRows };
}


/* =========================================================
   多项式拟合
========================================================= */

function polynomialFit(x, y, degree) {
    /*
       高阶 Vandermonde 正规方程严重病态，
       先对 x 做中心化 / 缩放：u = (x - mu) / sigma，
       在 u 空间解正规方程，再把系数变换回原 x 空间。
    */
    const n = x.length;
    const mu = x.reduce((s, v) => s + v, 0) / n;
    const sigma = Math.max(...x.map(v => Math.abs(v - mu))) || 1;

    const u = x.map(v => (v - mu) / sigma);
    const unitCoeffs = solveNormalEquations(u, y, degree);

    /* 基变换：Σ c_j ((x - mu) / sigma)^j 展开回 Σ a_k x^k */
    return convertScaledPolyCoeffs(unitCoeffs, mu, sigma);
}

/* 在 u 空间组装并求解正规方程 */
function solveNormalEquations(u, y, degree) {
    const n = degree + 1;

    const A = Array.from({ length: n }, () => Array(n).fill(0));
    const B = Array(n).fill(0);

    for (let row = 0; row < n; row++) {
        for (let col = 0; col < n; col++) {
            A[row][col] = u.reduce((sum, ui) => sum + Math.pow(ui, row + col), 0);
        }

        B[row] = u.reduce((sum, ui, i) => sum + y[i] * Math.pow(ui, row), 0);
    }

    return solveLinearSystem(A, B);
}

/*
    多项式基变换（数组乘法逐项展开）：
    把 Σ c_j ((x - mu) / sigma)^j 展开成 Σ a_k x^k。
    (x - mu)^j = Σ binom(j, k) · x^k · (-mu)^(j - k)，
    再除以 sigma^j 后按 c_j 累加。
*/
function convertScaledPolyCoeffs(coeffs, mu, sigma) {
    const result = Array(coeffs.length).fill(0);

    coeffs.forEach((c, j) => {
        for (let k = 0; k <= j; k++) {
            result[k] += c * binomial(j, k) *
                Math.pow(-mu, j - k) / Math.pow(sigma, j);
        }
    });

    return result;
}

function binomial(n, k) {
    let r = 1;

    for (let i = 0; i < k; i++) {
        r = r * (n - i) / (i + 1);
    }

    return r;
}

function solveLinearSystem(A, B) {
    const n = B.length;

    for (let i = 0; i < n; i++) {
        let maxRow = i;

        for (let k = i + 1; k < n; k++) {
            if (Math.abs(A[k][i]) > Math.abs(A[maxRow][i])) {
                maxRow = k;
            }
        }

        [A[i], A[maxRow]] = [A[maxRow], A[i]];
        [B[i], B[maxRow]] = [B[maxRow], B[i]];

        const pivot = A[i][i];

        /* 主元过小 → 矩阵奇异（数据点不足或列近似重复），不再返回垃圾系数 */
        if (Math.abs(pivot) < 1e-12) {
            throw new Error("矩阵奇异，拟合失败，请降低多项式阶数");
        }

        for (let j = i; j < n; j++) {
            A[i][j] /= pivot;
        }

        B[i] /= pivot;

        for (let k = 0; k < n; k++) {
            if (k === i) continue;

            const factor = A[k][i];

            for (let j = i; j < n; j++) {
                A[k][j] -= factor * A[i][j];
            }

            B[k] -= factor * B[i];
        }
    }

    return B;
}

function evalPolynomial(coeffs, x) {
    return coeffs.reduce((sum, c, i) => sum + c * Math.pow(x, i), 0);
}

/* 拟合优度 R² */
function computeR2(x, y, coeffs) {
    const n = x.length;
    if (!n) return NaN;

    const meanY = y.reduce((s, v) => s + v, 0) / n;

    let ssRes = 0;
    let ssTot = 0;

    for (let i = 0; i < n; i++) {
        const pred = evalPolynomial(coeffs, x[i]);
        ssRes += Math.pow(y[i] - pred, 2);
        ssTot += Math.pow(y[i] - meanY, 2);
    }

    /* y 恒定：拟合曲线完全贴合时 R² = 1，否则无解释力可言 */
    if (ssTot === 0) return ssRes === 0 ? 1 : 0;
    return 1 - ssRes / ssTot;
}

function formatFitCoefficient(value) {
    const v = Number(value);
    if (!Number.isFinite(v)) return "0";

    const abs = Math.abs(v);

    if (abs !== 0 && (abs < 1e-3 || abs >= 1e5)) {
        const exp = Math.floor(Math.log10(abs));
        const mant = v / Math.pow(10, exp);
        return `${Number(mant.toPrecision(4))}×10<sup>${exp}</sup>`;
    }

    return String(Number(v.toPrecision(5)));
}

function formatPolynomialEquation(coeffs) {
    const parts = [];

    coeffs.forEach((c, power) => {
        if (power > 0 && Math.abs(c) === 0) return;

        let term = formatFitCoefficient(Math.abs(c));

        if (power === 1) term += "x";
        else if (power > 1) term += `x<sup>${power}</sup>`;

        if (parts.length === 0) {
            parts.push((c < 0 ? "−" : "") + term);
        } else {
            parts.push((c < 0 ? " − " : " + ") + term);
        }
    });

    return "y = " + (parts.join("") || "0");
}


/* =========================================================
   非线性拟合：Nelder-Mead 单纯形 + 若干常用模型
========================================================= */

function nelderMead(cost, x0, maxIter) {
    const n = x0.length;
    const alpha = 1, gamma = 2, rho = 0.5, sigma = 0.5;

    let simplex = [x0.slice()];
    for (let i = 0; i < n; i++) {
        const v = x0.slice();
        v[i] = v[i] === 0 ? 0.05 : v[i] * 1.05;
        simplex.push(v);
    }

    let vals = simplex.map(cost);
    let iter = 0;
    const limit = maxIter || 900;

    while (iter++ < limit) {
        const order = vals.map((_, i) => i).sort((a, b) => vals[a] - vals[b]);
        simplex = order.map(i => simplex[i]);
        vals = order.map(i => vals[i]);

        if (!Number.isFinite(vals[0])) break;
        if (Math.abs(vals[n] - vals[0]) < 1e-12 * (Math.abs(vals[0]) + 1e-12)) break;

        const centroid = new Array(n).fill(0);
        for (let i = 0; i < n; i++) {
            for (let j = 0; j < n; j++) centroid[j] += simplex[i][j] / n;
        }

        const reflect = centroid.map((c, j) => c + alpha * (c - simplex[n][j]));
        const fr = cost(reflect);

        if (fr < vals[0]) {
            const expand = centroid.map((c, j) => c + gamma * (c - simplex[n][j]));
            const fe = cost(expand);
            if (fe < fr) { simplex[n] = expand; vals[n] = fe; }
            else { simplex[n] = reflect; vals[n] = fr; }
        } else if (fr < vals[n - 1]) {
            simplex[n] = reflect;
            vals[n] = fr;
        } else {
            const contract = centroid.map((c, j) => c + rho * (simplex[n][j] - c));
            const fc = cost(contract);

            if (fc < vals[n]) {
                simplex[n] = contract;
                vals[n] = fc;
            } else {
                for (let i = 1; i <= n; i++) {
                    simplex[i] = simplex[i].map((v, j) => simplex[0][j] + sigma * (v - simplex[0][j]));
                    vals[i] = cost(simplex[i]);
                }
            }
        }
    }

    const best = vals.map((_, i) => i).sort((a, b) => vals[a] - vals[b])[0];
    return simplex[best];
}

/* 各模型的：预测函数、初值猜测、方程文本 */
const FIT_MODELS = {
    exp: {
        predict: (p, x) => p[0] * Math.exp(p[1] * x) + p[2],
        init: (x, y) => {
            const minY = Math.min(...y);
            const maxY = Math.max(...y);
            const span = (Math.max(...x) - Math.min(...x)) || 1;
            return [maxY - minY || 1, -1 / span, minY];
        },
        equation: p =>
            `y = ${num(p[0])}·exp(${num(p[1])}·x)${p[2] >= 0 ? " + " : " − "}${num(Math.abs(p[2]))}`
    },

    log: {
        predict: (p, x) => p[0] * Math.log(x) + p[1],
        init: (x, y) => {
            const xs = x.filter(v => v > 0);
            const span = (Math.max(...xs) - Math.min(...xs)) || 1;
            const yspan = (Math.max(...y) - Math.min(...y)) || 1;
            return [yspan / span, Math.min(...y)];
        },
        equation: p => `y = ${num(p[0])}·ln(x)${p[1] >= 0 ? " + " : " − "}${num(Math.abs(p[1]))}`
    },

    power: {
        predict: (p, x) => p[0] * Math.pow(x, p[1]),
        init: (x, y) => {
            const maxY = Math.max(...y);
            return [maxY || 1, 1];
        },
        equation: p => `y = ${num(p[0])}·x<sup>${num(p[1])}</sup>`
    },

    gauss: {
        predict: (p, x) => p[0] * Math.exp(-Math.pow(x - p[1], 2) / (2 * p[2] * p[2])) + p[3],
        init: (x, y) => {
            let imax = 0;
            for (let i = 1; i < y.length; i++) if (y[i] > y[imax]) imax = i;
            const span = (Math.max(...x) - Math.min(...x)) || 1;
            return [y[imax] - Math.min(...y) || 1, x[imax], span / 6 || 1, Math.min(...y)];
        },
        equation: p =>
            `y = ${num(p[0])}·exp(−(x−${num(p[1])})²/(2·${num(p[2])}²))${p[3] >= 0 ? " + " : " − "}${num(Math.abs(p[3]))}`
    },

    lorentz: {
        predict: (p, x) => p[0] / (1 + Math.pow((x - p[1]) / p[2], 2)) + p[3],
        init: (x, y) => {
            let imax = 0;
            for (let i = 1; i < y.length; i++) if (y[i] > y[imax]) imax = i;
            const span = (Math.max(...x) - Math.min(...x)) || 1;
            return [y[imax] - Math.min(...y) || 1, x[imax], span / 6 || 1, Math.min(...y)];
        },
        equation: p =>
            `y = ${num(p[0])}/(1+((x−${num(p[1])})/${num(p[2])})²)${p[3] >= 0 ? " + " : " − "}${num(Math.abs(p[3]))}`
    }
};

/* 数字格式化（保留有效位，避免一堆小数） */
function num(v, digits = 4) {
    const n = Number(v);
    if (!Number.isFinite(n)) return "—";

    const abs = Math.abs(n);
    if (abs !== 0 && (abs < 1e-3 || abs >= 1e5)) {
        const e = Math.floor(Math.log10(abs));
        return `${Number((n / Math.pow(10, e)).toPrecision(4))}×10<sup>${e}</sup>`;
    }
    return String(Number(n.toPrecision(digits)));
}

/* 用给定模型拟合，返回 {params, r2, equation, predict} */
function fitNonlinear(x, y, modelKey) {
    const model = FIT_MODELS[modelKey];
    if (!model || x.length < 3) return null;

    if (modelKey === "log" || modelKey === "power") {
        /* 需要 x > 0 */
        const keep = [];
        const xs = [];
        const ys = [];
        for (let i = 0; i < x.length; i++) {
            if (x[i] > 0) { xs.push(x[i]); ys.push(y[i]); keep.push(i); }
        }
        if (xs.length < 3) return null;
        x = xs;
        y = ys;
    }

    const cost = p => {
        let s = 0;
        for (let i = 0; i < x.length; i++) {
            const d = y[i] - model.predict(p, x[i]);
            if (!Number.isFinite(d)) return Infinity;
            s += d * d;
        }
        return s;
    };

    const params = nelderMead(cost, model.init(x, y));

    if (!params || params.some(v => !Number.isFinite(v))) return null;

    let ssRes = 0;
    let ssTot = 0;
    const meanY = y.reduce((s, v) => s + v, 0) / y.length;

    for (let i = 0; i < x.length; i++) {
        const pred = model.predict(params, x[i]);
        ssRes += Math.pow(y[i] - pred, 2);
        ssTot += Math.pow(y[i] - meanY, 2);
    }

    return {
        params,
        r2: ssTot === 0 ? 1 : 1 - ssRes / ssTot,
        equation: model.equation(params),
        predict: v => model.predict(params, v),
        x,
        y
    };
}


/* =========================================================
   统计 / 聚类
========================================================= */

/* 按 X 分组求 mean / std（用于误差带）
   X 键可以是数值也可以是分类字符串；数值键排序，分类键保持出现顺序 */
function groupStatsByX(x, y) {
    const map = new Map();

    for (let i = 0; i < x.length; i++) {
        if (!map.has(x[i])) map.set(x[i], []);
        map.get(x[i]).push(y[i]);
    }

    const xs = [...map.keys()];

    if (xs.every(k => typeof k === "number")) {
        xs.sort((a, b) => a - b);
    }
    const mean = [];
    const sd = [];

    xs.forEach(k => {
        const arr = map.get(k);
        const m = arr.reduce((s, v) => s + v, 0) / arr.length;
        const v = arr.length > 1
            ? Math.sqrt(arr.reduce((s, q) => s + (q - m) * (q - m), 0) / (arr.length - 1))
            : 0;

        mean.push(m);
        sd.push(v);
    });

    return { xs, mean, sd };
}

function euclideanDistance(a, b) {
    let s = 0;
    for (let i = 0; i < a.length; i++) {
        const d = a[i] - b[i];
        s += d * d;
    }
    return Math.sqrt(s);
}

function clusterDistance(A, B, vectors, linkage) {
    if (linkage === "single") {
        let best = Infinity;
        A.members.forEach(i => B.members.forEach(j => {
            const d = euclideanDistance(vectors[i], vectors[j]);
            if (d < best) best = d;
        }));
        return best;
    }

    if (linkage === "complete") {
        let worst = -Infinity;
        A.members.forEach(i => B.members.forEach(j => {
            const d = euclideanDistance(vectors[i], vectors[j]);
            if (d > worst) worst = d;
        }));
        return worst;
    }

    let sum = 0;
    let count = 0;

    A.members.forEach(i => B.members.forEach(j => {
        sum += euclideanDistance(vectors[i], vectors[j]);
        count++;
    }));

    return count ? sum / count : 0;
}

/* 返回叶子顺序与树状图线段（高度已归一化到 0..1） */
function buildDendrogram(vectors, linkage) {
    const n = vectors.length;

    if (n < 2) return { order: vectors.map((_, i) => i), segs: [] };

    const active = vectors.map((v, i) => ({
        members: [i],
        leaf: i,
        left: null,
        right: null,
        height: 0
    }));

    let guard = 0;

    while (active.length > 1 && guard++ < 5000) {
        let bi = 0;
        let bj = 1;
        let best = Infinity;

        for (let i = 0; i < active.length; i++) {
            for (let j = i + 1; j < active.length; j++) {
                const d = clusterDistance(active[i], active[j], vectors, linkage);
                if (d < best) { best = d; bi = i; bj = j; }
            }
        }

        const a = active[bi];
        const b = active[bj];

        const node = {
            members: a.members.concat(b.members),
            leaf: null,
            left: a,
            right: b,
            height: best
        };

        active.splice(bj, 1);
        active.splice(bi, 1);
        active.push(node);
    }

    const root = active[0];

    if (!root || root.leaf !== null || !root.left) {
        return { order: vectors.map((_, i) => i), segs: [] };
    }

    const order = [];

    (function walk(node) {
        if (node.leaf !== null) { order.push(node.leaf); return; }
        walk(node.left);
        walk(node.right);
    })(root);

    const leafPos = new Map();
    order.forEach((leaf, k) => leafPos.set(leaf, k));

    const maxH = root.height || 1;
    const segs = [];

    (function assign(node) {
        if (node.leaf !== null) {
            node.x = leafPos.get(node.leaf);
            return;
        }

        assign(node.left);
        assign(node.right);

        node.x = (node.left.x + node.right.x) / 2;

        const h = node.height / maxH;
        const hl = node.left.height / maxH;
        const hr = node.right.height / maxH;

        segs.push([node.left.x, hl, node.left.x, h]);
        segs.push([node.right.x, hr, node.right.x, h]);
        segs.push([node.left.x, h, node.right.x, h]);
    })(root);

    return { order, segs };
}

function zScoreColumns(rows) {
    const cols = rows[0] ? rows[0].length : 0;

    for (let c = 0; c < cols; c++) {
        let mean = 0;
        for (let r = 0; r < rows.length; r++) mean += rows[r][c];
        mean /= rows.length || 1;

        let sd = 0;
        for (let r = 0; r < rows.length; r++) sd += (rows[r][c] - mean) ** 2;
        sd = Math.sqrt(sd / Math.max(1, rows.length - 1)) || 1;

        for (let r = 0; r < rows.length; r++) rows[r][c] = (rows[r][c] - mean) / sd;
    }

    return rows;
}

function zScoreRows(rows) {
    return rows.map(row => {
        let mean = 0;
        for (const v of row) mean += v;
        mean /= row.length || 1;

        let sd = 0;
        for (const v of row) sd += (v - mean) ** 2;
        sd = Math.sqrt(sd / Math.max(1, row.length - 1)) || 1;

        return row.map(v => (v - mean) / sd);
    });
}


/* =========================================================
   曲面网格插值
========================================================= */

/* 双线性升采样：把稀疏矩阵加密到 nx × ny */
function bilinearResample(ux, uy, zRows, nx, ny) {
    const minX = ux[0], maxX = ux[ux.length - 1];
    const minY = uy[0], maxY = uy[uy.length - 1];

    const gx = [];
    const gy = [];

    for (let i = 0; i < nx; i++) {
        gx.push(nx === 1 ? minX : minX + (maxX - minX) * i / (nx - 1));
    }
    for (let j = 0; j < ny; j++) {
        gy.push(ny === 1 ? minY : minY + (maxY - minY) * j / (ny - 1));
    }

    /* 数值 -> 浮点下标 */
    const fracIndex = (arr, v) => {
        if (arr.length === 1) return 0;
        const t = (v - arr[0]) / (arr[arr.length - 1] - arr[0]);
        return Math.max(0, Math.min(arr.length - 1, t * (arr.length - 1)));
    };

    const zGrid = [];

    for (let j = 0; j < ny; j++) {
        const row = [];
        const fy = fracIndex(uy, gy[j]);
        const y0 = Math.floor(fy);
        const y1 = Math.min(uy.length - 1, y0 + 1);
        const ty = fy - y0;

        for (let i = 0; i < nx; i++) {
            const fx = fracIndex(ux, gx[i]);
            const x0 = Math.floor(fx);
            const x1 = Math.min(ux.length - 1, x0 + 1);
            const tx = fx - x0;

            const z00 = Number(zRows[y0][x0]);
            const z01 = Number(zRows[y0][x1]);
            const z10 = Number(zRows[y1][x0]);
            const z11 = Number(zRows[y1][x1]);

            const top = z00 * (1 - tx) + z01 * tx;
            const bottom = z10 * (1 - tx) + z11 * tx;

            row.push(top * (1 - ty) + bottom * ty);
        }

        zGrid.push(row);
    }

    return { xGrid: gx, yGrid: gy, zGrid };
}

/* 反距离加权插值：把散乱点铺成平滑网格 */
function idwResample(points, nx, ny, power) {
    let minX = Infinity, maxX = -Infinity;
    let minY = Infinity, maxY = -Infinity;

    points.forEach(p => {
        if (p.x < minX) minX = p.x;
        if (p.x > maxX) maxX = p.x;
        if (p.y < minY) minY = p.y;
        if (p.y > maxY) maxY = p.y;
    });

    /*
       控制计算量：点数过多时按等间隔抽稀，
       而不是退回最近邻（那样会出现阶梯块）。
    */
    const budget = Math.max(200, Math.floor(8000000 / (nx * ny)));
    let pts = points;

    if (points.length > budget) {
        const stride = Math.ceil(points.length / budget);
        pts = points.filter((_, i) => i % stride === 0);
    }

    const gx = [];
    const gy = [];

    for (let i = 0; i < nx; i++) {
        gx.push(nx === 1 ? minX : minX + (maxX - minX) * i / (nx - 1));
    }
    for (let j = 0; j < ny; j++) {
        gy.push(ny === 1 ? minY : minY + (maxY - minY) * j / (ny - 1));
    }

    const zGrid = [];

    for (let j = 0; j < ny; j++) {
        const row = [];

        for (let i = 0; i < nx; i++) {
            const px = gx[i];
            const py = gy[j];

            let wsum = 0;
            let zsum = 0;
            let bestD = Infinity;
            let bestZ = 0;
            let exact = null;

            for (let k = 0; k < pts.length; k++) {
                const p = pts[k];
                const dx = p.x - px;
                const dy = p.y - py;
                const d2 = dx * dx + dy * dy;

                if (d2 < bestD) {
                    bestD = d2;
                    bestZ = p.z;
                }

                /* 正好落在采样点上 */
                if (d2 < 1e-12) {
                    exact = p.z;
                    break;
                }

                const w = 1 / Math.pow(d2, power / 2);
                wsum += w;
                zsum += w * p.z;
            }

            if (exact !== null) row.push(exact);
            else row.push(wsum > 0 ? zsum / wsum : bestZ);
        }

        zGrid.push(row);
    }

    return { xGrid: gx, yGrid: gy, zGrid };
}


/* =========================================================
   其他纯函数
========================================================= */

/* #rrggbb -> rgba() */
function hexToRgba(hex, alpha) {
    const m = /^#?([a-f\d]{2})([a-f\d]{2})([a-f\d]{2})$/i.exec(String(hex || ""));
    if (!m) return `rgba(37,63,95,${alpha})`;

    const r = parseInt(m[1], 16);
    const g = parseInt(m[2], 16);
    const b = parseInt(m[3], 16);

    return `rgba(${r},${g},${b},${alpha})`;
}

/* =========================================================
   函数绘图 f(x)：表达式解析器
========================================================= */

function compileExpression(src) {
    const s = String(src || "").replace(/\s+/g, "");
    let pos = 0;

    const peek = () => s[pos];
    const eat = ch => (s[pos] === ch ? (pos++, true) : false);

    const FN = {
        sin: Math.sin, cos: Math.cos, tan: Math.tan,
        asin: Math.asin, acos: Math.acos, atan: Math.atan,
        sinh: Math.sinh, cosh: Math.cosh, tanh: Math.tanh,
        exp: Math.exp, log: Math.log, ln: Math.log, log10: Math.log10,
        sqrt: Math.sqrt, abs: Math.abs,
        floor: Math.floor, ceil: Math.ceil, round: Math.round, sign: Math.sign
    };

    function parseExpr() {
        let left = parseTerm();

        while (peek() === "+" || peek() === "-") {
            const op = s[pos++];
            const right = parseTerm();
            const l = left;
            left = op === "+" ? (x => l(x) + right(x)) : (x => l(x) - right(x));
        }

        return left;
    }

    function parseTerm() {
        let left = parseUnary();

        while (peek() === "*" || peek() === "/") {
            const op = s[pos++];
            const right = parseUnary();
            const l = left;
            left = op === "*" ? (x => l(x) * right(x)) : (x => l(x) / right(x));
        }

        return left;
    }

    function parseUnary() {
        if (eat("-")) { const v = parseUnary(); return x => -v(x); }
        if (eat("+")) return parseUnary();
        return parsePower();
    }

    function parsePower() {
        const base = parsePrimary();

        if (eat("^")) {
            const ex = parseUnary();      /* 右结合 */
            return x => Math.pow(base(x), ex(x));
        }

        return base;
    }

    function parsePrimary() {
        if (eat("(")) {
            const e = parseExpr();
            if (!eat(")")) throw new Error("缺少右括号");
            return e;
        }

        const numMatch = /^\d+(\.\d+)?([eE][+-]?\d+)?/.exec(s.slice(pos));
        if (numMatch) {
            pos += numMatch[0].length;
            const v = Number(numMatch[0]);
            return () => v;
        }

        const idMatch = /^[a-zA-Z_][a-zA-Z_0-9]*/.exec(s.slice(pos));
        if (idMatch) {
            const name = idMatch[0].toLowerCase();
            pos += idMatch[0].length;

            if (name === "x") return x => x;
            if (name === "pi") return () => Math.PI;
            if (name === "e") return () => Math.E;

            if (eat("(")) {
                const arg = parseExpr();
                if (!eat(")")) throw new Error("缺少右括号");
                const f = FN[name];
                if (!f) throw new Error("未知函数: " + name);
                return x => f(arg(x));
            }

            throw new Error("未知符号: " + idMatch[0]);
        }

        throw new Error("无法解析: " + s.slice(pos, pos + 10));
    }

    const fn = parseExpr();

    if (pos < s.length) throw new Error("多余字符: " + s.slice(pos));

    return fn;
}


/* =========================================================
   Node 导出（浏览器下 module 未定义，自动跳过）
========================================================= */

if (typeof module !== "undefined" && module.exports) {
    module.exports = {
        clampNumber,
        roundToPrecision,
        niceStep,
        buildNiceTicks,
        finiteNumbers,
        uniqueSortedNumbers,
        dedupeColumnNames,
        normalizeRowWidth,
        splitQuotedLine,
        parseDelimitedText,
        parseSheetRows,
        polynomialFit,
        solveLinearSystem,
        solveNormalEquations,
        convertScaledPolyCoeffs,
        binomial,
        evalPolynomial,
        computeR2,
        formatFitCoefficient,
        formatPolynomialEquation,
        nelderMead,
        FIT_MODELS,
        num,
        fitNonlinear,
        groupStatsByX,
        euclideanDistance,
        clusterDistance,
        buildDendrogram,
        zScoreColumns,
        zScoreRows,
        bilinearResample,
        idwResample,
        hexToRgba,
        compileExpression
    };
}
