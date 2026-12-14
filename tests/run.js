"use strict";

/*
    Plot Platform 纯计算内核测试（零依赖，Node 直接运行）
    只 require ../core.js，不加载 app.js / DOM / Plotly / XLSX。

    运行：node "Plot Platform/tests/run.js"
*/

const path = require("node:path");
const assert = require("node:assert");

const core = require(path.join(__dirname, "..", "core.js"));

const {
    clampNumber,
    roundToPrecision,
    niceStep,
    buildNiceTicks,
    finiteNumbers,
    uniqueSortedNumbers,
    parseDelimitedText,
    parseSheetRows,
    polynomialFit,
    solveLinearSystem,
    binomial,
    evalPolynomial,
    computeR2,
    formatPolynomialEquation,
    nelderMead,
    FIT_MODELS,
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
} = core;

/* ---------------- 轻量测试框架 ---------------- */

let passed = 0;
let failed = 0;

function test(name, fn) {
    const index = passed + failed + 1;

    try {
        fn();
        passed++;
        console.log(`ok ${index} - ${name}`);
    } catch (err) {
        failed++;
        console.error(`not ok ${index} - ${name}`);
        console.error("  " + (err && err.message ? err.message : String(err)));
    }
}

function close(actual, expected, tolerance = 1e-9, label = "") {
    assert.ok(Number.isFinite(actual), `${label} 不是有限数：${actual}`);
    assert.ok(
        Math.abs(actual - expected) <= tolerance,
        `${label} 期望 ${expected}（容差 ${tolerance}），实际 ${actual}`
    );
}

function closeArray(actual, expected, tolerance = 1e-9, label = "") {
    assert.strictEqual(actual.length, expected.length, `${label} 长度不一致`);
    expected.forEach((v, i) => close(actual[i], v, tolerance, `${label}[${i}]`));
}

/* =========================================================
   1. parseDelimitedText
========================================================= */

test("parseDelimitedText: 普通 CSV", () => {
    const r = parseDelimitedText("x,y\n1,2\n3,4");
    assert.deepStrictEqual(r.columns, ["x", "y"]);
    assert.deepStrictEqual(r.rows, [["1", "2"], ["3", "4"]]);
});

test("parseDelimitedText: 引号字段中的逗号不拆分", () => {
    const r = parseDelimitedText('name,value\n"Smith, John",1');
    assert.deepStrictEqual(r.columns, ["name", "value"]);
    assert.deepStrictEqual(r.rows, [["Smith, John", "1"]]);
});

test("parseDelimitedText: 分号分隔", () => {
    const r = parseDelimitedText("a;b\n1;2\n3;4");
    assert.deepStrictEqual(r.columns, ["a", "b"]);
    assert.deepStrictEqual(r.rows, [["1", "2"], ["3", "4"]]);
});

test("parseDelimitedText: Tab 分隔", () => {
    const r = parseDelimitedText("a\tb\n1\t2\n3\t4");
    assert.deepStrictEqual(r.columns, ["a", "b"]);
    assert.deepStrictEqual(r.rows, [["1", "2"], ["3", "4"]]);
});

test("parseDelimitedText: 无表头（首行全数字）", () => {
    const r = parseDelimitedText("1,2\n3,4");
    assert.deepStrictEqual(r.columns, ["列 1", "列 2"]);
    assert.deepStrictEqual(r.rows, [["1", "2"], ["3", "4"]]);
});

test("parseDelimitedText: 重复表头去重", () => {
    const r = parseDelimitedText("A,A\n1,2");
    assert.deepStrictEqual(r.columns, ["A", "A (2)"]);
    assert.deepStrictEqual(r.rows, [["1", "2"]]);
});

test("parseDelimitedText: 短行补空串", () => {
    const r = parseDelimitedText("a,b,c\n1,2");
    assert.deepStrictEqual(r.columns, ["a", "b", "c"]);
    assert.deepStrictEqual(r.rows, [["1", "2", ""]]);
});

test("parseDelimitedText: 空单元格保留为空串（不是 0）", () => {
    const r = parseDelimitedText("a,b\n1,");
    assert.deepStrictEqual(r.columns, ["a", "b"]);
    assert.deepStrictEqual(r.rows, [["1", ""]]);
    assert.notStrictEqual(r.rows[0][1], 0);
});

test("parseDelimitedText: 数据行数不足时抛出原错误消息", () => {
    assert.throws(
        () => parseDelimitedText("a,b"),
        err => err.message === "数据行数不足。"
    );
});

/* =========================================================
   2. parseSheetRows
========================================================= */

test("parseSheetRows: 表头判定 + 去重 + 补齐", () => {
    const r = parseSheetRows([
        ["A", "A", ""],
        [1, 2, 3],
        [4, 5]
    ]);

    assert.deepStrictEqual(r.columns, ["A", "A (2)", "列 3"]);
    assert.deepStrictEqual(r.rows, [[1, 2, 3], [4, 5, ""]]);
});

test("parseSheetRows: 首行全数字时视为无表头", () => {
    const r = parseSheetRows([[1, 2], [3, 4]]);
    assert.deepStrictEqual(r.columns, ["列 1", "列 2"]);
    assert.deepStrictEqual(r.rows, [[1, 2], [3, 4]]);
});

test("parseSheetRows: 空二维数组返回空表", () => {
    const r = parseSheetRows([]);
    assert.deepStrictEqual(r.columns, []);
    assert.deepStrictEqual(r.rows, []);
});

/* =========================================================
   3. 多项式拟合 / R²
========================================================= */

test("polynomialFit: 1 阶精确还原 y = 3x + 2", () => {
    const x = [0, 1, 2, 3, 4, 5];
    const y = x.map(v => 3 * v + 2);

    const coeffs = polynomialFit(x, y, 1);

    close(coeffs[0], 2, 1e-9, "a0");
    close(coeffs[1], 3, 1e-9, "a1");
});

test("polynomialFit: 大偏置高量纲 x（2018~2025）2 阶仍准确", () => {
    const x = [];
    const y = [];

    for (let i = 2018; i <= 2025; i++) {
        x.push(i);
        y.push(2 * i * i - 3 * i + 5);
    }

    const coeffs = polynomialFit(x, y, 2);

    /* 系数按各自量级校验：核心是曲线还原，a0 受病态条件影响略大 */
    close(coeffs[2], 2, 1e-6, "a2");
    close(coeffs[1], -3, 1e-5, "a1");
    close(coeffs[0], 5, 2e-3, "a0");

    let maxRel = 0;
    for (let i = 0; i < x.length; i++) {
        const pred = evalPolynomial(coeffs, x[i]);
        maxRel = Math.max(maxRel, Math.abs(pred - y[i]) / Math.max(1, Math.abs(y[i])));
    }

    assert.ok(maxRel < 1e-8, `拟合曲线相对误差过大：${maxRel}`);
});

test("polynomialFit: 线性数据用 5 阶不产生 NaN/Infinity 且 R²≈1", () => {
    const x = [];
    const y = [];

    for (let i = 0; i <= 9; i++) {
        x.push(i);
        y.push(3 * i + 2);
    }

    const coeffs = polynomialFit(x, y, 5);

    assert.ok(coeffs.every(Number.isFinite), "出现非有限系数");
    assert.ok(coeffs.length === 6, "系数个数应为 6");
    close(computeR2(x, y, coeffs), 1, 1e-9, "R²");
});

test("polynomialFit: 所有 x 相同导致矩阵奇异时抛错", () => {
    assert.throws(
        () => polynomialFit([1, 1, 1, 1], [1, 2, 3, 4], 1),
        /矩阵奇异/
    );
});

test("computeR2: 完美拟合 = 1", () => {
    const x = [0, 1, 2, 3];
    const y = x.map(v => 3 * v + 2);
    close(computeR2(x, y, [2, 3]), 1, 1e-12);
});

test("computeR2: 常数 y 且残差非 0 时不返回 1", () => {
    const r2 = computeR2([0, 1, 2], [5, 5, 5], [0, 0, 0]);
    assert.strictEqual(r2, 0);
});

/* =========================================================
   4. groupStatsByX
========================================================= */

test("groupStatsByX: 重复 x 的 mean / 样本标准差（n-1）", () => {
    const r = groupStatsByX([1, 1, 2, 2, 2], [10, 20, 30, 40, 50]);

    assert.deepStrictEqual(r.xs, [1, 2]);
    closeArray(r.mean, [15, 40], 1e-12, "mean");
    /* 组 2：30/40/50，样本标准差 sqrt(200 / 2) = 10 */
    closeArray(r.sd, [Math.sqrt(50), 10], 1e-12, "sd");
});

test("groupStatsByX: 单点组 std 为 0", () => {
    const r = groupStatsByX([1, 2], [3, 9]);
    assert.deepStrictEqual(r.xs, [1, 2]);
    closeArray(r.sd, [0, 0], 1e-12, "sd");
});

/* =========================================================
   5. niceStep / buildNiceTicks
========================================================= */

test("niceStep: 取整到 1 / 2 / 2.5 / 5 × 10^n", () => {
    close(niceStep(0.23), 0.25, 1e-12, "0.23");
    assert.strictEqual(niceStep(7), 10);
    assert.strictEqual(niceStep(0), 1);
    assert.strictEqual(niceStep(NaN), 1);
    assert.strictEqual(niceStep(-3), 1);
});

test("buildNiceTicks: 0~100 生成递增、覆盖区间的刻度", () => {
    const values = Array.from({ length: 21 }, (_, i) => i * 5);
    const t = buildNiceTicks(values);

    assert.strictEqual(t.tickmode, "array");
    assert.deepStrictEqual(t.tickvals, [0, 20, 40, 60, 80, 100]);
    assert.strictEqual(t.ticktext.length, t.tickvals.length);
});

test("buildNiceTicks: 一般范围刻度递增且落在区间内", () => {
    const values = Array.from({ length: 23 }, (_, i) => 3 + i * 2); // 3 ~ 47
    const t = buildNiceTicks(values);

    assert.ok(t.tickvals.length >= 2, "至少两个刻度");
    for (let i = 1; i < t.tickvals.length; i++) {
        assert.ok(t.tickvals[i] > t.tickvals[i - 1], "刻度必须严格递增");
    }
    t.tickvals.forEach(v => assert.ok(v >= 3 && v <= 47, `刻度越界：${v}`));
});

/* =========================================================
   6. 聚类
========================================================= */

const CLUST_VECTORS = [[0, 0], [3, 0], [3, 4]];
const CLUST_A = { members: [0] };
const CLUST_B = { members: [1, 2] };

test("euclideanDistance: 3-4-5 直角三角形", () => {
    assert.strictEqual(euclideanDistance([0, 0], [3, 4]), 5);
});

test("clusterDistance: single / complete / average 三种连接", () => {
    /* d(0,1)=3，d(0,2)=5；B={1,2} */
    assert.strictEqual(clusterDistance(CLUST_A, CLUST_B, CLUST_VECTORS, "single"), 3);
    assert.strictEqual(clusterDistance(CLUST_A, CLUST_B, CLUST_VECTORS, "complete"), 5);
    assert.strictEqual(clusterDistance(CLUST_A, CLUST_B, CLUST_VECTORS, "average"), 4);
});

test("buildDendrogram: 合并顺序与归一化树高正确", () => {
    const tree = buildDendrogram(CLUST_VECTORS, "single");

    /*
       实现把新合并节点追加到 active 末尾，因此下一次合并时
       根为 (2, (0,1))，叶子顺序为 [2, 0, 1]；
       首次合并 0-1 的距离 3 → 归一化高度 0.75；
       根距离 4 → 高度 1。
    */
    assert.deepStrictEqual(tree.order, [2, 0, 1]);
    assert.strictEqual(tree.segs.length, 6);

    /* 0-1 的横线位于 0.75 */
    assert.deepStrictEqual(tree.segs[2], [1, 0.75, 2, 0.75]);
    /* 根节点横线：x 从 0 到 1.5，高度 1 */
    assert.deepStrictEqual(tree.segs[5], [0, 1, 1.5, 1]);
});

test("buildDendrogram: 单个向量返回原顺序且无线段", () => {
    const tree = buildDendrogram([[1, 2]], "average");
    assert.deepStrictEqual(tree.order, [0]);
    assert.deepStrictEqual(tree.segs, []);
});

/* =========================================================
   7. Z-score 标准化
========================================================= */

function sampleSd(arr) {
    const mean = arr.reduce((s, v) => s + v, 0) / (arr.length || 1);
    const variance = arr.reduce((s, v) => s + (v - mean) ** 2, 0) / Math.max(1, arr.length - 1);
    return Math.sqrt(variance);
}

test("zScoreRows: 每行均值≈0、样本标准差≈1", () => {
    const z = zScoreRows([[1, 2, 3], [10, 20, 30]]);

    closeArray(z[0], [-1, 0, 1], 1e-12, "row0");
    closeArray(z[1], [-1, 0, 1], 1e-12, "row1");

    z.forEach((row, i) => {
        close(row.reduce((s, v) => s + v, 0) / row.length, 0, 1e-12, `row${i} mean`);
        close(sampleSd(row), 1, 1e-12, `row${i} sd`);
    });
});

test("zScoreColumns: 每列均值≈0、样本标准差≈1", () => {
    const z = zScoreColumns([[1, 2, 3], [10, 20, 30]]);

    for (let c = 0; c < 3; c++) {
        const col = z.map(row => row[c]);
        close(col.reduce((s, v) => s + v, 0) / col.length, 0, 1e-12, `col${c} mean`);
        close(sampleSd(col), 1, 1e-12, `col${c} sd`);
    }
});

/* =========================================================
   8. 曲面插值
========================================================= */

test("bilinearResample: 平面 z = 2x + 3y 精确还原（<1e-6）", () => {
    const ux = [0, 1, 2];
    const uy = [0, 1, 2];
    const zRows = uy.map(y => ux.map(x => 2 * x + 3 * y));

    const r = bilinearResample(ux, uy, zRows, 5, 4);

    assert.strictEqual(r.xGrid.length, 5);
    assert.strictEqual(r.yGrid.length, 4);
    assert.strictEqual(r.zGrid.length, 4);

    let maxErr = 0;
    for (let j = 0; j < r.yGrid.length; j++) {
        for (let i = 0; i < r.xGrid.length; i++) {
            const expected = 2 * r.xGrid[i] + 3 * r.yGrid[j];
            maxErr = Math.max(maxErr, Math.abs(r.zGrid[j][i] - expected));
        }
    }

    assert.ok(maxErr < 1e-6, `双线性插值最大误差 ${maxErr}`);
});

test("idwResample: 平面采样网格内部误差合理、采样点精确", () => {
    const points = [];

    for (let i = 0; i <= 4; i++) {
        for (let j = 0; j <= 4; j++) {
            points.push({ x: i, y: j, z: 2 * i + 3 * j });
        }
    }

    const r = idwResample(points, 9, 9, 2);

    assert.strictEqual(r.zGrid.length, 9);
    assert.strictEqual(r.zGrid[0].length, 9);

    /* 9 点网格的偶数下标正好落在 5×5 采样点上：必须精确命中 */
    for (let j = 0; j < 9; j += 2) {
        for (let i = 0; i < 9; i += 2) {
            const expected = 2 * r.xGrid[i] + 3 * r.yGrid[j];
            close(r.zGrid[j][i], expected, 1e-9, `sample(${i},${j})`);
        }
    }

    /* 内部非采样点：IDW 为近似插值，允许合理误差（相对 z 量程 20） */
    let maxErr = 0;
    let sumErr = 0;
    let count = 0;

    for (let j = 1; j < 8; j++) {
        for (let i = 1; i < 8; i++) {
            const expected = 2 * r.xGrid[i] + 3 * r.yGrid[j];
            const err = Math.abs(r.zGrid[j][i] - expected);
            maxErr = Math.max(maxErr, err);
            sumErr += err;
            count++;
        }
    }

    assert.ok(maxErr < 2.5, `IDW 内部最大误差 ${maxErr}`);
    assert.ok(sumErr / count < 0.8, `IDW 内部平均误差 ${sumErr / count}`);
});

/* =========================================================
   9. 优化 / 非线性拟合
========================================================= */

test("nelderMead: 二维二次函数收敛到最优点（<1e-4）", () => {
    const cost = p => (p[0] - 1.5) ** 2 + (p[1] + 2.5) ** 2;
    const best = nelderMead(cost, [0, 0], 2000);

    const err = Math.hypot(best[0] - 1.5, best[1] + 2.5);
    assert.ok(err < 1e-4, `最优点误差 ${err}`);
});

test("fitNonlinear: y = 2.5·exp(-0.7x) + 0.3 参数相对误差 < 5%", () => {
    const x = [];
    const y = [];

    for (let i = 0; i <= 40; i++) {
        const xv = i * 0.1;
        x.push(xv);
        y.push(2.5 * Math.exp(-0.7 * xv) + 0.3);
    }

    const fit = fitNonlinear(x, y, "exp");

    assert.ok(fit, "拟合返回 null");

    [2.5, -0.7, 0.3].forEach((truth, i) => {
        const rel = Math.abs(fit.params[i] - truth) / Math.abs(truth);
        assert.ok(rel < 0.05, `参数 ${i} 相对误差 ${rel}`);
    });

    assert.ok(fit.r2 > 0.9999, `R² 过低：${fit.r2}`);
    assert.ok(fit.equation.startsWith("y ="), "方程文本缺失");
});

test("fitNonlinear: 未知模型返回 null", () => {
    assert.strictEqual(fitNonlinear([0, 1, 2], [1, 2, 3], "no-such-model"), null);
});

test("FIT_MODELS: 五个模型都提供 predict / init / equation", () => {
    ["exp", "log", "power", "gauss", "lorentz"].forEach(key => {
        const model = FIT_MODELS[key];
        assert.ok(model, `缺少模型 ${key}`);
        assert.strictEqual(typeof model.predict, "function", `${key}.predict`);
        assert.strictEqual(typeof model.init, "function", `${key}.init`);
        assert.strictEqual(typeof model.equation, "function", `${key}.equation`);
    });
});

/* =========================================================
   10. 表达式解析
========================================================= */

test("compileExpression: sin(0) = 0", () => {
    close(compileExpression("sin(0)")(0), 0, 1e-12);
});

test("compileExpression: 2^3^2 右结合 = 512", () => {
    assert.strictEqual(compileExpression("2^3^2")(0), 512);
});

test("compileExpression: ln(e) = 1", () => {
    close(compileExpression("ln(e)")(0), 1, 1e-12);
});

test("compileExpression: 非法表达式抛错", () => {
    assert.throws(() => compileExpression("sin("));
    assert.throws(() => compileExpression("1+"));
    assert.throws(() => compileExpression("foo"));
});

/* =========================================================
   11. 其余纯工具
========================================================= */

test("数值工具：clampNumber / roundToPrecision / 数组清理", () => {
    assert.strictEqual(clampNumber(5, 0, 3), 3);
    assert.strictEqual(clampNumber(-2, 0, 3), 0);
    close(roundToPrecision(3.14159265358979, 5), 3.1416, 1e-12);
    assert.deepStrictEqual(finiteNumbers([1, [2, "x"], [3, NaN]]), [1, 2, 3]);
    assert.deepStrictEqual(uniqueSortedNumbers([3, 1, 3, 2, NaN]), [1, 2, 3]);
});

test("solveLinearSystem / binomial / evalPolynomial", () => {
    const sol = solveLinearSystem([[2, 1], [1, 3]], [3, 5]);
    close(sol[0], 0.8, 1e-12, "x0");
    close(sol[1], 1.4, 1e-12, "x1");

    assert.strictEqual(binomial(5, 2), 10);
    close(evalPolynomial([2, 3], 4), 14, 1e-12);
});

test("formatPolynomialEquation / hexToRgba", () => {
    assert.strictEqual(formatPolynomialEquation([2, 3]), "y = 2 + 3x");
    assert.strictEqual(hexToRgba("#ff0000", 0.5), "rgba(255,0,0,0.5)");
});

/* =========================================================
   汇总
========================================================= */

console.log(`\n${passed} passed, ${failed} failed, ${passed + failed} total`);

if (failed > 0) {
    process.exitCode = 1;
}
