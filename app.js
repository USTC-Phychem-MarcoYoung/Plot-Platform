"use strict";

/* =========================================================
   全局状态
========================================================= */

let currentMode = "xy";
let columns = [];
let dataRows = [];
let customTraceNames = [];
let lastHeatmapGridMeta = null;

let customColors = [
    "#253f5f",
    "#b24a3b",
    "#2f6f4e",
    "#7a4fa3",
    "#c47f1f",
    "#3b7ea1"
];
let legendPosition = {
    x: 1.02,
    y: 1,
    xanchor: "left",
    yanchor: "top"
};

/*
   撤销 / 重做：全量状态快照历史栈
*/
let historyStack = [];
let historyIndex = -1;
let restoring = false;
const HISTORY_LIMIT = 120;

/*
   拟合结果信息（用于在图中显示拟合方程与 R²）
*/
let lastFitInfo = null;

/*
   绘图区自由位移：
   拖动 = 平移图形内容（Plotly 原生 pan）
   Shift + 拖动 = 移动整个绘图区（调整四周边距）
*/
let plotAreaOffset = { x: 0, y: 0 };
let currentBaseMargin = null;

/* 标题位置（paper 坐标），可直接拖动 */
const TITLE_BASE = { x: 0.5, y: 1.0 };
let titleOffset = { x: 0, y: 0 };

/* 坐标轴标题位移：{ key: {dx, dy} }，key 形如 x / y / y2 */
let axisTitleOffsets = {};

/* 最近一次绘制中，轴标题注解在 layout.annotations 里的起始下标与对应轴 key */
let axisTitleMeta = null;


/*
   中英分离字体预设
*/
const EN_FONT_PRESETS = [
    ["Times New Roman", "新罗马 Times New Roman"],
    ["Arial", "Arial"],
    ["Calibri", "Calibri"],
    ["Helvetica", "Helvetica"],
    ["Georgia", "Georgia"]
];

const ZH_FONT_PRESETS = [
    ["SimSun", "宋体 SimSun"],
    ["SimHei", "黑体 SimHei"],
    ["Microsoft YaHei", "微软雅黑 Microsoft YaHei"],
    ["KaiTi", "楷体 KaiTi"],
    ["FangSong", "仿宋 FangSong"]
];

/* =========================================================
   基础工具
========================================================= */

function $(id) {
    return document.getElementById(id);
}

function getValue(id, fallback = "") {
    const el = $(id);
    if (!el) return fallback;
    return el.value ?? fallback;
}

function getNumber(id, fallback = 0) {
    const n = Number(getValue(id));
    return Number.isFinite(n) ? n : fallback;
}

function setStatus(text) {
    const box = $("statusBox");
    if (box) box.textContent = text;

    /* 底部状态栏同步显示（元素存在时） */
    const bar = $("statusBarMsg");
    if (bar) bar.textContent = text;
}

/* 顶栏与数据条摘要 */
function setDataSummary(text) {
    const head = $("headerStatus");
    if (head) head.textContent = text;

    const dock = $("dockSummary");
    if (dock) dock.textContent = text;

    const info = $("statusBarInfo");
    if (info) info.textContent = text;
}

function selectedValues(id) {
    const el = $(id);
    if (!el) return [];
    return Array.from(el.selectedOptions).map(opt => opt.value);
}

function columnIndex(name) {
    return columns.indexOf(name);
}

/*
    空单元格 / 纯空白单元格视为无效值，取数时直接跳过。
    注意 Number("") === 0，若不拦截会把空格混成 0 污染统计。
*/
function isValidCell(cell) {
    if (cell === null || cell === undefined) return false;
    return String(cell).trim() !== "";
}

function getColumnData(name) {
    const idx = columnIndex(name);
    if (idx < 0) return [];

    return dataRows
        .filter(row => isValidCell(row[idx]))
        .map(row => Number(row[idx]))
        .filter(v => Number.isFinite(v));
}

function getPairedColumnData(xName, yName) {
    const xi = columnIndex(xName);
    const yi = columnIndex(yName);

    const x = [];
    const y = [];

    if (xi < 0 || yi < 0) return { x, y };

    dataRows.forEach(row => {
        /* 空 / 空白单元格不算 0，直接丢弃该行 */
        if (!isValidCell(row[xi]) || !isValidCell(row[yi])) return;

        const xv = Number(row[xi]);
        const yv = Number(row[yi]);

        if (Number.isFinite(xv) && Number.isFinite(yv)) {
            x.push(xv);
            y.push(yv);
        }
    });

    return { x, y };
}

function sanitizeHtmlLabel(input) {
    if (!input) return "";

    let s = String(input);

    s = s
        .replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, "")
        .replace(/on\w+="[^"]*"/gi, "")
        .replace(/on\w+='[^']*'/gi, "");

    const allowed = ["sub", "sup", "i", "b", "br"];

    s = s.replace(/<\/?([a-zA-Z0-9]+)(\s[^>]*)?>/g, (match, tag) => {
        tag = tag.toLowerCase();
        return allowed.includes(tag) ? match.replace(/\s[^>]*/g, "") : "";
    });

    return s;
}


/* =========================================================
   数据解析
========================================================= */

/*
    表头去重、短行补齐、引号感知拆分等纯解析逻辑已移至 core.js；
    parseDelimitedText / parseSheetRows 返回 { columns, rows }，
    这里只负责写回全局状态。
*/

function parseTextData(text) {
    const r = parseDelimitedText(text);

    /* 文本数据与 Excel 工作表互斥，切换后隐藏工作表下拉 */
    excelSheets = [];
    renderSheetSelect();

    columns = r.columns;
    dataRows = r.rows;
    afterDataLoaded();
}

/* 最近一次导入的 Excel 工作表列表：{ name, columns, rows } */
let excelSheets = [];

function readSheetRows(sheet) {
    const json = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        raw: true,
        defval: ""
    });

    return json.filter(row => row.some(cell => String(cell).trim() !== ""));
}

function parseExcelData(arrayBuffer) {
    const workbook = XLSX.read(arrayBuffer, { type: "array" });

    /* 一次读入全部工作表；只有行数够的工作表才进列表 */
    excelSheets = workbook.SheetNames.map(name => {
        const rows = readSheetRows(workbook.Sheets[name]);

        if (rows.length < 2) return null;

        const r = parseSheetRows(rows);

        return { name, columns: r.columns, rows: r.rows };
    }).filter(Boolean);

    if (!excelSheets.length) {
        throw new Error("Excel 数据行数不足。");
    }

    loadSheet(0);
    renderSheetSelect();
}

/* 载入指定工作表到当前图形 */
function loadSheet(index) {
    const sheet = excelSheets[index];
    if (!sheet) return;

    columns = sheet.columns;
    dataRows = sheet.rows;

    afterDataLoaded();
}

/* 工作表下拉：只有一个工作表时隐藏 */
function renderSheetSelect() {
    const group = $("sheetGroup");
    const select = $("sheetSelect");
    if (!group || !select) return;

    select.innerHTML = "";

    excelSheets.forEach((sheet, i) => {
        const opt = document.createElement("option");
        opt.value = String(i);
        opt.textContent = sheet.name;
        select.appendChild(opt);
    });

    select.value = "0";
    group.hidden = excelSheets.length < 2;
}

function afterDataLoaded() {
    customTraceNames = [];

    populateAllSelects();

    /* 启动时读入的 localStorage 设置：option 重建后回填用户偏好 */
    applySavedControls();

    /* 视图残留复位：换数据后回到初始视角 */
    plotAreaOffset = { x: 0, y: 0 };
    titleOffset = { x: 0, y: 0 };
    axisTitleOffsets = {};
    applyTitleOffset();

    updatePreviewTable();
    updateTraceNameInputs();
    updateColorPickers();

    setStatus(`已读取 ${dataRows.length} 行、${columns.length} 列数据。`);
    setDataSummary(`${dataRows.length} 行 × ${columns.length} 列`);

    pushHistory();
    drawPlot();
}


/* =========================================================
   选择框和预览表
========================================================= */

function populateSelect(id, multiple = false) {
    const el = $(id);
    if (!el) return;

    el.innerHTML = "";

    columns.forEach((col, index) => {
        const opt = document.createElement("option");
        opt.value = col;
        opt.textContent = col;

        if (!multiple) {
            if (index === 0) opt.selected = true;
        } else {
            if (index > 0) opt.selected = true;
        }

        el.appendChild(opt);
    });
}

/* 带「（无）」选项的列选择器 */
function populateSelectNone(id) {
    const el = $(id);
    if (!el) return;

    el.innerHTML = "";

    const none = document.createElement("option");
    none.value = "";
    none.textContent = "（无）";
    el.appendChild(none);

    columns.forEach(col => {
        const opt = document.createElement("option");
        opt.value = col;
        opt.textContent = col;
        el.appendChild(opt);
    });
}

/*
   列选择器清单（唯一来源）：
   single = 单选列，multi = 多选列，none = 带「（无）」选项。
   新增图型只需把新 select 归到这三组里，填充逻辑不用动。
*/
const COLUMN_SELECTORS = {
    single: [
        "dualX",
        "fitX",
        "fitY",
        "heatX",
        "heatY",
        "heatZ",
        "contourX",
        "contourY",
        "contourZ",
        "threeX",
        "threeY",
        "threeZ",
        "multiX",
        "densX",
        "densY",
        "ternA",
        "ternB",
        "ternC",
        "subX",
        "quivX",
        "quivY",
        "quivU",
        "quivV"
    ],
    multi: [
        "dualLeft",
        "dualRight",
        "statCols",
        "multiCols",
        "subCols",
        "polarR",
        "parcCols",
        "clustCols"
    ],
    none: [
        "xyErrCol",
        "xyBubbleCol",
        "ternSize",
        "polarTheta",
        "pieLabels",
        "pieValues",
        "parcColor"
    ]
};

function populateAllSelects() {
    COLUMN_SELECTORS.single.forEach(id => populateSelect(id, false));
    COLUMN_SELECTORS.multi.forEach(id => populateSelect(id, true));
    COLUMN_SELECTORS.none.forEach(id => populateSelectNone(id));

    /* 三元图默认取前三列 */
    ["ternA", "ternB", "ternC"].forEach((id, i) => {
        const el = $(id);
        if (el && columns[i]) el.value = columns[i];
    });

    /* 矢量场默认 X, Y, U, V */
    ["quivX", "quivY", "quivU", "quivV"].forEach((id, i) => {
        const el = $(id);
        if (el && columns[i]) el.value = columns[i];
    });

    /* 饼图默认用最后一列数值 */
    const pie = $("pieValues");
    if (pie && columns.length > 1) pie.value = columns[columns.length - 1];

    /* 平行坐标默认全选 */
    const parc = $("parcCols");
    if (parc) {
        Array.from(parc.options).forEach(o => { o.selected = true; });
    }
}


/* =========================================================
   数据预览表
========================================================= */

function updatePreviewTable() {
    const table = $("previewTable");
    if (!table) return;

    table.innerHTML = "";

    if (!columns.length || !dataRows.length) {
        table.innerHTML = "<tbody><tr><td>暂无数据</td></tr></tbody>";
        return;
    }

    const thead = document.createElement("thead");
    const headRow = document.createElement("tr");

    columns.forEach(col => {
        const th = document.createElement("th");
        th.textContent = col;
        headRow.appendChild(th);
    });

    thead.appendChild(headRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");

    dataRows.slice(0, 20).forEach(row => {
        const tr = document.createElement("tr");

        columns.forEach((_, i) => {
            const td = document.createElement("td");
            td.textContent = row[i] ?? "";
            tr.appendChild(td);
        });

        tbody.appendChild(tr);
    });

    table.appendChild(tbody);
}


/* =========================================================
   曲线命名器
========================================================= */

function getCurrentTraceBaseNames() {
    if (!columns.length) return [];

    if (currentMode === "xy") {
        return columns.slice(1);
    }

    if (currentMode === "dual") {
        return [
            ...selectedValues("dualLeft"),
            ...selectedValues("dualRight")
        ];
    }

    if (currentMode === "fit") {
        const y = getValue("fitY");
        return y ? [y, `${y} 拟合`] : [];
    }

    if (currentMode === "multi") {
        return selectedValues("multiCols").slice(0, 4);
    }

    if (currentMode === "subplot") {
        return selectedValues("subCols").slice(0, 4);
    }

    if (currentMode === "density") {
        const y = getValue("densY");
        return [y ? `${y} 密度` : "密度"];
    }

    if (currentMode === "ternary") {
        return ["三元分布"];
    }

    if (currentMode === "func") {
        const raw = getValue("funcExpr", "");
        const list = String(raw).split(";").map(t => t.trim()).filter(Boolean);
        return list.length ? list : ["f(x)"];
    }

    if (currentMode === "polar") {
        const r = selectedValues("polarR");
        return r.length ? r : columns.slice(1);
    }

    if (currentMode === "pie") {
        return ["占比"];
    }

    if (currentMode === "parcoords") {
        return ["平行坐标"];
    }

    if (currentMode === "quiver") {
        return ["矢量场"];
    }

    if (currentMode === "clust") {
        return ["聚类热图"];
    }

    if (currentMode === "stat") {
        return selectedValues("statCols");
    }

    if (currentMode === "heatmap") {
        const z = getValue("heatZ");
        return z ? [z] : [];
    }

    if (currentMode === "contour") {
        const z = getValue("contourZ");
        return z ? [z] : [];
    }

    if (currentMode === "plot3d") {
        const z = getValue("threeZ");
        return z ? [z] : [];
    }

    return [];
}

function updateTraceNameInputs() {
    const box = $("traceNameList");
    if (!box) return;

    const names = getCurrentTraceBaseNames();

    box.innerHTML = "";

    if (names.length === 0) {
        const empty = document.createElement("div");
        empty.className = "trace-name-empty";
        empty.textContent = "读取数据后，将根据当前图形模式自动生成曲线命名框。";
        box.appendChild(empty);
        return;
    }

    while (customTraceNames.length < names.length) {
        customTraceNames.push("");
    }

    customTraceNames = customTraceNames.slice(0, names.length);

    names.forEach((name, index) => {
        const item = document.createElement("div");
        item.className = "trace-name-item";

        const label = document.createElement("div");
        label.className = "trace-name-label";
        label.textContent = `曲线 ${index + 1}`;

        const input = document.createElement("input");
        input.className = "trace-name-input";
        input.type = "text";
        input.placeholder = name
            ? `请输入曲线 ${index + 1} 名称，原始列：${name}`
            : `请输入曲线 ${index + 1} 名称`;

        input.value = customTraceNames[index] || "";

        input.addEventListener("input", () => {
            customTraceNames[index] = input.value;
            debouncedHistoryDraw();
        });

        /* 失焦时立即提交未触发的防抖 */
        input.addEventListener("blur", flushHistoryDraw);

        item.appendChild(label);
        item.appendChild(input);
        box.appendChild(item);
    });
}

function getDisplayTraceName(index, fallback) {
    const name = customTraceNames[index];

    if (name && name.trim()) {
        return sanitizeHtmlLabel(name.trim());
    }

    return fallback || `曲线 ${index + 1}`;
}


/* =========================================================
   颜色选择器
========================================================= */

function updateColorPickers() {
    const box = $("colorPickerList");
    if (!box) return;

    const names = getCurrentTraceBaseNames();

    box.innerHTML = "";

    if (!names.length) {
        const empty = document.createElement("div");
        empty.className = "color-picker-empty";
        empty.textContent = "读取数据后，将根据曲线数量自动生成颜色选择器。";
        box.appendChild(empty);
        return;
    }

    while (customColors.length < names.length) {
        customColors.push(randomColor(customColors.length));
    }

    customColors = customColors.slice(0, names.length);

    names.forEach((name, index) => {
        const item = document.createElement("div");
        item.className = "color-picker-item";

        const label = document.createElement("span");
        label.textContent = `曲线 ${index + 1}`;

        const input = document.createElement("input");
        input.type = "color";
        input.value = customColors[index];

        input.addEventListener("input", () => {
            customColors[index] = input.value;
            updateCustomColorsInput();
            pushHistory();
            drawPlot();
        });

        item.appendChild(label);
        item.appendChild(input);
        box.appendChild(item);
    });

    updateCustomColorsInput();
}

function updateCustomColorsInput() {
    const el = $("customColors");
    if (el) el.value = customColors.join(",");
}

function randomColor(i) {
    const palette = [
        "#253f5f",
        "#b24a3b",
        "#2f6f4e",
        "#7a4fa3",
        "#c47f1f",
        "#3b7ea1",
        "#8c564b",
        "#e377c2",
        "#17becf",
        "#bcbd22"
    ];

    return palette[i % palette.length];
}

function getTraceColor(index) {
    return customColors[index % customColors.length] || randomColor(index);
}
function getColorScale() {
    return getValue("colorScale", "Viridis");
}
function getContourShowLines() {
    return getValue("contourShowLines", "show") === "show";
}

function ensureContourLineSelector() {
    if ($("contourShowLines")) return;

    const contourPanel = $("mode-contour");
    if (!contourPanel) return;

    const wrapper = document.createElement("div");
    wrapper.className = "form-group";

    wrapper.innerHTML = `
        <label for="contourShowLines">等高线线条</label>
        <select id="contourShowLines">
            <option value="show">保留等高线</option>
            <option value="hide">去除等高线，只保留填色</option>
        </select>
        <p class="hint">
            选择“去除等高线”后，图中只显示连续填色色块，不显示黑色或彩色等高线线条。
        </p>
    `;

    const lineWidthInput = $("contourLineWidth");

    if (lineWidthInput && lineWidthInput.parentElement) {
        lineWidthInput.parentElement.insertAdjacentElement("afterend", wrapper);
    } else {
        contourPanel.appendChild(wrapper);
    }

    const el = $("contourShowLines");
    if (el) {
        el.addEventListener("change", drawPlot);
    }
}

function ensureColorScaleSelector() {
    if ($("colorScale")) return;

    const colorPickerList = $("colorPickerList");
    if (!colorPickerList) return;

    const parent = colorPickerList.parentElement;
    if (!parent) return;

    const wrapper = document.createElement("div");
    wrapper.className = "form-group";
    wrapper.style.marginTop = "12px";

    wrapper.innerHTML = `
        <label for="colorScale">热力图 / 等高线 / 三维色图</label>
        <select id="colorScale">
            <option value="Viridis">Viridis 科研绿紫</option>
            <option value="Plasma">Plasma 紫黄</option>
            <option value="Inferno">Inferno 黑红黄</option>
            <option value="Magma">Magma 黑紫黄</option>
            <option value="Cividis">Cividis 色盲友好</option>
            <option value="Jet">Jet 彩虹经典</option>
            <option value="Hot">Hot 热度图</option>
            <option value="Bluered">BlueRed 蓝红</option>
            <option value="RdBu">RdBu 红蓝发散</option>
            <option value="Rainbow">Rainbow 彩虹</option>
            <option value="Electric">Electric 电光</option>
            <option value="Earth">Earth 地形色</option>
            <option value="Portland">Portland 彩色</option>
            <option value="Picnic">Picnic 高对比</option>
        </select>
        <p class="hint">
            该色图用于热力图、等高线图、三维曲面图和三维散点色条。
        </p>
    `;

    const hiddenInput = $("customColors");

    if (hiddenInput) {
        parent.insertBefore(wrapper, hiddenInput);
    } else {
        parent.appendChild(wrapper);
    }

    const colorScale = $("colorScale");
    if (colorScale) {
        colorScale.addEventListener("change", drawPlot);
    }
}


/* =========================================================
   网格样式
========================================================= */

function applyGridStyleToAxis(axis, gridStyle, theme) {
    if (!axis) return;

    let gridColor = "#d7d0c4";
    let minorGridColor = "#ebe5da";

    if (theme === "dark") {
        gridColor = "#374151";
        minorGridColor = "#1f2937";
    }

    if (gridStyle === "none") {
        axis.showgrid = false;
        axis.zeroline = false;
        axis.minor = {
            showgrid: false
        };
        return;
    }

    if (gridStyle === "major") {
        axis.showgrid = true;
        axis.gridcolor = gridColor;
        axis.gridwidth = 1;
        axis.griddash = "solid";
        axis.zeroline = false;
        axis.minor = {
            showgrid: false
        };
        return;
    }

    if (gridStyle === "majorMinor") {
        axis.showgrid = true;
        axis.gridcolor = gridColor;
        axis.gridwidth = 1;
        axis.griddash = "solid";
        axis.zeroline = false;
        axis.minor = {
            showgrid: true,
            gridcolor: minorGridColor,
            gridwidth: 0.5
        };
        return;
    }

    if (gridStyle === "dash") {
        axis.showgrid = true;
        axis.gridcolor = gridColor;
        axis.gridwidth = 1;
        axis.griddash = "dash";
        axis.zeroline = false;
        axis.minor = {
            showgrid: false
        };
        return;
    }

    if (gridStyle === "paperLight") {
        axis.showgrid = true;
        axis.gridcolor = theme === "dark" ? "#263241" : "#eeeeee";
        axis.gridwidth = 0.8;
        axis.griddash = "solid";
        axis.zeroline = false;
        axis.minor = {
            showgrid: false
        };
    }
}

/* =========================================================
   智能坐标刻度
   根据数据范围自动生成有数字意义的刻度
========================================================= */


function applyTicksToAxis(axis, values, targetCount = 6) {
    if (!axis) return;

    /*
       log 轴的 tickvals 使用 log10 坐标，
       用线性数据的刻度去覆盖会整体错位，这里直接跳过。
    */
    if (axis.type === "log") return;

    const tickInfo = buildNiceTicks(values, targetCount);
    if (!tickInfo) return;

    axis.tickmode = tickInfo.tickmode;
    axis.tickvals = tickInfo.tickvals;
    axis.ticktext = tickInfo.ticktext;
}

function collectTraceValues(traces, prop, filterFn = null) {
    const values = [];

    traces.forEach(trace => {
        if (filterFn && !filterFn(trace)) return;

        if (Array.isArray(trace[prop])) {
            values.push(...finiteNumbers(trace[prop]));
        }
    });

    return values;
}

function applyMeaningfulTicks(layout, traces) {
    if (!layout || !Array.isArray(traces)) return;

    /*
       这些图型自己管理坐标轴（子图 domain、多轴、三元轴），
       不能再用统一刻度覆盖。
    */
    if (["heatmap", "subplot", "multi", "ternary", "density"].includes(currentMode)) {
        return;
    }

    /* 这些图型坐标轴由各自布局函数接管 */
    if (["polar", "pie", "parcoords", "clust", "func"].includes(currentMode)) {
        return;
    }

    /*
       二维图、拟合图、等高线图、统计图等普通 2D 图
    */
    if (currentMode !== "plot3d") {
        const xValues = collectTraceValues(traces, "x");
        const yValues = collectTraceValues(traces, "y", trace => trace.yaxis !== "y2");
        const y2Values = collectTraceValues(traces, "y", trace => trace.yaxis === "y2");

        if (layout.xaxis) {
            applyTicksToAxis(layout.xaxis, xValues, 7);
        }

        if (layout.yaxis) {
            applyTicksToAxis(layout.yaxis, yValues, 7);
        }

        if (layout.yaxis2 && y2Values.length) {
            applyTicksToAxis(layout.yaxis2, y2Values, 7);
        }

        return;
    }

    /*
       三维图
    */
    if (currentMode === "plot3d" && layout.scene) {
        const xValues = collectTraceValues(traces, "x");
        const yValues = collectTraceValues(traces, "y");
        const zValues = collectTraceValues(traces, "z");

        if (layout.scene.xaxis) {
            applyTicksToAxis(layout.scene.xaxis, xValues, 6);
        }

        if (layout.scene.yaxis) {
            applyTicksToAxis(layout.scene.yaxis, yValues, 6);
        }

        if (layout.scene.zaxis) {
            applyTicksToAxis(layout.scene.zaxis, zValues, 6);
        }
    }
}

/* =========================================================
   布局
========================================================= */

function getBaseLayout() {
    const theme = getValue("theme", "paper");
    const fontSize = getNumber("fontSize", 15);
    const gridStyle = getValue("gridStyle", "none");

    let paperBg = "#ffffff";
    let plotBg = "#ffffff";
    let fontColor = "#111827";
    let axisColor = "#111827";

    if (theme === "dark") {
        paperBg = "#111827";
        plotBg = "#111827";
        fontColor = "#f9fafb";
        axisColor = "#f9fafb";
    }

    if (theme === "presentation") {
        fontColor = "#0f172a";
        axisColor = "#0f172a";
    }

    const layout = {
        title: {
            text: sanitizeHtmlLabel(getValue("plotTitle", "Scientific Plot")),
            font: {
                size: fontSize + 8,
                color: fontColor
            },

            /*
               用 paper 坐标定位，才能自由拖动（拖动位移叠加在 titleOffset 上）
            */
            xref: "paper",
            yref: "paper",
            x: clampNumber(TITLE_BASE.x + titleOffset.x, -0.15, 1.15),
            y: clampNumber(TITLE_BASE.y + titleOffset.y, -0.15, 1.25),
            xanchor: "center",
            yanchor: "bottom"
        },

        paper_bgcolor: paperBg,
        plot_bgcolor: plotBg,

        font: {
            family: getFontStack(),
            size: fontSize,
            color: fontColor
        },

        margin: {
            l: 85,
            r: 85,
            t: 90,
            b: 80
        },

        xaxis: {
            title: {
                text: sanitizeHtmlLabel(getValue("xTitle", "X"))
            },
            type: getValue("xScale", "linear"),
            showline: true,
            linewidth: 1.5,
            linecolor: axisColor,
            mirror: true,
            zeroline: false,
            ticks: "inside",
            ticklen: 6,
            tickwidth: 1.2,
            tickcolor: axisColor,
            showticklabels: true
        },

        yaxis: {
            title: {
                text: sanitizeHtmlLabel(getValue("yTitle", "Y"))
            },
            type: getValue("yScale", "linear"),
            showline: true,
            linewidth: 1.5,
            linecolor: axisColor,
            mirror: true,
            zeroline: false,
            ticks: "inside",
            ticklen: 6,
            tickwidth: 1.2,
            tickcolor: axisColor,
            showticklabels: true
        },
        showlegend: true, 
        legend: {
    x: legendPosition.x,
    y: legendPosition.y,
    xanchor: legendPosition.xanchor,
    yanchor: legendPosition.yanchor,

    bgcolor: theme === "dark"
        ? "rgba(17,24,39,0.85)"
        : "rgba(255,255,255,0.88)",

    bordercolor: theme === "dark" ? "#94a3b8" : "#8b8578",
    borderwidth: 1,

    font: {
        size: fontSize,
        color: fontColor
    },

    orientation: "v",
    traceorder: "normal"
},

        hovermode: "closest",

        /* 默认拖动 = 平移图形内容（3D 场景仍是旋转） */
        dragmode: currentMode === "plot3d" ? "orbit" : "pan"
    };

    /* 柱状堆叠/分组 */
    if (currentMode === "xy" && getValue("xyType", "lines") === "bar") {
        layout.barmode = getValue("xyBarMode", "group");
    }

    applyGridStyleToAxis(layout.xaxis, gridStyle, theme);
    applyGridStyleToAxis(layout.yaxis, gridStyle, theme);

    return layout;
}

function getPlotConfig() {
    return {
        responsive: true,
        displaylogo: false,
        scrollZoom: true,
        editable: true,
        edits: {
            legendPosition: true
        },
        modeBarButtonsToRemove: ["lasso2d", "select2d"]
    };
}

function bindLegendDragPersistence(plotEl) {
    if (!plotEl || plotEl.__legendDragBound) return;

    /* 某些环境（或 Plotly 版本）不提供事件接口，直接跳过即可 */
    if (typeof plotEl.on !== "function") return;

    plotEl.__legendDragBound = true;

    plotEl.on("plotly_relayout", ev => {
        if (
            ev["legend.x"] !== undefined ||
            ev["legend.y"] !== undefined ||
            ev["legend.xanchor"] !== undefined ||
            ev["legend.yanchor"] !== undefined
        ) {
            legendPosition = {
                x: ev["legend.x"] ?? legendPosition.x,
                y: ev["legend.y"] ?? legendPosition.y,
                xanchor: ev["legend.xanchor"] ?? legendPosition.xanchor,
                yanchor: ev["legend.yanchor"] ?? legendPosition.yanchor
            };
        }
    });
}

/* =========================================================
   trace 构建：二维图
========================================================= */

/* 成对取 (x, y, err)，保证三个数组严格对齐 */
function getPairedWithError(xName, yName, errName) {
    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const ei = errName ? columnIndex(errName) : -1;

    const x = [], y = [], e = [];

    if (xi < 0 || yi < 0) return { x, y, e };

    dataRows.forEach(row => {
        /* 空 / 空白单元格不算 0，直接丢弃该行 */
        if (!isValidCell(row[xi]) || !isValidCell(row[yi])) return;

        const xv = Number(row[xi]);
        const yv = Number(row[yi]);

        if (!Number.isFinite(xv) || !Number.isFinite(yv)) return;

        let ev = 0;
        if (ei >= 0) {
            const t = Number(row[ei]);
            ev = Number.isFinite(t) ? Math.abs(t) : 0;
        }

        x.push(xv);
        y.push(yv);
        e.push(ev);
    });

    return { x, y, e };
}

/*
    分类 X 判定（仅 xy 模式）：
    所选 X 列中「非空且非有限数值」的占比超过 30% 时，
    按原始字符串作为 categorical x 使用。
*/
function isCategoricalXColumn(xName) {
    const xi = columnIndex(xName);
    if (xi < 0 || !dataRows.length) return false;

    let valid = 0;
    let nonNumeric = 0;

    dataRows.forEach(row => {
        if (!isValidCell(row[xi])) return;

        valid++;
        if (!Number.isFinite(Number(row[xi]))) nonNumeric++;
    });

    if (!valid) return false;

    return nonNumeric / valid > 0.3;
}

/*
    分类 X 配对取数：不过滤行，x 保留原始字符串；
    y 仍取数值，空 / 无效 y 的行跳过。接口与 getPairedWithError 一致。
*/
function getPairedCategorical(xName, yName, errName) {
    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const ei = errName ? columnIndex(errName) : -1;

    const x = [], y = [], e = [];

    if (xi < 0 || yi < 0) return { x, y, e };

    dataRows.forEach(row => {
        if (!isValidCell(row[xi])) return;

        if (!isValidCell(row[yi])) return;

        const yv = Number(row[yi]);
        if (!Number.isFinite(yv)) return;

        let ev = 0;
        if (ei >= 0) {
            const t = Number(row[ei]);
            ev = Number.isFinite(t) ? Math.abs(t) : 0;
        }

        x.push(String(row[xi]).trim());
        y.push(yv);
        e.push(ev);
    });

    return { x, y, e };
}


function buildXYTraces() {
    if (columns.length < 2) return [];

    const xName = columns[0];
    const yNames = columns.slice(1);
    const typeValue = getValue("xyType", "lines");
    const lineWidth = getNumber("lineWidth", 2);
    const markerSize = getNumber("markerSize", 7);
    const errName = getValue("xyErrCol", "");
    const bandMode = getValue("xyBandMode", "off");
    const bubbleName = getValue("xyBubbleCol", "");

    /*
       分类 X 支持：X 列以文本为主时按分类轴绘制，
       各分支改用 getPairedCategorical 取数（不过滤行，y 仍取数值）。
    */
    const xIsCat = isCategoricalXColumn(xName);

    /* 各分支统一按当前模式取配对数据 */
    const takePair = (yName, withErr = true) => {
        if (xIsCat) return getPairedCategorical(xName, yName, withErr ? errName : "");
        return withErr
            ? getPairedWithError(xName, yName, errName)
            : getPairedColumnData(xName, yName);
    };

    /* 气泡大小列的范围，用于归一化 */
    let bubbleMin = 0;
    let bubbleMax = 1;

    if (typeValue === "bubble" && bubbleName) {
        const vals = getColumnData(bubbleName);
        if (vals.length) {
            bubbleMin = Math.min(...vals);
            bubbleMax = Math.max(...vals);
        }
    }

    const traces = [];

    yNames.forEach((yName, index) => {
        const color = getTraceColor(index);
        const label = getDisplayTraceName(index, yName);

        /* ---------- 误差带：同 X 重复行统计 ---------- */
        if (bandMode === "std") {
            const pair = takePair(yName, false);

            if (!pair.x.length) return;

            const st = groupStatsByX(pair.x, pair.y);

            const upper = st.mean.map((m, i) => m + st.sd[i]);
            const lower = st.mean.map((m, i) => m - st.sd[i]);

            /* 上限（透明），下限用 tonexty 填充 */
            traces.push({
                type: "scatter",
                mode: "lines",
                x: st.xs,
                y: upper,
                name: label + " 上限",
                line: { width: 0, color },
                hoverinfo: "skip",
                showlegend: false
            });

            traces.push({
                type: "scatter",
                mode: "lines",
                x: st.xs,
                y: lower,
                name: label + " 下限",
                line: { width: 0, color },
                fill: "tonexty",
                fillcolor: hexToRgba(color, 0.22),
                hoverinfo: "skip",
                showlegend: false
            });

            traces.push({
                type: "scatter",
                mode: "lines",
                x: st.xs,
                y: st.mean,
                name: label,
                line: { width: lineWidth, color }
            });

            return;
        }

        /* ---------- 柱状 ---------- */
        if (typeValue === "bar") {
            const pair = takePair(yName);

            const trace = {
                type: "bar",
                x: pair.x,
                y: pair.y,
                name: label,
                marker: { color }
            };

            if (errName && pair.e.some(v => v > 0)) {
                trace.error_y = {
                    type: "data",
                    array: pair.e,
                    visible: true,
                    color: getValue("theme") === "dark" ? "#cbd5e1" : "#4b5563",
                    thickness: 1.1,
                    width: 3
                };
            }

            traces.push(trace);
            return;
        }

        /* ---------- 气泡 ---------- */
        if (typeValue === "bubble") {
            const pair = takePair(yName);

            let sizes;

            if (bubbleName) {
                const bi = columnIndex(bubbleName);
                const xi = columnIndex(xName);
                const yi = columnIndex(yName);
                sizes = [];

                dataRows.forEach(row => {
                    /*
                       与上方配对取数保持同一套行筛选条件，
                       保证 sizes 与 pair.x / pair.y 严格对齐。
                    */
                    const accepted = xIsCat
                        ? isValidCell(row[xi]) && isValidCell(row[yi]) &&
                          Number.isFinite(Number(row[yi]))
                        : isValidCell(row[xi]) && isValidCell(row[yi]) &&
                          Number.isFinite(Number(row[xi])) &&
                          Number.isFinite(Number(row[yi]));

                    if (!accepted) return;

                    const bv = Number(row[bi]);
                    const t = bubbleMax > bubbleMin
                        ? (Number.isFinite(bv) ? (bv - bubbleMin) / (bubbleMax - bubbleMin) : 0)
                        : 0.5;

                    sizes.push(8 + 34 * Math.max(0, Math.min(1, t)));
                });
            } else {
                sizes = pair.x.map(() => markerSize + 6);
            }

            traces.push({
                type: "scatter",
                mode: "markers",
                x: pair.x,
                y: pair.y,
                name: label,
                marker: {
                    size: sizes,
                    color,
                    opacity: 0.78,
                    line: { width: 1, color: "#ffffff" }
                }
            });
            return;
        }

        /* ---------- 其余：曲线 / 散点 / 面积 / 阶梯 / 平滑 / 误差棒 ---------- */
        const pair = takePair(yName);

        let mode = "lines";
        const line = { width: lineWidth, color };

        if (typeValue === "markers") mode = "markers";
        else if (typeValue === "lines+markers") mode = "lines+markers";
        else if (typeValue === "errorbar") mode = "markers";
        else if (typeValue === "step") { mode = "lines"; line.shape = "hv"; }
        else if (typeValue === "spline") { mode = "lines"; line.shape = "spline"; }
        else if (typeValue === "area") { mode = "lines"; }

        const trace = {
            type: "scatter",
            mode,
            x: pair.x,
            y: pair.y,
            name: label,
            line,
            marker: { size: markerSize, color }
        };

        if (typeValue === "area") {
            trace.fill = "tozeroy";
            trace.fillcolor = hexToRgba(color, 0.25);
        }

        if (errName && pair.e.some(v => v > 0)) {
            trace.error_y = {
                type: "data",
                array: pair.e,
                visible: true,
                color,
                thickness: 1.2,
                width: 4
            };
        }

        traces.push(trace);
    });

    return traces;
}


/* =========================================================
   trace 构建：双 Y 轴
========================================================= */

function buildDualTraces() {
    const xName = getValue("dualX") || columns[0];
    const leftNames = selectedValues("dualLeft");
    const rightNames = selectedValues("dualRight");

    const lineWidth = getNumber("lineWidth", 2);
    const markerSize = getNumber("markerSize", 7);

    const traces = [];
    let index = 0;

    leftNames.forEach(yName => {
        const pair = getPairedColumnData(xName, yName);
        const color = getTraceColor(index);

        traces.push({
            type: "scatter",
            mode: "lines+markers",
            x: pair.x,
            y: pair.y,
            name: getDisplayTraceName(index, yName),
            yaxis: "y",
            line: {
                width: lineWidth,
                color
            },
            marker: {
                size: markerSize,
                color
            }
        });

        index++;
    });

    rightNames.forEach(yName => {
        const pair = getPairedColumnData(xName, yName);
        const color = getTraceColor(index);

        traces.push({
            type: "scatter",
            mode: "lines+markers",
            x: pair.x,
            y: pair.y,
            name: getDisplayTraceName(index, yName),
            yaxis: "y2",
            line: {
                width: lineWidth,
                dash: "dash",
                color
            },
            marker: {
                size: markerSize,
                color
            }
        });

        index++;
    });

    return traces;
}


function buildFitAnnotation(layout, fontSize, theme) {
    if (!lastFitInfo) return [];

    const { equation, r2 } = lastFitInfo;

    const r2Text = Number.isFinite(r2) ? r2.toFixed(4) : "—";

    const bg = theme === "dark"
        ? "rgba(17,24,39,0.82)"
        : "rgba(255,255,255,0.88)";

    const border = theme === "dark" ? "#94a3b8" : "#d8d3c8";

    return [
        {
            xref: "paper",
            yref: "paper",
            x: 0.015,
            y: 0.985,
            xanchor: "left",
            yanchor: "top",
            text: `${equation}<br>R<sup>2</sup> = ${r2Text}`,
            showarrow: false,
            align: "left",
            font: {
                size: Math.max(fontSize - 2, 9),
                color: layout.font.color
            },
            bgcolor: bg,
            bordercolor: border,
            borderwidth: 1,
            borderpad: 7
        }
    ];
}


function buildFitTraces() {
    const xName = getValue("fitX") || columns[0];
    const yName = getValue("fitY") || columns[1];
    const degree = getNumber("fitDegree", 1);
    const modelKey = getValue("fitModel", "poly");
    const showResidual = getValue("fitResidual", "off") === "on";

    const pair = getPairedColumnData(xName, yName);
    let x = pair.x;
    let y = pair.y;

    if (x.length < 3) return [];

    let predict;
    let r2 = NaN;
    let equation = "";
    let fitLabel = "";

    if (modelKey === "poly" || modelKey === "linear") {
        const deg = modelKey === "linear" ? 1 : degree;

        if (x.length < deg + 1) return [];

        let coeffs;

        try {
            coeffs = polynomialFit(x, y, deg);
        } catch (err) {
            /* 矩阵奇异等拟合失败：提示而不是让整次绘制崩溃 */
            setStatus("拟合失败：" + err.message);
            return [];
        }

        r2 = computeR2(x, y, coeffs);
        predict = v => evalPolynomial(coeffs, v);
        equation = formatPolynomialEquation(coeffs);
        fitLabel = deg === 1 ? "线性拟合" : `${deg} 阶拟合`;

        lastFitInfo = { coeffs, degree: deg, r2, xName, yName, equation };
    } else {
        const res = fitNonlinear(x, y, modelKey);
        if (!res) return [];

        /* 对数/幂律会丢弃 x<=0 的点，后续用过滤后的数据 */
        x = res.x;
        y = res.y;
        r2 = res.r2;
        predict = res.predict;
        equation = res.equation;
        fitLabel = modelKey === "exp" ? "指数拟合"
            : modelKey === "log" ? "对数拟合"
            : modelKey === "power" ? "幂律拟合"
            : modelKey === "gauss" ? "高斯拟合" : "洛伦兹拟合";

        lastFitInfo = { params: res.params, r2, xName, yName, equation };
    }

    const minX = Math.min(...x);
    const maxX = Math.max(...x);

    const fitX = [];
    const fitY = [];

    for (let i = 0; i < 240; i++) {
        const xv = minX + (maxX - minX) * i / 239;
        fitX.push(xv);
        fitY.push(predict(xv));
    }

    const traces = [
        {
            type: "scatter",
            mode: "markers",
            x,
            y,
            name: getDisplayTraceName(0, yName),
            marker: {
                size: getNumber("markerSize", 7),
                color: getTraceColor(0)
            }
        },
        {
            type: "scatter",
            mode: "lines",
            x: fitX,
            y: fitY,
            name: getDisplayTraceName(1, fitLabel),
            line: {
                width: getNumber("lineWidth", 2.5),
                color: getTraceColor(1)
            }
        }
    ];

    /* 残差子图：yaxis2 */
    if (showResidual) {
        const rx = x;
        const ry = x.map((v, i) => y[i] - predict(v));

        traces.push({
            type: "scatter",
            mode: "markers",
            x: rx,
            y: ry,
            name: "残差",
            yaxis: "y2",
            marker: {
                size: Math.max(4, getNumber("markerSize", 7) - 2),
                color: getTraceColor(2)
            }
        });

        traces.push({
            type: "scatter",
            mode: "lines",
            x: [minX, maxX],
            y: [0, 0],
            name: "零线",
            yaxis: "y2",
            line: { width: 1, dash: "dash", color: "#9ca3af" },
            showlegend: false,
            hoverinfo: "skip"
        });
    }

    return traces;
}


/* =========================================================
   统计图
========================================================= */

function buildStatTraces() {
    const statType = getValue("statType", "histogram");

    if (statType === "ecdf") return buildEcdfTraces();

    const names = selectedValues("statCols");

    return names.map((name, index) => {
        const values = getColumnData(name);
        const color = getTraceColor(index);

        if (statType === "histogram") {
            return {
                type: "histogram",
                x: values,
                nbinsx: getNumber("bins", 30),
                name: getDisplayTraceName(index, name),
                marker: {
                    color
                },
                opacity: 0.75
            };
        }

        if (statType === "box") {
            return {
                type: "box",
                y: values,
                name: getDisplayTraceName(index, name),
                marker: {
                    color
                },
                boxpoints: "outliers"
            };
        }

        return {
            type: "violin",
            y: values,
            name: getDisplayTraceName(index, name),
            line: {
                color
            },
            meanline: {
                visible: true
            },
            box: {
                visible: true
            }
        };
    });
}

/* 累积分布：ECDF */
function buildEcdfTraces() {
    const names = selectedValues("statCols");

    return names.map((name, index) => {
        const values = getColumnData(name).slice().sort((a, b) => a - b);
        const color = getTraceColor(index);

        const ys = values.map((_, i) => (i + 1) / values.length);

        return {
            type: "scatter",
            mode: "lines",
            x: values,
            y: ys,
            name: getDisplayTraceName(index, name),
            line: { width: getNumber("lineWidth", 2), color, shape: "hv" }
        };
    });
}


/* =========================================================
   热力图 / 等高线辅助
========================================================= */


function buildGridData(xName, yName, zName, size) {
    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const zi = columnIndex(zName);

    const points = [];

    dataRows.forEach(row => {
        if (!isValidCell(row[xi]) || !isValidCell(row[yi]) || !isValidCell(row[zi])) return;

        const x = Number(row[xi]);
        const y = Number(row[yi]);
        const z = Number(row[zi]);

        if (Number.isFinite(x) && Number.isFinite(y) && Number.isFinite(z)) {
            points.push({ x, y, z });
        }
    });

    if (!points.length) {
        return {
            xGrid: [],
            yGrid: [],
            zGrid: [],
            xLabels: [],
            yLabels: [],
            isMatrixGrid: false
        };
    }

    const uniqueX = Array.from(new Set(points.map(p => p.x))).sort((a, b) => a - b);
    const uniqueY = Array.from(new Set(points.map(p => p.y))).sort((a, b) => a - b);

    const expectedCount = uniqueX.length * uniqueY.length;

    /*
       情况 1：
       原始数据本身就是完整矩阵。
       例如：
       6 个带隙 × 6 个厚度 = 36 个点。

       此时直接生成 6 × 6 矩阵，不再插值。
    */
    if (expectedCount === points.length) {
        const zGrid = uniqueY.map(yVal => {
            return uniqueX.map(xVal => {
                const p = points.find(item => item.x === xVal && item.y === yVal);
                return p ? p.z : null;
            });
        });

        return {
            xGrid: uniqueX,
            yGrid: uniqueY,
            zGrid,
            xLabels: uniqueX.map(v => String(v)),
            yLabels: uniqueY.map(v => String(v)),
            isMatrixGrid: true
        };
    }

    /*
       情况 2：
       原始数据不是完整矩阵时，才使用近邻插值。
       但热力图后续仍然会用序号坐标来保证色块是正方形。
    */
    const minX = Math.min(...points.map(p => p.x));
    const maxX = Math.max(...points.map(p => p.x));
    const minY = Math.min(...points.map(p => p.y));
    const maxY = Math.max(...points.map(p => p.y));

    const xGrid = [];
    const yGrid = [];
    const zGrid = [];

    for (let i = 0; i < size; i++) {
        xGrid.push(minX + (maxX - minX) * i / (size - 1));
        yGrid.push(minY + (maxY - minY) * i / (size - 1));
    }

    for (let j = 0; j < size; j++) {
        const row = [];

        for (let i = 0; i < size; i++) {
            const gx = xGrid[i];
            const gy = yGrid[j];

            let best = points[0];
            let bestDist = Infinity;

            points.forEach(p => {
                const d = Math.pow(p.x - gx, 2) + Math.pow(p.y - gy, 2);

                if (d < bestDist) {
                    bestDist = d;
                    best = p;
                }
            });

            row.push(best.z);
        }

        zGrid.push(row);
    }

    return {
        xGrid,
        yGrid,
        zGrid,
        xLabels: xGrid.map(v => Number(v).toPrecision(4)),
        yLabels: yGrid.map(v => Number(v).toPrecision(4)),
        isMatrixGrid: false
    };
}

function buildHeatmapTraces() {
    const xName = getValue("heatX") || columns[0];
    const yName = getValue("heatY") || columns[1];
    const zName = getValue("heatZ") || columns[2];

    const grid = buildGridData(xName, yName, zName, getNumber("gridSize", 45));

    /*
       为了让热力图色块在图片中必须是正方形，
       这里不直接用真实 X/Y 数值作为坐标，
       而是用 0,1,2,3... 作为等间距坐标。

       真实 X/Y 数值通过 ticktext 显示在坐标轴上。
    */
    const xIndex = grid.xGrid.map((_, i) => i);
    const yIndex = grid.yGrid.map((_, i) => i);

    const customdata = grid.zGrid.map((row, j) => {
        return row.map((_, i) => {
            return [
                grid.xLabels[i],
                grid.yLabels[j]
            ];
        });
    });

    lastHeatmapGridMeta = {
        xIndex,
        yIndex,
        xLabels: grid.xLabels,
        yLabels: grid.yLabels,
        xName,
        yName,
        zName
    };

    return [
        {
            type: "heatmap",
            x: xIndex,
            y: yIndex,
            z: grid.zGrid,

            colorscale: getColorScale(),
            zsmooth: false,

            xgap: 0,
            ygap: 0,

            customdata,

            hovertemplate:
                `${sanitizeHtmlLabel(xName)}: %{customdata[0]}<br>` +
                `${sanitizeHtmlLabel(yName)}: %{customdata[1]}<br>` +
                `${sanitizeHtmlLabel(zName)}: %{z}<extra></extra>`,

            colorbar: {
                title: {
                    text: sanitizeHtmlLabel(getValue("zTitle", zName))
                }
            },

            name: getDisplayTraceName(0, zName)
        }
    ];
}

function applySquareHeatmapLayout(layout) {
    if (!lastHeatmapGridMeta) return;

    const meta = lastHeatmapGridMeta;

    layout.xaxis.tickmode = "array";
    layout.xaxis.tickvals = meta.xIndex;
    layout.xaxis.ticktext = meta.xLabels;
    layout.xaxis.range = [
        -0.5,
        meta.xIndex.length - 0.5
    ];

    layout.yaxis.tickmode = "array";
    layout.yaxis.tickvals = meta.yIndex;
    layout.yaxis.ticktext = meta.yLabels;
    layout.yaxis.range = [
        -0.5,
        meta.yIndex.length - 0.5
    ];

    /*
       关键：锁定 y 轴和 x 轴比例。
       因为现在 X/Y 都是 0,1,2,3... 等距坐标，
       所以 scaleanchor 后每个色块就是正方形。
    */
    layout.yaxis.scaleanchor = "x";
    layout.yaxis.scaleratio = 1;

    layout.xaxis.constrain = "domain";
    layout.yaxis.constrain = "domain";

    layout.xaxis.title = {
        text: sanitizeHtmlLabel(getValue("xTitle", meta.xName))
    };

    layout.yaxis.title = {
        text: sanitizeHtmlLabel(getValue("yTitle", meta.yName))
    };
}

function buildContourTraces() {
    const xName = getValue("contourX") || columns[0];
    const yName = getValue("contourY") || columns[1];
    const zName = getValue("contourZ") || columns[2];

    const grid = buildGridData(
        xName,
        yName,
        zName,
        getNumber("contourGridSize", 45)
    );

    const showContourLines = getContourShowLines();

    return [
        {
            type: "contour",
            x: grid.xGrid,
            y: grid.yGrid,
            z: grid.zGrid,

            colorscale: getColorScale(),

            contours: {
                coloring: "heatmap",

                /*
                   true  = 保留等高线线条
                   false = 去除等高线线条，只保留填色
                */
                showlines: showContourLines
            },

            line: {
                width: showContourLines ? getNumber("contourLineWidth", 1.2) : 0
            },

            colorbar: {
                title: sanitizeHtmlLabel(getValue("zTitle", zName))
            },

            name: getDisplayTraceName(0, zName)
        }
    ];
}

/* =========================================================
   曲面网格
   ---------------------------------------------------------
   完整矩阵：直接出网格；开启平滑时用双线性升采样加密
   散乱点  ：反距离加权（IDW）插值，避免最近邻的阶梯块
   ========================================================= */

/* 双线性升采样：把稀疏矩阵加密到 nx × ny */

function buildSurfaceGrid(xName, yName, zName, size, smooth) {
    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const zi = columnIndex(zName);

    const points = [];

    dataRows.forEach(row => {
        if (!isValidCell(row[xi]) || !isValidCell(row[yi]) || !isValidCell(row[zi])) return;

        const x = Number(row[xi]);
        const y = Number(row[yi]);
        const z = Number(row[zi]);

        if (Number.isFinite(x) && Number.isFinite(y) && Number.isFinite(z)) {
            points.push({ x, y, z });
        }
    });

    if (!points.length) {
        return { xGrid: [], yGrid: [], zGrid: [], isMatrix: false };
    }

    const ux = uniqueSortedNumbers(points.map(p => p.x));
    const uy = uniqueSortedNumbers(points.map(p => p.y));
    const isMatrix = ux.length * uy.length === points.length;

    const n = Math.max(12, Math.min(160, Math.round(size) || 60));

    if (isMatrix) {
        const zRows = uy.map(yv =>
            ux.map(xv => {
                const hit = points.find(p => p.x === xv && p.y === yv);
                return hit ? hit.z : NaN;
            })
        );

        if (!smooth) {
            return { xGrid: ux, yGrid: uy, zGrid: zRows, isMatrix: true };
        }

        /* 只加密、不降采样 */
        const nx = Math.max(ux.length, Math.min(n, 120));
        const ny = Math.max(uy.length, Math.min(n, 120));
        const r = bilinearResample(ux, uy, zRows, nx, ny);

        return { xGrid: r.xGrid, yGrid: r.yGrid, zGrid: r.zGrid, isMatrix: true };
    }

    /* 散乱点：一律用 IDW，否则会出现阶梯块 */
    const r = idwResample(points, n, n, 2);

    return { xGrid: r.xGrid, yGrid: r.yGrid, zGrid: r.zGrid, isMatrix: false };
}


/* =========================================================
   多 Y 轴（最多 4 条轴）
========================================================= */

function buildMultiTraces() {
    const xName = getValue("multiX") || columns[0];
    const names = selectedValues("multiCols").slice(0, 4);
    const lineWidth = getNumber("lineWidth", 2);
    const markerSize = getNumber("markerSize", 7);
    const axisIds = ["y", "y2", "y3", "y4"];

    const traces = [];

    names.forEach((yName, i) => {
        const pair = getPairedColumnData(xName, yName);
        const color = getTraceColor(i);

        traces.push({
            type: "scatter",
            mode: "lines+markers",
            x: pair.x,
            y: pair.y,
            name: getDisplayTraceName(i, yName),
            yaxis: axisIds[i],
            line: { width: lineWidth, color },
            marker: { size: markerSize, color }
        });
    });

    return traces;
}

/* 生成多 Y 轴的 layout（yaxis2 / yaxis3 / yaxis4） */
function applyMultiAxisLayout(layout, names) {
    const theme = getValue("theme", "paper");
    const allRight = getValue("multiStyle", "auto") === "right";

    /* trace 用 y2/y3/y4，layout 键必须是 yaxis2/yaxis3/yaxis4 */
    const layoutKeys = ["yaxis", "yaxis2", "yaxis3", "yaxis4"];

    /*
       auto  ：第 1 条在左侧，其余依次右侧外移
       right ：全部在右侧，从左到右依次排开
    */
    const positions = allRight ? [1.0, 1.12, 1.24, 1.36] : [null, 1.0, 1.10, 1.20];

    names.forEach((yName, i) => {
        const key = layoutKeys[i];
        const traceColor = getTraceColor(i);

        /* 自动模式下第一条留在左侧 */
        if (i === 0 && !allRight) {
            layout.yaxis.title = { text: sanitizeHtmlLabel(yName) };
            layout.yaxis.tickfont = { color: traceColor };
            layout.yaxis.linecolor = traceColor;
            layout.yaxis.color = traceColor;
            layout.yaxis.title.font = { color: traceColor };
            return;
        }

        const axis = {
            title: {
                text: sanitizeHtmlLabel(yName),
                font: { color: traceColor }
            },
            side: "right",
            position: positions[i],
            showline: true,
            linewidth: 1.5,
            linecolor: traceColor,
            tickfont: { color: traceColor },
            zeroline: false,
            ticks: "inside",
            ticklen: 5,
            tickcolor: traceColor,
            showticklabels: true
        };

        if (i === 0) {
            /* 全部右侧：主轴自身改为右侧 */
            layout.yaxis = Object.assign({}, layout.yaxis, axis);
        } else {
            axis.overlaying = "y";
            axis.anchor = "free";
            layout[key] = axis;
            applyGridStyleToAxis(layout[key], "none", theme);
        }
    });

    /* 右侧外扩边距，给外移的轴腾位置 */
    layout.margin.r = allRight ? 150 : 110;
}

/* =========================================================
   多子图
========================================================= */

function buildSubplotTraces() {
    const xName = getValue("subX") || columns[0];
    const names = selectedValues("subCols").slice(0, 4);
    const lineWidth = getNumber("lineWidth", 2);
    const markerSize = getNumber("markerSize", 7);

    const traces = [];

    names.forEach((yName, i) => {
        const pair = getPairedColumnData(xName, yName);
        const color = getTraceColor(i);
        const suffix = i === 0 ? "" : String(i + 1);

        traces.push({
            type: "scatter",
            mode: "lines+markers",
            x: pair.x,
            y: pair.y,
            name: getDisplayTraceName(i, yName),
            xaxis: "x" + suffix,
            yaxis: "y" + suffix,
            line: { width: lineWidth, color },
            marker: { size: markerSize, color }
        });
    });

    return traces;
}

/* 根据数量/排布计算每个子图的 domain */
function applySubplotLayout(layout, names) {
    const n = Math.max(1, names.length);
    const mode = getValue("subLayout", "auto");
    const shareY = getValue("subShareY", "off") === "on";

    let cols, rows;

    if (mode === "1x2") { rows = 1; cols = 2; }
    else if (mode === "2x1") { rows = 2; cols = 1; }
    else if (mode === "2x2") { rows = 2; cols = 2; }
    else {
        if (n <= 1) { rows = 1; cols = 1; }
        else if (n === 2) { rows = 1; cols = 2; }
        else if (n === 3) { rows = 2; cols = 2; }
        else { rows = 2; cols = 2; }
    }

    const gapX = 0.10;
    const gapY = 0.13;
    const cellW = (1 - gapX * (cols - 1)) / cols;
    const cellH = (1 - gapY * (rows - 1)) / rows;

    const originalY = layout.yaxis;
    const originalX = layout.xaxis;

    names.forEach((yName, i) => {
        const r = Math.floor(i / cols);
        const c = i % cols;

        const x0 = c * (cellW + gapX);
        const y1 = 1 - r * (cellH + gapY);
        const y0 = y1 - cellH;

        const xId = i === 0 ? "xaxis" : "xaxis" + (i + 1);
        const yId = i === 0 ? "yaxis" : "yaxis" + (i + 1);

        const base = i === 0
            ? Object.assign({}, originalX)
            : Object.assign({}, originalX);

        layout[xId] = {
            domain: [x0, x0 + cellW],
            title: { text: "" },
            showline: true,
            linewidth: 1.2,
            linecolor: layout.font.color,
            mirror: true,
            zeroline: false,
            ticks: "inside",
            ticklen: 5,
            type: getValue("xScale", "linear"),
            showticklabels: r === rows - 1
        };

        layout[yId] = {
            domain: [y0, y1],
            title: { text: sanitizeHtmlLabel(yName), font: { color: getTraceColor(i) } },
            showline: true,
            linewidth: 1.2,
            linecolor: layout.font.color,
            mirror: true,
            zeroline: false,
            ticks: "inside",
            ticklen: 5,
            type: getValue("yScale", "linear"),
            tickfont: { color: getTraceColor(i) }
        };

        if (shareY && i > 0) {
            layout[yId].matches = "y";
        }

        applyGridStyleToAxis(layout[xId], getValue("gridStyle", "none"), getValue("theme", "paper"));
        applyGridStyleToAxis(layout[yId], getValue("gridStyle", "none"), getValue("theme", "paper"));
    });

    /* 子图不需要整图标题占位，收紧上边距 */
    layout.margin.t = 70;
}

/* =========================================================
   密度图（二维直方图 / 六边形分箱）
========================================================= */

function buildDensityTraces() {
    const xName = getValue("densX") || columns[0];
    const yName = getValue("densY") || columns[1];
    const kind = getValue("densType", "hist2d");
    const bins = Math.max(5, Math.min(120, getNumber("densBins", 30)));

    const pair = getPairedColumnData(xName, yName);

    if (!pair.x.length) return [];

    const colorbar = {
        title: { text: sanitizeHtmlLabel(getValue("zTitle", "数量")) }
    };

    if (kind === "hist2d" || kind === "hist2dcontour") {
        const isContour = kind === "hist2dcontour";

        return [{
            type: isContour ? "histogram2dcontour" : "histogram2d",
            x: pair.x,
            y: pair.y,
            nbinsx: bins,
            nbinsy: bins,
            colorscale: getColorScale(),
            colorbar,
            contours: isContour ? { showlines: true, coloring: "heatmap" } : undefined,
            name: getDisplayTraceName(0, yName),
            hovertemplate: `${sanitizeHtmlLabel(xName)}: %{x}<br>${sanitizeHtmlLabel(yName)}: %{y}<br>数量: %{z}<extra></extra>`
        }];
    }

    /* ---------- 六边形分箱（自行分箱后画 hexagon 点） ---------- */
    let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;

    for (let i = 0; i < pair.x.length; i++) {
        if (pair.x[i] < minX) minX = pair.x[i];
        if (pair.x[i] > maxX) maxX = pair.x[i];
        if (pair.y[i] < minY) minY = pair.y[i];
        if (pair.y[i] > maxY) maxY = pair.y[i];
    }

    const spanX = maxX - minX || 1;
    const spanY = maxY - minY || 1;
    const radius = Math.max(spanX, spanY) / bins / 2;

    const rowsStep = radius * 1.5;
    const colStep = radius * Math.sqrt(3);

    const cells = new Map();

    for (let i = 0; i < pair.x.length; i++) {
        const r = Math.round((pair.y[i] - minY) / rowsStep);
        const offset = (r % 2 === 0) ? 0 : 0.5;
        const c = Math.round((pair.x[i] - minX) / colStep - offset);
        const key = c + "|" + r;

        const prev = cells.get(key);
        if (prev) prev.count++;
        else cells.set(key, { c, r, count: 1 });
    }

    const cx = [], cy = [], ccount = [];

    cells.forEach(v => {
        const offset = (v.r % 2 === 0) ? 0 : 0.5;
        cx.push(minX + (v.c + offset) * colStep);
        cy.push(minY + v.r * rowsStep);
        ccount.push(v.count);
    });

    if (!cx.length) return [];

    const maxCount = Math.max(...ccount);

    return [{
        type: "scatter",
        mode: "markers",
        x: cx,
        y: cy,
        name: getDisplayTraceName(0, yName),
        marker: {
            symbol: "hexagon",
            size: 22,
            color: ccount,
            cmin: 0,
            cmax: maxCount,
            colorscale: getColorScale(),
            opacity: 0.92,
            line: { width: 0.5, color: "rgba(255,255,255,0.55)" },
            colorbar
        },
        customdata: ccount,
        hovertemplate: `${sanitizeHtmlLabel(xName)}: %{x:.4g}<br>${sanitizeHtmlLabel(yName)}: %{y:.4g}<br>数量: %{customdata}<extra></extra>`
    }];
}

/* =========================================================
   三元相图
========================================================= */

function buildTernaryTraces() {
    const aName = getValue("ternA") || columns[0];
    const bName = getValue("ternB") || columns[1];
    const cName = getValue("ternC") || columns[2];

    const ai = columnIndex(aName);
    const bi = columnIndex(bName);
    const ci = columnIndex(cName);

    if (ai < 0 || bi < 0 || ci < 0) return [];

    const sizeName = getValue("ternSize", "");
    const si = sizeName ? columnIndex(sizeName) : -1;
    const normalize = getValue("ternNorm", "on") === "on";

    const A = [], B = [], C = [], S = [];

    dataRows.forEach(row => {
        if (!isValidCell(row[ai]) || !isValidCell(row[bi]) || !isValidCell(row[ci])) return;

        let av = Number(row[ai]);
        let bv = Number(row[bi]);
        let cv = Number(row[ci]);

        if (!Number.isFinite(av) || !Number.isFinite(bv) || !Number.isFinite(cv)) return;

        if (normalize) {
            const sum = av + bv + cv;
            if (!(sum > 0)) return;
            av = av / sum * 100;
            bv = bv / sum * 100;
            cv = cv / sum * 100;
        }

        A.push(av);
        B.push(bv);
        C.push(cv);

        const sv = si >= 0 ? Number(row[si]) : 1;
        S.push(Number.isFinite(sv) ? sv : 1);
    });

    if (!A.length) return [];

    const sizeMin = Math.min(...S);
    const sizeMax = Math.max(...S);
    const useSize = si >= 0 && sizeMax > sizeMin;

    const sizes = useSize
        ? S.map(v => 8 + 26 * ((v - sizeMin) / (sizeMax - sizeMin)))
        : A.map(() => getNumber("markerSize", 7) + 3);

    return [{
        type: "scatterternary",
        mode: "markers",
        a: A,
        b: B,
        c: C,
        name: getDisplayTraceName(0, aName),
        marker: {
            size: sizes,
            color: C,
            colorscale: getColorScale(),
            opacity: 0.85,
            line: { width: 0.8, color: "rgba(255,255,255,0.7)" },
            colorbar: {
                title: { text: sanitizeHtmlLabel(cName) }
            }
        },
        hovertemplate:
            `${sanitizeHtmlLabel(aName)}: %{a:.3f}<br>` +
            `${sanitizeHtmlLabel(bName)}: %{b:.3f}<br>` +
            `${sanitizeHtmlLabel(cName)}: %{c:.3f}<extra></extra>`
    }];
}

function applyTernaryLayout(layout) {
    const aName = getValue("ternA") || columns[0];
    const bName = getValue("ternB") || columns[1];
    const cName = getValue("ternC") || columns[2];

    layout.ternary = {
        sum: 100,
        aaxis: {
            title: { text: sanitizeHtmlLabel(aName) },
            min: 0,
            linewidth: 1.4,
            ticks: "outside",
            tickfont: { size: Math.max(10, getNumber("fontSize", 15) - 3) }
        },
        baxis: {
            title: { text: sanitizeHtmlLabel(bName) },
            min: 0,
            linewidth: 1.4,
            ticks: "outside",
            tickfont: { size: Math.max(10, getNumber("fontSize", 15) - 3) }
        },
        caxis: {
            title: { text: sanitizeHtmlLabel(cName) },
            min: 0,
            linewidth: 1.4,
            ticks: "outside",
            tickfont: { size: Math.max(10, getNumber("fontSize", 15) - 3) }
        },
        bgcolor: "rgba(0,0,0,0)"
    };

    /* 三元图不需要 XY 轴 */
    delete layout.xaxis;
    delete layout.yaxis;
}


/* =========================================================
   函数绘图 f(x)：表达式解析器
========================================================= */


let lastFuncError = null;

function buildFuncTraces() {
    const raw = getValue("funcExpr", "sin(x)");
    const xmin = getNumber("funcXMin", -10);
    const xmax = getNumber("funcXMax", 10);
    const n = Math.max(20, Math.min(20000, Math.round(getNumber("funcSamples", 600))));

    lastFuncError = null;

    if (!(xmax > xmin)) {
        lastFuncError = "x 上限必须大于下限";
        return [];
    }

    const sources = String(raw).split(";").map(t => t.trim()).filter(Boolean);
    if (!sources.length) {
        lastFuncError = "请输入函数表达式";
        return [];
    }

    const traces = [];

    sources.forEach((src, idx) => {
        let fn;

        try {
            fn = compileExpression(src);
        } catch (err) {
            lastFuncError = err.message;
            return;
        }

        const xs = [];
        const ys = [];

        for (let i = 0; i < n; i++) {
            const x = xmin + (xmax - xmin) * i / (n - 1);
            let y;

            try {
                y = fn(x);
            } catch (e) {
                y = NaN;
            }

            xs.push(x);
            ys.push(Number.isFinite(y) ? y : null);
        }

        traces.push({
            type: "scatter",
            mode: "lines",
            x: xs,
            y: ys,
            name: getDisplayTraceName(idx, src),
            connectgaps: false,
            line: {
                width: getNumber("lineWidth", 2),
                color: getTraceColor(idx)
            }
        });
    });

    return traces;
}

/* =========================================================
   极坐标 / 雷达图
========================================================= */

function buildPolarTraces() {
    const kind = getValue("polarType", "line");
    const thetaName = getValue("polarTheta", "");
    const rNames = selectedValues("polarR");
    const fillOn = getValue("polarFill", "off") === "on";
    const lineWidth = getNumber("lineWidth", 2);
    const markerSize = Math.max(2, getNumber("markerSize", 7) - 3);

    /* ---------- 雷达：每列一条闭合折线，角度均分 ---------- */
    if (kind === "radar") {
        const names = rNames.length ? rNames : columns.slice(1);

        return names.map((name, i) => {
            const vals = getColumnData(name);

            if (!vals.length) return null;

            const step = 360 / vals.length;
            const theta = vals.map((_, k) => k * step);
            const r = vals.slice();

            theta.push(360);
            r.push(vals[0]);

            const color = getTraceColor(i);

            return {
                type: "scatterpolar",
                mode: "lines+markers",
                theta,
                r,
                name: getDisplayTraceName(i, name),
                fill: fillOn ? "toself" : "none",
                fillcolor: fillOn ? hexToRgba(color, 0.18) : undefined,
                line: { width: lineWidth, color },
                marker: { size: markerSize, color }
            };
        }).filter(Boolean);
    }

    /* ---------- 极坐标：θ 列 + r 列 ---------- */
    const names = rNames.length ? rNames : columns.slice(1);
    const traces = [];

    names.forEach((name, i) => {
        const color = getTraceColor(i);
        let theta;
        let r;

        if (thetaName) {
            const pair = getPairedColumnData(thetaName, name);
            theta = pair.x;
            r = pair.y;
        } else {
            const vals = getColumnData(name);
            r = vals;
            theta = vals.map((_, k) => 360 * k / Math.max(1, vals.length - 1));
        }

        if (!r.length) return;

        if (kind === "bar") {
            traces.push({
                type: "barpolar",
                theta,
                r,
                name: getDisplayTraceName(i, name),
                marker: { color: hexToRgba(color, 0.85), line: { color, width: 1 } }
            });
            return;
        }

        traces.push({
            type: "scatterpolar",
            mode: "lines+markers",
            theta,
            r,
            name: getDisplayTraceName(i, name),
            fill: fillOn ? "toself" : "none",
            fillcolor: fillOn ? hexToRgba(color, 0.18) : undefined,
            line: { width: lineWidth, color },
            marker: { size: markerSize, color }
        });
    });

    return traces;
}

function applyPolarLayout(layout) {
    const kind = getValue("polarType", "line");

    layout.polar = {
        radialaxis: {
            visible: true,
            showline: true,
            linewidth: 1.2,
            ticks: "outside",
            angle: 90,
            tickfont: { size: Math.max(9, getNumber("fontSize", 15) - 4) }
        },
        angularaxis: {
            direction: "counterclockwise",
            rotation: 90,
            showline: true,
            linewidth: 1.2,
            tickfont: { size: Math.max(9, getNumber("fontSize", 15) - 4) }
        },
        hole: kind === "bar" ? 0 : 0
    };

    layout.showlegend = true;

    delete layout.xaxis;
    delete layout.yaxis;
}

/* =========================================================
   饼图
========================================================= */

function buildPieTraces() {
    const labelName = getValue("pieLabels", "");
    const valueName = getValue("pieValues", "");
    const hole = Math.max(0, Math.min(0.9, getNumber("pieHole", 0)));

    const labels = [];
    const values = [];
    let ignored = 0;

    if (!valueName) {
        /* 未选数值列：用各列求和作为切片，列名为标签 */
        columns.forEach(name => {
            const vals = getColumnData(name);
            if (!vals.length) return;

            const sum = vals.reduce((s, v) => s + v, 0);

            /* 非有限 / 非正的列和不再取绝对值，直接跳过 */
            if (!Number.isFinite(sum) || sum <= 0) {
                ignored++;
                return;
            }

            labels.push(name);
            values.push(sum);
        });
    } else {
        const vi = columnIndex(valueName);
        const li = labelName ? columnIndex(labelName) : -1;

        dataRows.forEach((row, i) => {
            if (!isValidCell(row[vi])) return;

            const v = Number(row[vi]);

            /* 负值 / 非有限值不再 Math.abs，直接跳过该行 */
            if (!Number.isFinite(v) || v <= 0) {
                ignored++;
                return;
            }

            labels.push(li >= 0 ? String(row[li]) : `#${i + 1}`);
            values.push(v);
        });
    }

    if (ignored) {
        setStatus(`已忽略 ${ignored} 个非正数值`);
    }

    if (!values.length) return [];

    return [{
        type: "pie",
        labels,
        values,
        hole,
        textinfo: "label+percent",
        textposition: "auto",
        sort: false,
        marker: { line: { color: "#ffffff", width: 1.5 } }
    }];
}

/* =========================================================
   平行坐标
========================================================= */

/* 判断某列是否基本为数值（≥90% 可解析） */
function isNumericColumn(name) {
    const idx = columnIndex(name);
    if (idx < 0 || !dataRows.length) return false;

    let hits = 0;
    for (const row of dataRows) {
        if (isValidCell(row[idx]) && Number.isFinite(Number(row[idx]))) hits++;
    }

    return hits >= dataRows.length * 0.9;
}

/* 取多列，只保留所有列都是数值的行（保证维度长度一致） */
function alignedColumns(names) {
    const idx = names.map(n => columnIndex(n)).filter(i => i >= 0);
    if (!idx.length) return { idx, rows: [] };

    const rows = [];

    dataRows.forEach(row => {
        if (!idx.every(i => isValidCell(row[i]))) return;

        const vals = idx.map(i => Number(row[i]));
        if (vals.every(v => Number.isFinite(v))) rows.push(vals);
    });

    return { idx, rows };
}

function buildParcoordsTraces() {
    let names = selectedValues("parcCols").filter(isNumericColumn);
    if (!names.length) names = columns.filter(isNumericColumn);

    const { rows } = alignedColumns(names);
    if (!rows.length) return [];

    const dimensions = names.map((name, k) => ({
        label: sanitizeHtmlLabel(name),
        values: rows.map(r => r[k])
    }));

    const opacity = Math.max(0.05, Math.min(1, getNumber("parcLine", 0.35)));

    const trace = {
        type: "parcoords",
        dimensions,
        line: {
            color: getTraceColor(0),
            opacity
        },
        labelfont: { size: Math.max(9, getNumber("fontSize", 15) - 4) },
        tickfont: { size: Math.max(8, getNumber("fontSize", 15) - 6) }
    };

    const colorName = getValue("parcColor", "");

    if (colorName) {
        const ci = columnIndex(colorName);

        if (ci >= 0) {
            const { idx } = alignedColumns(names);
            const colors = [];

            dataRows.forEach(row => {
                if (!idx.every(i => isValidCell(row[i]))) return;

                const vals = idx.map(i => Number(row[i]));
                if (!vals.every(v => Number.isFinite(v))) return;
                colors.push(Number(row[ci]));
            });

            if (colors.length === rows.length) {
                trace.line = {
                    color: colors,
                    colorscale: getColorScale(),
                    showscale: true,
                    colorbar: { title: { text: sanitizeHtmlLabel(colorName) } },
                    opacity
                };
            }
        }
    }

    return [trace];
}

/* =========================================================
   矢量场 / 箭头图
========================================================= */

function buildQuiverTraces() {
    const xName = getValue("quivX") || columns[0];
    const yName = getValue("quivY") || columns[1];
    const uName = getValue("quivU") || columns[2];
    const vName = getValue("quivV") || columns[3];

    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const ui = columnIndex(uName);
    const vi = columnIndex(vName);

    if ([xi, yi, ui, vi].some(i => i < 0)) return [];

    const pts = [];

    dataRows.forEach(row => {
        if ([xi, yi, ui, vi].some(i => !isValidCell(row[i]))) return;

        const x = Number(row[xi]);
        const y = Number(row[yi]);
        const u = Number(row[ui]);
        const v = Number(row[vi]);

        if ([x, y, u, v].every(Number.isFinite)) pts.push({ x, y, u, v });
    });

    if (!pts.length) return [];

    let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;

    pts.forEach(p => {
        if (p.x < minX) minX = p.x;
        if (p.x > maxX) maxX = p.x;
        if (p.y < minY) minY = p.y;
        if (p.y > maxY) maxY = p.y;
    });

    const spanX = (maxX - minX) || 1;
    const spanY = (maxY - minY) || 1;

    /* 用平均网格间距估算箭头基准长度，避免箭头互相重叠 */
    const spacing = Math.sqrt((spanX * spanY) / Math.max(1, pts.length)) || Math.min(spanX, spanY);

    const mags = pts.map(p => Math.hypot(p.u, p.v));
    const maxMag = Math.max(...mags) || 1;

    const scale = getNumber("quivScale", 1) * spacing / maxMag;

    const shaftX = [], shaftY = [];
    const headX = [], headY = [];
    const tailsX = [], tailsY = [], tailMags = [];

    pts.forEach(p => {
        const mag = Math.hypot(p.u, p.v);
        if (mag < 1e-12) return;

        const dx = p.u * scale;
        const dy = p.v * scale;
        const x2 = p.x + dx;
        const y2 = p.y + dy;

        shaftX.push(p.x, x2, null);
        shaftY.push(p.y, y2, null);

        const ang = Math.atan2(dy, dx);
        const hlen = Math.min(Math.hypot(dx, dy) * 0.32, spacing * 0.45);

        const a1 = ang + Math.PI * 0.82;
        const a2 = ang - Math.PI * 0.82;

        headX.push(x2 + hlen * Math.cos(a1), x2, x2 + hlen * Math.cos(a2), null);
        headY.push(y2 + hlen * Math.sin(a1), y2, y2 + hlen * Math.sin(a2), null);

        tailsX.push(p.x);
        tailsY.push(p.y);
        tailMags.push(mag);
    });

    if (!shaftX.length) return [];

    const lineColor = getValue("theme", "paper") === "dark" ? "#94a3b8" : "#3f4a5a";

    const traces = [
        {
            type: "scatter",
            mode: "lines",
            x: shaftX,
            y: shaftY,
            name: getDisplayTraceName(0, "矢量"),
            line: { width: Math.max(0.8, getNumber("lineWidth", 2) - 0.8), color: lineColor },
            hoverinfo: "skip"
        },
        {
            type: "scatter",
            mode: "lines",
            x: headX,
            y: headY,
            name: "箭头",
            line: { width: Math.max(0.8, getNumber("lineWidth", 2) - 0.8), color: lineColor },
            hoverinfo: "skip",
            showlegend: false
        }
    ];

    if (getValue("quivColor", "magnitude") === "magnitude") {
        traces.push({
            type: "scatter",
            mode: "markers",
            x: tailsX,
            y: tailsY,
            name: "大小",
            marker: {
                size: Math.max(3, getNumber("markerSize", 7) - 4),
                color: tailMags,
                colorscale: getColorScale(),
                showscale: true,
                colorbar: { title: { text: "|v|" } },
                line: { width: 0 }
            }
        });
    }

    return traces;
}

/* =========================================================
   聚类热图 + 双侧树状图
========================================================= */


let lastClustInfo = null;

function buildClustTraces() {
    let names = selectedValues("clustCols").filter(isNumericColumn);
    if (!names.length) names = columns.filter(isNumericColumn);

    lastClustInfo = null;

    const { rows } = alignedColumns(names);

    if (!rows.length || names.length < 2) return [];

    /* 行数过多时抽稀，避免 O(n³) 卡死 */
    let data = rows;
    let rowLabels = rows.map((_, i) => `r${i + 1}`);

    if (data.length > 120) {
        const stride = Math.ceil(data.length / 120);
        const kept = [];
        const keptLabels = [];

        data.forEach((r, i) => {
            if (i % stride === 0) { kept.push(r); keptLabels.push(rowLabels[i]); }
        });

        data = kept;
        rowLabels = keptLabels;
    }

    const norm = getValue("clustNorm", "row");

    let matrix = data.map(r => r.slice());

    if (norm === "row") matrix = zScoreRows(matrix);
    else if (norm === "col") matrix = zScoreColumns(matrix);

    const linkage = getValue("clustLinkage", "average");
    const showTree = getValue("clustShowTree", "on") === "on";

    const rowTree = buildDendrogram(matrix, linkage);
    const colVectors = names.map((_, c) => matrix.map(r => r[c]));
    const colTree = buildDendrogram(colVectors, linkage);

    const zGrid = rowTree.order.map(ri =>
        colTree.order.map(ci => matrix[ri][ci])
    );

    const xLabels = colTree.order.map(ci => names[ci]);
    const yLabels = rowTree.order.map(ri => rowLabels[ri]);

    const traces = [
        {
            type: "heatmap",
            z: zGrid,
            x: xLabels,
            y: yLabels,
            colorscale: getColorScale(),
            colorbar: {
                title: { text: sanitizeHtmlLabel(norm === "none" ? "值" : "Z") }
            }
        }
    ];

    if (showTree) {
        const rowTreeX = [];
        const rowTreeY = [];

        rowTree.segs.forEach(s => {
            /* (位置, 高度) → (高度, 位置) */
            rowTreeX.push(s[1], s[3], null);
            rowTreeY.push(s[0], s[2], null);
        });

        traces.push({
            type: "scatter",
            mode: "lines",
            x: rowTreeX,
            y: rowTreeY,
            xaxis: "x2",
            yaxis: "y2",
            line: { color: getValue("theme", "paper") === "dark" ? "#94a3b8" : "#4b5563", width: 1.4 },
            showlegend: false,
            hoverinfo: "skip"
        });

        const colTreeX = [];
        const colTreeY = [];

        colTree.segs.forEach(s => {
            colTreeX.push(s[0], s[2], null);
            colTreeY.push(s[1], s[3], null);
        });

        traces.push({
            type: "scatter",
            mode: "lines",
            x: colTreeX,
            y: colTreeY,
            xaxis: "x3",
            yaxis: "y3",
            line: { color: getValue("theme", "paper") === "dark" ? "#94a3b8" : "#4b5563", width: 1.4 },
            showlegend: false,
            hoverinfo: "skip"
        });
    }

    lastClustInfo = {
        rows: rowTree.order.length,
        cols: colTree.order.length,
        showTree
    };

    return traces;
}

function applyClustLayout(layout, showTree) {
    const left = showTree ? 0.20 : 0.08;
    const bottom = showTree ? 0.20 : 0.10;

    layout.xaxis = {
        domain: [left, 0.86],
        side: "bottom",
        showline: true,
        linewidth: 1.2,
        linecolor: layout.font.color,
        ticks: "",
        tickfont: { size: Math.max(9, getNumber("fontSize", 15) - 5) },
        tickangle: -45
    };

    layout.yaxis = {
        domain: [bottom, 0.82],
        showline: true,
        linewidth: 1.2,
        linecolor: layout.font.color,
        ticks: "",
        autorange: "reversed",
        tickfont: { size: Math.max(9, getNumber("fontSize", 15) - 5) }
    };

    if (showTree) {
        layout.xaxis2 = {
            domain: [0.02, left - 0.02],
            showgrid: false,
            showline: false,
            zeroline: false,
            ticks: "",
            showticklabels: false,
            autorange: "reversed"
        };

        layout.yaxis2 = {
            domain: [bottom, 0.82],
            showgrid: false,
            showline: false,
            zeroline: false,
            ticks: "",
            showticklabels: false,
            autorange: "reversed"
        };

        layout.xaxis3 = {
            domain: [left, 0.86],
            showgrid: false,
            showline: false,
            zeroline: false,
            ticks: "",
            showticklabels: false
        };

        layout.yaxis3 = {
            domain: [0.84, 0.99],
            showgrid: false,
            showline: false,
            zeroline: false,
            ticks: "",
            showticklabels: false
        };
    }

    layout.showlegend = false;
    layout.margin = { l: showTree ? 30 : 70, r: 90, t: 40, b: 90 };
}


/* =========================================================
   三维图
========================================================= */

function build3DTraces() {
    const xName = getValue("threeX") || columns[0];
    const yName = getValue("threeY") || columns[1];
    const zName = getValue("threeZ") || columns[2];
    const type = getValue("threeType", "scatter3d");

    const xi = columnIndex(xName);
    const yi = columnIndex(yName);
    const zi = columnIndex(zName);

    const x = [];
    const y = [];
    const z = [];

    dataRows.forEach(row => {
        if (!isValidCell(row[xi]) || !isValidCell(row[yi]) || !isValidCell(row[zi])) return;

        const xv = Number(row[xi]);
        const yv = Number(row[yi]);
        const zv = Number(row[zi]);

        if (Number.isFinite(xv) && Number.isFinite(yv) && Number.isFinite(zv)) {
            x.push(xv);
            y.push(yv);
            z.push(zv);
        }
    });

    if (type === "surface") {
        const smooth = getValue("surfaceSmooth", "on") === "on";
        const gridSize = getNumber("surfaceGridSize", 60);

        const grid = buildSurfaceGrid(xName, yName, zName, gridSize, smooth);

        if (!grid.xGrid.length || !grid.zGrid.length) {
            return [];
        }

        const trace = {
            type: "surface",
            x: grid.xGrid,
            y: grid.yGrid,
            z: grid.zGrid,

            colorscale: getColorScale(),
            name: getDisplayTraceName(0, zName),

            colorbar: {
                title: sanitizeHtmlLabel(getValue("zTitle", zName))
            },

            hovertemplate:
                `${sanitizeHtmlLabel(xName)}: %{x}<br>` +
                `${sanitizeHtmlLabel(yName)}: %{y}<br>` +
                `${sanitizeHtmlLabel(zName)}: %{z}<extra></extra>`
        };

        /* 立体光照 */
        if (getValue("surfaceLighting", "on") === "on") {
            trace.lighting = {
                ambient: 0.45,
                diffuse: 0.85,
                specular: 0.28,
                roughness: 0.82,
                fresnel: 0.15
            };

            trace.lightposition = { x: 1000, y: 1000, z: 1500 };
        }

        const wire = getValue("surfaceWireframe", "off") === "on";
        const projection = getValue("surfaceProjection", "off") === "on";

        trace.contours = {
            x: {
                show: wire,
                usecolormap: true,
                highlightcolor: "#ffffff",
                project: { x: false }
            },
            y: {
                show: wire,
                usecolormap: true,
                highlightcolor: "#ffffff",
                project: { y: false }
            },
            z: {
                show: false,
                usecolormap: true,
                highlightcolor: "#ffffff",
                project: { z: projection }
            }
        };

        return [trace];
    }

    /* 三维折线：按数据行顺序连成空间曲线 */
    if (type === "lines3d") {
        return [
            {
                type: "scatter3d",
                mode: "lines+markers",
                x,
                y,
                z,
                name: getDisplayTraceName(0, zName),
                line: {
                    width: Math.max(2, getNumber("lineWidth", 2)),
                    color: getTraceColor(0)
                },
                marker: {
                    size: Math.max(2, getNumber("markerSize", 5) - 2),
                    color: getTraceColor(0)
                }
            }
        ];
    }

    return [
        {
            type: "scatter3d",
            mode: "markers",
            x,
            y,
            z,
            name: getDisplayTraceName(0, zName),
            marker: {
                size: getNumber("markerSize", 5),
                color: z,
                colorscale: getColorScale(),
                colorbar: {
                    title: sanitizeHtmlLabel(getValue("zTitle", zName))
                }
            }
        }
    ];
}


/* =========================================================
   绘图主函数
========================================================= */

/* =========================================================
   空状态：未导入数据时的画布提示
   ========================================================= */

function drawEmptyState(plot) {
    const layout = {
        paper_bgcolor: "#ffffff",
        plot_bgcolor: "#ffffff",
        font: {
            family: getFontStack(),
            color: "#5f6368"
        },
        margin: { l: 24, r: 24, t: 24, b: 24 },

        xaxis: { visible: false, fixedrange: true },
        yaxis: { visible: false, fixedrange: true },

        showlegend: false,

        annotations: [
            {
                xref: "paper",
                yref: "paper",
                x: 0.5,
                y: 0.56,
                xanchor: "center",
                yanchor: "middle",
                showarrow: false,
                text: "请先导入或粘贴数据",
                font: { size: 20, color: "#374151" }
            },
            {
                xref: "paper",
                yref: "paper",
                x: 0.5,
                y: 0.44,
                xanchor: "center",
                yanchor: "middle",
                showarrow: false,
                text: "点击顶部「导入」选择 CSV / Excel，或在左侧粘贴数据后点击「解析粘贴数据」",
                font: { size: 13, color: "#9ca3af" }
            }
        ]
    };

    Plotly.newPlot(plot, [], layout, getPlotConfig());
}


/* =========================================================
   绘图主函数
   ========================================================= */

function drawPlot() {
    const plot = $("plot");
    if (!plot) return;

    /* 模式修复：未知图型回落到二维图，避免注册表查不到导致空白 */
    currentMode = normalizeMode(currentMode);

    if (!columns.length || !dataRows.length) {
        drawEmptyState(plot);
        return;
    }

    const layout = getBaseLayout();

    lastFitInfo = null;

    /*
       表驱动分发：图型注册表见下方 MODES 常量。
       新增图型只需在 MODES 里登记 build / layout 两项，不再改 drawPlot。
    */
    const spec = MODES[currentMode];
    let traces = [];

    if (spec) {
        traces = spec.build();

        if (spec.layout) spec.layout(layout, traces);
    }

    /*
       已有数据但没构建出任何 trace：
       通常是把文本列当数值列用，给出明确提示。
       （函数模式下已有专门的解析错误提示，不覆盖）
    */
    if (!traces.length && currentMode !== "func") {
        setStatus("所选列没有可绘制的数值，请检查列选择（文本列已被忽略）");
    }

    applyMeaningfulTicks(layout, traces);

    /* 轴标题转成可拖动注解（必须在所有轴设置完成之后） */
    convertAxisTitlesToAnnotations(layout);

    /* 记录该图型的基准边距，再叠加用户拖动产生的位移 */
    currentBaseMargin = Object.assign(
        {},
        layout.margin || { l: 85, r: 85, t: 90, b: 80 }
    );

    if (plotAreaOffset.x || plotAreaOffset.y) {
        const m = shiftedMargins(currentBaseMargin, plotAreaOffset);
        layout.margin = Object.assign({}, layout.margin, m);
    }

    Plotly.newPlot(plot, traces, layout, getPlotConfig()).then(() => {
        bindLegendDragPersistence(plot);
    });
}


/* =========================================================
   图型注册表（表驱动）
   ---------------------------------------------------------
   每个图型只登记 build（构建 traces）和可选 layout（改布局）。
   新增图型 = 在 MODES 里加一条 + 写好 build 函数，
   drawPlot / 控件绑定 / 快照清单都会自动覆盖。
   ========================================================= */

/* 双 Y 轴：右侧叠加 yaxis2 */
function applyDualAxisLayout(layout) {
    layout.yaxis2 = {
        title: {
            text: sanitizeHtmlLabel(getValue("zTitle", "Right Y"))
        },
        overlaying: "y",
        side: "right",
        showline: true,
        linewidth: 1.5,
        linecolor: layout.font.color,
        zeroline: false,

        ticks: "inside",
        ticklen: 6,
        tickwidth: 1.2,
        tickcolor: layout.font.color,
        showticklabels: true
    };

    applyGridStyleToAxis(
        layout.yaxis2,
        getValue("gridStyle", "none"),
        getValue("theme", "paper")
    );
}

/* 拟合：残差子图 + 拟合公式注解 */
function applyFitLayout(layout) {
    if (getValue("fitResidual", "off") === "on") {
        layout.xaxis.domain = [0, 1];
        layout.yaxis.domain = [0.32, 1];

        layout.xaxis2 = {
            domain: [0, 1],
            anchor: "y2",
            title: { text: sanitizeHtmlLabel(getValue("xTitle", "X")) },
            showline: true,
            linewidth: 1.2,
            linecolor: layout.font.color,
            mirror: true,
            zeroline: false,
            ticks: "inside",
            ticklen: 5,
            type: getValue("xScale", "linear")
        };

        layout.yaxis2 = {
            domain: [0, 0.22],
            anchor: "x2",
            title: { text: "残差" },
            showline: true,
            linewidth: 1.2,
            linecolor: layout.font.color,
            mirror: true,
            zeroline: true,
            zerolinecolor: "#9ca3af",
            ticks: "inside",
            ticklen: 5
        };

        applyGridStyleToAxis(layout.xaxis2, getValue("gridStyle", "none"), getValue("theme", "paper"));
        applyGridStyleToAxis(layout.yaxis2, getValue("gridStyle", "none"), getValue("theme", "paper"));

        layout.margin.b = 90;
    }

    if (lastFitInfo) {
        layout.annotations = buildFitAnnotation(
            layout,
            getNumber("fontSize", 15),
            getValue("theme", "paper")
        );
    }
}

function applyPieLayout(layout) {
    delete layout.xaxis;
    delete layout.yaxis;
    layout.showlegend = true;
}

function applyParcoordsLayout(layout) {
    delete layout.xaxis;
    delete layout.yaxis;
    layout.showlegend = false;
    layout.margin = { l: 70, r: 40, t: 60, b: 30 };
}

/* 三维：独立 scene 轴 + 收紧边距 + 收窄色标 */
function apply3DSceneLayout(layout, traces) {
    const gridStyle = getValue("gridStyle", "none");
    const show3DGrid = gridStyle !== "none";
    const theme = getValue("theme", "paper");

    const gridColor = theme === "dark"
        ? "#374151"
        : gridStyle === "paperLight"
            ? "#eeeeee"
            : "#d7d0c4";

    const axisStyle = {
        showgrid: show3DGrid,
        gridcolor: gridColor,
        zeroline: false,
        showline: true,
        linewidth: 2,
        linecolor: layout.font.color,
        ticklen: 4,
        tickcolor: layout.font.color
    };

    layout.scene = {
        xaxis: Object.assign({
            title: { text: sanitizeHtmlLabel(getValue("xTitle", "X")) }
        }, axisStyle),
        yaxis: Object.assign({
            title: { text: sanitizeHtmlLabel(getValue("yTitle", "Y")) }
        }, axisStyle),
        zaxis: Object.assign({
            title: { text: sanitizeHtmlLabel(getValue("zTitle", "Z")) }
        }, axisStyle),

        /* 让三个方向按数据实际范围伸展，避免压扁 */
        aspectmode: "auto",

        /* 相机拉近，让三维图形贴近画布边缘、占满可用空间 */
        camera: {
            eye: { x: 1.12, y: 1.12, z: 0.72 },
            center: { x: 0, y: 0, z: 0 }
        }
    };

    /* 三维图默认边距过大会压扁画面，这里收紧 */
    layout.margin = { l: 6, r: 6, t: 34, b: 6 };

    /* 色标收窄，给场景腾出横向空间 */
    traces.forEach(t => {
        if (t.colorbar) {
            t.colorbar = Object.assign({}, t.colorbar, {
                thickness: 12,
                len: 0.72,
                x: 1.005,
                xpad: 4
            });
        }
        if (t.marker && t.marker.colorbar) {
            t.marker.colorbar = Object.assign({}, t.marker.colorbar, {
                thickness: 12,
                len: 0.72,
                x: 1.005,
                xpad: 4
            });
        }
    });

    /*
       三维图不用笛卡尔坐标轴；
       留着会让「轴标题转注解」多生成一对游离的 X/Y 文字。
    */
    delete layout.xaxis;
    delete layout.yaxis;
}

/* 函数图：顺带把解析结果写进状态栏 */
function buildFuncTracesWithStatus() {
    const traces = buildFuncTraces();

    if (lastFuncError) {
        setStatus("函数解析失败：" + lastFuncError);
    } else {
        setStatus("函数绘图：" + traces.length + " 条曲线");
    }

    return traces;
}

const MODES = {
    xy: {
        label: "二维图",
        build: () => buildXYTraces()
    },
    func: {
        label: "函数图",
        build: buildFuncTracesWithStatus
    },
    multi: {
        label: "多 Y 轴",
        build: () => buildMultiTraces(),
        layout: layout => applyMultiAxisLayout(layout, selectedValues("multiCols").slice(0, 4))
    },
    dual: {
        label: "双 Y 轴",
        build: () => buildDualTraces(),
        layout: layout => applyDualAxisLayout(layout)
    },
    fit: {
        label: "拟合图",
        build: () => buildFitTraces(),
        layout: layout => applyFitLayout(layout)
    },
    stat: {
        label: "统计图",
        build: () => buildStatTraces()
    },
    density: {
        label: "密度图",
        build: () => buildDensityTraces()
    },
    polar: {
        label: "极坐标",
        build: () => buildPolarTraces(),
        layout: layout => applyPolarLayout(layout)
    },
    pie: {
        label: "饼图",
        build: () => buildPieTraces(),
        layout: layout => applyPieLayout(layout)
    },
    heatmap: {
        label: "热力图",
        build: () => buildHeatmapTraces(),
        layout: layout => applySquareHeatmapLayout(layout)
    },
    contour: {
        label: "等高线",
        build: () => buildContourTraces()
    },
    quiver: {
        label: "矢量场",
        build: () => buildQuiverTraces()
    },
    clust: {
        label: "聚类热图",
        build: () => buildClustTraces(),
        layout: layout => applyClustLayout(layout, getValue("clustShowTree", "on") === "on")
    },
    plot3d: {
        label: "三维图",
        build: () => build3DTraces(),
        layout: (layout, traces) => apply3DSceneLayout(layout, traces)
    },
    subplot: {
        label: "多子图",
        build: () => buildSubplotTraces(),
        layout: layout => applySubplotLayout(layout, selectedValues("subCols").slice(0, 4))
    },
    ternary: {
        label: "三元图",
        build: () => buildTernaryTraces(),
        layout: layout => applyTernaryLayout(layout)
    },
    parcoords: {
        label: "平行坐标",
        build: () => buildParcoordsTraces(),
        layout: layout => applyParcoordsLayout(layout)
    }
};

/* 未知图型强制回落到二维图，避免注册表查不到造成空白画面 */
function normalizeMode(mode) {
    return MODES[mode] ? mode : "xy";
}


/* =========================================================
   绘图区自由位移
========================================================= */

/* 把位移换算成新的四周边距（保持绘图区尺寸不变，只整体平移） */
function shiftedMargins(base, offset) {
    const plot = $("plot");
    const w = (plot && plot.clientWidth) || 800;
    const h = (plot && plot.clientHeight) || 600;

    const [l, r] = shiftPair(base.l || 0, base.r || 0, Math.max(1, w), offset.x);
    const [t, b] = shiftPair(base.t || 0, base.b || 0, Math.max(1, h), offset.y);

    return { l, r, t, b };
}

/*
   单方向平移：
   - 有富余边距时整体平移，绘图区尺寸不变
   - 把边距压到 0 后继续拖，则由另一侧让出空间（绘图区相应缩小）
   - 任何情况下边距不为负，且绘图区不少于画布的 40%
*/
function shiftPair(lead, trail, total, delta) {
    const minPlot = Math.max(80, total * 0.4);

    let a = lead + (delta || 0);
    let b = trail - (delta || 0);

    /* 边距不允许为负：溢出量转移到对侧 */
    if (a < 0) { b += -a; a = 0; }
    if (b < 0) { a += -b; b = 0; }

    /* 绘图区保底 */
    const maxSum = Math.max(0, total - minPlot);

    if (a + b > maxSum && a + b > 0) {
        const k = maxSum / (a + b);
        a *= k;
        b *= k;
    }

    return [Math.round(a), Math.round(b)];
}

/* 只更新边距，避免整图重绘造成闪烁 */
function applyPlotOffset() {
    const plot = $("plot");

    if (!plot || !currentBaseMargin || !window.Plotly) return;

    const m = shiftedMargins(currentBaseMargin, plotAreaOffset);

    if (typeof plot.layout === "object" && plot.layout) {
        Plotly.relayout(plot, {
            "margin.l": m.l,
            "margin.r": m.r,
            "margin.t": m.t,
            "margin.b": m.b
        });
    }
}

/* Shift + 拖动：移动绘图区；直接拖标题文字：移动标题 */
function initPlotDrag() {
    const plot = $("plot");
    if (!plot) return;

    let dragging = false;
    let startX = 0;
    let startY = 0;
    let baseX = 0;
    let baseY = 0;

    plot.addEventListener("pointerdown", event => {
        if (!event.shiftKey) return;

        dragging = true;
        startX = event.clientX;
        startY = event.clientY;
        baseX = plotAreaOffset.x;
        baseY = plotAreaOffset.y;

        plot.classList.add("area-dragging");

        if (typeof plot.setPointerCapture === "function") {
            try { plot.setPointerCapture(event.pointerId); } catch (e) {}
        }

        event.preventDefault();
        event.stopPropagation();
    }, true);

    plot.addEventListener("pointermove", event => {
        if (!dragging) return;

        plotAreaOffset.x = baseX + (event.clientX - startX);
        plotAreaOffset.y = baseY + (event.clientY - startY);

        applyPlotOffset();

        event.preventDefault();
        event.stopPropagation();
    }, true);

    const stop = () => {
        if (!dragging) return;
        dragging = false;
        plot.classList.remove("area-dragging");
    };

    plot.addEventListener("pointerup", stop);
    plot.addEventListener("pointercancel", stop);

    /* 按住 Shift 时给出可拖动提示 */
    document.addEventListener("keydown", event => {
        if (event.key === "Shift") document.body.classList.add("shift-down");
    });

    document.addEventListener("keyup", event => {
        if (event.key === "Shift") document.body.classList.remove("shift-down");
    });

    /* ---------- 拖动标题文字：移动标题 ---------- */
    let titleDrag = null;

    plot.addEventListener("pointerdown", event => {
        const target = event.target;

        if (!target || typeof target.closest !== "function") return;
        if (!target.closest(".gtitle")) return;

        titleDrag = {
            startX: event.clientX,
            startY: event.clientY,
            baseX: titleOffset.x,
            baseY: titleOffset.y
        };

        plot.classList.add("title-dragging");

        if (typeof plot.setPointerCapture === "function") {
            try { plot.setPointerCapture(event.pointerId); } catch (e) {}
        }

        event.preventDefault();
        event.stopPropagation();
    }, true);

    plot.addEventListener("pointermove", event => {
        if (!titleDrag) return;

        const w = plot.clientWidth || 800;
        const h = plot.clientHeight || 600;

        titleOffset.x = titleDrag.baseX + (event.clientX - titleDrag.startX) / w;
        /* 屏幕向下为正，paper 坐标向上为正，故取负 */
        titleOffset.y = titleDrag.baseY - (event.clientY - titleDrag.startY) / h;

        applyTitleOffset();

        event.preventDefault();
        event.stopPropagation();
    }, true);

    const stopTitle = () => {
        if (!titleDrag) return;
        titleDrag = null;
        plot.classList.remove("title-dragging");
    };

    plot.addEventListener("pointerup", stopTitle);
    plot.addEventListener("pointercancel", stopTitle);

    /* ---------- 拖动坐标轴标题（注解层） ---------- */
    plot.addEventListener("pointerdown", event => {
        const target = event.target;

        if (!target || typeof target.closest !== "function") return;
        if (!axisTitleMeta) return;

        const annEl = target.closest(".annotation");
        if (!annEl) return;

        /* 注解按数组顺序渲染，用同序索引反查是哪个轴 */
        const all = Array.from(plot.querySelectorAll(".annotation"));
        const index = all.indexOf(annEl);

        if (index < axisTitleMeta.base) return;

        const rel = index - axisTitleMeta.base;
        const key = axisTitleMeta.keys[rel];

        if (!key) return;

        const ann = (plot.layout && plot.layout.annotations && plot.layout.annotations[index]) || {};
        const off = axisTitleOffsets[key] || { dx: 0, dy: 0 };

        lastAxisTitleDrag = {
            index,
            key,
            startX: event.clientX,
            startY: event.clientY,
            offX: off.dx || 0,
            offY: off.dy || 0,
            /* 记录不含位移的基准坐标，避免累积重复 */
            baseAnnX: (typeof ann.x === "number" ? ann.x : 0) - (off.dx || 0),
            baseAnnY: (typeof ann.y === "number" ? ann.y : 0) - (off.dy || 0)
        };

        plot.classList.add("axis-title-dragging");

        if (typeof plot.setPointerCapture === "function") {
            try { plot.setPointerCapture(event.pointerId); } catch (e) {}
        }

        event.preventDefault();
        event.stopPropagation();
    }, true);

    plot.addEventListener("pointermove", event => {
        if (!lastAxisTitleDrag) return;

        const w = plot.clientWidth || 800;
        const h = plot.clientHeight || 600;

        const dx = (event.clientX - lastAxisTitleDrag.startX) / w;
        const dy = -(event.clientY - lastAxisTitleDrag.startY) / h;

        const offX = lastAxisTitleDrag.offX + dx;
        const offY = lastAxisTitleDrag.offY + dy;

        axisTitleOffsets[lastAxisTitleDrag.key] = { dx: offX, dy: offY };

        Plotly.relayout(plot, {
            [`annotations[${lastAxisTitleDrag.index}].x`]:
                clampNumber(lastAxisTitleDrag.baseAnnX + offX, -0.3, 1.4),
            [`annotations[${lastAxisTitleDrag.index}].y`]:
                clampNumber(lastAxisTitleDrag.baseAnnY + offY, -0.35, 1.35)
        });

        event.preventDefault();
        event.stopPropagation();
    }, true);

    const stopAxisTitle = () => {
        if (!lastAxisTitleDrag) return;
        lastAxisTitleDrag = null;
        plot.classList.remove("axis-title-dragging");
    };

    plot.addEventListener("pointerup", stopAxisTitle);
    plot.addEventListener("pointercancel", stopAxisTitle);
}

/* 只更新标题位置 */
function applyTitleOffset() {
    const plot = $("plot");

    if (!plot || !window.Plotly || !plot.layout) return;

    Plotly.relayout(plot, {
        "title.x": clampNumber(TITLE_BASE.x + titleOffset.x, -0.15, 1.15),
        "title.y": clampNumber(TITLE_BASE.y + titleOffset.y, -0.15, 1.25)
    });
}

/* =========================================================
   坐标轴标题 → 可拖动注解
   ---------------------------------------------------------
   Plotly 的轴标题只能沿 standoff 方向移动，
   这里把它转成 paper 坐标的注解，实现自由拖动且导出保留。
   ========================================================= */

let lastAxisTitleDrag = null;

function convertAxisTitlesToAnnotations(layout) {
    axisTitleMeta = null;

    const axes = Object.keys(layout).filter(key => {
        if (!/^[xy]axis\d*$/.test(key)) return false;
        const ax = layout[key];
        return ax && ax.title && typeof ax.title.text === "string" && ax.title.text.trim();
    });

    if (!axes.length) return;

    const base = Array.isArray(layout.annotations) ? layout.annotations.length : 0;
    const annotations = [];

    axes.forEach(key => {
        const ax = layout[key];
        const isX = key.startsWith("x");

        /* key 形如 xaxis2；suffix 为 "2" */
        const suffix = key.replace(/^[xy]axis/, "");
        const shortKey = (isX ? "x" : "y") + suffix;

        const dom = ax.domain || [0, 1];
        const off = axisTitleOffsets[shortKey] || { dx: 0, dy: 0 };

        /*
           找配对轴：子图里 yaxis3 应配 xaxis3（同后缀），
           多 Y 轴里 yaxis2 没有 xaxis2 时退回主 xaxis。
        */
        const pairKey = (isX ? "yaxis" : "xaxis") + suffix;
        const fallbackKey = isX ? "yaxis" : "xaxis";
        const pair = layout[pairKey] || layout[fallbackKey] || null;
        const pairDom = (pair && pair.domain) || [0, 1];

        let px;
        let py;

        if (isX) {
            px = (dom[0] + dom[1]) / 2;
            py = pairDom[0] - 0.085;
        } else {
            const sideRight = ax.side === "right";
            const posNum = typeof ax.position === "number" ? ax.position : null;

            if (sideRight) {
                px = posNum !== null ? posNum + 0.045 : pairDom[1] + 0.075;
            } else {
                px = pairDom[0] - 0.075;
            }

            py = (dom[0] + dom[1]) / 2;
        }

        annotations.push({
            text: ax.title.text,
            xref: "paper",
            yref: "paper",
            x: px + off.dx,
            y: py + off.dy,
            xanchor: isX ? "center" : "middle",
            yanchor: isX ? "top" : "middle",
            textangle: isX ? 0 : -90,
            showarrow: false,
            font: Object.assign(
                {},
                (ax.title.font || {}),
                {
                    size: (ax.title.font && ax.title.font.size) || getNumber("fontSize", 15),
                    color: (ax.title.font && ax.title.font.color) ||
                        (layout.font && layout.font.color) || "#1f1f1f"
                }
            )
        });

        /* 原轴标题清空，避免重复显示；同时收回 standoff */
        ax.title.text = "";
        ax.title.standoff = 0;
    });

    layout.annotations = (layout.annotations || []).concat(annotations);

    axisTitleMeta = { base, keys: axes.map(k => {
        const isX = k.startsWith("x");
        return (isX ? "x" : "y") + k.replace(/^[xy]axis/, "");
    }) };
}

/* 只更新某个轴标题注解的位置 */
/* 复位：位置 + 标题 + 轴标题 + 缩放 + 平移 */
function resetPlotView() {
    plotAreaOffset = { x: 0, y: 0 };
    titleOffset = { x: 0, y: 0 };
    axisTitleOffsets = {};

    const plot = $("plot");

    if (plot && currentBaseMargin && window.Plotly && plot.layout) {
        Plotly.relayout(plot, {
            "margin.l": currentBaseMargin.l || 0,
            "margin.r": currentBaseMargin.r || 0,
            "margin.t": currentBaseMargin.t || 0,
            "margin.b": currentBaseMargin.b || 0,
            "title.x": TITLE_BASE.x,
            "title.y": TITLE_BASE.y,
            "xaxis.autorange": true,
            "yaxis.autorange": true
        });
    }

    drawPlot();
    setStatus("位置与标题已复位。");
}


/* =========================================================
   导出
========================================================= */

function getSafeFilename(fallback = "scientific_plot") {
    const raw = getValue("plotTitle", "")
        .replace(/<[^>]*>/g, "")
        .replace(/&[a-z]+;/gi, "")
        .trim();

    const safe = (raw || fallback)
        .replace(/[\\/:*?"<>|]+/g, "_")
        .replace(/\s+/g, "_")
        .slice(0, 60);

    return safe || fallback;
}

function downloadPlot(format) {
    const plot = $("plot");
    if (!plot) return;

    const opts = {
        format,
        width: getNumber("exportWidth", 1600),
        height: getNumber("exportHeight", 1100),
        filename: getSafeFilename()
    };

    /*
       PNG 像素密度翻倍（约 192dpi），2040px 双栏图打印足够清晰；
       SVG 本身是矢量，不需要 scale。
    */
    if (format === "png") opts.scale = 2;

    Plotly.downloadImage(plot, opts);
}

/*
   缓存本地 Plotly 源码，用于导出「离线可打开」的独立 HTML。
   桌面版（Electron）能读到 vendor 目录；纯浏览器环境读取失败时回退到 CDN。
*/
let plotlySourceCache = null;
let plotlySourceLoading = null;

function loadPlotlySource() {
    if (plotlySourceCache) return Promise.resolve(plotlySourceCache);
    if (plotlySourceLoading) return plotlySourceLoading;

    plotlySourceLoading = fetch("vendor/plotly-2.35.2.min.js")
        .then(res => (res.ok ? res.text() : ""))
        .then(text => {
            if (text && text.length > 1000) plotlySourceCache = text;
            return plotlySourceCache;
        })
        .catch(() => null)
        .then(result => {
            plotlySourceLoading = null;
            return result;
        });

    return plotlySourceLoading;
}

async function exportHtml() {
    const plot = $("plot");
    if (!plot || !plot.data || !plot.layout) return;

    /* 优先内联本地 Plotly，导出文件即可完全离线打开 */
    const localSource = await loadPlotlySource();

    const plotlyTag = localSource
        ? `<script>${localSource}<\/script>`
        : `<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"><\/script>`;

    const html = `
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>${getSafeFilename("Scientific Plot")}</title>
${plotlyTag}
</head>
<body style="margin:0">
<div id="plot" style="width:100%;height:98vh;"></div>
<script>
const data = ${JSON.stringify(plot.data)};
const layout = ${JSON.stringify(plot.layout)};
Plotly.newPlot("plot", data, layout, {responsive:true, displaylogo:false});
<\/script>
</body>
</html>
`;

    const blob = new Blob([html], {
        type: "text/html;charset=utf-8"
    });

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");

    a.href = url;
    a.download = `${getSafeFilename("scientific_plot")}.html`;
    a.click();

    URL.revokeObjectURL(url);
}


/* =========================================================
   清空
========================================================= */

function clearAll() {
    columns = [];
    dataRows = [];
    customTraceNames = [];

    $("manualData").value = "";
    $("dataFile").value = "";

    updatePreviewTable();
    updateTraceNameInputs();
    updateColorPickers();

    setStatus("已清空数据。");
    setDataSummary("未加载数据");

    pushHistory();

    Plotly.purge("plot");

    /* 清空后允许 legend 拖动持久化重新绑定 */
    const plotEl = $("plot");
    if (plotEl) delete plotEl.__legendDragBound;

    drawEmptyState($("plot"));
}


/* =========================================================
   事件绑定
========================================================= */

/* =========================================================
   折叠面板 / 简洁布局
   ========================================================= */

function initCollapse() {
    /*
       专注模式：一键收起 / 展开左右两栏，画布占满
    */
    const workbench = $("workbench");
    const settingsBtn = $("toolSettingsBtn");

    if (workbench && settingsBtn) {
        settingsBtn.addEventListener("click", () => {
            const focus = workbench.classList.toggle("focus-mode");

            settingsBtn.classList.toggle("active", focus);
            settingsBtn.textContent = focus ? "退出专注" : "专注";

            /*
               画布尺寸变化后让 Plotly 重新适配
            */
            window.setTimeout(() => {
                const plot = $("plot");
                if (plot && window.Plotly && plot.data) {
                    Plotly.Plots.resize(plot);
                }
            }, 320);
        });
    }

    document.querySelectorAll(".collapse-head[data-collapse]").forEach(head => {
        head.addEventListener("click", () => {
            const body = document.querySelector(head.dataset.collapse);
            if (!body) return;

            const collapsed = body.classList.toggle("collapsed");

            const arrow = head.querySelector(".collapse-arrow");
            if (arrow) arrow.textContent = collapsed ? "展开" : "收起";

            head.setAttribute("aria-expanded", String(!collapsed));
        });
    });

    /* 属性分组折叠 */
    document.querySelectorAll(".group-head[data-collapse]").forEach(head => {
        head.addEventListener("click", () => {
            const body = document.querySelector(head.dataset.collapse);
            if (!body) return;

            const collapsed = body.classList.toggle("collapsed");

            const arrow = head.querySelector(".group-arrow");
            if (arrow) arrow.textContent = collapsed ? "展开" : "收起";

            head.setAttribute("aria-expanded", String(!collapsed));
        });
    });

    /* 底部数据条 */
    const dockToggle = $("dockToggle");
    const dockBody = $("dockBody");

    if (dockToggle && dockBody) {
        dockToggle.addEventListener("click", () => {
            const collapsed = dockBody.classList.toggle("collapsed");

            const arrow = dockToggle.querySelector(".dock-arrow");
            if (arrow) arrow.textContent = collapsed ? "展开" : "收起";

            dockToggle.setAttribute("aria-expanded", String(!collapsed));

            window.setTimeout(() => {
                const plot = $("plot");
                if (plot && window.Plotly && plot.data) Plotly.Plots.resize(plot);
            }, 260);
        });
    }

    /* 拖动分隔条调整属性栏宽度 */
    initSplitter();

    /* 绘图区自由拖动 */
    initPlotDrag();
}

function initSplitter() {
    const splitter = $("splitter");
    if (!splitter) return;

    const MIN = 220;
    const MAX = 720;
    let dragging = false;

    const applyWidth = width => {
        const w = Math.max(MIN, Math.min(MAX, Math.round(width)));
        document.documentElement.style.setProperty("--inspector-w", w + "px");
    };

    const currentWidth = () => {
        const raw = getComputedStyle(document.documentElement).getPropertyValue("--inspector-w");
        return parseFloat(raw) || 336;
    };

    splitter.addEventListener("pointerdown", event => {
        dragging = true;
        splitter.classList.add("dragging");
        document.body.classList.add("resizing");

        if (typeof splitter.setPointerCapture === "function") {
            try { splitter.setPointerCapture(event.pointerId); } catch (e) {}
        }

        event.preventDefault();
    });

    splitter.addEventListener("pointermove", event => {
        if (!dragging) return;

        /* 属性栏在右侧：指针越往左，属性栏越宽 */
        const right = window.innerWidth;
        applyWidth(right - event.clientX - 12);
    });

    const stop = () => {
        if (!dragging) return;
        dragging = false;
        splitter.classList.remove("dragging");
        document.body.classList.remove("resizing");

        window.setTimeout(() => {
            const plot = $("plot");
            if (plot && window.Plotly && plot.data) Plotly.Plots.resize(plot);
        }, 60);
    };

    splitter.addEventListener("pointerup", stop);
    splitter.addEventListener("pointercancel", stop);

    /* 双击复位 */
    splitter.addEventListener("dblclick", () => {
        applyWidth(336);

        window.setTimeout(() => {
            const plot = $("plot");
            if (plot && window.Plotly && plot.data) Plotly.Plots.resize(plot);
        }, 60);
    });

    /* 记住宽度 */
    splitter.dataset.initWidth = String(currentWidth());
}


/* =========================================================
   中英分离字体
   ========================================================= */

function getFontStack() {
    const en = getValue("enFont", "Times New Roman");
    const zh = getValue("zhFont", "SimSun");
    return `${en}, "${zh}", serif`;
}

function populateFontSelects() {
    const enSel = $("enFont");
    const zhSel = $("zhFont");

    if (enSel) {
        EN_FONT_PRESETS.forEach(([val, label]) => {
            const o = document.createElement("option");
            o.value = val;
            o.textContent = label;
            enSel.appendChild(o);
        });
        enSel.value = "Times New Roman";
    }

    if (zhSel) {
        ZH_FONT_PRESETS.forEach(([val, label]) => {
            const o = document.createElement("option");
            o.value = val;
            o.textContent = label;
            zhSel.appendChild(o);
        });
        zhSel.value = "SimSun";
    }
}


/* =========================================================
   绘图模式统一切换（左侧 tab 与顶部工具栏联动）
   ========================================================= */

/* 仅同步模式相关的视觉状态（不重置曲线命名） */
function syncModeUI(mode) {
    currentMode = normalizeMode(mode);

    document.querySelectorAll(".rail-item").forEach(t => {
        t.classList.toggle("active", t.dataset.mode === currentMode);
    });

    document.querySelectorAll(".mode-panel").forEach(p => {
        p.classList.toggle("active", p.id === "mode-" + currentMode);
    });

    /* 窗口标题联动当前模式（元素存在时；撤销/重做经 syncModeUI 恢复也会刷新） */
    updateGraphWindowTitle();
}

/* 图形窗口标题：Graph 名 + 当前图型中文名（图型名取自注册表） */
function updateGraphWindowTitle() {
    const winTitle = $("plotWinTitle");
    if (!winTitle) return;

    const label = (MODES[currentMode] && MODES[currentMode].label) || currentMode;
    const name = (typeof getActiveGraphName === "function" && getActiveGraphName()) || "Graph1";

    winTitle.textContent = `${name} — ${label}`;
}

function setMode(mode) {
    syncModeUI(mode);

    /* 视图残留复位：切换图型后回到初始视角 */
    plotAreaOffset = { x: 0, y: 0 };
    titleOffset = { x: 0, y: 0 };
    axisTitleOffsets = {};
    applyTitleOffset();

    customTraceNames = [];
    updateTraceNameInputs();
    updateColorPickers();
}


/* =========================================================
   撤销 / 重做（全量状态快照）
   ========================================================= */

/*
   控件清单改为「单一来源」：
   - 各图型面板里的控件在启动时从 DOM 自动收集（加控件不用再登记）；
   - 全局控件 / 动态生成控件在此集中声明一次；
   - 撤销快照、设置持久化、模板导入导出、事件绑定全部从这里取。
   旧做法是在 4 处手写同一份 ID 清单，新增图型必须同时改 4 处，容易漏。
*/
const GLOBAL_CONTROL_IDS = [
    "plotTitle", "xTitle", "yTitle", "zTitle",
    "xScale", "yScale", "gridStyle",
    "lineWidth", "markerSize", "fontSize", "theme",
    "enFont", "zhFont",
    "exportWidth", "exportHeight"
];

/* 由 ensureColorScaleSelector / ensureContourLineSelector 动态创建，各自带 change 监听 */
const DYNAMIC_CONTROL_IDS = ["colorScale", "contourShowLines"];

/* 只进快照、不需要重绘绑定的控件 */
const SNAPSHOT_EXTRA_IDS = ["journalSize"];

let MODE_CONTROL_IDS = [];
let SNAPSHOT_CONTROL_IDS = null;

/* 从各图型面板收集控件 ID（保持 DOM 顺序，快照对比才稳定） */
function collectModeControlIds() {
    if (MODE_CONTROL_IDS.length) return MODE_CONTROL_IDS;

    document.querySelectorAll(".mode-panel").forEach(panel => {
        panel.querySelectorAll("[id]").forEach(el => {
            if (el.id) MODE_CONTROL_IDS.push(el.id);
        });
    });

    return MODE_CONTROL_IDS;
}

/* 需要绑定「改动即重绘」的控件 */
function getRedrawControlIds() {
    return collectModeControlIds().concat(GLOBAL_CONTROL_IDS);
}

/* 需要进撤销快照 / 设置文件的控件 */
function getSnapshotControlIds() {
    if (!SNAPSHOT_CONTROL_IDS) {
        SNAPSHOT_CONTROL_IDS = collectModeControlIds()
            .concat(GLOBAL_CONTROL_IDS)
            .concat(DYNAMIC_CONTROL_IDS)
            .concat(SNAPSHOT_EXTRA_IDS);
    }

    return SNAPSHOT_CONTROL_IDS;
}

function snapshotState() {
    const controls = {};

    getSnapshotControlIds().forEach(id => {
        const el = $(id);
        if (!el) return;

        controls[id] = el.multiple
            ? Array.from(el.selectedOptions).map(o => o.value)
            : el.value;
    });

    return {
        currentMode,
        columns: columns.slice(),
        /*
           dataRows 从不原地修改、只整体替换，
           这里直接共享引用，避免大表每步撤销都深拷贝。
        */
        dataRows,
        customTraceNames: customTraceNames.slice(),
        customColors: customColors.slice(),
        legendPosition: { ...legendPosition },
        manualData: getValue("manualData"),
        controls,

        /* 视图状态也进快照，撤销能回退拖动结果 */
        view: {
            area: { ...plotAreaOffset },
            title: { ...titleOffset },
            axisTitles: JSON.parse(JSON.stringify(axisTitleOffsets))
        }
    };
}

function restoreState(snap) {
    restoring = true;

    currentMode = snap.currentMode;
    columns = (snap.columns || []).slice();
    /* 数据数组共享快照引用（从不原地修改） */
    dataRows = snap.dataRows || [];
    customTraceNames = (snap.customTraceNames || []).slice();
    customColors = (snap.customColors || []).slice();
    legendPosition = snap.legendPosition ? { ...snap.legendPosition } : legendPosition;

    /* 恢复视图状态 */
    if (snap.view) {
        plotAreaOffset = snap.view.area ? { ...snap.view.area } : { x: 0, y: 0 };
        titleOffset = snap.view.title ? { ...snap.view.title } : { x: 0, y: 0 };
        axisTitleOffsets = snap.view.axisTitles
            ? JSON.parse(JSON.stringify(snap.view.axisTitles))
            : {};
    }

    const manual = $("manualData");
    if (manual) manual.value = snap.manualData || "";

    /*
       列集变化后（如跨数据集撤销）先重建 option，
       再按快照值回填选中项，否则多选框匹配不到 option。
    */
    populateAllSelects();

    Object.keys(snap.controls || {}).forEach(id => {
        const el = $(id);
        if (!el) return;

        const val = snap.controls[id];

        if (el.multiple) {
            Array.from(el.options).forEach(o => {
                o.selected = val.includes(o.value);
            });
        } else {
            el.value = Array.isArray(val) ? val[0] : val;
        }
    });

    ensureColorScaleSelector();
    ensureContourLineSelector();
    syncModeUI(currentMode);
    updateTraceNameInputs();
    updateColorPickers();
    updatePreviewTable();

    restoring = false;
    drawPlot();
    updateUndoRedoButtons();
}

function pushHistory() {
    if (restoring) return;

    const snap = snapshotState();

    /*
       去重：先比 dataRows 引用（===），引用相同再序列化其余轻量字段，
       避免大表每步撤销都做全量 JSON.stringify。
    */
    if (historyIndex >= 0) {
        const prev = historyStack[historyIndex];

        const same = prev.dataRows === snap.dataRows &&
            JSON.stringify(
                Object.assign({}, prev, { dataRows: null })
            ) === JSON.stringify(
                Object.assign({}, snap, { dataRows: null })
            );

        if (same) return;
    }

    historyStack = historyStack.slice(0, historyIndex + 1);
    historyStack.push(snap);

    if (historyStack.length > HISTORY_LIMIT) {
        historyStack.shift();
    }

    historyIndex = historyStack.length - 1;
    updateUndoRedoButtons();
}

function undo() {
    if (historyIndex <= 0) return;
    historyIndex--;
    restoreState(historyStack[historyIndex]);
}

function redo() {
    if (historyIndex >= historyStack.length - 1) return;
    historyIndex++;
    restoreState(historyStack[historyIndex]);
}

function updateUndoRedoButtons() {
    const undoBtn = $("toolUndoBtn");
    const redoBtn = $("toolRedoBtn");

    if (undoBtn) undoBtn.disabled = historyIndex <= 0;
    if (redoBtn) redoBtn.disabled = historyIndex >= historyStack.length - 1;
}


/* =========================================================
   多图形标签页（Origin 式多窗口）
   ---------------------------------------------------------
   每个图形是一份完整快照（含自己的数据引用、控件值与历史栈），
   切换图形时把全局状态整体换掉，互不干扰。
   ========================================================= */

let graphDocs = [];
let activeGraphIndex = 0;

/* 快照深拷贝（数据数组共享引用，数据只整体替换、从不原地修改） */
function copySnapshot(snap) {
    const controls = {};

    Object.keys(snap.controls || {}).forEach(id => {
        const v = snap.controls[id];
        controls[id] = Array.isArray(v) ? v.slice() : v;
    });

    return {
        currentMode: snap.currentMode,
        columns: (snap.columns || []).slice(),
        dataRows: snap.dataRows,
        customTraceNames: (snap.customTraceNames || []).slice(),
        customColors: (snap.customColors || []).slice(),
        legendPosition: Object.assign({}, snap.legendPosition || {}),
        manualData: snap.manualData || "",
        controls,
        view: JSON.parse(JSON.stringify(snap.view || {}))
    };
}

function createGraphDoc(name, fromSnap) {
    const snap = copySnapshot(fromSnap || snapshotState());

    return {
        name,
        snap,
        history: [copySnapshot(snap)],
        historyIndex: 0
    };
}

/* 把当前全局状态写回正在编辑的图形文档 */
function syncActiveGraphDoc() {
    const doc = graphDocs[activeGraphIndex];
    if (!doc) return;

    doc.snap = copySnapshot(snapshotState());
    doc.history = historyStack;
    doc.historyIndex = historyIndex;
}

function getActiveGraphName() {
    const doc = graphDocs[activeGraphIndex];
    return doc ? doc.name : "Graph1";
}

function renderGraphTabs() {
    const box = $("graphTabs");
    if (!box) return;

    box.innerHTML = "";

    graphDocs.forEach((doc, i) => {
        const tab = document.createElement("button");
        tab.type = "button";
        tab.className = "graph-tab" + (i === activeGraphIndex ? " active" : "");
        tab.title = "单击切换，双击重命名";
        tab.setAttribute("role", "tab");
        tab.setAttribute("aria-selected", i === activeGraphIndex ? "true" : "false");

        const label = document.createElement("span");
        label.textContent = doc.name;
        tab.appendChild(label);

        if (graphDocs.length > 1) {
            const close = document.createElement("i");
            close.className = "tab-close";
            close.textContent = "×";
            close.title = "关闭该图形";

            close.addEventListener("click", event => {
                event.stopPropagation();
                closeGraph(i);
            });

            tab.appendChild(close);
        }

        tab.addEventListener("click", () => switchGraph(i));

        tab.addEventListener("dblclick", () => renameGraph(i));

        box.appendChild(tab);
    });

    const add = document.createElement("button");
    add.type = "button";
    add.className = "graph-tab-add";
    add.textContent = "＋";
    add.title = "新建图形（沿用当前数据与设置）";
    add.addEventListener("click", newGraph);

    box.appendChild(add);
}

function switchGraph(index) {
    if (index === activeGraphIndex || !graphDocs[index]) return;

    syncActiveGraphDoc();

    activeGraphIndex = index;

    const doc = graphDocs[index];

    historyStack = doc.history;
    historyIndex = doc.historyIndex;

    restoreState(doc.snap);

    renderGraphTabs();
    updateGraphWindowTitle();
    updateUndoRedoButtons();
}

function newGraph() {
    syncActiveGraphDoc();

    const used = graphDocs.map(d => d.name);

    let n = graphDocs.length + 1;
    while (used.includes("Graph" + n)) n++;

    graphDocs.push(createGraphDoc("Graph" + n));

    activeGraphIndex = graphDocs.length - 1;

    const doc = graphDocs[activeGraphIndex];

    historyStack = doc.history;
    historyIndex = doc.historyIndex;

    restoreState(doc.snap);

    renderGraphTabs();
    updateGraphWindowTitle();
    setStatus("已新建 " + doc.name);
}

function closeGraph(index) {
    if (graphDocs.length <= 1) {
        clearAll();
        return;
    }

    syncActiveGraphDoc();

    const [removed] = graphDocs.splice(index, 1);

    if (activeGraphIndex >= graphDocs.length) {
        activeGraphIndex = graphDocs.length - 1;
    } else if (index < activeGraphIndex) {
        activeGraphIndex--;
    }

    const doc = graphDocs[activeGraphIndex];

    historyStack = doc.history;
    historyIndex = doc.historyIndex;

    restoreState(doc.snap);

    renderGraphTabs();
    updateGraphWindowTitle();
    updateUndoRedoButtons();
    setStatus("已关闭 " + removed.name);
}

function renameGraph(index) {
    const doc = graphDocs[index];
    if (!doc) return;

    const name = window.prompt("图形名称", doc.name);

    if (!name || !name.trim()) return;

    doc.name = name.trim().slice(0, 40);

    if (index === activeGraphIndex) updateGraphWindowTitle();

    renderGraphTabs();
}

/* 启动时建立第一个图形文档 */
function initGraphDocs() {
    graphDocs = [createGraphDoc("Graph1")];
    activeGraphIndex = 0;

    renderGraphTabs();
    updateGraphWindowTitle();
}


/*
    输入防抖：
    文本 / 数字输入每键入不必立刻重绘，
    300ms 内连续键入只提交一次历史并重绘；
    blur 时立即提交（清掉未触发的定时器）。
*/
let redrawDebounceTimer = null;

const DEBOUNCE_INPUT_IDS = [
    "plotTitle",
    "xTitle",
    "yTitle",
    "zTitle",
    "lineWidth",
    "markerSize",
    "fontSize",
    "funcExpr"
];

function debouncedHistoryDraw() {
    if (redrawDebounceTimer) clearTimeout(redrawDebounceTimer);

    redrawDebounceTimer = setTimeout(() => {
        redrawDebounceTimer = null;
        pushHistory();
        drawPlot();
    }, 300);
}

function flushHistoryDraw() {
    if (!redrawDebounceTimer) return;

    clearTimeout(redrawDebounceTimer);
    redrawDebounceTimer = null;

    pushHistory();
    drawPlot();
}


/* =========================================================
    设置持久化 / 模板导入导出 / 离散色板库
    ========================================================= */

const SETTINGS_STORAGE_KEY = "ypp_settings_v1";

/* 启动时从 localStorage 读入内存的设置 */
let savedSettings = null;

let settingsSaveTimer = null;

/*
    离散色板库：一键切换整套曲线配色。
    色板长度不足曲线数时由调用方循环取色补齐。
*/
const PALETTES = {
    "论文默认": [
        "#253f5f", "#b24a3b", "#2f6f4e",
        "#7a4fa3", "#c47f1f", "#3b7ea1"
    ],
    "Okabe-Ito（色盲安全）": [
        "#000000", "#E69F00", "#56B4E9", "#009E73",
        "#F0E442", "#0072B2", "#D55E00", "#CC79A7"
    ],
    "Nature 风格": [
        "#3B4CC0", "#B40426", "#4DAF4A",
        "#984EA3", "#FF7F00", "#A65628"
    ],
    "Science 风格": [
        "#0C5DA5", "#00B945", "#FF9500",
        "#FF2C00", "#845B97", "#474747"
    ],
    "柔和粉彩": [
        "#8ECFC9", "#FFBE7A", "#FA7F6F",
        "#82B0D2", "#BEB8DC", "#E7DAD2"
    ]
};

/* 采集当前全部绘图设置（控件组与撤销快照一致，数据本身不存） */
function collectSettings() {
    const controls = {};

    getSnapshotControlIds().forEach(id => {
        const el = $(id);
        if (!el) return;

        controls[id] = el.multiple
            ? Array.from(el.selectedOptions).map(o => o.value)
            : el.value;
    });

    return {
        controls,
        customColors: customColors.slice(),
        customTraceNames: customTraceNames.slice(),
        legendPosition: { ...legendPosition }
    };
}

function saveSettingsDebounced() {
    if (settingsSaveTimer) clearTimeout(settingsSaveTimer);

    settingsSaveTimer = setTimeout(() => {
        settingsSaveTimer = null;

        try {
            const text = JSON.stringify(collectSettings());

            /* 防御：序列化结果异常超大（如控件里塞了长文本）时放弃写入 */
            if (text.length > 500 * 1024) return;

            localStorage.setItem(SETTINGS_STORAGE_KEY, text);
        } catch (err) {
            /* 隐私模式 / 存储满等场景静默忽略 */
        }
    }, 500);
}

function loadSavedSettings() {
    try {
        const raw = localStorage.getItem(SETTINGS_STORAGE_KEY);
        if (!raw) return null;
        return JSON.parse(raw);
    } catch (err) {
        return null;
    }
}

/*
    按快照回填控件值（模板导入与 localStorage 恢复共用）：
    仅当 option 存在时才写入，避免多选框选中不存在的列。
*/
function applyControlValues(controls) {
    if (!controls || typeof controls !== "object") return;

    Object.keys(controls).forEach(id => {
        const el = $(id);
        if (!el) return;

        const val = controls[id];

        if (el.multiple) {
            const opts = Array.from(el.options).map(o => o.value);
            const picked = (Array.isArray(val) ? val : []).filter(v => opts.includes(v));

            if (!picked.length) return;

            Array.from(el.options).forEach(o => {
                o.selected = picked.includes(o.value);
            });
        } else if (el.tagName === "SELECT") {
            const has = Array.from(el.options).some(o => o.value === val);
            if (has) el.value = val;
        } else {
            el.value = Array.isArray(val) ? val[0] : val;
        }
    });
}

/* 恢复配色 / 曲线命名 / 图例位置 */
function applyAppearanceSettings(obj) {
    if (Array.isArray(obj.customColors) && obj.customColors.length) {
        customColors = obj.customColors.slice();
    }

    if (Array.isArray(obj.customTraceNames)) {
        customTraceNames = obj.customTraceNames.slice();
    }

    if (obj.legendPosition && typeof obj.legendPosition === "object") {
        legendPosition = { ...obj.legendPosition };
    }
}

/*
    afterDataLoaded 中 populateAllSelects() 之后调用：
    把已保存的控件值回填到重建后的 option 上。
*/
function applySavedControls() {
    if (!savedSettings) return;

    applyControlValues(savedSettings.controls);
    applyAppearanceSettings(savedSettings);
}

function exportTemplate() {
    const obj = collectSettings();
    obj.mode = currentMode;

    const blob = new Blob([JSON.stringify(obj, null, 2)], {
        type: "application/json;charset=utf-8"
    });

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");

    a.href = url;
    a.download = "plot-template.json";
    a.click();

    URL.revokeObjectURL(url);
    setStatus("模板已导出为 plot-template.json。");
}

function importTemplate(file) {
    if (!file) return;

    const reader = new FileReader();

    reader.onload = () => {
        try {
            const obj = JSON.parse(String(reader.result || ""));
            applySettings(obj);
        } catch (err) {
            setStatus("模板解析失败：" + err.message);
        }
    };

    reader.onerror = () => setStatus("模板读取失败。");
    reader.readAsText(file);
}

/* 应用模板：切模式 → 回填控件 → 恢复外观 → 入栈 → 重绘 */
function applySettings(obj) {
    if (!obj || typeof obj !== "object") return;

    if (obj.mode) syncModeUI(obj.mode);

    applyControlValues(obj.controls);
    applyAppearanceSettings(obj);

    updateTraceNameInputs();
    updateColorPickers();
    updateCustomColorsInput();

    pushHistory();
    drawPlot();

    setStatus("模板已加载。");
}

/* 启动时填充色板下拉框，第一项为「论文默认」 */
function populatePaletteSelect() {
    const el = $("paletteSelect");
    if (!el) return;

    el.innerHTML = "";

    Object.keys(PALETTES).forEach(key => {
        const o = document.createElement("option");
        o.value = key;
        o.textContent = key;
        el.appendChild(o);
    });

    el.value = "论文默认";
}


function bindEvents() {
    const parseManualBtn = $("parseManualBtn");

    if (parseManualBtn) {
        parseManualBtn.addEventListener("click", () => {
            try {
                const text = getValue("manualData");

                if (!text.trim()) {
                    setStatus("请先粘贴数据。");
                    return;
                }

                parseTextData(text);
            } catch (err) {
                setStatus("解析失败：" + err.message);
            }
        });
    }

    const dataFile = $("dataFile");

    if (dataFile) {
        dataFile.addEventListener("change", async event => {
            const file = event.target.files[0];
            if (!file) return;

            try {
                const name = file.name.toLowerCase();

                if (name.endsWith(".xls") || name.endsWith(".xlsx")) {
                    const buffer = await file.arrayBuffer();
                    parseExcelData(buffer);
                } else {
                    const text = await file.text();
                    parseTextData(text);
                }
            } catch (err) {
                setStatus("文件读取失败：" + err.message);
            }
        });
    }

    const sheetSelect = $("sheetSelect");

    if (sheetSelect) {
        sheetSelect.addEventListener("change", () => {
            loadSheet(Number(sheetSelect.value));
        });
    }

    /* 左侧图型导航 */
    document.querySelectorAll(".rail-item").forEach(item => {
        item.addEventListener("click", () => {
            setMode(item.dataset.mode);
            pushHistory();
            drawPlot();
        });
    });

    /* 期刊尺寸预设 */
    const journalSize = $("journalSize");
    if (journalSize) {
        journalSize.addEventListener("change", () => {
            const preset = {
                single: [1020, 750],
                double: [2040, 1500],
                slide: [1920, 1080],
                square: [1400, 1400]
            }[journalSize.value];

            if (preset) {
                const w = $("exportWidth");
                const h = $("exportHeight");
                if (w) w.value = preset[0];
                if (h) h.value = preset[1];
            }

            pushHistory();
        });
    }

    /*
       顶部工具栏：导入 / 新建 / 撤销 / 重做 / 绘制 / 导出 / 类型
    */
    const toolImportBtn = $("toolImportBtn");
    if (toolImportBtn) {
        toolImportBtn.addEventListener("click", () => {
            const file = $("dataFile");
            if (file) file.click();
        });
    }

    const toolNewBtn = $("toolNewBtn");
    if (toolNewBtn) toolNewBtn.addEventListener("click", clearAll);

    const toolUndoBtn = $("toolUndoBtn");
    if (toolUndoBtn) toolUndoBtn.addEventListener("click", undo);

    const toolRedoBtn = $("toolRedoBtn");
    if (toolRedoBtn) toolRedoBtn.addEventListener("click", redo);

    const toolDrawBtn = $("toolDrawBtn");
    if (toolDrawBtn) toolDrawBtn.addEventListener("click", drawPlot);

    const toolResetBtn = $("toolResetBtn");
    if (toolResetBtn) toolResetBtn.addEventListener("click", resetPlotView);

    const toolPngBtn = $("toolPngBtn");
    if (toolPngBtn) toolPngBtn.addEventListener("click", () => downloadPlot("png"));

    const toolSvgBtn = $("toolSvgBtn");
    if (toolSvgBtn) toolSvgBtn.addEventListener("click", () => downloadPlot("svg"));

    const toolHtmlBtn = $("toolHtmlBtn");
    if (toolHtmlBtn) toolHtmlBtn.addEventListener("click", exportHtml);

    /*
       键盘快捷键：Ctrl+Z 撤销，Ctrl+Y / Ctrl+Shift+Z 重做，Ctrl+Enter 绘制
       焦点在输入框内时不抢占浏览器原生的撤销 / 重做。
    */
    document.addEventListener("keydown", event => {
        const mod = event.ctrlKey || event.metaKey;
        const key = event.key.toLowerCase();
        const fromInput = ["INPUT", "TEXTAREA", "SELECT"].includes(
            (event.target && event.target.tagName) || ""
        );

        if (mod && (key === "z" || key === "y")) {
            if (fromInput) return;

            event.preventDefault();

            if (key === "y" || event.shiftKey) {
                redo();
            } else {
                undo();
            }
        } else if (mod && event.key === "Enter") {
            event.preventDefault();
            drawPlot();
        } else if (mod && key === "o" && !fromInput) {
            /* 与「导入」按钮一致：弹出文件选择框 */
            event.preventDefault();
            const file = $("dataFile");
            if (file) file.click();
        } else if (key === "escape" && fromInput) {
            event.target.blur();
        }
    });

    /*
       控件清单由注册表自动生成（图型面板从 DOM 收集 + 全局控件常量），
       不再手写 ID 数组。
       colorScale / contourShowLines 不在其中：它们在 ensure* 里已各自
       挂过 change 监听，重复绑定会让一次改动重绘两遍。
    */
    const redrawIds = getRedrawControlIds();


    redrawIds.forEach(id => {
        const el = $(id);
        if (!el) return;

        el.addEventListener("change", () => {
            updateTraceNameInputs();
            updateColorPickers();
            pushHistory();
            drawPlot();
        });

        /* 文本 / 数字输入：300ms 防抖重绘，blur 时立即提交 */
        el.addEventListener("input", () => {
            if (DEBOUNCE_INPUT_IDS.includes(id)) {
                debouncedHistoryDraw();
            }
        });

        if (DEBOUNCE_INPUT_IDS.includes(id)) {
            el.addEventListener("blur", flushHistoryDraw);
        }
    });

    /*
       设置持久化：任何控件 change 后防抖写入 localStorage。
       绑定在 document 上（冒泡阶段），元素不存在也不报错。
    */
    document.addEventListener("change", saveSettingsDebounced);

    /* 离散色板库 */
    const paletteSelect = $("paletteSelect");
    if (paletteSelect) {
        paletteSelect.addEventListener("change", () => {
            const pal = PALETTES[paletteSelect.value];
            if (!pal || !pal.length) return;

            const count = getCurrentTraceBaseNames().length;

            /* 不足曲线数时循环取色补齐 */
            customColors = count > 0
                ? Array.from({ length: count }, (_, i) => pal[i % pal.length])
                : pal.slice();

            updateCustomColorsInput();
            updateColorPickers();
            pushHistory();
            drawPlot();
        });
    }

    /* 模板导入导出 */
    const toolTplSaveBtn = $("toolTplSaveBtn");
    if (toolTplSaveBtn) {
        toolTplSaveBtn.addEventListener("click", exportTemplate);
    }

    const toolTplLoadBtn = $("toolTplLoadBtn");
    const tplFile = $("tplFile");

    if (toolTplLoadBtn && tplFile) {
        toolTplLoadBtn.addEventListener("click", () => tplFile.click());
    }

    if (tplFile) {
        tplFile.addEventListener("change", () => {
            const file = tplFile.files && tplFile.files[0];
            importTemplate(file);
            /* 清空以便下次可选同一文件 */
            tplFile.value = "";
        });
    }
}


/* =========================================================
   初始化
========================================================= */

document.addEventListener("DOMContentLoaded", () => {
    ensureColorScaleSelector();
    ensureContourLineSelector();

    /* 读入 localStorage 保存的设置（加载数据后回填） */
    savedSettings = loadSavedSettings();

    populatePaletteSelect();

    bindEvents();
    initCollapse();
    populateFontSelects();
    updatePreviewTable();
    updateTraceNameInputs();
    updateColorPickers();

    /*
       建立初始基线快照，使第一次导入数据后可以撤销回空状态
    */
    pushHistory();
    updateUndoRedoButtons();

    /* 建立第一个图形文档并渲染标签页 */
    initGraphDocs();

    drawEmptyState($("plot"));

    /* 绘图插件桥：同源 /api 存在时自动加载外部提交的数据 */
    initExternalLoad();
});


/* =========================================================
   外部数据自动加载（DSH 绘图插件桥）
   ---------------------------------------------------------
   当本页由绘图插件托管（http://127.0.0.1:<port>/）且插件
   已提交过数据时，启动后自动拉取 /api/params.json 与
   /api/data.csv，加载数据并按参数绘图。
   file:// 直接打开或普通静态托管下 /api 不存在，
   fetch 失败即静默跳过，完全不打扰离线用法。
   ========================================================= */

function initExternalLoad() {
    Promise.all([
        fetch("/api/params.json?" + Date.now(), { cache: "no-store" }),
        fetch("/api/data.csv?" + Date.now(), { cache: "no-store" })
    ])
        .then(([paramsRes, dataRes]) => {
            if (!paramsRes.ok || !dataRes.ok) return;

            return Promise.all([paramsRes.json(), dataRes.text()]);
        })
        .then(result => {
            if (!result) return;

            const [params, text] = result;

            if (!text.trim()) return;

            parseTextData(text);

            if (params && typeof params === "object") {
                if (params.mode) setMode(params.mode);

                if (params.controls) applyControlValues(params.controls);

                applyAppearanceSettings(params);

                pushHistory();
            }

            const label = (params && params.title) ? "：" + params.title : "";
            setStatus("插件数据已加载" + label);

            drawPlot();
        })
        .catch(() => {
            /* 无 /api 端点（离线直接打开）时静默跳过 */
        });
}
