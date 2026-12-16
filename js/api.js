/**
 * WPS JSAPI 封装层
 *
 * 桌面端 WPS 加载项的 Application 为同步对象；这里统一做容错包装，
 * 使上层业务代码不必关心对象获取方式与个别接口的差异。
 */

(function (global) {
    'use strict';

    /* ------------------------------------------------------------------ *
     * 基础对象获取
     * ------------------------------------------------------------------ */

    function getApp() {
        if (global.Application) { return global.Application; }
        if (global.wps && global.wps.Application) { return global.wps.Application; }
        throw new Error('未找到 WPS Application 对象');
    }

    function getWps() {
        if (global.wps) { return global.wps; }
        if (global.Application) { return global.Application; }
        throw new Error('未找到 WPS 全局对象');
    }

    /** 当前活动工作表 */
    function getActiveSheet() {
        return getApp().ActiveSheet;
    }

    /** 当前活动工作簿 */
    function getActiveWorkbook() {
        return getApp().ActiveWorkbook;
    }

    /* ------------------------------------------------------------------ *
     * 地址与坐标工具
     * ------------------------------------------------------------------ */

    /** 列号 → 列字母，1 → A */
    function colLetter(col) {
        var s = '';
        var n = col;
        while (n > 0) {
            var r = (n - 1) % 26;
            s = String.fromCharCode(65 + r) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    }

    /** 列字母 → 列号，A → 1 */
    function colIndex(letter) {
        var n = 0;
        var s = String(letter).toUpperCase();
        for (var i = 0; i < s.length; i++) {
            n = n * 26 + (s.charCodeAt(i) - 64);
        }
        return n;
    }

    /** 单元格地址 → {row, col}，"B12" → {row:12, col:2} */
    function parseCell(addr) {
        var m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(addr).trim());
        if (!m) { return null; }
        return { row: parseInt(m[2], 10), col: colIndex(m[1]) };
    }

    /** 工作表最大行数，用于识别整列选区 */
    var MAX_ROW = 1048576;

    /** 单次批量读取的单元格数上限，防止误选整列/超大区域时卡死界面 */
    var MAX_READ_CELLS = 200000;

    /** 区域地址 → {r1, c1, r2, c2}，兼容 "$A$1:$C$5" / "A1" / "A:A" / "A1:C5" */
    function parseAddress(addr) {
        if (!addr) { return null; }
        var text = String(addr).trim().replace(/\$/g, '');
        var parts = text.split(':');
        var first = parseCell(parts[0]);

        if (!first) {
            // 整列形式 "A:A"
            var m = /^([A-Za-z]+):([A-Za-z]+)$/.exec(text);
            if (!m) { return null; }
            var c1 = colIndex(m[1]);
            var c2 = colIndex(m[2]);
            return { r1: 1, c1: Math.min(c1, c2), r2: 1048576, c2: Math.max(c1, c2), wholeColumn: true };
        }

        if (parts.length === 1) {
            return { r1: first.row, c1: first.col, r2: first.row, c2: first.col, wholeColumn: false };
        }

        var second = parseCell(parts[1]);
        if (!second) { return null; }

        var r2 = Math.max(first.row, second.row);
        var c2 = Math.max(first.col, second.col);

        // 选区延伸到了工作表最后一行，说明用户选中的是整列
        // （WPS 中点列头可能返回 "B:B"，也可能返回 "B1:B1048576"）
        var wholeColumn = (r2 >= MAX_ROW);

        return {
            r1: Math.min(first.row, second.row),
            c1: Math.min(first.col, second.col),
            r2: r2,
            c2: c2,
            wholeColumn: wholeColumn
        };
    }

    /** 坐标 → 区域地址 */
    function buildAddress(r1, c1, r2, c2) {
        return colLetter(c1) + r1 + ':' + colLetter(c2) + r2;
    }

    /* ------------------------------------------------------------------ *
     * Range 读写
     * ------------------------------------------------------------------ */

    /**
     * 读取区域的格式化文本，返回二维数组。
     * 单格返回 [[text]]，多格返回 [[...], [...]]。
     */
    function readTexts(range) {
        // 先按范围尺寸拦截超大选区，避免 WPS 直接读整列/百万格把界面拖死
        var errs = [];
        var box = rangeToBox(range, errs);
        if (box) {
            var cellCount = (box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1);
            if (cellCount > MAX_READ_CELLS) {
                throw new Error('选区过大（约 ' + cellCount + ' 个单元格），请缩小选区后再试。');
            }
        }

        var raw;
        try {
            raw = range.Text;
            if (typeof raw === 'function') { raw = raw.call(range); }
        } catch (e) { raw = null; }
        var matrix = toMatrix(raw);

        // WPS 对多格范围读 .Text 时可能只返回首格（矩阵 1x1）。用 RC 计数校验，
        // 若发现维度不符，则逐格读取补全，保证返回的二维数组与范围一致。
        if (box) {
            var needRows = box.r2 - box.r1 + 1;
            var needCols = box.c2 - box.c1 + 1;
            var gotRows = matrix.length;
            var gotCols = matrix[0] ? matrix[0].length : 0;
            if ((needRows > 1 || needCols > 1) && (gotRows < needRows || gotCols < needCols)) {
                var grid = [];
                for (var r = 1; r <= needRows; r++) {
                    var rowArr = [];
                    for (var c = 1; c <= needCols; c++) {
                        var cell = null;
                        try { cell = range.Cells.Item(r, c); } catch (e1) { cell = null; }
                        var t = '';
                        if (cell) {
                            try {
                                t = cell.Text;
                                if (typeof t === 'function') { t = t.call(cell); }
                            } catch (e2) { t = ''; }
                        }
                        rowArr.push(t === null || t === undefined ? '' : t);
                    }
                    grid.push(rowArr);
                }
                return grid;
            }
        }
        return matrix;
    }

    /**
     * 读取区域的原始值，返回二维数组。
     *
     * WPS JSAPI 中 Value 是取值方法，部分版本读出来是 undefined；
     * Value2 是可读写的底层属性，优先用它，并兼容"方法形态"的老版本。
     */
    function readValues(range) {
        var raw;
        try {
            raw = range.Value2;
            if (typeof raw === 'function') { raw = raw.call(range); }
        } catch (e) {
            try {
                raw = range.Value;
                if (typeof raw === 'function') { raw = raw.call(range); }
            } catch (e2) { raw = null; }
        }
        return toMatrix(raw);
    }

    /** 读取单个单元格的公式字符串（WPS 对区域只返回首格，故按格读取最稳妥） */
    function readFormulaScalar(range) {
        var v;
        try { v = range.Formula; } catch (e) { return ''; }
        if (typeof v === 'function') {
            try { v = v.call(range); } catch (e2) { return ''; }
        }
        if (Array.isArray(v)) { v = (v[0] && Array.isArray(v[0])) ? v[0][0] : v[0]; }
        return v === null || v === undefined ? '' : v;
    }

    /** 是否像公式文本（以 = 开头，忽略前导空白） */
    function isFormulaText(v) {
        return typeof v === 'string' && v.replace(/^\s+/, '').charAt(0) === '=';
    }

    /**
     * 读取单个单元格的"计算结果"。
     *
     * WPS 各版本读取方式不一致：Value2 可能是属性/方法且可能返回公式文本，
     * Value 在部分版本是方法形态（Value() 取值）。这里依次尝试 Value2 / Value / Text，
     * 跳过仍以 "=" 开头的公式文本，取真正的值；都拿不到再退回首个候选。
     */
    function readValueScalar(range) {
        var cands = [];
        function push(v) {
            if (v === undefined || v === null) { return; }
            if (Array.isArray(v)) { v = (v[0] && Array.isArray(v[0])) ? v[0][0] : v[0]; }
            if (v === undefined || v === null) { return; }
            cands.push(v);
        }
        // 1) Value2
        try {
            var v2 = range.Value2;
            push(typeof v2 === 'function' ? v2.call(range) : v2);
        } catch (e1) {}
        // 2) Value（可能是方法）
        try {
            var v1 = range.Value;
            push(typeof v1 === 'function' ? v1.call(range) : v1);
        } catch (e2) {}
        // 3) Text
        try {
            var tx = range.Text;
            push(typeof tx === 'function' ? tx.call(range) : tx);
        } catch (e3) {}

        for (var i = 0; i < cands.length; i++) {
            if (!isFormulaText(cands[i])) {
                return cands[i] === null || cands[i] === undefined ? '' : cands[i];
            }
        }
        return cands.length ? cands[0] : '';
    }

    /** 把接口返回值统一成二维数组 */
    function toMatrix(raw) {
        if (raw === null || raw === undefined) { return [['']]; }
        if (Array.isArray(raw)) {
            if (raw.length === 0) { return [['']]; }
            if (Array.isArray(raw[0])) { return raw; }
            // 一维数组：判断是"单行"还是"单列"
            return [raw];
        }
        return [[raw]];
    }

    /**
     * 批量写入值。data 为二维数组。
     *
     * 关键：WPS JSAPI 的 Range.Value 是只读的取值方法，直接赋值会抛
     * "Cannot redefine property: Value"，必须用 Value2 写入。
     */
    function writeValues(range, data) {
        try {
            var v2 = range.Value2;
            if (typeof v2 === 'function') { v2.call(range, data); }
            else { range.Value2 = data; }
        } catch (e) {
            if (global.Logger) { global.Logger.error('Value2 写入失败:', e && e.message); }
            throw e;
        }
    }

    /**
     * 批量写入公式。data 为二维数组，每项形如 "=SUM(A1:A2)"。
     */
    function writeFormulas(range, data) {
        range.Formula = data;
    }

    /** 读取区域的公式文本，返回二维数组 */
    function readFormulas(range) {
        return toMatrix(range.Formula);
    }

    /** 设置区域数字格式 */
    function setNumberFormat(range, fmt) {
        try {
            range.NumberFormat = fmt;
        } catch (e) {
            global.Logger.warn('设置数字格式失败:', e && e.message);
        }
    }

    /* ------------------------------------------------------------------ *
     * 选区与裁剪
     * ------------------------------------------------------------------ */

    /**
     * 获取当前选区信息。
     * 返回 { address, r1, c1, r2, c2, wholeColumn, count, sheetName }
     */
    function readObjProp(obj, name) {
        var v;
        try { v = obj[name]; } catch (e) { return { ok: false, err: name + ':' + (e && e.message) }; }
        if (typeof v === 'function') {
            try { return { ok: true, value: v.call(obj) }; } catch (e1) {
                try { return { ok: true, value: v.call(obj, false, false) }; } catch (e2) {
                    return { ok: false, err: name + '():' + (e1 && e1.message) };
                }
            }
        }
        return { ok: true, value: v };
    }

    function rangeToBox(rng, errs) {
        var rowRes = readObjProp(rng, 'Row');
        var colRes = readObjProp(rng, 'Column');
        if (!rowRes.ok || !colRes.ok) {
            if (!rowRes.ok) { errs.push(rowRes.err); }
            if (!colRes.ok) { errs.push(colRes.err); }
            return null;
        }
        var r1 = parseInt(rowRes.value, 10);
        var c1 = parseInt(colRes.value, 10);
        if (!r1 || !c1) { errs.push('Row/Column无效'); return null; }

        var rowsCount = 1;
        var colsCount = 1;
        try {
            var rowsObj = rng.Rows;
            if (typeof rowsObj === 'function') { rowsObj = rowsObj.call(rng); }
            var rc = readObjProp(rowsObj, 'Count');
            if (rc.ok && rc.value) { rowsCount = parseInt(rc.value, 10) || 1; }
        } catch (e1) { /* ignore */ }
        try {
            var colsObj = rng.Columns;
            if (typeof colsObj === 'function') { colsObj = colsObj.call(rng); }
            var cc = readObjProp(colsObj, 'Count');
            if (cc.ok && cc.value) { colsCount = parseInt(cc.value, 10) || 1; }
        } catch (e2) { /* ignore */ }

        var r2 = r1 + rowsCount - 1;
        var c2 = c1 + colsCount - 1;
        var wholeColumn = (r2 >= MAX_ROW);
        return { r1: r1, c1: c1, r2: r2, c2: c2, wholeColumn: wholeColumn };
    }

    /**
     * 可靠地求一个 Range 的矩形范围。
     *
     * WPS 中各种版本差异很大：Address 可能是方法/字符串且有时只返回活动单元格；
     * Row/Column/Rows.Count/Columns.Count 更可靠。这里同时尝试 Address 与 RC 计数，
     * 取"覆盖单元格更多"的那个，避免多格选区被误判成单格。
     */
    function getRangeBox(rng, errs) {
        if (!rng) { return null; }
        var byRC = null;
        try { byRC = rangeToBox(rng, errs || []); } catch (e) { byRC = null; }

        var byAddr = null;
        var addrRes = readObjProp(rng, 'Address');
        var addr = addrRes.ok ? addrRes.value : '';
        if (addr && typeof addr === 'string') {
            byAddr = parseAddress(addr);
        }
        if (!byAddr) {
            var addrLocal = readObjProp(rng, 'AddressLocal');
            if (addrLocal.ok && addrLocal.value && typeof addrLocal.value === 'string') {
                byAddr = parseAddress(addrLocal.value);
            }
        }

        function area(b) {
            if (!b) { return 0; }
            return (b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1);
        }
        if (byRC && byAddr) {
            return area(byRC) >= area(byAddr) ? byRC : byAddr;
        }
        return byRC || byAddr;
    }

    function requestSelectionRefresh() {
        try {
            var root = global.wps && global.wps.PluginStorage ? global.wps.PluginStorage : null;
            if (root && root.setItem) { root.setItem('wps_tool_sel_req', String(Date.now())); }
        } catch (e0) {}
        try {
            var app = getApp();
            if (app && app.PluginStorage && app.PluginStorage.setItem) { app.PluginStorage.setItem('wps_tool_sel_req', String(Date.now())); }
        } catch (e0b) {}
        try { global.localStorage && global.localStorage.setItem('wps_tool_sel_req', String(Date.now())); } catch (e) {}
    }

    function getSelectionFromStorage() {
        try {
            var raw = null;
            try { raw = (global.wps && global.wps.PluginStorage) ? global.wps.PluginStorage.getItem('wps_tool_sel') : null; } catch (e0) { raw = null; }
            try { if (!raw && global.Application && global.Application.PluginStorage) { raw = global.Application.PluginStorage.getItem('wps_tool_sel'); } } catch (e0b) {}
            if (!raw) {
                try { raw = (global.localStorage) ? global.localStorage.getItem('wps_tool_sel') : null; } catch (e1) { raw = null; }
            }
            if (!raw) { return null; }
            var obj = JSON.parse(raw);
            if (!obj || !obj.address) { return null; }
            if (obj.ts && (Date.now() - obj.ts) > 10000) { return null; }
            var box = parseAddress(obj.address);
            if (!box) { return null; }
            return {
                address: buildAddress(box.r1, box.c1, box.r2, box.c2),
                r1: box.r1, c1: box.c1, r2: box.r2, c2: box.c2,
                wholeColumn: !!box.wholeColumn,
                count: box.wholeColumn ? 0 : (box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1),
                sheetName: obj.sheetName || '',
                sheet: null,
                source: 'storage',
                ts: obj.ts || 0
            };
        } catch (e) {
            return null;
        }
    }

    function getSelection() {
        // 注意：非模态弹窗里 Application 可能拿不到。绝不能让 getApp() 抛错终止，
        // 否则下面基于 PluginStorage 的选区桥（唯一的兜底通道）永远走不到。
        var app = null;
        try { app = getApp(); } catch (eApp) {
            if (global.Logger) { global.Logger.warn('弹窗内取不到 Application，改用选区桥:', eApp && eApp.message); }
        }
        var errs = [];
        var candidates = [];
        var stored = getSelectionFromStorage();

        function addCandidate(name, obj) {
            if (!obj) { return; }
            for (var i = 0; i < candidates.length; i++) {
                if (candidates[i].obj === obj) { return; }
            }
            candidates.push({ name: name, obj: obj });
        }

        if (app) {
            try { addCandidate('Selection', app.Selection); } catch (e) { errs.push('Selection:' + (e && e.message)); }
            try { addCandidate('ActiveWindow.Selection', app.ActiveWindow && app.ActiveWindow.Selection); } catch (e2) { errs.push('ActiveWindow.Selection:' + (e2 && e2.message)); }
            try { addCandidate('ActiveCell', app.ActiveCell); } catch (e3) { errs.push('ActiveCell:' + (e3 && e3.message)); }
        }

        var sheet = null;
        if (app) {
            try { sheet = app.ActiveSheet; } catch (e7) { errs.push('ActiveSheet:' + (e7 && e7.message)); sheet = null; }
        }

        for (var ci = 0; ci < candidates.length; ci++) {
            var cand = candidates[ci];
            var sel = cand.obj;
            var prefix = cand.name;

            var box = getRangeBox(sel, errs);
            if (box) {
                var direct = {
                    address: buildAddress(box.r1, box.c1, box.r2, box.c2),
                    r1: box.r1, c1: box.c1, r2: box.r2, c2: box.c2,
                    wholeColumn: !!box.wholeColumn,
                    count: box.wholeColumn ? 0 : (box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1),
                    sheetName: sheet ? sheet.Name : '',
                    sheet: sheet,
                    source: prefix
                };
                var isMain = false;
                try { isMain = !!global.__wpsToolIsMainContext; } catch (eMain) { isMain = false; }
                if (isMain) {
                    Api._lastSelectionError = errs.join(' | ');
                    return direct;
                }
                if (stored && stored.address) {
                    stored.sheet = sheet || stored.sheet;
                    if (!stored.sheetName && direct.sheetName) { stored.sheetName = direct.sheetName; }
                    Api._lastSelectionError = (stored.address !== direct.address ? 'using-storage(over direct ' + direct.address + ')' : 'using-storage') + (errs.length ? (' | ' + errs.join(' | ')) : '');
                    return stored;
                }
                Api._lastSelectionError = errs.join(' | ');
                return direct;
            }
        }

        if (stored) {
            stored.sheet = sheet || stored.sheet;
            Api._lastSelectionError = (errs.length ? ('direct-fail: ' + errs.join(' | ') + ' | ') : '') + 'using-storage';
            return stored;
        }
        Api._lastSelectionError = '无法解析地址' + (errs.length ? (' | ' + errs.join(' | ')) : '');
        return null;
    }

    /**
     * 取工作表的有效数据范围（UsedRange），无数据时返回 null。
     */
    function getUsedRange(sheet) {
        try {
            var used = sheet.UsedRange;
            if (!used) { return null; }
            // 不能只信 used.Address（可能是方法 / 只给活动单格），统一用 getRangeBox
            var box = getRangeBox(used, []);
            if (!box) { return null; }
            return { r1: box.r1, c1: box.c1, r2: box.r2, c2: box.c2 };
        } catch (e) {
            return null;
        }
    }

    /**
     * 扫描工作表所有非空单元格，取坐标的并集边界作为数据区域。
     *
     * 规则：在所有有内容的单元格中，取列号最小值 + 行号最小值拼成起点，
     * 取列号最大值 + 行号最大值拼成终点 —— 这样得到的矩形一定包含所有内容，
     * 并且兼容中间的空白单元格（不像"连续空行即结束"会提前截断）。
     *
     * 借助 UsedRange 一次批量读取，避免逐格遍历卡死。
     * 返回 { r1, c1, r2, c2 } 或 null（无任何内容）。
     */
    function detectContentBounds(sheet) {
        sheet = sheet || getActiveSheet();

        var used = getUsedRange(sheet);
        var r1, c1, r2, c2;
        if (used) {
            r1 = used.r1; c1 = used.c1; r2 = used.r2; c2 = used.c2;
        } else {
            r1 = 1; c1 = 1; r2 = 1000; c2 = 50;
        }
        // 防止极端情况（UsedRange 含大量格式空白）扫描过慢；
        // 上限必须低于 readTexts 的拦截阈值，避免初始化时抛出异常
        var MAX_DETECT_CELLS = Math.min(100000, MAX_READ_CELLS);
        if ((r2 - r1 + 1) * (c2 - c1 + 1) > MAX_DETECT_CELLS) {
            var capRows = Math.min(r2 - r1 + 1, 1000);
            var capCols = Math.max(1, Math.floor(MAX_DETECT_CELLS / capRows));
            r2 = r1 + capRows - 1;
            c2 = Math.min(c2, c1 + Math.min(c2 - c1 + 1, capCols) - 1);
        }
        var needRows = r2 - r1 + 1;
        var needCols = c2 - c1 + 1;

        // 优先批量读取（快）；readTexts 内部已做"只返回首格则逐格补全"的兜底
        var texts;
        try {
            texts = readTexts(sheet.Range(buildAddress(r1, c1, r2, c2)));
        } catch (eRead) {
            // 读取失败时退回 UsedRange 交集范围，不阻塞弹窗打开
            return used ? { r1: used.r1, c1: used.c1, r2: used.r2, c2: used.c2 } : null;
        }

        var minR = -1, minC = -1, maxR = -1, maxC = -1;
        var rowsGot = texts.length;
        var colsGot = texts[0] ? texts[0].length : 0;
        var batchOk = (rowsGot >= needRows && colsGot >= needCols);

        if (batchOk) {
            for (var r = 0; r < needRows; r++) {
                var row = texts[r] || [];
                for (var c = 0; c < needCols; c++) {
                    var v = row[c];
                    if (v === null || v === undefined || String(v).trim() === '') { continue; }
                    var ar = r1 + r, ac = c1 + c;
                    if (minR < 0 || ar < minR) { minR = ar; }
                    if (maxR < ar) { maxR = ar; }
                    if (minC < 0 || ac < minC) { minC = ac; }
                    if (maxC < ac) { maxC = ac; }
                }
            }
        } else {
            // 批量读取形状不符，退回逐格扫描
            for (var rr = r1; rr <= r2; rr++) {
                for (var cc = c1; cc <= c2; cc++) {
                    var t = '';
                    try {
                        var cell = sheet.Range(colLetter(cc) + rr);
                        t = cell.Text;
                        if (typeof t === 'function') { t = t.call(cell); }
                    } catch (e) { t = ''; }
                    if (t === null || t === undefined || String(t).trim() === '') { continue; }
                    if (minR < 0 || rr < minR) { minR = rr; }
                    if (maxR < rr) { maxR = rr; }
                    if (minC < 0 || cc < minC) { minC = cc; }
                    if (maxC < cc) { maxC = cc; }
                }
            }
        }
        if (maxR < 0 || maxC < 0) { return null; }
        return { r1: minR, c1: minC, r2: maxR, c2: maxC };
    }

    var XL_UP = -4162;    // xlUp：从当前格向上找最近的非空单元格
    var XL_DOWN = -4121;  // xlDown：从当前格向下找最近的非空单元格

    /** 调用 Range.End 取终止单元格的行号，返回 { ok, row } */
    function rangeEndRow(sheet, col, row, direction) {
        try {
            var cell = sheet.Range(colLetter(col) + row);
            if (!cell || typeof cell.End !== 'function') { return { ok: false }; }
            var res = cell.End(direction);
            if (!res) { return { ok: false }; }
            var rr = readObjProp(res, 'Row');
            if (!rr.ok) { return { ok: false }; }
            var r = parseInt(rr.value, 10);
            if (!r || r < 1 || r > MAX_ROW) { return { ok: false }; }
            return { ok: true, row: r };
        } catch (e) {
            return { ok: false };
        }
    }

    /** 判断单元格是否真的有内容（文本/数值/公式任一非空即算） */
    function cellHasContent(sheet, col, row) {
        try {
            var cell = sheet.Range(colLetter(col) + row);
            var t = cell.Text;
            if (typeof t === 'function') { t = t.call(cell); }
            if (t !== null && t !== undefined && String(t).trim() !== '') { return true; }
            var f = readFormulaScalar(cell);
            if (typeof f === 'string' && f !== '') { return true; }
            var v = readValueScalar(cell);
            return v !== null && v !== undefined && String(v).trim() !== '';
        } catch (e) {
            return false;
        }
    }

    /**
     * 用官方 Range.End(xlUp/xlDown) 找出选中列在 [r1, r2] 内的真实内容行范围。
     * 中间空行不会截断（只取首/尾非空行的并集边界），多列时取并集。
     * 返回 { ok:true, empty, r1, r2 }；End 接口不可用时返回 { ok:false }。
     */
    function contentRowsByEnd(sheet, r1, c1, r2, c2) {
        // 列数过多时逐列调 End 本身就会很慢，交给兜底（小范围扫描或直接告警）
        if ((c2 - c1 + 1) > 64) { return { ok: false }; }
        var top = -1, bottom = -1;
        for (var c = c1; c <= c2; c++) {
            var t, b;
            var topHas = cellHasContent(sheet, c, r1);
            var botHas = cellHasContent(sheet, c, r2);

            // 底部：末格有内容直接取末格；否则 End(xlUp) 找上方最近的内容格
            if (botHas) {
                b = r2;
            } else {
                var up = rangeEndRow(sheet, c, r2, XL_UP);
                if (!up.ok) { return { ok: false }; }
                b = up.row;
                if (b < r1 || b > r2) {
                    if (topHas) { return { ok: false }; }
                    continue; // 该列在所选行范围内无内容
                }
                if (!cellHasContent(sheet, c, b)) {
                    if (topHas) { return { ok: false }; }
                    continue; // 整列为空（如数据区 B1:C3 中全空的 C 列），跳过该列
                }
            }

            // 顶部：首格有内容直接取首格；否则 End(xlDown) 找下方最近的内容格
            if (topHas) {
                t = r1;
            } else {
                var down = rangeEndRow(sheet, c, r1, XL_DOWN);
                if (!down.ok) { return { ok: false }; }
                t = down.row;
                if (t < r1 || t > r2 || t > b || !cellHasContent(sheet, c, t)) {
                    t = r1; // 保守：不丢数据，保留前导空行
                }
            }

            if (top < 0 || t < top) { top = t; }
            if (b > bottom) { bottom = b; }
        }
        if (bottom < 0) { return { ok: true, empty: true }; }
        return { ok: true, empty: false, r1: top, r2: bottom };
    }

    /** 兜底：在已裁剪的矩形内批量读文本，返回真实内容边界 */
    function contentRowsByScan(sheet, r1, c1, r2, c2) {
        try {
            var addr = buildAddress(r1, c1, r2, c2);
            var texts = readTexts(sheet.Range(addr));
            var top = -1, bottom = -1;
            for (var i = 0; i < texts.length; i++) {
                var row = texts[i] || [];
                for (var j = 0; j < row.length; j++) {
                    var v = row[j];
                    if (v === null || v === undefined || String(v).trim() === '') { continue; }
                    var ar = r1 + i;
                    if (top < 0 || ar < top) { top = ar; }
                    if (ar > bottom) { bottom = ar; }
                }
            }
            if (bottom < 0) { return { empty: true }; }
            return { empty: false, r1: top, r2: bottom };
        } catch (e) {
            return null;
        }
    }

    /**
     * 把选区裁剪到真实数据范围。
     *
     * 每次选择都处理：先与官方 UsedRange 求交集得到行边界，
     * 再用官方 Range.End(xlUp/xlDown) 裁到所选列的真实首/尾非空行。
     * 中间空行不会丢（只取首尾边界）。
     *
     * 默认列范围也收窄到与 UsedRange 的交集；opts.keepCols=true 时保留
     * 用户选中的全部列（用于数据区域框选：避免 B1:C3 中全空的 C 列被裁掉）。
     *
     * 返回 { r1, c1, r2, c2, clipped, empty }。
     */
    function clipToUsed(box, sheet, opts) {
        sheet = sheet || getActiveSheet();
        var keepCols = !!(opts && opts.keepCols);
        var used = getUsedRange(sheet);
        if (!used) {
            return { r1: box.r1, c1: box.c1, r2: box.r1, c2: box.c1, clipped: true, empty: true };
        }

        var c1 = keepCols ? box.c1 : Math.max(box.c1, used.c1);
        var c2 = keepCols ? box.c2 : Math.min(box.c2, used.c2);
        if (c1 > c2 || c2 < used.c1 || c1 > used.c2) {
            return { r1: box.r1, c1: box.c1, r2: box.r1, c2: box.c1, clipped: true, empty: true };
        }

        var r1 = Math.max(box.r1, used.r1);
        var r2 = Math.min(box.r2, used.r2);
        if (r1 > r2) {
            return { r1: box.r1, c1: box.c1, r2: box.r1, c2: box.c1, clipped: true, empty: true };
        }

        var clipped = (r1 !== box.r1) || (r2 !== box.r2) || (c1 !== box.c1) || (c2 !== box.c2);

        var trim = contentRowsByEnd(sheet, r1, c1, r2, c2);
        if (!trim.ok) {
            // End 不可用：若矩形不大，退回一次性文本扫描；过大则保留 UsedRange 交集
            var count = (r2 - r1 + 1) * (c2 - c1 + 1);
            trim = (count <= MAX_READ_CELLS)
                ? contentRowsByScan(sheet, r1, c1, r2, c2)
                : null;
        }
        if (trim) {
            if (trim.empty) {
                return { r1: box.r1, c1: box.c1, r2: box.r1, c2: box.c1, clipped: true, empty: true };
            }
            if (trim.r1 > r1 || trim.r2 < r2) {
                r1 = trim.r1;
                r2 = trim.r2;
                clipped = true;
            }
        }

        return { r1: r1, c1: c1, r2: r2, c2: c2, clipped: clipped, empty: false };
    }

    /**
     * 检测连续数据块：从起点出发，遇连续 N 行全空即结束。
     * 返回 { r1, c1, r2, c2 }，已裁剪到实际有数据的区域。
     */
    function detectDataBlock(sheet, startR, startC, maxR, maxC, emptyRun) {
        var run = emptyRun || 2;
        var r1 = startR, c1 = startC;
        var lastR = startR - 1, lastC = startC - 1;
        var emptyRows = 0;

        for (var r = startR; r <= maxR; r++) {
            var rowEmpty = true;
            for (var c = startC; c <= maxC; c++) {
                var cell = sheet.Range(colLetter(c) + r);
                var t = cell.Text;
                if (t !== null && t !== undefined && String(t).trim() !== '') {
                    rowEmpty = false;
                    break;
                }
            }
            if (rowEmpty) {
                emptyRows++;
                if (emptyRows >= run) { break; }
            } else {
                emptyRows = 0;
                lastR = r;
            }
        }

        // 列方向
        var emptyCols = 0;
        for (var cc = startC; cc <= maxC; cc++) {
            var colEmpty = true;
            for (var rr = startR; rr <= lastR; rr++) {
                var ct = sheet.Range(colLetter(cc) + rr).Text;
                if (ct !== null && ct !== undefined && String(ct).trim() !== '') {
                    colEmpty = false;
                    break;
                }
            }
            if (colEmpty) {
                emptyCols++;
                if (emptyCols >= run) { break; }
            } else {
                emptyCols = 0;
                lastC = cc;
            }
        }

        if (lastR < r1 || lastC < c1) {
            return { r1: r1, c1: c1, r2: r1, c2: c1, empty: true };
        }
        return { r1: r1, c1: c1, r2: lastR, c2: lastC, empty: false };
    }

    /* ------------------------------------------------------------------ *
     * 工作簿枚举
     * ------------------------------------------------------------------ */

    /**
     * 枚举所有已打开的工作簿。
     * 返回 [{ name, fullName, sheets: [{name}] }]
     */
    function listWorkbooks() {
        var result = [];
        var app = getApp();
        var books = app.Workbooks;
        if (!books) { return result; }

        var count = books.Count || 0;
        for (var i = 1; i <= count; i++) {
            try {
                var wb = books.Item(i);
                if (!wb) { continue; }
                var sheets = [];
                var sheetCount = wb.Sheets ? wb.Sheets.Count : 0;
                for (var s = 1; s <= sheetCount; s++) {
                    try {
                        var sh = wb.Sheets.Item(s);
                        if (sh) { sheets.push({ name: sh.Name }); }
                    } catch (e) { /* 跳过异常表 */ }
                }
                result.push({
                    name: wb.Name,
                    fullName: wb.FullName || wb.Path || '',
                    sheets: sheets
                });
            } catch (e) {
                global.Logger.warn('枚举工作簿失败，索引', i, e && e.message);
            }
        }
        return result;
    }

    /** 按名称查找工作簿对象 */
    function findWorkbook(name) {
        var books = getApp().Workbooks;
        if (!books) { return null; }
        var count = books.Count || 0;
        for (var i = 1; i <= count; i++) {
            try {
                var wb = books.Item(i);
                if (wb && wb.Name === name) { return wb; }
            } catch (e) { /* 忽略 */ }
        }
        return null;
    }

    /** 取工作簿中的工作表对象 */
    function findSheet(workbookName, sheetName) {
        var wb = findWorkbook(workbookName);
        if (!wb || !wb.Sheets) { return null; }
        var count = wb.Sheets.Count || 0;
        for (var i = 1; i <= count; i++) {
            try {
                var sh = wb.Sheets.Item(i);
                if (sh && sh.Name === sheetName) { return sh; }
            } catch (e) { /* 忽略 */ }
        }
        return null;
    }

    /* ------------------------------------------------------------------ *
     * 弹窗
     * ------------------------------------------------------------------ */

    /**
     * 打开非模态对话框。
     * 必须非模态，否则用户无法在表格中点击选择单元格。
     */
    function showDialog(url, caption, width, height) {
        var app = getApp();
        var env = app.Env || {};
        var w = width || 960;
        var h = height || 520;

        if (env.getDeviceWidth && env.getDeviceHeight) {
            // 允许弹窗占用更大比例，给三段式布局与放大的预览区留足空间
            w = Math.min(w, Math.round(env.getDeviceWidth() * 0.86));
            h = Math.min(h, Math.round(env.getDeviceHeight() * 0.78));
        }

        return app.ShowDialog(url, caption, w, h, false);
    }

    /* ------------------------------------------------------------------ *
     * 选区变化监听
     * ------------------------------------------------------------------ */

    var selectionHandler = null;

    /**
     * 注册选区变化回调。返回取消注册的函数。
     *
     * 优先使用官方推荐的 ApiEvent.AddApiEventListener：它自带底层注册，
     * 不会像 Sub 赋值那样"同一事件只保留最后一个回调"，避免弹窗订阅时
     * 覆盖掉入口页（OnAddinLoad）注册的选区监听。老版本不支持时退回 Sub。
     * 两种事件在非模态弹窗失焦时都可能不到达，调用方务必保留轮询兜底。
     */
    function onSelectionChange(handler) {
        selectionHandler = handler;
        var wrapped = function () {
            if (selectionHandler) {
                try { selectionHandler(); } catch (e) {
                    global.Logger.error('选区回调异常:', e && e.message);
                }
            }
        };
        try {
            var app = getApp();
            // 某些 WPS 版本把 ApiEvent 挂在全局 wps 上，而不是 Application 上，
            // 两处都试，取第一个可用的根对象。
            var evtRoot = null;
            if (app.ApiEvent && app.ApiEvent.AddApiEventListener) { evtRoot = app; }
            else if (global.wps && global.wps.ApiEvent && global.wps.ApiEvent.AddApiEventListener) { evtRoot = global.wps; }
            if (evtRoot) {
                evtRoot.ApiEvent.AddApiEventListener('Worksheet_SelectionChange', wrapped);
                return function () {
                    try { evtRoot.ApiEvent.RemoveApiEventListener('Worksheet_SelectionChange', wrapped); } catch (e) {}
                    selectionHandler = null;
                };
            }
            if (app.Sub) {
                app.Sub.Worksheet_SelectionChange = wrapped;
            }
        } catch (e) {
            global.Logger.warn('注册选区事件失败，将退化为轮询:', e && e.message);
            return null;
        }
        return function () {
            selectionHandler = null;
        };
    }

    /* ------------------------------------------------------------------ *
     * 原生区域选择器（InputBox）
     * ------------------------------------------------------------------ */

    // 选区域期间隐藏弹窗，避免遮挡整张表。
    // 首选 WPS 的 Application.BrowserWindow.Visible（当前 WebDialog 显隐），
    // 不可用时退回标准 window.moveTo 移出屏幕。
    var _pickerDlg = { active: false, bw: null, moved: false, x: 0, y: 0, w: 0, h: 0 };

    function _findBrowserWindow(app) {
        var candidates = [];
        if (app && app.BrowserWindow) { candidates.push(app.BrowserWindow); }
        if (global.wps && global.wps.BrowserWindow) { candidates.push(global.wps.BrowserWindow); }
        if (global.Application && global.Application.BrowserWindow) { candidates.push(global.Application.BrowserWindow); }
        for (var i = 0; i < candidates.length; i++) {
            if (candidates[i]) { return candidates[i]; }
        }
        return null;
    }

    function _hideDialogWindow(app) {
        if (_pickerDlg.active) { return; }
        _pickerDlg.active = true;

        // 1) 首选 WPS 当前对话框的 Visible 显隐
        var bw = _findBrowserWindow(app);
        var assigned = false;
        if (bw) {
            try {
                bw.Visible = false;
                assigned = true;
                _pickerDlg.bw = bw; // 只要赋值成功就记录引用，恢复时保证置回 true
            } catch (e1) { assigned = false; }
        }
        if (assigned) {
            // 回读确认；若显隐未生效（个别版本只读/异步），再叠加移出屏幕兜底
            var stillVisible = false;
            try { stillVisible = (bw.Visible === true); } catch (e2) { stillVisible = false; }
            if (!stillVisible) {
                try { if (global.Logger) { global.Logger.info('选区域: 通过 BrowserWindow.Visible 隐藏弹窗'); } } catch (eL) {}
                return;
            }
        }

        // 2) 兜底：标准 window API 把弹窗移出屏幕
        try {
            _pickerDlg.x = (typeof window.screenX === 'number' ? window.screenX : (window.screenLeft || 0));
            _pickerDlg.y = (typeof window.screenY === 'number' ? window.screenY : (window.screenTop || 0));
            _pickerDlg.w = window.outerWidth || window.innerWidth || 0;
            _pickerDlg.h = window.outerHeight || window.innerHeight || 0;
            window.moveTo(-20000, -20000);
            _pickerDlg.moved = true;
            try { if (global.Logger) { global.Logger.info('选区域: 通过 moveTo 隐藏弹窗'); } } catch (eL) {}
        } catch (e3) {}
    }

    function _restoreDialogWindow(app) {
        if (!_pickerDlg.active) { return; }
        if (_pickerDlg.bw) {
            try { _pickerDlg.bw.Visible = true; } catch (e1) {}
        }
        if (_pickerDlg.moved) {
            try { window.moveTo(_pickerDlg.x, _pickerDlg.y); } catch (e2) {}
            try { if (_pickerDlg.w && _pickerDlg.h) { window.resizeTo(_pickerDlg.w, _pickerDlg.h); } } catch (e3) {}
        }
        try { if (global.Logger) { global.Logger.info('选区域: 恢复弹窗显示'); } } catch (eL) {}
        _pickerDlg = { active: false, bw: null, moved: false, x: 0, y: 0, w: 0, h: 0 };
    }

    /**
     * 调用 WPS 原生的"区域选择"输入框（等价于 Excel 的 RefEdit）。
     * 参数 Type=8 时，WPS 会临时把焦点交给表格，让用户点选/拖拽区域，
     * 返回一个 Range 对象——这条路不依赖弹窗能否收到 SelectionChange。
     *
     * 返回规范化的 A1 地址字符串（如 "A2" 或 "A2:A100"）；
     * 用户取消返回 null；不支持或失败则抛错，由调用方提示。
     */
    function pickRange(prompt) {
        var app = null;
        try { app = getApp(); } catch (eApp) {}
        if (!app || typeof app.InputBox !== 'function') {
            throw new Error('当前 WPS 版本不支持 Application.InputBox');
        }
        var rng;
        _hideDialogWindow(app);
        try {
            rng = app.InputBox(
                prompt || '请在表格中点选或拖拽选择区域',
                '选择区域',
                undefined, undefined, undefined, undefined, undefined,
                8 // Type=8：返回 Range 对象
            );
        } finally {
            _restoreDialogWindow(app);
        }
        if (rng === false || rng === null || rng === undefined) { return null; }

        var address = '';
        if (typeof rng === 'string') {
            // 个别版本返回地址字符串
            var strBox = parseAddress(rng);
            if (!strBox) { throw new Error('无法解析选中的区域：' + rng); }
            return buildAddress(strBox.r1, strBox.c1, strBox.r2, strBox.c2);
        }
        // Range 对象：用 getRangeBox（同时参考 Address 与 RC 计数，取覆盖更多者）
        var box = getRangeBox(rng, []);
        if (!box) {
            throw new Error('无法从返回的 Range 解析区域');
        }
        return buildAddress(box.r1, box.c1, box.r2, box.c2);
    }

    /* ------------------------------------------------------------------ *
     * 导出
     * ------------------------------------------------------------------ */

    global.Api = {
        getApp: getApp,
        getWps: getWps,
        getActiveSheet: getActiveSheet,
        getActiveWorkbook: getActiveWorkbook,

        colLetter: colLetter,
        colIndex: colIndex,
        parseCell: parseCell,
        parseAddress: parseAddress,
        buildAddress: buildAddress,

        readTexts: readTexts,
        readValues: readValues,
        readFormulas: readFormulas,
        readFormulaScalar: readFormulaScalar,
        readValueScalar: readValueScalar,
        writeValues: writeValues,
        writeFormulas: writeFormulas,
        setNumberFormat: setNumberFormat,
        toMatrix: toMatrix,

        getSelection: getSelection,
        getRangeBox: getRangeBox,
        getSelectionFromStorage: getSelectionFromStorage,
        getUsedRange: getUsedRange,
        clipToUsed: clipToUsed,
        detectDataBlock: detectDataBlock,
        detectContentBounds: detectContentBounds,

        listWorkbooks: listWorkbooks,
        findWorkbook: findWorkbook,
        findSheet: findSheet,

        showDialog: showDialog,
        onSelectionChange: onSelectionChange,
        requestSelectionRefresh: requestSelectionRefresh,
        pickRange: pickRange
    };
})(typeof window !== 'undefined' ? window : this);
