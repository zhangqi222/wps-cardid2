/**
 * 数据获取工具弹窗逻辑
 *
 * 三段式级联布局：① 本表条件 → ② 外部文件 → ③ 结果
 *
 * 状态机严格单向：上级变更时先清空下游状态，再自上而下重算，
 * 避免出现"表名已变但列还是旧的"这类脏状态。
 */

(function () {
    'use strict';
    var global = window;

    var state = {
        // ① 本表
        cond: null,          // {r1,c1,r2,c2,address,wholeColumn}
        condValue: '',
        target: null,        // {r1,c1,r2,c2,address}

        // ② 外部文件
        workbook: '',
        sheet: '',
        area: '',            // "A2:E500"
        areaBox: null,       // {r1,c1,r2,c2}
        matchLetter: '',
        returnLetter: '',

        // ③ 结果
        mode: 'formula',     // 'formula' | 'static'
        rows: 1,

        // 派生数据
        columns: [],         // [{value,label,letter,index}]
        headerRow: -1,
        dataRows: [],        // 数据行
        sourceRows: [],      // 数据行（用于公式引用与预览）
        recommended: false
    };

    var els = {};
    var workbooksCache = [];

    /* ------------------------------------------------------------------ *
     * 初始化
     * ------------------------------------------------------------------ */

    function init() {
    var _dialogKey = 'lookup';
    function heartbeatDialog(open) {
        try {
            var root = (global.wps && global.wps.PluginStorage) ? global.wps.PluginStorage : null;
            if (!root) { return; }
            var k = 'wps_tool_dialog_open_' + _dialogKey;
            if (open) { root.setItem(k, String(Date.now())); }
            else { root.setItem(k, '0'); }
        } catch (e) {}
    }
    heartbeatDialog(true);
    setInterval(function () { heartbeatDialog(true); }, 1000);
    try { global.addEventListener('beforeunload', function () { heartbeatDialog(false); }); } catch (e) {}

        els.condAddress = document.getElementById('condAddress');
        els.lblCond = document.getElementById('lblCond');
        els.condValue = document.getElementById('condValue');
        els.tgtAddress = document.getElementById('tgtAddress');
        els.lblTgt = document.getElementById('lblTgt');

        els.selWorkbook = document.getElementById('selWorkbook');
        els.selSheet = document.getElementById('selSheet');
        els.txtArea = document.getElementById('txtArea');
        els.btnRedetect = document.getElementById('btnRedetect');
        els.selMatch = document.getElementById('selMatch');
        els.selReturn = document.getElementById('selReturn');
        els.lblMatch = document.getElementById('lblMatch');
        els.lblReturn = document.getElementById('lblReturn');
        els.previewTable = document.getElementById('previewTable');
        els.previewWrap = document.getElementById('previewWrap');

        els.resultValue = document.getElementById('resultValue');
        els.lblResult = document.getElementById('lblResult');
        els.formulaText = document.getElementById('formulaText');

        els.optStatic = document.getElementById('optStatic');
        els.notice = document.getElementById('notice');
        els.summary = document.getElementById('summary');
        els.footLeft = document.getElementById('footLeft');
        els.btnReset = document.getElementById('btnReset');
        els.btnSubmit = document.getElementById('btnSubmit');

        bindEvents();
        loadConfig();
        applyModeConstraints();
        loadWorkbooks();

        Logger.info('数据获取工具弹窗已初始化');
    }

    function bindEvents() {
        els.selWorkbook.addEventListener('change', function () {
            state.workbook = els.selWorkbook.value;
            // 上级变更 → 先清空下游
            state.sheet = '';
            state.area = '';
            state.areaBox = null;
            state.matchLetter = '';
            state.returnLetter = '';
            state.columns = [];
            state.headerRow = -1;
            state.dataRows = [];
            fillSheets();
            detectArea();
            saveConfig();
            render();
        });

        els.selSheet.addEventListener('change', function () {
            state.sheet = els.selSheet.value;
            state.area = '';
            state.areaBox = null;
            state.matchLetter = '';
            state.returnLetter = '';
            state.columns = [];
            state.headerRow = -1;
            state.dataRows = [];
            detectArea();
            saveConfig();
            render();
        });

        els.btnRedetect.addEventListener('click', function () {
            state.area = '';
            state.areaBox = null;
            state.matchLetter = '';
            state.returnLetter = '';
            state.columns = [];
            detectArea();
            render();
        });

        var btnPickArea = document.getElementById('btnPickArea');
        if (btnPickArea) {
            btnPickArea.addEventListener('click', function () {
                try {
                    var addr = Api.pickRange('请框选数据区域（如 A2:E500）');
                    if (addr) { applyArea(addr); }
                } catch (e) {
                    showNotice('notice--warn', '数据区域选择失败：' + (e && e.message ? e.message : e));
                }
            });
        }

        els.txtArea.addEventListener('change', function () {
            var box = Api.parseAddress(els.txtArea.value);
            if (!box || box.wholeColumn) {
                showNotice('notice--warn', '数据区域格式不正确，应形如 A2:E500。');
                els.txtArea.value = state.area;
                return;
            }
            state.area = els.txtArea.value;
            state.areaBox = box;
            state.matchLetter = '';
            state.returnLetter = '';
            loadColumns();
            saveConfig();
            render();
        });

        els.selMatch.addEventListener('change', function () {
            state.matchLetter = els.selMatch.value;
            state.recommended = false;
            // 匹配列变更后重算返回列默认值：取匹配列右侧第一列
            state.returnLetter = '';
            var idx = columnIndex(state.matchLetter);
            if (idx >= 0 && state.columns[idx + 1]) {
                state.returnLetter = state.columns[idx + 1].value;
            }
            saveConfig();
            render();
        });

        els.selReturn.addEventListener('change', function () {
            state.returnLetter = els.selReturn.value;
            saveConfig();
            render();
        });

        els.optStatic.addEventListener('change', function () {
            state.mode = els.optStatic.checked ? 'static' : 'formula';
            applyModeConstraints();
            saveConfig();
            render();
        });

        els.btnReset.addEventListener('click', function () {
            state.cond = null;
            state.target = null;
            state.condValue = '';
            render();
        });

        // 地址框为只读展示，选区唯一入口是「选择」按钮（原生 InputBox）。
        // 不再监听选区变化/轮询，避免与原生选择器双重回填、互相覆盖。
        bindPickerButton('btnPickCond', 'cond', '查找条件');
        bindPickerButton('btnPickTgt', 'target', '写入位置');

        els.btnSubmit.addEventListener('click', onSubmit);
    }

    /** 「选择」按钮：走 WPS 原生 InputBox 区域选择器，不依赖弹窗选区事件 */
    function bindPickerButton(btnId, role, label) {
        var btn = document.getElementById(btnId);
        if (!btn) { return; }
        btn.addEventListener('click', function () {
            try {
                var addr = Api.pickRange('请点选或拖拽选择' + label + '区域');
                if (addr) { applyManualAddress(role, addr); }
            } catch (e) {
                var m = '区域选择失败：' + (e && e.message ? e.message : e);
                try {
                    var n = document.getElementById('notice');
                    if (n) { n.className = 'notice notice--warn'; n.textContent = m; }
                } catch (e2) {}
                try { alert(m); } catch (e3) {}
            }
        });
    }

    function loadConfig() {
        var cfg = Store.getSection('lookup') || {};
        state.mode = cfg.mode || 'formula';
        els.optStatic.checked = state.mode === 'static';
        state.workbook = cfg.workbook || '';
        state.sheet = cfg.sheet || '';
        state.area = cfg.area || '';
        state.matchLetter = cfg.matchColumn || '';
        state.returnLetter = cfg.returnColumn || '';
    }

    function saveConfig() {
        Store.setSection('lookup', {
            workbook: state.workbook,
            sheet: state.sheet,
            area: state.area,
            matchColumn: state.matchLetter,
            returnColumn: state.returnLetter,
            mode: state.mode
        });
    }

    /* ------------------------------------------------------------------ *
     * 级联：工作簿 → 表 → 区域 → 列
     * ------------------------------------------------------------------ */

    function loadWorkbooks() {
        try {
            workbooksCache = Api.listWorkbooks();
        } catch (e) {
            Logger.error('枚举工作簿失败:', e && e.message);
            workbooksCache = [];
        }

        els.selWorkbook.innerHTML = '';
        var current = Api.getActiveWorkbook();
        var currentName = current ? current.Name : '';

        for (var i = 0; i < workbooksCache.length; i++) {
            var wb = workbooksCache[i];
            var opt = document.createElement('option');
            opt.value = wb.name;
            opt.textContent = wb.name;
            els.selWorkbook.appendChild(opt);
        }

        // 恢复上次选择，否则用当前工作簿
        var target = '';
        if (state.workbook && findWorkbookIndex(state.workbook) >= 0) {
            target = state.workbook;
        } else if (currentName && findWorkbookIndex(currentName) >= 0) {
            target = currentName;
        }
        if (target) {
            state.workbook = target;
            els.selWorkbook.value = target;
        }

        fillSheets();
        detectArea();
    }

    function findWorkbookIndex(name) {
        for (var i = 0; i < workbooksCache.length; i++) {
            if (workbooksCache[i].name === name) { return i; }
        }
        return -1;
    }

    function fillSheets() {
        els.selSheet.innerHTML = '';
        var idx = findWorkbookIndex(state.workbook);
        if (idx < 0) {
            state.sheet = '';
            return;
        }
        var sheets = workbooksCache[idx].sheets || [];
        for (var i = 0; i < sheets.length; i++) {
            var opt = document.createElement('option');
            opt.value = sheets[i].name;
            opt.textContent = sheets[i].name;
            els.selSheet.appendChild(opt);
        }

        var target = '';
        if (state.sheet) {
            for (var j = 0; j < sheets.length; j++) {
                if (sheets[j].name === state.sheet) { target = state.sheet; break; }
            }
        }
        if (!target && sheets.length) { target = sheets[0].name; }
        if (target) {
            state.sheet = target;
            els.selSheet.value = target;
        }
    }

    /**
     * 自动识别数据区域，并加载列信息。
     */
    function detectArea() {
        var sheet = getSourceSheet();
        if (!sheet) {
            state.area = '';
            state.areaBox = null;
            state.columns = [];
            return;
        }

        // 用"所有非空单元格坐标并集"识别区域：包含全部内容且兼容中间空单元格，
        // 不再用"连续空行即结束"（会因中间的空隙提前截断，导致列识别不全）。
        var block = Api.detectContentBounds(sheet);
        if (!block) {
            state.area = '';
            state.areaBox = null;
            state.columns = [];
            return;
        }

        state.areaBox = block;
        state.area = Api.buildAddress(block.r1, block.c1, block.r2, block.c2);
        els.txtArea.value = state.area;

        loadColumns();
    }

    /** 手动框选数据区域后应用：校验地址 → 设 area/areaBox → 重新加载列 */
    function applyArea(text) {
        var box = Api.parseAddress(String(text || '').trim());
        if (!box) {
            showNotice('notice--warn', '数据区域格式不正确，应形如 A2:E500。');
            return;
        }
        // 每次选择都裁剪到真实数据行，但保留所选列（如 B1:C3 中全空的 C 列不能被裁掉）
        var clipped = Api.clipToUsed(box, getSourceSheet() || Api.getActiveSheet(), { keepCols: true });
        if (clipped.empty) {
            showNotice('notice--warn', '所选数据区域内没有可识别的内容。');
            return;
        }
        box.r1 = clipped.r1; box.r2 = clipped.r2;
        box.c1 = clipped.c1; box.c2 = clipped.c2;
        box.wholeColumn = false;
        state.area = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
        state.areaBox = box;
        state.matchLetter = '';
        state.returnLetter = '';
        state.columns = [];
        loadColumns();
        saveConfig();
        render();
    }

    /**
     * 读取区域内容，生成列清单（列按列号标识，不做表头识别）。
     * 列数直接取自数据区域的列跨度，保证 B1:C3 一定得到 B、C 两列。
     */
    function loadColumns() {
        var sheet = getSourceSheet();
        if (!sheet || !state.areaBox) {
            state.columns = [];
            state.headerRow = -1;
            state.dataRows = [];
            state.sourceRows = [];
            return;
        }

        var box = state.areaBox;
        var address = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
        var texts;
        try {
            texts = Api.readTexts(sheet.Range(address));
        } catch (eRead) {
            state.columns = [];
            state.sourceRows = [];
            state.dataRows = [];
            showNotice('notice--warn', '读取数据区域失败：' + (eRead && eRead.message ? eRead.message : eRead));
            return;
        }

        // 若数据源某单元格是公式、且被读成了以 "=" 开头的公式文本（如身份证工具生成的生日公式列），
        // 则改读该格的计算结果，保证"返回值"与预览显示的是结果而不是公式。
        var replaced = 0;
        for (var fr = 0; fr < texts.length; fr++) {
            var frow = texts[fr] || [];
            for (var fc = 0; fc < frow.length; fc++) {
                var fv = frow[fc];
                if (typeof fv === 'string' && /^\s*'?=/.test(fv)) {
                    var cellAddr = Api.colLetter(box.c1 + fc) + (box.r1 + fr);
                    try {
                        var realVal = Api.readValueScalar(sheet.Range(cellAddr));
                        texts[fr][fc] = realVal;
                        replaced++;
                        if (typeof realVal === 'string' && /^\s*'?=/.test(realVal)) {
                            Logger.warn('[公式转值失败] 仍为公式文本:', cellAddr, String(realVal).slice(0, 30));
                        }
                    } catch (eF) {
                        Logger.warn('[公式转值异常]', cellAddr, eF && eF.message);
                    }
                }
            }
        }
        if (replaced > 0) { Logger.info('数据源公式单元格已转为计算结果，数量:', replaced); }

        state.sourceRows = texts;
        state.headerRow = -1; // 已去掉表头识别：所有行都作为数据行参与匹配

        var colCount = Math.max(1, box.c2 - box.c1 + 1);
        var letters = [];
        for (var c = 0; c < colCount; c++) {
            letters.push(Api.colLetter(box.c1 + c));
        }
        // 不传表头，buildColumnLabels 用列字母作为显示名（匹配列/返回列按字母选择）
        state.columns = Lookup.buildColumnLabels(null, colCount, letters);

        state.dataRows = texts;
        recommendMatchColumn();
    }

    /**
     * 自动推荐匹配列：拿条件值去各列试探。
     */
    function recommendMatchColumn() {
        state.recommended = false;
        if (!state.condValue || state.dataRows.length === 0) {
            return;
        }

        var result = Lookup.findMatchColumns(state.dataRows, state.condValue, 200);

        if (result.hits.length === 1) {
            var col = state.columns[result.hits[0]];
            if (col) {
                state.matchLetter = col.value;
                state.recommended = true;
                // 返回列默认取匹配列右侧第一列
                var next = state.columns[result.hits[0] + 1];
                state.returnLetter = next ? next.value : '';
            }
        } else if (result.hits.length > 1) {
            var names = [];
            for (var i = 0; i < result.hits.length; i++) {
                names.push(state.columns[result.hits[i]].label);
            }
            showNotice('notice--warn',
                '找到多列可能的匹配列（' + names.join('、') + '），请手动选择。');
        } else {
            showNotice('notice--warn',
                '未找到与条件值匹配的数据，请检查条件单元格或手动选择匹配列。');
        }
    }

    function columnIndex(letter) {
        for (var i = 0; i < state.columns.length; i++) {
            if (state.columns[i].value === letter) { return i; }
        }
        return -1;
    }

    function getSourceSheet() {
        if (!state.workbook || !state.sheet) { return null; }
        try {
            return Api.findSheet(state.workbook, state.sheet);
        } catch (e) {
            Logger.error('定位源表失败:', e && e.message);
            return null;
        }
    }

    /* ------------------------------------------------------------------ *
     * 本表选区（仅通过原生 InputBox「选择」按钮回填，无实时轮询）
     * ------------------------------------------------------------------ */

    function readCondValue(box) {
        try {
            var sheet = Api.getActiveSheet();
            var cell = sheet.Range(Api.colLetter(box.c1) + box.r1);
            var text = cell.Text;
            return text === null || text === undefined ? '' : String(text).trim();
        } catch (e) {
            return '';
        }
    }

    /* ------------------------------------------------------------------ *
     * 渲染
     * ------------------------------------------------------------------ */


    function applyManualAddress(role, text) {
        var v = String(text || '').trim();
        if (!v) { return; }
        var box = Api.parseAddress(v);
        if (!box) { showNotice('notice--warn', '地址格式不正确：' + v + '（示例：A2 或 D2:D100）'); return; }
        box.clipped = false;
        if (role === 'cond') {
            // 每次选择都裁剪到真实数据行（保留所选列），避免空白/整列导致遍历百万行
            var clipped = Api.clipToUsed(box, Api.getActiveSheet(), { keepCols: true });
            if (clipped.empty) {
                showNotice('notice--warn', '所选条件区域内没有内容，请重新选择。');
                render();
                return;
            }
            box.r1 = clipped.r1; box.r2 = clipped.r2;
            box.c1 = clipped.c1; box.c2 = clipped.c2;
            box.wholeColumn = false;
            box.clipped = clipped.clipped;
            box.address = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
            state.cond = box;
            state.condValue = readCondValue(box);
            recommendMatchColumn();
        } else {
            // 写入位置只能是单个单元格：即使用户框选了区域，也只取左上角一格，
            // 行数由条件区域自动推导，避免用户数错行数填错。
            var single = {
                r1: box.r1, c1: box.c1, r2: box.r1, c2: box.c1,
                wholeColumn: false, clipped: false
            };
            single.address = Api.buildAddress(single.r1, single.c1, single.r2, single.c2);
            state.target = single;
        }
        state.rows = getFillRows();
        render();
    }

    /** 自动填充行数 = 条件区域的行数（条件为单格时为 1） */
    function getFillRows() {
        if (!state.cond) { return 1; }
        var c = state.cond;
        if (c.wholeColumn) {
            var used = Api.clipToUsed(
                { r1: c.r1, c1: c.c1, r2: c.r2, c2: c.c2 }, Api.getActiveSheet());
            return used.empty ? 1 : Math.max(1, used.r2 - used.r1 + 1);
        }
        return Math.max(1, c.r2 - c.r1 + 1);
    }

    function render() {
        renderLocal();
        renderSource();
        renderResult();
        renderFooter();
        applyModeConstraints();
    }

    function renderLocal() {
        // 地址框只读展示，坐标由「选择」按钮经 applyManualAddress 写入。
        if (!state.cond) {
            els.condAddress.value = '';
            if (global.Tip) { Tip.set(els.lblCond, '点击「选择」按钮，在表格中点选/拖拽条件区域（可选整列）'); }
        } else {
            els.condAddress.value = state.cond.address;
            var condStatus = state.cond.clipped
                ? '已自动裁剪到有数据的区域'
                : (state.cond.wholeColumn ? '整列条件' : '单元格条件');
            if (global.Tip) { Tip.set(els.lblCond, '条件：' + condStatus); }
        }

        if (state.condValue) {
            els.condValue.textContent = state.condValue;
            els.condValue.className = 'field-value';
        } else {
            els.condValue.textContent = '—';
            els.condValue.className = 'field-value field-value--muted';
        }

        if (!state.target) {
            els.tgtAddress.value = '';
            if (global.Tip) { Tip.set(els.lblTgt, '点击「选择」按钮，在表格中点选一个单元格作为写入起点；程序会自动向下填充'); }
        } else {
            els.tgtAddress.value = state.target.address;
            if (global.Tip) { Tip.set(els.lblTgt, '从这个单元格起，自动向下填充 ' + getFillRows() + ' 行'); }
        }
    }

    function renderSource() {
        els.selWorkbook.value = state.workbook;
        els.selSheet.value = state.sheet;
        els.txtArea.value = state.area;

        // 列下拉
        fillColumnSelect(els.selMatch, state.matchLetter);
        fillColumnSelect(els.selReturn, state.returnLetter);

        if (global.Tip) {
            Tip.set(els.lblMatch, state.recommended
                ? '已根据条件值自动推荐（当前为推荐匹配列）'
                : '数据源中用于匹配「条件」的列');
        }

        renderPreview();
    }

    function fillColumnSelect(sel, value) {
        sel.innerHTML = '';
        var placeholder = document.createElement('option');
        placeholder.value = '';
        placeholder.textContent = '（请选择）';
        sel.appendChild(placeholder);

        for (var i = 0; i < state.columns.length; i++) {
            var opt = document.createElement('option');
            opt.value = state.columns[i].value;
            opt.textContent = state.columns[i].label;
            sel.appendChild(opt);
        }
        sel.value = value || '';
    }

    /** 渲染前 5 行 5 列预览 */
    function renderPreview() {
        if (!state.sourceRows || state.sourceRows.length === 0) {
            els.previewWrap.className = 'preview hidden';
            return;
        }
        els.previewWrap.className = 'preview';

        var maxCols = Math.min(state.columns.length, 12);
        var maxRows = Math.min(state.sourceRows.length, 5);
        var html = '<thead><tr>';
        for (var c = 0; c < maxCols; c++) {
            html += '<th>' + escapeHtml(state.columns[c].label) + '</th>';
        }
        html += '</tr></thead><tbody>';

        var matchIdx = columnIndex(state.matchLetter);
        for (var r = 0; r < maxRows; r++) {
            var row = state.sourceRows[r] || [];
            html += '<tr>';
            for (var k = 0; k < maxCols; k++) {
                var isHit = (k === matchIdx);
                var cls = isHit ? ' class="is-hit"' : '';
                html += '<td' + cls + '>' + escapeHtml(String(row[k] === undefined ? '' : row[k])) + '</td>';
            }
            html += '</tr>';
        }
        html += '</tbody>';
        els.previewTable.innerHTML = html;
    }

    function escapeHtml(text) {
        return String(text)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function renderResult() {
        // 试算
        var result = tryLookup();
        if (result.found) {
            els.resultValue.textContent = result.value;
            els.resultValue.className = 'field-value';
            if (global.Tip) { Tip.set(els.lblResult, '按当前条件试算得到的查询结果值（不是公式）'); }
        } else if (result.reason) {
            els.resultValue.textContent = '—';
            els.resultValue.className = 'field-value field-value--muted';
            if (global.Tip) { Tip.set(els.lblResult, result.reason); }
        } else {
            els.resultValue.textContent = '—';
            els.resultValue.className = 'field-value field-value--muted';
            if (global.Tip) { Tip.set(els.lblResult, '按当前条件试算得到的查询结果值（不是公式）'); }
        }

        // 公式预览
        var formula = buildFormulaForPreview();
        if (formula) {
            els.formulaText.textContent = formula;
            els.formulaText.className = 'field-value';
        } else {
            els.formulaText.textContent = '—';
            els.formulaText.className = 'field-value field-value--muted';
        }
    }

    /** 归一化：去空白、全角转半角、去 Excel 前置撇号 */
    function normKey(v) {
        var s = String(v === null || v === undefined ? '' : v);
        s = s.replace(/[\uFF01-\uFF5E]/g, function (ch) {
            return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
        });
        s = s.replace(/^'+/, '');
        return s.replace(/[\s　]/g, '').trim();
    }

    /** 试算当前条件下的返回值 */
    function tryLookup() {
        if (!state.cond) { return { found: false, reason: '尚未选择条件单元格' }; }
        if (!state.matchLetter) { return { found: false, reason: '尚未选择匹配列' }; }
        if (!state.returnLetter) { return { found: false, reason: '尚未选择返回列' }; }

        var matchIdx = columnIndex(state.matchLetter);
        var returnIdx = columnIndex(state.returnLetter);
        if (matchIdx < 0 || returnIdx < 0) { return { found: false, reason: '列信息已失效，请重新选择' }; }
        if (!state.dataRows || state.dataRows.length === 0) {
            return { found: false, reason: '数据源无数据' };
        }

        // 条件值从条件单元格实时读取（Text 与 dataRows 口径一致），不依赖旧值；
        // 归一化后再比较，避免全角/空格/撇号差异导致"公式对、预览空"。
        var live = readCondValue(state.cond);
        var target = normKey(live || state.condValue);
        if (!target) { return { found: false, reason: '条件单元格为空' }; }

        for (var r = 0; r < state.dataRows.length; r++) {
            var row = state.dataRows[r] || [];
            if (normKey(row[matchIdx]) === target) {
                var val = row[returnIdx];
                return { found: true, value: val === null || val === undefined ? '' : String(val) };
            }
        }
        // 诊断：把条件值与匹配列前 5 个值写入日志，便于定位"公式对、预览空"
        try {
            var sample = [];
            for (var k = 0; k < Math.min(5, state.dataRows.length); k++) {
                sample.push(normKey((state.dataRows[k] || [])[matchIdx]));
            }
            Logger.info('[试算未命中] 条件值=', target, '匹配列样本=', sample.join('|'));
        } catch (e) {}
        return { found: false, reason: '未匹配到数据（条件值：' + target + '）' };
    }

    /** 生成公式文本用于预览 */
    function buildFormulaForPreview() {
        if (!state.cond || !state.target || !state.matchLetter || !state.returnLetter) {
            return null;
        }
        var refs = buildFormulaRefs();
        if (!refs) { return null; }
        return Lookup.buildLookupFormula(refs);
    }

    /**
     * 组装公式所需的引用。
     */
    function buildFormulaRefs(condRow) {
        if (!state.areaBox || !state.cond || !state.target) { return null; }

        var box = state.areaBox;
        var prefix = buildAreaPrefix();
        if (!prefix) { return null; }

        var matchIdx = columnIndex(state.matchLetter);
        var returnIdx = columnIndex(state.returnLetter);
        if (matchIdx < 0 || returnIdx < 0) { return null; }

        // 数据起始行 = 区域首行（已去掉表头识别，所有行都参与匹配）。
        var dataStartRow = box.r1;

        // 区域引用与匹配列引用必须从同一行开始。
        // MATCH 返回的是"在 matchRef 内的序号"，INDEX(areaRef, 序号) 取的是
        // areaRef 的第 序号 行——两者起点必须一致。
        var areaRef = prefix + '$' + Api.colLetter(box.c1) + '$' + dataStartRow +
            ':$' + Api.colLetter(box.c2) + '$' + box.r2;

        var matchRef = prefix + '$' + Api.colLetter(box.c1 + matchIdx) + '$' + dataStartRow +
            ':$' + Api.colLetter(box.c1 + matchIdx) + '$' + box.r2;

        // 条件引用：列绝对、行相对。
        // 行号取条件单元格自身的行号——公式写在目标行后，向下拖拽时
        // 相对行会同步下移，条件与结果始终保持原有行偏移。
        // condRow：填充第 i 行时，条件取条件区域的第 i 行（cond.r1 + i）。
        // 预览/静态不传则用条件区域首行。
        var cr = (typeof condRow === 'number') ? condRow : state.cond.r1;
        var condRef = '$' + Api.colLetter(state.cond.c1) + cr;

        // 条件列与结果列是否同列（会构成循环引用，需用 INDEX 间接取值）
        var sameColumn = state.cond.c1 === state.target.c1;
        // 同列用 ROW() 间接定位时，ROW() 取写入行，偏移量必须恒定：
        // 目标第 i 行 = target.r1+i，条件第 i 行 = cond.r1+i，差恒为 cond.r1-target.r1。
        var rowOffset = state.cond.r1 - state.target.r1;

        return {
            areaRef: areaRef,
            matchRef: matchRef,
            returnIndex: returnIdx + 1,
            condRef: condRef,
            sameColumn: sameColumn,
            rowOffset: rowOffset,
            condColumnRef: '$' + Api.colLetter(state.cond.c1) + ':$' + Api.colLetter(state.cond.c1)
        };
    }

    /**
     * 数据源区域引用的前缀。
     * 同工作簿无需前缀；跨工作簿需外部引用。
     */
    function buildAreaPrefix() {
        var current = Api.getActiveWorkbook();
        var currentName = current ? current.Name : '';

        if (state.workbook === currentName) {
            // 同表：直接用工作表名
            var sheet = getSourceSheet();
            if (!sheet) { return null; }
            var safeSheet = String(state.sheet).replace(/'/g, "''");
            return "'" + safeSheet + "'!";
        }

        // 跨工作簿：需外部引用
        var wbIdx = findWorkbookIndex(state.workbook);
        if (wbIdx < 0) { return null; }
        var wb = workbooksCache[wbIdx];
        if (!wb.fullName) {
            showNotice('notice--warn',
                '源工作簿尚未保存到磁盘，公式模式下无法生成外部引用。建议勾选「直接生成静态数值」。');
            return null;
        }
        return Lookup.buildExternalRef(state.workbook, state.sheet);
    }

    function applyModeConstraints() {
        // 行数由条件区域自动推导，不展示输入项
        state.rows = getFillRows();
    }

    function showNotice(cls, text) {
        if (!text) { return; }
        els.notice.className = 'notice ' + cls;
        els.notice.textContent = text;
    }

    function renderFooter() {
        var ready = !!(state.cond && state.target && state.matchLetter && state.returnLetter &&
            state.condValue);
        els.btnSubmit.disabled = !ready;

        if (!state.cond) {
            els.footLeft.textContent = '请先在表格中选择条件单元格';
        } else if (!state.condValue) {
            els.footLeft.textContent = '条件单元格为空';
        } else if (!state.target) {
            els.footLeft.textContent = '请再选择结果写入位置';
        } else if (!state.matchLetter || !state.returnLetter) {
            els.footLeft.textContent = '请选择匹配列与返回列';
        } else {
            els.footLeft.textContent = '条件 ' + state.condValue + '  →  ' +
                state.workbook + ' / ' + state.sheet + '  →  写入 ' + state.target.address;
        }
    }

    /* ------------------------------------------------------------------ *
     * 执行
     * ------------------------------------------------------------------ */

    function onSubmit() {
        if (!state.cond || !state.target) { return; }

        var sheet = Api.getActiveSheet();
        var refs = buildFormulaRefs();

        if (state.mode === 'formula') {
            if (!refs) {
                alert('无法生成公式，请检查数据源设置。');
                return;
            }
            executeFormula(sheet, refs);
        } else {
            executeStatic(sheet);
        }
    }

    /** 公式模式：按条件行数一次性向下填充公式，用户无需拖拽 */
    function executeFormula(sheet, refs) {
        var target = state.target;
        var formula = Lookup.buildLookupFormula(refs);
        var rows = state.rows || 1;

        // 覆盖预检（整段目标列）
        var targetAddr = Api.buildAddress(target.r1, target.c1, target.r1 + rows - 1, target.c1);
        var occupied = Lookup.scanOccupied(Api.readTexts(sheet.Range(targetAddr)));
        if (occupied.length && !confirm('目标区域已有 ' + occupied.length + ' 处内容将被覆盖：\n\n' +
            occupied.slice(0, 8).map(function (o) { return o.address + ' = ' + o.text; }).join('\n') +
            '\n\n是否继续？')) {
            return;
        }

        try {
            // 逐格写入：WPS 对"二维数组一次赋给多行区域"支持不稳定（常只写首格），
            // 因此每格单独赋公式。每行条件引用指向条件区域的对应行 cond.r1 + i。
            for (var i = 0; i < rows; i++) {
                var refsI = buildFormulaRefs(state.cond.r1 + i);
                var cellAddr = Api.colLetter(target.c1) + (target.r1 + i);
                sheet.Range(cellAddr).Formula = Lookup.buildLookupFormula(refsI);
            }
        } catch (e) {
            Logger.error('写入公式失败:', e && e.stack ? e.stack : e);
            alert('写入失败：' + (e && e.message ? e.message : e));
            return;
        }

        // 写入后自检：用 JS 查表结果与公式求值结果比对（首行）
        var check = verifyFormula(sheet, target, refs);

        var span = Api.colLetter(target.c1) + target.r1 + ':' +
            Api.colLetter(target.c1) + (target.r1 + rows - 1);
        var msg = '已在 ' + span + ' 自动填充 ' + rows + ' 行公式：\n\n' +
            formula + '\n\n已按条件区域行数自动向下填充，无需手动拖拽。';
        if (check.ok === false) {
            msg += '\n\n⚠ 自检未通过：' + check.reason + '\n请检查公式是否被正确计算。';
        }

        els.summary.className = 'notice notice--ok';
        els.summary.textContent = msg;
        els.footLeft.textContent = '执行完成';
        saveConfig();
    }

    /** 自检：比对公式求值结果与 JS 查表结果 */
    function verifyFormula(sheet, target, refs) {
        try {
            var expected = tryLookup();
            if (!expected.found) {
                return { ok: null, reason: '条件值未匹配到数据，无法比对' };
            }
            var cell = sheet.Range(Api.colLetter(target.c1) + target.r1);
            var actual = String(cell.Text === null || cell.Text === undefined ? '' : cell.Text).trim();
            var want = String(expected.value).trim();

            if (actual === want) { return { ok: true }; }
            if (!actual && want === '未匹配') { return { ok: true }; }
            return { ok: false, reason: '公式结果「' + actual + '」与预期「' + want + '」不一致' };
        } catch (e) {
            return { ok: null, reason: '自检异常：' + (e && e.message ? e.message : e) };
        }
    }

    /** 静态模式：JS 查表后批量写入 */
    function executeStatic(sheet) {
        var matchIdx = columnIndex(state.matchLetter);
        var returnIdx = columnIndex(state.returnLetter);
        if (matchIdx < 0 || returnIdx < 0) {
            alert('列信息已失效，请重新选择匹配列与返回列。');
            return;
        }

        var rows = state.rows || 1;
        var target = state.target;

        // 读取条件列的值。
        // 起始行取条件单元格自身的行，与公式模式保持一致：
        // 输出第 target.r1+k 行对应条件第 cond.r1+k 行。
        var condAddr = Api.buildAddress(state.cond.r1, state.cond.c1,
            state.cond.r1 + rows - 1, state.cond.c1);
        var condTexts = Api.readTexts(sheet.Range(condAddr));

        var condValues = [];
        for (var i = 0; i < rows; i++) {
            var row = condTexts[i] || [];
            condValues.push(row[0]);
        }

        var mapResult = Lookup.buildLookupMap(state.dataRows, matchIdx, returnIdx);
        var found = Lookup.lookupValues(mapResult, condValues);

        // 覆盖预检
        var occupied = Lookup.scanOccupied(Api.readTexts(
            sheet.Range(Api.buildAddress(target.r1, target.c1, target.r1 + rows - 1, target.c1))));
        if (occupied.length) {
            if (!confirm('目标区域已有 ' + occupied.length + ' 处数据将被覆盖，是否继续？')) {
                return;
            }
        }

        // 批量写入：二维数组一次赋值
        var output = [];
        for (var r = 0; r < rows; r++) {
            output.push([found.values[r]]);
        }

        try {
            // 逐格写入，避免 WPS 对多行区域一次赋值只写首格的问题
            for (var i = 0; i < rows; i++) {
                var cellAddr = Api.colLetter(target.c1) + (target.r1 + i);
                Api.writeValues(sheet.Range(cellAddr), [[output[i][0]]]);
            }
        } catch (e) {
            Logger.error('静态写入失败:', e && e.stack ? e.stack : e);
            alert('写入失败：' + (e && e.message ? e.message : e) +
                '\n\n若工作表受保护，请先解除保护。');
            return;
        }

        var msg = '已写入 ' + rows + ' 行静态值：命中 ' + (rows - found.misses) +
            ' 行，未匹配 ' + found.misses + ' 行。';
        if (mapResult.duplicates > 0) {
            msg += ' 数据源匹配列存在 ' + mapResult.duplicates + ' 个重复值（取首个）。';
        }

        els.summary.className = 'notice notice--ok';
        els.summary.textContent = msg;
        els.footLeft.textContent = '执行完成';
        saveConfig();
    }

    /* ------------------------------------------------------------------ */

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();
