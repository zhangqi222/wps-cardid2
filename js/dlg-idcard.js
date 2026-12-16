/**
 * 身份证工具弹窗逻辑
 *
 * 交互要点：
 * - 源区域与目标区域都在表格中选，弹窗只做展示与参数设置；
 * - 选区变化通过 Application.Sub 事件监听，实时刷新；
 * - 整列选择先与 UsedRange 求交集裁剪，避免遍历 104 万行。
 */

(function () {
    'use strict';
    var global = window;

    var state = {
        source: null,      // {r1,c1,r2,c2,wholeColumn,address,clipped}
        target: null,
        format: 'yyyy-mm-dd',
        staticMode: false,
        fillField: 'birthday'  // 'birthday' | 'gender'：一次只填一项
    };

    var els = {};

    /* ------------------------------------------------------------------ *
     * 初始化
     * ------------------------------------------------------------------ */

    function init() {
    var _dialogKey = 'idcard';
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

        els.srcAddress = document.getElementById('srcAddress');
        els.lblSrc = document.getElementById('lblSrc');
        els.previewText = document.getElementById('previewText');
        els.lblPreview = document.getElementById('lblPreview');
        els.tgtAddress = document.getElementById('tgtAddress');
        els.lblTgt = document.getElementById('lblTgt');
        els.selFormat = document.getElementById('selFormat');
        els.fieldFormat = document.getElementById('fieldFormat');
        els.optStatic = document.getElementById('optStatic');
        els.radBirthday = document.getElementById('radBirthday');
        els.radGender = document.getElementById('radGender');
        els.notice = document.getElementById('notice');
        els.summary = document.getElementById('summary');
        els.footLeft = document.getElementById('footLeft');
        els.btnReset = document.getElementById('btnReset');
        els.btnSubmit = document.getElementById('btnSubmit');

        loadConfig();
        updateFormatVisibility();

        els.selFormat.addEventListener('change', function () {
            state.format = els.selFormat.value;
            renderPreview();
            saveConfig();
        });
        els.optStatic.addEventListener('change', function () {
            state.staticMode = els.optStatic.checked;
            renderPreview();
            saveConfig();
        });
        bindRadio(els.radBirthday, 'birthday');
        bindRadio(els.radGender, 'gender');
        els.btnReset.addEventListener('click', function () {
            state.source = null;
            state.target = null;
            render();
        });

        // 地址框为只读展示，选区唯一入口是「选择」按钮（原生 InputBox）。
        // 不再监听选区变化/轮询，避免与原生选择器双重回填、互相覆盖。
        bindPickerButton('btnPickSrc', 'source', '源区域');
        bindPickerButton('btnPickTgt', 'target', '目标区域');

        els.btnSubmit.addEventListener('click', onSubmit);

        Logger.info('身份证工具弹窗已初始化');
    }

    function bindRadio(radio, field) {
        if (!radio) { return; }
        radio.addEventListener('change', function () {
            if (radio.checked) {
                state.fillField = field;
                updateFormatVisibility();
                saveConfig();
                renderFooter();
            }
        });
    }

    function updateFormatVisibility() {
        if (!els.fieldFormat) { return; }
        if (state.fillField === 'gender') {
            els.fieldFormat.classList.add('hidden');
        } else {
            els.fieldFormat.classList.remove('hidden');
        }
    }

    function loadConfig() {
        var cfg = Store.getSection('idcard') || {};
        if (cfg.birthdayFormat) {
            state.format = cfg.birthdayFormat;
            els.selFormat.value = state.format;
        }
        state.staticMode = !!cfg.staticMode;
        els.optStatic.checked = state.staticMode;
        state.fillField = cfg.fillField === 'gender' ? 'gender' : 'birthday';
        if (els.radGender) { els.radGender.checked = state.fillField === 'gender'; }
        if (els.radBirthday) { els.radBirthday.checked = state.fillField === 'birthday'; }
    }

    function saveConfig() {
        Store.setSection('idcard', {
            birthdayFormat: state.format,
            staticMode: state.staticMode,
            fillField: state.fillField
        });
    }

    /* ------------------------------------------------------------------ *
     * 渲染
     * ------------------------------------------------------------------ */

    function render() {
        renderSource();
        renderTarget();
        renderPreview();
        renderFooter();
    }

    function renderSource() {
        if (!state.source) {
            els.srcAddress.value = '';
            if (global.Tip) { Tip.set(els.lblSrc, '点击「选择」按钮，在表格中点选/拖拽身份证号区域（可点列头选整列）'); }
            return;
        }
        els.srcAddress.value = state.source.address;
        var srcStatus = state.source.clipped
            ? '已自动裁剪到有数据的区域'
            : (state.source.wholeColumn ? '整列选区' : '已选择区域');
        if (global.Tip) { Tip.set(els.lblSrc, '区域：' + srcStatus); }
    }

    function renderTarget() {
        if (!state.target) {
            els.tgtAddress.value = '';
            if (global.Tip) { Tip.set(els.lblTgt, '点击「选择」按钮，在表格中点选/拖拽目标单元格/列（可选整列）'); }
            return;
        }

        els.tgtAddress.value = state.target.address;
        var tgtStatus = state.target.clipped
            ? '已自动裁剪到有数据的区域'
            : (state.target.wholeColumn ? '整列选区' : '选区');
        var rule = isTargetWholeColumn()
            ? '按源行号同行对齐写入'
            : '从 ' + state.target.address.split(':')[0] + ' 起向下填充';
        if (global.Tip) { Tip.set(els.lblTgt, '目标单元格：' + tgtStatus + '；' + rule); }
    }

    /**
     * 目标是否为整列。
     *
     * 判定依据是选区本身是否延伸到了工作表最后一行（即用户点了列头），
     * 而不是"选到了数据末尾"——后者会把用户明确选的 B2:B50 误判为整列。
     */
    function isTargetWholeColumn() {
        if (!state.target) { return false; }
        // 多列选区不按整列处理
        if (state.target.c2 > state.target.c1) { return false; }
        return !!state.target.wholeColumn;
    }

    function renderPreview() {
        if (!state.source) {
            els.previewText.textContent = '—';
            els.previewText.className = 'field-value field-value--muted';
            if (global.Tip) { Tip.set(els.lblPreview, '选择源区域后显示第一格的解析结果'); }
            return;
        }

        var sheet = Api.getActiveSheet();
        var firstCell = sheet.Range(Api.colLetter(state.source.c1) + state.source.r1);
        var text = firstCell.Text;
        // WPS JSAPI 的 Value 读取在部分版本返回 undefined，统一走 Value2 兼容读
        var rawValue = Api.readValues(firstCell)[0][0];

        var info = IdCard.parse(text, state.format);
        var tipText;

        if (!text || String(text).trim() === '') {
            els.previewText.textContent = '（空）';
            els.previewText.className = 'field-value field-value--muted';
            tipText = '第一个源单元格为空';
        } else {
            els.previewText.textContent = info.birthday + '  ' + info.gender +
                (info.valid ? '' : '  （' + info.reason + '）');
            els.previewText.className = 'field-value';
            tipText = '首个单元格解析结果';
        }

        // 数值格式警告——18 位身份证以数字存储会丢末三位
        if (typeof rawValue === 'number' && String(text).replace(/\D/g, '').length >= 15) {
            tipText = '⚠ 该单元格为数值格式，末位可能已丢失，请将列设为文本格式';
        }
        if (global.Tip) { Tip.set(els.lblPreview, tipText); }
    }

    function showNotice(cls, text) {
        if (!text) { return; }
        els.notice.className = 'notice ' + cls;
        els.notice.textContent = text;
    }

    function applyManualAddress(role, text) {
        var v = String(text || '').trim();
        if (!v) { return; }
        var box = Api.parseAddress(v);
        if (!box) {
            showNotice('notice--warn', '地址格式不正确：' + v + '（示例：A2:A100 或 B2）');
            return;
        }
        box.clipped = false;
        box.wholeColumn = !!box.wholeColumn;
        if (role === 'source') {
            // 每次选择都裁剪到真实数据行（保留用户选中的列），避免遍历空白/百万行
            var clipped = Api.clipToUsed(box, Api.getActiveSheet(), { keepCols: true });
            if (clipped.empty) {
                showNotice('notice--warn', '所选区域内没有可识别的内容，请重新选择。');
                render();
                return;
            }
            box.r1 = clipped.r1;
            box.r2 = clipped.r2;
            box.c1 = clipped.c1;
            box.c2 = clipped.c2;
            box.clipped = clipped.clipped;
            box.wholeColumn = false;
            box.address = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
            state.source = box;
        } else {
            box.address = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
            state.target = box;
        }
        render();
    }

    /** 「选择」按钮：走 WPS 原生 InputBox 区域选择器，不依赖弹窗选区事件 */
    function bindPickerButton(btnId, role, label) {
        var btn = document.getElementById(btnId);
        if (!btn) { return; }
        btn.addEventListener('click', function () {
            try {
                var addr = Api.pickRange('请点选或拖拽选择' + label);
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

    function renderFooter() {
        var ready = !!(state.source && state.target);
        els.btnSubmit.disabled = !ready;

        if (!state.source) {
            els.footLeft.textContent = '请先在表格中选择源区域（身份证列）';
            return;
        }
        if (!state.target) {
            els.footLeft.textContent = '请再在表格中选择目标区域（' +
                (state.fillField === 'gender' ? '性别列' : '生日列') + '）';
            return;
        }
        els.footLeft.textContent = '源 ' + state.source.address + '  →  目标 ' + state.target.address +
            '（' + (state.staticMode ? '静态数值' : '公式') + '）';
    }

    /* ------------------------------------------------------------------ *
     * 执行
     * ------------------------------------------------------------------ */

    function onSubmit() {
        if (!state.source || !state.target) { return; }

        var sheet = Api.getActiveSheet();
        var src = state.source;
        var tgt = state.target;

        var srcAddr = Api.buildAddress(src.r1, src.c1, src.r2, src.c2);
        var texts;
        try {
            texts = Api.readTexts(sheet.Range(srcAddr));
        } catch (eRead) {
            alert('读取源区域失败：' + (eRead && eRead.message ? eRead.message : eRead));
            return;
        }

        // 逐格解析，按跳过策略生成写入计划
        var plan = buildPlan(texts, src);
        if (!plan.items.length) {
            alert('未在源区域中识别到任何有效的身份证号码。');
            return;
        }

        // 目标写入位置
        var wholeColumn = isTargetWholeColumn();
        var targets = resolveTargets(plan, src, tgt, wholeColumn);
        if (!targets.length) {
            alert('无法确定写入位置，请重新选择目标区域。');
            return;
        }

        // 覆盖预检
        var occupied;
        try {
            occupied = scanTarget(sheet, targets);
        } catch (eScan) {
            alert('检查目标区域失败：' + (eScan && eScan.message ? eScan.message : eScan));
            return;
        }
        if (occupied.length) {
            if (!confirmOverwrite(occupied)) { return; }
        }

        try {
            write(sheet, plan, targets, src, tgt, wholeColumn);
        } catch (e) {
            Logger.error('写入失败:', e && e.stack ? e.stack : e);
            alert('写入失败：' + (e && e.message ? e.message : e) +
                '\n\n若工作表受保护，请先解除保护。');
            return;
        }

        showSummary(plan, targets);
        saveConfig();
    }

    /**
     * 构建写入计划。
     *
     * 目标侧固定为「生日列 + 性别列」两列，因此源区域按单列处理：
     * 若用户选了多列，只取第一列，避免同一源行的多个身份证
     * 映射到同一个目标行而互相覆盖。
     */
    function buildPlan(texts, src) {
        var items = [];
        var skipped = { blank: 0, malformed: 0 };
        var multiColumn = (src.c2 > src.c1);

        for (var r = 0; r < texts.length; r++) {
            var row = texts[r] || [];
            // 仅处理源区域的第一列
            var text = row[0];
            var trimmed = String(text === null || text === undefined ? '' : text).trim();
            var sourceRow = src.r1 + r;

            if (!trimmed) {
                skipped.blank++;
                continue;
            }

            var info = IdCard.parse(text, state.format);
            if (!info.birthday) {
                skipped.malformed++;
                continue;
            }

            // 固定原位策略：保持同行
            var item = {
                sourceRow: sourceRow,
                sourceCol: src.c1,
                info: info,
                targetRow: sourceRow
            };

            items.push(item);
        }

        return { items: items, skipped: skipped, multiColumn: multiColumn };
    }

    /**
     * 解析写入目标位置。
     *
     * 整列模式：同行对齐，源第 N 行 → 目标第 N 行。
     * 锚点模式：从目标锚点起依次排列。
     */
    function resolveTargets(plan, src, tgt, wholeColumn) {
        var targets = [];

        for (var i = 0; i < plan.items.length; i++) {
            var item = plan.items[i];
            var row;

            if (wholeColumn) {
                // 同行对齐：保持源行号
                row = item.targetRow;
            } else {
                // 锚点向下对齐：从锚点起依次排列
                row = tgt.r1 + i;
            }

            // 一次只填一项：目标列只有一列，写入内容由 state.fillField 决定
            targets.push({
                row: row,
                writeCol: tgt.c1
            });
        }
        return targets;
    }

    /** 扫描目标区域已有内容 */
    function scanTarget(sheet, targets) {
        var occupied = [];
        var seen = {};
        var batch = [];

        for (var i = 0; i < targets.length; i++) {
            var t = targets[i];
            var col = t.writeCol;
            var key = t.row + ':' + col;
            if (seen[key]) { continue; }
            seen[key] = true;
            batch.push({ row: t.row, col: col });
        }

        // 按列分组批量读取，避免逐格调用
        var byCol = {};
        for (var j = 0; j < batch.length; j++) {
            var item = batch[j];
            if (!byCol[item.col]) { byCol[item.col] = []; }
            byCol[item.col].push(item.row);
        }

        for (var col in byCol) {
            if (!Object.prototype.hasOwnProperty.call(byCol, col)) { continue; }
            var rows = byCol[col].sort(function (a, b) { return a - b; });
            var min = rows[0], max = rows[rows.length - 1];
            var addr = Api.colLetter(parseInt(col, 10)) + min + ':' +
                Api.colLetter(parseInt(col, 10)) + max;
            var texts = Api.readTexts(sheet.Range(addr));
            for (var k = 0; k < rows.length; k++) {
                var idx = rows[k] - min;
                var rowArr = texts[idx] || [];
                var v = rowArr[0];
                if (v !== null && v !== undefined && String(v).trim() !== '') {
                    occupied.push({
                        address: Api.colLetter(parseInt(col, 10)) + rows[k],
                        text: String(v)
                    });
                }
            }
        }

        return occupied;
    }

    /** 覆盖确认 */
    function confirmOverwrite(occupied) {
        var preview = occupied.slice(0, 12).map(function (o) {
            return o.address + ' = ' + o.text;
        }).join('\n');
        if (occupied.length > 12) {
            preview += '\n… 另有 ' + (occupied.length - 12) + ' 处';
        }
        return confirm('目标区域已有 ' + occupied.length + ' 处数据将被覆盖：\n\n' +
            preview + '\n\n是否继续？');
    }

    /** 执行写入（一次只填所选的一项：生日或性别） */
    function write(sheet, plan, targets, src, tgt, wholeColumn) {
        var format = state.format;
        var isBirthday = (state.fillField === 'birthday');

        // 静态模式写生日时是形如 "1990-05-17" 的文本，常规格式可能被 WPS 识别为日期值。
        // 先把目标列设为文本格式，确保与公式模式（TEXT() 返回文本）输出一致。
        if (state.staticMode && isBirthday && targets.length) {
            var wCol = targets[0].writeCol;
            var firstRow = targets[0].row;
            var lastRow = targets[targets.length - 1].row;
            try {
                Api.setNumberFormat(
                    sheet.Range(Api.colLetter(wCol) + firstRow + ':' +
                        Api.colLetter(wCol) + lastRow), '@');
            } catch (e) {
                Logger.warn('设置文本格式失败:', e && e.message);
            }
        }

        for (var i = 0; i < plan.items.length; i++) {
            var item = plan.items[i];
            var t = targets[i];
            var cell = sheet.Range(Api.colLetter(t.writeCol) + t.row);

            if (state.staticMode) {
                // WPS JSAPI：Value 只读，必须用 Value2 写入
                Api.writeValues(cell, [[isBirthday ? item.info.birthday : item.info.gender]]);
            } else {
                var srcRef = '$' + Api.colLetter(item.sourceCol) + item.sourceRow;
                cell.Formula = isBirthday
                    ? IdCard.buildBirthdayFormula(srcRef, format)
                    : IdCard.buildGenderFormula(srcRef);
            }
        }

        Logger.info('身份证工具写入完成', '条目数', plan.items.length, '字段', state.fillField);
    }

    /** 显示处理摘要 */
    function showSummary(plan, targets) {
        var firstRow = targets[0] ? targets[0].row : 0;
        var lastRow = targets.length ? targets[targets.length - 1].row : 0;
        var col = targets.length ? Api.colLetter(targets[0].writeCol) : '';
        var fieldName = (state.fillField === 'gender') ? '性别' : '生日';

        var msg = '识别到 ' + plan.items.length + ' 个有效身份证，跳过 ' +
            plan.skipped.blank + ' 个空单元格、' +
            plan.skipped.malformed + ' 个非身份证内容，已将' + fieldName + '写入 ' +
            col + firstRow + ':' + col + lastRow + '。';

        if (plan.multiColumn) {
            msg += ' 注意：源区域包含多列，已只处理第一列。';
        }

        els.summary.className = 'notice notice--ok';
        els.summary.textContent = msg;
        els.notice.className = 'notice notice--info hidden';

        els.footLeft.textContent = '执行完成';
        Logger.info('摘要:', msg);
    }

    /* ------------------------------------------------------------------ */

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }
})();
