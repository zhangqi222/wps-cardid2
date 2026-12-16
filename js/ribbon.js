/**
 * 功能区回调与按钮分发
 */

(function (global) {
    'use strict';

    /** 弹窗页面的相对路径 */
    var DIALOGS = {
        idcard: 'js/dlg-idcard.html',
        lookup: 'js/dlg-lookup.html'
    };

    /**
     * 加载项初始化。ribbon.xml 的 onLoad 指向此函数。
     */
        function OnAddinLoad(ribbonUI) {
        // 标记当前为入口（主）上下文：getSelection 应优先使用直接读取的选区，
        // 而不是 PluginStorage 里的选区桥（后者可能滞后/只有单格）。
        try { global.__wpsToolIsMainContext = true; } catch (eFlag) {}
        global.Logger.info('加载项初始化完成', ribbonUI ? '' : '(无 ribbonUI)');

        function writeSelectionToStorage() {
            try {
                var app = global.Application || (global.wps && global.wps.Application);
                if (!app) { return; }
                var sel = null;
                try { sel = app.Selection; } catch (e1) { sel = null; }
                if (!sel) { try { sel = app.ActiveCell; } catch (e2) { sel = null; } }
                if (!sel) { return; }

                // 用统一且可靠的 Range->box 解析（Address 可能只给活动单格，故优先 RC 计数）
                var box = null;
                try { box = Api.getRangeBox(sel, []); } catch (eBox) { box = null; }
                var addr = '';
                if (box) {
                    addr = Api.buildAddress(box.r1, box.c1, box.r2, box.c2);
                }
                if (!addr) {
                    try {
                        var a = sel.Address;
                        addr = (typeof a === 'function') ? a() : a;
                    } catch (e3) {
                        try { var al = sel.AddressLocal; addr = (typeof al === 'function') ? al() : al; } catch (e4) { addr = ''; }
                    }
                }
                if (typeof addr !== 'string') { addr = String(addr || ''); }
                if (!addr) { return; }

                var sheetName = '';
                try { sheetName = (app.ActiveSheet && app.ActiveSheet.Name) ? app.ActiveSheet.Name : ''; } catch (e6) { sheetName = ''; }

                var payload = JSON.stringify({ address: addr, sheetName: sheetName, ts: Date.now() });
                try { if (global.wps && global.wps.PluginStorage && global.wps.PluginStorage.setItem) { global.wps.PluginStorage.setItem('wps_tool_sel', payload); } } catch (e7a) {}
                try { if (app && app.PluginStorage && app.PluginStorage.setItem) { app.PluginStorage.setItem('wps_tool_sel', payload); } } catch (e7b) {}
                try { global.localStorage && global.localStorage.setItem('wps_tool_sel', payload); } catch (e7) {}
            } catch (e) {
                // ignore
            }
        }

        try {
            var app = global.Application || (global.wps && global.wps.Application);
            if (app && app.ApiEvent && app.ApiEvent.AddApiEventListener) {
                var handler = function () { writeSelectionToStorage(); };
                try { app.ApiEvent.AddApiEventListener('Worksheet_SelectionChange', handler); } catch (e1) {}
                try { app.ApiEvent.AddApiEventListener('Workbook_SheetSelectionChange', handler); } catch (e2) {}
                try { app.ApiEvent.AddApiEventListener('SheetSelectionChange', handler); } catch (e3) {}
                global.Logger.info('已注册SelectionChange事件');
            }
        } catch (e) {
            global.Logger.warn('注册SelectionChange失败: ' + (e && e.message));
        }

        // poll fallback (main context)
        var _lastReqTs = 0;
        var _lastReqVal = '';
        function pollSelectionBridge() {
            try {
                var raw = global.localStorage && global.localStorage.getItem('wps_tool_sel_req');
                if (raw) {
                    var obj = JSON.parse(raw);
                    if (obj && obj.ts && obj.ts !== _lastReqTs) { _lastReqTs = obj.ts; }
                }
            } catch (e) {}
            try {
                var root = global.wps && global.wps.PluginStorage ? global.wps.PluginStorage : null;
                if (root) {
                    var req2 = root.getItem('wps_tool_sel_req') || '';
                    if (req2 && req2 !== _lastReqVal) { _lastReqVal = req2; }
                }
            } catch (e2) {}
            writeSelectionToStorage();
        }
        try { setInterval(pollSelectionBridge, 300); } catch (e4) {}
        pollSelectionBridge();
        global.__wpsToolWriteSelection = writeSelectionToStorage;

        return true;
    }

    function OnAction(control) {
        var id = control ? control.Id : '';
        global.Logger.info('按钮点击:', id);
        try { if (global.__wpsToolWriteSelection) { global.__wpsToolWriteSelection(); } } catch (e0) {}

        try {
            switch (id) {
                case 'btnIdCard':
                    openDialog('idcard', '身份证工具');
                    break;
                case 'btnLookup':
                    openDialog('lookup', '数据获取工具');
                    break;
                case 'btnFreeze':
                    freezeData();
                    break;
                default:
                    global.Logger.warn('未知的按钮:', id);
                    break;
            }
        } catch (e) {
            global.Logger.error('执行失败:', e && e.stack ? e.stack : e);
            alert('操作失败：' + (e && e.message ? e.message : e));
        }
        return true;
    }

    /**
     * 打开非模态弹窗。
     */
    function openDialog(key, caption) {
        var page = DIALOGS[key];
        if (!page) {
            alert('未找到弹窗页面：' + key);
            return;
        }

        var now = Date.now();
        try {
            var root = global.wps && global.wps.PluginStorage ? global.wps.PluginStorage : null;
            if (root) {
                var openKey = 'wps_tool_dialog_open_' + key;
                var hb = parseInt(root.getItem(openKey) || '0', 10) || 0;
                if (hb && (now - hb) < 4000) {
                    global.Logger.info('弹窗已打开，忽略重复打开:', key);
                    try { alert('该工具窗口已打开，请勿重复打开。'); } catch (eAlert) {}
                    return;
                }
            }
        } catch (e2) {}

        try {
            global.__wpsToolDialogs = global.__wpsToolDialogs || {};
            var rec = global.__wpsToolDialogs[key];
            if (rec && (now - rec.ts) < 1500) {
                return;
            }
            global.__wpsToolDialogs[key] = { ts: now };
        } catch (e) {}

        var url = new URL(page, global.location.href).href;
        global.Logger.info('打开弹窗:', key, url);
        // 移除多余字段与直显提示后内容更少，按工具分别设置更紧凑的窗口尺寸
        var sizes = { idcard: [720, 300], lookup: [960, 560] };
        var sz = sizes[key] || [860, 520];
        Api.showDialog(url, caption, sz[0], sz[1]);
        global.Logger.info('已调用 ShowDialog:', key);
    }

    /**
     * 功能三：固化数据
     *
     * 把选区中的公式转为静态值，非公式单元格保持不变。
     * 采用 Range.Value2 读写法：读出公式的计算结果再写回 Value2，
     * 公式即被固化，且单元格格式得以保留。
     */
    function freezeData() {
        var app = Api.getApp();
        var selInfo = Api.getSelection();
        if (!selInfo) {
            alert('请先选择需要固化的单元格区域\n' + (Api._lastSelectionError ? ('\n调试信息：' + Api._lastSelectionError) : ''));
            return;
        }

        var box = { r1: selInfo.r1, c1: selInfo.c1, r2: selInfo.r2, c2: selInfo.c2, wholeColumn: selInfo.wholeColumn };
        var sheet = app.ActiveSheet;
        var usedBox = Api.clipToUsed(box, sheet);
        // 选区与数据区无交集（或整列为空）时没有任何可固化内容；
        // 绝不能退回扫描原始整列选区，否则会遍历 104 万行导致卡死。
        if (usedBox.empty) {
            alert('所选区域内没有可固化的内容。\n选区：' + selInfo.address);
            return;
        }
        var useBox = usedBox;
        var cellCount = (useBox.r2 - useBox.r1 + 1) * (useBox.c2 - useBox.c1 + 1);
        var MAX_FREEZE_CELLS = 50000;
        if (cellCount > MAX_FREEZE_CELLS) {
            alert('选区过大（约 ' + cellCount + ' 个单元格），为避免界面卡顿，请缩小选区后再固化。\n实际范围：' +
                Api.buildAddress(useBox.r1, useBox.c1, useBox.r2, useBox.c2));
            return;
        }
        var address = Api.buildAddress(useBox.r1, useBox.c1, useBox.r2, useBox.c2);
        global.Logger.info('固化选区', selInfo.address, 'usedEmpty=', usedBox.empty, 'final=', address);

        // WPS 对多单元格区域读 Formula/Value2 时往往只返回首格，导致只处理一个单元格。
        // 因此逐格读取、逐格判断、逐格写回，确保区域内所有公式都被固化。
        var cells = [];       // { range, value }
        var formulaCount = 0;
        for (var r = useBox.r1; r <= useBox.r2; r++) {
            for (var c = useBox.c1; c <= useBox.c2; c++) {
                var cellAddr = Api.colLetter(c) + r;
                var cell = sheet.Range(cellAddr);
                var f = Api.readFormulaScalar(cell);
                if (typeof f === 'string' && f.charAt(0) === '=') {
                    formulaCount++;
                    cells.push({ addr: cellAddr, range: cell, value: Api.readValueScalar(cell) });
                }
            }
        }

        if (formulaCount === 0) {
            alert('所选区域内没有公式，无需固化。\n选区：' + selInfo.address + '\n实际检查：' + address);
            return;
        }

        // 固化不可逆，先让用户确认（此操作会切断与源数据的联动）
        if (!confirm('将会把选定区域中的公式转为文本，此功能将造成内容不能随源内容变化而改变，请确认是否固化。')) {
            return;
        }

        try {
            // 逐格写回计算结果（Value2）。公式被其当前值替换，即完成固化。
            for (var i = 0; i < cells.length; i++) {
                Api.writeValues(cells[i].range, [[cells[i].value]]);
            }
        } catch (e) {
            global.Logger.error('固化写入失败:', e && e.message);
            alert('固化失败：' + (e && e.message ? e.message : e) + '\n\n可能是工作表被保护，请先解除保护。');
            return;
        }

        global.Logger.info('固化完成', address, '公式数', formulaCount);
        alert('固化完成：已将 ' + formulaCount + ' 个公式转为静态值。\n区域：' + address);
    }

    function GetImage(control) {
        var id = control ? control.Id : '';
        switch (id) {
            case 'btnIdCard':
                return 'icon/idcard.png';
            case 'btnLookup':
                return 'icon/lookup.png';
            case 'btnFreeze':
                return 'icon/freeze.png';
            default:
                return '';
        }
    }

    global.WpsTool = {
        OnAddinLoad: OnAddinLoad,
        OnAction: OnAction,
        GetImage: GetImage,
        openDialog: openDialog,
        freezeData: freezeData
    };

    // WPS 功能区回调必须挂在 window 全局作用域上——ribbon.xml 中写的是
    // 裸函数名（onLoad="OnAddinLoad" / onAction="OnAction"），
    // 若只暴露为 WpsTool 的属性，WPS 找不到回调，功能区将完全无响应。
    global.OnAddinLoad = OnAddinLoad;
    global.OnAction = OnAction;
    global.GetImage = GetImage;
})(typeof window !== 'undefined' ? window : this);
