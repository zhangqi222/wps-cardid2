/**
 * 数据获取工具的核心逻辑
 *
 * 表头检测、数据区域识别、匹配列推荐、公式生成。
 * 纯逻辑部分与 WPS 解耦，便于测试。
 */

(function (global) {
    'use strict';

    /* ------------------------------------------------------------------ *
     * 表头检测
     * ------------------------------------------------------------------ */

    /**
     * 判断一个单元格是否像"字段名"（标签）而非"数据"。
     *
     * 标签：文本类内容（姓名、被监护人身份证号码（必填）等都算标签）。
     * 数据：纯数字、日期、长数字串（身份证、手机号）等。
     *
     * 注意：不能用长度作为排除条件——中文表头常常很长，
     * 用长度判定会把它们误当成数据行。
     */
    function isLabelLike(text) {
        var t = norm(text);
        if (!t) { return false; }
        if (/^\d+$/.test(t)) { return false; }                       // 纯数字
        if (/^\d{4}\s*[-/年.]\s*\d{1,2}/.test(t)) { return false; }   // 日期
        if (t.replace(/\D/g, '').length >= 11) { return false; }    // 长数字串
        return true;
    }

    /** 判断是否为数据型单元格（与 isLabelLike 互补） */
    function isDataLike(text) {
        var t = norm(text);
        if (!t) { return false; }
        return !isLabelLike(t);
    }

    /**
     * 判断候选行相对其下方数据是否存在"类型转换"信号。
     *
     * 真正的表头里是字段名（文本），而同一列下方是数据（数字/日期/长数字串）。
     * 这种"同一列上下类型不同"是识别表头最可靠的信号。
     *
     * 权重规则：若候选单元格是较长的描述性文字（如"被监护人身份证号码（必填）"），
     * 它几乎不可能是数据值，因此该列的类型转换信号更强，计 2 分；
     * 短文本（如"张三"）既可能是字段名也可能是数据值，只计 1 分。
     *
     * 多列时要求总分 ≥ 2，避免把"恰好上方是短文本、下方某列恰好是数字"
     * 的数据行误判为表头；单列表头只能靠这一个信号，放宽为 ≥ 1。
     *
     * @returns {{ok:boolean, score:number, labeled:number}}
     */
    function typeShiftSignal(rows, i) {
        var row = rows[i] || [];
        var score = 0;
        var labeled = 0;

        for (var c = 0; c < row.length; c++) {
            var v = norm(row[c]);
            if (!v || !isLabelLike(v)) { continue; }
            labeled++;

            for (var r = i + 1; r < rows.length; r++) {
                var below = rows[r] || [];
                if (isDataLike(below[c])) {
                    score += (v.length >= 6) ? 2 : 1;
                    break;
                }
            }
        }

        var ok = labeled > 0 && (labeled === 1 ? score >= 1 : score >= 2);

        return { ok: ok, score: score, labeled: labeled };
    }

    /**
     * 从若干行中找出最像表头的一行。
     *
     * 判定标准：
     * 1. 只在前 3 行中寻找（表头总是靠近顶部）；
     * 2. 该行非空率 ≥ 50%；
     * 3. 该行的每个非空单元格都像字段名（不能混有身份证、日期这类数据）；
     * 4. 该行与下一行内容差异明显；
     * 5. 存在类型转换信号：该行是文本字段名，而其下方同列出现数据型单元格。
     *
     * 第 5 条是关键：无表头的数据表里首行往往就含 ID 等数据，
     * 若误判为表头会导致首条记录被排除在匹配范围之外。
     * 反之，全文本的表无法区分表头与首行数据，此时宁可不猜——
     * 漏判表头只是列名退化为列号，而误判会让首条记录查不到。
     *
     * 若没有任何一行符合表头特征（无表头的数据表），返回 -1，
     * 调用方据此把全部行都当作数据处理。
     *
     * @param {Array} rows 二维数组，每个元素是一行的文本数组
     * @returns {number} 表头行索引（相对 rows），未找到返回 -1
     */
    function detectHeaderRow(rows) {
        if (!rows || rows.length === 0) { return -1; }
        if (rows.length === 1) { return -1; }

        var best = -1;
        var bestScore = -1;
        var limit = Math.min(rows.length - 1, 2);

        for (var i = 0; i <= limit; i++) {
            var row = rows[i] || [];
            var filled = 0;
            var total = 0;
            var allLabel = true;
            for (var c = 0; c < row.length; c++) {
                total++;
                var cell = norm(row[c]);
                if (cell !== '') {
                    filled++;
                    if (!isLabelLike(cell)) { allLabel = false; }
                }
            }
            if (total === 0 || filled === 0) { continue; }

            var fillRate = filled / total;
            if (fillRate < 0.5) { continue; }

            // 混入数据型单元格的行是数据行，不是表头
            if (!allLabel) { continue; }

            // 类型转换信号
            var signal = typeShiftSignal(rows, i);
            if (!signal.ok) { continue; }

            // 与下一行的差异度
            var next = rows[i + 1];
            if (!next || !next.length) { continue; }
            var same = 0;
            var len = Math.max(row.length, next.length);
            for (var k = 0; k < len; k++) {
                var a = norm(row[k]);
                var b = norm(next[k]);
                if (a === b) { same++; }
            }
            var diff = 1 - same / len;
            if (diff < 0.3) { continue; }

            var score = fillRate * 0.3 + diff * 0.5 + signal.score * 0.2;
            if (score > bestScore) {
                bestScore = score;
                best = i;
            }
        }

        return best;
    }

    function norm(v) {
        return String(v === null || v === undefined ? '' : v).trim();
    }

    /**
     * 生成列名列表。
     * 有表头用字段名，无表头用列号；重名时附加列号消歧。
     *
     * @param {Array} headerRow 表头行的文本数组
     * @param {number} colCount 总列数
     * @param {Array} colLetters 各列的列字母
     */
    function buildColumnLabels(headerRow, colCount, colLetters) {
        var labels = [];
        var counts = {};

        var useHeader = !!headerRow && headerRow.length > 0;
        for (var i = 0; i < colCount; i++) {
            var name = useHeader ? norm(headerRow[i]) : '';
            labels.push(name);
            if (name) { counts[name] = (counts[name] || 0) + 1; }
        }

        var result = [];
        for (var j = 0; j < colCount; j++) {
            var letter = colLetters[j] || Api.colLetter(j + 1);
            var label = labels[j];
            if (!label) {
                result.push({ value: letter, label: letter, letter: letter, index: j });
            } else if (counts[label] > 1) {
                result.push({ value: letter, label: label + ' (' + letter + '列)', letter: letter, index: j });
            } else {
                result.push({ value: letter, label: label, letter: letter, index: j });
            }
        }
        return result;
    }

    /* ------------------------------------------------------------------ *
     * 匹配列推荐
     * ------------------------------------------------------------------ */

    /**
     * 在数据区域中查找包含指定条件值的列。
     *
     * @param {Array} data 二维数组（不含表头）
     * @param {string} value 条件值
     * @returns {{hits:Array<number>, limited:boolean}} 命中的列索引数组
     */
    function findMatchColumns(data, value, maxScanRows) {
        var target = norm(value);
        var hits = [];
        if (!target || !data || data.length === 0) { return { hits: hits, limited: false }; }

        var limit = Math.min(data.length, maxScanRows || data.length);
        var colCount = 0;
        for (var r = 0; r < limit; r++) {
            if (data[r] && data[r].length > colCount) { colCount = data[r].length; }
        }

        for (var c = 0; c < colCount; c++) {
            for (var rr = 0; rr < limit; rr++) {
                var row = data[rr] || [];
                if (norm(row[c]) === target) {
                    hits.push(c);
                    break;
                }
            }
        }

        return { hits: hits, limited: limit < data.length };
    }

    /* ------------------------------------------------------------------ *
     * 公式生成
     * ------------------------------------------------------------------ */

    /**
     * 生成 INDEX+MATCH 查找公式。
     *
     * @param {Object} opt
     * @param {string} opt.areaRef 数据源区域引用，如 "'[源.xlsx]Sheet1'!$A$2:$E$500"
     * @param {string} opt.matchRef 匹配列在区域内的引用，如 "'[源.xlsx]Sheet1'!$B$2:$B$500"
     * @param {number} opt.returnIndex 返回列在区域内的序号（从 1 开始）
     * @param {string} opt.condRef 条件单元格引用，如 "$A2"
     * @param {boolean} opt.sameColumn 条件列与结果列是否同列（防循环引用）
     * @param {number} opt.rowOffset 条件行相对目标行的偏移，同列时用于 ROW() 间接定位
     */
    function buildLookupFormula(opt) {
        var area = opt.areaRef;
        var match = opt.matchRef;
        var cond = opt.condRef;
        var idx = opt.returnIndex;

        // 条件列与结果列同列时，直接引用会造成循环引用。
        // 改用 INDEX(整列, ROW()+偏移) 间接取值：拖拽时 ROW() 变化，
        // 偏移量恒定，因此始终定位到与结果保持固定行差的条件单元格。
        var condExpr = cond;
        if (opt.sameColumn) {
            var offset = opt.rowOffset || 0;
            condExpr = 'INDEX(' + opt.condColumnRef + ',ROW()' +
                (offset === 0 ? '' : (offset > 0 ? '+' + offset : String(offset))) + ')';
        }

        return '=IFERROR(INDEX(' + area + ',MATCH(' + condExpr + ',' + match + ',0),' + idx + '),"未匹配")';
    }

    /**
     * 生成跨工作簿的外部引用前缀。
     * 已保存的工作簿用短引用，未保存的返回 null（无法生成外部引用）。
     */
    function buildExternalRef(workbookName, sheetName) {
        if (!workbookName || !sheetName) { return null; }
        var safeSheet = String(sheetName).replace(/'/g, "''");
        return "'[" + workbookName + "]" + safeSheet + "'!";
    }

    /* ------------------------------------------------------------------ *
     * 静态查表
     * ------------------------------------------------------------------ */

    /**
     * 构建查找用的 Map。
     * 键为规范化后的匹配值，值为返回列文本。重复键保留首个并计数。
     *
     * @returns {{map:Object, duplicates:number, total:number}}
     */
    function buildLookupMap(data, matchColIndex, returnColIndex) {
        var map = {};
        var duplicates = 0;
        var total = 0;

        for (var r = 0; r < data.length; r++) {
            var row = data[r] || [];
            var key = norm(row[matchColIndex]);
            if (!key) { continue; }
            total++;
            if (Object.prototype.hasOwnProperty.call(map, key)) {
                duplicates++;
                continue;
            }
            map[key] = row[returnColIndex] === undefined ? '' : row[returnColIndex];
        }

        return { map: map, duplicates: duplicates, total: total };
    }

    /**
     * 用 Map 查表。
     *
     * @param {Object} mapResult buildLookupMap 的结果
     * @param {Array} condValues 条件值数组
     * @returns {{values:Array, misses:number}} misses 为未命中数量
     */
    function lookupValues(mapResult, condValues) {
        var values = [];
        var misses = 0;

        for (var i = 0; i < condValues.length; i++) {
            var key = norm(condValues[i]);
            if (key && Object.prototype.hasOwnProperty.call(mapResult.map, key)) {
                values.push(mapResult.map[key]);
            } else {
                values.push('未匹配');
                misses++;
            }
        }

        return { values: values, misses: misses };
    }

    /* ------------------------------------------------------------------ *
     * 覆盖预检
     * ------------------------------------------------------------------ */

    /**
     * 扫描目标区域中已有内容的单元格。
     *
     * @param {Array} texts 目标区域的文本二维数组
     * @returns {Array<{row:number, col:number, text:string}>} 行列均从 0 开始
     */
    function scanOccupied(texts) {
        var occupied = [];
        if (!texts) { return occupied; }
        for (var r = 0; r < texts.length; r++) {
            var row = texts[r] || [];
            for (var c = 0; c < row.length; c++) {
                var v = row[c];
                if (v !== null && v !== undefined && String(v).trim() !== '') {
                    occupied.push({ row: r, col: c, text: String(v) });
                }
            }
        }
        return occupied;
    }

    /* ------------------------------------------------------------------ *
     * 导出
     * ------------------------------------------------------------------ */

    global.Lookup = {
        detectHeaderRow: detectHeaderRow,
        buildColumnLabels: buildColumnLabels,
        findMatchColumns: findMatchColumns,
        buildLookupFormula: buildLookupFormula,
        buildExternalRef: buildExternalRef,
        buildLookupMap: buildLookupMap,
        lookupValues: lookupValues,
        scanOccupied: scanOccupied
    };
})(typeof window !== 'undefined' ? window : this);
