/**
 * 身份证解析模块
 *
 * 全部实现为纯函数，不依赖 WPS 对象，便于单独测试。
 * 规则见 docs/方案.md 第五章。
 */

(function (global) {
    'use strict';

    /* ------------------------------------------------------------------ *
     * 格式定义
     * ------------------------------------------------------------------ */

    var FORMATS = {
        'yyyy-mm-dd': { label: 'yyyy-mm-dd', sample: '1990-05-17' },
        'yyyy/mm/dd': { label: 'yyyy/mm/dd', sample: '1990/05/17' },
        'yyyy年mm月dd日': { label: 'yyyy年mm月dd日', sample: '1990年05月17日' }
    };

    var DEFAULT_FORMAT = 'yyyy-mm-dd';

    /** Excel TEXT() 的格式码（中文版式需转义，此处给出兜底写法） */
    var EXCEL_FORMAT_CODES = {
        'yyyy-mm-dd': 'yyyy-mm-dd',
        'yyyy/mm/dd': 'yyyy/mm/dd',
        'yyyy年mm月dd日': 'yyyy"年"mm"月"dd"日"'
    };

    /* ------------------------------------------------------------------ *
     * 基础工具
     * ------------------------------------------------------------------ */

    /** 全角转半角，并去除首尾空白与不可见字符 */
    function normalize(raw) {
        if (raw === null || raw === undefined) { return ''; }
        var s = String(raw);
        // 全角字符转半角
        s = s.replace(/[！-～]/g, function (ch) {
            return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
        });
        s = s.replace(/　/g, ' ');
        // 去掉 Excel 文本前缀的撇号与各种空白
        s = s.replace(/^'+/, '');
        s = s.replace(/[\s 　]/g, '');
        return s;
    }

    function pad2(n) {
        return n < 10 ? '0' + n : '' + n;
    }

    function isLeap(year) {
        return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
    }

    function daysInMonth(year, month) {
        var days = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        if (month === 2 && isLeap(year)) { return 29; }
        return days[month - 1];
    }

    /* ------------------------------------------------------------------ *
     * 校验位
     * ------------------------------------------------------------------ */

    var WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
    var CHECK_CODES = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

    /**
     * 校验 18 位身份证的校验位（ISO 7064:1983 MOD 11-2）。
     */
    function checkDigit(code18) {
        if (!/^\d{17}$/.test(code18)) { return null; }
        var sum = 0;
        for (var i = 0; i < 17; i++) {
            sum += parseInt(code18.charAt(i), 10) * WEIGHTS[i];
        }
        return CHECK_CODES[sum % 11];
    }

    /* ------------------------------------------------------------------ *
     * 主解析函数
     * ------------------------------------------------------------------ */

    /**
     * 解析身份证号。
     *
     * @param {string} raw 原始文本
     * @param {string} format 生日格式键，默认 yyyy-mm-dd
     * @returns {{valid:boolean, reason:string, birthday:string, birthdayRaw:string,
     *            gender:string, length:number, isNumber:boolean}}
     */
    function parse(raw, format) {
        var fmt = FORMATS[format] ? format : DEFAULT_FORMAT;
        var text = normalize(raw);

        var result = {
            valid: false,
            reason: '',
            birthday: '',
            birthdayRaw: '',
            gender: '',
            length: text.length,
            isNumber: typeof raw === 'number'
        };

        if (!text) {
            result.reason = '空值';
            return result;
        }

        if (!/^\d{15}$/.test(text) && !/^\d{17}[\dXx]$/.test(text)) {
            result.reason = '格式不符';
            return result;
        }

        var year, month, day, genderDigit;

        if (text.length === 18) {
            year = parseInt(text.substr(6, 4), 10);
            month = parseInt(text.substr(10, 2), 10);
            day = parseInt(text.substr(12, 2), 10);
            genderDigit = parseInt(text.charAt(16), 10);

            var expected = checkDigit(text.substr(0, 17));
            var actual = text.charAt(17).toUpperCase();
            if (expected && expected !== actual) {
                result.reason = '校验位不符';
                // 校验位不符仍给出解析结果，标记为无效即可
            }
        } else {
            // 15 位：年份只有两位，补 19
            year = 1900 + parseInt(text.substr(6, 2), 10);
            month = parseInt(text.substr(8, 2), 10);
            day = parseInt(text.substr(10, 2), 10);
            genderDigit = parseInt(text.charAt(14), 10);
        }

        if (!(month >= 1 && month <= 12)) {
            result.reason = '月份非法';
            result.length = text.length;
            return result;
        }
        if (!(day >= 1 && day <= daysInMonth(year, month))) {
            result.reason = '日期非法';
            return result;
        }

        result.birthdayRaw = year + '-' + pad2(month) + '-' + pad2(day);
        result.birthday = formatDate(year, month, day, fmt);
        result.gender = (genderDigit % 2 === 1) ? '男' : '女';
        result.valid = result.reason === '';
        return result;
    }

    /**
     * 按指定格式输出日期字符串。
     */
    function formatDate(year, month, day, fmt) {
        var key = FORMATS[fmt] ? fmt : DEFAULT_FORMAT;
        var y = String(year);
        var m = pad2(month);
        var d = pad2(day);

        switch (key) {
            case 'yyyy/mm/dd':
                return y + '/' + m + '/' + d;
            case 'yyyy年mm月dd日':
                return y + '年' + m + '月' + d + '日';
            case 'yyyy-mm-dd':
            default:
                return y + '-' + m + '-' + d;
        }
    }

    /** 仅判断是否为合法身份证（用于整列扫描时的快速筛除） */
    function looksLikeIdCard(raw) {
        var text = normalize(raw);
        return /^\d{15}$/.test(text) || /^\d{17}[\dXx]$/.test(text);
    }

    /**
     * 归一为 18 位（15 位转 18 位），用于跨格式比较。
     *
     * 15 位转 18 位的标准做法：在第 6 位之后插入 "19"，再在末尾补上校验位。
     */
    function to18(raw) {
        var text = normalize(raw);
        if (/^\d{17}[\dXx]$/.test(text)) { return text.toUpperCase(); }
        if (/^\d{15}$/.test(text)) {
            var body = text.substr(0, 6) + '19' + text.substr(6, 9); // 17 位
            var cd = checkDigit(body);
            return cd ? body + cd : body;
        }
        return null;
    }

    /* ------------------------------------------------------------------ *
     * 公式生成
     * ------------------------------------------------------------------ */

    /**
     * 生成生日公式（统一模板，兼容 15 位与 18 位）。
     *
     * @param {string} sourceRef 源单元格引用，如 "$A2"
     * @param {string} format 生日格式键
     * @returns {string} 公式文本
     */
    function buildBirthdayFormula(sourceRef, format) {
        var code = EXCEL_FORMAT_CODES[format] || EXCEL_FORMAT_CODES[DEFAULT_FORMAT];
        // 18 位：年=第7~10位，月=第11~12位，日=第13~14位（与 parse() 的 substr(6,4)/substr(10,2)/substr(12,2) 一致）
        // 15 位：年=第7~8位(+1900)，月=第9~10位，日=第11~12位
        return '=IFERROR(TEXT(IF(LEN(' + sourceRef + ')=18,' +
            'DATE(VALUE(MID(' + sourceRef + ',7,4)),VALUE(MID(' + sourceRef + ',11,2)),VALUE(MID(' + sourceRef + ',13,2))),' +
            'DATE(1900+VALUE(MID(' + sourceRef + ',7,2)),VALUE(MID(' + sourceRef + ',9,2)),VALUE(MID(' + sourceRef + ',11,2)))' +
            '),"' + code + '"),"")';
    }

    /**
     * 生成性别公式（统一模板）。
     */
    function buildGenderFormula(sourceRef) {
        return '=IFERROR(IF(MOD(VALUE(MID(' + sourceRef + ',IF(LEN(' + sourceRef + ')=18,17,15),1)),2)=1,"男","女"),"")';
    }

    /* ------------------------------------------------------------------ *
     * 导出
     * ------------------------------------------------------------------ */

    global.IdCard = {
        FORMATS: FORMATS,
        DEFAULT_FORMAT: DEFAULT_FORMAT,
        EXCEL_FORMAT_CODES: EXCEL_FORMAT_CODES,
        normalize: normalize,
        parse: parse,
        formatDate: formatDate,
        looksLikeIdCard: looksLikeIdCard,
        to18: to18,
        checkDigit: checkDigit,
        buildBirthdayFormula: buildBirthdayFormula,
        buildGenderFormula: buildGenderFormula
    };
})(typeof window !== 'undefined' ? window : this);
