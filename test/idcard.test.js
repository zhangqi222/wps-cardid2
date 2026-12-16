/**
 * 身份证解析单元测试（纯函数，不依赖 WPS）
 * 运行：node test/idcard.test.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const vm = require('vm');

// 在沙箱中加载 idcard.js（它是 IIFE，挂载到 window）
const src = fs.readFileSync(path.join(__dirname, '..', 'js', 'idcard.js'), 'utf8');
const sandbox = { window: {} };
sandbox.window = sandbox;
vm.createContext(sandbox);
vm.runInContext(src, sandbox);
const IdCard = sandbox.IdCard;

let passed = 0;
let failed = 0;

function assert(name, actual, expected) {
    const ok = actual === expected;
    if (ok) {
        passed++;
        console.log(`  PASS  ${name}`);
    } else {
        failed++;
        console.log(`  FAIL  ${name}\n        期望: ${JSON.stringify(expected)}\n        实际: ${JSON.stringify(actual)}`);
    }
}

function section(title) {
    console.log(`\n=== ${title} ===`);
}

/* ------------------------------------------------------------------ */
section('18 位身份证');

// 11010519491231002X：第 17 位为 2（偶数）→ 女
const c1 = IdCard.parse('11010519491231002X');
assert('18位-有效', c1.valid, true);
assert('18位-生日', c1.birthday, '1949-12-31');
assert('18位-性别', c1.gender, '女');
assert('18位-无原因', c1.reason, '');

// 440301199003077616：第 17 位为 1（奇数）→ 男，校验位为 6
const c2 = IdCard.parse('440301199003077616');
assert('18位-有效-校验位6', c2.valid, true);
assert('18位-生日', c2.birthday, '1990-03-07');
assert('18位-性别', c2.gender, '男');

// 末位写成 X 但实际应为 6 → 校验位不符，生日性别仍可解析
const c2b = IdCard.parse('44030119900307761X');
assert('18位-X结尾-校验位不符', c2b.valid, false);
assert('18位-X结尾-原因', c2b.reason, '校验位不符');
assert('18位-X结尾-生日仍可解析', c2b.birthday, '1990-03-07');
assert('18位-X结尾-性别仍可解析', c2b.gender, '男');

/* ------------------------------------------------------------------ */
section('15 位身份证');

const c3 = IdCard.parse('130503670401001');
assert('15位-有效', c3.valid, true);
assert('15位-生日补19', c3.birthday, '1967-04-01');
assert('15位-性别', c3.gender, '男');

const c4 = IdCard.parse('110105491231001');
assert('15位-第15位为1即男', c4.gender, '男');

// 15 位第 15 位为偶数 → 女
const c4b = IdCard.parse('110105491231002');
assert('15位-第15位为2即女', c4b.gender, '女');

/* ------------------------------------------------------------------ */
section('非法输入');

assert('空值', IdCard.parse('').reason, '空值');
assert('null', IdCard.parse(null).reason, '空值');
assert('undefined', IdCard.parse(undefined).reason, '空值');
assert('文字', IdCard.parse('张三').reason, '格式不符');
assert('长度不足', IdCard.parse('1101051949123').reason, '格式不符');
assert('长度超长', IdCard.parse('1101051949123100212').reason, '格式不符');
assert('含字母(非末位)', IdCard.parse('1101051949123X02X').reason, '格式不符');

const badMonth = IdCard.parse('11010519491331002X');
assert('13月非法', badMonth.reason, '月份非法');
assert('13月无效', badMonth.valid, false);

const badDay = IdCard.parse('11010519490230002X');
assert('2月30日非法', badDay.reason, '日期非法');

const leapBad = IdCard.parse('11010519010229002X');
assert('1900年2月29日非法(世纪非闰年)', leapBad.reason, '日期非法');

// 11010520040229002 的校验位是 0，不是 X
const leapOk = IdCard.parse('110105200402290020');
assert('2004年2月29日合法', leapOk.reason, '');
assert('2004闰日有效', leapOk.valid, true);

/* ------------------------------------------------------------------ */
section('全角与空白清洗');

assert('全角数字', IdCard.parse('１１０１０５１９４９１２３１００２Ｘ').birthday, '1949-12-31');
assert('前后空格', IdCard.parse('  11010519491231002X  ').birthday, '1949-12-31');
assert('Excel撇号前缀', IdCard.parse("'11010519491231002X").birthday, '1949-12-31');
assert('中间空格', IdCard.parse('110105 19491231002X').birthday, '1949-12-31');

/* ------------------------------------------------------------------ */
section('生日格式');

assert('yyyy-mm-dd', IdCard.parse('11010519491231002X', 'yyyy-mm-dd').birthday, '1949-12-31');
assert('yyyy/mm/dd', IdCard.parse('11010519491231002X', 'yyyy/mm/dd').birthday, '1949/12/31');
assert('yyyy年mm月dd日', IdCard.parse('11010519491231002X', 'yyyy年mm月dd日').birthday, '1949年12月31日');
assert('未知格式回落默认', IdCard.parse('11010519491231002X', 'bogus').birthday, '1949-12-31');

/* ------------------------------------------------------------------ */
section('快速筛除');

assert('像身份证-18位', IdCard.looksLikeIdCard('11010519491231002X'), true);
assert('像身份证-15位', IdCard.looksLikeIdCard('130503670401001'), true);
assert('像身份证-全角', IdCard.looksLikeIdCard('１１０１０５１９４９１２３１００２Ｘ'), true);
assert('不像-标题行', IdCard.looksLikeIdCard('身份证号'), false);
assert('不像-空', IdCard.looksLikeIdCard(''), false);
assert('不像-数字串', IdCard.looksLikeIdCard('13800138000'), false);

/* ------------------------------------------------------------------ */
section('归一为18位');

assert('18位保持', IdCard.to18('11010519491231002X'), '11010519491231002X');
assert('15位转换补校验位', IdCard.to18('130503670401001'), '130503196704010016');
assert('非法返回null', IdCard.to18('abc'), null);

/* ------------------------------------------------------------------ */
section('校验位');

assert('校验位计算', IdCard.checkDigit('11010519491231002'), 'X');
assert('校验位-错误输入', IdCard.checkDigit('abc'), null);

/* ------------------------------------------------------------------ */
section('公式模板');

const bf = IdCard.buildBirthdayFormula('$A2', 'yyyy-mm-dd');
assert('生日公式含LEN分支', bf.indexOf('LEN($A2)=18') > -1, true);
assert('生日公式含TEXT', bf.indexOf('TEXT(') > -1, true);
assert('生日公式含IFERROR', bf.indexOf('IFERROR(') > -1, true);
assert('生日公式含格式码', bf.indexOf('"yyyy-mm-dd"') > -1, true);
assert('生日公式中文格式转义', IdCard.buildBirthdayFormula('$A2', 'yyyy年mm月dd日').indexOf('yyyy"年"mm"月"dd"日"') > -1, true);
// 18 位生日必须取第7~10位年/11~12位月/13~14位日（130435198512220013 → 1985-12-22）
assert('生日公式18位-年取第7~10位', bf.indexOf('MID($A2,7,4)') > -1, true);
assert('生日公式18位-月取第11~12位', bf.indexOf('MID($A2,11,2)') > -1, true);
assert('生日公式18位-日取第13~14位', bf.indexOf('MID($A2,13,2)') > -1, true);
assert('生日公式18位-不再错用LEFT4位', bf.indexOf('LEFT($A2,4)') === -1, true);
assert('源130435198512220013解析为1985-12-22', IdCard.parse('130435198512220013', 'yyyy-mm-dd').birthday, '1985-12-22');

const gf = IdCard.buildGenderFormula('$A2');
assert('性别公式含MOD', gf.indexOf('MOD(') > -1, true);
assert('性别公式含IF', gf.indexOf('IF(') > -1, true);
assert('性别公式含男女', gf.indexOf('"男"') > -1 && gf.indexOf('"女"') > -1, true);

/* ------------------------------------------------------------------ */
console.log(`\n${'='.repeat(46)}`);
console.log(`通过 ${passed} 项，失败 ${failed} 项`);
console.log(`${'='.repeat(46)}`);
process.exit(failed === 0 ? 0 : 1);
