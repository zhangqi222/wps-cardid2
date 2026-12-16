/**
 * 数据获取核心逻辑单元测试（纯函数）
 * 运行：node test/lookup.test.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const vm = require('vm');

const sandbox = { console };
sandbox.window = sandbox;
// lookup.js 依赖 Api.colLetter
sandbox.Api = {
    colLetter: function (col) {
        let s = '';
        let n = col;
        while (n > 0) {
            const r = (n - 1) % 26;
            s = String.fromCharCode(65 + r) + s;
            n = Math.floor((n - 1) / 26);
        }
        return s;
    }
};
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'js', 'lookup.js'), 'utf8'), sandbox);
const Lookup = sandbox.Lookup;

let passed = 0, failed = 0;
function assert(name, actual, expected) {
    if (actual === expected) { passed++; console.log(`  PASS  ${name}`); }
    else {
        failed++;
        console.log(`  FAIL  ${name}\n        期望: ${JSON.stringify(expected)}\n        实际: ${JSON.stringify(actual)}`);
    }
}
function section(t) { console.log(`\n=== ${t} ===`); }

/* ------------------------------------------------------------------ */
section('表头检测');

const withHeader = [
    ['姓名', '身份证号', '手机号'],
    ['张三', '11010519491231002X', '13800138000'],
    ['李四', '440301199003077616', '13900139000']
];
assert('第1行即表头', Lookup.detectHeaderRow(withHeader), 0);

// 标题行 + 字段名行
const withTitle = [
    ['客户资料表', '', ''],
    ['姓名', '身份证号', '手机号'],
    ['张三', '11010519491231002X', '13800138000']
];
assert('第2行是表头', Lookup.detectHeaderRow(withTitle), 1);

// 无表头（全是数据，且各行内容互不相同）→ 不应误判为表头
const noHeader = [
    ['张三', '11010519491231002X', '13800138000'],
    ['李四', '440301199003077616', '13900139000'],
    ['王五', '310101198001011234', '13700137000']
];
assert('无表头返回-1', Lookup.detectHeaderRow(noHeader), -1);

// 无表头且数据行大量重复（典型的导出数据表）
const noHeaderRepeated = [
    ['张三', '11010519491231002X', '13800138000'],
    ['李四', '11010519491231002X', '13800138000'],
    ['王五', '11010519491231002X', '13800138000']
];
assert('无表头且行重复返回-1', Lookup.detectHeaderRow(noHeaderRepeated), -1);

// 无表头，但后面某行出现数字 —— 首行仍不能被当成表头
const noHeaderWithNumber = [
    ['张三', '北京'],
    ['李四', '上海'],
    ['王五', 5]
];
assert('无表头且下方有数字返回-1', Lookup.detectHeaderRow(noHeaderWithNumber), -1);

// 长中文表头不应被长度规则误判为数据行
const longHeader = [
    ['姓名', '被监护人身份证号码（必填）'],
    ['张三', '11010519491231002X'],
    ['李四', '440301199003077616']
];
assert('长中文表头能识别', Lookup.detectHeaderRow(longHeader), 0);

// 纯文本表（无任何数字列）无法区分表头与首行数据 → 不猜
const pureText = [
    ['姓名', '城市', '备注'],
    ['张三', '北京', 'aaa'],
    ['李四', '上海', 'bbb']
];
assert('纯文本表返回-1（不猜）', Lookup.detectHeaderRow(pureText), -1);

assert('单行返回-1', Lookup.detectHeaderRow([['姓名', '手机号']]), -1);
assert('空数组', Lookup.detectHeaderRow([]), -1);
assert('null', Lookup.detectHeaderRow(null), -1);

/* ------------------------------------------------------------------ */
section('列名生成');

const labels = Lookup.buildColumnLabels(['姓名', '身份证号', '手机号'], 3, ['A', 'B', 'C']);
assert('列名数量', labels.length, 3);
assert('第1列标签', labels[0].label, '姓名');
assert('第1列值', labels[0].value, 'A');
assert('第3列标签', labels[2].label, '手机号');

const dup = Lookup.buildColumnLabels(['姓名', '姓名', '手机号'], 3, ['A', 'B', 'C']);
assert('重名消歧', dup[1].label, '姓名 (B列)');
// 重名的所有列都要消歧，否则用户无法区分
assert('重名的另一列也消歧', dup[0].label, '姓名 (A列)');
assert('不重名的保持原样', dup[2].label, '手机号');

const noHead = Lookup.buildColumnLabels(null, 3, ['A', 'B', 'C']);
assert('无表头用列号', noHead[0].label, 'A');
assert('无表头第2列', noHead[1].label, 'B');

/* ------------------------------------------------------------------ */
section('匹配列推荐');

const data = [
    ['张三', '11010519491231002X', '13800138000'],
    ['李四', '440301199003077616', '13900139000']
];
const hit = Lookup.findMatchColumns(data, '11010519491231002X', 200);
assert('命中1列', hit.hits.length, 1);
assert('命中列索引', hit.hits[0], 1);

// 同一个值出现在两个不同的列上 → 命中多列，需用户手动消歧
const multi = Lookup.findMatchColumns([
    ['11010519491231002X', '13800138000'],
    ['李四', '11010519491231002X']
], '11010519491231002X', 200);
assert('命中多列', multi.hits.length, 2);
assert('命中多列的索引', multi.hits.join(','), '0,1');

// 同一列内重复出现只算一次命中
const sameColTwice = Lookup.findMatchColumns([
    ['11010519491231002X', '13800138000'],
    ['11010519491231002X', '13900139000']
], '11010519491231002X', 200);
assert('同列重复只算1列', sameColTwice.hits.length, 1);

const miss = Lookup.findMatchColumns(data, '不存在的值', 200);
assert('未命中', miss.hits.length, 0);

assert('空条件', Lookup.findMatchColumns(data, '', 200).hits.length, 0);
assert('空数据', Lookup.findMatchColumns([], 'x', 200).hits.length, 0);

/* ------------------------------------------------------------------ */
section('查找公式生成');

const opt = {
    areaRef: "'[源.xlsx]Sheet1'!$A$2:$E$500",
    matchRef: "'[源.xlsx]Sheet1'!$B$2:$B$500",
    returnIndex: 3,
    condRef: '$A2',
    sameColumn: false,
    rowOffset: 0,
    condColumnRef: '$A:$A'
};
const f1 = Lookup.buildLookupFormula(opt);
assert('含IFERROR', f1.indexOf('=IFERROR(') === 0, true);
assert('含INDEX', f1.indexOf('INDEX(') > -1, true);
assert('含MATCH', f1.indexOf('MATCH(') > -1, true);
assert('返回列序号', f1.indexOf(',3)') > -1, true);
assert('未匹配标记', f1.indexOf('"未匹配"') > -1, true);
assert('条件引用', f1.indexOf('$A2') > -1, true);
assert('精确匹配0', f1.indexOf(',0)') > -1, true);

const f2 = Lookup.buildLookupFormula({
    areaRef: "'S'!$A$2:$E$500",
    matchRef: "'S'!$B$2:$B$500",
    returnIndex: 2,
    condRef: '$C5',
    sameColumn: true,
    rowOffset: -3,
    condColumnRef: '$C:$C'
});
assert('同列用INDEX间接取值', f2.indexOf('INDEX($C:$C,ROW()') > -1, true);
assert('同列不含直接引用', f2.indexOf('MATCH($C5') === -1, true);
assert('偏移为负写入ROW()-3', f2.indexOf('ROW()-3') > -1, true);

const f3 = Lookup.buildLookupFormula({
    areaRef: "'S'!$A$2:$E$500",
    matchRef: "'S'!$B$2:$B$500",
    returnIndex: 1,
    condRef: '$A2',
    sameColumn: true,
    rowOffset: 0,
    condColumnRef: '$A:$A'
});
assert('偏移0时不写加减号', f3.indexOf('ROW()+0') === -1 && f3.indexOf('ROW()-0') === -1, true);

/* ------------------------------------------------------------------ */
section('外部引用');

assert('外部引用格式', Lookup.buildExternalRef('源.xlsx', 'Sheet1'), "'[源.xlsx]Sheet1'!");
assert('表名含单引号转义', Lookup.buildExternalRef('a.xlsx', "She'et"), "'[a.xlsx]She''et'!");
assert('空工作簿返回null', Lookup.buildExternalRef('', 'Sheet1'), null);
assert('空表名返回null', Lookup.buildExternalRef('a.xlsx', ''), null);

/* ------------------------------------------------------------------ */
section('静态查表');

const mapResult = Lookup.buildLookupMap(data, 1, 2);
assert('Map键数', Object.keys(mapResult.map).length, 2);
assert('总数', mapResult.total, 2);
assert('重复数0', mapResult.duplicates, 0);

const lookup = Lookup.lookupValues(mapResult, ['11010519491231002X', '不存在', '']);
assert('命中值', lookup.values[0], '13800138000');
assert('未命中标记', lookup.values[1], '未匹配');
assert('空值未命中', lookup.values[2], '未匹配');
assert('未命中计数', lookup.misses, 2);

const dupData = [
    ['A', 'val1'],
    ['A', 'val2']
];
const dupMap = Lookup.buildLookupMap(dupData, 0, 1);
assert('重复键计数', dupMap.duplicates, 1);
assert('重复键取首个', dupMap.map['A'], 'val1');

/* ------------------------------------------------------------------ */
section('覆盖预检');

const occ = Lookup.scanOccupied([
    ['已有内容', '', 'x'],
    ['', '  ', 'y']
]);
assert('占用格数', occ.length, 3);
assert('第1个位置', occ[0].row + ',' + occ[0].col, '0,0');
assert('第2个位置', occ[1].row + ',' + occ[1].col, '0,2');
assert('第3个位置', occ[2].row + ',' + occ[2].col, '1,2');
assert('空白字符串不算占用', occ.filter(o => o.row === 1 && o.col === 1).length, 0);

assert('空输入', Lookup.scanOccupied(null).length, 0);

/* ------------------------------------------------------------------ */
console.log(`\n${'='.repeat(46)}`);
console.log(`通过 ${passed} 项，失败 ${failed} 项`);
console.log(`${'='.repeat(46)}`);
process.exit(failed === 0 ? 0 : 1);
