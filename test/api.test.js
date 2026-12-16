/**
 * API 层地址解析单元测试
 * 运行：node test/api.test.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const vm = require('vm');

const sandbox = { console, setTimeout, clearTimeout };
sandbox.window = sandbox;
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'js', 'api.js'), 'utf8'), sandbox);
const Api = sandbox.Api;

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
section('列字母与列号互转');

assert('1→A', Api.colLetter(1), 'A');
assert('26→Z', Api.colLetter(26), 'Z');
assert('27→AA', Api.colLetter(27), 'AA');
assert('52→AZ', Api.colLetter(52), 'AZ');
assert('53→BA', Api.colLetter(53), 'BA');
assert('702→ZZ', Api.colLetter(702), 'ZZ');
assert('703→AAA', Api.colLetter(703), 'AAA');

assert('A→1', Api.colIndex('A'), 1);
assert('Z→26', Api.colIndex('Z'), 26);
assert('AA→27', Api.colIndex('AA'), 27);
assert('小写a→1', Api.colIndex('a'), 1);

/* ------------------------------------------------------------------ */
section('单元格地址解析');

assert('B12', JSON.stringify(Api.parseCell('B12')), JSON.stringify({ row: 12, col: 2 }));
assert('绝对地址', JSON.stringify(Api.parseCell('$B$12')), JSON.stringify({ row: 12, col: 2 }));
assert('非法返回null', Api.parseCell('XYZ'), null);

/* ------------------------------------------------------------------ */
section('区域地址解析');

let box = Api.parseAddress('A1');
assert('单格-行', box.r1, 1);
assert('单格-列', box.c1, 1);
assert('单格-非整列', box.wholeColumn, false);

box = Api.parseAddress('$A$1:$C$5');
assert('区域-左上行', box.r1, 1);
assert('区域-左上列', box.c1, 1);
assert('区域-右下行', box.r2, 5);
assert('区域-右下列', box.c2, 3);

box = Api.parseAddress('C5:A1');
assert('反序区域-归一化行', box.r1, 1);
assert('反序区域-归一化列', box.c1, 1);

box = Api.parseAddress('A:A');
assert('整列形式-识别', box.wholeColumn, true);
assert('整列形式-起始行', box.r1, 1);
assert('整列形式-结束行', box.r2, 1048576);

box = Api.parseAddress('B1:B1048576');
assert('整列展开形式-识别', box.wholeColumn, true);
assert('整列展开形式-列', box.c1, 2);

box = Api.parseAddress('B2:B500');
assert('普通区域-不识别为整列', box.wholeColumn, false);
assert('普通区域-结束行', box.r2, 500);

assert('非法地址null', Api.parseAddress('foo'), null);
assert('空地址null', Api.parseAddress(''), null);
assert('null地址null', Api.parseAddress(null), null);

/* ------------------------------------------------------------------ */
section('坐标转地址');

assert('单格', Api.buildAddress(1, 1, 1, 1), 'A1:A1');
assert('区域', Api.buildAddress(1, 1, 5, 3), 'A1:C5');
assert('跨列', Api.buildAddress(2, 2, 10, 4), 'B2:D10');

/* ------------------------------------------------------------------ */
section('二维数组归一');

assert('标量', JSON.stringify(Api.toMatrix('abc')), JSON.stringify([['abc']]));
assert('null', JSON.stringify(Api.toMatrix(null)), JSON.stringify([['']]));
assert('undefined', JSON.stringify(Api.toMatrix(undefined)), JSON.stringify([['']]));
assert('二维数组原样', JSON.stringify(Api.toMatrix([['a', 'b'], ['c', 'd']])),
    JSON.stringify([['a', 'b'], ['c', 'd']]));
assert('一维数组按单行处理', JSON.stringify(Api.toMatrix(['a', 'b'])), JSON.stringify([['a', 'b']]));
assert('空数组', JSON.stringify(Api.toMatrix([])), JSON.stringify([['']]));

/* ------------------------------------------------------------------ */
console.log(`\n${'='.repeat(46)}`);
console.log(`通过 ${passed} 项，失败 ${failed} 项`);
console.log(`${'='.repeat(46)}`);
process.exit(failed === 0 ? 0 : 1);
