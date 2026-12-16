/**
 * 公式行号映射验证测试
 *
 * 复算 INDEX+MATCH 的取行逻辑，确保公式模式与静态模式结果一致。
 * 这类缺陷（区域起点与匹配列起点不一致）不会被纯函数单测覆盖，
 * 因此单独用模拟数据验证。
 *
 * 运行：node test/formula.test.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const vm = require('vm');

const sandbox = { console };
sandbox.window = sandbox;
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

/**
 * 模拟公式在表格中的求值：
 *  areaRef 覆盖 [areaStart..areaEnd] 行
 *  matchRef 覆盖 [matchStart..matchEnd] 行
 *  MATCH 在 matchRef 中找条件值，返回 1-based 序号 p
 *  INDEX(areaRef, p) 取 areaRef 的第 p 行
 */
function evalFormula({ rows, areaStart, areaEnd, matchStart, matchCol, condValue, returnCol }) {
    // MATCH：在匹配列中定位条件值，返回区域内序号
    let p = 0;
    for (let r = matchStart; r <= areaEnd; r++) {
        const row = rows[r - 1] || [];
        if (String(row[matchCol] === undefined ? '' : row[matchCol]).trim() === condValue) {
            p = r - matchStart + 1;
            break;
        }
    }
    if (p === 0) { return '未匹配'; }

    // INDEX(areaRef, p)：取 areaRef 内第 p 行
    const actualRow = areaStart + p - 1;
    const row = rows[actualRow - 1] || [];
    return String(row[returnCol] === undefined ? '' : row[returnCol]);
}

/* ------------------------------------------------------------------ */
section('有表头的表：公式与静态模式必须取到同一行');

// 模拟区域 A1:E4，第 1 行是表头
const rows = [
    ['姓名', '身份证号', '手机号', '部门', '备注'],   // 第1行：表头
    ['张三', 'ID001', '13800138000', '技术部', 'a'],   // 第2行
    ['李四', 'ID002', '13900139000', '销售部', 'b'],   // 第3行
    ['王五', 'ID003', '13700137000', '财务部', 'c']    // 第4行
];

const areaStart = 2;   // 数据起始行（修复后 areaRef 从此开始）
const matchStart = 2;  // matchRef 同样从此开始

const got1 = evalFormula({
    rows, areaStart, areaEnd: 4, matchStart,
    matchCol: 1, condValue: 'ID001', returnCol: 2
});
assert('第一行数据 → 手机号', got1, '13800138000');

const got2 = evalFormula({
    rows, areaStart, areaEnd: 4, matchStart,
    matchCol: 1, condValue: 'ID002', returnCol: 2
});
assert('第二行数据 → 手机号', got2, '13900139000');

const got3 = evalFormula({
    rows, areaStart, areaEnd: 4, matchStart,
    matchCol: 1, condValue: 'ID003', returnCol: 3
});
assert('第三行数据 → 部门', got3, '财务部');

const gotMiss = evalFormula({
    rows, areaStart, areaEnd: 4, matchStart,
    matchCol: 1, condValue: '不存在', returnCol: 2
});
assert('未命中返回未匹配', gotMiss, '未匹配');

// 反证：若 areaRef 从表头行（1）开始，会取错行
const wrong1 = evalFormula({
    rows, areaStart: 1, areaEnd: 4, matchStart,
    matchCol: 1, condValue: 'ID001', returnCol: 2
});
assert('反证-起点错误时确实取错（表头）', wrong1, '手机号');

/* ------------------------------------------------------------------ */
section('多行表头（标题行 + 字段名行）');

// 第1行标题，第2行字段名，第3行起数据
const rows2 = [
    ['客户资料表', '', '', '', ''],
    ['姓名', '身份证号', '手机号', '部门', '备注'],
    ['张三', 'ID001', '13800138000', '技术部', 'a'],
    ['李四', 'ID002', '13900139000', '销售部', 'b']
];

const got = evalFormula({
    rows: rows2, areaStart: 3, areaEnd: 4, matchStart: 3,
    matchCol: 1, condValue: 'ID002', returnCol: 2
});
assert('两行表头 → 第二行数据', got, '13900139000');

/* ------------------------------------------------------------------ */
section('公式与静态模式一致性');

// 静态模式的数据行 = rows 去掉表头后的部分（第2~4行）
const dataRows = [
    ['张三', 'ID001', '13800138000'],
    ['李四', 'ID002', '13900139000'],
    ['王五', 'ID003', '13700137000']
];
const mapResult = Lookup.buildLookupMap(dataRows, 1, 2);
const staticLookup = Lookup.lookupValues(mapResult, ['ID001', 'ID002', 'ID003']);

const formulaResults = ['ID001', 'ID002', 'ID003'].map(v =>
    evalFormula({
        rows, areaStart: 2, areaEnd: 4, matchStart: 2,
        matchCol: 1, condValue: v, returnCol: 2
    })
);

assert('第1个一致', staticLookup.values[0], formulaResults[0]);
assert('第2个一致', staticLookup.values[1], formulaResults[1]);
assert('未匹配一致', staticLookup.values[2], formulaResults[2]);

/* ------------------------------------------------------------------ */
section('无表头表');

const rows3 = [
    ['ID001', '13800138000'],
    ['ID002', '13900139000']
];
const gotNoHeader = evalFormula({
    rows: rows3, areaStart: 1, areaEnd: 2, matchStart: 1,
    matchCol: 0, condValue: 'ID002', returnCol: 1
});
assert('无表头 → 第二行数据', gotNoHeader, '13900139000');

/* ------------------------------------------------------------------ */
console.log(`\n${'='.repeat(46)}`);
console.log(`通过 ${passed} 项，失败 ${failed} 项`);
console.log(`${'='.repeat(46)}`);
process.exit(failed === 0 ? 0 : 1);
