/**
 * 表头检测性能测试
 *
 * 上一版实现把"全表扫描"放在行循环内，导致 O(n²)，
 * 4000 行需 40 秒以上，弹窗会卡死。此处锁定性能上限。
 *
 * 运行：node test/perf.test.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const vm = require('vm');

const sandbox = { console };
sandbox.window = sandbox;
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

/** 构造纯文本表（最坏情况：无任何数字列，无法提前 break） */
function buildPureText(rows) {
    const out = [['姓名', '城市', '备注']];
    for (let i = 0; i < rows; i++) {
        out.push(['用户' + i, '城市' + (i % 50), '备注' + i]);
    }
    return out;
}

/** 构造含数字列的表 */
function buildWithNumbers(rows) {
    const out = [['姓名', '身份证号', '手机号']];
    for (let i = 0; i < rows; i++) {
        out.push(['用户' + i, '1101051949123' + String(1000 + i).slice(-4), '138' + String(10000000 + i)]);
    }
    return out;
}

console.log('\n=== 表头检测性能 ===');

for (const n of [500, 1000, 2000, 4000]) {
    const pure = buildPureText(n);
    const t1 = Date.now();
    Lookup.detectHeaderRow(pure);
    const d1 = Date.now() - t1;

    const withNum = buildWithNumbers(n);
    const t2 = Date.now();
    Lookup.detectHeaderRow(withNum);
    const d2 = Date.now() - t2;

    console.log(`  ${String(n).padStart(5)} 行  纯文本 ${String(d1).padStart(5)}ms  含数字 ${String(d2).padStart(5)}ms`);

    // 纯文本表 4000 行必须在 1 秒内完成（O(n) 水平）
    if (n === 4000) {
        assert('纯文本表 4000 行耗时 < 1000ms', d1 < 1000, true);
        assert('含数字表 4000 行耗时 < 1000ms', d2 < 1000, true);
    }
}

console.log('\n=== 规模增长应为线性 ===');

function measure(rows) {
    const t = Date.now();
    Lookup.detectHeaderRow(rows);
    return Date.now() - t;
}

// 取较大的最小耗时，抵消计时抖动
const small = Math.max(measure(buildPureText(1000)), 1);
const large = Math.max(measure(buildPureText(4000)), 1);
const ratio = large / small;
// 线性增长应为 4 倍左右；O(n²) 会是 16 倍
assert('4000行/1000行 耗时比 < 8（线性而非平方）', ratio < 8, true);

console.log(`\n${'='.repeat(46)}`);
console.log(`通过 ${passed} 项，失败 ${failed} 项`);
console.log(`${'='.repeat(46)}`);
process.exit(failed === 0 ? 0 : 1);
