/**
 * 日志模块
 *
 * 个人版 WPS 的弹窗 / 任务窗格网页目前无法开启浏览器调试器，
 * 因此统一把日志写入本地文件，便于排查问题。
 */

(function (global) {
    'use strict';

    /**
     * 日志与配置目录保持同一口径（见 js/store.js 的 resolveUserName）。
     * 弹窗页面不一定有 Env 对象，需按优先级探测。
     */
    function resolveUserName() {
        if (global.Env && global.Env.UserName) { return global.Env.UserName; }
        try {
            var fs = global.wps && global.wps.FileSystem;
            if (fs && fs.GetPath) {
                var local = fs.GetPath('LOCALAPPDATA');
                var m = /^(.*\\Users\\[^\\]+)\\/.exec(local);
                if (m) { return m[1].split('\\').pop(); }
            }
        } catch (e) { /* 忽略 */ }
        return '';
    }

    var LOG_DIR = 'C:\\Users\\' + resolveUserName() + '\\.wps-office-tool';
    var LOG_FILE = LOG_DIR + '\\addin.log';
    var MAX_LINES = 500;

    function pad(n) {
        return n < 10 ? '0' + n : '' + n;
    }

    function stamp() {
        var d = new Date();
        return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) +
            ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
    }

    function writeToConsole(level, args) {
        var fn = console[level] || console.log;
        try {
            // args 是 arguments 对象，Array.prototype.concat 不会把它展开，
            // 直接 concat 会让 F12 控制台显示成 "Arguments(2)" 而不是消息文本。
            // 必须先转成真数组再展开。
            var parts = Array.prototype.slice.call(args);
            fn.apply(console, ['[' + stamp() + ']'].concat(parts));
        } catch (e) {
            /* 忽略 */
        }
    }

    /**
     * 写日志。若文件系统不可用则退化为仅输出到控制台。
     */
    function log(level, args) {
        writeToConsole(level, args);

        try {
            var fs = global.wps && global.wps.FileSystem;
            if (!fs) { return; }

            ensureDir(fs, LOG_FILE);

            var text = '[' + stamp() + '] [' + level.toUpperCase() + '] ' +
                Array.prototype.map.call(args, function (a) {
                    if (typeof a === 'string') { return a; }
                    try { return JSON.stringify(a); } catch (e) { return String(a); }
                }).join(' ') + '\r\n';

            fs.WriteFile(LOG_FILE, text, true);
        } catch (e) {
            /* 文件系统不可用时忽略 */
        }
    }

    function ensureDir(fs, filePath) {
        try {
            var idx = filePath.lastIndexOf('\\');
            if (idx > 0) {
                fs.CreateFolder(filePath.substring(0, idx));
            }
        } catch (e) {
            /* 已存在则忽略 */
        }
    }

    global.Logger = {
        info: function () { log('info', arguments); },
        warn: function () { log('warn', arguments); },
        error: function () { log('error', arguments); },
        LOG_FILE: LOG_FILE
    };
})(typeof window !== 'undefined' ? window : this);
