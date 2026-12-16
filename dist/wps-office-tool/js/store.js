/**
 * 配置持久化模块
 *
 * PluginStorage 官方明确不持久化（关闭插件即失效），
 * 因此配置写入用户目录下的 JSON 文件。
 */

(function (global) {
    'use strict';

    /**
     * 配置目录。
     *
     * 弹窗页面（ShowDialog 打开的独立文档）不一定有 Env 对象，
     * 因此不能只依赖 Env.UserName——那会让入口页与弹窗页写到不同目录。
     * 这里按优先级探测用户目录，保证各处口径一致。
     */
    function resolveUserName() {
        if (global.Env && global.Env.UserName) { return global.Env.UserName; }
        try {
            var fs = global.wps && global.wps.FileSystem;
            if (fs && fs.GetPath) {
                var local = fs.GetPath('LOCALAPPDATA');
                // LOCALAPPDATA = C:\Users\<用户名>\AppData\Local
                var m = /^(.*\\Users\\[^\\]+)\\/.exec(local);
                if (m) { return m[1].split('\\').pop(); }
            }
        } catch (e) { /* 忽略 */ }
        return '';
    }

    var USER_NAME = resolveUserName();
    var CONFIG_DIR = 'C:\\Users\\' + USER_NAME + '\\.wps-office-tool';
    var CONFIG_FILE = CONFIG_DIR + '\\config.json';

    var DEFAULTS = {
        lookup: {
            workbook: '',
            sheet: '',
            area: '',
            matchColumn: '',
            returnColumn: '',
            mode: 'formula',
            birthdayFormat: 'yyyy-mm-dd',
            skipStrategy: 'inline'
        }
    };

    function getFs() {
        try {
            return global.wps && global.wps.FileSystem ? global.wps.FileSystem : null;
        } catch (e) {
            return null;
        }
    }

    function deepMerge(base, override) {
        var result = {};
        var key;
        for (key in base) {
            if (Object.prototype.hasOwnProperty.call(base, key)) {
                if (base[key] && typeof base[key] === 'object' && !Array.isArray(base[key])) {
                    result[key] = deepMerge(base[key], (override && override[key]) || {});
                } else {
                    result[key] = (override && override[key] !== undefined)
                        ? override[key]
                        : base[key];
                }
            }
        }
        // 保留 override 中存在但 base 中没有的键
        if (override) {
            for (key in override) {
                if (Object.prototype.hasOwnProperty.call(override, key) &&
                    !Object.prototype.hasOwnProperty.call(result, key)) {
                    result[key] = override[key];
                }
            }
        }
        return result;
    }

    function read() {
        var fs = getFs();
        if (!fs) { return deepMerge(DEFAULTS, {}); }
        try {
            var text = fs.ReadFile(CONFIG_FILE);
            if (!text) { return deepMerge(DEFAULTS, {}); }
            return deepMerge(DEFAULTS, JSON.parse(text));
        } catch (e) {
            global.Logger.warn('读取配置失败，使用默认值:', e && e.message);
            return deepMerge(DEFAULTS, {});
        }
    }

    function write(config) {
        var fs = getFs();
        if (!fs) {
            global.Logger.warn('文件系统不可用，配置未能保存');
            return false;
        }
        try {
            if (fs.CreateFolder) { fs.CreateFolder(CONFIG_DIR); }
            fs.WriteFile(CONFIG_FILE, JSON.stringify(config, null, 2), true);
            return true;
        } catch (e) {
            global.Logger.error('写入配置失败:', e && e.message);
            return false;
        }
    }

    /** 读取某个分节的配置 */
    function getSection(name) {
        var cfg = read();
        return cfg[name] || {};
    }

    /** 保存某个分节的配置（与默认配置合并后整体写回） */
    function setSection(name, data) {
        var cfg = read();
        cfg[name] = deepMerge(cfg[name] || {}, data);
        return write(cfg);
    }

    /** 恢复默认 */
    function reset() {
        return write(deepMerge(DEFAULTS, {}));
    }

    global.Store = {
        CONFIG_DIR: CONFIG_DIR,
        CONFIG_FILE: CONFIG_FILE,
        DEFAULTS: DEFAULTS,
        read: read,
        write: write,
        getSection: getSection,
        setSection: setSection,
        reset: reset
    };
})(typeof window !== 'undefined' ? window : this);
