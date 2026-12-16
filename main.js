/**
 * WPS 办公工具插件 —— 入口文件
 * 负责引入各功能模块，供 ribbon.xml 中的回调函数使用。
 */

(function () {
    'use strict';

    var MODULES = [
        'js/log.js',
        'js/store.js',
        'js/api.js',
        'js/idcard.js',
        'js/lookup.js',
        'js/ribbon.js'
    ];

    for (var i = 0; i < MODULES.length; i++) {
        document.write("<script type='text/javascript' src='" + MODULES[i] + "'></script>");
    }
})();
