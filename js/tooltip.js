/**
 * 纯前端提示气泡
 *
 * 给功能名（如 field-label）加 data-tip 属性即可：鼠标移入显示提示，
 * 移出隐藏。不依赖任何 WPS API。
 *
 * 用法：
 *   <div class="field-label" data-tip="说明文字">条件</div>
 *   动态修改：Tip.set(el, '新的说明文字')
 */
(function (global) {
    'use strict';

    var tipEl = null;
    var current = null;

    function ensure() {
        if (tipEl) { return tipEl; }
        try {
            tipEl = document.createElement('div');
            tipEl.id = 'uiTip';
            tipEl.style.cssText = 'position:fixed;left:0;top:0;z-index:2147483647;display:none;' +
                'max-width:320px;padding:6px 8px;border-radius:4px;background:#303133;color:#fff;' +
                'font:12px/1.5 "Microsoft YaHei UI","Microsoft YaHei",sans-serif;' +
                'box-shadow:0 2px 8px rgba(0,0,0,.25);pointer-events:none;' +
                'white-space:pre-wrap;word-break:break-word;';
            document.body.appendChild(tipEl);
        } catch (e) { tipEl = null; }
        return tipEl;
    }

    function move(x, y) {
        if (!tipEl || tipEl.style.display === 'none') { return; }
        var w = tipEl.offsetWidth, h = tipEl.offsetHeight;
        var vw = global.innerWidth || 800, vh = global.innerHeight || 600;
        var left = x + 12, top = y + 14;
        if (left + w > vw - 6) { left = Math.max(6, x - w - 10); }
        if (top + h > vh - 6) { top = Math.max(6, y - h - 10); }
        tipEl.style.left = left + 'px';
        tipEl.style.top = top + 'px';
    }

    function findTarget(node) {
        while (node && node !== document.body && node !== document) {
            if (node.getAttribute && node.getAttribute('data-tip')) { return node; }
            node = node.parentElement;
        }
        return null;
    }

    function show(el, x, y) {
        var text = el.getAttribute('data-tip');
        if (!text) { return; }
        var t = ensure();
        if (!t) { return; }
        current = el;
        t.textContent = text;
        t.style.display = 'block';
        move(x, y);
    }

    function hide() {
        if (tipEl) { tipEl.style.display = 'none'; }
        current = null;
    }

    function set(el, text) {
        if (!el) { return; }
        if (text) { el.setAttribute('data-tip', String(text)); }
        else { el.removeAttribute('data-tip'); }
        if (current === el) {
            if (text) { if (tipEl) { tipEl.textContent = String(text); } }
            else { hide(); }
        }
    }

    function init() {
        document.addEventListener('mouseover', function (e) {
            var el = findTarget(e.target);
            if (el) { show(el, e.clientX, e.clientY); }
            else if (current) { hide(); }
        });
        document.addEventListener('mousemove', function (e) {
            if (current) { move(e.clientX, e.clientY); }
        });
        document.addEventListener('mouseout', function (e) {
            if (!current) { return; }
            var to = e.relatedTarget;
            if (!to || !current.contains(to)) { hide(); }
        });
        document.addEventListener('scroll', hide, true);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init);
    } else {
        init();
    }

    global.Tip = { set: set, hide: hide };
})(typeof window !== 'undefined' ? window : this);
