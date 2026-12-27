(function () {
    function readJson(id, fallback) {
        const node = document.getElementById(id);
        if (!node || typeof node.textContent !== 'string' || !node.textContent.trim()) {
            return fallback;
        }
        try {
            return JSON.parse(node.textContent);
        } catch {
            return fallback;
        }
    }

    function createI18n(id, prefix) {
        const raw = readJson(id || 'xlide-i18n', {});
        const messages = raw && typeof raw === 'object' ? raw : {};
        const normalizedPrefix = typeof prefix === 'string' ? prefix : '';
        return function t(key, fallbackOrVars, maybeVars) {
            const hasFallback = typeof fallbackOrVars === 'string';
            const fallback = hasFallback ? fallbackOrVars : key;
            const vars = hasFallback ? maybeVars : fallbackOrVars;
            const fullKey = normalizedPrefix ? normalizedPrefix + key : key;
            let template = Object.prototype.hasOwnProperty.call(messages, fullKey)
                ? messages[fullKey]
                : Object.prototype.hasOwnProperty.call(messages, key)
                  ? messages[key]
                  : fallback;
            if (typeof template !== 'string') {
                template = String(fallback);
            }
            if (!vars || typeof vars !== 'object') {
                return template;
            }
            return template.replace(/\{([A-Za-z0-9_]+)\}/g, (match, name) =>
                Object.prototype.hasOwnProperty.call(vars, name) ? String(vars[name]) : match,
            );
        };
    }

    function createStateStore(vscode, defaults) {
        const base = defaults && typeof defaults === 'object' ? defaults : {};
        function get() {
            const saved = vscode && typeof vscode.getState === 'function' ? vscode.getState() : undefined;
            if (!saved || typeof saved !== 'object') {
                return { ...base };
            }
            return { ...base, ...saved };
        }
        function patch(next) {
            if (!vscode || typeof vscode.setState !== 'function') {
                return get();
            }
            const merged = { ...get(), ...(next && typeof next === 'object' ? next : {}) };
            vscode.setState(merged);
            return merged;
        }
        return { get, patch };
    }

    function escapeHtml(value) {
        return String(value ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function restoreScroll(entries) {
        if (!Array.isArray(entries) || entries.length === 0) {
            return;
        }
        const apply = () => {
            for (const entry of entries) {
                if (!entry || !entry.el) {
                    continue;
                }
                const { el, top, left } = entry;
                if (el === window) {
                    if (typeof left === 'number' || typeof top === 'number') {
                        window.scrollTo(
                            typeof left === 'number' ? left : window.scrollX,
                            typeof top === 'number' ? top : window.scrollY,
                        );
                    }
                    continue;
                }
                if (typeof top === 'number') {
                    el.scrollTop = top;
                }
                if (typeof left === 'number') {
                    el.scrollLeft = left;
                }
            }
        };
        apply();
        if (typeof requestAnimationFrame === 'function') {
            requestAnimationFrame(apply);
        }
    }

    function positionMenu(menu, x, y, pad) {
        if (!menu) {
            return { left: 0, top: 0, width: 0, height: 0 };
        }
        const margin = typeof pad === 'number' && Number.isFinite(pad) ? pad : 6;
        menu.style.setProperty('--menu-inline', '0px');
        menu.style.setProperty('--menu-block', '0px');
        const rect = menu.getBoundingClientRect();
        const left = Math.max(margin, Math.min(x, window.innerWidth - rect.width - margin));
        const top = Math.max(margin, Math.min(y, window.innerHeight - rect.height - margin));
        const isRtl =
            document.documentElement.dir === 'rtl' ||
            (typeof getComputedStyle === 'function' && getComputedStyle(document.documentElement).direction === 'rtl');
        const inlineStart = isRtl ? Math.max(margin, window.innerWidth - left - rect.width) : left;
        menu.style.setProperty('--menu-inline', inlineStart + 'px');
        menu.style.setProperty('--menu-block', top + 'px');
        return { left, top, width: rect.width, height: rect.height };
    }

    function bindDismiss(onDismiss, options) {
        if (typeof onDismiss !== 'function') {
            return () => {};
        }
        const opts = options && typeof options === 'object' ? options : {};
        const cleanups = [];
        if (opts.click) {
            const onClick = (ev) => onDismiss(ev);
            document.addEventListener('click', onClick);
            cleanups.push(() => document.removeEventListener('click', onClick));
        }
        if (opts.scroll) {
            const onScroll = (ev) => onDismiss(ev);
            document.addEventListener('scroll', onScroll, true);
            cleanups.push(() => document.removeEventListener('scroll', onScroll, true));
        }
        if (opts.resize) {
            const onResize = (ev) => onDismiss(ev);
            window.addEventListener('resize', onResize);
            cleanups.push(() => window.removeEventListener('resize', onResize));
        }
        if (opts.blur) {
            const onBlur = (ev) => onDismiss(ev);
            window.addEventListener('blur', onBlur);
            cleanups.push(() => window.removeEventListener('blur', onBlur));
        }
        if (opts.escape !== false) {
            const onKeyDown = (ev) => {
                if (ev.key === 'Escape') {
                    onDismiss(ev);
                }
            };
            document.addEventListener('keydown', onKeyDown);
            cleanups.push(() => document.removeEventListener('keydown', onKeyDown));
        }
        return () => {
            for (const fn of cleanups) {
                fn();
            }
        };
    }

    window.xlideWebview = {
        readJson,
        createI18n,
        createStateStore,
        escapeHtml,
        restoreScroll,
        positionMenu,
        bindDismiss,
    };
})();
