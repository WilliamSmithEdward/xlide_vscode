(() => {
    const vscode = acquireVsCodeApi();
    const store = xlideWebview.createStateStore(vscode);
    const i18nMessages = window.__xlideI18n && typeof window.__xlideI18n === 'object' ? window.__xlideI18n : {};
    function t(key, vars) {
        let template = Object.prototype.hasOwnProperty.call(i18nMessages, key) ? i18nMessages[key] : key;
        if (typeof template !== 'string') {
            template = String(key);
        }
        if (!vars || typeof vars !== 'object') {
            return template;
        }
        return template.replace(/\{([A-Za-z0-9_]+)\}/g, (match, name) =>
            Object.prototype.hasOwnProperty.call(vars, name) ? String(vars[name]) : match,
        );
    }
    const el = (id) => document.getElementById(id);
    const projects = new Map(),
        groups = new Map(),
        rows = new Map(),
        previewedRows = new Set();
    let worker,
        url,
        activeMatchId,
        count = 0,
        selectedCount = 0,
        complete = false,
        busy = false,
        incomplete = false;
    const savedState = store.get();
    let pendingRestore = Object.keys(savedState).length > 0 ? savedState : null;
    let pendingPreviewScrollRestore = null;
    let currentPreviewState = { active: false, all: false, ids: [] };
    const send = (data) => vscode.postMessage(data);

    if (savedState && typeof savedState === 'object') {
        if (typeof savedState.pattern === 'string') {
            el('pattern').value = savedState.pattern;
        }
        if (typeof savedState.replacement === 'string') {
            el('replacement').value = savedState.replacement;
        }
        if (typeof savedState.scope === 'string') {
            el('scope').value = savedState.scope;
        }
        if (typeof savedState.matchCase === 'boolean') {
            el('matchCase').checked = savedState.matchCase;
        }
        if (typeof savedState.wholeWord === 'boolean') {
            el('wholeWord').checked = savedState.wholeWord;
        }
        if (typeof savedState.regex === 'boolean') {
            el('regex').checked = savedState.regex;
        }
    }

    function collectCollapsedKeys() {
        const collapsed = [];
        for (const [projectPath, entry] of projects) {
            if (!entry.details.open) {
                collapsed.push(JSON.stringify(['project', projectPath]));
            }
        }
        for (const [key, entry] of groups) {
            if (!entry.details.open) {
                collapsed.push(key);
            }
        }
        return collapsed;
    }

    function persistSearchState() {
        const resultsScrollTop = el('results').scrollTop || 0;
        const windowScrollY = window.scrollY || 0;
        store.patch({
            pattern: el('pattern').value,
            replacement: el('replacement').value,
            scope: el('scope').value,
            matchCase: el('matchCase').checked,
            wholeWord: el('wholeWord').checked,
            regex: el('regex').checked,
            hasDraftInputs: true,
            checkedIds: [...rows].filter(([, row]) => row.check.checked).map(([id]) => id),
            collapsedKeys: collectCollapsedKeys(),
            scrollTop: resultsScrollTop || windowScrollY,
            resultsScrollTop,
            windowScrollY,
            previewState: {
                active: Boolean(currentPreviewState.active),
                all: Boolean(currentPreviewState.all),
                ids: Array.isArray(currentPreviewState.ids) ? [...currentPreviewState.ids] : [],
            },
        });
    }

    function applySavedScroll(state) {
        if (!state || typeof state !== 'object') {
            return;
        }
        const fallback = typeof state.scrollTop === 'number' ? state.scrollTop : 0;
        const resultsTarget = typeof state.resultsScrollTop === 'number' ? state.resultsScrollTop : fallback;
        const windowTarget = typeof state.windowScrollY === 'number' ? state.windowScrollY : fallback;
        xlideWebview.restoreScroll([
            { el: el('results'), top: resultsTarget },
            { el: window, top: windowTarget },
        ]);
    }

    function resetWorker() {
        if (worker) {
            worker.terminate();
            worker = undefined;
        }
        if (url) {
            URL.revokeObjectURL(url);
            url = undefined;
        }
    }
    function clearPreview(resetPreviewState = true) {
        for (const row of previewedRows) {
            row.after.remove();
            row.snippet.hidden = false;
        }
        previewedRows.clear();
        el('apply').hidden = true;
        if (resetPreviewState) {
            currentPreviewState = { active: false, all: false, ids: [] };
        }
    }
    function controls() {
        el('search').disabled = busy;
        el('stop').disabled = !busy;
        el('selectAll').disabled = busy || !complete || count === 0 || selectedCount === count;
        el('clearSelection').disabled = busy || !complete || selectedCount === 0;
        el('selected').disabled = busy || !complete || selectedCount === 0;
        el('selected').textContent =
            selectedCount > 0 ? t('previewSelectedCount', { count: selectedCount }) : t('previewSelected');
        el('all').disabled = busy || !complete || !count || incomplete;
    }
    function clearResults() {
        el('results').replaceChildren();
        projects.clear();
        groups.clear();
        rows.clear();
        previewedRows.clear();
        count = 0;
        selectedCount = 0;
        complete = false;
        clearPreview();
        controls();
    }
    function invalidate() {
        pendingRestore = null;
        pendingPreviewScrollRestore = null;
        persistSearchState();
        if (!busy && count === 0 && !complete) {
            return;
        }
        send({ type: 'invalidate' });
        busy = false;
        clearResults();
        el('status').textContent = t('searchAgainStatus');
        persistSearchState();
    }
    function preview(ids, all = false) {
        const normalizedIds = Array.isArray(ids) ? [...ids] : [];
        clearPreview(false);
        currentPreviewState = { active: true, all: Boolean(all), ids: normalizedIds };
        busy = true;
        controls();
        persistSearchState();
        send({ type: 'preview', ids: normalizedIds, all: Boolean(all), replacement: el('replacement').value });
    }
    el('search').onclick = () => {
        pendingRestore = null;
        pendingPreviewScrollRestore = null;
        clearResults();
        el('errors').textContent = '';
        busy = true;
        controls();
        persistSearchState();
        send({
            type: 'search',
            pattern: el('pattern').value,
            scope: el('scope').value,
            matchCase: el('matchCase').checked,
            wholeWord: el('wholeWord').checked,
            regex: el('regex').checked,
        });
    };
    el('pattern').onkeydown = (event) => {
        if (event.key === 'Enter') {
            el('search').click();
        }
    };
    el('replacement').onkeydown = (event) => {
        if (event.key === 'Enter' && !busy && complete && count > 0) {
            const checked = [...rows].filter(([, row]) => row.check.checked).map(([id]) => id);
            if (checked.length > 0) {
                preview(checked);
            } else if (!incomplete) {
                preview([], true);
            }
        }
    };
    window.addEventListener('keydown', (event) => {
        if (event.key === 'Escape') {
            if (busy) {
                send({ type: 'stop' });
            } else if (!el('apply').hidden) {
                clearPreview();
                send({ type: 'replacementChanged' });
                persistSearchState();
            }
        }
    });
    for (const id of ['pattern', 'scope', 'matchCase', 'wholeWord', 'regex']) {
        el(id).addEventListener('input', invalidate);
    }
    for (const id of ['scope', 'matchCase', 'wholeWord', 'regex']) {
        el(id).addEventListener('change', invalidate);
    }
    el('replacement').oninput = () => {
        clearPreview();
        send({ type: 'replacementChanged' });
        persistSearchState();
    };
    el('stop').onclick = () => {
        send({ type: 'stop' });
    };
    el('selectAll').onclick = () => {
        if (busy || !complete || count === 0) {
            return;
        }
        for (const row of rows.values()) {
            row.check.checked = true;
        }
        selectedCount = rows.size;
        clearPreview();
        send({ type: 'replacementChanged' });
        controls();
        persistSearchState();
    };
    el('clearSelection').onclick = () => {
        if (busy || !complete || selectedCount === 0) {
            return;
        }
        for (const row of rows.values()) {
            row.check.checked = false;
        }
        selectedCount = 0;
        clearPreview();
        send({ type: 'replacementChanged' });
        controls();
        persistSearchState();
    };
    el('selected').onclick = () => preview([...rows].filter(([, row]) => row.check.checked).map(([id]) => id));
    el('all').onclick = () => preview([], true);
    el('apply').onclick = () => {
        busy = true;
        controls();
        el('apply').hidden = true;
        send({ type: 'apply' });
    };
    el('results').addEventListener('change', (event) => {
        const target = event.target;
        if (!(target instanceof HTMLInputElement) || target.type !== 'checkbox') {
            return;
        }
        selectedCount += target.checked ? 1 : -1;
        if (selectedCount < 0) {
            selectedCount = 0;
        }
        clearPreview();
        send({ type: 'replacementChanged' });
        controls();
        persistSearchState();
    });
    el('results').addEventListener(
        'toggle',
        (event) => {
            if (event.target instanceof HTMLDetailsElement && !pendingRestore) {
                persistSearchState();
            }
        },
        true,
    );
    const onResultsScroll = () => {
        if (!pendingRestore) {
            persistSearchState();
        }
    };
    el('results').addEventListener('scroll', onResultsScroll, { passive: true });
    window.addEventListener('scroll', onResultsScroll, { passive: true });
    el('results').addEventListener('click', (event) => {
        const button = event.target instanceof Element ? event.target.closest('button[data-action]') : null;
        if (!button) {
            return;
        }
        const id = Number(button.getAttribute('data-match-id'));
        if (!Number.isFinite(id)) {
            return;
        }
        const action = button.getAttribute('data-action');
        if (action === 'open') {
            if (!busy) {
                send({ type: 'open', id });
            }
        } else if (action === 'preview-one') {
            if (!busy && complete) {
                preview([id]);
            }
        }
    });
    window.addEventListener('message', (event) => {
        if (event.origin !== window.origin) {
            return;
        }
        const { data } = event;
        if (!data || typeof data.type !== 'string') {
            return;
        }
        if (data.type === 'resetWorker') {
            resetWorker();
        }
        if (data.type === 'match') {
            if (!worker) {
                url = URL.createObjectURL(new Blob([searchWorkerSource], { type: 'application/javascript' }));
                worker = new Worker(url);
                worker.onmessage = ({ data }) => send({ type: 'matched', ...data });
                worker.onerror = () => {
                    send({ type: 'matched', id: activeMatchId, error: t('workerFailed') });
                    resetWorker();
                };
            }
            activeMatchId = data.id;
            worker.postMessage(data);
        }
        if (data.type === 'scope') {
            const project = el('scope').querySelector('[value=project]');
            const module = el('scope').querySelector('[value=module]');
            project.disabled = !data.projectAvailable;
            module.disabled = !data.moduleAvailable;
            project.textContent = data.projectAvailable
                ? t('scopeProjectNamed', { name: data.project.split(/[\\/]/).pop() })
                : t('scopeProject');
            project.title = data.project;
            module.textContent = data.moduleAvailable ? t('scopeModuleNamed', { name: data.module }) : t('scopeModule');
            const savedScope =
                savedState?.hasDraftInputs && typeof savedState.scope === 'string' ? savedState.scope : undefined;
            const savedScopeOpt = savedScope ? el('scope').querySelector(`[value="${savedScope}"]`) : null;
            el('scope').value = savedScopeOpt && !savedScopeOpt.disabled ? savedScope : data.selected;
            el('pattern').focus();
        }
        if (data.type === 'restoreQuery' && data.query) {
            if (!(savedState?.hasDraftInputs && typeof savedState.pattern === 'string')) {
                el('pattern').value = data.query.pattern || '';
            }
            if (!(savedState?.hasDraftInputs && typeof savedState.regex === 'boolean')) {
                el('regex').checked = Boolean(data.query.regex);
            }
            if (!(savedState?.hasDraftInputs && typeof savedState.matchCase === 'boolean')) {
                el('matchCase').checked = Boolean(data.query.matchCase);
            }
            if (!(savedState?.hasDraftInputs && typeof savedState.wholeWord === 'boolean')) {
                el('wholeWord').checked = Boolean(data.query.wholeWord);
            }
            if (savedState && typeof savedState.replacement === 'string') {
                el('replacement').value = savedState.replacement;
            }
        }
        if (data.type === 'busy') {
            busy = true;
            clearResults();
            el('status').textContent = t('searchingStatus');
        }
        if (data.type === 'results') {
            const fragmentsByGroup = new Map();
            for (const match of data.rows) {
                let projectEntry = projects.get(match.projectPath);
                if (!projectEntry) {
                    const project = document.createElement('details');
                    project.open = true;
                    const heading = document.createElement('summary');
                    heading.title = match.projectPath;
                    project.append(heading);
                    el('results').append(project);
                    projectEntry = { details: project, summary: heading, name: match.project, count: 0 };
                    projects.set(match.projectPath, projectEntry);
                }
                projectEntry.count++;
                projectEntry.summary.textContent = `${projectEntry.name} (${projectEntry.count})`;
                const key = JSON.stringify([match.projectPath, match.module]);
                let groupEntry = groups.get(key);
                if (!groupEntry) {
                    const details = document.createElement('details');
                    details.open = true;
                    const summary = document.createElement('summary');
                    details.append(summary);
                    projectEntry.details.append(details);
                    groupEntry = { details, summary, name: match.module, count: 0 };
                    groups.set(key, groupEntry);
                }
                groupEntry.count++;
                groupEntry.summary.textContent = `${groupEntry.name} (${groupEntry.count})`;
                const row = document.createElement('div');
                row.className = 'match';
                const check = document.createElement('input');
                check.type = 'checkbox';
                check.setAttribute('aria-label', t('selectMatchAria', { module: match.module, line: match.line }));
                const open = document.createElement('button');
                open.className = 'link';
                open.dataset.sf = 'xlide-btn ghost compact';
                open.textContent = t('lineLabel', { line: match.line });
                open.setAttribute('data-action', 'open');
                open.setAttribute('data-match-id', String(match.id));
                const one = document.createElement('button');
                one.dataset.sf = 'xlide-btn compact';
                one.textContent = t('previewOne');
                one.setAttribute('data-action', 'preview-one');
                one.setAttribute('data-match-id', String(match.id));
                const snippet = document.createElement('div');
                snippet.className = 'snippet';
                const highlight = document.createElement('mark');
                highlight.textContent = match.text.slice(match.highlightStart, match.highlightEnd);
                snippet.append(
                    document.createTextNode(match.text.slice(0, match.highlightStart)),
                    highlight,
                    document.createTextNode(match.text.slice(match.highlightEnd)),
                );
                const after = document.createElement('div');
                after.className = 'replacement';
                row.append(check, open, document.createTextNode(' '), one, snippet);
                let frag = fragmentsByGroup.get(groupEntry.details);
                if (!frag) {
                    frag = document.createDocumentFragment();
                    fragmentsByGroup.set(groupEntry.details, frag);
                }
                frag.append(row);
                rows.set(match.id, { check, after, row, snippet });
                count++;
            }
            for (const [groupEl, frag] of fragmentsByGroup) {
                groupEl.append(frag);
            }
            el('status').textContent = t('matchesFoundSearching', { count });
        }
        if (data.type === 'done') {
            busy = false;
            complete = true;
            incomplete = data.incomplete;
            el('status').textContent = incomplete
                ? t('matchesDoneIncomplete', { count: data.count })
                : t('matchesDone', { count: data.count });
            el('errors').textContent = data.errors.join('\n');
            if (pendingRestore) {
                const restore = pendingRestore;
                pendingRestore = null;
                if (Array.isArray(restore.checkedIds)) {
                    const wanted = new Set(restore.checkedIds);
                    let nextSelected = 0;
                    for (const [id, row] of rows) {
                        const isChecked = wanted.has(id);
                        row.check.checked = isChecked;
                        if (isChecked) {
                            nextSelected++;
                        }
                    }
                    selectedCount = nextSelected;
                }
                if (Array.isArray(restore.collapsedKeys) && restore.collapsedKeys.length > 0) {
                    const collapsedSet = new Set(restore.collapsedKeys);
                    for (const [projectPath, entry] of projects) {
                        if (
                            collapsedSet.has(JSON.stringify(['project', projectPath])) ||
                            collapsedSet.has(projectPath)
                        ) {
                            entry.details.open = false;
                        }
                    }
                    for (const [key, entry] of groups) {
                        if (collapsedSet.has(key)) {
                            entry.details.open = false;
                        }
                    }
                }
                applySavedScroll(restore);
                if (restore.previewState?.active && count > 0) {
                    const previewAll = Boolean(restore.previewState.all) && !incomplete;
                    const validIds = Array.isArray(restore.previewState.ids)
                        ? restore.previewState.ids.filter((id) => rows.has(id))
                        : [];
                    if (previewAll || validIds.length > 0) {
                        pendingPreviewScrollRestore = restore;
                        currentPreviewState = { active: true, all: previewAll, ids: validIds };
                        busy = true;
                        send({
                            type: 'preview',
                            ids: validIds,
                            all: previewAll,
                            replacement: el('replacement').value,
                        });
                    }
                }
            }
            persistSearchState();
        }
        if (data.type === 'preview') {
            busy = false;
            for (const change of data.rows) {
                const row = rows.get(change.id);
                if (row) {
                    row.after.replaceChildren();
                    row.snippet.hidden = true;
                    for (const [key, label, sign] of [
                        ['before', t('before'), '−'],
                        ['after', t('after'), '+'],
                    ]) {
                        const line = document.createElement('div');
                        line.className = 'diff-line';
                        line.dataset.side = key;
                        const heading = document.createElement('span');
                        heading.className = 'diff-label';
                        heading.textContent = `${sign} ${label}`;
                        const code = document.createElement('code');
                        const changed = document.createElement(key === 'before' ? 'del' : 'ins');
                        changed.textContent = change[key].text;
                        if (!change[key].text) {
                            changed.textContent = key === 'before' ? t('insertionPoint') : t('deleted');
                            changed.className = 'empty-change';
                        }
                        code.append(document.createTextNode(change.prefix), changed);
                        if (change[key].truncated) {
                            const omitted = document.createElement('span');
                            omitted.className = 'muted';
                            omitted.textContent = ' ' + t('changeTruncated');
                            code.append(omitted);
                        }
                        code.append(document.createTextNode(change.suffix));
                        line.append(heading, code);
                        row.after.append(line);
                    }
                    if (change.contextTruncated) {
                        const note = document.createElement('div');
                        note.className = 'muted';
                        note.textContent = t('contextShortened');
                        row.after.append(note);
                    }
                    row.row.append(row.after);
                    previewedRows.add(row);
                }
            }
            el('status').textContent = t('previewSummary', { count: data.count, modules: data.modules });
            el('apply').hidden = false;
            if (pendingPreviewScrollRestore) {
                const scrollState = pendingPreviewScrollRestore;
                pendingPreviewScrollRestore = null;
                applySavedScroll(scrollState);
            }
            persistSearchState();
        }
        if (data.type === 'error') {
            busy = false;
            el('errors').textContent = data.text;
            if (count === 0) {
                el('status').textContent = '';
            }
            el('apply').hidden = true;
            currentPreviewState = { active: false, all: false, ids: [] };
            pendingPreviewScrollRestore = null;
            persistSearchState();
        }
        if (data.type === 'idle') {
            busy = false;
            el('apply').hidden = !data.hasPreview;
        }
        if (data.type === 'stopped') {
            pendingRestore = null;
            pendingPreviewScrollRestore = null;
            busy = false;
            clearResults();
            el('status').textContent = t('stoppedStatus');
            persistSearchState();
        }
        if (data.type === 'applied') {
            pendingRestore = null;
            pendingPreviewScrollRestore = null;
            busy = false;
            clearResults();
            el('status').textContent = t('appliedStatus', { count: data.count });
            persistSearchState();
        }
        controls();
    });
    window.addEventListener('unload', resetWorker);
    send({ type: 'ready' });
})();
