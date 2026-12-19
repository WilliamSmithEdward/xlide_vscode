(() => {
    const vscode = acquireVsCodeApi();
    const el = id => document.getElementById(id);
    const projects = new Map(), groups = new Map(), rows = new Map(), previewedRows = new Set();
    let worker, url, activeMatchId, count = 0, selectedCount = 0, complete = false, busy = false, incomplete = false;
    const send = data => vscode.postMessage(data);
    function resetWorker() {
        if (worker) { worker.terminate(); worker = undefined; }
        if (url) { URL.revokeObjectURL(url); url = undefined; }
    }
    function clearPreview() {
        for (const row of previewedRows) { row.after.remove(); row.snippet.hidden = false; }
        previewedRows.clear();
        el('apply').hidden = true;
    }
    function controls() {
        el('search').disabled = busy;
        el('stop').disabled = !busy;
        el('selectAll').disabled = busy || !complete || count === 0 || selectedCount === count;
        el('clearSelection').disabled = busy || !complete || selectedCount === 0;
        el('selected').disabled = busy || !complete || selectedCount === 0;
        const previewSelectedLabel = 'Preview selected';
        el('selected').textContent = selectedCount > 0 ? `${previewSelectedLabel} (${selectedCount})` : previewSelectedLabel;
        el('all').disabled = busy || !complete || !count || incomplete;
    }
    function clearResults() {
        el('results').replaceChildren(); projects.clear(); groups.clear(); rows.clear(); previewedRows.clear();
        count = 0; selectedCount = 0; complete = false; clearPreview(); controls();
    }
    function invalidate() {
        if (!busy && count === 0 && !complete) { return; }
        send({ type: 'invalidate' }); busy = false; clearResults();
        el('status').textContent = 'Search again to update results.';
    }
    function preview(ids, all = false) {
        clearPreview(); busy = true; controls();
        send({ type: 'preview', ids, all, replacement: el('replacement').value });
    }
    el('search').onclick = () => {
        clearResults(); el('errors').textContent = ''; busy = true; controls();
        send({ type: 'search', pattern: el('pattern').value, scope: el('scope').value,
            matchCase: el('matchCase').checked, wholeWord: el('wholeWord').checked, regex: el('regex').checked });
    };
    el('pattern').onkeydown = event => { if (event.key === 'Enter') { el('search').click(); } };
    el('replacement').onkeydown = event => {
        if (event.key === 'Enter' && !busy && complete && count > 0) {
            const checked = [...rows].filter(([, row]) => row.check.checked).map(([id]) => id);
            if (checked.length > 0) { preview(checked); }
            else if (!incomplete) { preview([], true); }
        }
    };
    window.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
            if (busy) { send({ type: 'stop' }); }
            else if (!el('apply').hidden) { clearPreview(); send({ type: 'replacementChanged' }); }
        }
    });
    for (const id of ['pattern', 'scope', 'matchCase', 'wholeWord', 'regex']) { el(id).addEventListener('input', invalidate); }
    el('replacement').oninput = () => { clearPreview(); send({ type: 'replacementChanged' }); };
    el('stop').onclick = () => { send({ type: 'stop' }); };
    el('selectAll').onclick = () => {
        if (busy || !complete || count === 0) { return; }
        for (const row of rows.values()) { row.check.checked = true; }
        selectedCount = rows.size;
        clearPreview(); send({ type: 'replacementChanged' }); controls();
    };
    el('clearSelection').onclick = () => {
        if (busy || !complete || selectedCount === 0) { return; }
        for (const row of rows.values()) { row.check.checked = false; }
        selectedCount = 0;
        clearPreview(); send({ type: 'replacementChanged' }); controls();
    };
    el('selected').onclick = () => preview([...rows].filter(([, row]) => row.check.checked).map(([id]) => id));
    el('all').onclick = () => preview([], true);
    el('apply').onclick = () => { busy = true; controls(); el('apply').hidden = true; send({ type: 'apply' }); };
    el('results').addEventListener('change', event => {
        const target = event.target;
        if (!(target instanceof HTMLInputElement) || target.type !== 'checkbox') { return; }
        selectedCount += target.checked ? 1 : -1;
        if (selectedCount < 0) { selectedCount = 0; }
        clearPreview(); send({ type: 'replacementChanged' }); controls();
    });
    el('results').addEventListener('click', event => {
        const button = event.target instanceof Element ? event.target.closest('button[data-action]') : null;
        if (!button) { return; }
        const id = Number(button.getAttribute('data-match-id'));
        if (!Number.isFinite(id)) { return; }
        const action = button.getAttribute('data-action');
        if (action === 'open') {
            if (!busy) { send({ type: 'open', id }); }
        } else if (action === 'preview-one') {
            if (!busy && complete) { preview([id]); }
        }
    });
    window.addEventListener('message', event => {
        if (event.origin !== window.origin) { return; }
        const { data } = event;
        if (!data || typeof data.type !== 'string') { return; }
        if (data.type === 'resetWorker') { resetWorker(); }
        if (data.type === 'match') {
            if (!worker) {
                url = URL.createObjectURL(new Blob([searchWorkerSource], { type: 'application/javascript' }));
                worker = new Worker(url);
                worker.onmessage = ({ data }) => send({ type: 'matched', ...data });
                worker.onerror = () => { send({ type: 'matched', id: activeMatchId, error: 'Search worker failed.' }); resetWorker(); };
            }
            activeMatchId = data.id;
            worker.postMessage(data);
        }
        if (data.type === 'scope') {
            const project = el('scope').querySelector('[value=project]');
            const module = el('scope').querySelector('[value=module]');
            project.disabled = !data.projectAvailable;
            module.disabled = !data.moduleAvailable;
            project.textContent = data.projectAvailable ? `Project: ${data.project.split(/[\\/]/).pop()}` : 'Selected project';
            project.title = data.project;
            module.textContent = data.moduleAvailable ? `Module: ${data.module}` : 'Selected module';
            el('scope').value = data.selected;
            el('pattern').focus();
        }
        if (data.type === 'restoreQuery' && data.query) {
            el('pattern').value = data.query.pattern || '';
            el('regex').checked = Boolean(data.query.regex);
            el('matchCase').checked = Boolean(data.query.matchCase);
            el('wholeWord').checked = Boolean(data.query.wholeWord);
        }
        if (data.type === 'busy') { busy = true; clearResults(); el('status').textContent = 'Searching…'; }
        if (data.type === 'results') {
            const fragmentsByGroup = new Map();
            for (const match of data.rows) {
                let projectEntry = projects.get(match.projectPath);
                if (!projectEntry) {
                    const project = document.createElement('details'); project.open = true;
                    const heading = document.createElement('summary');
                    heading.title = match.projectPath;
                    project.append(heading); el('results').append(project);
                    projectEntry = { details: project, summary: heading, name: match.project, count: 0 };
                    projects.set(match.projectPath, projectEntry);
                }
                projectEntry.count++;
                projectEntry.summary.textContent = `${projectEntry.name} (${projectEntry.count})`;
                const key = JSON.stringify([match.projectPath, match.module]);
                let groupEntry = groups.get(key);
                if (!groupEntry) {
                    const details = document.createElement('details'); details.open = true;
                    const summary = document.createElement('summary');
                    details.append(summary); projectEntry.details.append(details);
                    groupEntry = { details, summary, name: match.module, count: 0 };
                    groups.set(key, groupEntry);
                }
                groupEntry.count++;
                groupEntry.summary.textContent = `${groupEntry.name} (${groupEntry.count})`;
                const row = document.createElement('div'); row.className = 'match';
                const check = document.createElement('input'); check.type = 'checkbox'; check.setAttribute('aria-label', `Select ${match.module} line ${match.line}`);
                const open = document.createElement('button'); open.className = 'link'; open.textContent = `Line ${match.line}`;
                open.setAttribute('data-action', 'open'); open.setAttribute('data-match-id', String(match.id));
                const one = document.createElement('button'); one.textContent = 'Preview replacement';
                one.setAttribute('data-action', 'preview-one'); one.setAttribute('data-match-id', String(match.id));
                const snippet = document.createElement('div'); snippet.className = 'snippet';
                const highlight = document.createElement('mark'); highlight.textContent = match.text.slice(match.highlightStart, match.highlightEnd);
                snippet.append(document.createTextNode(match.text.slice(0, match.highlightStart)), highlight,
                    document.createTextNode(match.text.slice(match.highlightEnd)));
                const after = document.createElement('div'); after.className = 'replacement';
                row.append(check, open, document.createTextNode(' '), one, snippet);
                let frag = fragmentsByGroup.get(groupEntry.details);
                if (!frag) {
                    frag = document.createDocumentFragment();
                    fragmentsByGroup.set(groupEntry.details, frag);
                }
                frag.append(row);
                rows.set(match.id, { check, after, row, snippet }); count++;
            }
            for (const [groupEl, frag] of fragmentsByGroup) {
                groupEl.append(frag);
            }
            el('status').textContent = `${count} match(es) found; searching…`;
        }
        if (data.type === 'done') {
            busy = false; complete = true; incomplete = data.incomplete;
            el('status').textContent = `${data.count} match(es).${incomplete ? ' Search incomplete; Replace All is disabled. Narrow the scope or select individual results.' : ''}`;
            el('errors').textContent = data.errors.join('\n');
        }
        if (data.type === 'preview') {
            busy = false;
            for (const change of data.rows) {
                const row = rows.get(change.id);
                if (row) {
                    row.after.replaceChildren(); row.snippet.hidden = true;
                    for (const [key, label, sign] of [['before', 'Before', '−'], ['after', 'After', '+']]) {
                        const line = document.createElement('div'); line.className = `diff-line ${key}`;
                        const heading = document.createElement('span'); heading.className = 'diff-label'; heading.textContent = `${sign} ${label}`;
                        const code = document.createElement('code');
                        const changed = document.createElement(key === 'before' ? 'del' : 'ins');
                        changed.textContent = change[key].text;
                        if (!change[key].text) {
                            changed.textContent = key === 'before' ? '(insertion point)' : '(deleted)';
                            changed.className = 'empty-change';
                        }
                        code.append(document.createTextNode(change.prefix), changed);
                        if (change[key].truncated) {
                            const omitted = document.createElement('span'); omitted.className = 'muted'; omitted.textContent = ' … [change truncated]'; code.append(omitted);
                        }
                        code.append(document.createTextNode(change.suffix));
                        line.append(heading, code); row.after.append(line);
                    }
                    if (change.contextTruncated) {
                        const note = document.createElement('div'); note.className = 'muted'; note.textContent = 'Surrounding context shortened.'; row.after.append(note);
                    }
                    row.row.append(row.after);
                    previewedRows.add(row);
                }
            }
            el('status').textContent = `Preview: ${data.count} replacement(s) in ${data.modules} module(s). Review before applying.`;
            el('apply').hidden = false;
        }
        if (data.type === 'error') {
            busy = false;
            el('errors').textContent = data.text;
            if (count === 0) { el('status').textContent = ''; }
            el('apply').hidden = true;
        }
        if (data.type === 'idle') { busy = false; el('apply').hidden = !data.hasPreview; }
        if (data.type === 'stopped') { busy = false; clearResults(); el('status').textContent = 'Search stopped. Run Search to refresh.'; }
        if (data.type === 'applied') { busy = false; clearResults(); el('status').textContent = `${data.count} replacement(s) applied to documents. Normal Save / Auto Save settings apply; use Undo to revert.`; }
        controls();
    });
    window.addEventListener('unload', resetWorker);
    send({ type: 'ready' });
})();
