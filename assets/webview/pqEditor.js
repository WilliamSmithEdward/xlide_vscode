const vscode = acquireVsCodeApi();
let I18N = xlideWebview.readJson('xlide-i18n', {});
const i18n = (k, fb) => I18N[k] || fb;
const esc = xlideWebview.escapeHtml;
let state = null;
let activeTab = 'preview';
let selectedStepIndex = -1;
let lastQueryName = null;
let searchFilter = '';
let draftFormula = '';
let dirty = false;
let fxDirty = false;
let previewLoading = false;
let previewLoadingStep = '';
let previewMaxRows = 100;
let previewRowFilter = '';
let showColumnQuality = true;
let wrapGridCells = false;
let autoRefreshPreview = true;
let sortColIdx = -1;
let sortDir = 1;
let fxExpanded = false;
const collapsedGroups = new Set();
let lastDiagnostics = [];
let hasLiveDiagnostics = false;
let diagTimer = null;
let nextConfirmId = 1;
const pendingConfirms = new Map();
let nextSaveId = 1;
const pendingSaves = new Map();

const $ = (id) => document.getElementById(id);

function setStatus(text) {
    $('statusText').textContent = text;
}

function showError(msg) {
    const banner = $('errorBanner');
    $('errorBannerText').textContent = msg;
    banner.hidden = false;
    banner.dataset.state = 'open';
    setStatus('Error: ' + msg);
}

function clearError() {
    const banner = $('errorBanner');
    delete banner.dataset.state;
    banner.hidden = true;
    $('errorBannerText').textContent = '';
}

function updateDirtyIndicator() {
    const anyDirty = dirty || fxDirty;
    const btn = $('btnSave');
    if (btn) {
        btn.textContent = anyDirty ? i18n('saveDirty', 'Save *') : i18n('save', 'Save');
        btn.classList.toggle('dirty-pulse', anyDirty);
    }
    vscode.postMessage({ type: 'dirtyChanged', dirty: anyDirty });
}

function setDirty(flag) {
    if (!flag) {
        fxDirty = false;
    }
    if (dirty === flag) {
        updateDirtyIndicator();
        return;
    }
    dirty = flag;
    updateDirtyIndicator();
}

function setFxDirty(flag) {
    if (fxDirty === flag) return;
    fxDirty = flag;
    updateDirtyIndicator();
}

function confirmDiscardIfDirty(onProceed, opts) {
    const isDirty = opts && opts.ignoreFx ? dirty : dirty || fxDirty;
    if (!isDirty) {
        onProceed();
        return;
    }
    const requestId = String(nextConfirmId++);
    pendingConfirms.set(requestId, (choice) => {
        if (choice === 'save') {
            saveCurrent(onProceed);
        } else if (choice === 'discard') {
            setDirty(false);
            onProceed();
        }
    });
    vscode.postMessage({
        type: 'confirmDiscard',
        requestId,
        queryName: state?.selectedQuery?.name || '',
    });
}

function setActiveTab(tab) {
    activeTab = tab;
    document.querySelectorAll('.tab').forEach((x) => {
        const isAct = x.getAttribute('data-tab') === tab;
        x.classList.toggle('active', isAct);
        x.setAttribute('aria-selected', isAct ? 'true' : 'false');
    });
    renderCenter();
}

function updateRibbonState() {
    const hasQuery = !!(state && state.selectedQuery);
    $('btnPreview').disabled = !hasQuery || previewLoading;
    $('btnOpenCode').disabled = !hasQuery;
    $('btnSave').disabled = !hasQuery;
    $('fxInput').disabled = !hasQuery;
    $('btnApplyFx').disabled = !hasQuery;
    document.querySelectorAll('[data-step]').forEach((btn) => {
        btn.disabled = !hasQuery;
    });
}

function scheduleDiagnostics(formula) {
    if (diagTimer) clearTimeout(diagTimer);
    diagTimer = setTimeout(() => {
        vscode.postMessage({ type: 'analyzeFormula', formula });
    }, 220);
}

function truncateSvgLabel(text, maxUnits) {
    let units = 0;
    const chars = Array.from(String(text));
    for (let i = 0; i < chars.length; i++) {
        const cp = chars[i].codePointAt(0) || 0;
        const w = cp > 0x2e7f ? 2 : 1;
        if (units + w > maxUnits) {
            let outChars = chars.slice(0, i);
            while (outChars.length > 0 && units + 1 > maxUnits) {
                const last = outChars.pop();
                units -= ((last && last.codePointAt(0)) || 0) > 0x2e7f ? 2 : 1;
            }
            return outChars.join('') + '…';
        }
        units += w;
    }
    return String(text);
}

function renderQueries() {
    const container = $('queriesList');
    if (!state) {
        container.innerHTML = '';
        return;
    }
    const { queries, groups } = state.listing;
    $('queryCount').textContent = String(queries.length);
    const term = searchFilter.trim().toLowerCase();
    const filtered = queries.filter(
        (q) => !term || q.name.toLowerCase().includes(term) || (q.description || '').toLowerCase().includes(term),
    );

    if (filtered.length === 0) {
        container.innerHTML =
            '<div class="empty-state">' +
            esc(i18n('noQueriesEmpty', 'No queries found. Click "+ Query" to create one.')) +
            '</div>';
        return;
    }

    const renderRow = (q, depth) => {
        const sel = state.selectedQuery && state.selectedQuery.name === q.name;
        const badge = q.isParameter
            ? 'param'
            : q.isFunction
              ? 'fn'
              : q.stepCount === 1
                ? i18n('oneStep', '1 step')
                : q.stepCount + ' steps';
        const tip = q.name + ' (' + badge + ')' + (q.description ? '\n' + q.description : '');
        const depthAttr = ' data-depth="' + Math.min(depth, 8) + '"';
        return (
            '<div class="q-item' +
            (depth > 0 ? ' in-group' : '') +
            '" data-sf="xlide-list-row" role="option" tabindex="0" aria-selected="' +
            (sel ? 'true' : 'false') +
            '" data-q="' +
            esc(q.name) +
            '" title="' +
            esc(tip) +
            '"' +
            depthAttr +
            '><span class="q-name">' +
            esc(q.name) +
            '</span><span class="q-meta">' +
            esc(badge) +
            '</span></div>'
        );
    };

    let html = '';
    const groupIds = new Set(groups.map((g) => g.id));
    const visitedGroups = new Set();
    const countSubtreeMembers = (gid, seen) => {
        if (seen.has(gid)) return 0;
        seen.add(gid);
        let total = filtered.filter((q) => q.groupId === gid).length;
        for (const child of groups) {
            if (child.parentId === gid && child.id !== gid) {
                total += countSubtreeMembers(child.id, seen);
            }
        }
        return total;
    };
    const renderGroup = (g, depth) => {
        if (visitedGroups.has(g.id)) return;
        visitedGroups.add(g.id);
        const members = filtered.filter((q) => q.groupId === g.id);
        const childGroups = groups.filter((c) => c.parentId === g.id && c.id !== g.id);
        const subtreeCount = countSubtreeMembers(g.id, new Set());
        if (subtreeCount === 0 && term) return;
        const isCollapsed = !term && collapsedGroups.has(g.id);
        const chevron = isCollapsed ? '▸' : '▾';
        const depthAttr = ' data-depth="' + Math.min(depth, 8) + '"';
        html +=
            '<div class="group-hdr collapsible" data-gid="' +
            esc(g.id) +
            '" data-gname="' +
            esc(g.name) +
            '" role="button" tabindex="0" aria-expanded="' +
            (isCollapsed ? 'false' : 'true') +
            '"' +
            depthAttr +
            '>' +
            '<span class="group-hdr-label"><span class="group-chevron">' +
            chevron +
            '</span><span class="group-name" title="' +
            esc(g.name) +
            '">' +
            esc(g.name) +
            '</span><span class="group-count">(' +
            subtreeCount +
            ')</span></span>' +
            '<span class="group-actions">' +
            '<button data-sf="xlide-btn compact" data-gop="rename" data-gid="' +
            esc(g.id) +
            '" data-gname="' +
            esc(g.name) +
            '" title="Rename group" aria-label="Rename group">✎</button>' +
            '<button data-sf="xlide-btn compact" data-gop="delete" data-gid="' +
            esc(g.id) +
            '" data-gname="' +
            esc(g.name) +
            '" title="Delete group" aria-label="Delete group">×</button>' +
            '</span></div>';
        if (!isCollapsed) {
            for (const child of childGroups) {
                renderGroup(child, depth + 1);
            }
            html += members.map((q) => renderRow(q, depth + 1)).join('');
        }
    };
    const topLevelGroups = groups.filter((g) => !g.parentId || g.parentId === g.id || !groupIds.has(g.parentId));
    for (const g of topLevelGroups) {
        renderGroup(g, 0);
    }
    for (const g of groups) {
        if (!visitedGroups.has(g.id)) {
            renderGroup(g, 0);
        }
    }
    const ungrouped = filtered.filter((q) => !q.groupId || !groupIds.has(q.groupId));
    if (groups.length > 0 && ungrouped.length > 0) {
        html +=
            '<div class="group-hdr"><span class="group-hdr-label"><span class="group-name">' +
            esc(i18n('otherQueriesGroup', 'Other Queries')) +
            '</span><span class="group-count">(' +
            ungrouped.length +
            ')</span></span></div>';
    }
    html += ungrouped.map((q) => renderRow(q, 0)).join('');
    container.innerHTML = html;

    container.querySelectorAll('.group-hdr.collapsible').forEach((hdr) => {
        const gid = hdr.getAttribute('data-gid');
        const gname = hdr.getAttribute('data-gname') || '';
        const toggle = () => {
            if (!gid) return;
            if (collapsedGroups.has(gid)) collapsedGroups.delete(gid);
            else collapsedGroups.add(gid);
            renderQueries();
        };
        hdr.addEventListener('click', (ev) => {
            if (ev.target.tagName === 'BUTTON') return;
            toggle();
        });
        hdr.addEventListener('keydown', (ev) => {
            if (ev.target !== hdr) return;
            if (ev.key === 'Enter' || ev.key === ' ') {
                ev.preventDefault();
                toggle();
            }
        });
        hdr.addEventListener('contextmenu', (ev) => {
            ev.preventDefault();
            showContextMenu(ev.clientX, ev.clientY, 'Group: ' + gname, [
                {
                    label: 'Rename Group...',
                    run: () => vscode.postMessage({ type: 'renameGroup', groupId: gid, currentName: gname }),
                },
                {
                    label: i18n('deleteGroupButton', 'Delete Group'),
                    run: () => vscode.postMessage({ type: 'deleteGroup', groupId: gid, groupName: gname }),
                },
            ]);
        });
    });
    container.querySelectorAll('.group-actions button').forEach((btn) => {
        btn.addEventListener('click', (ev) => {
            ev.stopPropagation();
            const op = btn.getAttribute('data-gop');
            const gid = btn.getAttribute('data-gid');
            const gname = btn.getAttribute('data-gname') || '';
            if (op === 'rename') vscode.postMessage({ type: 'renameGroup', groupId: gid, currentName: gname });
            else if (op === 'delete') vscode.postMessage({ type: 'deleteGroup', groupId: gid, groupName: gname });
        });
    });

    const rows = Array.from(container.querySelectorAll('.q-item'));
    rows.forEach((el, i) => {
        const qName = el.getAttribute('data-q');
        el.addEventListener('click', () => {
            if (state?.selectedQuery?.name === qName) return;
            confirmDiscardIfDirty(() => vscode.postMessage({ type: 'selectQuery', queryName: qName }));
        });
        el.addEventListener('dblclick', () => {
            vscode.postMessage({ type: 'openCodeView', queryName: qName });
        });
        el.addEventListener('contextmenu', (ev) => {
            ev.preventDefault();
            showContextMenu(ev.clientX, ev.clientY, 'Query: ' + qName, [
                {
                    label: i18n('openMCode', 'Open M Code (IntelliSense)'),
                    run: () =>
                        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: qName })),
                },
                { sep: true },
                {
                    label: 'Rename Query...',
                    run: () =>
                        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'renameQuery', queryName: qName })),
                },
                {
                    label: 'Duplicate Query...',
                    run: () =>
                        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'duplicateQuery', queryName: qName })),
                },
                {
                    label: 'Delete Query',
                    run: () =>
                        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'deleteQuery', queryName: qName })),
                },
            ]);
        });
        el.addEventListener('keydown', (ev) => {
            if (ev.key === 'Enter' || ev.key === ' ') {
                ev.preventDefault();
                el.click();
            } else if (ev.key === 'ArrowDown' && rows[i + 1]) {
                ev.preventDefault();
                rows[i + 1].focus();
            } else if (ev.key === 'ArrowUp' && rows[i - 1]) {
                ev.preventDefault();
                rows[i - 1].focus();
            }
        });
    });
}

function renderDiagnosticsPanel() {
    const badge = $('diagBadge');
    const list = $('diagList');
    const sash = $('sashDiag');
    if (!badge || !list) return;
    const errs = lastDiagnostics.filter((d) => d.severity === 'error').length;
    const warns = lastDiagnostics.filter((d) => d.severity === 'warning').length;
    if (lastDiagnostics.length === 0) {
        badge.textContent = i18n('zeroIssues', '0 issues');
        list.classList.add('hidden');
        if (sash) sash.classList.add('hidden');
        list.innerHTML = '';
        return;
    }
    badge.textContent = errs + ' err, ' + warns + ' warn (' + lastDiagnostics.length + ' total)';
    list.classList.remove('hidden');
    if (sash) sash.classList.remove('hidden');
    list.textContent = '';
    const diagFrag = document.createDocumentFragment();
    for (const d of lastDiagnostics) {
        const row = document.createElement('div');
        row.className = 'diag-row';
        const sevSpan = document.createElement('span');
        if (d.severity === 'error') {
            sevSpan.className = 'diag-sev-error';
        } else if (d.severity === 'warning') {
            sevSpan.className = 'diag-sev-warning';
        } else {
            sevSpan.className = 'diag-sev-info';
        }
        sevSpan.textContent = String(d.severity || '').toUpperCase();
        const locSpan = document.createElement('span');
        locSpan.className = 'q-meta';
        locSpan.textContent = 'Ln ' + Number(d.line) + ':' + Number(d.col);
        const msgSpan = document.createElement('span');
        msgSpan.textContent = String(d.message || '');
        row.appendChild(sevSpan);
        row.appendChild(locSpan);
        row.appendChild(msgSpan);
        row.addEventListener('click', () => {
            const ta = $('codeEditor');
            if (ta && d) {
                ta.focus();
                ta.setSelectionRange(d.start, Math.max(d.end, d.start + 1));
                const lineHeight = parseFloat(getComputedStyle(ta).lineHeight) || 18;
                ta.scrollTop = Math.max(0, (d.line - 3) * lineHeight);
            }
        });
        diagFrag.appendChild(row);
    }
    list.appendChild(diagFrag);
}

function renderCenter() {
    const el = $('centerContent');
    const prevScrollTop = el.scrollTop;
    const prevScrollLeft = el.scrollLeft;

    if (!state || !state.selectedQuery) {
        el.innerHTML =
            '<div class="empty-state">' +
            '<p>' +
            esc(
                i18n(
                    'noQuerySelectedCenter',
                    'No Power Query selected. Create a new query or parameter to get started.',
                ),
            ) +
            '</p>' +
            '<div class="empty-actions">' +
            '<button id="emptyNewQ" data-sf="xlide-btn compact success">' +
            esc(i18n('newQueryButton', '+ New Query')) +
            '</button>' +
            '<button id="emptyNewP" data-sf="xlide-btn compact">' +
            esc(i18n('newParameterButton', '+ New Parameter')) +
            '</button>' +
            '</div></div>';
        const bq = $('emptyNewQ');
        const bp = $('emptyNewP');
        if (bq) bq.addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'query' }));
        if (bp) bp.addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'parameter' }));
        return;
    }

    const q = state.selectedQuery;
    if (activeTab === 'preview') {
        if (previewLoading) {
            const stepTag = previewLoadingStep ? ' @ step <strong>' + esc(previewLoadingStep) + '</strong>' : '';
            el.innerHTML =
                '<div class="empty-state">' +
                '<p><span class="spinner"></span>Evaluating <strong>' +
                esc(q.name) +
                '</strong>' +
                stepTag +
                ' in Excel...</p>' +
                '<button id="btnCancelPreview" data-sf="xlide-btn compact">' +
                esc(i18n('cancel', 'Cancel')) +
                '</button>' +
                '</div>';
            const cb = $('btnCancelPreview');
            if (cb) cb.addEventListener('click', () => vscode.postMessage({ type: 'cancelPreview' }));
            return;
        }
        const p = state.preview;
        if (!p || (p.columns.length === 0 && p.rows.length === 0)) {
            const msg =
                p && p.message
                    ? esc(p.message)
                    : esc(
                          i18n(
                              'clickQueryExcelHint',
                              'Click "Query Excel" to evaluate this query and inspect live rows.',
                          ),
                      );
            el.innerHTML =
                '<div class="empty-state"><p>' +
                msg +
                '</p><button id="inlinePreviewBtn" data-sf="xlide-btn compact primary">' +
                esc(i18n('queryExcel', 'Query Excel')) +
                '</button></div>';
            const b = $('inlinePreviewBtn');
            if (b) b.addEventListener('click', () => triggerPreview());
            return;
        }
        const sourceLabel = p.source === 'excel-com' ? 'Excel COM' : 'Offline literal';
        const badgeClass = p.source === 'excel-com' ? 'badge excel' : 'badge';
        const timingInfo =
            typeof p.elapsedMs === 'number' ? ' | ' + p.elapsedMs + 'ms' + (p.sessionReused ? ' warm' : '') : '';
        const stepInfo = p.stepName ? ' | Step: ' + p.stepName : '';

        const computeDisplayRows = () => {
            const term = previewRowFilter.trim().toLowerCase();
            let rows = p.rows.map((row, origIdx) => ({ row, origIdx }));
            if (term) {
                rows = rows.filter(({ row }) =>
                    row.some((cell) =>
                        String(cell ?? '')
                            .toLowerCase()
                            .includes(term),
                    ),
                );
            }
            if (sortColIdx >= 0 && sortColIdx < p.columns.length) {
                rows = [...rows].sort((a, b) => {
                    const av = String(a.row[sortColIdx] ?? '');
                    const bv = String(b.row[sortColIdx] ?? '');
                    const aEmpty = av.trim() === '';
                    const bEmpty = bv.trim() === '';
                    if (aEmpty && bEmpty) return 0;
                    if (aEmpty) return 1;
                    if (bEmpty) return -1;
                    const an = Number(av.replace(/[$,%\s,]/g, ''));
                    const bn = Number(bv.replace(/[$,%\s,]/g, ''));
                    if (!Number.isNaN(an) && !Number.isNaN(bn)) {
                        return (an - bn) * sortDir;
                    }
                    return av.localeCompare(bv) * sortDir;
                });
            }
            return rows;
        };
        let displayRows = computeDisplayRows();

        const typeBadge = (t) =>
            t === 'number'
                ? '123'
                : t === 'logical'
                  ? 'T/F'
                  : t === 'date'
                    ? 'Date'
                    : t === 'text'
                      ? 'ABC'
                      : t === 'mixed'
                        ? 'Any'
                        : 'Null';
        const profiles = p.profiles || [];

        const stepBannerHtml =
            p.stepName && q.steps.length > 1
                ? (() => {
                      const sIdx = q.steps.findIndex((s) => s.name.toLowerCase() === p.stepName.toLowerCase());
                      const posText = sIdx >= 0 ? ' (' + (sIdx + 1) + ' of ' + q.steps.length + ')' : '';
                      return (
                          '<div class="step-banner"><span>Previewing intermediate step <strong>' +
                          esc(p.stepName) +
                          '</strong>' +
                          posText +
                          '</span>' +
                          '<button id="btnPreviewFinal" data-sf="xlide-btn compact primary">' +
                          esc(i18n('previewFinalOutput', 'Preview Final Output')) +
                          '</button></div>'
                      );
                  })()
                : '';

        const renderTbodyHtml = (rowsList) =>
            rowsList
                .map(
                    ({ row, origIdx }, dispIdx) =>
                        '<tr data-di="' +
                        dispIdx +
                        '"><td class="rn">' +
                        (origIdx + 1) +
                        '</td>' +
                        p.columns
                            .map((_, ci) => {
                                const val = row[ci] ?? '';
                                const isEmpty = String(val) === '';
                                return (
                                    '<td data-ci="' +
                                    ci +
                                    '"' +
                                    (isEmpty ? ' class="cell-empty"' : '') +
                                    ' title="' +
                                    esc(val) +
                                    ' (right-click for actions)">' +
                                    (isEmpty ? '(empty)' : esc(val)) +
                                    '</td>'
                                );
                            })
                            .join('') +
                        '</tr>',
                )
                .join('');

        const countSummary = (rowsList) => {
            const term = previewRowFilter.trim();
            return (
                p.columns.length +
                ' columns, ' +
                rowsList.length +
                (term ? ' / ' + p.rows.length + ' matched' : '') +
                ' of ' +
                (p.totalRowCount ?? p.rows.length) +
                ' rows' +
                (p.truncated ? ' (capped)' : '') +
                stepInfo +
                timingInfo +
                (p.message ? ' | ' + p.message : '')
            );
        };

        const filterPlaceholder = esc(i18n('filterPreviewPlaceholder', 'Filter preview rows...'));
        let html =
            stepBannerHtml +
            '<div class="preview-tools">' +
            '<input id="previewFilterInput" data-sf="xlide-input" placeholder="' +
            filterPlaceholder +
            '" value="' +
            esc(previewRowFilter) +
            '" aria-label="' +
            filterPlaceholder +
            '" />' +
            '<select id="previewMaxRowsSel" data-sf="xlide-select" aria-label="Max preview rows">' +
            [50, 100, 200, 500, 1000]
                .map(
                    (n) =>
                        '<option value="' +
                        n +
                        '"' +
                        (previewMaxRows === n ? ' selected' : '') +
                        '>' +
                        n +
                        ' rows</option>',
                )
                .join('') +
            '</select>' +
            '<button id="btnToggleQuality" data-sf="xlide-btn compact" title="Toggle column type & quality profiling">' +
            esc(showColumnQuality ? i18n('hideQuality', 'Hide Quality') : i18n('columnQuality', 'Column Quality')) +
            '</button>' +
            '<button id="btnToggleWrap" data-sf="xlide-btn compact" title="Toggle wrapping long cell text">' +
            esc(wrapGridCells ? i18n('noWrap', 'No Wrap') : i18n('wrapText', 'Wrap Text')) +
            '</button>' +
            '<label class="chk" title="Automatically re-run Excel live preview after right-click grid transforms"><input id="chkAutoRefresh" type="checkbox"' +
            (autoRefreshPreview ? ' checked' : '') +
            ' />' +
            esc(i18n('autoPreview', 'Auto-preview')) +
            '</label>' +
            '<button id="btnCopyTsv" data-sf="xlide-btn compact" title="Copy visible grid as TSV">' +
            esc(i18n('copyTsv', 'Copy TSV')) +
            '</button>' +
            '<button id="btnCopyCsv" data-sf="xlide-btn compact" title="Copy visible grid as CSV">' +
            esc(i18n('copyCsv', 'Copy CSV')) +
            '</button>' +
            '<button id="btnCopyMd" data-sf="xlide-btn compact" title="Copy visible grid as Markdown table">' +
            esc(i18n('copyMd', 'Copy MD')) +
            '</button>' +
            '</div>' +
            '<div class="preview-bar">' +
            '<span id="previewCountText">' +
            esc(countSummary(displayRows)) +
            '</span>' +
            '<span class="' +
            badgeClass +
            '">' +
            esc(sourceLabel) +
            '</span>' +
            '</div><table class="grid' +
            (wrapGridCells ? ' wrap-cells' : '') +
            '"><thead><tr><th class="rn">#</th>' +
            p.columns
                .map((c, ci) => {
                    const prof = profiles[ci];
                    const arrow = sortColIdx === ci ? (sortDir === 1 ? ' ▲' : ' ▼') : '';
                    let qualHtml = '';
                    let tip = c + ' (click to sort, right-click for M step actions)';
                    if (showColumnQuality && prof) {
                        const total = Math.max(1, prof.nonNullCount + prof.emptyCount + prof.errorCount);
                        const okPct = Math.round((prof.nonNullCount / total) * 100);
                        const empPct = Math.round((prof.emptyCount / total) * 100);
                        const errPct = Math.max(0, 100 - okPct - empPct);
                        tip =
                            c +
                            ' | Type: ' +
                            prof.inferredType +
                            ' | Valid: ' +
                            prof.nonNullCount +
                            ', Empty: ' +
                            prof.emptyCount +
                            ', Errors: ' +
                            prof.errorCount +
                            ', Distinct: ' +
                            prof.distinctCount +
                            (prof.min !== undefined ? ' | Range: ' + prof.min + ' .. ' + prof.max : '');
                        qualHtml =
                            '<div class="qual-bar"><div class="qual-ok" data-w="' +
                            Number(okPct) +
                            '"></div><div class="qual-empty" data-w="' +
                            Number(empPct) +
                            '"></div><div class="qual-err" data-w="' +
                            Number(errPct) +
                            '"></div></div>' +
                            '<div class="qual-meta">' +
                            Number(prof.distinctCount) +
                            ' distinct' +
                            (Number(prof.emptyCount) > 0 ? ', ' + Number(prof.emptyCount) + ' empty' : '') +
                            (Number(prof.errorCount) > 0 ? ', ' + Number(prof.errorCount) + ' err' : '') +
                            '</div>';
                    }
                    const pill = prof ? '<span class="type-pill">' + esc(typeBadge(prof.inferredType)) + '</span>' : '';
                    return (
                        '<th data-ci="' +
                        ci +
                        '" title="' +
                        esc(tip) +
                        '"><div class="th-top"><span>' +
                        esc(c) +
                        arrow +
                        '</span>' +
                        pill +
                        '</div>' +
                        qualHtml +
                        '</th>'
                    );
                })
                .join('') +
            '</tr></thead><tbody id="previewTbody">' +
            renderTbodyHtml(displayRows) +
            '</tbody></table>';
        el.innerHTML = html;
        el.querySelectorAll('.qual-bar [data-w]').forEach((seg) => {
            seg.style.width = seg.getAttribute('data-w') + '%';
        });
        el.scrollTop = prevScrollTop;
        el.scrollLeft = prevScrollLeft;

        const previewTbody = $('previewTbody');
        if (previewTbody) {
            previewTbody.addEventListener('contextmenu', (ev) => {
                const td = ev.target && ev.target.closest ? ev.target.closest('td[data-ci]') : null;
                if (!td) return;
                const tr = td.parentElement;
                const dispIdx = tr ? Number(tr.getAttribute('data-di')) : -1;
                const ci = Number(td.getAttribute('data-ci'));
                if (dispIdx < 0 || dispIdx >= displayRows.length || Number.isNaN(ci)) return;
                ev.preventDefault();
                const colName = p.columns[ci];
                const inferredType = profiles[ci]?.inferredType;
                const val = String(displayRows[dispIdx].row[ci] ?? '');
                const shortVal = val.length > 24 ? val.slice(0, 23) + '…' : val;
                showContextMenu(ev.clientX, ev.clientY, colName, [
                    {
                        label: 'Copy Value',
                        run: () => vscode.postMessage({ type: 'copyPreviewText', label: 'cell value', text: val }),
                    },
                    { sep: true },
                    {
                        label: 'Filter Equals "' + shortVal + '"',
                        run: () => runGridAction('filterEquals', colName, { value: val, inferredType }),
                    },
                    {
                        label: 'Filter Does Not Equal "' + shortVal + '"',
                        run: () => runGridAction('filterNotEquals', colName, { value: val, inferredType }),
                    },
                ]);
            });
        }

        const btnFinal = $('btnPreviewFinal');
        if (btnFinal) {
            btnFinal.addEventListener('click', () => {
                selectedStepIndex = Math.max(0, q.steps.length - 1);
                syncFormulaBar();
                triggerPreview('');
            });
        }
        const fInput = $('previewFilterInput');
        if (fInput) {
            const applyFilter = () => {
                displayRows = computeDisplayRows();
                const tb = $('previewTbody');
                const ct = $('previewCountText');
                if (tb) {
                    if (displayRows.length === 0 && previewRowFilter.trim()) {
                        tb.innerHTML =
                            '<tr><td colspan="' +
                            (p.columns.length + 1) +
                            '" class="q-meta preview-empty-cell">No rows match &quot;' +
                            esc(previewRowFilter.trim()) +
                            '&quot; <button id="btnClearPreviewFilter" data-sf="xlide-btn compact" type="button">' +
                            esc(i18n('clearFilter', 'Clear filter')) +
                            '</button></td></tr>';
                        const clr = $('btnClearPreviewFilter');
                        if (clr) {
                            clr.addEventListener('click', () => {
                                previewRowFilter = '';
                                fInput.value = '';
                                applyFilter();
                                fInput.focus();
                            });
                        }
                    } else {
                        tb.innerHTML = renderTbodyHtml(displayRows);
                    }
                }
                if (ct) {
                    ct.textContent = countSummary(displayRows);
                }
            };
            let filterRaf = 0;
            fInput.addEventListener('input', (ev) => {
                previewRowFilter = ev.target.value;
                if (filterRaf) {
                    cancelAnimationFrame(filterRaf);
                }
                filterRaf = requestAnimationFrame(() => {
                    filterRaf = 0;
                    applyFilter();
                });
            });
            fInput.addEventListener('keydown', (ev) => {
                if (ev.key === 'Escape' && previewRowFilter) {
                    ev.preventDefault();
                    previewRowFilter = '';
                    fInput.value = '';
                    applyFilter();
                }
            });
        }
        const maxSel = $('previewMaxRowsSel');
        if (maxSel) {
            maxSel.addEventListener('change', (ev) => {
                previewMaxRows = Number(ev.target.value) || 100;
                triggerPreview(p.stepName);
            });
        }
        $('btnToggleQuality').addEventListener('click', () => {
            showColumnQuality = !showColumnQuality;
            renderCenter();
        });
        $('btnToggleWrap').addEventListener('click', () => {
            wrapGridCells = !wrapGridCells;
            const tbl = el.querySelector('table.grid');
            if (tbl) {
                tbl.classList.toggle('wrap-cells', wrapGridCells);
            }
            const btn = $('btnToggleWrap');
            if (btn) {
                btn.textContent = wrapGridCells ? i18n('noWrap', 'No Wrap') : i18n('wrapText', 'Wrap Text');
            }
        });
        const chkAuto = $('chkAutoRefresh');
        if (chkAuto)
            chkAuto.addEventListener('change', (ev) => {
                autoRefreshPreview = !!ev.target.checked;
            });
        const serializeGrid = (fmt) => {
            const rowsOnly = displayRows.map((d) => d.row);
            if (fmt === 'tsv') {
                return [
                    p.columns.join('\t'),
                    ...rowsOnly.map((r) =>
                        p.columns.map((_, i) => String(r[i] ?? '').replace(/[\t\r\n]+/g, ' ')).join('\t'),
                    ),
                ].join('\r\n');
            }
            if (fmt === 'csv') {
                const csvCell = (v) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
                return [
                    p.columns.map(csvCell).join(','),
                    ...rowsOnly.map((r) => p.columns.map((_, i) => csvCell(r[i] ?? '')).join(',')),
                ].join('\r\n');
            }
            const mdCell = (v) =>
                String(v ?? '')
                    .replace(/\\/g, '\\\\')
                    .replace(/\|/g, '\\|')
                    .replace(/[\r\n]+/g, ' ');
            return [
                '| ' + p.columns.map(mdCell).join(' | ') + ' |',
                '| ' + p.columns.map(() => '---').join(' | ') + ' |',
                ...rowsOnly.map((r) => '| ' + p.columns.map((_, i) => mdCell(r[i] ?? '')).join(' | ') + ' |'),
            ].join('\r\n');
        };
        $('btnCopyTsv').addEventListener('click', () =>
            vscode.postMessage({ type: 'copyPreviewText', label: 'TSV', text: serializeGrid('tsv') }),
        );
        $('btnCopyCsv').addEventListener('click', () =>
            vscode.postMessage({ type: 'copyPreviewText', label: 'CSV', text: serializeGrid('csv') }),
        );
        $('btnCopyMd').addEventListener('click', () =>
            vscode.postMessage({ type: 'copyPreviewText', label: 'Markdown table', text: serializeGrid('md') }),
        );

        el.querySelectorAll('table.grid th[data-ci]').forEach((th) => {
            const ci = Number(th.getAttribute('data-ci'));
            const colName = p.columns[ci];
            th.addEventListener('click', () => {
                if (sortColIdx === ci) {
                    if (sortDir === 1) {
                        sortDir = -1;
                    } else {
                        sortColIdx = -1;
                        sortDir = 1;
                    }
                } else {
                    sortColIdx = ci;
                    sortDir = 1;
                }
                renderCenter();
            });
            th.addEventListener('contextmenu', (ev) => {
                ev.preventDefault();
                showContextMenu(ev.clientX, ev.clientY, 'Column: ' + colName, [
                    { label: 'Sort Ascending (M step)', run: () => runGridAction('sortAsc', colName) },
                    { label: 'Sort Descending (M step)', run: () => runGridAction('sortDesc', colName) },
                    { label: 'Filter Non-Empty (M step)', run: () => runGridAction('filterNonEmpty', colName) },
                    { sep: true },
                    {
                        label: 'Change Type -> Text',
                        run: () => runGridAction('changeType', colName, { mType: 'type text' }),
                    },
                    {
                        label: 'Change Type -> Whole Number',
                        run: () => runGridAction('changeType', colName, { mType: 'Int64.Type' }),
                    },
                    {
                        label: 'Change Type -> Decimal Number',
                        run: () => runGridAction('changeType', colName, { mType: 'type number' }),
                    },
                    {
                        label: 'Change Type -> Date',
                        run: () => runGridAction('changeType', colName, { mType: 'type date' }),
                    },
                    {
                        label: 'Change Type -> Logical',
                        run: () => runGridAction('changeType', colName, { mType: 'type logical' }),
                    },
                    { sep: true },
                    { label: 'Rename Column...', run: () => runGridAction('renameColumn', colName) },
                    { label: 'Remove Duplicates', run: () => runGridAction('removeDuplicates', colName) },
                    { label: 'Remove Column', run: () => runGridAction('removeColumn', colName) },
                ]);
            });
        });
        return;
    }

    if (activeTab === 'deps') {
        const cycles = state.graphCycles || [];
        const cycleBanner =
            cycles.length > 0
                ? '<div class="cycle-warn"><strong>Static Analysis:</strong> ' +
                  cycles.map((c) => esc(c.message)).join(' | ') +
                  '</div>'
                : '';
        const all = state.listing.queries;
        const qLower = q.name.toLowerCase();
        const upstream = [...new Set((q.dependencies || []).filter((n) => n.toLowerCase() !== qLower))];
        const downstream = [
            ...new Set(
                all
                    .filter(
                        (other) =>
                            other.name.toLowerCase() !== qLower &&
                            (other.dependencies || []).some((d) => d.toLowerCase() === qLower),
                    )
                    .map((o) => o.name),
            ),
        ];
        const nodes = [];
        upstream.forEach((name, i) => nodes.push({ name, x: 40, y: 40 + i * 56, role: 'upstream' }));
        const midY = Math.max(40, Math.floor((Math.max(upstream.length, downstream.length, 1) - 1) * 28) + 40);
        nodes.push({ name: q.name, x: 260, y: midY, role: 'current' });
        downstream.forEach((name, i) => nodes.push({ name, x: 480, y: 40 + i * 56, role: 'downstream' }));
        const height = Math.max(220, Math.max(upstream.length, downstream.length, 1) * 60 + 60);
        const cycleNodeNames = new Set(cycles.flatMap((c) => (c.cycle || []).map((x) => x.toLowerCase())));
        let svg =
            '<div class="dep-wrap"><svg class="dep-svg" width="680" height="' +
            height +
            '" viewBox="0 0 680 ' +
            height +
            '">' +
            '<defs><marker id="depArrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M 0 1 L 10 5 L 0 9 z" fill="var(--muted)" /></marker></defs>';
        upstream.forEach((_, i) => {
            const y1 = 58 + i * 56;
            svg +=
                '<line x1="200" y1="' +
                y1 +
                '" x2="258" y2="' +
                (midY + 18) +
                '" stroke="var(--muted)" stroke-width="1.5" marker-end="url(#depArrow)" />';
        });
        downstream.forEach((_, i) => {
            const y2 = 58 + i * 56;
            svg +=
                '<line x1="420" y1="' +
                (midY + 18) +
                '" x2="478" y2="' +
                y2 +
                '" stroke="var(--muted)" stroke-width="1.5" marker-end="url(#depArrow)" />';
        });
        for (const n of nodes) {
            const inCycle = cycleNodeNames.has(n.name.toLowerCase());
            const fill = n.role === 'current' ? 'var(--accent)' : 'var(--side)';
            const stroke = inCycle ? 'var(--err-border)' : 'var(--border)';
            const textFill = n.role === 'current' ? '#ffffff' : 'var(--fg)';
            const label = truncateSvgLabel(n.name, 20);
            svg +=
                '<g class="dep-node" tabindex="0" role="button" data-q="' +
                esc(n.name) +
                '">' +
                '<title>' +
                esc(n.name + (inCycle ? ' (cyclic dependency)' : '')) +
                '</title>' +
                '<rect x="' +
                n.x +
                '" y="' +
                n.y +
                '" width="160" height="36" rx="4" fill="' +
                fill +
                '" stroke="' +
                stroke +
                '" stroke-width="' +
                (inCycle ? '2.5' : '1.5') +
                '" />' +
                '<text x="' +
                (n.x + 80) +
                '" y="' +
                (n.y + 23) +
                '" fill="' +
                textFill +
                '" text-anchor="middle" font-size="12">' +
                esc(label) +
                '</text>' +
                '</g>';
        }
        svg += '</svg></div>';
        el.innerHTML =
            cycleBanner +
            '<div class="dep-summary">Upstream (' +
            upstream.length +
            ') -> <strong>' +
            esc(q.name) +
            '</strong> -> Downstream (' +
            downstream.length +
            '). Click any node to open it.</div>' +
            svg;
        el.querySelectorAll('.dep-node').forEach((g) => {
            const go = () => {
                const targetQ = g.getAttribute('data-q');
                if (targetQ && targetQ !== q.name) {
                    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'selectQuery', queryName: targetQ }));
                }
            };
            g.addEventListener('click', go);
            g.addEventListener('keydown', (ev) => {
                if (ev.key === 'Enter' || ev.key === ' ') {
                    ev.preventDefault();
                    go();
                }
            });
        });
        return;
    }

    // M Formula tab
    el.innerHTML =
        '<div class="code-toolbar">' +
        '<div class="code-toolbar-actions">' +
        '<button id="btnFormatM" data-sf="xlide-btn compact">' +
        esc(i18n('formatM', 'Format M')) +
        '</button>' +
        '<button id="btnJumpCode" data-sf="xlide-btn compact primary">' +
        esc(i18n('openInVsCodeEditor', 'Open in VS Code Editor (Full IntelliSense)')) +
        '</button>' +
        '</div>' +
        '<span id="diagBadge" class="badge">' +
        esc(i18n('zeroIssues', '0 issues')) +
        '</span>' +
        '</div>' +
        '<textarea id="codeEditor" data-sf="xlide-textarea" dir="ltr" class="code-area" aria-label="Power Query M formula" spellcheck="false">' +
        esc(draftFormula) +
        '</textarea>' +
        '<div id="sashDiag" class="sash sash-h diag-sash hidden" role="separator" aria-orientation="horizontal" aria-label="Resize diagnostics panel" tabindex="0" title="Drag to resize diagnostics panel (double-click to reset)"><span class="sash-grip" aria-hidden="true"><svg width="20" height="6" viewBox="0 0 20 6" fill="currentColor"><circle cx="4" cy="3" r="1.1"/><circle cx="10" cy="3" r="1.1"/><circle cx="16" cy="3" r="1.1"/></svg></span></div>' +
        '<div id="diagList" class="diag-list hidden"></div>';
    wireDiagSash();
    const ta = $('codeEditor');
    ta.addEventListener('input', () => {
        draftFormula = ta.value;
        setDirty(true);
        setStatus(i18n('unsavedChangesStatus', 'Unsaved changes (Ctrl+S to save).'));
        scheduleDiagnostics(draftFormula);
    });
    ta.addEventListener('keydown', (ev) => {
        if (ev.key === 'Tab') {
            ev.preventDefault();
            const start = ta.selectionStart;
            const end = ta.selectionEnd;
            const val = ta.value;
            if (ev.shiftKey) {
                const lineStart = val.lastIndexOf('\n', start - 1) + 1;
                if (val.slice(lineStart, lineStart + 4) === '    ') {
                    ta.value = val.slice(0, lineStart) + val.slice(lineStart + 4);
                    ta.setSelectionRange(Math.max(lineStart, start - 4), Math.max(lineStart, end - 4));
                }
            } else {
                ta.value = val.slice(0, start) + '    ' + val.slice(end);
                ta.setSelectionRange(start + 4, start + 4);
            }
            draftFormula = ta.value;
            setDirty(true);
            scheduleDiagnostics(draftFormula);
        }
    });
    $('btnFormatM').addEventListener('click', () => vscode.postMessage({ type: 'formatFormula', formula: ta.value }));
    $('btnJumpCode').addEventListener('click', () => {
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: q.name }));
    });
    renderDiagnosticsPanel();
    scheduleDiagnostics(draftFormula);
}

function renderSettings() {
    const el = $('settingsPane');
    if (!state || !state.selectedQuery) {
        el.innerHTML = '<div class="empty-state">' + esc(i18n('noQuerySelectedRight', 'No query selected.')) + '</div>';
        return;
    }
    const q = state.selectedQuery;
    const groups = state.listing.groups || [];
    const groupById = new Map(groups.map((g) => [g.id, g]));
    const groupPathLabel = (g) => {
        const parts = [g.name];
        const seen = new Set([g.id]);
        let cur = g;
        while (cur.parentId && !seen.has(cur.parentId) && groupById.has(cur.parentId)) {
            seen.add(cur.parentId);
            cur = groupById.get(cur.parentId);
            parts.unshift(cur.name);
        }
        return parts.join(' / ');
    };
    const groupOpts =
        '<option value="">' +
        esc(i18n('groupNone', '(None)')) +
        '</option>' +
        groups
            .map(
                (g) =>
                    '<option value="' +
                    esc(g.id) +
                    '"' +
                    (q.groupId === g.id ? ' selected' : '') +
                    '>' +
                    esc(groupPathLabel(g)) +
                    '</option>',
            )
            .join('');

    let html =
        '' +
        '<div class="prop-row"><label for="propName">' +
        esc(i18n('propName', 'Name')) +
        '</label><div class="prop-name-row"><input id="propName" data-sf="xlide-input" value="' +
        esc(q.name) +
        '" readonly /><button id="btnRenameQ" data-sf="xlide-btn compact">' +
        esc(i18n('rename', 'Rename')) +
        '</button></div></div>' +
        '<div class="prop-row"><label for="propDesc">' +
        esc(i18n('propDescription', 'Description')) +
        '</label><textarea id="propDesc" data-sf="xlide-input" rows="2">' +
        esc(q.description || '') +
        '</textarea></div>' +
        '<div class="prop-row"><label for="propGroup">' +
        esc(i18n('propGroup', 'Group')) +
        '</label><select id="propGroup" data-sf="xlide-select">' +
        groupOpts +
        '</select></div>' +
        '<div class="prop-row prop-row-check"><input id="propPrivate" type="checkbox"' +
        (q.isPrivate ? ' checked' : '') +
        ' /><label for="propPrivate">' +
        esc(i18n('propPrivate', 'Private query')) +
        '</label></div>' +
        '<div class="prop-actions"><button id="btnDupQ" data-sf="xlide-btn compact">' +
        esc(i18n('duplicate', 'Duplicate')) +
        '</button><button id="btnDelQ" data-sf="xlide-btn compact">' +
        esc(i18n('delete', 'Delete')) +
        '</button></div>' +
        '<div class="pane-header steps-hdr"><span>' +
        esc(i18n('appliedSteps', 'Applied Steps')) +
        ' (' +
        q.steps.length +
        ')</span></div>';

    if (q.steps.length === 0) {
        html +=
            '<div class="q-meta">' +
            esc(
                i18n(
                    'notLetInHint',
                    'Not a let...in expression. Click a quick step above to wrap it, or edit in the M Formula tab.',
                ),
            ) +
            '</div>';
    } else {
        html += '<div role="listbox" aria-label="Applied Steps">';
        q.steps.forEach((step, idx) => {
            const sel = idx === selectedStepIndex;
            const canUp = idx > 0;
            const canDown = idx < q.steps.length - 1;
            const canDel = q.steps.length > 1;
            const badges =
                (step.isResult ? '<span class="type-pill" title="Query output step">result</span>' : '') +
                (state.preview && state.preview.stepName === step.name
                    ? '<span class="type-pill" title="Currently previewed step">preview</span>'
                    : '');
            html +=
                '<div class="step-item" data-sf="xlide-list-row" role="option" tabindex="0" aria-selected="' +
                (sel ? 'true' : 'false') +
                '" data-idx="' +
                idx +
                '" title="Double-click or F2 to rename; Delete to remove; Alt+Up/Down to reorder">' +
                '<span class="step-label" title="' +
                esc(step.name) +
                ' (' +
                esc(step.category) +
                ')">' +
                esc(step.name) +
                ' <span class="q-meta">(' +
                esc(step.category) +
                ')</span></span>' +
                badges +
                '<span class="step-actions">' +
                '<button data-sf="xlide-btn compact" data-op="previewStep" data-idx="' +
                idx +
                '" aria-label="Preview data at this step" title="Preview data at this step in Excel">▶</button>' +
                '<button data-sf="xlide-btn compact" data-op="moveUp" data-idx="' +
                idx +
                '" aria-label="Move step up" title="Move Up"' +
                (canUp ? '' : ' disabled') +
                '>↑</button>' +
                '<button data-sf="xlide-btn compact" data-op="moveDown" data-idx="' +
                idx +
                '" aria-label="Move step down" title="Move Down"' +
                (canDown ? '' : ' disabled') +
                '>↓</button>' +
                '<button data-sf="xlide-btn compact" data-op="renameStep" data-idx="' +
                idx +
                '" aria-label="Rename step" title="Rename">✎</button>' +
                '<button data-sf="xlide-btn compact" data-op="deleteStep" data-idx="' +
                idx +
                '" aria-label="Delete step" title="Delete"' +
                (canDel ? '' : ' disabled') +
                '>×</button>' +
                '</span></div>';
        });
        html += '</div>';
    }
    el.innerHTML = html;

    $('btnRenameQ').addEventListener('click', () =>
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'renameQuery', queryName: q.name })),
    );
    $('btnDupQ').addEventListener('click', () =>
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'duplicateQuery', queryName: q.name })),
    );
    $('btnDelQ').addEventListener('click', () =>
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'deleteQuery', queryName: q.name })),
    );
    $('propDesc').addEventListener('input', () => setDirty(true));
    $('propDesc').addEventListener('change', () => saveCurrent());
    $('propGroup').addEventListener('change', () => saveCurrent());
    $('propPrivate').addEventListener('change', () => saveCurrent());

    const stepRows = Array.from(el.querySelectorAll('.step-item'));
    stepRows.forEach((row, i) => {
        row.addEventListener('click', (ev) => {
            if (ev.target.tagName === 'BUTTON') return;
            const nextIdx = Number(row.getAttribute('data-idx'));
            const changedStep = nextIdx !== selectedStepIndex;
            selectedStepIndex = nextIdx;
            stepRows.forEach((r, ri) => {
                const isSel = ri === selectedStepIndex;
                r.classList.toggle('selected', isSel);
                r.setAttribute('aria-selected', isSel ? 'true' : 'false');
            });
            setFxDirty(false);
            syncFormulaBar();
            if (changedStep && activeTab === 'preview' && autoRefreshPreview && q.steps[nextIdx]) {
                const targetStep = q.steps[nextIdx];
                triggerPreview(targetStep.isResult ? '' : targetStep.name);
            }
        });
        row.addEventListener('dblclick', (ev) => {
            if (ev.target.tagName === 'BUTTON') return;
            const idx = Number(row.getAttribute('data-idx'));
            confirmDiscardIfDirty(() =>
                vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'renameStep', index: idx }),
            );
        });
        row.addEventListener('keydown', (ev) => {
            if (ev.target !== row) return;
            const idx = Number(row.getAttribute('data-idx'));
            if (ev.altKey && ev.key === 'ArrowUp' && idx > 0) {
                ev.preventDefault();
                confirmDiscardIfDirty(() =>
                    vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'moveUp', index: idx }),
                );
            } else if (ev.altKey && ev.key === 'ArrowDown' && idx < q.steps.length - 1) {
                ev.preventDefault();
                confirmDiscardIfDirty(() =>
                    vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'moveDown', index: idx }),
                );
            } else if (ev.key === 'F2') {
                ev.preventDefault();
                confirmDiscardIfDirty(() =>
                    vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'renameStep', index: idx }),
                );
            } else if (ev.key === 'Delete' && q.steps.length > 1) {
                ev.preventDefault();
                confirmDiscardIfDirty(() =>
                    vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'deleteStep', index: idx }),
                );
            } else if (ev.key === 'ArrowDown' && stepRows[i + 1]) {
                ev.preventDefault();
                stepRows[i + 1].focus();
            } else if (ev.key === 'ArrowUp' && stepRows[i - 1]) {
                ev.preventDefault();
                stepRows[i - 1].focus();
            } else if (ev.key === 'Enter' || ev.key === ' ') {
                ev.preventDefault();
                row.click();
            }
        });
    });
    el.querySelectorAll('.step-actions button').forEach((btn) => {
        btn.addEventListener('click', (ev) => {
            ev.stopPropagation();
            if (btn.disabled) return;
            const op = btn.getAttribute('data-op');
            const idx = Number(btn.getAttribute('data-idx'));
            if (op === 'previewStep') {
                selectedStepIndex = idx;
                syncFormulaBar();
                renderSettings();
                triggerPreview(q.steps[idx]?.name);
                return;
            }
            confirmDiscardIfDirty(() =>
                vscode.postMessage({
                    type: 'applyStepMutation',
                    queryName: q.name,
                    op,
                    index: idx,
                }),
            );
        });
    });
}

function syncFormulaBar() {
    if (!state || !state.selectedQuery) {
        $('fxStepLabel').textContent = '';
        $('fxInput').value = '';
        return;
    }
    const steps = state.selectedQuery.steps;
    if (selectedStepIndex < 0 || selectedStepIndex >= steps.length) {
        selectedStepIndex = steps.length - 1;
    }
    if (selectedStepIndex >= 0) {
        $('fxStepLabel').textContent = steps[selectedStepIndex].name + ' =';
        $('fxInput').value = steps[selectedStepIndex].expression;
    } else {
        $('fxStepLabel').textContent = '=';
        $('fxInput').value = draftFormula;
    }
}

function applyFormulaBar() {
    if (!state?.selectedQuery) return;
    if (selectedStepIndex >= 0 && selectedStepIndex < state.selectedQuery.steps.length) {
        confirmDiscardIfDirty(
            () => {
                setFxDirty(false);
                vscode.postMessage({
                    type: 'applyStepMutation',
                    queryName: state.selectedQuery.name,
                    op: 'updateExpression',
                    index: selectedStepIndex,
                    expression: $('fxInput').value,
                });
            },
            { ignoreFx: true },
        );
    } else {
        draftFormula = $('fxInput').value;
        saveCurrent();
    }
}

function saveCurrent(onSaved) {
    if (!state || !state.selectedQuery) return;
    const saveId = onSaved ? String(nextSaveId++) : undefined;
    if (saveId && onSaved) {
        pendingSaves.set(saveId, onSaved);
    }
    vscode.postMessage({
        type: 'saveQuery',
        ...(saveId ? { saveId } : {}),
        queryName: state.selectedQuery.name,
        formula: draftFormula,
        description: $('propDesc') ? $('propDesc').value : state.selectedQuery.description,
        groupId: $('propGroup') ? $('propGroup').value || null : state.selectedQuery.groupId,
        isPrivate: $('propPrivate') ? $('propPrivate').checked : state.selectedQuery.isPrivate,
    });
}

function hideContextMenu() {
    const m = $('ctxMenu');
    if (m) {
        delete m.dataset.state;
        m.innerHTML = '';
    }
}

function showContextMenu(x, y, header, items) {
    const m = $('ctxMenu');
    if (!m) return;
    let html = '<div class="ctx-hdr">' + esc(header) + '</div>';
    items.forEach((it, idx) => {
        if (it.sep) {
            html += '<div class="ctx-sep"></div>';
        } else {
            html +=
                '<div class="ctx-item" role="menuitem" tabindex="-1" data-midx="' +
                idx +
                '">' +
                esc(it.label) +
                '</div>';
        }
    });
    m.innerHTML = html;
    m.dataset.state = 'open';
    xlideWebview.positionMenu(m, x, y, 6);
    const menuItems = Array.from(m.querySelectorAll('.ctx-item'));
    menuItems.forEach((el, mi) => {
        el.addEventListener('click', () => {
            const it = items[Number(el.getAttribute('data-midx'))];
            hideContextMenu();
            if (it && it.run) it.run();
        });
        el.addEventListener('keydown', (ev) => {
            if (ev.key === 'ArrowDown') {
                ev.preventDefault();
                menuItems[(mi + 1) % menuItems.length]?.focus();
            } else if (ev.key === 'ArrowUp') {
                ev.preventDefault();
                menuItems[(mi - 1 + menuItems.length) % menuItems.length]?.focus();
            } else if (ev.key === 'Enter' || ev.key === ' ') {
                ev.preventDefault();
                el.click();
            }
        });
    });
    if (menuItems[0]) menuItems[0].focus();
}

function runGridAction(action, column, extra) {
    if (!state?.selectedQuery) return;
    const steps = state.selectedQuery.steps || [];
    let afterStepIndex = steps.length - 1;
    if (state.preview?.stepName) {
        const sIdx = steps.findIndex((s) => s.name.toLowerCase() === state.preview.stepName.toLowerCase());
        if (sIdx >= 0) afterStepIndex = sIdx;
    } else if (selectedStepIndex >= 0 && selectedStepIndex < steps.length) {
        afterStepIndex = selectedStepIndex;
    }
    confirmDiscardIfDirty(() =>
        vscode.postMessage({
            type: 'applyStepMutation',
            queryName: state.selectedQuery.name,
            op: 'gridAction',
            action,
            column,
            afterStepIndex,
            autoRefreshPreview,
            maxRows: previewMaxRows,
            ...(extra || {}),
        }),
    );
}

xlideWebview.bindDismiss(hideContextMenu, {
    click: true,
    scroll: true,
    resize: true,
    blur: true,
});

function triggerPreview(explicitStepName) {
    if (!state?.selectedQuery || previewLoading) return;
    clearError();
    const steps = state.selectedQuery.steps || [];
    const stepName =
        explicitStepName !== undefined
            ? explicitStepName || undefined
            : selectedStepIndex >= 0 && selectedStepIndex < steps.length - 1
              ? steps[selectedStepIndex].name
              : undefined;
    vscode.postMessage({
        type: 'previewInExcel',
        queryName: state.selectedQuery.name,
        maxRows: previewMaxRows,
        ...(stepName ? { stepName } : {}),
        ...(dirty ? { draftFormula } : {}),
    });
}

document.querySelectorAll('.tab').forEach((t) => {
    t.addEventListener('click', () => setActiveTab(t.getAttribute('data-tab')));
});

$('btnCloseError').addEventListener('click', clearError);
$('btnNewQuery').addEventListener('click', () =>
    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newQuery', kind: 'query' })),
);
$('btnNewDbQuery').addEventListener('click', () =>
    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newDatabaseQuery' })),
);
$('btnNewParam').addEventListener('click', () =>
    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newQuery', kind: 'parameter' })),
);
$('btnNewGroup').addEventListener('click', () => vscode.postMessage({ type: 'newGroup' }));
$('btnPreview').addEventListener('click', () => triggerPreview());
$('btnOpenCode').addEventListener('click', () => {
    if (!state?.selectedQuery) return;
    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: state.selectedQuery.name }));
});
$('btnSave').addEventListener('click', () => saveCurrent());
$('btnRefresh').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'refresh' })));
$('querySearch').addEventListener('input', (e) => {
    searchFilter = e.target.value;
    renderQueries();
});
const LAYOUT_DEFAULTS = { leftW: 240, rightW: 320, fxH: 32, diagH: 120 };
const layoutStore = xlideWebview.createStateStore(vscode, LAYOUT_DEFAULTS);
const savedLayout = layoutStore.get();
function persistLayout() {
    layoutStore.patch(savedLayout);
}
function clampPaneWidths() {
    const vw = window.innerWidth || 1024;
    if (vw <= 860) {
        const maxLeft = Math.max(140, Math.min(480, vw - 220));
        return { leftW: Math.max(140, Math.min(maxLeft, savedLayout.leftW)), rightW: savedLayout.rightW };
    }
    const avail = Math.max(380, vw - 252);
    let leftW = Math.max(160, Math.min(480, savedLayout.leftW));
    let rightW = Math.max(220, Math.min(540, savedLayout.rightW));
    if (leftW + rightW > avail) {
        const ratio = avail / (leftW + rightW);
        leftW = Math.max(140, Math.floor(leftW * ratio));
        rightW = Math.max(180, avail - leftW);
    }
    return { leftW, rightW };
}
function applyLayoutVars() {
    const root = document.documentElement.style;
    const clamped = clampPaneWidths();
    root.setProperty('--left-w', clamped.leftW + 'px');
    root.setProperty('--right-w', clamped.rightW + 'px');
    root.setProperty('--fx-h', savedLayout.fxH + 'px');
    root.setProperty('--diag-h', savedLayout.diagH + 'px');
    const expanded = savedLayout.fxH > 40;
    fxExpanded = expanded;
    const fx = $('fxInput');
    const btn = $('btnExpandFx');
    if (fx) fx.classList.toggle('expanded', expanded);
    if (btn) btn.textContent = expanded ? '▴' : '▾';
}
window.addEventListener('resize', applyLayoutVars);
function bindSash(sashEl, axis, onDelta, onReset) {
    if (!sashEl) return;
    let startPos = 0;
    let dragging = false;
    sashEl.addEventListener('pointerdown', (ev) => {
        if (ev.button !== 0) return;
        ev.preventDefault();
        dragging = true;
        startPos = axis === 'x' ? ev.clientX : ev.clientY;
        sashEl.classList.add('dragging');
        if (axis === 'x') {
            document.body.classList.add('resizing-col');
        } else {
            document.body.classList.add('resizing-row');
        }
        if (sashEl.setPointerCapture) sashEl.setPointerCapture(ev.pointerId);
    });
    sashEl.addEventListener('pointermove', (ev) => {
        if (!dragging) return;
        const cur = axis === 'x' ? ev.clientX : ev.clientY;
        const delta = cur - startPos;
        if (delta === 0) return;
        startPos = cur;
        onDelta(delta);
    });
    const endDrag = (ev) => {
        if (!dragging) return;
        dragging = false;
        sashEl.classList.remove('dragging');
        document.body.classList.remove('resizing-col', 'resizing-row');
        if (ev && sashEl.releasePointerCapture) {
            try {
                sashEl.releasePointerCapture(ev.pointerId);
            } catch {}
        }
        persistLayout();
    };
    sashEl.addEventListener('pointerup', endDrag);
    sashEl.addEventListener('pointercancel', endDrag);
    sashEl.addEventListener('dblclick', () => {
        onReset();
        persistLayout();
    });
    sashEl.addEventListener('keydown', (ev) => {
        const step = ev.shiftKey ? 32 : 16;
        if (axis === 'x' && (ev.key === 'ArrowLeft' || ev.key === 'ArrowRight')) {
            ev.preventDefault();
            onDelta(ev.key === 'ArrowRight' ? step : -step);
            persistLayout();
        } else if (axis === 'y' && (ev.key === 'ArrowUp' || ev.key === 'ArrowDown')) {
            ev.preventDefault();
            onDelta(ev.key === 'ArrowDown' ? step : -step);
            persistLayout();
        } else if (ev.key === 'Home') {
            ev.preventDefault();
            onReset();
            persistLayout();
        }
    });
}
function wireDiagSash() {
    bindSash(
        $('sashDiag'),
        'y',
        (dy) => {
            savedLayout.diagH = Math.max(60, Math.min(320, savedLayout.diagH - dy));
            applyLayoutVars();
        },
        () => {
            savedLayout.diagH = LAYOUT_DEFAULTS.diagH;
            applyLayoutVars();
        },
    );
}
bindSash(
    $('sashLeft'),
    'x',
    (dx) => {
        const maxLeft = Math.max(160, Math.min(480, window.innerWidth - savedLayout.rightW - 260));
        savedLayout.leftW = Math.max(160, Math.min(maxLeft, savedLayout.leftW + dx));
        applyLayoutVars();
    },
    () => {
        savedLayout.leftW = LAYOUT_DEFAULTS.leftW;
        applyLayoutVars();
    },
);
bindSash(
    $('sashRight'),
    'x',
    (dx) => {
        const maxRight = Math.max(220, Math.min(540, window.innerWidth - savedLayout.leftW - 260));
        savedLayout.rightW = Math.max(220, Math.min(maxRight, savedLayout.rightW - dx));
        applyLayoutVars();
    },
    () => {
        savedLayout.rightW = LAYOUT_DEFAULTS.rightW;
        applyLayoutVars();
    },
);
bindSash(
    $('sashFx'),
    'y',
    (dy) => {
        savedLayout.fxH = Math.max(32, Math.min(280, savedLayout.fxH + dy));
        applyLayoutVars();
    },
    () => {
        savedLayout.fxH = LAYOUT_DEFAULTS.fxH;
        applyLayoutVars();
    },
);
applyLayoutVars();

function setFxExpanded(expanded) {
    savedLayout.fxH = expanded ? Math.max(96, savedLayout.fxH > 40 ? savedLayout.fxH : 96) : LAYOUT_DEFAULTS.fxH;
    applyLayoutVars();
    persistLayout();
}
$('btnExpandFx').addEventListener('click', () => setFxExpanded(!fxExpanded));
$('btnApplyFx').addEventListener('click', () => applyFormulaBar());
$('fxInput').addEventListener('input', () => setFxDirty(true));
$('fxInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey || (!fxExpanded && !e.shiftKey))) {
        e.preventDefault();
        applyFormulaBar();
    } else if (e.key === 'Enter' && !fxExpanded && e.shiftKey) {
        setFxExpanded(true);
    } else if (e.key === 'Escape') {
        e.preventDefault();
        setFxDirty(false);
        syncFormulaBar();
        $('fxInput').blur();
    }
});
document.querySelectorAll('[data-step]').forEach((btn) => {
    btn.addEventListener('click', () => {
        if (!state?.selectedQuery) return;
        const steps = state.selectedQuery.steps || [];
        const afterStepIndex =
            selectedStepIndex >= 0 && selectedStepIndex < steps.length ? selectedStepIndex : steps.length - 1;
        confirmDiscardIfDirty(() =>
            vscode.postMessage({
                type: 'applyStepMutation',
                queryName: state.selectedQuery.name,
                op: 'addQuickStep',
                template: btn.getAttribute('data-step'),
                afterStepIndex,
                autoRefreshPreview,
                maxRows: previewMaxRows,
            }),
        );
    });
});
window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        if (
            document.activeElement === $('fxInput') &&
            state?.selectedQuery?.steps?.[selectedStepIndex] &&
            $('fxInput').value !== state.selectedQuery.steps[selectedStepIndex].expression
        ) {
            applyFormulaBar();
        } else {
            saveCurrent();
        }
    }
});

window.addEventListener('message', (event) => {
    const msg = event.data;
    if (msg.type === 'previewResult') {
        previewLoading = false;
        clearError();
        if (state) {
            state.preview = msg.preview;
            state.statusMessage = msg.statusMessage;
        }
        if (msg.activateTab === 'preview' && activeTab !== 'preview') {
            activeTab = 'preview';
            document.querySelectorAll('.tab').forEach((t) => {
                const isAct = t.getAttribute('data-tab') === activeTab;
                t.classList.toggle('active', isAct);
                t.setAttribute('aria-selected', isAct ? 'true' : 'false');
            });
        }
        updateRibbonState();
        renderCenter();
        renderSettings();
        setStatus(msg.statusMessage || '');
    } else if (msg.type === 'state') {
        const prevName = lastQueryName;
        state = msg.payload;
        previewLoading = false;
        clearError();
        const currName = state.selectedQuery ? state.selectedQuery.name : null;
        if (currName !== prevName) {
            previewRowFilter = '';
            sortColIdx = -1;
            sortDir = 1;
            lastDiagnostics = [];
        }
        lastQueryName = currName;
        hasLiveDiagnostics = false;
        const tabCode = $('tabCode');
        if (tabCode) {
            const dc = state.diagnosticCount || 0;
            const mFormulaTab = i18n('tabMFormula', 'M Formula');
            tabCode.textContent = dc > 0 ? mFormulaTab + ' (' + dc + ')' : mFormulaTab;
        }
        draftFormula = state.selectedQuery ? state.selectedQuery.formula : '';
        setDirty(false);
        if (typeof state.focusStepIndex === 'number') {
            selectedStepIndex = state.focusStepIndex;
        } else if (currName !== prevName) {
            selectedStepIndex = state.selectedQuery ? state.selectedQuery.steps.length - 1 : -1;
        } else if (state.selectedQuery && selectedStepIndex >= state.selectedQuery.steps.length) {
            selectedStepIndex = state.selectedQuery.steps.length - 1;
        }
        if (state.activateTab) {
            activeTab = state.activateTab;
            document.querySelectorAll('.tab').forEach((x) => {
                const isAct = x.getAttribute('data-tab') === activeTab;
                x.classList.toggle('active', isAct);
                x.setAttribute('aria-selected', isAct ? 'true' : 'false');
            });
        }
        $('workbookLabel').textContent = state.fileName;
        if (state.statusMessage) setStatus(state.statusMessage);
        else
            setStatus(
                state.selectedQuery ? 'Editing "' + state.selectedQuery.name + '"' : i18n('readyStatus', 'Ready'),
            );
        updateRibbonState();
        renderQueries();
        syncFormulaBar();
        renderCenter();
        renderSettings();
    } else if (msg.type === 'previewLoading') {
        previewLoading = true;
        previewLoadingStep = msg.stepName || '';
        updateRibbonState();
        setStatus(
            'Evaluating "' +
                msg.queryName +
                '"' +
                (previewLoadingStep ? ' @ step "' + previewLoadingStep + '"' : '') +
                ' in Excel...',
        );
        if (activeTab === 'preview') renderCenter();
    } else if (msg.type === 'previewDone') {
        previewLoading = false;
        previewLoadingStep = '';
        updateRibbonState();
        if (msg.statusMessage) setStatus(msg.statusMessage);
        if (activeTab === 'preview') renderCenter();
    } else if (msg.type === 'status') {
        if (msg.message) setStatus(msg.message);
    } else if (msg.type === 'diagnostics') {
        hasLiveDiagnostics = true;
        lastDiagnostics = msg.diagnostics || [];
        const tabCode = $('tabCode');
        if (tabCode) {
            const mFormulaTab = i18n('tabMFormula', 'M Formula');
            tabCode.textContent =
                lastDiagnostics.length > 0 ? mFormulaTab + ' (' + lastDiagnostics.length + ')' : mFormulaTab;
        }
        renderDiagnosticsPanel();
    } else if (msg.type === 'confirmDiscardResult') {
        const cb = pendingConfirms.get(msg.requestId);
        pendingConfirms.delete(msg.requestId);
        if (typeof cb === 'function') cb(msg.choice);
    } else if (msg.type === 'saveResult') {
        const cb = pendingSaves.get(msg.saveId);
        pendingSaves.delete(msg.saveId);
        if (typeof cb === 'function' && msg.ok) cb();
    } else if (msg.type === 'formatted') {
        const changed = msg.formula !== draftFormula;
        draftFormula = msg.formula;
        const ta = $('codeEditor');
        if (ta) ta.value = msg.formula;
        if (changed) {
            setDirty(true);
            setStatus(i18n('formattedStatus', 'Formatted M code (Ctrl+S to save).'));
        } else {
            setStatus(i18n('alreadyFormattedStatus', 'M code is already formatted.'));
        }
        scheduleDiagnostics(draftFormula);
    } else if (msg.type === 'i18n') {
        applyI18n(msg);
    } else if (msg.type === 'error') {
        previewLoading = false;
        updateRibbonState();
        showError(msg.message);
    }
});

function applyI18n(msg) {
    const prevI18n = I18N;
    if (msg.lang) document.documentElement.lang = msg.lang;
    if (msg.dir) document.documentElement.dir = msg.dir;
    if (msg.htmlTitle) document.title = msg.htmlTitle;
    I18N = msg.i18n || I18N;

    const ribbon = document.querySelector('.ribbon');
    if (ribbon) ribbon.setAttribute('aria-label', i18n('ribbonAria', 'Power Query actions'));
    if ($('btnNewQuery')) $('btnNewQuery').textContent = i18n('addQuery', '+ Query');
    if ($('btnNewDbQuery')) $('btnNewDbQuery').textContent = i18n('addDatabase', '+ Database');
    if ($('btnNewParam')) $('btnNewParam').textContent = i18n('addParameter', '+ Parameter');
    if ($('btnNewGroup')) $('btnNewGroup').textContent = i18n('addGroup', '+ Group');

    const stepLabels = {
        filter: ['stepFilter', 'Filter'],
        addColumn: ['stepAddColumn', 'Add Column'],
        selectCols: ['stepChooseCols', 'Choose Cols'],
        removeCols: ['stepRemoveCols', 'Remove Cols'],
        sort: ['stepSort', 'Sort'],
        group: ['stepGroupBy', 'Group By'],
        changeType: ['stepChangeType', 'Change Type'],
        custom: ['stepCustom', '+ Custom Step'],
    };
    document.querySelectorAll('[data-step]').forEach((btn) => {
        const entry = stepLabels[btn.getAttribute('data-step')];
        if (entry) btn.textContent = i18n(entry[0], entry[1]);
    });

    if ($('btnPreview')) $('btnPreview').textContent = i18n('queryExcel', 'Query Excel');
    if ($('btnOpenCode')) $('btnOpenCode').textContent = i18n('openMCode', 'Open M Code (IntelliSense)');
    updateDirtyIndicator();
    if ($('btnRefresh')) $('btnRefresh').textContent = i18n('refresh', 'Refresh');
    if ($('btnCloseError')) $('btnCloseError').setAttribute('aria-label', i18n('dismissErrorAria', 'Dismiss error'));

    const fxIn = $('fxInput');
    if (fxIn) {
        fxIn.setAttribute('aria-label', i18n('fxInputAria', 'Step M expression'));
        fxIn.setAttribute(
            'placeholder',
            i18n(
                'fxPlaceholder',
                'Select an Applied Step to edit its M expression (Enter to apply, Shift+Enter for newline, Esc to revert)...',
            ),
        );
    }
    const btnExpFx = $('btnExpandFx');
    if (btnExpFx) {
        btnExpFx.setAttribute('title', i18n('expandFxTitle', 'Expand or collapse multi-line formula bar'));
        btnExpFx.setAttribute('aria-label', i18n('expandFxAria', 'Toggle multi-line formula bar'));
    }
    if ($('btnApplyFx')) $('btnApplyFx').textContent = i18n('applyStep', 'Apply Step');

    const qHdr = document.querySelector('.pane-queries .pane-header span:first-child');
    if (qHdr) qHdr.textContent = i18n('queriesHeading', 'Queries');
    const qSearch = $('querySearch');
    if (qSearch) {
        qSearch.setAttribute('aria-label', i18n('filterQueriesAria', 'Filter queries'));
        qSearch.setAttribute('placeholder', i18n('filterQueriesPlaceholder', 'Filter queries...'));
    }
    if ($('queriesList'))
        $('queriesList').setAttribute('aria-label', i18n('queriesListAria', 'Workbook Power Queries'));

    const tabsBar = document.querySelector('.tabs');
    if (tabsBar) tabsBar.setAttribute('aria-label', i18n('tabsAria', 'Query views'));
    const tabPreview = document.querySelector('[data-tab="preview"]');
    if (tabPreview) tabPreview.textContent = i18n('tabDataPreview', 'Data Preview');
    const tabDeps = document.querySelector('[data-tab="deps"]');
    if (tabDeps) tabDeps.textContent = i18n('tabDependencies', 'Dependencies');
    const tabCode = $('tabCode');
    if (tabCode) {
        const dc = hasLiveDiagnostics ? lastDiagnostics.length : state ? state.diagnosticCount || 0 : 0;
        const mFormulaTab = i18n('tabMFormula', 'M Formula');
        tabCode.textContent = dc > 0 ? mFormulaTab + ' (' + dc + ')' : mFormulaTab;
    }

    const sHdr = document.querySelector('.pane-settings > .pane-header span');
    if (sHdr) sHdr.textContent = i18n('querySettingsHeading', 'Query Settings');

    if ($('sashFx')) {
        $('sashFx').setAttribute('aria-label', i18n('sashFxAria', 'Resize formula bar'));
        $('sashFx').setAttribute('title', i18n('sashFxTitle', 'Drag to resize formula bar (double-click to reset)'));
    }
    if ($('sashLeft')) {
        $('sashLeft').setAttribute('aria-label', i18n('sashLeftAria', 'Resize Queries sidebar'));
        $('sashLeft').setAttribute(
            'title',
            i18n('sashLeftTitle', 'Drag to resize Queries sidebar (double-click to reset)'),
        );
    }
    if ($('sashRight')) {
        $('sashRight').setAttribute('aria-label', i18n('sashRightAria', 'Resize Query Settings panel'));
        $('sashRight').setAttribute(
            'title',
            i18n('sashRightTitle', 'Drag to resize Query Settings panel (double-click to reset)'),
        );
    }
    if ($('sashDiag')) {
        $('sashDiag').setAttribute('aria-label', i18n('sashDiagAria', 'Resize diagnostics panel'));
        $('sashDiag').setAttribute(
            'title',
            i18n('sashDiagTitle', 'Drag to resize diagnostics panel (double-click to reset)'),
        );
    }

    const statusEl = $('statusText');
    if (statusEl) {
        const curStatus = statusEl.textContent || '';
        const knownStatusKeys = [
            ['loadingStatus', 'Loading Power Queries...'],
            ['readyStatus', 'Ready'],
            ['refreshedFromWorkbook', 'Refreshed from workbook.'],
            ['unsavedChangesStatus', 'Unsaved changes (Ctrl+S to save).'],
            ['formattedStatus', 'Formatted M code (Ctrl+S to save).'],
            ['alreadyFormattedStatus', 'M code is already formatted.'],
            ['previewComplete', 'Preview complete.'],
            ['previewCancelled', 'Preview cancelled.'],
        ];
        if (!state) {
            setStatus(i18n('loadingStatus', 'Loading Power Queries...'));
        } else {
            for (const [sk, fb] of knownStatusKeys) {
                if (curStatus === (prevI18n[sk] || fb) || curStatus === fb) {
                    setStatus(i18n(sk, fb));
                    break;
                }
            }
        }
    }

    const qList = $('queriesList');
    const prevQScroll = qList ? qList.scrollTop : 0;
    renderQueries();
    if (qList) qList.scrollTop = prevQScroll;

    if (activeTab === 'code' && $('codeEditor')) {
        if ($('btnFormatM')) $('btnFormatM').textContent = i18n('formatM', 'Format M');
        if ($('btnJumpCode'))
            $('btnJumpCode').textContent = i18n('openInVsCodeEditor', 'Open in VS Code Editor (Full IntelliSense)');
        renderDiagnosticsPanel();
    } else {
        const prevFilterEl = $('previewFilterInput');
        const filterFocused = prevFilterEl && document.activeElement === prevFilterEl;
        const filterStart = filterFocused ? prevFilterEl.selectionStart : null;
        const filterEnd = filterFocused ? prevFilterEl.selectionEnd : null;
        renderCenter();
        const nextFilterEl = $('previewFilterInput');
        if (filterFocused && nextFilterEl) {
            nextFilterEl.focus();
            if (typeof filterStart === 'number' && typeof filterEnd === 'number') {
                try {
                    nextFilterEl.setSelectionRange(filterStart, filterEnd);
                } catch {}
            }
        }
    }

    const prevDescEl = $('propDesc');
    const hadDesc = !!prevDescEl;
    const savedDescVal = prevDescEl ? prevDescEl.value : null;
    const descFocused = prevDescEl && document.activeElement === prevDescEl;
    const descSelStart = descFocused ? prevDescEl.selectionStart : null;
    const descSelEnd = descFocused ? prevDescEl.selectionEnd : null;
    const descScrollTop = prevDescEl ? prevDescEl.scrollTop : 0;
    const prevNameEl = $('propName');
    const nameFocused = prevNameEl && document.activeElement === prevNameEl;
    const savedNameVal = nameFocused ? prevNameEl.value : null;
    const nameSelStart = nameFocused ? prevNameEl.selectionStart : null;
    const nameSelEnd = nameFocused ? prevNameEl.selectionEnd : null;
    const prevGroupEl = $('propGroup');
    const savedGroupVal = prevGroupEl ? prevGroupEl.value : null;
    const prevPrivEl = $('propPrivate');
    const savedPrivChecked = prevPrivEl ? prevPrivEl.checked : null;
    const settingsPaneEl = $('settingsPane');
    const prevSettingsScroll = settingsPaneEl ? settingsPaneEl.scrollTop : 0;

    renderSettings();

    const nextDescEl = $('propDesc');
    if (hadDesc && nextDescEl && savedDescVal !== null) {
        nextDescEl.value = savedDescVal;
        nextDescEl.scrollTop = descScrollTop;
        if (descFocused) {
            nextDescEl.focus();
            if (typeof descSelStart === 'number' && typeof descSelEnd === 'number') {
                try {
                    nextDescEl.setSelectionRange(descSelStart, descSelEnd);
                } catch {}
            }
        }
    }
    const nextNameEl = $('propName');
    if (nameFocused && nextNameEl) {
        if (savedNameVal !== null) nextNameEl.value = savedNameVal;
        nextNameEl.focus();
        if (typeof nameSelStart === 'number' && typeof nameSelEnd === 'number') {
            try {
                nextNameEl.setSelectionRange(nameSelStart, nameSelEnd);
            } catch {}
        }
    }
    if (savedGroupVal !== null && $('propGroup')) {
        $('propGroup').value = savedGroupVal;
    }
    if (savedPrivChecked !== null && $('propPrivate')) {
        $('propPrivate').checked = savedPrivChecked;
    }
    if (settingsPaneEl) {
        settingsPaneEl.scrollTop = prevSettingsScroll;
    }
}

vscode.postMessage({ type: 'ready' });
