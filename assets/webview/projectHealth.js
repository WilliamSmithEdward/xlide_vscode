const vscode = acquireVsCodeApi();
const t = xlideWebview.createI18n();
const store = xlideWebview.createStateStore(vscode);
let model = xlideWebview.readJson('xlide-model', {
    activeLanguage: 'en',
    projectName: '',
    canRefresh: false,
    canFixOptionExplicit: false,
    stats: {
        procedureCount: 0,
        highRiskCount: 0,
        warningCount: 0,
        okCount: 0,
        missingOptionExplicitCount: 0,
        averageComplexity: 0,
        averageComplexityLabel: '0.0',
    },
    modules: [],
    missingOptionExplicit: [],
    procedures: [],
});

const validRatings = new Set(['all', 'high', 'warn', 'ok']);
const validSortKeys = new Set(['module', 'procedure', 'line', 'complexity', 'maxNesting', 'loc', 'params', 'rating']);
const defaultDescSortKeys = new Set(['complexity', 'maxNesting', 'loc', 'params', 'rating']);
const ratingRank = { ok: 0, warn: 1, high: 2 };

let activeRating = 'all';
let activeModule = 'all';
let searchQuery = '';
let sortKey = 'complexity';
let sortDirection = 'desc';
let refreshRunning = false;
let fixRunning = false;

const projectNameEl = document.getElementById('projectName');
const refreshBtn = document.getElementById('refreshBtn');
const copyMarkdownBtn = document.getElementById('copyMarkdownBtn');
const copyCsvBtn = document.getElementById('copyCsvBtn');
const statsSection = document.getElementById('statsSection');
const missingSection = document.getElementById('missingOptionExplicitSection');
const missingBannerTitle = document.getElementById('missingBannerTitle');
const missingModulesList = document.getElementById('missingModulesList');
const fixOptionExplicitBtn = document.getElementById('fixOptionExplicitBtn');
const ratingFiltersEl = document.getElementById('ratingFilters');
const moduleFilterEl = document.getElementById('moduleFilter');
const searchInputEl = document.getElementById('searchInput');
const visibleCountEl = document.getElementById('visibleCount');
const tableEl = document.getElementById('proceduresTable');
const sortHeaders = Array.from(document.querySelectorAll('[data-sort]'));
let rows = Array.from(document.querySelectorAll('.procRow'));
let textCollator = createCollator(model.activeLanguage);

function createCollator(lang) {
    try {
        return lang
            ? new Intl.Collator(lang, { sensitivity: 'base' })
            : new Intl.Collator(undefined, { sensitivity: 'base' });
    } catch {
        return new Intl.Collator(undefined, { sensitivity: 'base' });
    }
}

function notifyToast(message) {
    if (typeof window.showToast === 'function' && message) {
        window.showToast(message);
    }
}

function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) {
        node.className = className;
    }
    if (text !== undefined) {
        node.textContent = text;
    }
    return node;
}

function persistState() {
    store.patch({
        activeRating,
        activeModule,
        searchQuery,
        sortKey,
        sortDirection,
        tableScrollTop: tableEl?.scrollTop ?? 0,
        tableScrollLeft: tableEl?.scrollLeft ?? 0,
    });
}

const savedState = store.get();
if (savedState && typeof savedState === 'object') {
    if (typeof savedState.activeRating === 'string' && validRatings.has(savedState.activeRating)) {
        activeRating = savedState.activeRating;
    }
    if (typeof savedState.activeModule === 'string') {
        const exists =
            savedState.activeModule === 'all' ||
            (Array.isArray(model.modules) && model.modules.includes(savedState.activeModule));
        activeModule = exists ? savedState.activeModule : 'all';
    }
    if (typeof savedState.searchQuery === 'string') {
        searchQuery = savedState.searchQuery;
    }
    if (typeof savedState.sortKey === 'string' && validSortKeys.has(savedState.sortKey)) {
        sortKey = savedState.sortKey;
    }
    if (savedState.sortDirection === 'asc' || savedState.sortDirection === 'desc') {
        sortDirection = savedState.sortDirection;
    }
}

function ratingLabel(rating) {
    if (rating === 'high') {
        return t('ratingHigh');
    }
    if (rating === 'warn') {
        return t('ratingWarn');
    }
    return t('ratingOk');
}

function syncBusyButtons() {
    if (refreshBtn) {
        refreshBtn.disabled = refreshRunning || !model.canRefresh;
        refreshBtn.textContent = refreshRunning ? t('refreshing') : t('refresh');
        refreshBtn.setAttribute('aria-busy', String(refreshRunning));
    }
    if (fixOptionExplicitBtn) {
        const hasMissing = Array.isArray(model.missingOptionExplicit) && model.missingOptionExplicit.length > 0;
        fixOptionExplicitBtn.disabled = fixRunning || !model.canFixOptionExplicit || !hasMissing;
        fixOptionExplicitBtn.textContent = fixRunning ? t('fixing') : t('fixButton');
        fixOptionExplicitBtn.setAttribute('aria-busy', String(fixRunning));
    }
}

function renderStats() {
    if (!statsSection) {
        return;
    }
    const stats = model.stats || {};
    statsSection.textContent = '';
    const items = [
        [String(stats.procedureCount ?? 0), t('statProcedures'), ''],
        [String(stats.highRiskCount ?? 0), t('statHighRisk'), (stats.highRiskCount ?? 0) > 0 ? 'danger' : ''],
        [String(stats.warningCount ?? 0), t('statWarnings'), (stats.warningCount ?? 0) > 0 ? 'warn' : ''],
        [
            String(stats.missingOptionExplicitCount ?? 0),
            t('statMissingOptionExplicit'),
            (stats.missingOptionExplicitCount ?? 0) > 0 ? 'warn' : '',
        ],
        [String(stats.averageComplexityLabel ?? '0.0'), t('statAverageComplexity'), ''],
    ];
    for (const [value, label, variant] of items) {
        const stat = el('div', 'stat');
        if (variant === 'danger') {
            stat.setAttribute('data-sf', 'xlide-stat danger');
        } else if (variant === 'warn') {
            stat.setAttribute('data-sf', 'xlide-stat warn');
        } else {
            stat.setAttribute('data-sf', 'xlide-stat');
        }
        const strong = el('strong', undefined, value);
        strong.setAttribute('data-sf', '@value');
        const span = el('span', undefined, label);
        span.setAttribute('data-sf', '@label');
        stat.appendChild(strong);
        stat.appendChild(span);
        statsSection.appendChild(stat);
    }
}

function renderMissingOptionExplicit() {
    if (!missingSection || !missingModulesList || !missingBannerTitle) {
        return;
    }
    const missing = Array.isArray(model.missingOptionExplicit) ? model.missingOptionExplicit : [];
    missingSection.hidden = missing.length === 0;
    missingBannerTitle.textContent = t('missingBannerTitle', { count: missing.length });
    missingModulesList.textContent = '';
    for (const item of missing) {
        const modName = typeof item === 'string' ? item : item.module;
        const badge = el('button', 'moduleBadge', modName);
        badge.setAttribute('data-sf', 'xlide-btn compact');
        badge.type = 'button';
        badge.dataset.openModule = modName;
        badge.dataset.openLine = '1';
        badge.title = t('openModuleTitle', { module: modName });
        missingModulesList.appendChild(badge);
    }
}

function renderRatingFilters() {
    if (!ratingFiltersEl) {
        return;
    }
    const stats = model.stats || {};
    const defs = [
        ['all', t('filterAll'), stats.procedureCount ?? 0],
        ['high', t('filterHigh'), stats.highRiskCount ?? 0],
        ['warn', t('filterWarn'), stats.warningCount ?? 0],
        ['ok', t('filterOk'), stats.okCount ?? 0],
    ];
    ratingFiltersEl.textContent = '';
    for (const [id, label, count] of defs) {
        const btn = el('button');
        btn.setAttribute('data-sf', 'xlide-btn pill');
        btn.type = 'button';
        btn.dataset.ratingFilter = id;
        btn.setAttribute('aria-pressed', activeRating === id ? 'true' : 'false');
        btn.appendChild(el('span', undefined, label));
        btn.appendChild(el('span', 'filterCount', String(count)));
        ratingFiltersEl.appendChild(btn);
    }
}

function renderModuleDropdown() {
    if (!moduleFilterEl) {
        return;
    }
    const modules = Array.isArray(model.modules) ? model.modules : [];
    if (activeModule !== 'all' && !modules.includes(activeModule)) {
        activeModule = 'all';
    }
    moduleFilterEl.textContent = '';
    const allOpt = el('option', undefined, t('allModules'));
    allOpt.value = 'all';
    moduleFilterEl.appendChild(allOpt);
    for (const modName of modules) {
        const opt = el('option', undefined, modName);
        opt.value = modName;
        moduleFilterEl.appendChild(opt);
    }
    moduleFilterEl.value = activeModule;
}

function buildProcedureRow(proc) {
    const btn = el('button', 'procRow');
    btn.type = 'button';
    btn.setAttribute('role', 'row');
    btn.dataset.openProcedure = 'yes';
    btn.dataset.module = proc.module;
    btn.dataset.procedure = proc.procedure;
    btn.dataset.line = String(proc.line);
    btn.dataset.complexity = String(proc.complexity);
    btn.dataset.maxNesting = String(proc.maxNesting);
    btn.dataset.loc = String(proc.loc);
    btn.dataset.params = String(proc.params);
    btn.dataset.rating = proc.rating;

    const moduleCell = el('span', 'cell moduleCell', proc.module);
    moduleCell.setAttribute('role', 'cell');
    const procCell = el('span', 'cell procCell', proc.procedure);
    procCell.setAttribute('role', 'cell');
    const lineCell = el('span', 'cell numCell', String(proc.line));
    lineCell.setAttribute('role', 'cell');
    const complexityCell = el('span', 'cell numCell complexityCell', String(proc.complexity));
    complexityCell.setAttribute('role', 'cell');
    const nestingCell = el('span', 'cell numCell', String(proc.maxNesting));
    nestingCell.setAttribute('role', 'cell');
    const locCell = el('span', 'cell numCell', String(proc.loc));
    locCell.setAttribute('role', 'cell');
    const paramsCell = el('span', 'cell numCell', String(proc.params));
    paramsCell.setAttribute('role', 'cell');
    const ratingCell = el('span', 'cell ratingCell');
    ratingCell.setAttribute('role', 'cell');
    const ratingBadge = el('span', undefined, ratingLabel(proc.rating));
    if (proc.rating === 'high') {
        ratingBadge.setAttribute('data-sf', 'xlide-badge pill error');
    } else if (proc.rating === 'warn') {
        ratingBadge.setAttribute('data-sf', 'xlide-badge pill warn');
    } else {
        ratingBadge.setAttribute('data-sf', 'xlide-badge pill success');
    }
    ratingCell.appendChild(ratingBadge);

    btn.appendChild(moduleCell);
    btn.appendChild(procCell);
    btn.appendChild(lineCell);
    btn.appendChild(complexityCell);
    btn.appendChild(nestingCell);
    btn.appendChild(locCell);
    btn.appendChild(paramsCell);
    btn.appendChild(ratingCell);
    return btn;
}

function renderRows() {
    if (!tableEl) {
        return;
    }
    for (const row of rows) {
        row.remove();
    }
    for (const emptyNode of tableEl.querySelectorAll('.empty')) {
        emptyNode.remove();
    }
    const procedures = Array.isArray(model.procedures) ? model.procedures : [];
    rows = procedures.map(buildProcedureRow);
    if (rows.length === 0) {
        const empty = el('div', 'empty noDataEmpty', t('emptyNoProcedures'));
        empty.setAttribute('data-sf', 'xlide-empty');
        tableEl.appendChild(empty);
        return;
    }
    const frag = document.createDocumentFragment();
    for (const row of rows) {
        frag.appendChild(row);
    }
    tableEl.appendChild(frag);
}

function compareNumber(left, right) {
    return left === right ? 0 : left < right ? -1 : 1;
}

function compareText(left, right) {
    return textCollator.compare(String(left ?? ''), String(right ?? ''));
}

function compareTieBreaker(left, right) {
    return (
        compareNumber(Number(right.dataset.complexity), Number(left.dataset.complexity)) ||
        compareNumber(Number(right.dataset.maxNesting), Number(left.dataset.maxNesting)) ||
        compareNumber(Number(right.dataset.loc), Number(left.dataset.loc)) ||
        compareText(left.dataset.module, right.dataset.module) ||
        compareText(left.dataset.procedure, right.dataset.procedure) ||
        compareNumber(Number(left.dataset.line), Number(right.dataset.line))
    );
}

function compareRows(left, right, key) {
    if (key === 'module') {
        return compareText(left.dataset.module, right.dataset.module) || compareTieBreaker(left, right);
    }
    if (key === 'procedure') {
        return compareText(left.dataset.procedure, right.dataset.procedure) || compareTieBreaker(left, right);
    }
    if (key === 'line') {
        return compareNumber(Number(left.dataset.line), Number(right.dataset.line)) || compareTieBreaker(left, right);
    }
    if (key === 'complexity') {
        return (
            compareNumber(Number(left.dataset.complexity), Number(right.dataset.complexity)) ||
            compareTieBreaker(left, right)
        );
    }
    if (key === 'maxNesting') {
        return (
            compareNumber(Number(left.dataset.maxNesting), Number(right.dataset.maxNesting)) ||
            compareTieBreaker(left, right)
        );
    }
    if (key === 'loc') {
        return compareNumber(Number(left.dataset.loc), Number(right.dataset.loc)) || compareTieBreaker(left, right);
    }
    if (key === 'params') {
        return (
            compareNumber(Number(left.dataset.params), Number(right.dataset.params)) || compareTieBreaker(left, right)
        );
    }
    if (key === 'rating') {
        return (
            compareNumber(ratingRank[left.dataset.rating] ?? 0, ratingRank[right.dataset.rating] ?? 0) ||
            compareTieBreaker(left, right)
        );
    }
    return compareTieBreaker(left, right);
}

function sortRows() {
    if (!tableEl || rows.length === 0) {
        return;
    }
    const factor = sortDirection === 'asc' ? 1 : -1;
    rows.sort((left, right) => factor * compareRows(left, right, sortKey));
    const frag = document.createDocumentFragment();
    for (const row of rows) {
        frag.appendChild(row);
    }
    const filterEmpty = tableEl.querySelector('.filterEmpty');
    if (filterEmpty) {
        tableEl.insertBefore(frag, filterEmpty);
    } else {
        tableEl.appendChild(frag);
    }
}

function syncSortHeaders() {
    for (const header of sortHeaders) {
        const active = header.dataset.sort === sortKey;
        const sortValue = active ? (sortDirection === 'asc' ? 'ascending' : 'descending') : 'none';
        const label = header.dataset.sortLabel || header.textContent?.trim() || '';
        header.setAttribute('aria-sort', sortValue);
        if (active) {
            header.title = sortDirection === 'asc' ? t('sortAscTitle', { label }) : t('sortDescTitle', { label });
        } else {
            header.title = t('sortBy', { label });
        }
    }
}

function syncRatingFilterButtons() {
    for (const btn of document.querySelectorAll('[data-rating-filter]')) {
        const active = btn.dataset.ratingFilter === activeRating;
        btn.setAttribute('aria-pressed', active ? 'true' : 'false');
    }
}

function updateVisibleRows() {
    const query = searchQuery.trim().toLowerCase();
    let shown = 0;
    for (const row of rows) {
        const ratingMatch = activeRating === 'all' || row.dataset.rating === activeRating;
        const moduleMatch = activeModule === 'all' || row.dataset.module === activeModule;
        let queryMatch = true;
        if (query) {
            const mod = String(row.dataset.module ?? '').toLowerCase();
            const proc = String(row.dataset.procedure ?? '').toLowerCase();
            queryMatch = mod.includes(query) || proc.includes(query) || `${mod}.${proc}`.includes(query);
        }
        const visible = ratingMatch && moduleMatch && queryMatch;
        row.hidden = !visible;
        if (visible) {
            shown += 1;
        }
    }

    if (visibleCountEl) {
        visibleCountEl.textContent = t('visibleCount', { shown, total: rows.length });
    }

    if (tableEl) {
        let filterEmpty = tableEl.querySelector('.filterEmpty');
        const allFilteredOut = rows.length > 0 && shown === 0;
        if (allFilteredOut) {
            if (!filterEmpty) {
                filterEmpty = el('div', 'empty filterEmpty', t('emptyFiltered'));
                filterEmpty.setAttribute('data-sf', 'xlide-empty');
                tableEl.appendChild(filterEmpty);
            }
            filterEmpty.hidden = false;
        } else if (filterEmpty) {
            filterEmpty.hidden = true;
        }
    }
}

function applyModel(next) {
    const switchedProject = Boolean(next && next.projectName && next.projectName !== model.projectName);
    model = next;
    textCollator = createCollator(model.activeLanguage);
    if (switchedProject) {
        activeRating = 'all';
        activeModule = 'all';
        searchQuery = '';
        if (searchInputEl) {
            searchInputEl.value = '';
        }
    }
    if (projectNameEl) {
        projectNameEl.textContent = model.projectName ?? '';
    }
    syncBusyButtons();
    renderStats();
    renderMissingOptionExplicit();
    renderRatingFilters();
    renderModuleDropdown();
    renderRows();
    sortRows();
    syncSortHeaders();
    updateVisibleRows();
    persistState();
}

document.addEventListener('click', (event) => {
    const ratingBtn = event.target.closest?.('[data-rating-filter]');
    if (ratingBtn) {
        const nextRating = ratingBtn.dataset.ratingFilter;
        if (nextRating && validRatings.has(nextRating)) {
            activeRating = nextRating;
            syncRatingFilterButtons();
            updateVisibleRows();
            persistState();
        }
        return;
    }

    const sortBtn = event.target.closest?.('[data-sort]');
    if (sortBtn) {
        const nextKey = sortBtn.dataset.sort;
        if (nextKey && validSortKeys.has(nextKey)) {
            if (sortKey === nextKey) {
                sortDirection = sortDirection === 'asc' ? 'desc' : 'asc';
            } else {
                sortKey = nextKey;
                sortDirection = defaultDescSortKeys.has(nextKey) ? 'desc' : 'asc';
            }
            sortRows();
            syncSortHeaders();
            updateVisibleRows();
            persistState();
        }
        return;
    }

    const moduleBadge = event.target.closest?.('[data-open-module]');
    if (moduleBadge) {
        const moduleName = moduleBadge.dataset.openModule;
        const line = Number(moduleBadge.dataset.openLine) || 1;
        if (moduleName) {
            vscode.postMessage({ type: 'openProcedure', moduleName, line });
        }
        return;
    }

    const procRow = event.target.closest?.('[data-open-procedure]');
    if (procRow) {
        const moduleName = procRow.dataset.module;
        const line = Number(procRow.dataset.line) || 1;
        if (moduleName) {
            vscode.postMessage({ type: 'openProcedure', moduleName, line });
        }
    }
});

moduleFilterEl?.addEventListener('change', () => {
    activeModule = moduleFilterEl.value || 'all';
    updateVisibleRows();
    persistState();
});

searchInputEl?.addEventListener('input', () => {
    searchQuery = searchInputEl.value ?? '';
    updateVisibleRows();
    persistState();
});

refreshBtn?.addEventListener('click', () => {
    if (refreshRunning || !model.canRefresh) {
        return;
    }
    refreshRunning = true;
    syncBusyButtons();
    vscode.postMessage({ type: 'refresh' });
});

copyMarkdownBtn?.addEventListener('click', () => {
    vscode.postMessage({ type: 'copyReport', format: 'markdown' });
});

copyCsvBtn?.addEventListener('click', () => {
    vscode.postMessage({ type: 'copyReport', format: 'csv' });
});

fixOptionExplicitBtn?.addEventListener('click', () => {
    if (fixRunning || !model.canFixOptionExplicit) {
        return;
    }
    fixRunning = true;
    syncBusyButtons();
    vscode.postMessage({ type: 'fixOptionExplicit' });
});

window.addEventListener('message', (event) => {
    const data = event.data;
    if (!data || typeof data !== 'object') {
        return;
    }
    if (data.type === 'model' && data.model) {
        applyModel(data.model);
    } else if (data.type === 'busy') {
        if (data.action === 'refresh') {
            refreshRunning = data.running === true;
        } else if (data.action === 'fixOptionExplicit') {
            fixRunning = data.running === true;
        }
        syncBusyButtons();
    } else if (data.type === 'toast') {
        notifyToast(data.message);
    } else if (data.type === 'error') {
        notifyToast(data.error || t('toastActionFailed'));
    }
});

if (moduleFilterEl) {
    moduleFilterEl.value = activeModule;
}
if (searchInputEl) {
    searchInputEl.value = searchQuery;
}

syncBusyButtons();
syncRatingFilterButtons();
sortRows();
syncSortHeaders();
updateVisibleRows();

if (savedState && typeof savedState === 'object') {
    xlideWebview.restoreScroll([{ el: tableEl, top: savedState.tableScrollTop, left: savedState.tableScrollLeft }]);
}

tableEl?.addEventListener(
    'scroll',
    () => {
        persistState();
    },
    { passive: true },
);
