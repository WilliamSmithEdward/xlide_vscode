(function () {
    'use strict';

    const vscode = acquireVsCodeApi();
    const t = xlideWebview.createI18n();
    const store = xlideWebview.createStateStore(vscode);

    let model = xlideWebview.readJson('xlide-data', {
        activeLanguage: 'en',
        canRefresh: false,
        defaultLibraryId: 'excel',
        libraries: [],
    });

    const MAX_RENDERED_TYPES = 400;
    const VALID_KIND_FILTERS = new Set(['all', 'classes', 'enums', 'types']);

    const TYPE_KIND_BADGE = {
        class: { tag: 'CLS', tone: 'info', i18nKey: 'kindClass' },
        module: { tag: 'MOD', tone: 'neutral', i18nKey: 'kindModule' },
        document: { tag: 'DOC', tone: 'info', i18nKey: 'kindDocument' },
        userform: { tag: 'FRM', tone: 'info', i18nKey: 'kindUserform' },
        enum: { tag: 'ENUM', tone: 'warn', i18nKey: 'kindEnum' },
        type: { tag: 'TYPE', tone: 'info', i18nKey: 'kindType' },
    };

    const MEMBER_KIND_BADGE = {
        sub: { tag: 'SUB', tone: 'success', i18nKey: 'kindSub' },
        function: { tag: 'FN', tone: 'success', i18nKey: 'kindFunction' },
        method: { tag: 'MTH', tone: 'success', i18nKey: 'kindMethod' },
        property: { tag: 'PROP', tone: 'info', i18nKey: 'kindProperty' },
        event: { tag: 'EVT', tone: 'error', i18nKey: 'kindEvent' },
        constant: { tag: 'CONST', tone: 'warn', i18nKey: 'kindConstant' },
        variable: { tag: 'VAR', tone: 'neutral', i18nKey: 'kindVariable' },
        field: { tag: 'FLD', tone: 'info', i18nKey: 'kindField' },
        declare: { tag: 'API', tone: 'success', i18nKey: 'kindDeclare' },
    };

    function applyKindBadgeSf(badge, tone, selected) {
        if (selected) {
            badge.setAttribute('data-sf', 'xlide-badge mono inverted');
        } else if (tone === 'info') {
            badge.setAttribute('data-sf', 'xlide-badge mono info');
        } else if (tone === 'success') {
            badge.setAttribute('data-sf', 'xlide-badge mono success');
        } else if (tone === 'warn') {
            badge.setAttribute('data-sf', 'xlide-badge mono warn');
        } else if (tone === 'error') {
            badge.setAttribute('data-sf', 'xlide-badge mono error');
        } else {
            badge.setAttribute('data-sf', 'xlide-badge mono neutral');
        }
    }

    const subtitleEl = document.getElementById('subtitle');
    const refreshBtn = document.getElementById('refreshBtn');
    const librarySelectEl = document.getElementById('librarySelect');
    const searchInputEl = document.getElementById('searchInput');
    const kindFiltersEl = document.getElementById('kindFilters');
    const countSummaryEl = document.getElementById('countSummary');
    const typesCountBadgeEl = document.getElementById('typesCountBadge');
    const typesListEl = document.getElementById('typesList');
    const membersPaneTitleEl = document.getElementById('membersPaneTitle');
    const membersCountBadgeEl = document.getElementById('membersCountBadge');
    const membersListEl = document.getElementById('membersList');
    const detailBreadcrumbEl = document.getElementById('detailBreadcrumb');
    const detailMetaEl = document.getElementById('detailMeta');
    const copySignatureBtn = document.getElementById('copySignatureBtn');
    const goToDefinitionBtn = document.getElementById('goToDefinitionBtn');
    const detailSignatureEl = document.getElementById('detailSignature');
    const detailDescriptionEl = document.getElementById('detailDescription');

    let selectedLibraryId = resolveValidLibraryId(model.defaultLibraryId);
    let kindFilter = 'all';
    let searchQuery = '';
    let selectedTypeKey = '';
    let selectedMemberIndex = -1;
    let refreshRunning = false;
    let visibleTypeEntries = [];
    let visibleMembers = [];
    let currentSignatureText = '';
    let currentJumpTarget = null;

    const savedState = store.get();
    if (savedState && typeof savedState === 'object') {
        if (typeof savedState.selectedLibraryId === 'string') {
            selectedLibraryId = resolveValidLibraryId(savedState.selectedLibraryId);
        }
        if (typeof savedState.kindFilter === 'string' && VALID_KIND_FILTERS.has(savedState.kindFilter)) {
            kindFilter = savedState.kindFilter;
        }
        if (typeof savedState.searchQuery === 'string') {
            searchQuery = savedState.searchQuery;
        }
        if (typeof savedState.selectedTypeKey === 'string') {
            selectedTypeKey = savedState.selectedTypeKey;
        }
        if (typeof savedState.selectedMemberIndex === 'number' && Number.isFinite(savedState.selectedMemberIndex)) {
            selectedMemberIndex = Math.floor(savedState.selectedMemberIndex);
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

    function notifyToast(message) {
        if (typeof message === 'string' && message && typeof window.showToast === 'function') {
            window.showToast(message);
        }
    }

    function getLibraries() {
        return Array.isArray(model.libraries) ? model.libraries : [];
    }

    function resolveValidLibraryId(candidate) {
        if (candidate === 'all') {
            return 'all';
        }
        const libs = getLibraries();
        if (typeof candidate === 'string' && libs.some((lib) => lib.id === candidate)) {
            return candidate;
        }
        if (typeof model.defaultLibraryId === 'string' && libs.some((lib) => lib.id === model.defaultLibraryId)) {
            return model.defaultLibraryId;
        }
        return libs[0]?.id ?? 'all';
    }

    function typeKey(library, type) {
        return `${library.id}::${type.id}`;
    }

    function matchesKindFilter(kind, filter) {
        if (filter === 'all') {
            return true;
        }
        if (filter === 'classes') {
            return kind === 'class' || kind === 'module' || kind === 'document' || kind === 'userform';
        }
        if (filter === 'enums') {
            return kind === 'enum';
        }
        if (filter === 'types') {
            return kind === 'type';
        }
        return true;
    }

    function memberMatchesQuery(member, q) {
        if (!q) {
            return true;
        }
        if (member.name.toLowerCase().includes(q)) {
            return true;
        }
        if (typeof member.returnType === 'string' && member.returnType.toLowerCase().includes(q)) {
            return true;
        }
        if (typeof member.signature === 'string' && member.signature.toLowerCase().includes(q)) {
            return true;
        }
        return false;
    }

    function typeMatchesQuery(type, q) {
        if (!q) {
            return true;
        }
        if (type.name.toLowerCase().includes(q)) {
            return true;
        }
        if (typeof type.qualifiedName === 'string' && type.qualifiedName.toLowerCase().includes(q)) {
            return true;
        }
        if (typeof type.moduleName === 'string' && type.moduleName.toLowerCase().includes(q)) {
            return true;
        }
        return false;
    }

    function persistState() {
        store.patch({
            selectedLibraryId,
            kindFilter,
            searchQuery,
            selectedTypeKey,
            selectedMemberIndex,
        });
    }

    function hydrateStaticI18n() {
        for (const node of document.querySelectorAll('[data-i18n]')) {
            const key = node.getAttribute('data-i18n');
            if (key) {
                node.textContent = t(key);
            }
        }
    }

    function syncRefreshButton() {
        if (!refreshBtn) {
            return;
        }
        refreshBtn.disabled = refreshRunning || !model.canRefresh;
        refreshBtn.textContent = refreshRunning ? t('refreshing') : t('refresh');
        refreshBtn.setAttribute('aria-busy', String(refreshRunning));
    }

    function renderSubtitle() {
        if (!subtitleEl) {
            return;
        }
        const libs = getLibraries();
        let totalTypes = 0;
        for (const lib of libs) {
            totalTypes += Array.isArray(lib.types) ? lib.types.length : 0;
        }
        if (model.projectLabel) {
            subtitleEl.textContent = t('subtitleProject', {
                projectName: model.projectLabel,
                libraries: libs.length,
                types: totalTypes,
            });
        } else {
            subtitleEl.textContent = t('subtitleAll', {
                libraries: libs.length,
                types: totalTypes,
            });
        }
    }

    function renderLibraryDropdown() {
        if (!librarySelectEl) {
            return;
        }
        const libs = getLibraries();
        selectedLibraryId = resolveValidLibraryId(selectedLibraryId);
        librarySelectEl.textContent = '';

        const allOpt = el('option', undefined, t('allLibraries'));
        allOpt.value = 'all';
        librarySelectEl.appendChild(allOpt);

        for (const lib of libs) {
            const label = lib.isProject ? t('projectLibrarySuffix', { name: lib.name }) : lib.name;
            const opt = el('option', undefined, label);
            opt.value = lib.id;
            librarySelectEl.appendChild(opt);
        }
        librarySelectEl.value = selectedLibraryId;
    }

    function computeFilteredEntries() {
        const libs = getLibraries();
        const scopedLibraries = selectedLibraryId === 'all' ? libs : libs.filter((lib) => lib.id === selectedLibraryId);
        const q = searchQuery.trim().toLowerCase();

        const counts = { all: 0, classes: 0, enums: 0, types: 0 };
        const entries = [];
        let totalVisibleMembers = 0;

        for (const library of scopedLibraries) {
            const libTypes = Array.isArray(library.types) ? library.types : [];
            for (const type of libTypes) {
                const allMembers = Array.isArray(type.members) ? type.members : [];
                let matchedMembers = allMembers;

                if (q) {
                    const typeHit = typeMatchesQuery(type, q);
                    const memberHits = allMembers.filter((m) => memberMatchesQuery(m, q));
                    if (!typeHit && memberHits.length === 0) {
                        continue;
                    }
                    matchedMembers = memberHits.length > 0 ? memberHits : allMembers;
                }

                counts.all += 1;
                if (matchesKindFilter(type.kind, 'classes')) {
                    counts.classes += 1;
                } else if (type.kind === 'enum') {
                    counts.enums += 1;
                } else if (type.kind === 'type') {
                    counts.types += 1;
                }

                if (!matchesKindFilter(type.kind, kindFilter)) {
                    continue;
                }

                entries.push({
                    key: typeKey(library, type),
                    library,
                    type,
                    members: matchedMembers,
                });
                totalVisibleMembers += matchedMembers.length;
            }
        }

        return { entries, counts, totalVisibleMembers };
    }

    function renderKindFilters(counts) {
        if (!kindFiltersEl) {
            return;
        }
        const defs = [
            ['all', t('filterAll'), counts.all],
            ['classes', t('filterClasses'), counts.classes],
            ['enums', t('filterEnums'), counts.enums],
            ['types', t('filterTypes'), counts.types],
        ];
        kindFiltersEl.textContent = '';
        for (const [id, label, count] of defs) {
            const active = kindFilter === id;
            const btn = el('button');
            btn.setAttribute('data-sf', 'xlide-btn pill');
            btn.type = 'button';
            btn.dataset.kindFilter = id;
            btn.setAttribute('aria-pressed', active ? 'true' : 'false');
            btn.appendChild(el('span', undefined, label));
            btn.appendChild(el('span', 'filterCount', String(count)));
            kindFiltersEl.appendChild(btn);
        }
    }

    function renderTypesList(entries) {
        if (!typesListEl) {
            return;
        }
        typesListEl.textContent = '';
        if (typesCountBadgeEl) {
            typesCountBadgeEl.textContent = String(entries.length);
        }

        if (entries.length === 0) {
            typesListEl.removeAttribute('aria-activedescendant');
            const empty = el('div', undefined, t('emptyTypes'));
            empty.setAttribute('data-sf', 'xlide-empty');
            typesListEl.appendChild(empty);
            return;
        }

        const renderedCount = Math.min(entries.length, MAX_RENDERED_TYPES);
        const showLibraryTag = selectedLibraryId === 'all';
        const frag = document.createDocumentFragment();
        let activeRowId = '';

        for (let i = 0; i < renderedCount; i += 1) {
            const entry = entries[i];
            const isSelected = entry.key === selectedTypeKey;
            const rowId = `ob-type-${i}`;
            const row = el('div', 'listRow');
            row.id = rowId;
            row.dataset.sf = 'xlide-list-row';
            row.setAttribute('role', 'option');
            row.setAttribute('aria-selected', isSelected ? 'true' : 'false');
            row.dataset.typeIndex = String(i);
            if (isSelected) {
                activeRowId = rowId;
            }

            const badgeInfo = TYPE_KIND_BADGE[entry.type.kind] ?? TYPE_KIND_BADGE.class;
            const badge = el('span', undefined, badgeInfo.tag);
            applyKindBadgeSf(badge, badgeInfo.tone, isSelected);
            badge.title = t(badgeInfo.i18nKey);

            const nameEl = el('span', 'rowName', entry.type.name);
            nameEl.title = entry.type.qualifiedName || entry.type.name;

            row.appendChild(badge);
            row.appendChild(nameEl);

            if (showLibraryTag) {
                row.appendChild(el('span', 'rowLibrary', entry.library.name));
            }
            row.appendChild(el('span', 'rowCount', String(entry.members.length)));
            frag.appendChild(row);
        }

        if (entries.length > renderedCount) {
            frag.appendChild(
                el('div', 'listTruncatedNotice', t('truncatedTypes', { shown: renderedCount, total: entries.length })),
            );
        }

        typesListEl.appendChild(frag);
        if (activeRowId) {
            typesListEl.setAttribute('aria-activedescendant', activeRowId);
        } else {
            typesListEl.removeAttribute('aria-activedescendant');
        }
    }

    function renderMembersList(selectedEntry) {
        if (!membersListEl) {
            return;
        }
        membersListEl.textContent = '';

        if (!selectedEntry) {
            visibleMembers = [];
            selectedMemberIndex = -1;
            if (membersPaneTitleEl) {
                membersPaneTitleEl.textContent = t('paneMembersTitle');
            }
            if (membersCountBadgeEl) {
                membersCountBadgeEl.textContent = '0';
            }
            membersListEl.removeAttribute('aria-activedescendant');
            const empty = el('div', undefined, t('emptySelectType'));
            empty.setAttribute('data-sf', 'xlide-empty');
            membersListEl.appendChild(empty);
            return;
        }

        visibleMembers = selectedEntry.members;
        if (membersPaneTitleEl) {
            membersPaneTitleEl.textContent = t('paneMembersForType', { typeName: selectedEntry.type.name });
        }
        if (membersCountBadgeEl) {
            membersCountBadgeEl.textContent = String(visibleMembers.length);
        }

        if (visibleMembers.length === 0) {
            selectedMemberIndex = -1;
            membersListEl.removeAttribute('aria-activedescendant');
            const empty = el('div', undefined, t('emptyMembers'));
            empty.setAttribute('data-sf', 'xlide-empty');
            membersListEl.appendChild(empty);
            return;
        }

        if (selectedMemberIndex >= visibleMembers.length) {
            selectedMemberIndex = 0;
        }

        const frag = document.createDocumentFragment();
        let activeRowId = '';

        for (let i = 0; i < visibleMembers.length; i += 1) {
            const member = visibleMembers[i];
            const isSelected = i === selectedMemberIndex;
            const rowId = `ob-member-${i}`;
            const row = el('div', 'listRow');
            row.id = rowId;
            row.dataset.sf = 'xlide-list-row';
            row.setAttribute('role', 'option');
            row.setAttribute('aria-selected', isSelected ? 'true' : 'false');
            row.dataset.memberIndex = String(i);
            if (isSelected) {
                activeRowId = rowId;
            }

            const badgeInfo = MEMBER_KIND_BADGE[member.kind] ?? MEMBER_KIND_BADGE.method;
            const badge = el('span', undefined, badgeInfo.tag);
            applyKindBadgeSf(badge, badgeInfo.tone, isSelected);
            badge.title = t(badgeInfo.i18nKey);

            const nameEl = el('span', 'rowName', member.name);
            nameEl.title = member.signature;

            row.appendChild(badge);
            row.appendChild(nameEl);

            const detailText = member.detail || (member.returnType ? `As ${member.returnType}` : '');
            if (detailText) {
                const detailEl = el('span', 'rowDetail', detailText);
                detailEl.title = detailText;
                row.appendChild(detailEl);
            }
            frag.appendChild(row);
        }

        membersListEl.appendChild(frag);
        if (activeRowId) {
            membersListEl.setAttribute('aria-activedescendant', activeRowId);
        } else {
            membersListEl.removeAttribute('aria-activedescendant');
        }
    }

    function accessLabel(access) {
        if (access === 'read-only') {
            return t('detailReadOnly');
        }
        if (access === 'write-only') {
            return t('detailWriteOnly');
        }
        if (access === 'read/write') {
            return t('detailReadWrite');
        }
        return '';
    }

    function formatTypeSignature(type) {
        const vis = type.visibility ? `${type.visibility} ` : '';
        if (type.kind === 'enum') {
            return `${vis}Enum ${type.name}`;
        }
        if (type.kind === 'type') {
            return `${vis}Type ${type.name}`;
        }
        if (type.kind === 'class') {
            return `Class ${type.qualifiedName || type.name}`;
        }
        if (type.kind === 'document') {
            return `Document Module ${type.name}`;
        }
        if (type.kind === 'userform') {
            return `UserForm ${type.name}`;
        }
        return `Module ${type.qualifiedName || type.name}`;
    }

    function renderDetailStrip(selectedEntry) {
        if (!detailBreadcrumbEl || !detailMetaEl || !detailSignatureEl || !detailDescriptionEl) {
            return;
        }
        detailMetaEl.textContent = '';

        if (!selectedEntry) {
            currentSignatureText = '';
            currentJumpTarget = null;
            detailBreadcrumbEl.textContent = t('detailEmptyTitle');
            detailSignatureEl.textContent = '';
            detailDescriptionEl.textContent = t('detailEmptyDescription');
            if (copySignatureBtn) {
                copySignatureBtn.disabled = true;
            }
            if (goToDefinitionBtn) {
                goToDefinitionBtn.disabled = true;
            }
            return;
        }

        const member =
            selectedMemberIndex >= 0 && selectedMemberIndex < visibleMembers.length
                ? visibleMembers[selectedMemberIndex]
                : null;

        if (member) {
            currentSignatureText = member.signature || member.name;
            currentJumpTarget =
                typeof member.moduleName === 'string' && member.moduleName.length > 0 && typeof member.line === 'number'
                    ? { moduleName: member.moduleName, line: member.line }
                    : null;

            detailBreadcrumbEl.textContent = `${selectedEntry.library.name} > ${selectedEntry.type.name} > ${member.name}`;
            detailSignatureEl.textContent = currentSignatureText;
            detailDescriptionEl.textContent = member.description || '';

            const badgeInfo = MEMBER_KIND_BADGE[member.kind];
            if (badgeInfo) {
                detailMetaEl.appendChild(el('span', 'metaChip', t(badgeInfo.i18nKey)));
            }
            if (member.visibility) {
                detailMetaEl.appendChild(el('span', 'metaChip', member.visibility));
            }
            const acc = accessLabel(member.access);
            if (acc) {
                detailMetaEl.appendChild(el('span', 'metaChip', acc));
            }
            if (currentJumpTarget) {
                detailMetaEl.appendChild(
                    el('span', 'metaChip', t('detailLineLabel', { line: currentJumpTarget.line + 1 })),
                );
            }
        } else {
            const type = selectedEntry.type;
            currentSignatureText = formatTypeSignature(type);
            currentJumpTarget =
                typeof type.moduleName === 'string' && type.moduleName.length > 0 && typeof type.line === 'number'
                    ? { moduleName: type.moduleName, line: type.line }
                    : null;

            detailBreadcrumbEl.textContent = `${selectedEntry.library.name} > ${type.name}`;
            detailSignatureEl.textContent = currentSignatureText;
            detailDescriptionEl.textContent = type.description || '';

            const badgeInfo = TYPE_KIND_BADGE[type.kind];
            if (badgeInfo) {
                detailMetaEl.appendChild(el('span', 'metaChip', t(badgeInfo.i18nKey)));
            }
            if (type.visibility) {
                detailMetaEl.appendChild(el('span', 'metaChip', type.visibility));
            }
            if (currentJumpTarget) {
                detailMetaEl.appendChild(
                    el('span', 'metaChip', t('detailLineLabel', { line: currentJumpTarget.line + 1 })),
                );
            }
        }

        if (copySignatureBtn) {
            copySignatureBtn.disabled = currentSignatureText.length === 0;
        }
        if (goToDefinitionBtn) {
            goToDefinitionBtn.disabled = currentJumpTarget === null;
        }
    }

    function getSelectedTypeEntry() {
        return visibleTypeEntries.find((entry) => entry.key === selectedTypeKey) ?? null;
    }

    function scrollSelectedIntoView(container) {
        const selected = container?.querySelector('.listRow[aria-selected="true"]');
        if (selected && typeof selected.scrollIntoView === 'function') {
            selected.scrollIntoView({ block: 'nearest' });
        }
    }

    function triggerJump(target) {
        if (!target || !target.moduleName) {
            return;
        }
        vscode.postMessage({
            type: 'goToSymbol',
            moduleName: target.moduleName,
            line: target.line,
        });
    }

    function renderAll() {
        const { entries, counts, totalVisibleMembers } = computeFilteredEntries();
        visibleTypeEntries = entries;

        renderKindFilters(counts);

        if (countSummaryEl) {
            countSummaryEl.textContent = t('countSummary', {
                types: entries.length,
                members: totalVisibleMembers,
            });
        }

        const renderedLimit = Math.min(entries.length, MAX_RENDERED_TYPES);
        let selectedIndex = entries.findIndex((entry) => entry.key === selectedTypeKey);
        if (selectedIndex < 0 || selectedIndex >= renderedLimit) {
            selectedIndex = entries.length > 0 ? 0 : -1;
            selectedTypeKey = selectedIndex >= 0 ? entries[selectedIndex].key : '';
            selectedMemberIndex = selectedIndex >= 0 && entries[selectedIndex].members.length > 0 ? 0 : -1;
        }

        const selectedEntry = selectedIndex >= 0 ? entries[selectedIndex] : null;
        renderTypesList(entries);
        renderMembersList(selectedEntry);
        renderDetailStrip(selectedEntry);
        persistState();
    }

    function selectTypeByIndex(index, shouldScroll) {
        const limit = Math.min(visibleTypeEntries.length, MAX_RENDERED_TYPES);
        if (limit === 0) {
            return;
        }
        const clamped = Math.max(0, Math.min(index, limit - 1));
        const nextEntry = visibleTypeEntries[clamped];
        if (!nextEntry) {
            return;
        }
        selectedTypeKey = nextEntry.key;
        selectedMemberIndex = nextEntry.members.length > 0 ? 0 : -1;
        renderTypesList(visibleTypeEntries);
        renderMembersList(nextEntry);
        renderDetailStrip(nextEntry);
        if (shouldScroll) {
            scrollSelectedIntoView(typesListEl);
        }
        persistState();
    }

    function selectMemberByIndex(index, shouldScroll) {
        const selectedEntry = getSelectedTypeEntry();
        if (!selectedEntry || visibleMembers.length === 0) {
            return;
        }
        const clamped = Math.max(0, Math.min(index, visibleMembers.length - 1));
        selectedMemberIndex = clamped;
        renderMembersList(selectedEntry);
        renderDetailStrip(selectedEntry);
        if (shouldScroll) {
            scrollSelectedIntoView(membersListEl);
        }
        persistState();
    }

    function applyModel(nextModel) {
        const previousProjectLabel = model.projectLabel;
        const previousHadProject = getLibraries().some((lib) => lib.isProject || lib.id === 'project');
        model = nextModel;
        const nextHasProject = getLibraries().some((lib) => lib.isProject || lib.id === 'project');
        const switchedProject = Boolean(nextModel.projectLabel && nextModel.projectLabel !== previousProjectLabel);
        if ((!previousHadProject && nextHasProject) || switchedProject) {
            selectedLibraryId = resolveValidLibraryId(model.defaultLibraryId);
            selectedTypeKey = '';
            selectedMemberIndex = -1;
        } else {
            selectedLibraryId = resolveValidLibraryId(selectedLibraryId);
        }
        syncRefreshButton();
        renderSubtitle();
        renderLibraryDropdown();
        renderAll();
    }

    librarySelectEl?.addEventListener('change', () => {
        selectedLibraryId = resolveValidLibraryId(librarySelectEl.value);
        selectedTypeKey = '';
        selectedMemberIndex = -1;
        renderAll();
    });

    searchInputEl?.addEventListener('input', () => {
        searchQuery = searchInputEl.value ?? '';
        renderAll();
    });

    searchInputEl?.addEventListener('keydown', (event) => {
        if (event.key === 'Escape') {
            if (searchQuery) {
                event.preventDefault();
                searchQuery = '';
                searchInputEl.value = '';
                renderAll();
            }
        } else if (event.key === 'ArrowDown') {
            event.preventDefault();
            typesListEl?.focus();
            if (visibleTypeEntries.length > 0 && !selectedTypeKey) {
                selectTypeByIndex(0, true);
            }
        }
    });

    document.addEventListener('keydown', (event) => {
        if (event.key === 'Escape' && searchQuery && document.activeElement !== searchInputEl) {
            event.preventDefault();
            searchQuery = '';
            if (searchInputEl) {
                searchInputEl.value = '';
            }
            renderAll();
        }
    });

    kindFiltersEl?.addEventListener('click', (event) => {
        const btn = event.target.closest?.('[data-kind-filter]');
        if (!btn) {
            return;
        }
        const nextKind = btn.dataset.kindFilter;
        if (nextKind && VALID_KIND_FILTERS.has(nextKind) && nextKind !== kindFilter) {
            kindFilter = nextKind;
            renderAll();
        }
    });

    typesListEl?.addEventListener('click', (event) => {
        const row = event.target.closest?.('[data-type-index]');
        if (!row) {
            return;
        }
        const idx = Number(row.dataset.typeIndex);
        if (Number.isInteger(idx)) {
            selectTypeByIndex(idx, false);
            typesListEl.focus();
        }
    });

    typesListEl?.addEventListener('dblclick', (event) => {
        const row = event.target.closest?.('[data-type-index]');
        if (!row) {
            return;
        }
        const idx = Number(row.dataset.typeIndex);
        const entry = Number.isInteger(idx) ? visibleTypeEntries[idx] : null;
        if (entry?.type.moduleName && typeof entry.type.line === 'number') {
            triggerJump({ moduleName: entry.type.moduleName, line: entry.type.line });
        }
    });

    typesListEl?.addEventListener('keydown', (event) => {
        const limit = Math.min(visibleTypeEntries.length, MAX_RENDERED_TYPES);
        if (limit === 0) {
            return;
        }
        const currentIndex = visibleTypeEntries.findIndex((entry) => entry.key === selectedTypeKey);
        if (event.key === 'ArrowDown') {
            event.preventDefault();
            selectTypeByIndex(currentIndex < 0 ? 0 : currentIndex + 1, true);
        } else if (event.key === 'ArrowUp') {
            event.preventDefault();
            selectTypeByIndex(currentIndex < 0 ? 0 : currentIndex - 1, true);
        } else if (event.key === 'Home') {
            event.preventDefault();
            selectTypeByIndex(0, true);
        } else if (event.key === 'End') {
            event.preventDefault();
            selectTypeByIndex(limit - 1, true);
        } else if (event.key === 'ArrowRight') {
            event.preventDefault();
            membersListEl?.focus();
        } else if (event.key === 'Enter') {
            const entry = currentIndex >= 0 ? visibleTypeEntries[currentIndex] : null;
            if (entry?.type.moduleName && typeof entry.type.line === 'number') {
                event.preventDefault();
                triggerJump({ moduleName: entry.type.moduleName, line: entry.type.line });
            } else {
                membersListEl?.focus();
            }
        }
    });

    membersListEl?.addEventListener('click', (event) => {
        const row = event.target.closest?.('[data-member-index]');
        if (!row) {
            return;
        }
        const idx = Number(row.dataset.memberIndex);
        if (Number.isInteger(idx)) {
            selectMemberByIndex(idx, false);
            membersListEl.focus();
        }
    });

    membersListEl?.addEventListener('dblclick', (event) => {
        const row = event.target.closest?.('[data-member-index]');
        if (!row) {
            return;
        }
        const idx = Number(row.dataset.memberIndex);
        const member = Number.isInteger(idx) ? visibleMembers[idx] : null;
        if (member?.moduleName && typeof member.line === 'number') {
            triggerJump({ moduleName: member.moduleName, line: member.line });
        }
    });

    membersListEl?.addEventListener('keydown', (event) => {
        if (visibleMembers.length === 0) {
            return;
        }
        if (event.key === 'ArrowDown') {
            event.preventDefault();
            selectMemberByIndex(selectedMemberIndex < 0 ? 0 : selectedMemberIndex + 1, true);
        } else if (event.key === 'ArrowUp') {
            event.preventDefault();
            selectMemberByIndex(selectedMemberIndex < 0 ? 0 : selectedMemberIndex - 1, true);
        } else if (event.key === 'Home') {
            event.preventDefault();
            selectMemberByIndex(0, true);
        } else if (event.key === 'End') {
            event.preventDefault();
            selectMemberByIndex(visibleMembers.length - 1, true);
        } else if (event.key === 'ArrowLeft') {
            event.preventDefault();
            typesListEl?.focus();
        } else if (event.key === 'Enter') {
            const member =
                selectedMemberIndex >= 0 && selectedMemberIndex < visibleMembers.length
                    ? visibleMembers[selectedMemberIndex]
                    : null;
            if (member?.moduleName && typeof member.line === 'number') {
                event.preventDefault();
                triggerJump({ moduleName: member.moduleName, line: member.line });
            }
        }
    });

    copySignatureBtn?.addEventListener('click', () => {
        if (!currentSignatureText) {
            return;
        }
        vscode.postMessage({ type: 'copySignature', text: currentSignatureText });
    });

    goToDefinitionBtn?.addEventListener('click', () => {
        if (currentJumpTarget) {
            triggerJump(currentJumpTarget);
        }
    });

    refreshBtn?.addEventListener('click', () => {
        if (refreshRunning || !model.canRefresh) {
            return;
        }
        refreshRunning = true;
        syncRefreshButton();
        vscode.postMessage({ type: 'refresh' });
    });

    window.addEventListener('message', (event) => {
        const data = event.data;
        if (!data || typeof data !== 'object') {
            return;
        }
        if (data.type === 'model' && data.model) {
            applyModel(data.model);
        } else if (data.type === 'busy' && data.action === 'refresh') {
            refreshRunning = data.running === true;
            syncRefreshButton();
        } else if (data.type === 'toast') {
            notifyToast(data.message);
        } else if (data.type === 'error') {
            notifyToast(data.error || t('toastActionFailed'));
        }
    });

    hydrateStaticI18n();
    if (searchInputEl) {
        searchInputEl.value = searchQuery;
    }
    syncRefreshButton();
    renderSubtitle();
    renderLibraryDropdown();
    renderAll();
})();
