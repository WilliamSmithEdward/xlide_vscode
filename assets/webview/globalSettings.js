        const vscode = acquireVsCodeApi();
        const toast = document.getElementById('toast');
        let toastTimer;

        for (const input of document.querySelectorAll('input[data-setting-kind="text"]')) {
            if (input.dataset.committedValue === undefined) {
                input.dataset.committedValue = input.getAttribute('value') ?? '';
            }
        }

        restoreGlobalSettingsState();

        window.addEventListener('scroll', persistGlobalSettingsState, { passive: true });
        document.getElementById('ruleList')?.addEventListener('scroll', persistGlobalSettingsState, { passive: true });
        document.getElementById('overrideList')?.addEventListener('scroll', persistGlobalSettingsState, { passive: true });

        function showToast(message) {
            toast.textContent = message;
            toast.classList.add('visible');
            toast.setAttribute('data-state', 'open');
            clearTimeout(toastTimer);
            toastTimer = setTimeout(() => {
                toast.classList.remove('visible');
                toast.removeAttribute('data-state');
            }, 2600);
        }

        if (toast && (toast.classList.contains('visible') || toast.getAttribute('data-state') === 'open')) {
            toastTimer = setTimeout(() => {
                toast.classList.remove('visible');
                toast.removeAttribute('data-state');
            }, 2600);
        }

        window.addEventListener('message', (event) => {
            if (event.data?.type === 'error') {
                showToast(event.data.error || 'XLIDE settings update failed');
            }
        });

        document.addEventListener('change', (event) => {
            const target = event.target;
            if (!(target instanceof HTMLElement)) {
                return;
            }
            if (target.matches('input[data-setting-kind="boolean"]')) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'updateSetting',
                    key: target.dataset.settingKey,
                    value: target.checked === true
                });
                return;
            }
            if (target.matches('input[data-setting-kind="text"]')) {
                target.dataset.committedValue = target.value;
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'updateSetting',
                    key: target.dataset.settingKey,
                    value: target.value
                });
                return;
            }
            if (target.matches('select[data-setting-kind="enum"]')) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'updateSetting',
                    key: target.dataset.settingKey,
                    value: target.value
                });
                return;
            }
            if (target.matches('input[data-severity-filter]')) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'updateSetting',
                    key: 'analysis.visibleSeverities',
                    value: checkedValues('input[data-severity-filter]:checked')
                });
                return;
            }
            if (target.matches('input[data-rule-untracked]')) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'updateSetting',
                    key: 'analysis.untrackedRules',
                    value: checkedValues('input[data-rule-untracked]:checked')
                });
                return;
            }
            if (target.matches('select[data-rule-severity]')) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'setRuleSeverityOverride',
                    code: target.dataset.ruleCode,
                    severity: target.value
                });
            }
        });

        document.addEventListener('input', (event) => {
            const target = event.target;
            if (!(target instanceof HTMLElement)) {
                return;
            }
            const search = target.closest?.('#ruleSearch');
            if (search) {
                applyRuleSearch(search.value);
                persistGlobalSettingsState();
                return;
            }
            if (target.matches('input[data-setting-kind="text"]')) {
                persistGlobalSettingsState();
            }
        });

        document.addEventListener('click', (event) => {
            const resetAllBtn = event.target.closest?.('button[data-action="resetAllSettings"]');
            if (resetAllBtn) {
                persistGlobalSettingsState();
                vscode.postMessage({
                    type: 'resetAllSettings'
                });
                return;
            }
            const button = event.target.closest?.('button[data-reset-setting]');
            if (!button) {
                return;
            }
            const resetKey = button.dataset.resetSetting;
            for (const input of document.querySelectorAll('input[data-setting-kind="text"]')) {
                if (input.dataset.settingKey === resetKey) {
                    input.value = input.dataset.committedValue ?? input.getAttribute('value') ?? '';
                }
            }
            persistGlobalSettingsState();
            vscode.postMessage({
                type: 'resetSetting',
                key: resetKey
            });
        });

        function checkedValues(selector) {
            return Array.from(document.querySelectorAll(selector)).map((input) => input.value);
        }

        function applyRuleSearch(value) {
            const query = value.trim().toLowerCase();
            for (const row of document.querySelectorAll('[data-rule-row]')) {
                row.hidden = query.length > 0 && !row.dataset.search.includes(query);
            }
        }

        function collectTextDrafts() {
            const drafts = {};
            for (const input of document.querySelectorAll('input[data-setting-kind="text"]')) {
                const key = input.dataset.settingKey;
                if (!key) {
                    continue;
                }
                const committed = input.dataset.committedValue ?? input.getAttribute('value') ?? '';
                if (input.value !== committed) {
                    drafts[key] = input.value;
                }
            }
            return drafts;
        }

        function persistGlobalSettingsState() {
            vscode.setState({
                pageScrollTop: window.scrollY,
                ruleSearch: document.getElementById('ruleSearch')?.value ?? '',
                ruleListScrollTop: document.getElementById('ruleList')?.scrollTop ?? 0,
                overrideListScrollTop: document.getElementById('overrideList')?.scrollTop ?? 0,
                textDrafts: collectTextDrafts()
            });
        }

        function restoreGlobalSettingsState() {
            const state = typeof vscode.getState === 'function' ? vscode.getState() || {} : {};
            const ruleSearch = document.getElementById('ruleSearch');
            if (ruleSearch && typeof state.ruleSearch === 'string') {
                ruleSearch.value = state.ruleSearch;
                applyRuleSearch(state.ruleSearch);
            }
            if (state.textDrafts && typeof state.textDrafts === 'object') {
                for (const input of document.querySelectorAll('input[data-setting-kind="text"]')) {
                    const key = input.dataset.settingKey;
                    if (key && Object.prototype.hasOwnProperty.call(state.textDrafts, key) && typeof state.textDrafts[key] === 'string') {
                        input.value = state.textDrafts[key];
                    }
                }
            }
            const savedPageScrollTop = state.pageScrollTop;
            const savedRuleListScrollTop = state.ruleListScrollTop;
            const savedOverrideListScrollTop = state.overrideListScrollTop;
            const applyScroll = () => {
                if (typeof savedPageScrollTop === 'number') {
                    window.scrollTo(0, savedPageScrollTop);
                }
                const ruleList = document.getElementById('ruleList');
                if (ruleList && typeof savedRuleListScrollTop === 'number') {
                    ruleList.scrollTop = savedRuleListScrollTop;
                }
                const overrideList = document.getElementById('overrideList');
                if (overrideList && typeof savedOverrideListScrollTop === 'number') {
                    overrideList.scrollTop = savedOverrideListScrollTop;
                }
            };
            applyScroll();
            if (typeof requestAnimationFrame === 'function') {
                requestAnimationFrame(applyScroll);
            }
        }
