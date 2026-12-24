        const vscode = acquireVsCodeApi();
        const t = xlideWebview.createI18n();
        const store = xlideWebview.createStateStore(vscode);
        const tableWrap = document.querySelector('.tableWrap');
        let running = Boolean(document.querySelector('button[data-action="rerunFailed"][data-initial-running="true"]'));

        function setRunning(next) {
            running = next;
            document.querySelectorAll('button[data-action="rerunFailed"]').forEach((button) => {
                button.disabled = running;
            });
        }

        if (running) {
            setRunning(true);
        }

        function persistResultsState() {
            store.patch({
                scrollY: window.scrollY,
                tableScrollLeft: tableWrap ? tableWrap.scrollLeft : 0,
            });
        }

        function restoreResultsState() {
            const saved = store.get();
            xlideWebview.restoreScroll([
                { el: window, top: saved.scrollY },
                { el: tableWrap, left: saved.tableScrollLeft },
            ]);
        }

        restoreResultsState();
        window.addEventListener('scroll', persistResultsState, { passive: true });
        tableWrap?.addEventListener('scroll', persistResultsState, { passive: true });

        document.addEventListener('click', (event) => {
            const testLink = event.target.closest?.('[data-open-test-index]');
            if (testLink) {
                vscode.postMessage({
                    type: 'openTest',
                    index: Number(testLink.dataset.openTestIndex),
                });
                return;
            }
            const button = event.target.closest?.('button[data-action="rerunFailed"]');
            if (!button || button.disabled) {
                return;
            }
            setRunning(true);
            vscode.postMessage({ type: 'rerunFailed' });
        });

        window.addEventListener('message', (event) => {
            if (event.data?.type === 'error') {
                setRunning(false);
                showToast(event.data.error || t('actionFailed', 'XLIDE test action failed'));
            } else if (event.data?.type === 'rerunComplete') {
                setRunning(false);
            } else if (event.data?.type === 'setRunning') {
                setRunning(Boolean(event.data.running));
            }
        });
