        const vscode = acquireVsCodeApi();
        {{toastScript}}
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
            if (typeof vscode.setState !== 'function') {
                return;
            }
            vscode.setState({
                scrollY: window.scrollY,
                tableScrollLeft: tableWrap ? tableWrap.scrollLeft : 0,
            });
        }

        function restoreResultsState() {
            const saved = typeof vscode.getState === 'function' ? vscode.getState() : undefined;
            if (!saved || typeof saved !== 'object') {
                return;
            }
            const savedScrollY = saved.scrollY;
            const savedTableScrollLeft = saved.tableScrollLeft;
            const apply = () => {
                if (typeof savedScrollY === 'number') {
                    window.scrollTo(0, savedScrollY);
                }
                if (tableWrap && typeof savedTableScrollLeft === 'number') {
                    tableWrap.scrollLeft = savedTableScrollLeft;
                }
            };
            apply();
            if (typeof requestAnimationFrame === 'function') {
                requestAnimationFrame(apply);
            }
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
                showToast(event.data.error || 'XLIDE test action failed');
            } else if (event.data?.type === 'rerunComplete') {
                setRunning(false);
            } else if (event.data?.type === 'setRunning') {
                setRunning(Boolean(event.data.running));
            }
        });
