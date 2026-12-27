(() => {
    const vscode = typeof acquireVsCodeApi === 'function' ? acquireVsCodeApi() : undefined;
    const post = (msg) => {
        if (vscode) {
            vscode.postMessage(msg);
        }
    };
    const bootstrap = xlideWebview.readJson('xlide-designer-bootstrap', {});
    const stateStore = xlideWebview.createStateStore(vscode);
    let UI = bootstrap.designerI18n;
    const ui = (k, fb, params) => {
        let s = UI[k] || fb;
        if (params) {
            for (const [pk, pv] of Object.entries(params)) {
                s = s.replaceAll('{' + pk + '}', () => String(pv));
            }
        }
        return s;
    };

    const toolbarEl = document.getElementById('toolbar');
    const syncToolbarHeight = () => {
        if (!toolbarEl) {
            return;
        }
        const h = toolbarEl.offsetHeight;
        if (h > 0) {
            document.documentElement.style.setProperty('--toolbar-h', h + 'px');
        }
    };
    if (toolbarEl) {
        syncToolbarHeight();
        if (typeof ResizeObserver === 'function') {
            new ResizeObserver(syncToolbarHeight).observe(toolbarEl);
        }
        window.addEventListener('resize', syncToolbarHeight);
    }

    // The panel's identity rides in webview state, so a window reload can
    // deserialize the designer back onto its form.
    stateStore.patch(bootstrap.identity);

    // The Properties pane, following the selection the way the VBE's
    // Properties window does - '' is the form itself. Rows arrive baked
    // from the engine (the same fields the markup prints); committing an
    // edit posts ONE property write, and the canvas re-renders from the
    // bytes. Escape in a row reverts it without touching the selection.
    const PROPS = bootstrap.props;
    const FORM_NAME = bootstrap.formName;
    const propsPane = document.getElementById('props');
    const propsBody = document.getElementById('propsBody');
    const mergeState = (patch) => stateStore.patch(patch);
    const paneState = stateStore.get();
    let propsCollapsed = paneState.propsCollapsed === true;
    let propsWidth = typeof paneState.propsWidth === 'number' ? paneState.propsWidth : 240;
    const applyPropsChrome = () => {
        if (!propsPane) {
            return;
        }
        propsPane.classList.toggle('collapsed', propsCollapsed);
        propsPane.style.width = propsCollapsed ? '' : propsWidth + 'px';
    };
    applyPropsChrome();
    const BOOL_PROPS = new Set([
        'Enabled',
        'Locked',
        'MultiLine',
        'WordWrap',
        'AutoSize',
        'Visible',
        'TabStop',
        'Default',
        'Cancel',
        'Font.Bold',
        'Font.Italic',
        'Font.Underline',
        'Font.Strikethrough',
        'ShowModal',
        'WhatsThisButton',
    ]);
    for (const prop of bootstrap.bools) {
        BOOL_PROPS.add(prop);
    }
    // Both tables are keyed by Kind.Prop first and by bare property name
    // after, and the generator has already merged in whatever the host's
    // own vocabulary adds.
    const ENUM_OPTIONS = bootstrap.enums;
    const ROW_EDITORS = bootstrap.editors;
    const editorOf = (kind, prop) => ROW_EDITORS[kind + '.' + prop] || ROW_EDITORS[prop];
    const SYSTEM_COLORS = bootstrap.systemColors;
    // Every face the picker offers: the common Windows set plus whatever
    // the form already uses, kept when the renderer can actually resolve
    // it (in-use names always stay - the list must not hide the truth).
    const FONT_FACES = (() => {
        const names = [
            'Tahoma',
            'Segoe UI',
            'Segoe UI Semibold',
            'Arial',
            'Arial Black',
            'Arial Narrow',
            'Bahnschrift',
            'Book Antiqua',
            'Bookman Old Style',
            'Calibri',
            'Calibri Light',
            'Cambria',
            'Candara',
            'Century Gothic',
            'Comic Sans MS',
            'Consolas',
            'Constantia',
            'Corbel',
            'Courier New',
            'Franklin Gothic Medium',
            'Garamond',
            'Georgia',
            'Impact',
            'Lucida Console',
            'Lucida Sans Unicode',
            'Microsoft Sans Serif',
            'MS Sans Serif',
            'MS Serif',
            'Palatino Linotype',
            'Segoe Print',
            'Segoe Script',
            'Sylfaen',
            'Symbol',
            'Times New Roman',
            'Trebuchet MS',
            'Verdana',
            'Webdings',
            'Wingdings',
        ];
        const used = new Set();
        for (const info of Object.values(PROPS)) {
            for (const row of info.rows) {
                if (editorOf(info.kind, row.prop) === 'font' && row.value) {
                    used.add(row.value);
                    if (!names.includes(row.value)) {
                        names.push(row.value);
                    }
                }
            }
        }
        const present = names.filter((face) => {
            if (used.has(face)) {
                return true;
            }
            const safeFace = face.replace(/["'\\]/g, '');
            try {
                return document.fonts.check('12px "' + safeFace + '"');
            } catch {
                return true;
            }
        });
        return (present.length ? present : names).sort((a, b) => a.localeCompare(b));
    })();
    // vbide's ramp: a greys row, then eight hues by seven lightness steps.
    const paletteSwatches = (() => {
        const rows = [['#000000', '#404040', '#808080', '#a6a6a6', '#c0c0c0', '#d9d9d9', '#f0f0f0', '#ffffff']];
        const hsl = (h, sPct, l) => {
            const a = (sPct * Math.min(l, 100 - l)) / 100;
            const ch = (n) => {
                const k = (n + h / 30) % 12;
                const v = l - a * Math.max(-1, Math.min(k - 3, Math.min(9 - k, 1)));
                return Math.round((v * 255) / 100)
                    .toString(16)
                    .padStart(2, '0');
            };
            return '#' + ch(0) + ch(8) + ch(4);
        };
        for (const l of [22, 32, 42, 52, 62, 74, 86]) {
            rows.push([0, 30, 60, 120, 180, 210, 270, 330].map((h) => hsl(h, 68, l)));
        }
        return rows.flat();
    })();
    const cssOfColorValue = (value) => (value.startsWith('#') ? value : (SYSTEM_COLORS[value] ?? 'transparent'));
    let colorPop = null;
    const closeColorPop = () => {
        colorPop?.remove();
        colorPop = null;
    };
    let fontPop = null;
    const closeFontPop = () => {
        fontPop?.remove();
        fontPop = null;
    };
    document.addEventListener(
        'pointerdown',
        (e) => {
            if (colorPop && !e.target.closest('.colorpop') && !e.target.closest('.swatch')) {
                closeColorPop();
            }
            if (fontPop && !e.target.closest('.fontpop') && !e.target.closest('.fontdrop')) {
                closeFontPop();
            }
        },
        true,
    );
    const openFontPop = (anchor, current, apply) => {
        closeFontPop();
        fontPop = document.createElement('div');
        fontPop.className = 'fontpop';
        for (const face of FONT_FACES) {
            const b = document.createElement('button');
            b.textContent = face;
            b.style.fontFamily = '"' + face.replace(/["'\\]/g, '') + '", Tahoma, sans-serif';
            if (face === current) {
                b.classList.add('current');
            }
            b.addEventListener('click', () => {
                apply(face);
                closeFontPop();
            });
            fontPop.appendChild(b);
        }
        document.body.appendChild(fontPop);
        const at = anchor.getBoundingClientRect();
        const width = 208;
        fontPop.style.left = Math.max(4, Math.min(window.innerWidth - width - 4, at.left - width + at.width)) + 'px';
        fontPop.style.top = Math.min(window.innerHeight - fontPop.offsetHeight - 4, at.bottom + 2) + 'px';
        const currentRow = fontPop.querySelector('.current');
        if (currentRow) {
            currentRow.scrollIntoView({ block: 'center' });
        }
    };
    const openColorPop = (anchor, apply) => {
        closeColorPop();
        colorPop = document.createElement('div');
        colorPop.className = 'colorpop';
        const grid = document.createElement('div');
        grid.className = 'grid';
        for (const hex of paletteSwatches) {
            const b = document.createElement('button');
            b.style.background = hex;
            b.title = hex;
            b.addEventListener('click', () => {
                apply(hex);
                closeColorPop();
            });
            grid.appendChild(b);
        }
        const sys = document.createElement('div');
        sys.className = 'sys';
        for (const name of Object.keys(SYSTEM_COLORS)) {
            const b = document.createElement('button');
            const chip = document.createElement('i');
            chip.style.background = SYSTEM_COLORS[name];
            b.append(chip, document.createTextNode(name));
            b.addEventListener('click', () => {
                apply(name);
                closeColorPop();
            });
            sys.appendChild(b);
        }
        colorPop.append(grid, sys);
        document.body.appendChild(colorPop);
        const at = anchor.getBoundingClientRect();
        const width = 208;
        colorPop.style.left = Math.max(4, Math.min(window.innerWidth - width - 4, at.left - width + at.width)) + 'px';
        colorPop.style.top = Math.min(window.innerHeight - colorPop.offsetHeight - 4, at.bottom + 2) + 'px';
    };

    let lastPropsTarget = '';
    const renderProps = (target) => {
        if (!propsPane || !propsBody) {
            return;
        }
        lastPropsTarget = target;
        const info = PROPS[target];
        propsBody.textContent = '';
        if (!info) {
            return;
        }
        const head = document.createElement('div');
        head.className = 'props-head';
        const title = document.createElement('span');
        title.textContent = (target === '' ? FORM_NAME : target) + ' (' + info.kind + ')';
        const collapse = document.createElement('button');
        collapse.className = 'props-collapse';
        collapse.textContent = propsCollapsed ? '\u00ab' : '\u00bb';
        collapse.title = propsCollapsed
            ? ui('expandPropsTitle', 'Expand the properties pane')
            : ui('collapsePropsTitle', 'Collapse the properties pane');
        collapse.addEventListener('click', () => {
            propsCollapsed = !propsCollapsed;
            applyPropsChrome();
            mergeState({ propsCollapsed });
            renderProps(lastPropsTarget);
        });
        head.append(title, collapse);
        propsBody.appendChild(head);
        for (const row of info.rows) {
            const div = document.createElement('div');
            div.className = 'row';
            const label = document.createElement('label');
            label.textContent = row.prop;
            label.title = row.prop;
            div.appendChild(label);
            const commit = (value) => {
                if (value === row.value) {
                    return;
                }
                post({ type: 'setProp', name: target, prop: row.prop, value });
            };
            const bindPropertyInput = (input, initialValue) => {
                input.value = initialValue;
                input.addEventListener('keydown', (e) => {
                    if (e.key === 'Enter') {
                        input.blur();
                    }
                    if (e.key === 'Escape') {
                        input.value = initialValue;
                        input.blur();
                    }
                });
                input.addEventListener('change', () => commit(input.value));
            };
            const kindProp = info.kind + '.' + row.prop;
            const enumOptions = ENUM_OPTIONS[kindProp] || ENUM_OPTIONS[row.prop];
            const editor = editorOf(info.kind, row.prop);
            if (BOOL_PROPS.has(kindProp) || BOOL_PROPS.has(row.prop)) {
                const pick = document.createElement('select');
                for (const v of ['True', 'False']) {
                    const o = document.createElement('option');
                    o.value = v;
                    o.textContent = v;
                    pick.appendChild(o);
                }
                pick.value = row.value === 'True' ? 'True' : 'False';
                pick.addEventListener('change', () => commit(pick.value));
                div.appendChild(pick);
            } else if (enumOptions) {
                const pick = document.createElement('select');
                if (!enumOptions.some(([v]) => v === row.value)) {
                    const blank = document.createElement('option');
                    blank.value = row.value;
                    if (!row.value) {
                        blank.dataset.defaultOption = '1';
                    }
                    blank.textContent = row.value || ui('defaultOption', '(default)');
                    pick.appendChild(blank);
                }
                for (const [v, word] of enumOptions) {
                    const o = document.createElement('option');
                    o.value = v;
                    o.textContent = /^[A-Za-z]/.test(v) ? word : v + ' - ' + word;
                    pick.appendChild(o);
                }
                pick.value = row.value;
                pick.addEventListener('change', () => commit(pick.value));
                div.appendChild(pick);
            } else if (editor === 'color') {
                const cell = document.createElement('div');
                cell.className = 'colorcell';
                const swatch = document.createElement('button');
                swatch.className = 'swatch';
                swatch.title = ui('pickColorTitle', 'Pick a color');
                swatch.style.background = row.value ? cssOfColorValue(row.value) : 'transparent';
                const input = document.createElement('input');
                bindPropertyInput(input, row.value);
                swatch.addEventListener('click', () =>
                    openColorPop(swatch, (value) => {
                        input.value = value;
                        swatch.style.background = cssOfColorValue(value);
                        commit(value);
                    }),
                );
                cell.append(swatch, input);
                div.appendChild(cell);
            } else if (editor === 'font') {
                const cell = document.createElement('div');
                cell.className = 'fontcell';
                const input = document.createElement('input');
                bindPropertyInput(input, row.value);
                const drop = document.createElement('button');
                drop.className = 'fontdrop';
                drop.title = ui('pickFontTitle', 'Pick a font');
                drop.textContent = String.fromCharCode(0x25be);
                drop.addEventListener('click', () =>
                    openFontPop(drop, input.value, (face) => {
                        input.value = face;
                        commit(face);
                    }),
                );
                cell.append(input, drop);
                div.appendChild(cell);
            } else {
                const input = document.createElement('input');
                input.disabled = target === '' && row.prop === 'Name';
                if (row.prop === 'Font.Size') {
                    input.type = 'number';
                    input.step = '0.25';
                    input.min = '1';
                } else if (editor === 'number') {
                    input.type = 'number';
                    input.step = 'any';
                }
                bindPropertyInput(input, row.value);
                div.appendChild(input);
            }
            propsBody.appendChild(div);
        }
    };

    // The sash on the pane's left edge resizes it; the width persists.
    const propsSash = document.getElementById('propsSash');
    let sashDrag = false;
    propsSash?.addEventListener('pointerdown', (e) => {
        sashDrag = true;
        e.preventDefault();
    });
    document.addEventListener('pointermove', (e) => {
        if (!sashDrag || !propsPane) {
            return;
        }
        const edge = propsPane.getBoundingClientRect().right;
        propsWidth = Math.min(480, Math.max(140, edge - e.clientX));
        propsPane.style.width = propsWidth + 'px';
    });
    document.addEventListener('pointerup', () => {
        if (sashDrag) {
            sashDrag = false;
            mergeState({ propsWidth });
        }
    });

    // The VBE's double-click: jump to the control's DEFAULT event
    // handler in the code face - Click for buttons and labels, Change
    // for inputs - creating the stub when none exists. The empty face is
    // the form itself: UserForm_Click, whatever the form is named. A
    // dblclick inside a container resolves to the DEEPEST control under
    // the pointer, so a page's empty area belongs to its MultiPage.
    const DEFAULT_EVENTS = Object.assign(
        {
            Form: 'Click',
            CommandButton: 'Click',
            Label: 'Click',
            TextBox: 'Change',
            ComboBox: 'Change',
            ListBox: 'Click',
            CheckBox: 'Click',
            OptionButton: 'Click',
            ToggleButton: 'Click',
            Frame: 'Click',
            MultiPage: 'Change',
            TabStrip: 'Change',
            ScrollBar: 'Change',
            SpinButton: 'Change',
            Image: 'Click',
        },
        bootstrap.defaultEvents,
    );
    document.addEventListener('dblclick', (e) => {
        if (e.target.closest('.toolbar') || e.target.closest('.props')) {
            return;
        }
        if (!e.target.closest('.dialog')) {
            return;
        }
        const ctl = e.target.closest('.ctl');
        const name = ctl ? ctl.dataset.name : '';
        const kind = PROPS[name] ? PROPS[name].kind : '';
        // A kind the table names with an empty event has no events at all
        // (a VB6 Line or Shape); the host refuses it by name.
        const event = Object.prototype.hasOwnProperty.call(DEFAULT_EVENTS, kind) ? DEFAULT_EVENTS[kind] : 'Click';
        post({ type: 'openHandler', name, event });
    });

    // Every gesture re-renders the whole page, which reset the snap
    // toggles to their defaults - a toggle the user turned OFF came back
    // ON after the next drag. The webview state store survives reloads,
    // so the toggles read from it and every change writes back.
    //
    // The two snaps are rivals - grid pulls to fixed lines, neighbors to
    // living ones, and both at once fight over the same drag - so checking
    // either one clears the other. Both may be off. While grid snap is on,
    // the surfaces paint the lattice it answers to.
    const savedState = stateStore.get();
    const gridBox = document.getElementById('snapGrid');
    const neighborsBox = document.getElementById('snapNeighbors');
    if (savedState.grid !== undefined) {
        gridBox.checked = savedState.grid;
    }
    if (savedState.neighbors !== undefined) {
        neighborsBox.checked = savedState.neighbors;
    }
    if (gridBox.checked && neighborsBox.checked) {
        neighborsBox.checked = false;
    }
    const syncGridDots = () => {
        document.body.classList.toggle('grid-on', gridBox.checked);
    };
    const saveToggles = () => {
        stateStore.patch({
            grid: gridBox.checked,
            neighbors: neighborsBox.checked,
            zoom: ZOOM / FORM_ZOOM,
        });
    };
    gridBox.addEventListener('change', () => {
        if (gridBox.checked) {
            neighborsBox.checked = false;
        }
        syncGridDots();
        saveToggles();
    });
    neighborsBox.addEventListener('change', () => {
        if (neighborsBox.checked) {
            gridBox.checked = false;
        }
        syncGridDots();
        saveToggles();
    });
    syncGridDots();

    // The split between the canvas and the markup is INTERNAL now - the
    // designer and its markup are one document in one editor - so the
    // grip is plain flex arithmetic: the dots drag the pane height, the
    // arrows are the vbide toggles (collapse one half, the flipped arrow
    // restores), and a manual drag always resets a collapse.
    const workArea = document.querySelector('.work');
    const markupPane = document.getElementById('markupPane');
    const gripUp = document.getElementById('gripUp');
    const gripDown = document.getElementById('gripDown');
    let markupHeight = typeof savedState.markupHeight === 'number' ? savedState.markupHeight : 160;
    let splitCollapsed =
        savedState.splitCollapsed === 'canvas' || savedState.splitCollapsed === 'markup'
            ? savedState.splitCollapsed
            : null;
    const paintSplit = () => {
        if (!markupPane || !workArea) {
            return;
        }
        workArea.style.display = splitCollapsed === 'canvas' ? 'none' : '';
        markupPane.style.display = splitCollapsed === 'markup' ? 'none' : 'flex';
        markupPane.classList.toggle('fill', splitCollapsed === 'canvas');
        markupPane.style.height = splitCollapsed === 'canvas' ? 'auto' : Math.max(60, markupHeight) + 'px';
        if (gripUp) {
            gripUp.innerHTML = splitCollapsed === 'canvas' ? '&#9660;' : '&#9650;';
            gripUp.title =
                splitCollapsed === 'canvas'
                    ? ui('restoreSplitTitle', 'Restore the split')
                    : ui('collapseDesignerTitle', 'Collapse the designer: the markup takes the space');
        }
        if (gripDown) {
            gripDown.innerHTML = splitCollapsed === 'markup' ? '&#9650;' : '&#9660;';
            gripDown.title =
                splitCollapsed === 'markup'
                    ? ui('restoreSplitTitle', 'Restore the split')
                    : ui('collapseMarkupTitle', 'Collapse the markup: the designer takes the space');
        }
    };
    const setSplit = (collapsed) => {
        splitCollapsed = collapsed;
        mergeState({ splitCollapsed, markupHeight });
        paintSplit();
    };
    gripUp?.addEventListener('click', () => setSplit(splitCollapsed === 'canvas' ? null : 'canvas'));
    gripDown?.addEventListener('click', () => setSplit(splitCollapsed === 'markup' ? null : 'markup'));
    paintSplit();
    const gripDots = document.getElementById('gripDots');
    let gripDrag = null;
    gripDots?.addEventListener('pointerdown', (e) => {
        if (splitCollapsed !== null) {
            setSplit(null);
        }
        gripDrag = { y: e.clientY, base: markupPane ? markupPane.getBoundingClientRect().height : markupHeight };
        try {
            gripDots.setPointerCapture(e.pointerId);
        } catch {
            /* capture is a nicety */
        }
        e.preventDefault();
    });
    gripDots?.addEventListener('pointermove', (e) => {
        if (!gripDrag || !markupPane) {
            return;
        }
        markupHeight = Math.max(60, Math.min(window.innerHeight - 80, gripDrag.base + (gripDrag.y - e.clientY)));
        markupPane.style.height = markupHeight + 'px';
    });
    const endGripDrag = () => {
        if (!gripDrag) {
            return;
        }
        gripDrag = null;
        mergeState({ markupHeight, splitCollapsed });
    };
    gripDots?.addEventListener('pointerup', endGripDrag);
    gripDots?.addEventListener('pointercancel', endGripDrag);
    gripDots?.addEventListener('lostpointercapture', endGripDrag);
    window.addEventListener('blur', endGripDrag);

    // The markup pane IS the document, debounced: typing applies after a
    // pause, a parse error lands in the strip without touching the canvas,
    // and the caret, scroll, and focus survive the re-render that follows
    // a successful apply.
    const markupText = document.getElementById('markupText');
    const markupError = document.getElementById('markupError');
    const markupColor = document.getElementById('markupColor');
    // The dialect, painted on the layer UNDER the transparent textarea:
    // one scanner pass over comments, tags, attribute names, quoted
    // values, and punctuation. The two layers share every text metric, so
    // the paint sits exactly under the glyphs the textarea draws. A very
    // large document reads plain instead - a giant paste must never make
    // typing crawl.
    const MK_PAINT_LIMIT = 200000;
    const MK_RE = /<!--[\s\S]*?-->|<\/?[A-Za-z_][A-Za-z0-9_.-]*|\/?>|"[^"]*"|[A-Za-z_][A-Za-z0-9_.]*(?=\s*=)/g;
    const mkEsc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const mkSpan = (cls, text) => '<span class="' + cls + '">' + mkEsc(text) + '</span>';
    const paintMarkup = () => {
        if (!markupColor || !markupText) {
            return;
        }
        const text = markupText.value;
        if (text.length > MK_PAINT_LIMIT) {
            markupColor.textContent = text;
        } else {
            let html = '';
            let at = 0;
            let m;
            MK_RE.lastIndex = 0;
            while ((m = MK_RE.exec(text)) !== null) {
                if (m.index > at) {
                    html += mkEsc(text.slice(at, m.index));
                }
                const tok = m[0];
                const head = tok.charAt(0);
                if (tok.slice(0, 4) === '<!--') {
                    html += mkSpan('mk-c', tok);
                } else if (head === '<') {
                    const cut = tok.charAt(1) === '/' ? 2 : 1;
                    html += mkSpan('mk-p', tok.slice(0, cut)) + mkSpan('mk-t', tok.slice(cut));
                } else if (head === '>' || head === '/') {
                    html += mkSpan('mk-p', tok);
                } else if (head === '"') {
                    html += mkSpan('mk-s', tok);
                } else {
                    html += mkSpan('mk-a', tok);
                }
                at = m.index + tok.length;
            }
            html += mkEsc(text.slice(at)) + '\n';
            markupColor.innerHTML = html;
        }
        markupColor.scrollTop = markupText.scrollTop;
        markupColor.scrollLeft = markupText.scrollLeft;
    };
    let markupTimer = 0;
    let markupScrollTimer = 0;
    let lastMarkupSyncLine = -1;
    let lastMarkupSyncTarget = null;
    let lastMarkupSyncMultiTag = false;
    const resetMarkupCaretSync = () => {
        lastMarkupSyncLine = -1;
        lastMarkupSyncTarget = null;
        lastMarkupSyncMultiTag = false;
    };
    // The DRAFT rides the state only while an unflushed local edit is
    // pending: a re-render arrives asynchronously, and any keys typed
    // after the last flush survive without clobbering external edits or
    // undo on focus/scroll.
    const rememberMarkupView = (includeDraft = false) => {
        if (!markupText) {
            return;
        }
        const patch = {
            markupCaret: markupText.selectionStart,
            markupScroll: [markupText.scrollLeft, markupText.scrollTop],
            markupFocus: document.activeElement === markupText,
        };
        if (includeDraft) {
            patch.markupDraft = markupText.value;
        }
        mergeState(patch);
    };
    const flushMarkup = () => {
        if (!markupText) {
            return;
        }
        if (markupTimer) {
            clearTimeout(markupTimer);
            markupTimer = 0;
        }
        rememberMarkupView(false);
        post({ type: 'markupEdit', text: markupText.value });
        mergeState({ markupDraft: null });
    };
    markupText?.addEventListener('input', () => {
        resetMarkupCaretSync();
        paintMarkup();
        rememberMarkupView(true);
        if (markupTimer) {
            clearTimeout(markupTimer);
        }
        markupTimer = setTimeout(flushMarkup, 400);
    });
    markupText?.addEventListener('blur', () => {
        if (markupTimer) {
            flushMarkup();
        }
        rememberMarkupView(false);
    });
    markupText?.addEventListener('focus', () => rememberMarkupView(false));
    markupText?.addEventListener('scroll', () => {
        // The paint must follow the text exactly, every frame it moves.
        if (markupColor) {
            markupColor.scrollTop = markupText.scrollTop;
            markupColor.scrollLeft = markupText.scrollLeft;
        }
        if (markupScrollTimer) {
            clearTimeout(markupScrollTimer);
        }
        markupScrollTimer = setTimeout(() => {
            markupScrollTimer = 0;
            rememberMarkupView(false);
        }, 150);
    });
    markupText?.addEventListener('keydown', (e) => {
        if (e.key === 'Tab') {
            e.preventDefault();
            markupText.setRangeText('    ', markupText.selectionStart, markupText.selectionEnd, 'end');
            markupText.dispatchEvent(new Event('input'));
        }
    });
    window.addEventListener('message', (e) => {
        const m = e.data;
        if (!m) {
            return;
        }
        if (m.type === 'i18n') {
            applyI18n(m);
            return;
        }
        if (!markupError) {
            return;
        }
        if (m.type === 'markupError') {
            markupError.textContent = m.message;
            markupError.hidden = false;
        }
        if (m.type === 'markupOk') {
            markupError.hidden = true;
            resetMarkupCaretSync();
        }
    });
    if (markupText) {
        // An unflushed draft outranks the rendered text: those are the
        // keystrokes the re-render raced past. Restoring re-arms the
        // debounce so the tail still reaches the document.
        if (
            savedState.markupFocus &&
            typeof savedState.markupDraft === 'string' &&
            savedState.markupDraft !== markupText.value
        ) {
            markupText.value = savedState.markupDraft;
            if (markupTimer) {
                clearTimeout(markupTimer);
            }
            markupTimer = setTimeout(flushMarkup, 400);
        }
        if (Array.isArray(savedState.markupScroll)) {
            markupText.scrollLeft = savedState.markupScroll[0] || 0;
            markupText.scrollTop = savedState.markupScroll[1] || 0;
        }
        if (savedState.markupFocus) {
            markupText.focus();
            const at = Math.min(
                typeof savedState.markupCaret === 'number' ? savedState.markupCaret : 0,
                markupText.value.length,
            );
            try {
                markupText.setSelectionRange(at, at);
            } catch {
                /* selection is a nicety */
            }
        }
        paintMarkup();
    }
    // Self-check: every control the engine LISTED must be in the DOM
    // with real bounds (hidden pages excepted). One control kept
    // vanishing on one machine while every harness showed it; this names
    // the victim on the face of the canvas instead of leaving the gap
    // silent.
    setTimeout(() => {
        const missing = [];
        const byName = new Map();
        for (const el of document.querySelectorAll('[data-name], [data-surface]')) {
            const n = el.getAttribute('data-name');
            if (n && !byName.has(n)) {
                byName.set(n, el);
            }
            const s = el.getAttribute('data-surface');
            if (s && !byName.has(s)) {
                byName.set(s, el);
            }
        }
        for (const name of Object.keys(PROPS)) {
            if (!name) {
                continue;
            }
            const el = byName.get(name);
            if (!el) {
                missing.push(name + ' (absent)');
                continue;
            }
            if (el.closest('[hidden]')) {
                continue;
            }
            const rect = el.getBoundingClientRect();
            if (rect.width <= 0 || rect.height <= 0) {
                missing.push(name + ' (zero-sized)');
                continue;
            }
            // A Page matches by its surface and stores an inner offset
            // that says nothing about where it draws; placement talk is
            // for controls only.
            if (!el.hasAttribute('data-name')) {
                continue;
            }
            const rows = PROPS[name].rows;
            const expectedLeft = Number(rows.find((r) => r.prop === 'Left')?.value);
            const expectedTop = Number(rows.find((r) => r.prop === 'Top')?.value);
            if (!Number.isFinite(expectedLeft) || !Number.isFinite(expectedTop)) {
                continue;
            }
            const surface = el.parentElement.closest('[data-surface]') || el.parentElement;
            const srect = surface.getBoundingClientRect();
            const actualLeft = px2pt(rect.left - srect.left);
            const actualTop = px2pt(rect.top - srect.top);
            if (Math.abs(actualLeft - expectedLeft) > 2 || Math.abs(actualTop - expectedTop) > 2) {
                missing.push(
                    name +
                        ' misplaced (' +
                        expectedLeft +
                        ',' +
                        expectedTop +
                        ')->(' +
                        Math.round(actualLeft) +
                        ',' +
                        Math.round(actualTop) +
                        ') pos=' +
                        getComputedStyle(el).position,
                );
                console.error('xlide designer: misplaced control', name, {
                    expected: [expectedLeft, expectedTop],
                    actual: [actualLeft, actualTop],
                    inlineStyle: el.getAttribute('style'),
                    computedPosition: getComputedStyle(el).position,
                    parent: surface.getAttribute('data-surface'),
                });
            }
        }
        if (missing.length) {
            console.error('xlide designer: controls not rendered:', missing);
            console.error(
                'xlide designer: data-names present:',
                [...document.querySelectorAll('[data-name]')].map((c) => c.getAttribute('data-name')),
            );
            const diag = document.createElement('span');
            diag.className = 'diag';
            const missingText = missing.join(', ');
            diag.dataset.missing = missingText;
            diag.textContent = ui('notRendered', '\u26a0 not rendered: {items}', { items: missingText });
            document.getElementById('toolbar')?.appendChild(diag);
        }
    }, 300);

    const PX_PER_PT = 96 / 72;
    const GRID = 6;
    const SNAP_TOL = 3;
    const FORM_ZOOM = bootstrap.formZoom / 100;
    let ZOOM = FORM_ZOOM;
    const px2pt = (px) => px / (PX_PER_PT * ZOOM);
    const gridOn = () => document.getElementById('snapGrid').checked;
    const neighborsOn = () => document.getElementById('snapNeighbors').checked;

    let selected = document.querySelector('.ctl.selected') || null;
    let armedKind = null;
    const handles = [];

    const geometryOf = (el) => ({
        left: parseFloat(el.style.left),
        top: parseFloat(el.style.top),
        width: parseFloat(el.style.width),
        height: parseFloat(el.style.height),
    });
    const setGeometry = (el, g) => {
        el.style.left = g.left + 'pt';
        el.style.top = g.top + 'pt';
        if (g.width !== undefined) {
            el.style.width = g.width + 'pt';
        }
        if (g.height !== undefined) {
            el.style.height = g.height + 'pt';
        }
    };

    const clearHandles = () => {
        handles.splice(0).forEach((h) => h.remove());
    };
    const layHandles = () => {
        clearHandles();
        if (!selected) {
            return;
        }
        const g = geometryOf(selected);
        const spots = [
            ['nw', 0, 0],
            ['n', 0.5, 0],
            ['ne', 1, 0],
            ['e', 1, 0.5],
            ['se', 1, 1],
            ['s', 0.5, 1],
            ['sw', 0, 1],
            ['w', 0, 0.5],
        ];
        for (const [dir, fx, fy] of spots) {
            const h = document.createElement('div');
            h.className = 'handle';
            h.dataset.dir = dir;
            h.style.left = 'calc(' + (g.left + g.width * fx) + 'pt - 4px)';
            h.style.top = 'calc(' + (g.top + g.height * fy) + 'pt - 4px)';
            h.style.cursor = dir + '-resize';
            selected.parentElement.appendChild(h);
            handles.push(h);
        }
    };
    const select = (el) => {
        clearCoSelected();
        document.querySelectorAll('.ctl.selected').forEach((c) => c.classList.remove('selected'));
        selected = el;
        if (el) {
            el.classList.add('selected');
        }
        layHandles();
        renderProps(el ? el.dataset.name : '');
        syncCommandButtons();
    };

    // DEPTH and TAB ORDER, the two orders a form carries that geometry does
    // not show. Depth is the sibling order in the saved stream - the LAST
    // site draws on top, measured by letting MSForms reorder a control and
    // reading back what it wrote - so Front and Back are document moves.
    // Tab order is the TabIndex run, renumbered as one gesture the way the
    // VBE dialog does, so it is one undo step and one write.
    // A MULTI-SELECTION is the anchor plus the co-selected. Only the
    // anchor carries handles and takes a drag; the rest are there to be
    // aligned or sized against it.
    const coSelected = [];
    const clearCoSelected = () => {
        coSelected.splice(0).forEach((el) => el.classList.remove('co-selected'));
    };
    const toggleCoSelected = (el) => {
        if (!selected) {
            select(el);
            return;
        }
        if (el === selected) {
            return;
        }
        const at = coSelected.indexOf(el);
        if (at >= 0) {
            coSelected.splice(at, 1);
            el.classList.remove('co-selected');
        } else {
            coSelected.push(el);
            el.classList.add('co-selected');
        }
        syncCommandButtons();
    };
    const selectionSet = () => (selected ? [selected, ...coSelected] : []);

    // What Ctrl+C put down, kept in webview state so it survives the
    // re-render every gesture causes.
    let clipboard = Array.isArray(savedState.clipboard) ? savedState.clipboard : [];

    const alignPick = document.getElementById('alignPick');
    const sizePick = document.getElementById('sizePick');
    const zFrontBtn = document.getElementById('zFront');
    const zBackBtn = document.getElementById('zBack');
    const tabOrderBtn = document.getElementById('tabOrderBtn');
    const syncCommandButtons = () => {
        const on = !!selected && !!selected.dataset.name;
        if (zFrontBtn) {
            zFrontBtn.disabled = !on;
        }
        if (zBackBtn) {
            zBackBtn.disabled = !on;
        }
        const many = on && coSelected.length > 0;
        if (alignPick) {
            alignPick.disabled = !many;
        }
        if (sizePick) {
            sizePick.disabled = !many;
        }
    };
    zFrontBtn?.addEventListener('click', () => {
        if (selected?.dataset.name) {
            post({ type: 'zOrder', name: selected.dataset.name, toFront: true });
        }
    });
    zBackBtn?.addEventListener('click', () => {
        if (selected?.dataset.name) {
            post({ type: 'zOrder', name: selected.dataset.name, toFront: false });
        }
    });

    const surfaceOfSelection = () => {
        if (!selected) {
            return client;
        }
        return selected.parentElement.closest('[data-surface]') || client;
    };
    const tabIndexOf = (name) => {
        const row = PROPS[name]?.rows.find((r) => r.prop === 'TabIndex');
        const value = row ? Number(row.value) : NaN;
        return Number.isFinite(value) ? value : -1;
    };
    let tabDialog = null;
    const closeTabOrder = () => {
        tabDialog?.remove();
        tabDialog = null;
    };
    const openTabOrder = () => {
        closeTabOrder();
        const surface = surfaceOfSelection();
        const container = surface.dataset.surface ?? '';
        // The controls of THIS surface that are in the tab order at all -
        // the same set the engine will renumber, so the two cannot disagree.
        let names = [...surface.querySelectorAll(':scope > .ctl[data-name]')]
            .map((el) => el.dataset.name)
            .filter((name) => tabIndexOf(name) >= 0);
        names.sort((a, b) => tabIndexOf(a) - tabIndexOf(b));
        tabDialog = document.createElement('div');
        tabDialog.className = 'taborder';
        tabDialog.dataset.surface = container || FORM_NAME;
        tabDialog.dataset.empty = names.length === 0 ? '1' : '0';
        const title = document.createElement('h3');
        title.textContent = ui('tabOrderOf', 'Tab order of {surface}', { surface: container || FORM_NAME });
        const list = document.createElement('ol');
        let picked = names.length > 0 ? names[0] : null;
        const paint = () => {
            list.textContent = '';
            names.forEach((name, index) => {
                const item = document.createElement('li');
                if (name === picked) {
                    item.classList.add('picked');
                }
                const label = document.createElement('span');
                label.textContent = name;
                const at = document.createElement('span');
                at.className = 'at';
                at.textContent = String(index);
                item.append(label, at);
                item.addEventListener('click', () => {
                    picked = name;
                    paint();
                });
                list.appendChild(item);
            });
            const at = picked ? names.indexOf(picked) : -1;
            up.disabled = at <= 0;
            down.disabled = at < 0 || at >= names.length - 1;
        };
        const move = (delta) => {
            const at = names.indexOf(picked);
            const to = at + delta;
            if (at < 0 || to < 0 || to >= names.length) {
                return;
            }
            names.splice(to, 0, names.splice(at, 1)[0]);
            paint();
        };
        const up = document.createElement('button');
        up.dataset.action = 'up';
        up.textContent = ui('moveUp', 'Move Up');
        up.addEventListener('click', () => move(-1));
        const down = document.createElement('button');
        down.dataset.action = 'down';
        down.textContent = ui('moveDown', 'Move Down');
        down.addEventListener('click', () => move(1));
        const apply = document.createElement('button');
        apply.dataset.action = 'ok';
        apply.className = 'primary';
        apply.textContent = ui('ok', 'OK');
        apply.disabled = names.length === 0;
        apply.addEventListener('click', () => {
            post({ type: 'tabOrder', container, names });
            closeTabOrder();
        });
        const cancel = document.createElement('button');
        cancel.dataset.action = 'cancel';
        cancel.textContent = ui('cancel', 'Cancel');
        cancel.addEventListener('click', closeTabOrder);
        const row = document.createElement('div');
        row.className = 'row';
        row.append(up, down, cancel, apply);
        tabDialog.append(title, list, row);
        document.body.appendChild(tabDialog);
        if (names.length === 0) {
            title.textContent = ui('tabOrderEmpty', 'Nothing on {surface} carries a tab order', {
                surface: container || FORM_NAME,
            });
        }
        paint();
    };
    // ALIGN and MAKE SAME SIZE: computed here, where the geometry already
    // lives in points, and sent as ONE batch so six controls move in one
    // write and one undo step. The anchor never moves - it is the ruler.
    const applyBatch = (compute) => {
        const set = selectionSet();
        if (set.length < 2 || !selected) {
            return;
        }
        const anchor = geometryOf(selected);
        const items = [];
        for (const el of set) {
            if (el === selected) {
                continue;
            }
            const was = geometryOf(el);
            const next = compute(anchor, was);
            if (
                next.left === was.left &&
                next.top === was.top &&
                next.width === was.width &&
                next.height === was.height
            ) {
                continue;
            }
            setGeometry(el, next);
            items.push({ name: el.dataset.name, ...next });
        }
        layHandles();
        if (items.length > 0) {
            post({ type: 'geometryBatch', anchor: selected.dataset.name, items });
        }
    };
    alignPick?.addEventListener('change', () => {
        const how = alignPick.value;
        alignPick.value = '';
        if (!how) {
            return;
        }
        applyBatch((anchor, was) => {
            const next = { ...was };
            if (how === 'left') {
                next.left = anchor.left;
            }
            if (how === 'right') {
                next.left = anchor.left + anchor.width - was.width;
            }
            if (how === 'centers') {
                next.left = anchor.left + (anchor.width - was.width) / 2;
            }
            if (how === 'top') {
                next.top = anchor.top;
            }
            if (how === 'bottom') {
                next.top = anchor.top + anchor.height - was.height;
            }
            if (how === 'middles') {
                next.top = anchor.top + (anchor.height - was.height) / 2;
            }
            next.left = Math.max(0, Math.round(next.left * 100) / 100);
            next.top = Math.max(0, Math.round(next.top * 100) / 100);
            return next;
        });
    });
    sizePick?.addEventListener('change', () => {
        const how = sizePick.value;
        sizePick.value = '';
        if (!how) {
            return;
        }
        applyBatch((anchor, was) => ({
            ...was,
            width: how === 'height' ? was.width : anchor.width,
            height: how === 'width' ? was.height : anchor.height,
        }));
    });

    tabOrderBtn?.addEventListener('click', openTabOrder);
    xlideWebview.bindDismiss(() => {
        if (tabDialog) {
            closeTabOrder();
        }
    });

    if (selected) {
        layHandles();
    }
    syncCommandButtons();
    renderProps(selected ? selected.dataset.name : '');

    // Neighbor snapping: edges and centers of siblings on the same surface.
    const guides = [];
    const clearGuides = () => {
        guides.splice(0).forEach((g) => g.remove());
    };
    const snapLines = (surface, except) => {
        const xs = [];
        const ys = [];
        surface.querySelectorAll(':scope > .ctl').forEach((c) => {
            if (c === except) {
                return;
            }
            const g = geometryOf(c);
            xs.push(g.left, g.left + g.width, g.left + g.width / 2);
            ys.push(g.top, g.top + g.height, g.top + g.height / 2);
        });
        return { xs, ys };
    };
    const snapValue = (value, lines) => {
        for (const line of lines) {
            if (Math.abs(value - line) <= SNAP_TOL) {
                return line;
            }
        }
        return null;
    };
    const drawGuide = (surface, axis, pt) => {
        const g = document.createElement('div');
        g.className = 'guide ' + axis;
        if (axis === 'v') {
            g.style.left = pt + 'pt';
        } else {
            g.style.top = pt + 'pt';
        }
        surface.appendChild(g);
        guides.push(g);
    };

    // The FORM itself is selectable: a click on the empty face activates
    // it (the VBE's own gesture), outlining the dialog and laying resize
    // handles on the edges a form can grow by - east, south, southeast.
    // Position is not a form property, so there is no move gesture.
    const dialog = document.querySelector('.dialog');
    const client = document.querySelector('.client');
    const formHandles = [];
    const clearFormHandles = () => {
        formHandles.splice(0).forEach((h) => h.remove());
    };
    const layFormHandles = () => {
        clearFormHandles();
        if (!dialog.classList.contains('form-selected')) {
            return;
        }
        for (const dir of ['e', 's', 'se']) {
            const h = document.createElement('div');
            h.className = 'form-handle';
            h.dataset.dir = dir;
            h.style.cursor = dir + '-resize';
            if (dir === 'e') {
                h.style.right = '-4px';
                h.style.top = 'calc(50% - 4px)';
            }
            if (dir === 's') {
                h.style.bottom = '-4px';
                h.style.left = 'calc(50% - 4px)';
            }
            if (dir === 'se') {
                h.style.right = '-4px';
                h.style.bottom = '-4px';
            }
            dialog.appendChild(h);
            formHandles.push(h);
        }
    };
    const selectForm = () => {
        select(null);
        dialog.classList.add('form-selected');
        layFormHandles();
        renderProps('');
    };
    const deselectForm = () => {
        dialog.classList.remove('form-selected');
        clearFormHandles();
    };
    if (dialog.classList.contains('form-selected')) {
        layFormHandles();
    }

    // Markup caret to canvas selection sync: moving the caret inside the
    // markup pane highlights the enclosing control (or form) on the canvas
    // without stealing focus from the textarea. Supports both MSForms/Access
    // XML tags and VB6 Begin/End header blocks (including control arrays).
    const XML_ROOT_TAGS = new Set(['form', 'report']);
    const XML_CONTAINER_SKIP_TAGS = new Set(['page', 'section']);
    const extractXmlAttr = (attrsText, attrName) => {
        const target = attrName.toLowerCase();
        const re = /([A-Za-z_][A-Za-z0-9_.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
        let m;
        while ((m = re.exec(attrsText)) !== null) {
            if (m[1].toLowerCase() === target) {
                return m[2] !== undefined ? m[2] : m[3];
            }
        }
        return null;
    };
    const pickXmlTarget = (node, ancestorStack) => {
        if (node) {
            const lowerTag = node.tag.toLowerCase();
            if (XML_ROOT_TAGS.has(lowerTag)) {
                return '';
            }
            if (node.name && !XML_CONTAINER_SKIP_TAGS.has(lowerTag)) {
                return node.name;
            }
        }
        for (let k = ancestorStack.length - 1; k >= 0; k--) {
            const anc = ancestorStack[k];
            const lowerTag = anc.tag.toLowerCase();
            if (XML_ROOT_TAGS.has(lowerTag)) {
                return '';
            }
            if (anc.name && !XML_CONTAINER_SKIP_TAGS.has(lowerTag)) {
                return anc.name;
            }
        }
        return null;
    };
    const resolveXmlControlAtOffset = (text, offset, lineStart, lineEnd) => {
        const stack = [];
        let directMatch = null;
        let lineMatchBefore = null;
        let lineMatchAfter = null;
        let enclosingAtOffset = null;
        let capturedEnclosing = false;

        const len = text.length;
        let i = 0;
        while (i < len) {
            if (!capturedEnclosing && i >= offset) {
                enclosingAtOffset = pickXmlTarget(null, stack);
                capturedEnclosing = true;
            }
            const lt = text.indexOf('<', i);
            if (lt < 0) {
                break;
            }
            if (!capturedEnclosing && lt > offset) {
                enclosingAtOffset = pickXmlTarget(null, stack);
                capturedEnclosing = true;
            }
            if (text.startsWith('<!--', lt)) {
                const endComment = text.indexOf('-->', lt + 4);
                i = endComment < 0 ? len : endComment + 3;
                continue;
            }
            let j = lt + 1;
            let quote = '';
            while (j < len) {
                const ch = text[j];
                if (quote) {
                    if (ch === quote) {
                        quote = '';
                    }
                } else if (ch === '"' || ch === "'") {
                    quote = ch;
                } else if (ch === '>') {
                    break;
                }
                j++;
            }
            if (j >= len) {
                const partial = text.slice(lt + 1);
                const pm = /^([A-Za-z_][A-Za-z0-9_.-]*)([\s\S]*)$/.exec(partial);
                if (pm && offset >= lt) {
                    const partialNode = { tag: pm[1], name: extractXmlAttr(pm[2], 'Name') };
                    directMatch = pickXmlTarget(partialNode, stack);
                }
                break;
            }
            const tagEnd = j + 1;
            const inner = text.slice(lt + 1, j).trim();
            const isClose = inner.startsWith('/');
            const isSelfClose = !isClose && inner.endsWith('/');
            let resolvedForTag = null;

            if (isClose) {
                const closeName = inner.slice(1).trim().split(/\s+/)[0] || '';
                let popped = null;
                for (let k = stack.length - 1; k >= 0; k--) {
                    if (stack[k].tag.toLowerCase() === closeName.toLowerCase()) {
                        popped = stack[k];
                        stack.length = k;
                        break;
                    }
                }
                resolvedForTag = pickXmlTarget(popped, stack);
            } else {
                const body = isSelfClose ? inner.slice(0, -1).trim() : inner;
                const tm = /^([A-Za-z_][A-Za-z0-9_.-]*)([\s\S]*)$/.exec(body);
                if (tm) {
                    const node = { tag: tm[1], name: extractXmlAttr(tm[2], 'Name') };
                    resolvedForTag = pickXmlTarget(node, stack);
                    if (!isSelfClose) {
                        stack.push(node);
                    }
                }
            }

            if (offset >= lt && offset <= tagEnd) {
                directMatch = resolvedForTag;
                capturedEnclosing = true;
            } else if (tagEnd > lineStart && lt <= lineEnd) {
                if (lt > offset && lineMatchAfter === null) {
                    lineMatchAfter = resolvedForTag;
                } else if (tagEnd <= offset) {
                    lineMatchBefore = resolvedForTag;
                }
            }
            i = tagEnd;
        }

        if (!capturedEnclosing) {
            enclosingAtOffset = pickXmlTarget(null, stack);
        }
        if (directMatch !== null) {
            return directMatch;
        }
        if (lineMatchAfter !== null) {
            return lineMatchAfter;
        }
        if (lineMatchBefore !== null) {
            return lineMatchBefore;
        }
        return enclosingAtOffset;
    };
    const resolveVb6ControlAtLine = (lines, caretLine) => {
        const stack = [];
        const blocks = [];
        let propGroupDepth = 0;
        for (let i = 0; i < lines.length; i++) {
            const line = lines[i];
            const begin = /^\s*Begin\s+(\S+)\s+(\S+)/i.exec(line);
            if (begin) {
                const block = {
                    name: begin[2],
                    index: null,
                    startLine: i,
                    endLine: lines.length - 1,
                    depth: stack.length,
                };
                stack.push(block);
                blocks.push(block);
                propGroupDepth = 0;
                continue;
            }
            if (/^\s*BeginProperty\b/i.test(line)) {
                propGroupDepth += 1;
                continue;
            }
            if (/^\s*EndProperty\b/i.test(line)) {
                propGroupDepth = Math.max(0, propGroupDepth - 1);
                continue;
            }
            if (/^\s*End\s*$/i.test(line)) {
                propGroupDepth = 0;
                const closed = stack.pop();
                if (closed) {
                    closed.endLine = i;
                }
                continue;
            }
            if (propGroupDepth === 0 && stack.length > 0) {
                const idx = /^\s*Index\s*=\s*(\d+)\b/i.exec(line);
                if (idx) {
                    stack[stack.length - 1].index = idx[1];
                }
            }
        }
        let best = null;
        for (const block of blocks) {
            if (caretLine >= block.startLine && caretLine <= block.endLine) {
                if (!best || block.depth >= best.depth) {
                    best = block;
                }
            }
        }
        if (!best) {
            return null;
        }
        if (best.depth === 0) {
            return '';
        }
        return best.index !== null ? best.name + '(' + best.index + ')' : best.name;
    };
    const resolveMarkupCaretTarget = (text, caretOffset) => {
        if (!text || text.length > MK_PAINT_LIMIT) {
            return null;
        }
        const offset = Math.max(0, Math.min(caretOffset, text.length));
        const lines = text.split(/\r?\n/);
        const firstNonBlank = lines.find((l) => l.trim() !== '') || '';
        const beforeCaret = text.slice(0, offset);
        const caretLine = beforeCaret.split('\n').length - 1;
        if (/^\s*(?:VERSION\s+\d|Object\s*=|Begin\s+)/i.test(firstNonBlank)) {
            return resolveVb6ControlAtLine(lines, caretLine);
        }
        const prevNl = offset > 0 ? text.lastIndexOf('\n', offset - 1) : -1;
        const lineStart = prevNl < 0 ? 0 : prevNl + 1;
        const nextNl = text.indexOf('\n', offset);
        let lineEnd = nextNl < 0 ? text.length : nextNl;
        if (lineEnd > lineStart && text[lineEnd - 1] === '\r') {
            lineEnd -= 1;
        }
        return resolveXmlControlAtOffset(text, offset, lineStart, lineEnd);
    };
    const findCanvasControlByName = (name) => {
        const wanted = name.toLowerCase();
        for (const el of document.querySelectorAll('.ctl[data-name]')) {
            if ((el.dataset.name || '').toLowerCase() === wanted) {
                return el;
            }
        }
        return null;
    };
    const revealHiddenPagesFor = (el) => {
        let page = el.closest('.page[hidden]');
        while (page) {
            const area = page.closest('.multipage');
            if (area && page.id) {
                area.querySelectorAll(':scope > .tabs > .tab').forEach((t) => {
                    t.classList.toggle('active', t.dataset.page === page.id);
                });
                area.querySelectorAll(':scope > .pagearea > .page').forEach((p) => {
                    p.hidden = p !== page;
                });
            }
            page = area && area.parentElement ? area.parentElement.closest('.page[hidden]') : null;
        }
    };
    const syncSelectionFromMarkupCaret = () => {
        if (!markupText || !dialog) {
            return;
        }
        const caret = typeof markupText.selectionStart === 'number' ? markupText.selectionStart : 0;
        const text = markupText.value;
        const prevNl = caret > 0 ? text.lastIndexOf('\n', caret - 1) : -1;
        const lineStart = prevNl < 0 ? 0 : prevNl + 1;
        const nextNl = text.indexOf('\n', caret);
        const lineEnd = nextNl < 0 ? text.length : nextNl;
        const lineText = text.slice(lineStart, lineEnd);
        const caretLine = text.slice(0, lineStart).split('\n').length - 1;
        const multiTagLine = (lineText.match(/</g) || []).length > 1;
        const currentCanvasTarget = selected
            ? selected.dataset.name || ''
            : dialog.classList.contains('form-selected')
              ? ''
              : null;

        if (
            caretLine === lastMarkupSyncLine &&
            !lastMarkupSyncMultiTag &&
            !multiTagLine &&
            lastMarkupSyncTarget !== null &&
            currentCanvasTarget !== null &&
            currentCanvasTarget.toLowerCase() === lastMarkupSyncTarget.toLowerCase()
        ) {
            return;
        }

        const target = resolveMarkupCaretTarget(text, caret);
        if (target === null) {
            return;
        }
        if (target === '') {
            if (selected !== null || !dialog.classList.contains('form-selected')) {
                selectForm();
            }
            lastMarkupSyncLine = caretLine;
            lastMarkupSyncTarget = '';
            lastMarkupSyncMultiTag = multiTagLine;
            return;
        }
        const el = findCanvasControlByName(target);
        if (!el) {
            lastMarkupSyncTarget = null;
            return;
        }
        revealHiddenPagesFor(el);
        const resolvedName = el.dataset.name || target;
        if (selected !== el || !el.classList.contains('selected') || lastMarkupSyncTarget !== resolvedName) {
            deselectForm();
            select(el);
        }
        lastMarkupSyncLine = caretLine;
        lastMarkupSyncTarget = resolvedName;
        lastMarkupSyncMultiTag = multiTagLine;
    };
    if (markupText) {
        markupText.addEventListener('click', syncSelectionFromMarkupCaret);
        markupText.addEventListener('keyup', syncSelectionFromMarkupCaret);
        markupText.addEventListener('select', syncSelectionFromMarkupCaret);
        document.addEventListener('selectionchange', () => {
            if (document.activeElement === markupText) {
                syncSelectionFromMarkupCaret();
            }
        });
        if (savedState.markupFocus && !selected && !dialog.classList.contains('form-selected')) {
            syncSelectionFromMarkupCaret();
        }
    }

    // Zoom scales the DIALOG - handles, guides, and grid dots ride along -
    // and every pointer-to-points conversion divides the factor back out,
    // so the model always sees true points. The select picks presets;
    // Ctrl+wheel glides on an exponential curve between them; the label
    // always tells the truth. The choice survives re-renders.
    const zoomPick = document.getElementById('zoomPick');
    const zoomShow = document.getElementById('zoomShow');
    const syncZoomShow = (userZoom) => {
        if (!zoomShow) {
            return;
        }
        const pct = Math.round(userZoom * 100);
        const pickedPct = Math.round((parseFloat(zoomPick.value) || 1) * 100);
        zoomShow.textContent = pct === pickedPct ? '' : pct + '%';
    };
    const paintZoom = () => {
        const ui = parseFloat(zoomPick.value) || 1;
        ZOOM = ui * FORM_ZOOM;
        dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
        dialog.style.transformOrigin = 'top left';
        syncZoomShow(ui);
    };
    if (typeof savedState.zoom === 'number' && Number.isFinite(savedState.zoom) && savedState.zoom > 0) {
        if ([...zoomPick.options].some((o) => Number(o.value) === savedState.zoom)) {
            zoomPick.value = String(savedState.zoom);
            paintZoom();
        } else {
            ZOOM = Math.min(4, Math.max(0.25, savedState.zoom * FORM_ZOOM));
            dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
            dialog.style.transformOrigin = 'top left';
            syncZoomShow(ZOOM / FORM_ZOOM);
        }
    } else {
        paintZoom();
    }
    zoomPick.addEventListener('change', () => {
        paintZoom();
        saveToggles();
    });

    const setTrailingLabelText = (controlEl, text) => {
        if (controlEl && controlEl.nextSibling && controlEl.nextSibling.nodeType === 3) {
            controlEl.nextSibling.nodeValue = text;
        }
    };
    const setLeadingLabelText = (controlEl, text) => {
        if (controlEl && controlEl.previousSibling && controlEl.previousSibling.nodeType === 3) {
            controlEl.previousSibling.nodeValue = text;
        }
    };
    const applyI18n = (m) => {
        if (m.lang) {
            document.documentElement.lang = m.lang;
        }
        if (m.dir) {
            document.documentElement.dir = m.dir;
        }
        UI = m.ui || UI;

        const tbLabel =
            document.getElementById('toolboxLabel') || document.querySelector('#toolbar > span:first-child');
        if (tbLabel) {
            tbLabel.textContent = ui('addLabel', 'Add:');
        }
        setTrailingLabelText(gridBox, ui('grid6pt', 'Grid 6pt'));
        setTrailingLabelText(neighborsBox, ui('snapNeighbors', 'Snap to neighbors'));

        if (zFrontBtn) {
            zFrontBtn.title = ui('frontTitle', 'Bring the selected control to the front');
            zFrontBtn.textContent = ui('front', 'Front');
        }
        if (zBackBtn) {
            zBackBtn.title = ui('backTitle', 'Send the selected control to the back');
            zBackBtn.textContent = ui('back', 'Back');
        }
        if (tabOrderBtn) {
            tabOrderBtn.title = ui('tabOrderTitle', 'Set the tab order of this surface');
            tabOrderBtn.textContent = ui('tabOrder', 'Tab Order');
        }
        if (alignPick) {
            alignPick.title = ui('alignTitle', 'Align the selection to the anchor - the control selected first');
            const alignLabels = {
                '': ['alignPlaceholder', 'Align...'],
                left: ['alignLefts', 'Lefts'],
                centers: ['alignCenters', 'Centers'],
                right: ['alignRights', 'Rights'],
                top: ['alignTops', 'Tops'],
                middles: ['alignMiddles', 'Middles'],
                bottom: ['alignBottoms', 'Bottoms'],
            };
            for (const opt of alignPick.options) {
                const entry = alignLabels[opt.value];
                if (entry) {
                    opt.textContent = ui(entry[0], entry[1]);
                }
            }
        }
        if (sizePick) {
            sizePick.title = ui('sameSizeTitle', 'Make the selection the same size as the anchor');
            const sizeLabels = {
                '': ['sameSizePlaceholder', 'Same size...'],
                width: ['sameSizeWidth', 'Width'],
                height: ['sameSizeHeight', 'Height'],
                both: ['sameSizeBoth', 'Both'],
            };
            for (const opt of sizePick.options) {
                const entry = sizeLabels[opt.value];
                if (entry) {
                    opt.textContent = ui(entry[0], entry[1]);
                }
            }
        }
        setLeadingLabelText(zoomPick, ui('zoomLabel', 'Zoom') + ' ');
        const diag = document.querySelector('#toolbar .diag');
        if (diag && diag.dataset.missing) {
            diag.textContent = ui('notRendered', '\u26a0 not rendered: {items}', { items: diag.dataset.missing });
        }

        if (gripDots) {
            gripDots.title = ui('resizeSplitTitle', 'Drag to resize the split between the designer and the markup');
        }
        paintSplit();
        syncToolbarHeight();

        if (propsBody) {
            const collapseBtn = propsBody.querySelector('.props-collapse');
            if (collapseBtn) {
                collapseBtn.title = propsCollapsed
                    ? ui('expandPropsTitle', 'Expand the properties pane')
                    : ui('collapsePropsTitle', 'Collapse the properties pane');
            }
            propsBody.querySelectorAll('.swatch').forEach((sw) => {
                sw.title = ui('pickColorTitle', 'Pick a color');
            });
            propsBody.querySelectorAll('.fontdrop').forEach((fd) => {
                fd.title = ui('pickFontTitle', 'Pick a font');
            });
            propsBody.querySelectorAll('option[data-default-option="1"]').forEach((opt) => {
                opt.textContent = ui('defaultOption', '(default)');
            });
        }

        if (tabDialog && tabDialog.isConnected) {
            const surfaceName = tabDialog.dataset.surface || FORM_NAME;
            const isEmpty = tabDialog.dataset.empty === '1';
            const h3 = tabDialog.querySelector('h3');
            if (h3) {
                h3.textContent = isEmpty
                    ? ui('tabOrderEmpty', 'Nothing on {surface} carries a tab order', { surface: surfaceName })
                    : ui('tabOrderOf', 'Tab order of {surface}', { surface: surfaceName });
            }
            const upBtn = tabDialog.querySelector('button[data-action="up"]');
            if (upBtn) {
                upBtn.textContent = ui('moveUp', 'Move Up');
            }
            const downBtn = tabDialog.querySelector('button[data-action="down"]');
            if (downBtn) {
                downBtn.textContent = ui('moveDown', 'Move Down');
            }
            const cancelBtn = tabDialog.querySelector('button[data-action="cancel"]');
            if (cancelBtn) {
                cancelBtn.textContent = ui('cancel', 'Cancel');
            }
            const okBtn = tabDialog.querySelector('button[data-action="ok"]');
            if (okBtn) {
                okBtn.textContent = ui('ok', 'OK');
            }
        }
    };
    document.addEventListener(
        'wheel',
        (e) => {
            if (!e.ctrlKey || e.target.closest('.markup-pane')) {
                return;
            }
            e.preventDefault();
            // The wheel glides the TOTAL scale; paintZoom would snap it back
            // to the select's preset, so the transform applies directly and
            // the label and saved state speak in user-zoom units.
            ZOOM = Math.min(4, Math.max(0.25, ZOOM * Math.exp(-e.deltaY * 0.0015)));
            dialog.style.transform = ZOOM === 1 ? '' : 'scale(' + ZOOM + ')';
            dialog.style.transformOrigin = 'top left';
            syncZoomShow(ZOOM / FORM_ZOOM);
            mergeState({ zoom: ZOOM / FORM_ZOOM });
        },
        { passive: false },
    );

    let formDrag = null;
    let drag = null;
    let marquee = null;
    document.addEventListener('pointerdown', (e) => {
        if (e.target.closest('.props') || e.target.closest('.split-grip') || e.target.closest('.markup-pane')) {
            return;
        }
        const formHandle = e.target.closest('.form-handle');
        if (formHandle) {
            // The client's size lives in the STYLESHEET until the first
            // live resize writes an inline value, so the seed measures
            // the box - a NaN seed made every frame a silent no-op.
            const rect = client.getBoundingClientRect();
            formDrag = {
                dir: formHandle.dataset.dir,
                x: e.clientX,
                y: e.clientY,
                width: px2pt(rect.width),
                height: px2pt(rect.height),
            };
            client.classList.add('gesture-resize');
            client.style.cursor = formHandle.dataset.dir + '-resize';
            e.preventDefault();
            return;
        }
        const handle = e.target.closest('.handle');
        if (handle && selected) {
            drag = {
                kind: 'resize',
                dir: handle.dataset.dir,
                el: selected,
                start: geometryOf(selected),
                x: e.clientX,
                y: e.clientY,
            };
            document.body.dataset.dragging = '1';
            e.preventDefault();
            return;
        }
        if (armedKind) {
            const surface = e.target.closest('[data-surface]');
            if (surface) {
                const rect = surface.getBoundingClientRect();
                let left = px2pt(e.clientX - rect.left);
                let top = px2pt(e.clientY - rect.top);
                if (gridOn()) {
                    left = Math.round(left / GRID) * GRID;
                    top = Math.round(top / GRID) * GRID;
                }
                post({
                    type: 'add',
                    container: surface.dataset.surface,
                    controlKind: armedKind,
                    left: Math.max(0, left),
                    top: Math.max(0, top),
                });
                disarm();
            }
            return;
        }
        const ctl = e.target.closest('.ctl[data-name]');
        if (ctl) {
            // The innermost control under the pointer wins; a click on a
            // frame's child selects the child, not the frame. Ctrl or Shift
            // EXTENDS instead: the first control picked stays the anchor,
            // because Align and Make Same Size measure against it.
            if (e.ctrlKey || e.metaKey || e.shiftKey) {
                toggleCoSelected(ctl);
                e.preventDefault();
                return;
            }
            // Dragging a control that is ALREADY in the selection carries
            // the whole selection, the way the VBE does - but only while
            // they share a surface, because a group cannot be reparented
            // into one container by a single drop. Anything else is a
            // fresh single pick, which drops the co-selection.
            const set = selectionSet();
            const group =
                set.length > 1 && set.indexOf(ctl) >= 0 && set.every((el) => el.parentElement === ctl.parentElement)
                    ? set.map((el) => ({ el, start: geometryOf(el) }))
                    : null;
            if (!group) {
                select(ctl);
            }
            drag = { kind: 'move', el: ctl, start: geometryOf(ctl), x: e.clientX, y: e.clientY, moved: false, group };
            document.body.dataset.dragging = '';
            e.preventDefault();
        } else if (e.target.closest('.client')) {
            // The empty face: a press starts a RUBBER BAND, and a press that
            // never moves falls back to activating the form itself - the
            // gesture the canvas has always had.
            const surface = e.target.closest('[data-surface]') || client;
            const rect = surface.getBoundingClientRect();
            marquee = {
                surface,
                x: e.clientX,
                y: e.clientY,
                originLeft: e.clientX - rect.left,
                originTop: e.clientY - rect.top,
                box: null,
            };
            selectForm();
        } else if (!e.target.closest('.toolbar')) {
            select(null);
            deselectForm();
        }
        if (ctl) {
            deselectForm();
        }
        if (drag) {
            if (drag.kind === 'move') {
                client.classList.add('gesture-move');
            } else {
                client.classList.add('gesture-resize');
            }
            if (drag.kind === 'resize') {
                client.style.cursor = drag.dir + '-resize';
            }
        }
    });

    document.addEventListener('pointermove', (e) => {
        if (marquee) {
            // The band lives ON the surface, so its rectangle is already in
            // that surface's coordinates - the same ones the hit test uses.
            if (!marquee.box) {
                if (Math.abs(e.clientX - marquee.x) + Math.abs(e.clientY - marquee.y) < 3) {
                    return;
                }
                marquee.box = document.createElement('div');
                marquee.box.className = 'marquee';
                marquee.surface.appendChild(marquee.box);
            }
            const rect = marquee.surface.getBoundingClientRect();
            const nowLeft = e.clientX - rect.left;
            const nowTop = e.clientY - rect.top;
            const left = Math.min(marquee.originLeft, nowLeft);
            const top = Math.min(marquee.originTop, nowTop);
            marquee.box.style.left = px2pt(left) + 'pt';
            marquee.box.style.top = px2pt(top) + 'pt';
            marquee.box.style.width = px2pt(Math.abs(nowLeft - marquee.originLeft)) + 'pt';
            marquee.box.style.height = px2pt(Math.abs(nowTop - marquee.originTop)) + 'pt';
            return;
        }
        if (formDrag) {
            let width = formDrag.width;
            let height = formDrag.height;
            if (formDrag.dir.includes('e')) {
                width = Math.max(60, formDrag.width + px2pt(e.clientX - formDrag.x));
            }
            if (formDrag.dir.includes('s')) {
                height = Math.max(40, formDrag.height + px2pt(e.clientY - formDrag.y));
            }
            if (gridOn()) {
                width = Math.round(width / GRID) * GRID;
                height = Math.round(height / GRID) * GRID;
            }
            formDrag.liveWidth = width;
            formDrag.liveHeight = height;
            client.style.width = width + 'pt';
            client.style.height = height + 'pt';
            dialog.style.width = width + 'pt';
            return;
        }
        if (!drag) {
            return;
        }
        const dx = px2pt(e.clientX - drag.x);
        const dy = px2pt(e.clientY - drag.y);
        if (Math.abs(dx) + Math.abs(dy) > 0.5) {
            drag.moved = true;
            document.body.dataset.dragging = '1';
            // A control being carried lifts above its siblings and goes
            // transparent to the pointer, so it is never hidden by what it
            // passes over and never answers its own hit test.
            if (drag.kind === 'move') {
                (drag.group ? drag.group.map((m) => m.el) : [drag.el]).forEach((el) => el.classList.add('dragging'));
            }
        }
        clearGuides();
        const lines = neighborsOn() ? snapLines(drag.el.parentElement, drag.el) : { xs: [], ys: [] };
        if (drag.kind === 'move') {
            let left = drag.start.left + dx;
            let top = drag.start.top + dy;
            if (gridOn()) {
                left = Math.round(left / GRID) * GRID;
                top = Math.round(top / GRID) * GRID;
            }
            const g = drag.start;
            for (const edge of [left, left + g.width, left + g.width / 2]) {
                const hit = snapValue(edge, lines.xs);
                if (hit !== null) {
                    left += hit - edge;
                    drawGuide(drag.el.parentElement, 'v', hit);
                    break;
                }
            }
            for (const [edge] of [[top], [top + g.height], [top + g.height / 2]]) {
                const hit = snapValue(edge, lines.ys);
                if (hit !== null) {
                    top += hit - edge;
                    drawGuide(drag.el.parentElement, 'h', hit);
                    break;
                }
            }
            if (drag.group) {
                // One clamped shift for the group, so the spacing holds.
                const dl = left - drag.start.left;
                const dt = top - drag.start.top;
                const shiftX = Math.max(dl, -Math.min(...drag.group.map((m) => m.start.left)));
                const shiftY = Math.max(dt, -Math.min(...drag.group.map((m) => m.start.top)));
                for (const m of drag.group) {
                    setGeometry(m.el, { left: m.start.left + shiftX, top: m.start.top + shiftY });
                }
                layHandles();
                return;
            }
            setGeometry(drag.el, { left: Math.max(0, left), top: Math.max(0, top) });
            // Carrying over a DIFFERENT surface offers reparenting: the
            // prospective home lights up, and the drop lands there. The
            // carried control is pointer-transparent, so the hit test sees
            // through it and a Frame can never offer itself.
            document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
            if (drag.moved) {
                const under = document.elementFromPoint(e.clientX, e.clientY);
                const over = under && under.closest('[data-surface]');
                if (over && over !== drag.el.parentElement) {
                    over.classList.add('drop-target');
                }
            }
        } else {
            const g = { ...drag.start };
            const dir = drag.dir;
            if (dir.includes('e')) {
                g.width = Math.max(6, drag.start.width + dx);
            }
            if (dir.includes('s')) {
                g.height = Math.max(6, drag.start.height + dy);
            }
            if (dir.includes('w')) {
                const rightEdge = drag.start.left + drag.start.width;
                g.left = Math.max(0, Math.min(rightEdge - 6, drag.start.left + dx));
                g.width = Math.max(6, rightEdge - g.left);
            }
            if (dir.includes('n')) {
                const bottomEdge = drag.start.top + drag.start.height;
                g.top = Math.max(0, Math.min(bottomEdge - 6, drag.start.top + dy));
                g.height = Math.max(6, bottomEdge - g.top);
            }
            if (gridOn()) {
                if (dir.includes('e')) {
                    g.width = Math.max(6, Math.round((g.left + g.width) / GRID) * GRID - g.left);
                }
                if (dir.includes('s')) {
                    g.height = Math.max(6, Math.round((g.top + g.height) / GRID) * GRID - g.top);
                }
                if (dir.includes('w')) {
                    const r = g.left + g.width;
                    g.left = Math.max(0, Math.min(r - 6, Math.round(g.left / GRID) * GRID));
                    g.width = Math.max(6, r - g.left);
                }
                if (dir.includes('n')) {
                    const b = g.top + g.height;
                    g.top = Math.max(0, Math.min(b - 6, Math.round(g.top / GRID) * GRID));
                    g.height = Math.max(6, b - g.top);
                }
            }
            const right = snapValue(g.left + g.width, lines.xs);
            if (right !== null && dir.includes('e')) {
                g.width = right - g.left;
                drawGuide(drag.el.parentElement, 'v', right);
            }
            const bottom = snapValue(g.top + g.height, lines.ys);
            if (bottom !== null && dir.includes('s')) {
                g.height = bottom - g.top;
                drawGuide(drag.el.parentElement, 'h', bottom);
            }
            setGeometry(drag.el, g);
        }
        layHandles();
    });

    document.addEventListener('pointerup', (e) => {
        if (marquee) {
            // Everything the band TOUCHES on that surface, in document order
            // so the anchor is predictable: the first one is the ruler.
            const band = marquee.box?.getBoundingClientRect();
            const surface = marquee.surface;
            marquee.box?.remove();
            marquee = null;
            if (band && band.width > 0 && band.height > 0) {
                const hit = [...surface.querySelectorAll(':scope > .ctl[data-name]')].filter((el) => {
                    const r = el.getBoundingClientRect();
                    return r.left < band.right && r.right > band.left && r.top < band.bottom && r.bottom > band.top;
                });
                if (hit.length > 0) {
                    deselectForm();
                    select(hit[0]);
                    hit.slice(1).forEach((el) => toggleCoSelected(el));
                }
            }
            return;
        }
        if (formDrag) {
            // Commit the TRACKED size: the inline style is untouched when
            // the pointer never moved, and a no-move click posts nothing.
            const { width, height, liveWidth, liveHeight } = formDrag;
            formDrag = null;
            client.classList.remove('gesture-resize');
            client.style.cursor = '';
            if (liveWidth !== undefined && (liveWidth !== width || liveHeight !== height)) {
                post({ type: 'formResize', width: liveWidth, height: liveHeight });
            }
            return;
        }
        if (!drag) {
            return;
        }
        clearGuides();
        // NO local client shadow in this handler: a function-scoped one
        // here put the formDrag branch above into its temporal dead zone,
        // and every form-resize commit threw instead of posting (found by
        // the browser harness, 2026-08-30).
        client.classList.remove('gesture-move', 'gesture-resize');
        client.style.cursor = '';
        document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
        if (drag.group) {
            // The group commits as ONE batch: one write, one undo step.
            const items = [];
            for (const m of drag.group) {
                const now = geometryOf(m.el);
                m.el.classList.remove('dragging');
                if (now.left !== m.start.left || now.top !== m.start.top) {
                    items.push({ name: m.el.dataset.name, left: now.left, top: now.top });
                }
            }
            if (drag.moved && items.length > 0) {
                post({ type: 'geometryBatch', anchor: selected?.dataset.name, items });
            }
            drag = null;
            delete document.body.dataset.dragging;
            return;
        }
        if (drag.kind === 'move' && drag.moved) {
            // The hit test runs while the dragging class still holds the
            // carried control pointer-transparent - stripping it first made
            // the control catch its own drop, so the walk up found its OLD
            // surface and a cross-container drop silently became a move.
            const under = document.elementFromPoint(e.clientX, e.clientY);
            const surf = under && under.closest('[data-surface]');
            if (surf && surf !== drag.el.parentElement) {
                // The drop crossed containers: map the carried position into
                // the new surface and let the engine move the site there.
                const rect = drag.el.getBoundingClientRect();
                const srect = surf.getBoundingClientRect();
                let left = px2pt(rect.left - srect.left);
                let top = px2pt(rect.top - srect.top);
                if (gridOn()) {
                    left = Math.round(left / GRID) * GRID;
                    top = Math.round(top / GRID) * GRID;
                }
                drag.el.classList.remove('dragging');
                post({
                    type: 'reparent',
                    name: drag.el.dataset.name,
                    container: surf.dataset.surface,
                    left: Math.max(0, left),
                    top: Math.max(0, top),
                });
                drag = null;
                delete document.body.dataset.dragging;
                return;
            }
        }
        drag.el.classList.remove('dragging');
        const g = geometryOf(drag.el);
        const name = drag.el.dataset.name;
        const changed = drag.moved || drag.kind === 'resize';
        const different =
            g.left !== drag.start.left ||
            g.top !== drag.start.top ||
            g.width !== drag.start.width ||
            g.height !== drag.start.height;
        if (changed && different) {
            post({
                type: 'geometry',
                name,
                left: g.left,
                top: g.top,
                ...(drag.kind === 'resize' ? { width: g.width, height: g.height } : {}),
            });
        }
        drag = null;
        delete document.body.dataset.dragging;
    });

    // Delete takes the WHOLE selection: one control through the designer op
    // it has always used, several through the markup transform, which is
    // one document edit and so one Ctrl+Z for the lot.
    const removeSelection = () => {
        const names = selectionSet().map((el) => el.dataset.name);
        if (names.length === 0) {
            return;
        }
        post(names.length === 1 ? { type: 'remove', name: names[0] } : { type: 'removeMany', names });
    };

    document.addEventListener('keydown', (e) => {
        if (e.target.closest('.props') || e.target.closest('.markup-pane')) {
            return;
        }
        if (!selected) {
            return;
        }
        const name = selected.dataset.name;
        const step = e.shiftKey ? GRID : 1;
        // A nudge carries the WHOLE selection, and the shift is clamped
        // once for the group so the controls keep their spacing when one
        // of them reaches the edge.
        const move = (dl, dt) => {
            const set = selectionSet();
            const starts = set.map((el) => ({ el, g: geometryOf(el) }));
            const shiftX = Math.max(dl, -Math.min(...starts.map((s) => s.g.left)));
            const shiftY = Math.max(dt, -Math.min(...starts.map((s) => s.g.top)));
            for (const s of starts) {
                setGeometry(s.el, { left: s.g.left + shiftX, top: s.g.top + shiftY });
            }
            layHandles();
            if (set.length > 1) {
                post({
                    type: 'geometryBatch',
                    anchor: name,
                    items: starts.map((s) => {
                        const now = geometryOf(s.el);
                        return { name: s.el.dataset.name, left: now.left, top: now.top };
                    }),
                });
            } else {
                const now = geometryOf(selected);
                post({ type: 'geometry', name, left: now.left, top: now.top });
            }
        };
        if (e.key === 'ArrowLeft') {
            move(-step, 0);
            e.preventDefault();
        } else if (e.key === 'ArrowRight') {
            move(step, 0);
            e.preventDefault();
        } else if (e.key === 'ArrowUp') {
            move(0, -step);
            e.preventDefault();
        } else if (e.key === 'ArrowDown') {
            move(0, step);
            e.preventDefault();
        } else if (e.key === 'Delete') {
            removeSelection();
            e.preventDefault();
        }
    });

    const disarm = () => {
        armedKind = null;
        document.body.classList.remove('placing');
        document.querySelectorAll('.tool.armed').forEach((t) => t.classList.remove('armed'));
    };

    // The toolbox works both ways: press-and-DRAG carries a ghost of the
    // control onto a surface and drops it there; a plain CLICK arms the
    // kind for click-to-place. The default size the ghost shows is the
    // size the drop creates.
    const DEFAULT_SIZES = {
        Label: [72, 12],
        CommandButton: [72, 24],
        ToggleButton: [72, 24],
        CheckBox: [90, 15],
        OptionButton: [90, 15],
        ComboBox: [96, 18],
        TextBox: [96, 18],
        ListBox: [96, 60],
        Frame: [120, 90],
        Image: [72, 54],
        SpinButton: [13, 36],
        ScrollBar: [13, 90],
        TabStrip: [150, 90],
    };
    let toolDrag = null;
    const dropPoint = (surface, clientX, clientY) => {
        const rect = surface.getBoundingClientRect();
        let left = px2pt(clientX - rect.left);
        let top = px2pt(clientY - rect.top);
        if (gridOn()) {
            left = Math.round(left / GRID) * GRID;
            top = Math.round(top / GRID) * GRID;
        }
        return { left: Math.max(0, left), top: Math.max(0, top) };
    };
    document.querySelectorAll('.tool').forEach((tool) => {
        tool.addEventListener('pointerdown', (e) => {
            toolDrag = { kind: tool.dataset.kind, x: e.clientX, y: e.clientY, ghost: null, tool };
            e.preventDefault();
        });
    });
    document.addEventListener('pointermove', (e) => {
        if (!toolDrag) {
            return;
        }
        if (!toolDrag.ghost) {
            if (Math.abs(e.clientX - toolDrag.x) + Math.abs(e.clientY - toolDrag.y) < 4) {
                return;
            }
            toolDrag.ghost = document.createElement('div');
            toolDrag.ghost.className = 'ghost';
            const [w, h] = DEFAULT_SIZES[toolDrag.kind] ?? [72, 24];
            toolDrag.ghost.style.width = w + 'pt';
            toolDrag.ghost.style.height = h + 'pt';
            document.body.classList.add('placing');
        }
        // The ghost lives on the surface under the pointer, at the snapped
        // point the drop would use - so what you see is what you get.
        toolDrag.ghost.remove();
        const under = document.elementFromPoint(e.clientX, e.clientY);
        const surface = under && under.closest('[data-surface]');
        if (!surface) {
            return;
        }
        const p = dropPoint(surface, e.clientX, e.clientY);
        toolDrag.ghost.style.left = p.left + 'pt';
        toolDrag.ghost.style.top = p.top + 'pt';
        surface.appendChild(toolDrag.ghost);
    });
    document.addEventListener('pointerup', (e) => {
        if (!toolDrag) {
            return;
        }
        const wasDragging = !!toolDrag.ghost;
        const kind = toolDrag.kind;
        const tool = toolDrag.tool;
        if (toolDrag.ghost) {
            toolDrag.ghost.remove();
        }
        toolDrag = null;
        document.body.classList.remove('placing');
        if (wasDragging) {
            const under = document.elementFromPoint(e.clientX, e.clientY);
            const surface = under && under.closest('[data-surface]');
            if (surface) {
                const p = dropPoint(surface, e.clientX, e.clientY);
                post({ type: 'add', container: surface.dataset.surface, controlKind: kind, left: p.left, top: p.top });
            }
            return;
        }
        // No movement: a plain click, which toggles click-to-place.
        if (armedKind === kind) {
            disarm();
            return;
        }
        disarm();
        armedKind = kind;
        tool.classList.add('armed');
        document.body.classList.add('placing');
    });
    const cancelActiveDrags = () => {
        if (sashDrag) {
            sashDrag = false;
            mergeState({ propsWidth });
        }
        if (marquee) {
            marquee.box?.remove();
            marquee = null;
        }
        if (formDrag) {
            if (formDrag.liveWidth !== undefined) {
                client.style.width = formDrag.width + 'pt';
                client.style.height = formDrag.height + 'pt';
            }
            formDrag = null;
            client.classList.remove('gesture-resize');
            client.style.cursor = '';
        }
        if (drag) {
            clearGuides();
            client.classList.remove('gesture-move', 'gesture-resize');
            client.style.cursor = '';
            document.querySelectorAll('.drop-target').forEach((s) => s.classList.remove('drop-target'));
            if (drag.group) {
                for (const m of drag.group) {
                    m.el.classList.remove('dragging');
                    setGeometry(m.el, m.start);
                }
            } else {
                drag.el.classList.remove('dragging');
                setGeometry(drag.el, drag.start);
            }
            drag = null;
            delete document.body.dataset.dragging;
            layHandles();
        }
        if (toolDrag) {
            toolDrag.ghost?.remove();
            toolDrag = null;
            if (!armedKind) {
                document.body.classList.remove('placing');
            }
        }
    };
    document.addEventListener('pointercancel', cancelActiveDrags);
    window.addEventListener('blur', cancelActiveDrags);

    document.addEventListener('keyup', (e) => {
        if (e.target.closest('.props') || e.target.closest('.markup-pane')) {
            return;
        }
        if (e.key === 'Escape') {
            disarm();
            select(null);
            deselectForm();
        }
    });
    // Ctrl+Z/Y, Ctrl+S posted from INSIDE the page: key forwarding from
    // webviews to workbench keybindings has not proven reliable for
    // these, so the page speaks and the host acts on the DOCUMENT - undo
    // is text undo now, save is the only project write. Inside a field
    // only Ctrl+S is taken (flushing a pending markup edit first); the
    // field keeps its own native undo.
    //
    // F5 is NOT posted here: the custom editor is the active editor, so
    // the workbench keybinding (activeCustomEditorId) reaches the command
    // on its own. Posting as well ran it TWICE and stacked two consent
    // dialogs on one keypress.
    document.addEventListener('keydown', (e) => {
        if (!(e.ctrlKey || e.metaKey)) {
            return;
        }
        const key = e.key.toLowerCase();
        const inField = e.target.closest('input, textarea, select');
        // COPY and PASTE hold NAMES, not bytes: the paste asks the engine to
        // duplicate what is still in the form, so a copy whose source was
        // deleted fails loudly instead of pasting a stale ghost. In a field
        // the browser's own copy and paste win, untouched.
        if (!inField && (key === 'c' || key === 'x') && selectionSet().length > 0) {
            clipboard = selectionSet().map((el) => el.dataset.name);
            mergeState({ clipboard });
            if (key === 'x') {
                removeSelection();
            }
            e.preventDefault();
            return;
        }
        if (!inField && key === 'v' && clipboard.length > 0) {
            post({ type: 'paste', names: clipboard });
            e.preventDefault();
            return;
        }
        if (key === 's') {
            e.preventDefault();
            if (inField && e.target === markupText && markupTimer) {
                flushMarkup();
            } else if (inField && e.target !== markupText && e.target instanceof HTMLInputElement) {
                e.target.blur();
            }
            post({ type: 'docSave' });
            return;
        }
        if (inField) {
            return;
        }
        if (key === 'z' && !e.shiftKey) {
            e.preventDefault();
            post({ type: 'docUndo' });
        } else if (key === 'y' || (key === 'z' && e.shiftKey)) {
            e.preventDefault();
            post({ type: 'docRedo' });
        }
    });
})();
