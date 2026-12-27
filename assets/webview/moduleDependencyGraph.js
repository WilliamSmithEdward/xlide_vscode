(function () {
    const vscode = acquireVsCodeApi();
    const t = xlideWebview.createI18n();
    const store = xlideWebview.createStateStore(vscode);
    let model = xlideWebview.readJson('xlide-model', {
        activeLanguage: 'en',
        projectName: '',
        canRefresh: false,
        stats: {
            moduleCount: 0,
            edgeCount: 0,
            callCount: 0,
            cycleCount: 0,
            hubCount: 0,
            isolatedCount: 0,
        },
        graph: { nodes: [], edges: [], cycles: [] },
    });

    const SVG_NS = 'http://www.w3.org/2000/svg';
    const NODE_W = 156;
    const NODE_H = 32;
    const MIN_ZOOM = 0.35;
    const MAX_ZOOM = 2.5;
    const DBLCLICK_WAIT_MS = 220;
    const VIEWPORT_FIT_INSET = 40;
    const WIDE_CHAR_RE =
        /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE10-\uFE6F\uFF00-\uFF60\uFFE0-\uFFE6\p{Extended_Pictographic}]/u;

    const projectSubtitle = document.getElementById('projectSubtitle');
    const refreshBtn = document.getElementById('refreshGraph');
    const copyMermaidBtn = document.getElementById('copyMermaid');
    const statsSection = document.getElementById('statsSection');
    const cycleBanner = document.getElementById('cycleBanner');
    const layoutLayeredBtn = document.getElementById('layoutLayered');
    const layoutCircularBtn = document.getElementById('layoutCircular');
    const hideIsolatedBox = document.getElementById('hideIsolated');
    const cyclesOnlyBox = document.getElementById('cyclesOnly');
    const searchInput = document.getElementById('moduleSearch');
    const zoomOutBtn = document.getElementById('zoomOut');
    const zoomPercentEl = document.getElementById('zoomPercent');
    const zoomInBtn = document.getElementById('zoomIn');
    const zoomFitBtn = document.getElementById('zoomFit');
    const workspaceEl = document.getElementById('workspace');
    const stageEl = document.getElementById('graphStage');
    const inspectorEl = document.getElementById('inspector');
    const inspectorBody = document.getElementById('inspectorBody');
    const toggleInspectorBtn = document.getElementById('toggleInspector');

    const graphemeSegmenter =
        typeof Intl !== 'undefined' && typeof Intl.Segmenter === 'function'
            ? new Intl.Segmenter(undefined, { granularity: 'grapheme' })
            : null;

    let collator = createCollator(model.activeLanguage);
    let layoutMode = defaultLayoutForGraph(model.graph);
    let hideIsolated = defaultHideIsolatedForGraph(model.graph);
    let cyclesOnly = false;
    let searchQuery = '';
    let focusedModule = null;
    let inspectorCollapsed = false;
    let refreshing = false;
    let zoom = 1;
    let currentSvgW = 680;
    let currentSvgH = 340;
    let currentSvgEl = null;
    let pendingNodeClickTimer = null;
    let hoveredModule = null;

    const savedState = store.get();
    if (savedState && typeof savedState === 'object') {
        if (savedState.layoutMode === 'layered' || savedState.layoutMode === 'circular') {
            layoutMode = savedState.layoutMode;
        }
        if (typeof savedState.hideIsolated === 'boolean') {
            hideIsolated = savedState.hideIsolated;
        }
        if (typeof savedState.cyclesOnly === 'boolean' && model.graph.cycles.length > 0) {
            cyclesOnly = savedState.cyclesOnly;
        }
        if (typeof savedState.searchQuery === 'string') {
            searchQuery = savedState.searchQuery;
        }
        if (typeof savedState.focusedModule === 'string' && findNode(model.graph, savedState.focusedModule)) {
            focusedModule = savedState.focusedModule;
        }
        if (typeof savedState.inspectorCollapsed === 'boolean') {
            inspectorCollapsed = savedState.inspectorCollapsed;
        }
    }

    function createCollator(lang) {
        try {
            return lang ? new Intl.Collator(lang, { sensitivity: 'base' }) : new Intl.Collator();
        } catch {
            return new Intl.Collator();
        }
    }

    function compareStrings(a, b) {
        return collator.compare(a, b) || (a < b ? -1 : a > b ? 1 : 0);
    }

    function defaultLayoutForGraph(graph) {
        const nodes = Array.isArray(graph?.nodes) ? graph.nodes : [];
        return nodes.length >= 8 ? 'layered' : 'circular';
    }

    function defaultHideIsolatedForGraph(graph) {
        const nodes = Array.isArray(graph?.nodes) ? graph.nodes : [];
        const edges = Array.isArray(graph?.edges) ? graph.edges : [];
        return nodes.length > 10 && edges.length > 0;
    }

    function clampZoom(next) {
        return Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, next));
    }

    function notifyToast(message) {
        if (typeof message === 'string' && message && typeof window.showToast === 'function') {
            window.showToast(message);
        }
    }

    function persistState() {
        store.patch({
            layoutMode,
            hideIsolated,
            cyclesOnly,
            searchQuery,
            focusedModule,
            inspectorCollapsed,
        });
    }

    function findNode(graph, moduleName) {
        if (!moduleName || !Array.isArray(graph?.nodes)) {
            return null;
        }
        return graph.nodes.find((node) => node.module === moduleName) ?? null;
    }

    function graphemeVisualWidth(grapheme) {
        const cp = grapheme.codePointAt(0) ?? 0;
        if (cp >= 0x20000 || WIDE_CHAR_RE.test(grapheme)) {
            return 1.85;
        }
        return 1;
    }

    function truncateGraphLabel(label, maxUnits) {
        const limit = typeof maxUnits === 'number' ? maxUnits : 19;
        const graphemes = graphemeSegmenter
            ? Array.from(graphemeSegmenter.segment(label), (entry) => entry.segment)
            : Array.from(label);

        let total = 0;
        for (const g of graphemes) {
            total += graphemeVisualWidth(g);
        }
        if (total <= limit) {
            return label;
        }

        const budget = Math.max(1, limit - 1.5);
        let used = 0;
        let out = '';
        for (const g of graphemes) {
            const w = graphemeVisualWidth(g);
            if (used + w > budget) {
                break;
            }
            out += g;
            used += w;
        }
        return out + '\u2026';
    }

    function formatCallCount(count) {
        return count === 1 ? t('callCountSingle') : t('callCountPlural', { count: String(count) });
    }

    function computeLayeredPositions(nodes, edges) {
        const pos = new Map();
        if (nodes.length === 0) {
            return { pos, width: 680, height: 320 };
        }

        const nodeNames = new Set(nodes.map((n) => n.module));
        const outMap = new Map();
        const inDeg = new Map();
        for (const n of nodes) {
            outMap.set(n.module, []);
            inDeg.set(n.module, 0);
        }
        for (const e of edges) {
            if (!nodeNames.has(e.from) || !nodeNames.has(e.to)) {
                continue;
            }
            outMap.get(e.from).push(e.to);
            inDeg.set(e.to, (inDeg.get(e.to) ?? 0) + 1);
        }

        const colOf = new Map();
        const remainingIn = new Map(inDeg);
        const queue = [];
        for (const n of nodes) {
            if (!n.isIsolated && (remainingIn.get(n.module) ?? 0) === 0) {
                queue.push(n.module);
                colOf.set(n.module, 0);
            }
        }
        while (queue.length > 0) {
            const cur = queue.shift();
            const curCol = colOf.get(cur) ?? 0;
            for (const next of outMap.get(cur) ?? []) {
                const nextCol = Math.max(colOf.get(next) ?? 0, Math.min(curCol + 1, 8));
                colOf.set(next, nextCol);
                const deg = (remainingIn.get(next) ?? 1) - 1;
                remainingIn.set(next, deg);
                if (deg === 0) {
                    queue.push(next);
                }
            }
        }

        for (const n of nodes) {
            if (n.isIsolated) {
                continue;
            }
            if (!colOf.has(n.module)) {
                colOf.set(n.module, n.inDegree === 0 ? 0 : 1);
            }
        }

        const cols = new Map();
        const isolated = [];
        for (const n of nodes) {
            if (n.isIsolated) {
                isolated.push(n);
                continue;
            }
            const c = colOf.get(n.module) ?? 0;
            const list = cols.get(c) ?? [];
            list.push(n);
            cols.set(c, list);
        }

        const colKeys = Array.from(cols.keys()).sort((a, b) => a - b);
        const colSpacing = NODE_W + 64;
        const rowSpacing = NODE_H + 18;
        const padX = 96;
        const padY = 48;

        let maxColRows = 0;
        colKeys.forEach((cKey, colIdx) => {
            const list = cols.get(cKey);
            list.sort(
                (a, b) => b.inDegree + b.outDegree - (a.inDegree + a.outDegree) || compareStrings(a.module, b.module),
            );
            maxColRows = Math.max(maxColRows, list.length);
            const x = padX + colIdx * colSpacing;
            list.forEach((node, rowIdx) => {
                pos.set(node.module, { x, y: padY + rowIdx * rowSpacing });
            });
        });

        const connectedH = maxColRows > 0 ? padY + maxColRows * rowSpacing + 20 : padY;
        const gridCols = Math.max(3, colKeys.length, Math.min(6, Math.ceil(Math.sqrt(isolated.length || 1))));
        let maxIsoY = connectedH;
        isolated.forEach((node, idx) => {
            const gx = idx % gridCols;
            const gy = Math.floor(idx / gridCols);
            const x = padX + gx * (NODE_W + 24);
            const y = connectedH + gy * rowSpacing;
            pos.set(node.module, { x, y });
            if (y > maxIsoY) {
                maxIsoY = y;
            }
        });

        const coords = Array.from(pos.values());
        const contentMinX = Math.min(...coords.map((p) => p.x - NODE_W / 2));
        const contentMaxX = Math.max(...coords.map((p) => p.x + NODE_W / 2));
        const contentW = contentMaxX - contentMinX;
        const width = Math.round(Math.max(680, contentW + 88));
        const shiftX = (width - contentW) / 2 - contentMinX;
        if (Math.abs(shiftX) > 0.5) {
            for (const p of pos.values()) {
                p.x += shiftX;
            }
        }
        const height = Math.round(Math.max(320, maxIsoY + NODE_H + 40));
        return { pos, width, height };
    }

    function computeCircularPositions(nodes) {
        const pos = new Map();
        const n = nodes.length;
        if (n === 0) {
            return { pos, width: 680, height: 320 };
        }

        const minPerimeter = n * 156;
        const radius = Math.max(126, Math.ceil(minPerimeter / (2 * Math.PI)));
        const width = Math.max(680, radius * 2 + 230);
        const height = Math.max(360, Math.min(920, Math.round(radius * 1.55 + 128)));
        const cx = width / 2;
        const cy = height / 2;
        const rx = Math.max(120, width / 2 - 104);
        const ry = Math.max(96, height / 2 - 52);

        nodes.forEach((node, idx) => {
            const angle = (2 * Math.PI * idx) / n - Math.PI / 2;
            const x = n === 1 ? cx : cx + rx * Math.cos(angle);
            const y = n === 1 ? cy : cy + ry * Math.sin(angle);
            pos.set(node.module, { x, y });
        });
        return { pos, width, height };
    }

    function buildGraphSvg(graph) {
        const q = searchQuery.trim().toLowerCase();
        const allNodes = Array.isArray(graph?.nodes) ? graph.nodes : [];
        const allEdges = Array.isArray(graph?.edges) ? graph.edges : [];
        const visibleNodes = allNodes.filter((n) => {
            if (cyclesOnly && !n.inCycle) {
                return false;
            }
            if (hideIsolated && n.isIsolated) {
                return false;
            }
            if (q && !n.module.toLowerCase().includes(q)) {
                return false;
            }
            return true;
        });
        const visibleSet = new Set(visibleNodes.map((n) => n.module));
        const visibleEdges = allEdges.filter(
            (e) => visibleSet.has(e.from) && visibleSet.has(e.to) && (!cyclesOnly || e.inCycle),
        );

        const neighborSet = new Set();
        if (focusedModule && visibleSet.has(focusedModule)) {
            neighborSet.add(focusedModule);
            for (const e of visibleEdges) {
                if (e.from === focusedModule) {
                    neighborSet.add(e.to);
                }
                if (e.to === focusedModule) {
                    neighborSet.add(e.from);
                }
            }
        }
        const hasFocus = neighborSet.size > 0;

        const { pos, width, height } =
            layoutMode === 'layered'
                ? computeLayeredPositions(visibleNodes, visibleEdges)
                : computeCircularPositions(visibleNodes);

        const svg = document.createElementNS(SVG_NS, 'svg');
        svg.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
        svg.setAttribute('width', String(width));
        svg.setAttribute('height', String(height));
        svg.setAttribute('class', 'depgraph-svg');
        svg.setAttribute('dir', 'ltr');
        svg.setAttribute('role', 'img');
        svg.setAttribute('aria-label', t('graphAria'));

        if (visibleNodes.length === 0) {
            return { svg, width, height, visibleCount: 0, visibleSet };
        }

        const defs = document.createElementNS(SVG_NS, 'defs');
        for (const [id, cls] of [
            ['dg-arrow', 'depgraph-arrow'],
            ['dg-arrow-cycle', 'depgraph-arrow-cycle'],
            ['dg-arrow-focused', 'depgraph-arrow-focused'],
        ]) {
            const marker = document.createElementNS(SVG_NS, 'marker');
            marker.setAttribute('id', id);
            marker.setAttribute('viewBox', '0 0 10 10');
            marker.setAttribute('refX', '9');
            marker.setAttribute('refY', '5');
            marker.setAttribute('markerWidth', '6');
            marker.setAttribute('markerHeight', '6');
            marker.setAttribute('orient', 'auto-start-reverse');
            const markerPath = document.createElementNS(SVG_NS, 'path');
            markerPath.setAttribute('d', 'M 0 1 L 10 5 L 0 9 z');
            markerPath.setAttribute('class', cls);
            marker.appendChild(markerPath);
            defs.appendChild(marker);
        }
        svg.appendChild(defs);

        for (const edge of visibleEdges) {
            const a = pos.get(edge.from);
            const b = pos.get(edge.to);
            if (!a || !b) {
                continue;
            }
            const isRelevant = !hasFocus || edge.from === focusedModule || edge.to === focusedModule;

            let d;
            if (layoutMode === 'layered' && Math.abs(b.x - a.x) > 10) {
                const x1 = b.x > a.x ? a.x + NODE_W / 2 : a.x - NODE_W / 2;
                const y1 = a.y;
                const x2 = b.x > a.x ? b.x - NODE_W / 2 - 4 : b.x + NODE_W / 2 + 4;
                const y2 = b.y;
                const ctrlDx = Math.max(36, Math.abs(x2 - x1) * 0.45);
                const c1x = b.x > a.x ? x1 + ctrlDx : x1 - ctrlDx;
                const c2x = b.x > a.x ? x2 - ctrlDx : x2 + ctrlDx;
                d =
                    'M ' +
                    x1.toFixed(1) +
                    ' ' +
                    y1.toFixed(1) +
                    ' C ' +
                    c1x.toFixed(1) +
                    ' ' +
                    y1.toFixed(1) +
                    ', ' +
                    c2x.toFixed(1) +
                    ' ' +
                    y2.toFixed(1) +
                    ', ' +
                    x2.toFixed(1) +
                    ' ' +
                    y2.toFixed(1);
            } else {
                const dx = b.x - a.x;
                const dy = b.y - a.y;
                const dist = Math.hypot(dx, dy) || 1;
                const padStart = Math.min(48, dist / 3);
                const padEnd = Math.min(56, dist / 3);
                const x1 = a.x + (dx / dist) * padStart;
                const y1 = a.y + (dy / dist) * padStart;
                const x2 = b.x - (dx / dist) * padEnd;
                const y2 = b.y - (dy / dist) * padEnd;
                const mx = (x1 + x2) / 2 - (dy / dist) * 14;
                const my = (y1 + y2) / 2 + (dx / dist) * 14;
                d =
                    'M ' +
                    x1.toFixed(1) +
                    ' ' +
                    y1.toFixed(1) +
                    ' Q ' +
                    mx.toFixed(1) +
                    ' ' +
                    my.toFixed(1) +
                    ', ' +
                    x2.toFixed(1) +
                    ' ' +
                    y2.toFixed(1);
            }

            const path = document.createElementNS(SVG_NS, 'path');
            path.setAttribute('d', d);
            path.setAttribute('fill', 'none');
            path.setAttribute('data-from', edge.from);
            path.setAttribute('data-to', edge.to);
            if (edge.inCycle) {
                path.setAttribute('data-cycle', '1');
            }
            const isFocusedEdge = hasFocus && isRelevant;
            path.setAttribute(
                'class',
                [
                    'depgraph-edge',
                    edge.inCycle ? 'depgraph-edge-cycle' : '',
                    isFocusedEdge ? 'depgraph-edge-focused' : '',
                    !isRelevant ? 'depgraph-dimmed' : '',
                ]
                    .filter(Boolean)
                    .join(' '),
            );
            path.setAttribute(
                'marker-end',
                edge.inCycle ? 'url(#dg-arrow-cycle)' : isFocusedEdge ? 'url(#dg-arrow-focused)' : 'url(#dg-arrow)',
            );

            const edgeTitle = document.createElementNS(SVG_NS, 'title');
            edgeTitle.textContent = t('edgeTooltip', {
                from: '\u2066' + edge.from + '\u2069',
                to: '\u2066' + edge.to + '\u2069',
                calls: formatCallCount(edge.callCount),
            });
            path.appendChild(edgeTitle);
            svg.appendChild(path);
        }

        for (const node of visibleNodes) {
            const p = pos.get(node.module);
            if (!p) {
                continue;
            }
            const isFocused = focusedModule === node.module;
            const isDimmed = hasFocus && !neighborSet.has(node.module);
            const g = document.createElementNS(SVG_NS, 'g');
            g.setAttribute(
                'class',
                [
                    'depgraph-node',
                    node.inCycle ? 'depgraph-node-cycle' : '',
                    node.isHub ? 'depgraph-node-hub' : '',
                    node.isIsolated ? 'depgraph-node-isolated' : '',
                    isFocused ? 'depgraph-node-focused' : '',
                    isDimmed ? 'depgraph-dimmed' : '',
                ]
                    .filter(Boolean)
                    .join(' '),
            );
            g.setAttribute('data-module', node.module);
            g.setAttribute('transform', 'translate(' + p.x.toFixed(1) + ', ' + p.y.toFixed(1) + ')');
            g.setAttribute('tabindex', '0');
            g.setAttribute('role', 'button');

            const tooltipText = t('nodeTooltip', {
                module: node.module,
                procs: String(node.procedureCount),
                incoming: String(node.inDegree),
                outgoing: String(node.outDegree),
            });
            g.setAttribute('aria-label', tooltipText);

            g.addEventListener('pointerenter', () => {
                applyHoverEdgeHighlight(node.module);
            });
            g.addEventListener('pointerleave', () => {
                if (hoveredModule === node.module) {
                    applyHoverEdgeHighlight(null);
                }
            });
            g.addEventListener('click', (event) => {
                event.stopPropagation();
                clearPendingNodeClick();
                if (event.detail >= 2) {
                    return;
                }
                pendingNodeClickTimer = setTimeout(() => {
                    pendingNodeClickTimer = null;
                    toggleFocusedModule(node.module);
                }, DBLCLICK_WAIT_MS);
            });
            g.addEventListener('dblclick', (event) => {
                event.stopPropagation();
                clearPendingNodeClick();
                openModuleInEditor(node.module);
            });
            g.addEventListener('keydown', (event) => {
                if (event.key === 'Enter') {
                    event.preventDefault();
                    clearPendingNodeClick();
                    openModuleInEditor(node.module);
                } else if (event.key === ' ') {
                    event.preventDefault();
                    clearPendingNodeClick();
                    toggleFocusedModule(node.module);
                }
            });

            const backdrop = document.createElementNS(SVG_NS, 'rect');
            backdrop.setAttribute('class', 'depgraph-node-backdrop');
            backdrop.setAttribute('x', String(-NODE_W / 2));
            backdrop.setAttribute('y', String(-NODE_H / 2));
            backdrop.setAttribute('width', String(NODE_W));
            backdrop.setAttribute('height', String(NODE_H));
            backdrop.setAttribute('rx', '6');

            const rect = document.createElementNS(SVG_NS, 'rect');
            rect.setAttribute('class', 'depgraph-node-box');
            rect.setAttribute('x', String(-NODE_W / 2));
            rect.setAttribute('y', String(-NODE_H / 2));
            rect.setAttribute('width', String(NODE_W));
            rect.setAttribute('height', String(NODE_H));
            rect.setAttribute('rx', '6');

            const label = document.createElementNS(SVG_NS, 'text');
            label.setAttribute('text-anchor', 'middle');
            label.setAttribute('dominant-baseline', 'central');
            label.textContent = truncateGraphLabel(node.module);

            const tip = document.createElementNS(SVG_NS, 'title');
            tip.textContent = tooltipText;

            g.append(backdrop, rect, label, tip);
            svg.appendChild(g);
        }

        return { svg, width, height, visibleCount: visibleNodes.length, visibleSet };
    }

    function openModuleInEditor(moduleName) {
        if (!moduleName) {
            return;
        }
        vscode.postMessage({ type: 'openModule', moduleName });
    }

    function clearPendingNodeClick() {
        if (pendingNodeClickTimer !== null) {
            clearTimeout(pendingNodeClickTimer);
            pendingNodeClickTimer = null;
        }
    }

    function toggleFocusedModule(moduleName) {
        focusedModule = focusedModule === moduleName ? null : moduleName;
        if (focusedModule && inspectorCollapsed) {
            inspectorCollapsed = false;
            syncInspectorVisibility();
        }
        applyFocusState();
        persistState();
    }

    function applyHoverEdgeHighlight(moduleName) {
        hoveredModule = moduleName;
        if (!currentSvgEl) {
            return;
        }
        const edgeEls = Array.from(currentSvgEl.querySelectorAll('path.depgraph-edge'));
        for (const edgeEl of edgeEls) {
            const from = edgeEl.getAttribute('data-from') ?? '';
            const to = edgeEl.getAttribute('data-to') ?? '';
            const inCycle = edgeEl.getAttribute('data-cycle') === '1';
            const isHoveredEdge = Boolean(hoveredModule && (from === hoveredModule || to === hoveredModule));
            edgeEl.classList.toggle('depgraph-edge-hovered', isHoveredEdge);
            const isFocusedEdge = edgeEl.classList.contains('depgraph-edge-focused');
            edgeEl.setAttribute(
                'marker-end',
                inCycle
                    ? 'url(#dg-arrow-cycle)'
                    : isFocusedEdge || isHoveredEdge
                      ? 'url(#dg-arrow-focused)'
                      : 'url(#dg-arrow)',
            );
        }
    }

    function focusModuleByName(moduleName) {
        const target = findNode(model.graph, moduleName);
        if (!target) {
            return;
        }
        let needsRerender = false;
        if (hideIsolated && target.isIsolated) {
            hideIsolated = false;
            hideIsolatedBox.checked = false;
            needsRerender = true;
        }
        if (cyclesOnly && !target.inCycle) {
            cyclesOnly = false;
            cyclesOnlyBox.checked = false;
            needsRerender = true;
        }
        if (searchQuery.trim() && !target.module.toLowerCase().includes(searchQuery.trim().toLowerCase())) {
            searchQuery = '';
            searchInput.value = '';
            needsRerender = true;
        }
        focusedModule = target.module;
        if (inspectorCollapsed) {
            inspectorCollapsed = false;
            syncInspectorVisibility();
        }
        if (needsRerender) {
            renderGraph();
        } else {
            applyFocusState();
        }
        persistState();
    }

    function applyZoom() {
        if (zoomPercentEl) {
            zoomPercentEl.textContent = Math.round(zoom * 100) + '%';
        }
        if (!currentSvgEl) {
            return;
        }
        currentSvgEl.setAttribute('width', String(Math.round(currentSvgW * zoom)));
        currentSvgEl.setAttribute('height', String(Math.round(currentSvgH * zoom)));
    }

    function fitToViewport() {
        if (!currentSvgEl) {
            zoom = 1;
            applyZoom();
            return;
        }
        const availW = Math.max(240, stageEl.clientWidth - VIEWPORT_FIT_INSET);
        const availH = Math.max(180, stageEl.clientHeight - VIEWPORT_FIT_INSET);
        zoom = clampZoom(Math.min(1.2, Math.min(availW / currentSvgW, availH / currentSvgH)));
        applyZoom();
    }

    function renderStats() {
        const stats = model.stats;
        statsSection.textContent = '';
        const entries = [
            { value: stats.moduleCount, label: t('statModules'), alert: false },
            { value: stats.edgeCount, label: t('statEdges'), alert: false },
            { value: stats.callCount, label: t('statCalls'), alert: false },
            { value: stats.cycleCount, label: t('statCycles'), alert: stats.cycleCount > 0 },
            { value: stats.hubCount, label: t('statHubs'), alert: false },
            { value: stats.isolatedCount, label: t('statIsolated'), alert: false },
        ];
        for (const entry of entries) {
            const card = document.createElement('div');
            card.className = entry.alert ? 'stat statAlert' : 'stat';
            card.dataset.sf = 'xlide-stat';
            if (entry.alert) {
                card.dataset.alert = 'true';
            }
            const strong = document.createElement('strong');
            strong.dataset.sf = '@value';
            strong.textContent = String(entry.value);
            const span = document.createElement('span');
            span.dataset.sf = '@label';
            span.textContent = entry.label;
            card.append(strong, span);
            statsSection.appendChild(card);
        }
    }

    function renderCycleBanner() {
        const cycles = Array.isArray(model.graph?.cycles) ? model.graph.cycles : [];
        if (cycles.length === 0) {
            cycleBanner.hidden = true;
            cycleBanner.textContent = '';
            return;
        }
        cycleBanner.hidden = false;
        cycleBanner.textContent = '';

        const title = document.createElement('div');
        title.className = 'cycleBannerTitle';
        title.textContent = t('cycleBannerHeading', { count: String(cycles.length) });
        cycleBanner.appendChild(title);

        const chainsEl = document.createElement('div');
        chainsEl.className = 'cycleChains';
        for (const cycle of cycles) {
            const chainEl = document.createElement('div');
            chainEl.className = 'cycleChain';
            const sequence = cycle.length > 0 ? [...cycle, cycle[0]] : [];
            sequence.forEach((mod, idx) => {
                if (idx > 0) {
                    const arrow = document.createElement('span');
                    arrow.className = 'cycleArrow';
                    arrow.setAttribute('aria-hidden', 'true');
                    arrow.textContent = '->';
                    chainEl.appendChild(arrow);
                }
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'cycleModuleBtn';
                btn.dataset.cycleModule = mod;
                btn.textContent = mod;
                chainEl.appendChild(btn);
            });
            chainsEl.appendChild(chainEl);
        }
        cycleBanner.appendChild(chainsEl);
    }

    function renderEdgeListSection(headingText, edges, targetKey, emptyText) {
        const section = document.createElement('section');
        section.className = 'inspectorSection';

        const heading = document.createElement('h3');
        heading.textContent = headingText;
        section.appendChild(heading);

        if (edges.length === 0) {
            const empty = document.createElement('div');
            empty.className = 'inspectorMuted';
            empty.textContent = emptyText;
            section.appendChild(empty);
            return section;
        }

        const list = document.createElement('div');
        list.className = 'inspectorList';
        for (const edge of edges) {
            const peerModule = edge[targetKey];
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = edge.inCycle ? 'inspectorPeerBtn isCycle' : 'inspectorPeerBtn';
            btn.addEventListener('click', () => {
                focusModuleByName(peerModule);
            });

            const topRow = document.createElement('span');
            topRow.className = 'inspectorPeerTop';

            const nameEl = document.createElement('span');
            nameEl.className = 'inspectorPeerName';
            nameEl.textContent = peerModule;

            const countEl = document.createElement('span');
            countEl.className = 'inspectorPeerCount';
            countEl.textContent = formatCallCount(edge.callCount);

            topRow.append(nameEl, countEl);
            btn.appendChild(topRow);

            const sampleCalls = Array.isArray(edge.calls) ? edge.calls.slice(0, 3) : [];
            if (sampleCalls.length > 0) {
                const detail = document.createElement('span');
                detail.className = 'inspectorPeerCalls';
                detail.textContent = sampleCalls.map((c) => c.fromProcedure + ' -> ' + c.toProcedure).join(', ');
                btn.appendChild(detail);
            }

            list.appendChild(btn);
        }
        section.appendChild(list);
        return section;
    }

    function renderInspector() {
        inspectorBody.textContent = '';
        const node = findNode(model.graph, focusedModule);
        if (!node) {
            const empty = document.createElement('div');
            empty.setAttribute('data-sf', 'xlide-empty compact');
            empty.textContent = t('inspectorEmpty');
            inspectorBody.appendChild(empty);
            return;
        }

        const headerBox = document.createElement('div');
        headerBox.className = 'inspectorModuleHeader';

        const nameEl = document.createElement('div');
        nameEl.className = 'inspectorModuleName';
        nameEl.textContent = node.module;
        headerBox.appendChild(nameEl);

        const openBtn = document.createElement('button');
        openBtn.type = 'button';
        openBtn.setAttribute('data-sf', 'xlide-btn primary');
        openBtn.id = 'inspectorOpenModule';
        openBtn.textContent = t('openModule');
        openBtn.title = t('openModuleWithName', { module: node.module });
        openBtn.addEventListener('click', () => {
            openModuleInEditor(node.module);
        });
        headerBox.appendChild(openBtn);
        inspectorBody.appendChild(headerBox);

        const badges = [];
        if (node.inCycle) {
            const el = document.createElement('span');
            el.setAttribute('data-sf', 'xlide-badge pill error');
            el.textContent = t('inspectorCycleBadge');
            badges.push(el);
        }
        if (node.isHub) {
            const el = document.createElement('span');
            el.setAttribute('data-sf', 'xlide-badge pill info');
            el.textContent = t('inspectorHubBadge');
            badges.push(el);
        }
        if (node.isIsolated) {
            const el = document.createElement('span');
            el.setAttribute('data-sf', 'xlide-badge pill neutral');
            el.textContent = t('inspectorIsolatedBadge');
            badges.push(el);
        }
        if (badges.length > 0) {
            const badgeRow = document.createElement('div');
            badgeRow.className = 'inspectorBadges';
            for (const badgeEl of badges) {
                badgeRow.appendChild(badgeEl);
            }
            inspectorBody.appendChild(badgeRow);
        }

        if (node.inCycle) {
            const matchingCycles = (model.graph.cycles ?? []).filter((scc) => scc.includes(node.module));
            for (const scc of matchingCycles) {
                const warn = document.createElement('div');
                warn.className = 'inspectorCycleWarning';
                const chain = [...scc, scc[0]].join(' -> ');
                warn.textContent = t('inspectorCycleWarning', { chain });
                inspectorBody.appendChild(warn);
            }
        }

        const metaGrid = document.createElement('div');
        metaGrid.className = 'inspectorMeta';
        for (const [labelText, valueText] of [
            [t('inspectorProcedures'), String(node.procedureCount)],
            [t('statEdges'), String(node.inDegree + node.outDegree)],
        ]) {
            const item = document.createElement('div');
            item.className = 'inspectorMetaItem';
            const label = document.createElement('span');
            label.className = 'inspectorMetaLabel';
            label.textContent = labelText;
            const value = document.createElement('strong');
            value.className = 'inspectorMetaValue';
            value.textContent = valueText;
            item.append(label, value);
            metaGrid.appendChild(item);
        }
        inspectorBody.appendChild(metaGrid);

        const allEdges = Array.isArray(model.graph?.edges) ? model.graph.edges : [];
        const incoming = allEdges
            .filter((e) => e.to === node.module)
            .sort((a, b) => b.callCount - a.callCount || compareStrings(a.from, b.from));
        const outgoing = allEdges
            .filter((e) => e.from === node.module)
            .sort((a, b) => b.callCount - a.callCount || compareStrings(a.to, b.to));

        inspectorBody.appendChild(
            renderEdgeListSection(
                t('inspectorIncoming', { count: String(incoming.length) }),
                incoming,
                'from',
                t('inspectorNoIncoming'),
            ),
        );
        inspectorBody.appendChild(
            renderEdgeListSection(
                t('inspectorOutgoing', { count: String(outgoing.length) }),
                outgoing,
                'to',
                t('inspectorNoOutgoing'),
            ),
        );
    }

    function applyFocusState() {
        renderInspector();
        if (!currentSvgEl) {
            return;
        }
        const edgeEls = Array.from(currentSvgEl.querySelectorAll('path.depgraph-edge'));
        const nodeEls = Array.from(currentSvgEl.querySelectorAll('g.depgraph-node'));

        const neighborSet = new Set();
        if (focusedModule) {
            neighborSet.add(focusedModule);
            for (const edgeEl of edgeEls) {
                const from = edgeEl.getAttribute('data-from') ?? '';
                const to = edgeEl.getAttribute('data-to') ?? '';
                if (from === focusedModule) {
                    neighborSet.add(to);
                }
                if (to === focusedModule) {
                    neighborSet.add(from);
                }
            }
        }
        const hasFocus = focusedModule !== null && neighborSet.size > 0;

        for (const edgeEl of edgeEls) {
            const from = edgeEl.getAttribute('data-from') ?? '';
            const to = edgeEl.getAttribute('data-to') ?? '';
            const inCycle = edgeEl.getAttribute('data-cycle') === '1';
            const isRelevant = !hasFocus || from === focusedModule || to === focusedModule;
            const isFocusedEdge = hasFocus && isRelevant;
            edgeEl.classList.toggle('depgraph-edge-focused', isFocusedEdge);
            edgeEl.classList.toggle('depgraph-dimmed', !isRelevant);
            edgeEl.setAttribute(
                'marker-end',
                inCycle ? 'url(#dg-arrow-cycle)' : isFocusedEdge ? 'url(#dg-arrow-focused)' : 'url(#dg-arrow)',
            );
        }

        for (const nodeEl of nodeEls) {
            const mod = nodeEl.getAttribute('data-module') ?? '';
            const isFocused = focusedModule === mod;
            const isDimmed = hasFocus && !neighborSet.has(mod);
            nodeEl.classList.toggle('depgraph-node-focused', isFocused);
            nodeEl.classList.toggle('depgraph-dimmed', isDimmed);
        }
    }

    function syncControls() {
        layoutLayeredBtn.classList.toggle('active', layoutMode === 'layered');
        layoutLayeredBtn.setAttribute('aria-pressed', String(layoutMode === 'layered'));
        layoutCircularBtn.classList.toggle('active', layoutMode === 'circular');
        layoutCircularBtn.setAttribute('aria-pressed', String(layoutMode === 'circular'));

        hideIsolatedBox.checked = hideIsolated;

        const hasCycles = Array.isArray(model.graph?.cycles) && model.graph.cycles.length > 0;
        if (!hasCycles) {
            cyclesOnly = false;
        }
        cyclesOnlyBox.disabled = !hasCycles;
        cyclesOnlyBox.checked = cyclesOnly;

        searchInput.value = searchQuery;

        refreshBtn.disabled = refreshing || !model.canRefresh;
        refreshBtn.textContent = refreshing ? t('refreshing') : t('refresh');
        refreshBtn.setAttribute('aria-busy', String(refreshing));
    }

    function syncInspectorVisibility() {
        workspaceEl.classList.toggle('inspectorCollapsed', inspectorCollapsed);
        inspectorEl.classList.toggle('collapsed', inspectorCollapsed);
        toggleInspectorBtn.setAttribute('aria-expanded', String(!inspectorCollapsed));
        toggleInspectorBtn.textContent = inspectorCollapsed ? t('inspectorToggleExpand') : t('inspectorToggleCollapse');
    }

    function renderGraph() {
        const allNodes = Array.isArray(model.graph?.nodes) ? model.graph.nodes : [];
        if (allNodes.length === 0) {
            currentSvgEl = null;
            const empty = document.createElement('div');
            empty.setAttribute('data-sf', 'xlide-empty');
            empty.textContent = t('emptyGraph');
            stageEl.replaceChildren(empty);
            focusedModule = null;
            renderInspector();
            applyZoom();
            return;
        }

        const built = buildGraphSvg(model.graph);
        currentSvgW = built.width;
        currentSvgH = built.height;

        if (focusedModule && !built.visibleSet.has(focusedModule)) {
            focusedModule = null;
        }

        if (built.visibleCount === 0) {
            currentSvgEl = null;
            const empty = document.createElement('div');
            empty.setAttribute('data-sf', 'xlide-empty');
            empty.textContent = t('emptyFiltered');
            stageEl.replaceChildren(empty);
            renderInspector();
            applyZoom();
            return;
        }

        currentSvgEl = built.svg;
        stageEl.replaceChildren(built.svg);
        applyZoom();
        renderInspector();
    }

    function applyModel(next) {
        const previousProject = model.projectName;
        const switchedProject = Boolean(next && next.projectName && next.projectName !== previousProject);
        clearPendingNodeClick();
        hoveredModule = null;
        model = next;
        collator = createCollator(model.activeLanguage);
        if (projectSubtitle) {
            projectSubtitle.textContent = model.projectName ?? '';
        }
        if (switchedProject) {
            focusedModule = null;
            searchQuery = '';
            cyclesOnly = false;
            layoutMode = defaultLayoutForGraph(model.graph);
            hideIsolated = defaultHideIsolatedForGraph(model.graph);
            zoom = 1;
        } else if (focusedModule && !findNode(model.graph, focusedModule)) {
            focusedModule = null;
        }
        syncControls();
        renderStats();
        renderCycleBanner();
        renderGraph();
        if (switchedProject && typeof requestAnimationFrame === 'function') {
            requestAnimationFrame(() => {
                if (currentSvgEl) {
                    const availW = stageEl.clientWidth - VIEWPORT_FIT_INSET;
                    const availH = stageEl.clientHeight - VIEWPORT_FIT_INSET;
                    if (availW > 200 && availH > 160 && (currentSvgW > availW || currentSvgH > availH)) {
                        zoom = clampZoom(Math.min(1, Math.min(availW / currentSvgW, availH / currentSvgH)));
                        applyZoom();
                    }
                }
            });
        }
        persistState();
    }

    refreshBtn.addEventListener('click', () => {
        if (refreshing || !model.canRefresh) {
            return;
        }
        vscode.postMessage({ type: 'refresh' });
    });

    copyMermaidBtn.addEventListener('click', () => {
        vscode.postMessage({ type: 'copyMermaid' });
    });

    cycleBanner.addEventListener('click', (event) => {
        const target = event.target instanceof Element ? event.target.closest('[data-cycle-module]') : null;
        if (!target) {
            return;
        }
        const mod = target.getAttribute('data-cycle-module');
        if (mod) {
            focusModuleByName(mod);
        }
    });

    layoutLayeredBtn.addEventListener('click', () => {
        if (layoutMode === 'layered') {
            return;
        }
        layoutMode = 'layered';
        zoom = 1;
        syncControls();
        renderGraph();
        persistState();
    });

    layoutCircularBtn.addEventListener('click', () => {
        if (layoutMode === 'circular') {
            return;
        }
        layoutMode = 'circular';
        zoom = 1;
        syncControls();
        renderGraph();
        persistState();
    });

    hideIsolatedBox.addEventListener('change', () => {
        hideIsolated = hideIsolatedBox.checked;
        renderGraph();
        persistState();
    });

    cyclesOnlyBox.addEventListener('change', () => {
        cyclesOnly = cyclesOnlyBox.checked;
        renderGraph();
        persistState();
    });

    searchInput.addEventListener('input', () => {
        searchQuery = searchInput.value;
        renderGraph();
        persistState();
    });

    zoomInBtn.addEventListener('click', () => {
        zoom = clampZoom(zoom * 1.2);
        applyZoom();
    });

    zoomOutBtn.addEventListener('click', () => {
        zoom = clampZoom(zoom / 1.2);
        applyZoom();
    });

    zoomFitBtn.addEventListener('click', () => {
        fitToViewport();
    });

    toggleInspectorBtn.addEventListener('click', () => {
        inspectorCollapsed = !inspectorCollapsed;
        syncInspectorVisibility();
        persistState();
    });

    let dragging = false;
    let didDrag = false;
    let dragStartX = 0;
    let dragStartY = 0;
    let scrollStartX = 0;
    let scrollStartY = 0;

    stageEl.addEventListener('pointerdown', (event) => {
        if (event.button !== 0) {
            return;
        }
        if (event.target instanceof Element && event.target.closest('.depgraph-node')) {
            return;
        }
        dragging = true;
        didDrag = false;
        dragStartX = event.clientX;
        dragStartY = event.clientY;
        scrollStartX = stageEl.scrollLeft;
        scrollStartY = stageEl.scrollTop;
        stageEl.classList.add('panning');
        try {
            stageEl.setPointerCapture(event.pointerId);
        } catch {
            // Pointer capture may be unavailable in synthetic environments.
        }
    });

    stageEl.addEventListener('pointermove', (event) => {
        if (!dragging) {
            return;
        }
        const dx = event.clientX - dragStartX;
        const dy = event.clientY - dragStartY;
        if (!didDrag && Math.hypot(dx, dy) > 4) {
            didDrag = true;
        }
        stageEl.scrollLeft = scrollStartX - dx;
        stageEl.scrollTop = scrollStartY - dy;
    });

    function endDrag() {
        dragging = false;
        stageEl.classList.remove('panning');
    }

    stageEl.addEventListener('pointerup', endDrag);
    stageEl.addEventListener('pointercancel', endDrag);

    stageEl.addEventListener('click', () => {
        if (didDrag) {
            didDrag = false;
            return;
        }
        if (focusedModule !== null) {
            focusedModule = null;
            applyFocusState();
            persistState();
        }
    });

    stageEl.addEventListener(
        'wheel',
        (event) => {
            if (!currentSvgEl) {
                return;
            }
            event.preventDefault();
            const rect = stageEl.getBoundingClientRect();
            const pointerX = event.clientX - rect.left;
            const pointerY = event.clientY - rect.top;
            const contentX = (stageEl.scrollLeft + pointerX) / zoom;
            const contentY = (stageEl.scrollTop + pointerY) / zoom;
            const factor = event.deltaY < 0 ? 1.15 : 1 / 1.15;
            const nextZoom = clampZoom(zoom * factor);
            if (nextZoom !== zoom) {
                zoom = nextZoom;
                applyZoom();
                stageEl.scrollLeft = Math.max(0, contentX * zoom - pointerX);
                stageEl.scrollTop = Math.max(0, contentY * zoom - pointerY);
            }
        },
        { passive: false },
    );

    document.addEventListener('keydown', (event) => {
        if (event.key === 'Escape' && focusedModule !== null) {
            focusedModule = null;
            applyFocusState();
            persistState();
        }
    });

    window.addEventListener('message', (event) => {
        const msg = event.data;
        if (!msg || typeof msg !== 'object') {
            return;
        }
        if (msg.type === 'model' && msg.model) {
            applyModel(msg.model);
            return;
        }
        if (msg.type === 'refreshing') {
            refreshing = Boolean(msg.refreshing);
            syncControls();
            return;
        }
        if (msg.type === 'toast' && typeof msg.message === 'string') {
            notifyToast(msg.message);
            return;
        }
        if (msg.type === 'error' && typeof msg.error === 'string') {
            refreshing = false;
            syncControls();
            notifyToast(t('toastActionFailed', { error: msg.error }));
        }
    });

    syncControls();
    syncInspectorVisibility();
    renderGraph();

    if (typeof requestAnimationFrame === 'function') {
        requestAnimationFrame(() => {
            if (!currentSvgEl) {
                return;
            }
            const availW = stageEl.clientWidth - VIEWPORT_FIT_INSET;
            const availH = stageEl.clientHeight - VIEWPORT_FIT_INSET;
            if (availW > 200 && availH > 160 && (currentSvgW > availW || currentSvgH > availH)) {
                zoom = clampZoom(Math.min(1, Math.min(availW / currentSvgW, availH / currentSvgH)));
                applyZoom();
            }
        });
    }
})();
