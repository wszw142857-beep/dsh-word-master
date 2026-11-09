/* Word Master 审阅界面 —— 前端逻辑。
 *
 * 交互骨架照 ppt-master 的 svg_editor（实时预览编辑器）：
 *   点画布上的元素 → 右侧显示「已选」→ 写修改说明 → 记下 → 提交
 *
 * 三个面板各有分工：
 *   左：段落目录（相当于它的幻灯片列表），带 P0/P1 标记
 *   中：正文纸面（相当于它的画布），点选段落
 *   右：标注面板（相当于它的 Annotations），chips + 自由文本
 *
 * 与它的差别只在实体：它改 SVG 元素属性，我们改 Markdown 段落内容 + 给 AI 的指令。
 */

const state = {
    blocks: [],
    issues: [],
    decisions: [],      // [{line, quote, verdicts, note}]
    catalogs: null,
    recommendations: {},
    selected: null,     // 当前选中的 block
    selection: [],      // 浮层里选中的 verdict ids
    dirty: new Set(),   // 已直接改过文字的段落行号
    history: [],        // 撤销栈（只记 decisions 的操作）
    originalDecisions: [],
    mtime: null,        // 上次渲染时的 draft.md mtime
    pollTimer: null,
    driftPending: false,
    pages: [],          // 渲染页 [{index, name, url}]
    pagesAvailability: 'no-render',
    pagesStale: false,
    pagesStaleReason: '',
    pageMap: {},        // 段落行号 → 页码
    styles: null,       // /api/styles 的完整结果
    styleDefaults: null,
    styleDraft: null,   // 面板里改动中的样式（保存前）
    styleTab: 'fonts',
    styleDirty: false,
    paraTarget: null,   // 段落级样式面板正在编辑的块
    paraDraft: {},      // 该段的样式覆盖草稿
};

const POLL_MS = 2000;  // 对齐 ppt-master svg_editor 的轮询节奏

// ── 工具 ──────────────────────────────────────────────────────────────────

function toast(msg, ms = 2200) {
    const node = document.getElementById('toast');
    node.textContent = msg;
    node.classList.add('show');
    clearTimeout(node._t);
    node._t = setTimeout(() => node.classList.remove('show'), ms);
}

function esc(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
    }[c]));
}

function el(tag, cls, text) {
    const node = document.createElement(tag);
    if (cls) node.className = cls;
    if (text != null) node.textContent = text;
    return node;
}

function inline(raw) {
    return esc(raw)
        .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
        .replace(/(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)/g, '<em>$1</em>')
        .replace(/`(.+?)`/g, '<code>$1</code>');
}

async function post(url, body) {
    try {
        const res = await fetch(url, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(body || {}),
        });
        return await res.json();
    } catch (e) {
        return { ok: false, error: String(e) };
    }
}

function verdictLabel(id) {
    const found = (state.catalogs?.verdicts || []).find((x) => x.id === id);
    return found ? found.label_zh : id;
}

function decisionFor(line) {
    return state.decisions.find((d) => d.line === line);
}

function issuesFor(line) {
    return state.issues.filter((i) => i.line === line);
}

// ── 左栏：段落目录 ────────────────────────────────────────────────────────

function renderOutline() {
    const box = document.getElementById('outline');
    box.innerHTML = '';
    if (state.blocks.length === 0) {
        box.innerHTML = '<div class="outline-empty">没有正文。先写出 draft.md。</div>';
        return;
    }

    const heads = state.blocks.filter((b) => b.kind === 'heading');
    const source = heads.length > 0 ? heads : state.blocks;
    if (heads.length === 0) {
        box.appendChild(el('div', 'outline-empty', '（无标题，列出全部段落）'));
    }

    for (const b of source) {
        const lineIssues = issuesFor(b.line);
        const hasP0 = lineIssues.some((i) => i.severity === 'P0');
        const hasP1 = lineIssues.some((i) => i.severity === 'P1');
        const cls = ['outline-item'];
        if (b.level === 2) cls.push('h2');
        if (hasP0) cls.push('has-p0');
        else if (hasP1) cls.push('has-p1');
        if (state.selected && state.selected.line === b.line) cls.push('active');

        const item = el('div', cls.join(' '), b.text.slice(0, 26) || '(空)');
        item.title = b.text;
        item.addEventListener('click', () => selectBlock(b.line, true));
        box.appendChild(item);
    }
}

// ── 左栏下半：排版预览 ────────────────────────────────────────────────────
//
// 为什么要这块
// ------------
// 审阅界面原来只有 Markdown 文本：用户改的是字，看不到字最终排成什么样。而
// 字体回退、表格错位、标题孤行这些**只有看图才发现**的问题恰恰是交付时最常
// 被打回的原因。这里把 word_render 出的逐页 PNG 挂进左栏，点缩略图能放大，
// 选中的段落若能定位到页码，对应页会自动高亮。

function renderPageStrip() {
    const strip = document.getElementById('page-strip');
    const counter = document.getElementById('page-counter');
    strip.innerHTML = '';

    const pages = state.pages || [];
    if (pages.length === 0) {
        counter.textContent = '—';
        const hint = el(
            'div',
            'preview-empty',
            state.pagesAvailability === 'no-libreoffice'
                ? '本机没有 LibreOffice，无法出页预览。'
                : '还没有渲染页。跑一次 word_render 就能在这里看到逐页排版。',
        );
        strip.appendChild(hint);
        return;
    }

    counter.textContent = `${pages.length} 页`;
    for (const page of pages) {
        const card = el('button', 'page-thumb');
        card.type = 'button';
        const img = document.createElement('img');
        img.src = page.url;
        img.alt = `第 ${page.index} 页`;
        img.loading = 'lazy';
        card.appendChild(img);
        card.appendChild(el('span', 'page-thumb-label', String(page.index)));
        card.addEventListener('click', () => openPageViewer(page.index));
        card.dataset.page = String(page.index);
        strip.appendChild(card);
    }
    highlightPageForSelection();
}

function openPageViewer(index) {
    const pages = state.pages || [];
    const page = pages.find((p) => p.index === index);
    if (!page) return;
    const viewer = document.getElementById('page-viewer');
    document.getElementById('page-image').src = page.url;
    document.getElementById('page-viewer-label').textContent = `第 ${index} 页 / 共 ${pages.length} 页`;
    viewer.style.display = 'flex';
}

function closePageViewer() {
    document.getElementById('page-viewer').style.display = 'none';
}

/** 选中段落所在的页高亮出来（定位不到就全部取消高亮）。 */
function highlightPageForSelection() {
    for (const node of document.querySelectorAll('.page-thumb')) node.classList.remove('active');
    const line = state.selected ? state.selected.line : null;
    if (line == null) return;
    const pageIndex = (state.pageMap || {})[String(line)];
    if (!pageIndex) return;
    const node = document.querySelector(`.page-thumb[data-page="${pageIndex}"]`);
    if (node) node.classList.add('active');
}

async function loadPages() {
    try {
        const data = await fetch('/api/pages').then((r) => r.json());
        state.pages = Array.isArray(data.pages) ? data.pages : [];
        state.pagesAvailability = data.availability || 'no-render';
        state.pagesStale = data.stale === true;
        state.pagesStaleReason = data.staleReason || '';
        renderPageStrip();
        renderStaleBanner();
        if (state.pages.length > 0) {
            const map = await fetch('/api/page-map').then((r) => r.json()).catch(() => null);
            state.pageMap = (map && map.mapping) || {};
            highlightPageForSelection();
        }
    } catch {
        state.pages = [];
        state.pagesAvailability = 'no-render';
        renderPageStrip();
    }
}

/**
 * 预览过期横幅。
 *
 * 左下的页预览来自上一次构建的 PDF，中间的正文是实时 draft.md。改稿后预览
 * 不会自己变 —— 不提示的话，用户会看着旧排版判断"没问题"，而实际稿子已经
 * 不同了。这比没有预览更危险，所以必须显式标出来。
 */
function renderStaleBanner() {
    const banner = document.getElementById('page-stale-banner');
    const text = document.getElementById('page-stale-text');
    if (!state.pagesStale) {
        banner.style.display = 'none';
        return;
    }
    text.textContent = `预览是旧版（${state.pagesStaleReason || '稿子已改动'}），点「重建」更新`;
    banner.style.display = 'flex';
}

/** 重建：把最新 draft.md 重新构建并渲染，然后刷新预览。 */
async function rebuildAndRender() {
    const btn = document.getElementById('btn-rebuild');
    const old = btn.textContent;
    btn.disabled = true;
    btn.textContent = '构建中…';
    try {
        const res = await post('/api/rebuild', {});
        if (!res || !res.ok) {
            const detail = (res?.steps || [])
                .filter((s) => !s.ok)
                .map((s) => `${s.script}\n${s.stderr || s.stdout || ''}`)
                .join('\n\n');
            toast('重建失败：' + (res?.error || '未知错误'), 6000);
            if (detail) console.error(detail);
            // 把错误也写进横幅，免得用户只看到一句 toast
            const banner = document.getElementById('page-stale-banner');
            document.getElementById('page-stale-text').textContent =
                '重建失败：' + (res?.error || '未知错误') + '（详见控制台）';
            banner.style.display = 'flex';
            return;
        }
        await loadPages();
        await loadCheck();
        await loadToc();
        toast('已重建，预览已更新');
    } catch (e) {
        toast('重建请求失败：' + e.message, 5000);
    } finally {
        btn.disabled = false;
        btn.textContent = old;
    }
}

/** 目录条目：说明它来自标题、以及每条对应的源码位置。 */
async function loadToc() {
    const box = document.getElementById('toc-entries');
    if (!box) return;
    let data;
    try {
        data = await fetch('/api/toc').then((r) => r.json());
    } catch {
        data = null;
    }
    if (!data || !data.ok) {
        box.innerHTML = '<div class="toc-empty">读不到目录信息</div>';
        return;
    }
    document.getElementById('toc-count').textContent = data.enabled ? `${data.count} 条` : '已关闭';

    box.innerHTML = '';
    if (!data.enabled) {
        box.innerHTML = '<div class="toc-empty">当前设置里目录已关闭</div>';
        document.getElementById('toc-note').textContent = '可在「样式 → 文档」里打开';
        return;
    }
    if (data.entries.length === 0) {
        box.innerHTML = '<div class="toc-empty">还没有 1~3 级标题</div>';
    }
    for (const entry of data.entries) {
        const row = el('div', 'toc-entry');
        row.style.paddingLeft = `${(entry.level - 1) * 10 + 2}px`;
        row.appendChild(el('span', 'toc-level', `h${entry.level}`));
        row.appendChild(el('span', 'toc-text', entry.text));
        row.title = `源码第 ${entry.line} 行 · 点此跳到正文`;
        row.addEventListener('click', () => selectBlock(entry.line, true));
        box.appendChild(row);
    }
    document.getElementById('toc-note').textContent = data.note || '';
}

// ── 中栏：正文纸面 ────────────────────────────────────────────────────────

function renderDoc() {
    const content = document.getElementById('doc-content');
    const placeholder = document.getElementById('doc-placeholder');
    content.innerHTML = '';

    if (state.blocks.length === 0) {
        placeholder.textContent = '没有正文。先写出 draft.md。';
        placeholder.style.display = 'block';
        content.style.display = 'none';
        return;
    }
    placeholder.style.display = 'none';
    content.style.display = 'block';

    for (const b of state.blocks) {
        const div = el('div', 'block');
        div.dataset.line = b.line;
        div.dataset.kind = b.kind;

        const readonly = b.kind === 'math' || b.kind === 'table';
        div.contentEditable = readonly ? 'false' : 'true';
        div.spellcheck = false;

        if (b.kind === 'heading') {
            const tag = 'h' + Math.min(Math.max(b.level || 1, 1), 4);
            div.innerHTML = `<${tag}>${inline(b.raw.replace(/^#+\s*/, ''))}</${tag}>`;
        } else if (b.kind === 'list') {
            div.innerHTML = inline(b.raw.trim());
        } else if (b.kind === 'quote') {
            div.innerHTML = inline(b.raw.replace(/^>\s*/, ''));
        } else if (readonly) {
            div.textContent = b.raw.trim();
        } else {
            div.innerHTML = inline(b.raw);
        }

        div.appendChild(el('span', 'ln', String(b.line)));

        const lineIssues = issuesFor(b.line);
        if (lineIssues.some((i) => i.severity === 'P0')) div.classList.add('hl-p0');
        else if (lineIssues.some((i) => i.severity === 'P1')) div.classList.add('hl-p1');

        // 已批注：整块黄框 + 段落下方的批注摘要条。
        // 批注摘要写进块内（而不是只放右栏），这样滚动正文时一眼能看到
        // "这段我要 AI 干什么"，不用来回看侧栏。
        const decision = decisionFor(b.line);
        if (decision) {
            div.classList.add('annotated');
            div.dataset.cmtCount = '✎ 已批注';
            const labels = (decision.verdicts || []).map(verdictLabel);
            const note = el('div', 'block-note');
            // 批注条不是正文：禁止编辑，否则既会被误改，也会被 readBlockFromDom 读进去
            note.contentEditable = 'false';
            if (labels.length > 0) {
                note.appendChild(el('span', 'tag', labels.join(' · ')));
            } else {
                note.appendChild(el('span', 'tag', '已批注'));
            }
            if (decision.note) note.appendChild(el('span', 'txt', decision.note));
            div.appendChild(note);
        }
        if (state.selected && state.selected.line === b.line) div.classList.add('selected');

        // 点选：选中该段并展示到右栏
        div.addEventListener('click', (e) => {
            if (e.target.isContentEditable && document.activeElement === div) return;
            selectBlock(b.line, false);
        });
        div.addEventListener('input', () => {
            if (!state.dirty.has(b.line)) {
                state.dirty.add(b.line);
                // 记一条撤销项；同一段反复输入不重复入栈
                if (!state.history.some((h) => h.kind === 'stage' && h.line === b.line)) {
                    state.history.push({ kind: 'stage', line: b.line });
                }
                updateUndo();
            }
        });
        div.addEventListener('focus', () => selectBlock(b.line, false));

        content.appendChild(div);
    }
}

function selectBlock(line, scroll) {
    const block = state.blocks.find((b) => b.line === line);
    if (!block) return;
    state.selected = block;

    for (const node of document.querySelectorAll('.block')) {
        node.classList.toggle('selected', Number(node.dataset.line) === line);
    }
    for (const node of document.querySelectorAll('.outline-item')) node.classList.remove('active');

    renderOutline();
    renderSelectionPanel(line);
    updateNavLabel();
    highlightPageForSelection();

    if (scroll) {
        const node = document.querySelector(`.block[data-line="${line}"]`);
        if (node) node.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
}

function renderSelectionPanel(line) {
    const block = state.blocks.find((b) => b.line === line);
    if (!block) return;

    const box = document.getElementById('selected-element');
    box.classList.remove('empty');
    box.textContent = block.text.slice(0, 160) || '(空段落)';

    // 这一段会被排成什么样 —— 审阅时看不见版式就只能改字，改不了观感
    renderSelectedStyle(block);

    const props = document.getElementById('element-props');
    const lineIssues = issuesFor(block.line);
    const kindLabel = {
        heading: `标题 h${block.level || 1}`,
        paragraph: '正文段落',
        list: '列表项',
        quote: '引用',
        table: '表格',
        math: '公式',
    }[block.kind] || block.kind;

    props.style.display = 'block';
    // 显示"第 N 段"而不是"第 N 行"：Markdown 段落之间有空行，源码行号总是
    // 1、3、5 跳着走，和左侧"共 M 段"对不上，看着像 bug。这里给连续的段落
    // 序号（1..M），源码行号放 title 里备查 —— 回写 draft.md 用的仍是行号，
    // 所以两者都要保留。
    const seq = blockSeq(block.line);
    const total = state.blocks.length;
    props.innerHTML =
        `<span title="源码第 ${block.line} 行">第 ${seq} / ${total} 段</span>` +
        `<span>${esc(kindLabel)}</span>` +
        (lineIssues.length > 0 ? `<span>${lineIssues.length} 个问题</span>` : '');

    // 已选 chips 回填
    const existing = decisionFor(block.line);
    state.selection = existing ? [...(existing.verdicts || [])] : [];
    document.getElementById('annotation-text').value = existing ? (existing.note || '') : '';

    const readonly = block.kind === 'math' || block.kind === 'table';
    document.getElementById('annotation-input').style.display = readonly ? 'none' : 'block';
    if (!readonly) paintChips();
}

// ── 样式：段落级展示与面板 ────────────────────────────────────────────────

const ROLE_LABELS = {
    title: '文档主标题',
    heading1: '一级标题',
    heading2: '二级标题',
    heading3: '三级标题',
    body: '正文段落',
    list: '列表项',
    quote: '引用块',
    caption: '图表题注',
    math: '块级公式',
    tableCell: '表格单元格',
    footer: '页脚',
};

/** 在右栏显示选中段落的样式角色与摘要。 */
function renderSelectedStyle(block) {
    const box = document.getElementById('element-style');
    if (!state.styles) {
        box.style.display = 'none';
        return;
    }
    const role = block.styleRole || 'body';
    const style = block.style || {};

    document.getElementById('style-role').textContent = ROLE_LABELS[role] || role;
    document.getElementById('style-summary').textContent = style.summary || '—';

    // 这一段有自己的覆盖时标出来，否则用户看到摘要变了却不知道为什么
    const badge = document.getElementById('style-override-badge');
    badge.style.display = style.hasOverride ? 'inline-block' : 'none';

    box.style.display = 'block';

    // 「改这一类」→ 样式面板，跳到该角色
    document.getElementById('btn-edit-style').onclick = () => {
        const tab = role === 'tableCell' ? 'tables' : 'paragraphs';
        openStylePanel(tab, role === 'tableCell' ? 'tables' : role);
    };

    // 「只改这一段」→ 段落级面板
    document.getElementById('btn-para-style').onclick = () => openParaStylePanel(block);
}

// ── 段落级样式（只影响这一段） ────────────────────────────────────────────

const PARA_OVERRIDE_FIELDS = [
    { key: 'fontSizePt', label: '字号(磅)', type: 'number', step: 0.5, hint: '留空则用该类的字号' },
    { key: 'alignment', label: '对齐', type: 'select', options: [
        { value: '', label: '（用默认）' },
        { value: 'left', label: '左对齐' },
        { value: 'center', label: '居中' },
        { value: 'right', label: '右对齐' },
        { value: 'justify', label: '两端对齐' },
    ]},
    { key: 'lineSpacingRule', label: '行距类型', type: 'select', options: [
        { value: '', label: '（用默认）' },
        { value: 'multiple', label: '倍数行距' },
        { value: 'exactly', label: '固定值(磅)' },
        { value: 'atLeast', label: '最小值(磅)' },
        { value: 'single', label: '单倍' },
    ]},
    { key: 'lineSpacing', label: '行距值', type: 'number', step: 0.05 },
    { key: 'firstLineIndentChars', label: '首行缩进(字)', type: 'number', step: 0.5 },
    { key: 'leftIndentPt', label: '左缩进(磅)', type: 'number', step: 1 },
    { key: 'rightIndentPt', label: '右缩进(磅)', type: 'number', step: 1 },
    { key: 'hangingIndentPt', label: '悬挂缩进(磅)', type: 'number', step: 1 },
    { key: 'spaceBeforePt', label: '段前(磅)', type: 'number', step: 1 },
    { key: 'spaceAfterPt', label: '段后(磅)', type: 'number', step: 1 },
    { key: 'bold', label: '加粗', type: 'checkbox' },
    { key: 'pageBreakBefore', label: '段前分页', type: 'checkbox' },
];

function openParaStylePanel(block) {
    state.paraTarget = block;
    state.paraDraft = { ...(block.styleOverride || {}) };

    document.getElementById('para-style-quote').textContent =
        block.text.slice(0, 120) || '(空段落)';
    document.getElementById('para-style-panel').style.display = 'flex';
    renderParaStyleFields();
}

function closeParaStylePanel() {
    document.getElementById('para-style-panel').style.display = 'none';
    state.paraTarget = null;
    state.paraDraft = {};
}

function renderParaStyleFields() {
    const body = document.getElementById('para-style-body');
    body.innerHTML = '';
    const draft = state.paraDraft || {};

    for (const field of PARA_OVERRIDE_FIELDS) {
        const row = el('label', 'style-field');
        row.appendChild(el('span', 'style-field-label', field.label));
        const current = draft[field.key];

        let input;
        if (field.type === 'select') {
            input = document.createElement('select');
            for (const opt of field.options) {
                const o = document.createElement('option');
                o.value = opt.value;
                o.textContent = opt.label;
                if (String(current ?? '') === opt.value) o.selected = true;
                input.appendChild(o);
            }
            input.addEventListener('change', () => {
                if (input.value === '') delete state.paraDraft[field.key];
                else state.paraDraft[field.key] = input.value;
            });
        } else if (field.type === 'checkbox') {
            input = document.createElement('input');
            input.type = 'checkbox';
            input.checked = current === true;
            input.addEventListener('change', () => {
                if (input.checked) state.paraDraft[field.key] = true;
                else delete state.paraDraft[field.key];
            });
        } else {
            input = document.createElement('input');
            input.type = 'number';
            if (field.step) input.step = String(field.step);
            input.value = current ?? '';
            input.placeholder = '用默认';
            input.addEventListener('change', () => {
                const raw = input.value.trim();
                if (raw === '') delete state.paraDraft[field.key];
                else state.paraDraft[field.key] = Number(raw);
            });
        }
        if (field.hint) row.title = field.hint;
        row.appendChild(input);
        body.appendChild(row);
    }
}

async function saveParaStyle() {
    const block = state.paraTarget;
    if (!block) return;
    const patch = Object.keys(state.paraDraft || {}).length > 0 ? state.paraDraft : null;
    const res = await post('/api/paragraph-style', { line: block.line, style: patch });
    if (!res || !res.ok) {
        toast('保存失败：' + (res?.error || '未知错误'));
        return;
    }
    closeParaStylePanel();
    toast('已保存这一段。点「重建」查看效果。');
    await loadCheck();
    await loadPages();
}

async function clearParaStyle() {
    const block = state.paraTarget;
    if (!block) return;
    const res = await post('/api/paragraph-style', { line: block.line, style: null });
    if (!res || !res.ok) {
        toast('清除失败：' + (res?.error || '未知错误'));
        return;
    }
    state.paraDraft = {};
    renderParaStyleFields();
    toast('已恢复该类默认样式。点「重建」查看效果。');
    await loadCheck();
    await loadPages();
}

/** 打开样式面板。`tab` 指定标签页，`focusRole` 指定滚到哪个角色。 */
async function openStylePanel(tab = 'fonts', focusRole = null) {
    const panel = document.getElementById('style-panel');
    panel.style.display = 'flex';
    if (!state.styles) {
        await loadStyles();
    }
    setStyleTab(tab || state.styleTab);
    if (focusRole) {
        // 等一帧让 DOM 落地再滚动
        requestAnimationFrame(() => {
            const node = document.querySelector(`[data-role="${focusRole}"]`);
            if (node) {
                node.scrollIntoView({ behavior: 'smooth', block: 'center' });
                node.classList.add('flash');
                setTimeout(() => node.classList.remove('flash'), 1200);
            }
        });
    }
}

function closeStylePanel() {
    if (state.styleDirty) {
        if (!confirm('有未保存的样式改动，确定关闭？')) return;
    }
    document.getElementById('style-panel').style.display = 'none';
    state.styleDirty = false;
    updateStyleSaveButton();
}

async function loadStyles() {
    const [styles, defaults] = await Promise.all([
        fetch('/api/styles').then((r) => r.json()).catch(() => null),
        fetch('/api/styles/defaults').then((r) => r.json()).catch(() => null),
    ]);
    if (!styles || !styles.ok) {
        toast('读不到样式配置');
        return;
    }
    state.styles = styles;
    state.styleDefaults = defaults;
    state.fontCatalog = styles.fontCatalog || { fonts: [] };
    state.styleDraft = JSON.parse(JSON.stringify({
        fonts: styles.fonts,
        paragraphs: styles.paragraphs,
        tables: styles.tables,
        textStyles: styles.textStyles,
        document: styles.document,
    }));
    renderStyleTab();
}

function setStyleTab(tab) {
    state.styleTab = tab;
    for (const node of document.querySelectorAll('.style-tab')) {
        node.classList.toggle('active', node.dataset.tab === tab);
    }
    renderStyleTab();
}

/** 把某层的当前值与默认值对比，判断该项是否被改过。 */
function isOverridden(layer, path) {
    const defaults = state.styleDefaults?.[layer];
    if (!defaults) return false;
    const got = path.reduce((acc, key) => (acc == null ? undefined : acc[key]), state.styleDraft?.[layer]);
    const want = path.reduce((acc, key) => (acc == null ? undefined : acc[key]), defaults);
    return JSON.stringify(got) !== JSON.stringify(want);
}

function setDraftValue(layer, path, value) {
    let node = state.styleDraft[layer];
    for (let i = 0; i < path.length - 1; i += 1) {
        const key = path[i];
        if (typeof node[key] !== 'object' || node[key] === null) node[key] = {};
        node = node[key];
    }
    node[path[path.length - 1]] = value;
    state.styleDirty = true;
    updateStyleSaveButton();
}

function updateStyleSaveButton() {
    const btn = document.getElementById('style-save');
    btn.disabled = !state.styleDirty;
    btn.textContent = state.styleDirty ? '保存' : '保存';
}

const STYLE_FIELDS = {
    fonts: (role, value, caps) => [
        { key: 'eastAsia', label: '中文字体', type: 'font', value: value.eastAsia, cjkOnly: true },
        { key: 'latin', label: '西文字体', type: 'font', value: value.latin, cjkOnly: false },
    ],
    paragraphs: (role, value, caps) => {
        // 字段必须覆盖 DEFAULT_PARAGRAPHS 里的**全部**可配项，否则用户在界面上
        // 找不到的项就只能手改 JSON。早期只暴露了 8 个，漏掉左右缩进、悬挂缩进、
        // 与下段同页、段前分页这 5 个 —— 而那些恰恰是排版时最常要调的。
        const fields = [
            { key: 'sizeDelta', label: '字号偏移', type: 'number', value: value.sizeDelta, step: 0.5, hint: '相对正文字号，如 +2 表示大两磅' },
            {
                key: 'lineSpacingRule', label: '行距类型', type: 'select', value: value.lineSpacingRule,
                options: Object.entries(caps.lineSpacingRules).map(([k, v]) => ({ value: k, label: v })),
            },
            { key: 'lineSpacing', label: '行距值', type: 'number', value: value.lineSpacing, step: 0.05, hint: '倍数行距填倍数；固定/最小值填磅数' },
            {
                key: 'alignment', label: '对齐', type: 'select', value: value.alignment,
                options: Object.entries(caps.alignments).map(([k, v]) => ({ value: k, label: v })),
            },
            { key: 'firstLineIndentChars', label: '首行缩进(字)', type: 'number', value: value.firstLineIndentChars, step: 0.5 },
            { key: 'leftIndentPt', label: '左缩进(磅)', type: 'number', value: value.leftIndentPt, step: 1 },
            { key: 'rightIndentPt', label: '右缩进(磅)', type: 'number', value: value.rightIndentPt, step: 1 },
            { key: 'hangingIndentPt', label: '悬挂缩进(磅)', type: 'number', value: value.hangingIndentPt, step: 1, hint: '折行后第二行起的缩进' },
            { key: 'spaceBeforePt', label: '段前(磅)', type: 'number', value: value.spaceBeforePt, step: 1 },
            { key: 'spaceAfterPt', label: '段后(磅)', type: 'number', value: value.spaceAfterPt, step: 1 },
            { key: 'bold', label: '加粗', type: 'checkbox', value: value.bold === true },
            { key: 'keepWithNext', label: '与下段同页', type: 'checkbox', value: value.keepWithNext === true, hint: '防止标题孤零零留在页底' },
            { key: 'pageBreakBefore', label: '段前分页', type: 'checkbox', value: value.pageBreakBefore === true },
        ];
        return fields.filter((f) => f.value !== undefined && f.value !== null || f.key === 'bold');
    },
    tables: (role, value, caps) => [
        {
            key: 'style', label: '表格样式', type: 'select', value: value.style,
            options: Object.entries(caps.tableStyles).map(([k, v]) => ({ value: k, label: v })),
        },
        { key: 'headerFill', label: '表头底色', type: 'color', value: value.headerFill || '' },
        { key: 'headerBold', label: '表头加粗', type: 'checkbox', value: value.headerBold === true },
        { key: 'outerBorderSz', label: '外框线宽', type: 'number', value: value.outerBorderSz, step: 1, hint: '1/8 磅' },
        { key: 'headerBorderSz', label: '表头线宽', type: 'number', value: value.headerBorderSz, step: 1 },
        { key: 'cellPaddingPt', label: '单元格边距(磅)', type: 'number', value: value.cellPaddingPt, step: 0.5 },
        {
            key: 'numericAlign', label: '数字对齐', type: 'select', value: value.numericAlign,
            options: [{ value: 'center', label: '居中' }, { value: 'left', label: '左' }, { value: 'right', label: '右' }],
        },
        { key: 'repeatHeaderRow', label: '跨页重复表头', type: 'checkbox', value: value.repeatHeaderRow === true },
    ],
    document: (role, value, caps) => [
        { key: 'pageWidthCm', label: '页宽(cm)', type: 'number', value: value.pageWidthCm, step: 0.1 },
        { key: 'pageHeightCm', label: '页高(cm)', type: 'number', value: value.pageHeightCm, step: 0.1 },
        { key: 'marginCm.top', label: '上边距(cm)', type: 'number', value: value.marginCm?.top, step: 0.1 },
        { key: 'marginCm.bottom', label: '下边距(cm)', type: 'number', value: value.marginCm?.bottom, step: 0.1 },
        { key: 'marginCm.left', label: '左边距(cm)', type: 'number', value: value.marginCm?.left, step: 0.1 },
        { key: 'marginCm.right', label: '右边距(cm)', type: 'number', value: value.marginCm?.right, step: 0.1 },
        { key: 'pageNumbers', label: '显示页码', type: 'checkbox', value: value.pageNumbers !== false },
        { key: 'pageNumberFormat', label: '页码格式', type: 'text', value: value.pageNumberFormat, hint: '可用 {page} 与 {pages}' },
        { key: 'tocEnabled', label: '生成目录', type: 'checkbox', value: value.tocEnabled !== false },
        { key: 'tocDepth', label: '目录深度', type: 'number', value: value.tocDepth, step: 1 },
        { key: 'footerDistanceCm', label: '页脚距(cm)', type: 'number', value: value.footerDistanceCm, step: 0.1 },
        { key: 'headerDistanceCm', label: '页眉距(cm)', type: 'number', value: value.headerDistanceCm, step: 0.1 },
    ],
};

function renderStyleTab() {
    const body = document.getElementById('style-panel-body');
    const caps = state.styles?.capability || {};
    const tab = state.styleTab;
    body.innerHTML = '';

    if (tab === 'tables' || tab === 'document') {
        // 单对象层：直接渲染字段，不需要角色分组
        const value = state.styleDraft[tab];
        const card = el('div', 'style-card');
        card.dataset.role = tab;
        card.appendChild(el('div', 'style-card-head', tab === 'tables' ? '表格样式' : '文档与页面'));
        card.appendChild(renderFields(tab, tab, [], value, caps));
        body.appendChild(card);
        return;
    }

    const layer = state.styleDraft[tab];
    const roleLabels = tab === 'fonts' ? caps.fontRoles : caps.paragraphRoles;
    for (const [role, value] of Object.entries(layer)) {
        const card = el('div', 'style-card');
        card.dataset.role = role;
        const head = el('div', 'style-card-head');
        head.appendChild(el('span', null, (roleLabels && roleLabels[role]) || role));
        head.appendChild(el('span', 'style-role-key', role));
        if (isOverridden(tab, [role])) head.appendChild(el('span', 'style-badge', '已改'));
        card.appendChild(head);
        card.appendChild(renderFields(tab, role, [role], value, caps));
        body.appendChild(card);
    }
}

function renderFields(layer, role, basePath, value, caps) {
    const wrap = el('div', 'style-fields');
    const fields = STYLE_FIELDS[layer](role, value, caps);

    for (const field of fields) {
        const row = el('label', 'style-field');
        row.appendChild(el('span', 'style-field-label', field.label));

        const path = [...basePath, ...field.key.split('.')];
        const current = field.key.split('.').reduce((acc, k) => (acc == null ? undefined : acc[k]), value);

        let input;
        if (field.type === 'font') {
            input = buildFontPicker(field, current, (family) => {
                setDraftValue(layer, path, family);
                refreshCards();
            });
        } else if (field.type === 'select') {
            input = document.createElement('select');
            for (const opt of field.options || []) {
                const o = document.createElement('option');
                o.value = opt.value;
                o.textContent = opt.label;
                if (String(opt.value) === String(current)) o.selected = true;
                input.appendChild(o);
            }
            input.addEventListener('change', () => {
                setDraftValue(layer, path, input.value);
                refreshCards();
            });
        } else if (field.type === 'checkbox') {
            input = document.createElement('input');
            input.type = 'checkbox';
            input.checked = current === true;
            input.addEventListener('change', () => {
                setDraftValue(layer, path, input.checked);
                refreshCards();
            });
        } else if (field.type === 'color') {
            input = document.createElement('input');
            input.type = 'text';
            input.placeholder = '如 DDEBF7（留空=无底色）';
            input.value = current || '';
            input.addEventListener('change', () => {
                setDraftValue(layer, path, input.value.replace(/^#/, ''));
                refreshCards();
            });
        } else if (field.type === 'number') {
            input = document.createElement('input');
            input.type = 'number';
            if (field.step) input.step = String(field.step);
            input.value = current ?? '';
            input.addEventListener('change', () => {
                const raw = input.value.trim();
                setDraftValue(layer, path, raw === '' ? null : Number(raw));
                refreshCards();
            });
        } else {
            input = document.createElement('input');
            input.type = 'text';
            input.value = current ?? '';
            input.addEventListener('change', () => {
                setDraftValue(layer, path, input.value);
                refreshCards();
            });
        }

        // 锁定「正文基准字号」时提示：改这个影响所有以它换算的角色
        if (field.hint) row.title = field.hint;
        row.appendChild(input);
        wrap.appendChild(row);
    }
    return wrap;
}

/**
 * 字体选择器：可搜索的下拉框 + 允许手动输入。
 *
 * 为什么不能只用 <select>
 * ----------------------
 * 本机有 100+ 个字体族，纯下拉要滚很久；而且用户可能想填一个**当前没装**的
 * 字体名（给别人的机器准备文档）。所以做成"输入框 + 过滤列表"：
 * - 聚焦时展开全部候选（中文字体排前面）；
 * - 输入即过滤，匹配中文名或英文名都行；
 * - 也可以用上下键选择、回车确认；
 * - 列表里标出未安装的常用字体，提醒它是缺的。
 *
 * 写回的是 `family`（精确族名），不是 `label` —— OOXML 只认族名。
 */
function buildFontPicker(field, current, onChange) {
    const wrap = el('div', 'font-picker');
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'font-input';
    input.value = current || '';
    input.autocomplete = 'off';
    wrap.appendChild(input);

    const list = el('div', 'font-list');
    list.style.display = 'none';
    wrap.appendChild(list);

    const allFonts = (state.fontCatalog?.fonts || []).filter((f) =>
        field.cjkOnly ? f.cjk || f.installed : f.installed || f.cjk,
    );
    // 中文字体优先，其次按名字排序
    const ordered = [...allFonts].sort((a, b) => {
        if (a.cjk !== b.cjk) return a.cjk ? -1 : 1;
        if (a.installed !== b.installed) return a.installed ? -1 : 1;
        return a.family.localeCompare(b.family);
    });

    let activeIndex = -1;
    let visible = [];

    function paint(filter) {
        const needle = String(filter || '').trim().toLowerCase();
        visible = ordered.filter((f) => {
            if (needle === '') return true;
            return (
                f.family.toLowerCase().includes(needle) ||
                (f.label || '').toLowerCase().includes(needle)
            );
        }).slice(0, 60);

        list.innerHTML = '';
        if (visible.length === 0) {
            list.appendChild(el('div', 'font-empty', '没有匹配的字体。可以直接输入字体名。'));
            return;
        }
        visible.forEach((font, index) => {
            const row = el('div', 'font-row' + (index === activeIndex ? ' active' : ''));
            const name = el('span', 'font-name', font.label || font.family);
            row.appendChild(name);
            if (!font.installed) {
                row.appendChild(el('span', 'font-missing', '未安装'));
            }
            row.addEventListener('mousedown', (e) => {
                e.preventDefault();  // 防止 input 先失焦
                input.value = font.family;
                onChange(font.family);
                close();
            });
            list.appendChild(row);
        });
    }

    function open() {
        activeIndex = -1;
        paint(input.value);
        list.style.display = 'block';
        wrap.classList.add('open');
    }

    function close() {
        list.style.display = 'none';
        wrap.classList.remove('open');
        activeIndex = -1;
    }

    input.addEventListener('focus', open);
    input.addEventListener('input', () => {
        paint(input.value);
        list.style.display = 'block';
        // 输入过程中也算一次改动（允许用户填自定义字体名）
        onChange(input.value.trim());
    });
    input.addEventListener('blur', () => {
        // 延迟关闭，让 mousedown 先处理
        setTimeout(close, 120);
    });
    input.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
            e.preventDefault();
            if (list.style.display === 'none') open();
            const step = e.key === 'ArrowDown' ? 1 : -1;
            activeIndex = Math.max(0, Math.min(visible.length - 1, activeIndex + step));
            paint(input.value);
            const node = list.querySelector('.font-row.active');
            if (node) node.scrollIntoView({ block: 'nearest' });
        } else if (e.key === 'Enter') {
            e.preventDefault();
            if (activeIndex >= 0 && visible[activeIndex]) {
                input.value = visible[activeIndex].family;
                onChange(visible[activeIndex].family);
            }
            close();
        } else if (e.key === 'Escape') {
            close();
        }
    });

    return wrap;
}

/** 改动后只刷新角标，不重建 DOM（否则输入框会失焦）。 */
function refreshCards() {
    for (const card of document.querySelectorAll('.style-card')) {
        const role = card.dataset.role;
        if (!role) continue;
        const over = isOverridden(state.styleTab, [role]);
        const existing = card.querySelector('.style-badge');
        if (over && !existing) {
            card.querySelector('.style-card-head').appendChild(el('span', 'style-badge', '已改'));
        } else if (!over && existing) {
            existing.remove();
        }
    }
}

/** 收集草稿与默认值的差异，生成最小补丁。 */
function buildStylePatch() {
    const patch = {};
    const layers = ['fonts', 'paragraphs', 'tables', 'textStyles', 'document'];
    for (const layer of layers) {
        const diff = diffObject(state.styleDefaults?.[layer] || {}, state.styleDraft?.[layer] || {});
        if (diff && Object.keys(diff).length > 0) patch[layer] = diff;
    }
    return patch;
}

/** 递归求出 changed 相对 base 的差异（只保留改动项）。 */
function diffObject(base, changed) {
    if (typeof changed !== 'object' || changed === null) return changed === base ? undefined : changed;
    if (Array.isArray(changed)) return JSON.stringify(changed) === JSON.stringify(base) ? undefined : changed;

    const out = {};
    for (const [key, value] of Object.entries(changed)) {
        const before = base == null ? undefined : base[key];
        if (typeof value === 'object' && value !== null && !Array.isArray(value)) {
            const sub = diffObject(before || {}, value);
            if (sub && Object.keys(sub).length > 0) out[key] = sub;
        } else if (JSON.stringify(value) !== JSON.stringify(before)) {
            out[key] = value;
        }
    }
    return Object.keys(out).length > 0 ? out : undefined;
}

async function saveStyles() {
    const patch = buildStylePatch();
    if (!patch || Object.keys(patch).length === 0) {
        toast('没有改动');
        return;
    }
    const onlyThisProject = document.getElementById('style-scope-spec').checked;
    const res = await post('/api/styles/set', { patch, scope: onlyThisProject ? 'spec' : 'preferences' });
    if (!res || !res.ok) {
        toast('保存失败：' + (res?.error || '未知错误'));
        return;
    }
    state.styleDirty = false;
    updateStyleSaveButton();
    toast('已保存。重新构建后生效。');
    // 重新拉一遍，让「已改」角标基于新的默认对比
    await loadStyles();
    await loadCheck();
}

function paintChips() {
    const parent = document.getElementById('verdict-chips');
    parent.innerHTML = '';
    const options = state.catalogs?.verdicts || [];
    const rec = state.recommendations.verdict;

    for (const opt of options) {
        const on = state.selection.includes(opt.id);
        const chip = el('button', 'chip' + (on ? ' selected' : ''));
        chip.type = 'button';
        chip.title = opt.desc_zh || '';
        chip.appendChild(el('span', null, opt.label_zh || opt.id));
        if (opt.id === rec && !on) {
            chip.classList.add('recommended');
            chip.appendChild(el('span', 'rec-badge', '★'));
        }
        chip.addEventListener('click', (e) => {
            e.stopPropagation();
            state.selection = on
                ? state.selection.filter((x) => x !== opt.id)
                : [...state.selection, opt.id];
            paintChips();
        });
        parent.appendChild(chip);
    }
}

// ── 右栏：已记录标注 ──────────────────────────────────────────────────────

function renderAnnotations() {
    const box = document.getElementById('annotations');
    box.innerHTML = '';
    if (state.decisions.length === 0) {
        box.innerHTML = '<div class="empty-sm">还没有记录。点正文里的段落开始。</div>';
        return;
    }

    const sorted = [...state.decisions].sort((a, b) => (a.line || 0) - (b.line || 0));
    for (const d of sorted) {
        const card = el('div', 'annotation-item');
        const labels = (d.verdicts || []).map(verdictLabel);
        const meta = el('div', 'meta');
        // 用段落序号而非源码行号，与右栏「已选段落」保持一致
        meta.innerHTML = `<b title="源码第 ${d.line} 行">第 ${blockSeq(d.line) || '?'} 段</b>` +
            (labels.length ? ' · ' + esc(labels.join(' · ')) : '');
        card.appendChild(meta);
        if (d.note) card.appendChild(el('div', 'body', d.note));

        const del = el('button', 'del', '×');
        del.type = 'button';
        del.title = '删除这条';
        del.addEventListener('click', async (e) => {
            e.stopPropagation();
            await post('/api/decision/delete', { line: d.line });
            await loadDecisions();
            renderDoc();
            renderOutline();
            if (state.selected && state.selected.line === d.line) renderSelectionPanel(d.line);
            updateUndo();
        });
        card.appendChild(del);

        card.addEventListener('click', () => selectBlock(d.line, true));
        box.appendChild(card);
    }
}

// ── 记录 / 撤销 / 提交 ────────────────────────────────────────────────────

async function addAnnotation() {
    if (!state.selected) { toast('先点一段正文'); return; }
    const note = document.getElementById('annotation-text').value.trim();
    if (state.selection.length === 0 && note === '') {
        toast('选一个处理方式，或写一句具体要求');
        return;
    }
    const res = await post('/api/decision', {
        line: state.selected.line,
        quote: state.selected.text.slice(0, 120),
        verdicts: state.selection,
        note,
    });
    if (!res || !res.ok) {
        toast('记不下：' + ((res && res.error) || '未知'));
        return;
    }
    state.history.push({ kind: 'decision', line: state.selected.line });
    await loadDecisions();
    renderDoc();
    renderOutline();
    renderSelectionPanel(state.selected.line);
    updateUndo();
    toast('已记下');
}

/**
 * 撤销上一条。
 *
 * 两类操作分开回退，顺序是「先撤最近的」：
 *   - 暂存编辑（本地文字改动）→ /api/stage/undo
 *   - 标注（给 AI 的决定）    → /api/decision/delete
 */
async function undoLast() {
    const last = state.history.pop();
    if (!last) return;

    if (last.kind === 'stage') {
        const res = await post('/api/stage/undo', {});
        if (res && res.ok) {
            state.dirty.delete(last.line);
            renderDoc();
            selectBlock(last.line, false);
            toast('已撤销该段改动');
        }
    } else {
        await post('/api/decision/delete', { line: last.line });
        await loadDecisions();
        renderDoc();
        renderOutline();
        if (state.selected) renderSelectionPanel(state.selected.line);
        toast('已删除该条标注');
    }
    updateUndo();
}

function updateUndo() {
    const btn = document.getElementById('btn-undo');
    btn.disabled = state.history.length === 0;
    btn.textContent = state.history.length > 0 ? `撤销上一条 (${state.history.length})` : '撤销上一条';
}

/**
 * 提交标注：把暂存的正文改动一次性落盘，再写交接记录。
 *
 * 顺序很重要 —— 先落盘正文，再写 review-result.json。反过来会出现"交接记录
 * 说改完了，但磁盘上还是旧稿"。
 */
async function submitAnnotations() {
    // 1. 把 DOM 里改过的段落推进暂存队列（不落盘）
    for (const line of state.dirty) {
        const block = state.blocks.find((b) => b.line === line);
        if (!block) continue;
        const after = readBlockFromDom(block);
        if (after == null || after === block.raw) continue;
        await post('/api/stage', { line, after });
    }

    const staged = await fetch('/api/staged').then((r) => r.json()).catch(() => null);
    const stagedCount = (staged && staged.staged) ? staged.staged.length : 0;

    // 2. 一次性落盘
    if (stagedCount > 0) {
        const saved = await post('/api/save', {});
        if (!saved || !saved.ok) {
            toast('正文保存失败：' + describeFail(saved), 4000);
            return;
        }
        if (Array.isArray(saved.rejected) && saved.rejected.length > 0) {
            toast(`有 ${saved.rejected.length} 段没能写入：` + describeFail(saved), 5000);
        }
        state.dirty.clear();
    }

    // 3. 写交接记录
    const res = await post('/api/confirm', {});
    if (!res || !res.ok) { toast('提交失败'); return; }
    const rec = res.record;

    let msg = `已提交 ${rec.decisions} 条标注`;
    if (stagedCount > 0) msg += `、${stagedCount} 段正文改动`;
    if (rec.p0 > 0) {
        msg += `。\n\n还有 ${rec.p0} 条 P0 问题没解决，AI 会先处理这些再改稿。`;
    }
    msg += '\n\n现在可以回到对话里说「继续」。';

    showModal(msg, async () => {
        window.location.href = '/done';
    });
}

function describeFail(res) {
    if (!res) return '无响应';
    if (res.error) return res.error;
    if (Array.isArray(res.rejected) && res.rejected.length) {
        return res.rejected.map((r) => `${r.line}:${r.reason}`).join(', ');
    }
    return '未知';
}

/**
 * 从 DOM 读取某块的正文（还原成 Markdown 原样行）。
 *
 * 必须剔除两类附属节点：
 *   - `.ln`        行号角标
 *   - `.block-note` 批注摘要条
 * 它们都是界面元素，不是正文。用 cloneNode 拷一份再删，避免动到真实 DOM。
 */
function readBlockFromDom(block) {
    const node = document.querySelector(`.block[data-line="${block.line}"]`);
    if (!node) return null;

    const clean = node.cloneNode(true);
    for (const junk of clean.querySelectorAll('.ln, .block-note')) junk.remove();
    const text = (clean.textContent || '').trim();

    if (block.kind === 'heading') {
        return '#'.repeat(block.level || 1) + ' ' + text;
    }
    if (block.kind === 'list') {
        const prefix = (block.raw.match(/^\s*(?:[-*]|\d+[.)])\s*/) || [''])[0];
        return prefix + text;
    }
    if (block.kind === 'quote') return '> ' + text;
    return text;
}

// ── 导航 ──────────────────────────────────────────────────────────────────

function updateNavLabel() {
    const counts = { p0: 0, p1: 0 };
    for (const i of state.issues) {
        if (i.severity === 'P0') counts.p0 += 1;
        else if (i.severity === 'P1') counts.p1 += 1;
    }
    document.getElementById('stat-p0').textContent = `P0 ${counts.p0}`;
    document.getElementById('stat-p1').textContent = `P1 ${counts.p1}`;

    const badge = document.getElementById('verdict-badge');
    if (counts.p0 > 0) { badge.className = 'badge p0'; badge.textContent = '有阻断项'; }
    else if (counts.p1 > 0) { badge.className = 'badge p1'; badge.textContent = '可交付'; }
    else { badge.className = 'badge ok'; badge.textContent = '全部通过'; }

    document.getElementById('nav-counter').textContent = `${state.blocks.length} 段`;
    if (state.selected) {
        const seq = blockSeq(state.selected.line);
        document.getElementById('nav-name').textContent =
            `第 ${seq} / ${state.blocks.length} 段`;
    } else {
        document.getElementById('nav-name').textContent = '未选中';
    }
}

/** 段落在块序列里的序号（1-based）。找不到返回 0。 */
function blockSeq(line) {
    const index = state.blocks.findIndex((b) => b.line === line);
    return index < 0 ? 0 : index + 1;
}

function jumpNextIssue() {
    if (state.issues.length === 0) { toast('没有问题了'); return; }
    const currentLine = state.selected ? state.selected.line : -1;
    const ahead = state.issues
        .filter((i) => i.line != null && i.line > currentLine)
        .sort((a, b) => a.line - b.line);
    const target = ahead.length > 0 ? ahead[0] : [...state.issues].filter((i) => i.line != null).sort((a, b) => a.line - b.line)[0];
    if (target) selectBlock(target.line, true);
}

// ── Modal ─────────────────────────────────────────────────────────────────

function showModal(message, onConfirm) {
    document.getElementById('modal-message').textContent = message;
    document.getElementById('modal-overlay').style.display = 'flex';
    document.getElementById('modal-confirm').onclick = () => {
        document.getElementById('modal-overlay').style.display = 'none';
        if (onConfirm) onConfirm();
    };
    document.getElementById('modal-cancel').onclick = () => {
        document.getElementById('modal-overlay').style.display = 'none';
    };
}

// ── 磁盘漂移检测（学 svg_editor 的 mtime 轮询 + reload banner）─────────────

/** 在页面顶部插一条"文件已更新"横幅。 */
function showDriftBanner() {
    if (state.driftPending) return;
    state.driftPending = true;

    const old = document.getElementById('reload-banner');
    if (old) old.remove();

    const banner = el('div', null, '');
    banner.id = 'reload-banner';
    banner.innerHTML =
        '<span>draft.md 已在磁盘上更新（AI 那边改过了）</span>' +
        '<button id="reload-now">重新加载</button>' +
        '<button id="reload-dismiss" title="忽略">×</button>';

    banner.querySelector('#reload-now').addEventListener('click', async (e) => {
        e.stopPropagation();
        hideDriftBanner();
        await reloadAll();
    });
    banner.querySelector('#reload-dismiss').addEventListener('click', (e) => {
        e.stopPropagation();
        hideDriftBanner();
    });

    document.body.appendChild(banner);
}

function hideDriftBanner() {
    state.driftPending = false;
    const old = document.getElementById('reload-banner');
    if (old) old.remove();
}

/** 重新拉取正文、发现与决定（丢弃本地未保存改动前会提示）。 */
async function reloadAll() {
    if (state.dirty.size > 0) {
        showModal(
            `有 ${state.dirty.size} 段本地改动还没保存。\n\n重新加载会丢弃这些改动，确定吗？`,
            async () => {
                state.dirty.clear();
                await loadDecisions();
                await loadCheck();
                restoreSelection();
                startPolling();
                toast('已重新加载');
            },
        );
        return;
    }
    await loadDecisions();
    await loadCheck();
    restoreSelection();
    startPolling();
    toast('已重新加载');
}

/** 重载后尽量保持原选中位置。 */
function restoreSelection() {
    if (state.selected) {
        const still = state.blocks.find((b) => b.line === state.selected.line);
        if (still) {
            selectBlock(still.line, false);
            return;
        }
    }
    const firstP0 = state.issues.find((i) => i.severity === 'P0' && i.line != null);
    if (firstP0) selectBlock(firstP0.line, false);
    else if (state.blocks.length > 0) selectBlock(state.blocks[0].line, false);
}

/**
 * 开始轮询 mtime。
 *
 * 三个前置条件缺一不可：
 *   1. 不是正在输入（contenteditable 聚焦时重绘会打断打字）
 *   2. 没有未保存的本地改动（那种情况下用户正在编辑，别打扰）
 *   3. 弹层没开着
 *
 * 触发时**只弹横幅，不自动重绘** —— 自动重绘会吞掉用户正在看的位置和选中态。
 * 让用户自己决定什么时候加载，这是 svg_editor 的做法，也确实更稳。
 */
function startPolling() {
    if (state.pollTimer) clearInterval(state.pollTimer);
    state.pollTimer = setInterval(async () => {
        if (state.dirty.size > 0) return;
        if (document.getElementById('modal-overlay').style.display === 'flex') return;
        const active = document.activeElement;
        if (active && active.isContentEditable) return;

        try {
            const res = await fetch('/api/mtime').then((r) => r.json());
            if (!res || !res.ok) return;
            if (state.mtime != null && res.mtime != null && res.mtime !== state.mtime) {
                showDriftBanner();
            }
        } catch {
            /* 网络抖动忽略，下一轮再试 */
        }
    }, POLL_MS);
}

async function loadDecisions() {
    const res = await fetch('/api/decisions').then((r) => r.json()).catch(() => null);
    state.decisions = (res && res.decisions) || [];
    renderAnnotations();
}

async function loadCheck() {
    const res = await fetch('/api/check').then((r) => r.json()).catch(() => null);
    if (!res || !res.ok) { toast('检查失败'); return; }
    state.blocks = res.blocks;
    state.issues = res.issues;
    // 记录本次渲染对应的磁盘状态，后续轮询据此判断漂移
    state.mtime = res.mtime != null ? res.mtime : null;
    hideDriftBanner();
    renderDoc();
    renderOutline();
    updateNavLabel();
}

// ── 事件 ──────────────────────────────────────────────────────────────────

document.getElementById('btn-add-annotation').addEventListener('click', addAnnotation);
document.getElementById('btn-undo').addEventListener('click', undoLast);
document.getElementById('btn-save').addEventListener('click', submitAnnotations);
document.getElementById('btn-exit-preview').addEventListener('click', () => {
    showModal('退出预览不会丢失已记录的决定（都写在 review-notes.json 里）。\n\n确定退出？', async () => {
        await post('/api/shutdown', {});
        document.body.innerHTML =
            '<div style="display:grid;place-items:center;height:100vh;color:#8a8aa8;font-size:14px">' +
            '预览已关闭。回到对话里说「继续」。</div>';
    });
});
document.getElementById('nav-top').addEventListener('click', () => {
    document.getElementById('doc-container').scrollTo({ top: 0, behavior: 'smooth' });
});
document.getElementById('nav-issue').addEventListener('click', jumpNextIssue);

// 页预览：刷新与关闭
document.getElementById('btn-refresh-pages').addEventListener('click', async () => {
    await loadPages();
    toast(state.pages.length > 0 ? `已载入 ${state.pages.length} 页` : '还没有渲染页');
});
document.getElementById('btn-rebuild').addEventListener('click', rebuildAndRender);

// 样式面板
for (const tabNode of document.querySelectorAll('.style-tab')) {
    tabNode.addEventListener('click', () => setStyleTab(tabNode.dataset.tab));
}
document.getElementById('style-panel-close').addEventListener('click', closeStylePanel);
document.getElementById('style-save').addEventListener('click', saveStyles);
document.getElementById('style-scope-spec').addEventListener('change', (event) => {
    document.getElementById('style-scope-hint').textContent = event.target.checked
        ? '只写入本项目规格，其他项目不受影响'
        : '改动会保存到偏好库，重新构建后生效';
});
document.getElementById('style-panel').addEventListener('click', (event) => {
    if (event.target.id === 'style-panel') closeStylePanel();
});

// 段落级样式面板
document.getElementById('para-style-close').addEventListener('click', closeParaStylePanel);
document.getElementById('para-style-save').addEventListener('click', saveParaStyle);
document.getElementById('para-style-clear').addEventListener('click', clearParaStyle);
document.getElementById('para-style-panel').addEventListener('click', (event) => {
    if (event.target.id === 'para-style-panel') closeParaStylePanel();
});
document.getElementById('page-viewer-close').addEventListener('click', closePageViewer);
document.getElementById('page-viewer').addEventListener('click', (event) => {
    // 点空白处也关闭，但点图片不关
    if (event.target.id === 'page-viewer') closePageViewer();
});
document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') closePageViewer();
});

document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        addAnnotation();
    }
});

(async function boot() {
    const cat = await fetch('/api/catalogs').then((r) => r.json()).catch(() => null);
    state.catalogs = cat && cat.verdicts ? cat : { verdicts: [] };
    state.recommendations = (cat && cat.recommendations) || {};

    await loadDecisions();
    state.originalDecisions = [...state.decisions];
    await loadStyles();
    await loadCheck();
    // 排版预览与正文检查并行拉，缺渲染页时不影响主流程
    await loadPages();
    await loadToc();

    // 自动选中第一个有 P0 的段落，让用户一进来就知道从哪开始
    const firstP0 = state.issues.find((i) => i.severity === 'P0' && i.line != null);
    if (firstP0) selectBlock(firstP0.line, false);
    else if (state.blocks.length > 0) selectBlock(state.blocks[0].line, false);

    startPolling();
})();
