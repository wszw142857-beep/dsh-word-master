/**
 * Word Master 偏好记忆：本地偏好库 + 每轮自动注入。
 *
 * 为什么要自己做一层，而不是直接依赖记忆空间
 * ------------------------------------------
 * 记忆空间是「按需检索」的：模型得**想起来**调用召回才会有内容。写作偏好这
 * 类约束恰恰不能靠自觉 —— 忘了召回一次，那一节就违反规定了。所以这里做两层：
 *
 *   1. **本地偏好库**（`$DSH_HOME/word-master/preferences.json`）是唯一事实
 *      来源，结构明确、可直接编辑、可版本化；
 *   2. **每轮注入**：偏好被渲染成一段系统提示词小节，通过
 *      `ctx.systemPrompt.section()` 挂在每一次请求上 —— 不依赖模型是否记得查。
 *
 * 记忆空间那侧作为**跨机器备份与长期档案**：`word_pref_memory_text` 把偏好库
 * 渲染成一段可直接交给 `mnemon_remember` 的文字，由用户说"记住"时写入。这样
 * 既不重复造记忆系统，也不让关键约束悬在一次召回上。
 *
 * 偏好分三态
 * ----------
 * - `default`：内置默认值，用户还没改过；
 * - `user`：用户明确要求过的（优先级最高，导出时只带这一类 + default 中未被覆盖的）；
 * - 被 `null` 显式关闭的项不注入。
 *
 * @module dsh-word-master/preferences
 */

import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join } from 'node:path';

/** 偏好库文件名。 */
const FILE_NAME = 'preferences.json';

/** 偏好库 schema 版本；结构变更时用它做迁移判断。 */
const SCHEMA_VERSION = 1;

/**
 * 解析 DSH 主目录。
 *
 * @returns `$DSH_HOME` 或 `~/.dsh`。
 */
function dshHome() {
	const env = process.env.DSH_HOME?.trim();
	return env !== undefined && env !== '' ? env : join(homedir(), '.dsh');
}

/**
 * 偏好库的绝对路径。
 *
 * @returns 路径字符串。
 */
export function preferencesPath() {
	return join(dshHome(), 'word-master', FILE_NAME);
}

/**
 * 内置默认偏好。
 *
 * ⚠ 设计原则：**默认不替用户做语言判断**
 * -------------------------------------
 * 这是通用文档工具，不是某个人或某个学科的写作规范。任何"具体词表"（禁用词、
 * 文学化词、节首句句式、引文格式）都属于**用户偏好**，默认必须为空或关闭。
 * 否则质检门会拿用户从未配置过的规则去拦他的文档 —— 那不是检查，是越权。
 *
 * 默认只保留**纯结构性**的检查（全角括号、标题层级、章节缺失），这些不对内容
 * 风格做任何假设。语言类规则完整保留在结构里，用户想要就一条 `word_pref set`
 * 打开。
 */
export const DEFAULT_PREFERENCES = {
	punctuation: {
		halfWidthBracketsOnly: true,
		note: '全文半角括号 (),禁止全角（）',
	},
	// 词表默认为空：内容因语言、学科、期刊要求差异极大
	bannedPhrases: {
		defensive: [],
		delivery: [],
		meta: [],
		process: [],
	},
	paragraph: {
		oneTopicPerParagraph: null,
		mergeAdjacentShortParagraphs: null,
		progression: null,
	},
	sectionOpener: {
		enabled: false,
		pattern: '',
		methodChapterExempt: true,
	},
	methodChapter: {
		noConcreteNumbers: false,
		keepOnly: [],
		allowSimulationSettings: true,
		noTablePointers: null,
		keepFormulaExplanations: null,
		noOpenerSentence: null,
	},
	resultsChapter: {
		noForwardReference: false,
		noRepeatFromMethod: false,
		oneNumberPerExperiment: null,
	},
	terminology: {
		plainLanguage: null,
		avoidLiteraryWords: [],
		significanceNeedsTest: false,
		explainFirstOccurrence: false,
	},
	formatting: {
		bodyFont: '宋体',
		latinFont: 'Times New Roman',
		bodySizePt: 12,
		lineSpacing: 1.5,
		firstLineIndentChars: 2,
		marginCm: { top: 2.54, bottom: 2.54, left: 3.17, right: 3.17 },
		headingStyleBuiltin: true,
	},
	// GB/T 7714 只是众多规范之一，用户没说要查就不该查
	citation: {
		style: '',
		numbering: '',
	},
	autoInjection: {
		enabled: true,
		maxChars: 4000,
	},
	notes: [],
};

/** 深拷贝（偏好对象只有 JSON 值）。 */
function clone(value) {
	return JSON.parse(JSON.stringify(value));
}

/** 判断是否为普通对象。 */
function isPlainObject(value) {
	return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * 把补丁深合并进目标。
 *
 * 规则：对象递归合并；数组与标量整体替换；`null` 表示**显式关闭**，保留 null。
 *
 * @param target 目标对象（会被修改）。
 * @param patch 补丁对象。
 * @returns 合并后的目标。
 */
function deepMerge(target, patch) {
	for (const [key, value] of Object.entries(patch)) {
		if (isPlainObject(value) && isPlainObject(target[key])) {
			deepMerge(target[key], value);
		} else {
			target[key] = value;
		}
	}
	return target;
}

/**
 * 读取偏好库；文件不存在时返回内置默认值。
 *
 * 读取失败（JSON 损坏）时**不抛异常**：返回默认值并在 `_warning` 里说明，
 * 避免一个坏文件把整个预设装载搞崩。
 *
 * @returns `{ preferences, source, warning? }`。
 */
export function loadPreferences() {
	const path = preferencesPath();
	const preferences = clone(DEFAULT_PREFERENCES);
	if (!existsSync(path)) {
		return { preferences, source: 'default', path };
	}
	try {
		const raw = readFileSync(path, 'utf8').replace(/^\uFEFF/, '');
		const parsed = JSON.parse(raw);
		const merged = deepMerge(preferences, isPlainObject(parsed.values) ? parsed.values : parsed);
		return { preferences: merged, source: 'file', path };
	} catch (error) {
		return {
			preferences,
			source: 'default',
			path,
			warning: `偏好库读取失败，已回退到默认值：${String(error?.message ?? error)}`,
		};
	}
}

/**
 * 写入偏好库（原子替换：先写临时文件再 rename）。
 *
 * @param patch 要合并进去的补丁。
 * @returns `{ ok, path, preferences, error? }`。
 */
export function savePreferences(patch) {
	const path = preferencesPath();
	try {
		const current = loadPreferences();
		const values = deepMerge(current.preferences, patch ?? {});
		mkdirSync(dirname(path), { recursive: true });
		const payload = {
			schemaVersion: SCHEMA_VERSION,
			updatedAt: new Date().toISOString(),
			values,
		};
		const tmp = `${path}.tmp`;
		writeFileSync(tmp, `${JSON.stringify(payload, null, 2)}\n`, 'utf8');
		renameSync(tmp, path);
		return { ok: true, path, preferences: values };
	} catch (error) {
		return { ok: false, path, error: String(error?.message ?? error) };
	}
}

/**
 * 偏好项的能力分级。
 *
 * 为什么需要这张表
 * ----------------
 * 早期版本把全部偏好平铺成一段清单，读起来像"这些都已经被强制执行"。实际
 * 只有一部分有对应的机器判据，其余靠模型自觉 —— 用户改了一个不生效的项，
 * 会以为门禁失灵。把"会被检查"和"只是要求"分开写，注入文本才诚实。
 *
 * ⚠ `enforced` 里列出的是**能力**（该项有机器判据），不是**默认开启**。
 * 语言类规则（禁用词、节首句、术语、引文）默认全部关闭，用户配了才生效；
 * 结构性规则（全角括号、标题层级、章节覆盖）默认开启，因为它们不对内容风格
 * 做任何假设。
 *
 * 新增偏好项时**必须**在这里登记；`verify.mjs` 会比对这份表与
 * `wm_checks.run_all` 实际读取的键，漏登记会被自检抓出来。
 */
export const PREFERENCE_CAPABILITY = {
	enforced: [
		'punctuation.halfWidthBracketsOnly',
		'bannedPhrases',
		'sectionOpener',
		'methodChapter.noConcreteNumbers',
		'resultsChapter.noRepeatFromMethod',
		'resultsChapter.noForwardReference',
		'terminology.avoidLiteraryWords',
		'terminology.significanceNeedsTest',
		'terminology.explainFirstOccurrence',
		'citation.style',
		'formatting',
	],
	advisory: [
		'paragraph',
		'methodChapter.keepOnly',
		'methodChapter.noTablePointers',
		'methodChapter.noOpenerSentence',
		'resultsChapter.oneNumberPerExperiment',
		'terminology.plainLanguage',
		'notes',
		'autoInjection',
	],
};

/**
 * 默认关闭的规则（能力存在，但需要用户显式开启）。
 *
 * 这份清单的用途是让 `word_pref` / `word_style` 的读接口能明确告诉用户
 * "这些项现在没生效，要开请给这些键"。没有它，用户只会看到一堆 false 和空数组，
 * 很难判断是"没配"还是"配错了"。
 */
export const OPT_IN_RULES = {
	'sectionOpener.enabled': '节首句句式检查',
	'bannedPhrases': '四类禁用词表（默认空）',
	'methodChapter.noConcreteNumbers': '方法章具体数值检查',
	'resultsChapter.noForwardReference': '结果章前向引用检查',
	'resultsChapter.noRepeatFromMethod': '结果章重复方法检查',
	'terminology.avoidLiteraryWords': '用词黑名单（默认空）',
	'terminology.significanceNeedsTest': '"显著"需统计检验',
	'terminology.explainFirstOccurrence': '缩写首现需解释',
	'citation.style': '引文格式检查（默认不查）',
};

/**
 * 样式层偏好键。
 *
 * 这些键不在 `DEFAULT_PREFERENCES` 里（样式有自己的一套默认值，见
 * `wm_styles.py` 的 DEFAULT_FONTS / DEFAULT_PARAGRAPHS / …），但同样由
 * `renderPreferencesSection` 之外的通路生效 —— 构建时读，不做机器判定。
 * 单独列出来是为了让能力表覆盖率检查能对照"全部可配置项"。
 */
export const STYLE_PREFERENCE_KEYS = ['fonts', 'paragraphs', 'tables', 'textStyles', 'document'];

/**
 * 把偏好渲染成系统提示词小节。
 *
 * 分两段输出：**质检门会检查的**（硬约束）与**写作要求**。注入的每一行都该是
 * 模型能直接照做的，所以不写解释性长文。
 *
 * ⚠ 没有配置任何语言类偏好时，**不要注入任何语言规则**
 * -----------------------------------------------------
 * 早期版本把一整份个人规范当成默认值注入，于是每个用户（哪怕只想写个说明书）
 * 都会被要求"每节首句用为了……""禁止出现不能/无法"。这是把维护者的偏好强加给
 * 使用者。现在只有用户真的配了（或内置的结构性约束）才出现在这里。
 *
 * @param preferences 偏好对象。
 * @param options 选项。
 * @param options.maxChars 字符上限；超出时按段落截断并标注。
 * @returns 提示词文本；完全没有任何约束时返回空串。
 */
export function renderPreferencesSection(preferences, options = {}) {
	const maxChars = Number.isInteger(options.maxChars) ? options.maxChars : preferences?.autoInjection?.maxChars ?? 4000;
	if (preferences?.autoInjection?.enabled === false) return '';

	const hard = [];
	const soft = [];

	const punct = preferences.punctuation ?? {};
	if (punct.halfWidthBracketsOnly === true) {
		hard.push('- 标点：全文半角括号 `()`，不出现全角 `（）`。');
	}

	const banned = preferences.bannedPhrases ?? {};
	const bannedLabels = [
		['defensive', '防御性表述'],
		['delivery', '交付性用语'],
		['meta', '元表述'],
		['process', '过程性叙述'],
	];
	for (const [key, label] of bannedLabels) {
		const words = Array.isArray(banned[key]) ? banned[key].filter((w) => typeof w === 'string' && w !== '') : [];
		if (words.length > 0) hard.push(`- 禁止${label}：${words.join('、')}`);
	}

	const paragraph = preferences.paragraph ?? {};
	if (paragraph.oneTopicPerParagraph === true) {
		soft.push('- 段落：一段承担一个完整论题，同论题的相邻短段合并。');
	}
	if (typeof paragraph.progression === 'string' && paragraph.progression !== '') {
		soft.push(`- 段内推进：${paragraph.progression}。`);
	}

	const opener = preferences.sectionOpener ?? {};
	if (opener.enabled === true && typeof opener.pattern === 'string' && opener.pattern !== '') {
		hard.push(
			`- 每节首句统一句式：${opener.pattern}${opener.methodChapterExempt === true ? '；方法章节除外' : ''}。`,
		);
	}

	const method = preferences.methodChapter ?? {};
	if (method.noConcreteNumbers === true) {
		const keep = Array.isArray(method.keepOnly) ? method.keepOnly.join('、') : '';
		hard.push(`- 方法章节只说明方法，不出现具体数值${keep === '' ? '' : `；仅保留${keep}`}。`);
	}
	if (method.noTablePointers === true) soft.push('- 方法章节不指向具体表格，用方法表述。');
	if (method.noOpenerSentence === true) soft.push('- 方法章节不加统一的节首句式。');

	const results = preferences.resultsChapter ?? {};
	if (results.noForwardReference === true) hard.push('- 结果章节不提前引用后文才出现的表图号或阈值。');
	if (results.noRepeatFromMethod === true) hard.push('- 方法章节已讲过的定义、公式、参数表，结果章节删除，只留指向。');
	if (results.oneNumberPerExperiment === true) soft.push('- 同一实验的数值只在一处讲，另一处用指代。');

	const term = preferences.terminology ?? {};
	if (term.plainLanguage === true) soft.push('- 术语用白话，首次出现给一句解释，之后直接用。');
	const literary = Array.isArray(term.avoidLiteraryWords) ? term.avoidLiteraryWords.filter((w) => typeof w === 'string') : [];
	if (literary.length > 0) hard.push(`- 避免以下用词：${literary.join('、')}。`);
	if (term.significanceNeedsTest === true) hard.push('- 用"显著"必须有统计检验支撑并给出统计量。');
	if (term.explainFirstOccurrence === true) hard.push('- 缩写首次出现给中文解释。');

	const fmt = preferences.formatting ?? {};
	const fmtBits = [];
	if (typeof fmt.bodyFont === 'string') fmtBits.push(`中文${fmt.bodyFont}`);
	if (typeof fmt.latinFont === 'string') fmtBits.push(`西文${fmt.latinFont}`);
	if (Number.isFinite(fmt.bodySizePt)) fmtBits.push(`正文 ${fmt.bodySizePt}pt`);
	if (Number.isFinite(fmt.lineSpacing)) fmtBits.push(`${fmt.lineSpacing} 倍行距`);
	if (Number.isFinite(fmt.firstLineIndentChars)) fmtBits.push(`首行缩进 ${fmt.firstLineIndentChars} 字符`);
	if (fmtBits.length > 0) soft.push(`- 版式（由构建脚本自动应用，无需在正文里处理）：${fmtBits.join('，')}。`);

	const citation = preferences.citation ?? {};
	if (typeof citation.style === 'string' && citation.style !== '') {
		soft.push(
			`- 引文格式：${citation.style}${typeof citation.numbering === 'string' && citation.numbering !== '' ? `，${citation.numbering}` : ''}。`,
		);
	}

	const notes = Array.isArray(preferences.notes) ? preferences.notes.filter((n) => typeof n === 'string' && n.trim() !== '') : [];
	for (const note of notes) soft.push(`- ${note}`);

	if (hard.length === 0 && soft.length === 0) return '';

	const lines = ['## 当前文档的写作约定', ''];
	if (hard.length > 0) {
		lines.push('### 质检门会检查（违反即阻断交付）', '');
		lines.push(...hard);
		lines.push('');
	}
	if (soft.length > 0) {
		lines.push('### 写作要求', '');
		lines.push(...soft);
		lines.push('');
	}

	let text = `${lines.join('\n').replace(/\n+$/, '')}\n\n写作前先调 word_spec 冻结规格，交付前必须过 word_gate。`;
	if (text.length > maxChars) {
		text = `${text.slice(0, maxChars)}\n（偏好已截断，完整内容见 ${preferencesPath()}）`;
	}
	return text;
}

/**
 * 把偏好渲染成可直接写入记忆空间的一段文字。
 *
 * 只输出被用户显式改过或语义关键的条目，避免把默认值当作"用户要求"存进长期记忆。
 *
 * @param preferences 偏好对象。
 * @returns 文本。
 */
export function renderMemoryText(preferences) {
	const lines = ['用户写作偏好（Word Master，长期有效）：', ''];
	const section = renderPreferencesSection(preferences, { maxChars: 12000 });
	const body = section.replace(/^## .*\n\n/, '').replace(/\n\n写作前先调.*$/s, '');
	lines.push(body.trim());
	return lines.join('\n');
}

/** 供测试与自检使用。 */
export const __internals = { deepMerge, dshHome, SCHEMA_VERSION };
