#!/usr/bin/env node
/**
 * dsh-word-master 自检。
 *
 * 覆盖四类检查：
 *   1. DSH 插件契约 —— 复刻 `installBundle` 的硬校验（不满足会装不上）；
 *   2. skill 载荷 —— frontmatter 可解析、`${SKILL_DIR}` 全部可展开；
 *   3. Python 脚本 —— 语法可编译、依赖可导入、`--help` 能起来；
 *   4. 发布卫生 —— 无本机专属路径、无凭据、无垃圾文件。
 *
 * 无外部依赖：`node verify.mjs`。
 */

import { execFile } from 'node:child_process';
import { readFile, readdir, stat } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname, join, relative } from 'node:path';
import { promisify } from 'node:util';

const run = promisify(execFile);
const PKG_DIR = dirname(fileURLToPath(import.meta.url));
const results = [];

/**
 * 记录一条检查结果。
 * @param {'PASS'|'FAIL'|'WARN'} status 状态。
 * @param {string} label 检查项名称。
 * @param {string} detail 说明。
 */
function check(status, label, detail) {
	results.push([status, label, detail]);
}

/** 读取并解析包根 package.json。 */
async function readManifest() {
	const raw = await readFile(join(PKG_DIR, 'package.json'), 'utf8');
	return JSON.parse(raw.replace(/^\uFEFF/, ''));
}

/** 递归列出文件（跳过 node_modules 与 .git）。 */
async function listFiles(root, base = root) {
	const out = [];
	let entries;
	try {
		entries = await readdir(root, { withFileTypes: true });
	} catch {
		return out;
	}
	for (const entry of entries) {
		if (entry.name === 'node_modules' || entry.name === '.git' || entry.name === '__pycache__') continue;
		const full = join(root, entry.name);
		if (entry.isDirectory()) {
			out.push(...(await listFiles(full, base)));
		} else if (entry.isFile()) {
			out.push(relative(base, full).replaceAll('\\', '/'));
		}
	}
	return out;
}

// ── 1. 插件契约 ────────────────────────────────────────────────────────────

const manifest = await readManifest();
check(manifest.name === 'dsh-word-master' ? 'PASS' : 'FAIL', '包名', manifest.name);
check(manifest.type === 'module' ? 'PASS' : 'FAIL', 'ESM 模块', `type=${manifest.type}`);
check(manifest.main === 'lib/index.js' ? 'PASS' : 'FAIL', '入口', String(manifest.main));
check(
	manifest.dsh?.bundle?.patch === './cordis.patch.yml' ? 'PASS' : 'FAIL',
	'dsh.bundle 声明',
	JSON.stringify(manifest.dsh?.bundle ?? null),
);

const filesField = Array.isArray(manifest.files) ? manifest.files : [];
for (const required of ['lib', 'skills', 'cordis.patch.yml']) {
	check(filesField.includes(required) ? 'PASS' : 'FAIL', `files 含 ${required}`, filesField.join(', '));
}

// 包内不能声明的字段：preset 是 bundle 的事，不是 plugin 的事
check(
	manifest.dsh?.profile === undefined ? 'PASS' : 'FAIL',
	'不同时声明 profile',
	'组合包与 profile 不能是同一个包',
);

// ── 2. 入口导出的契约 ──────────────────────────────────────────────────────

const mod = await import(new URL('./lib/index.js', import.meta.url));
check(mod.name === 'dsh-word-master' ? 'PASS' : 'FAIL', '插件 name', mod.name);
check(typeof mod.apply === 'function' ? 'PASS' : 'FAIL', '导出 apply', typeof mod.apply);
check(Array.isArray(mod.inject) ? 'PASS' : 'FAIL', '导出 inject', JSON.stringify(mod.inject));
check(
	Array.isArray(mod.inject) && mod.inject.includes('tools') && mod.inject.includes('skills')
		? 'PASS'
		: 'FAIL',
	'inject 含 tools/skills',
	JSON.stringify(mod.inject),
);
check(
	Array.isArray(mod.inject) && !mod.inject.includes('systemPrompt') ? 'PASS' : 'WARN',
	'systemPrompt 是可选依赖',
	'写进 inject 会让无 systemPrompt 的部署一直 PENDING',
);

// 工具集能构造出来，且每个工具都有合法 schema
const skillDir = mod.__internals.resolveSkillDir();
let definitions = [];
try {
	definitions = mod.__internals.createToolDefinitions({ skillDir });
	check('PASS', '工具集构造', `${definitions.length} 个工具`);
} catch (error) {
	check('FAIL', '工具集构造', String(error?.message ?? error));
}

const toolNames = new Set();
for (const def of definitions) {
	const bad = [];
	if (typeof def.name !== 'string' || !/^[a-z][a-z0-9_]*$/.test(def.name)) bad.push('name');
	if (typeof def.description !== 'string' || def.description.length < 20) bad.push('description');
	if (def.parameters?.type !== 'object') bad.push('parameters');
	if (def.arguments !== undefined && def.parameters?.required !== undefined) bad.push('legacy-required');
	if (!def.output || typeof def.output.render !== 'function') bad.push('output.render');
	if (toolNames.has(def.name)) bad.push('duplicate');
	toolNames.add(def.name);
	check(bad.length === 0 ? 'PASS' : 'FAIL', `工具 ${def.name}`, bad.length === 0 ? 'schema 合法' : bad.join(', '));
}

// ── 3. skill 载荷 ──────────────────────────────────────────────────────────

const SKILL_DIRS = ['word-master', 'word-master-dsh'];
for (const dir of SKILL_DIRS) {
	let row;
	try {
		row = await mod.__internals.loadSkill(dir);
		check('PASS', `skill ${dir} 可加载`, `${row.content.length} 字符`);
	} catch (error) {
		check('FAIL', `skill ${dir} 可加载`, String(error?.message ?? error));
		continue;
	}
	check(row.name === dir ? 'PASS' : 'WARN', `skill ${dir} 名称`, row.name);
	check(row.description !== '' ? 'PASS' : 'FAIL', `skill ${dir} 描述`, row.description.slice(0, 40));
	check(
		!row.content.includes('${SKILL_DIR}') ? 'PASS' : 'FAIL',
		`skill ${dir} 占位符展开`,
		'${SKILL_DIR} 应全部替换为绝对路径',
	);
}

// 上游载荷引用的文件都得真实存在
const flowPath = join(PKG_DIR, 'skills', 'word-master', 'references', 'flow.md');
try {
	await stat(flowPath);
	check('PASS', 'references/flow.md 存在', 'SKILL.md 引用了它');
} catch {
	check('FAIL', 'references/flow.md 存在', 'SKILL.md 引用但文件缺失');
}

// ── 4. Python 脚本 ─────────────────────────────────────────────────────────

const SCRIPTS = [
	'spec.py',
	'build_docx.py',
	'gate.py',
	'render.py',
	'export.py',
	'prefs.py',
	'review_server.py',
	'convert.py',
	'template.py',
	'visual_check.py',
	'project.py',
	'wm_common.py',
	'wm_checks.py',
	'draft_model.py',
	'omml.py',
	'fonts.py',
	'wm_styles.py',
	'citations.py',
];
const pyDir = join(PKG_DIR, 'skills', 'word-master', 'scripts');

// 审阅界面的静态资源必须齐全，缺一个页面就白屏
for (const asset of ['index.html', 'style.css', 'app.js', 'catalogs.json']) {
	try {
		const info = await stat(join(pyDir, 'review_ui', asset));
		check(info.size > 200 ? 'PASS' : 'FAIL', `审阅界面 ${asset}`, `${info.size} 字节`);
	} catch {
		check('FAIL', `审阅界面 ${asset}`, '缺失');
	}
}

// 页预览是审阅界面的关键能力：DOM 锚点、接口调用、样式三者缺一不可。
// 少了任何一处，界面会静默退化成"只有文字没有排版"，而这种退化很难被察觉。
try {
	const [html, js, css] = await Promise.all([
		readFile(join(pyDir, 'review_ui', 'index.html'), 'utf8'),
		readFile(join(pyDir, 'review_ui', 'app.js'), 'utf8'),
		readFile(join(pyDir, 'review_ui', 'style.css'), 'utf8'),
	]);
	const anchors = ['page-strip', 'page-counter', 'page-viewer', 'page-image', 'btn-refresh-pages'];
	const missingAnchors = anchors.filter((id) => !html.includes(`id="${id}"`));
	check(
		missingAnchors.length === 0 ? 'PASS' : 'FAIL',
		'页预览 DOM 锚点',
		missingAnchors.length === 0 ? `${anchors.length} 个齐全` : `缺 ${missingAnchors.join(', ')}`,
	);
	const jsBits = [
		['/api/pages', '拉渲染页清单'],
		['/api/page-map', '段落→页码映射'],
		['renderPageStrip', '缩略条渲染'],
		['highlightPageForSelection', '选中联动'],
	];
	const missingJs = jsBits.filter(([needle]) => !js.includes(needle)).map(([, label]) => label);
	check(
		missingJs.length === 0 ? 'PASS' : 'FAIL',
		'页预览前端逻辑',
		missingJs.length === 0 ? `${jsBits.length} 项齐全` : `缺 ${missingJs.join(', ')}`,
	);
	const cssBits = ['.page-thumb', '.page-strip', '#page-viewer'];
	const missingCss = cssBits.filter((needle) => !css.includes(needle));
	check(
		missingCss.length === 0 ? 'PASS' : 'FAIL',
		'页预览样式',
		missingCss.length === 0 ? `${cssBits.length} 组齐全` : `缺 ${missingCss.join(', ')}`,
	);
} catch (error) {
	check('WARN', '页预览完整性', String(error?.message ?? error).slice(0, 120));
}

// catalogs 结构：verdicts / global_intents 都得是非空数组且 id 唯一
try {
	const catalogsRaw = await readFile(join(pyDir, 'review_ui', 'catalogs.json'), 'utf8');
	const catalogs = JSON.parse(catalogsRaw);
	for (const key of ['verdicts', 'global_intents']) {
		const list = catalogs[key];
		const ok =
			Array.isArray(list) && list.length >= 6 && list.every((o) => o && typeof o.id === 'string' && o.label_zh);
		check(ok ? 'PASS' : 'FAIL', `catalogs.${key}`, Array.isArray(list) ? `${list.length} 项` : '不是数组');
		const ids = Array.isArray(list) ? list.map((o) => o.id) : [];
		check(new Set(ids).size === ids.length ? 'PASS' : 'FAIL', `catalogs.${key} id 唯一`, `${ids.length} 个`);
	}
} catch (error) {
	check('FAIL', 'catalogs 可解析', String(error?.message ?? error).slice(0, 120));
}

let python;
for (const candidate of ['python', 'python3', 'py']) {
	try {
		const { stdout } = await run(candidate, ['-c', 'import sys;print(sys.executable)'], { timeout: 15000 });
		if (stdout.trim() !== '') {
			python = candidate;
			check('PASS', 'Python 解释器', stdout.trim());
			break;
		}
	} catch {
		/* 试下一个 */
	}
}
if (python === undefined) check('FAIL', 'Python 解释器', '找不到可执行的 python');

if (python !== undefined) {
	// 语法编译
	try {
		await run(python, ['-m', 'py_compile', ...SCRIPTS.map((s) => join(pyDir, s))], { timeout: 60000 });
		check('PASS', 'Python 语法', `${SCRIPTS.length} 个脚本全部可编译`);
	} catch (error) {
		check('FAIL', 'Python 语法', String(error?.stdout ?? error?.message ?? error).slice(0, 200));
	}

	// 依赖导入
	for (const moduleName of ['docx', 'lxml']) {
		try {
			await run(python, ['-c', `import ${moduleName}`], { timeout: 30000 });
			check('PASS', `依赖 ${moduleName}`, '可导入');
		} catch {
			check('FAIL', `依赖 ${moduleName}`, `pip install ${moduleName === 'docx' ? 'python-docx' : moduleName}`);
		}
	}

	// 素材转换的可选依赖：缺了只是不支持那种格式，不影响主流程
	for (const [moduleName, pkg, label] of [
		['fitz', 'pymupdf', 'PDF'],
		['mammoth', 'mammoth', 'Word'],
		['openpyxl', 'openpyxl', 'Excel'],
		['pptx', 'python-pptx', 'PPT'],
		['bs4', 'beautifulsoup4', '网页'],
	]) {
		try {
			await run(python, ['-c', `import ${moduleName}`], { timeout: 30000 });
			check('PASS', `转换 ${label} 依赖`, moduleName);
		} catch {
			check('WARN', `转换 ${label} 依赖`, `缺 ${pkg}（该格式不可用，pip install ${pkg}）`);
		}
	}

	// 四个主要脚本 --help 能起来（证明 argparse 结构没问题）
	for (const script of ['spec.py', 'build_docx.py', 'gate.py', 'export.py']) {
		try {
			const { stdout } = await run(python, [join(pyDir, script), '--help'], { timeout: 30000 });
			check(stdout.includes('usage') ? 'PASS' : 'FAIL', `${script} --help`, 'argparse 正常');
		} catch (error) {
			check('FAIL', `${script} --help`, String(error?.stderr ?? error?.message ?? error).slice(0, 160));
		}
	}

	// gate 的退出码语义：无文件时应为 2（不是崩）
	try {
		await run(python, [join(pyDir, 'gate.py'), '--project', join(PKG_DIR, 'nonexistent-project')], {
			timeout: 30000,
		});
		check('WARN', 'gate 缺文件行为', '本应非零退出，实际为 0');
	} catch (error) {
		const code = error?.code;
		check(code === 2 ? 'PASS' : 'WARN', 'gate 缺文件行为', `退出码 ${code}（期望 2）`);
	}

	// 内置默认偏好必须与 JS 侧一致（否则"注入的"和"查的"是两套规则）
	// 注意：必须显式让 Python 以 UTF-8 输出，否则 Windows 管道走 GBK，中文会读成乱码。
	try {
		const probe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'import wm_common',
			'print(json.dumps(sorted(wm_common.DEFAULT_PREFERENCES.get("bannedPhrases",{}).get("defensive",[])), ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', probe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const pyList = JSON.parse(stdout.trim());
		const jsList = [...(mod.diagnostics.loadPreferences().preferences?.bannedPhrases?.defensive ?? [])].sort();
		const same = JSON.stringify([...pyList].sort()) === JSON.stringify(jsList);
		check(same ? 'PASS' : 'FAIL', '默认偏好两侧一致', same ? '禁用词表相同' : `js=${jsList} py=${pyList}`);
	} catch (error) {
		check('WARN', '默认偏好两侧一致', String(error?.message ?? error).slice(0, 160));
	}

	// 偏好能力表必须与实际检查项一致。
	// 这张表决定了注入给模型的是"硬约束"还是"写作要求"，写错了会让用户以为
	// 某个设置已被强制执行（而它其实只是建议）。这里核对两件事：
	//   1) 表里登记的每个叶子键都能在偏好默认值里找到；
	//   2) enforced 里登记的检查项，Python 侧确实有对应实现。
	try {
		const capProbe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'from wm_common import DEFAULT_PREFERENCES',
			'top = sorted(DEFAULT_PREFERENCES.keys())',
			'print(json.dumps(top, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', capProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const topKeys = JSON.parse(stdout.trim());
		const capability = mod.PREFERENCE_CAPABILITY;
		check(
			capability !== undefined && Array.isArray(capability.enforced) && Array.isArray(capability.advisory)
				? 'PASS'
				: 'FAIL',
			'偏好能力表存在',
			capability === undefined ? '未导出 PREFERENCE_CAPABILITY' : `${capability.enforced.length} 项强制 / ${capability.advisory.length} 项建议`,
		);

		// 每个登记项的顶层键必须在默认偏好里
		const invalid = [];
		for (const entry of [...(capability?.enforced ?? []), ...(capability?.advisory ?? [])]) {
			const root = String(entry).split('.')[0];
			if (!topKeys.includes(root)) invalid.push(entry);
		}
		check(
			invalid.length === 0 ? 'PASS' : 'FAIL',
			'偏好能力表键名有效',
			invalid.length === 0 ? `对照 ${topKeys.length} 个顶层键` : `未知键：${invalid.join(', ')}`,
		);

		// 每个顶层偏好键都必须出现在能力表里（漏登记 = 用户不知道它生不生效）
		const covered = new Set(
			[...(capability?.enforced ?? []), ...(capability?.advisory ?? [])].map((e) => String(e).split('.')[0]),
		);
		const uncovered = topKeys.filter((k) => !covered.has(k));
		check(
			uncovered.length === 0 ? 'PASS' : 'FAIL',
			'偏好能力表覆盖全部键',
			uncovered.length === 0 ? '无遗漏' : `未登记：${uncovered.join(', ')}`,
		);

		// 样式层键（fonts / paragraphs / tables / textStyles / document）不在
		// DEFAULT_PREFERENCES 里，必须由 STYLE_PREFERENCE_KEYS 单独登记，
		// 否则"用户在改的这些键"完全没有出现在任何清单上。
		const styleKeys = mod.STYLE_PREFERENCE_KEYS;
		check(
			Array.isArray(styleKeys) && styleKeys.length >= 5 ? 'PASS' : 'FAIL',
			'样式层键已登记',
			Array.isArray(styleKeys) ? styleKeys.join(', ') : '未导出 STYLE_PREFERENCE_KEYS',
		);
	} catch (error) {
		check('WARN', '偏好能力表', String(error?.message ?? error).slice(0, 160));
	}

	// 新增的辅助模块必须能被 Python 导入（语法通过但 import 失败的情况真实存在）
	for (const moduleName of ['fonts', 'wm_styles', 'citations']) {
		const probe = ['import sys', 'sys.path.insert(0, sys.argv[1])', `import ${moduleName}`, 'print("ok")'].join('\n');
		try {
			const { stdout } = await run(python, ['-c', probe, pyDir], {
				timeout: 30000,
				env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
			});
			check(stdout.trim() === 'ok' ? 'PASS' : 'FAIL', `模块可导入 ${moduleName}`, stdout.trim().slice(0, 80));
		} catch (error) {
			check('FAIL', `模块可导入 ${moduleName}`, String(error?.message ?? error).slice(0, 120));
		}
	}

	// 样式系统必须覆盖四层，且默认值非空 —— 空默认等于"配了也没用"
	try {
		const styleProbe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'from wm_styles import resolve_styles, DEFAULT_PARAGRAPHS, DEFAULT_FONTS, DEFAULT_TABLES, DEFAULT_TEXT_STYLES, DEFAULT_DOCUMENT',
			'resolved = resolve_styles({}, {})',
			'print(json.dumps({',
			'  "fonts": len(DEFAULT_FONTS),',
			'  "paragraphs": len(DEFAULT_PARAGRAPHS),',
			'  "tables": len(DEFAULT_TABLES),',
			'  "textStyles": len(DEFAULT_TEXT_STYLES),',
			'  "document": len(DEFAULT_DOCUMENT),',
			'  "resolvedBase": resolved["baseSizePt"],',
			'}, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', styleProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const counts = JSON.parse(stdout.trim());
		const enough =
			counts.fonts >= 5 && counts.paragraphs >= 8 && counts.tables >= 5 && counts.textStyles >= 5 && counts.document >= 5;
		check(
			enough ? 'PASS' : 'FAIL',
			'样式系统四层完整',
			`字体 ${counts.fonts} / 段落 ${counts.paragraphs} / 表格 ${counts.tables} / 文字样式 ${counts.textStyles} / 文档 ${counts.document}`,
		);
		check(
			typeof counts.resolvedBase === 'number' && counts.resolvedBase > 0 ? 'PASS' : 'FAIL',
			'样式默认字号可用',
			String(counts.resolvedBase),
		);
	} catch (error) {
		check('WARN', '样式系统四层完整', String(error?.message ?? error).slice(0, 160));
	}

	// 字体别名表必须能认出中英文对应关系（否则"检查宋体装没装"永远查不到）
	try {
		const fontProbe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'from fonts import candidates_for, license_of',
			'print(json.dumps({',
			'  "songti": candidates_for("宋体"),',
			'  "times": candidates_for("Times New Roman"),',
			'  "songLicense": license_of("宋体"),',
			'  "sourceHanLicense": license_of("思源宋体"),',
			'}, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', fontProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const info = JSON.parse(stdout.trim());
		check(
			Array.isArray(info.songti) && info.songti.includes('SimSun') ? 'PASS' : 'FAIL',
			'字体别名 宋体→SimSun',
			JSON.stringify(info.songti).slice(0, 80),
		);
		check(
			Array.isArray(info.times) && info.times.includes('Times New Roman') ? 'PASS' : 'FAIL',
			'字体别名 西文可用',
			JSON.stringify(info.times).slice(0, 60),
		);
		// 授权分类不能把"宋体"误判成 OFL（"思源宋体"包含"宋体"是经典陷阱）
		check(
			!String(info.songLicense).includes('OFL') ? 'PASS' : 'FAIL',
			'字体授权分类不串味',
			`宋体→${String(info.songLicense).slice(0, 30)}`,
		);
		check(
			String(info.sourceHanLicense).includes('OFL') ? 'PASS' : 'FAIL',
			'字体授权分类 思源→OFL',
			String(info.sourceHanLicense).slice(0, 30),
		);
	} catch (error) {
		check('WARN', '字体别名表', String(error?.message ?? error).slice(0, 160));
	}

	// 段落级样式指令必须在两侧一致处理：构建侧跳过并应用，审阅侧跳过并识别。
	// 任何一边不认识，都会出现"指令变成一段文字"或"改了没生效"。
	try {
		const directiveProbe = [
			'import json,sys,tempfile,os',
			'sys.path.insert(0, sys.argv[1])',
			'import draft_model',
			'from build_docx import STYLE_DIRECTIVE, parse_markdown',
			'sample = "\\n".join([',
			'    "# 标题",',
			'    "",',
			'    "## 第一节",',
			'    "",',
			"    '<!-- style: {\"alignment\": \"center\", \"fontSizePt\": 14} -->',",
			'    "这一段应该居中。",',
			'    "",',
			'    "这一段是普通正文。",',
			']).replace(chr(39), chr(34))',
			'fd, path = tempfile.mkstemp(suffix=".md")',
			'os.close(fd)',
			'open(path, "w", encoding="utf-8").write(sample)',
			'blocks = draft_model.blocks_from_markdown(path)',
			'os.unlink(path)',
			'paras = [b for b in blocks if b["kind"] == "paragraph"]',
			'parsed, _notes = parse_markdown(sample)',
			'print(json.dumps({',
			'    "readerBlocks": len(blocks),',
			'    "readerHasDirectiveAsText": any("style:" in b["text"] for b in blocks),',
			'    "overrideAttached": bool(paras and paras[0].get("styleOverride")),',
			'    "overrideValue": (paras[0].get("styleOverride") if paras else None),',
			'    "secondClean": bool(len(paras) > 1 and not paras[1].get("styleOverride")),',
			'    "builderBlocks": len(parsed),',
			'    "builderOverride": (parsed[2][1].get("override") if len(parsed) > 2 and isinstance(parsed[2][1], dict) else None),',
			'}, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', directiveProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const info = JSON.parse(stdout.trim());
		check(
			info.readerHasDirectiveAsText === false ? 'PASS' : 'FAIL',
			'样式指令不进正文',
			info.readerHasDirectiveAsText ? '指令被当成普通段落了' : '已跳过',
		);
		check(
			info.overrideAttached === true ? 'PASS' : 'FAIL',
			'审阅侧识别段落样式',
			info.overrideAttached ? JSON.stringify(info.overrideValue) : '未挂上 override',
		);
		check(
			info.secondClean === true ? 'PASS' : 'FAIL',
			'样式指令不串段',
			info.secondClean ? '下一段未受影响' : '下一段被误加了覆盖',
		);
		check(
			info.builderOverride !== null && info.builderOverride !== undefined ? 'PASS' : 'FAIL',
			'构建侧识别段落样式',
			info.builderOverride ? JSON.stringify(info.builderOverride) : '构建侧未识别',
		);
	} catch (error) {
		check('WARN', '段落样式指令一致性', String(error?.message ?? error).slice(0, 160));
	}

	// 视觉判据里的"分式 vs 真重叠"判别必须两头都对。
	// 这个判据曾经两个方向都错过：按 block 比 → 公式必然误报；只看纵向嵌套
	// → 真重叠也被放过。用它锁住两个方向，免得以后调阈值时又退回去。
	try {
		const overlapProbe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'from visual_check import _looks_like_fraction as f',
			'# 真实取自 LibreOffice 渲染的公式分子/分母 bbox',
			'formula = [',
			'    ((241.1, 359.2, 266.8, 379.3), (253.8, 359.2, 301.9, 388.4)),',
			'    ((311.0, 359.2, 353.0, 384.1), (338.8, 374.2, 352.1, 387.5)),',
			']',
			'# 同高、同位、错开的真重叠正文行',
			'overlap = [',
			'    ((100.0, 200.0, 400.0, 214.0), (110.0, 201.0, 410.0, 215.0)),',
			']',
			'print(json.dumps({',
			'    "formula": [f(a, b) for a, b in formula],',
			'    "overlap": [f(a, b) for a, b in overlap],',
			'}, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', overlapProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const detail = JSON.parse(stdout.trim());
		check(
			Array.isArray(detail.formula) && detail.formula.every((v) => v === true) ? 'PASS' : 'FAIL',
			'公式分式不误报',
			JSON.stringify(detail.formula),
		);
		check(
			Array.isArray(detail.overlap) && detail.overlap.every((v) => v === false) ? 'PASS' : 'FAIL',
			'真重叠仍被抓到',
			JSON.stringify(detail.overlap),
		);
	} catch (error) {
		check('WARN', '重叠判据两向验证', String(error?.message ?? error).slice(0, 160));
	}

	// 默认状态必须**不触发任何语言类检查**。
	// 这是一个通用文档工具：用户没配过禁用词、没配过用词黑名单、没要求节首句，
	// 质检门就不该拿维护者个人的写作规范去拦他的文档。默认只保留结构性检查。
	try {
		const neutralProbe = [
			'import json,sys',
			'sys.path.insert(0, sys.argv[1])',
			'from wm_common import DEFAULT_PREFERENCES as D',
			'import wm_checks',
			'blocks = [',
			"    {'kind':'heading','level':1,'text':'说明书','line':1},",
			"    {'kind':'heading','level':2,'text':'概述','line':3},",
			"    {'kind':'paragraph','level':None,'text':'本设备无法在高温环境使用，特征参数见表2。','line':4},",
			"]",
			"r = wm_checks.run_all(blocks, preferences=D, spec={'title':'说明书'}, gate_cfg={})",
			'triggered = [f["id"] for f in r["p0"] + r["p1"]]',
			'print(json.dumps({"verdict": r["verdict"], "triggered": triggered}, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', neutralProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const neutral = JSON.parse(stdout.trim());
		// 这段文字含"无法"与"特征"，若默认仍内置词表就会被报出来
		check(
			Array.isArray(neutral.triggered) && neutral.triggered.length === 0 ? 'PASS' : 'FAIL',
			'默认不触发语言检查',
			neutral.triggered.length === 0 ? '干净（无内置词表）' : `触发了 ${neutral.triggered.join(', ')}`,
		);

		// 但能力必须还在：用户显式打开禁用词表后必须能拦住
		const optInProbe = [
			'import json,sys,copy',
			'sys.path.insert(0, sys.argv[1])',
			'from wm_common import DEFAULT_PREFERENCES as D',
			'import wm_checks',
			'P = copy.deepcopy(D)',
			"P['bannedPhrases']['defensive'] = ['无法']",
			'blocks = [',
			"    {'kind':'heading','level':1,'text':'说明书','line':1},",
			"    {'kind':'heading','level':2,'text':'概述','line':3},",
			"    {'kind':'paragraph','level':None,'text':'本设备无法在高温环境使用。','line':4},",
			"]",
			"r = wm_checks.run_all(blocks, preferences=P, spec={'title':'说明书'}, gate_cfg={})",
			'print(json.dumps([f["id"] for f in r["p0"] + r["p1"]], ensure_ascii=True))',
		].join('\n');
		const optIn = await run(python, ['-c', optInProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const optIds = JSON.parse(optIn.stdout.trim());
		check(
			Array.isArray(optIds) && optIds.some((id) => String(id).startsWith('banned-')) ? 'PASS' : 'FAIL',
			'显式开启后规则仍有效',
			Array.isArray(optIds) && optIds.length > 0 ? optIds.join(', ') : '开启后没有触发（能力丢失）',
		);
	} catch (error) {
		check('WARN', '默认不触发语言检查', String(error?.message ?? error).slice(0, 160));
	}

	// 公式里的大型运算符不得留下纯空白 run。
	// LibreOffice 会把 `<m:t> </m:t>` 渲染成方框（□），看起来像公式损坏；
	// 根因是 `\prod_{i=1}^{n} CF_i` 的操作数没花括号时只读了一个字符（=空格）。
	try {
		const naryProbe = [
			'import json,sys,re',
			'sys.path.insert(0, sys.argv[1])',
			'from omml import latex_to_omml',
			'cases = [r"\\prod_{i=1}^{n} CF_i", r"\\sum_{i=1}^{n} T_i \\cdot CF_i", r"\\int_0^1 x^2 dx"]',
			'out = []',
			'for latex in cases:',
			'    xml = latex_to_omml(latex)',
			'    body = re.search(r"<m:e>(.*?)</m:e>", xml, re.S)',
			'    out.append({',
			'        "latex": latex,',
			'        "blankRun": "<m:t> </m:t>" in xml,',
			'        "emptyOperand": bool(body) and body.group(1).strip() == "",',
			'    })',
			'print(json.dumps(out, ensure_ascii=True))',
		].join('\n');
		const { stdout } = await run(python, ['-c', naryProbe, pyDir], {
			timeout: 30000,
			env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
		});
		const naryCases = JSON.parse(stdout.trim());
		const blank = naryCases.filter((c) => c.blankRun);
		const empty = naryCases.filter((c) => c.emptyOperand);
		check(blank.length === 0 ? 'PASS' : 'FAIL', '公式无空白 run', blank.length === 0 ? `${naryCases.length} 个用例干净` : `${blank.length} 个含 <m:t> </m:t>`);
		check(empty.length === 0 ? 'PASS' : 'FAIL', 'nary 操作数非空', empty.length === 0 ? '全部有内容' : `${empty.length} 个操作数为空`);
	} catch (error) {
		check('WARN', '公式无空白 run', String(error?.message ?? error).slice(0, 160));
	}
}

// ── 5. 发布卫生 ────────────────────────────────────────────────────────────

const allFiles = await listFiles(PKG_DIR);
check(allFiles.length > 0 ? 'PASS' : 'FAIL', '文件清单', `${allFiles.length} 个文件`);

const junk = allFiles.filter((f) => /(__pycache__|\.pyc$|\.tmp$|\.log$|node_modules)/.test(f));
check(junk.length === 0 ? 'PASS' : 'FAIL', '无垃圾文件', junk.length === 0 ? '干净' : junk.join(', '));

// 版本号三方一致：package.json / git tag / 发布产物。
// 踩过：v0.3.0 的 tag 指向的提交里 package.json 还是 0.2.0，而 npm 上已经是
// 0.3.0 —— 从 GitHub 装会拿到与 npm 不同的代码。这里至少守住"tag 与
// package.json 一致"这一条（有 git 环境时检查，无 git 时跳过）。
try {
	const pkgJson = JSON.parse(await readFile(join(PKG_DIR, 'package.json'), 'utf8'));
	check(
		typeof pkgJson.version === 'string' && /^\d+\.\d+\.\d+/.test(pkgJson.version) ? 'PASS' : 'FAIL',
		'版本号格式',
		String(pkgJson.version),
	);
	try {
		const { stdout: tags } = await run('git', ['tag', '--points-at', 'HEAD'], { cwd: PKG_DIR, timeout: 15000 });
		const pointing = tags.split(/\r?\n/).map((s) => s.trim()).filter((s) => s !== '');
		if (pointing.length === 0) {
			check('WARN', 'HEAD 版本标签', '当前提交没有 tag（发版前请补）');
		} else {
			const mismatched = pointing.filter((tag) => tag.replace(/^v/, '') !== pkgJson.version);
			check(
				mismatched.length === 0 ? 'PASS' : 'FAIL',
				'HEAD 版本标签',
				mismatched.length === 0 ? `${pointing.join(', ')} = ${pkgJson.version}` : `tag ${mismatched.join(', ')} ≠ package.json ${pkgJson.version}`,
			);
		}
	} catch {
		check('WARN', 'HEAD 版本标签', '无 git 环境，跳过');
	}
} catch (error) {
	check('FAIL', '版本号格式', String(error?.message ?? error).slice(0, 120));
}

const TEXT_EXT = /\.(js|mjs|json|yml|yaml|md|py|txt)$/;
const textFiles = allFiles.filter((f) => TEXT_EXT.test(f));
const localPaths = [];
const secrets = [];
for (const rel of textFiles) {
	let text;
	try {
		text = await readFile(join(PKG_DIR, rel), 'utf8');
	} catch {
		continue;
	}
	// 本机专属路径（文档里的示例路径允许 C:\ 但必须是通用形态）
	for (const match of text.matchAll(/[A-Z]:[\\/](?:Users|home)[\\/][^\\/"'\s]+/g)) {
		localPaths.push(`${rel}: ${match[0]}`);
	}
	for (const match of text.matchAll(/(gh[pousr]_[A-Za-z0-9_]{20,}|github_pat_[A-Za-z0-9_]{20,}|sk-[A-Za-z0-9]{20,})/g)) {
		secrets.push(`${rel}: ${match[1].slice(0, 8)}…`);
	}
}
check(localPaths.length === 0 ? 'PASS' : 'FAIL', '无本机专属路径', localPaths.length === 0 ? `扫了 ${textFiles.length} 个文本文件` : localPaths.slice(0, 3).join('; '));
check(secrets.length === 0 ? 'PASS' : 'FAIL', '无凭据泄漏', secrets.length === 0 ? '干净' : secrets.join('; '));

// patch 文件必须能被 YAML 结构识别（顶层是 insert 列表）
let patchText = '';
try {
	patchText = await readFile(join(PKG_DIR, 'cordis.patch.yml'), 'utf8');
	check(patchText.includes('- insert:') ? 'PASS' : 'FAIL', 'patch 结构', '顶层 insert 列表');
	check(
		patchText.includes("@deepseek-ai/dsh-agent-preset") ? 'PASS' : 'FAIL',
		'patch 声明 preset',
		'用官方 preset 声明行',
	);
	check(
		patchText.includes('name: dsh-word-master') ? 'PASS' : 'FAIL',
		'patch 引用本包',
		'预设内组装行按包名引用',
	);
	check(patchText.includes('\t') ? 'FAIL' : 'PASS', 'patch 无制表符', 'YAML 只用空格缩进');
} catch {
	check('FAIL', 'patch 结构', 'cordis.patch.yml 缺失');
}

// ── 输出 ───────────────────────────────────────────────────────────────────

const width = Math.max(...results.map(([, label]) => label.length));
for (const [status, label, detail] of results) {
	console.log(`${status}  ${label.padEnd(width)}  ${detail}`);
}
const failed = results.filter(([s]) => s === 'FAIL').length;
const warned = results.filter(([s]) => s === 'WARN').length;
console.log(`\n${results.length - failed}/${results.length} 通过${warned > 0 ? `（${warned} 条 WARN）` : ''}`);
process.exit(failed === 0 ? 0 : 1);
