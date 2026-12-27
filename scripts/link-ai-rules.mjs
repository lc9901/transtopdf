#!/usr/bin/env node
/**
 * 把 .ai/ 下的规则同步到各 AI IDE / AI 工具的规则路径。
 *
 * 设计原则（只维护一份 .ai）：
 * 1. 默认用符号链接，让每个工具直接读取 .ai 里的同一份内容，改一处全生效；
 * 2. 链接失败不静默降级，而是收集失败项、给出解决方案并非 0 退出，
 *    否则各工具会持有内容不一致的副本，规则就形同虚设；
 * 3. 目标位置若是本脚本没生成过的普通文件，一律不覆盖不删除，只提示人工处理，
 *    避免把用户或 IDE 手工写的内容冲掉（frontmatter 类目标可用 --force 覆盖）；
 * 4. 提供 --copy 给无符号链接权限的机器兜底，并在生成物里写死来源标记，
 *    配合 --check 可以检测副本是否已漂移，避免"改了 .ai 却忘了同步"。
 *
 * 用法：
 *   node scripts/link-ai-rules.mjs                    # 默认工具集，符号链接
 *   node scripts/link-ai-rules.mjs --tools=agents,claude
 *   node scripts/link-ai-rules.mjs --copy             # 无链接权限时改为生成副本
 *   node scripts/link-ai-rules.mjs --check            # 只检查是否同步，不写文件
 *   node scripts/link-ai-rules.mjs --force            # 允许覆盖已存在的普通文件
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(SCRIPT_DIR, '..');
const SOURCE_REL = '.ai/rules.md';
const SOURCE_ABS = path.join(ROOT, SOURCE_REL);
const MODULES_DIR = path.join(ROOT, '.ai/modules');

/** 生成物标记：--check 依靠它判断"这个文件是我生成的吗" */
const GEN_MARK = '<!-- 本文件由 scripts/link-ai-rules.mjs 从 .ai/rules.md 生成，请勿直接编辑 -->';

/**
 * 走纯符号链接的工具。这些工具直接读全文，不需要 frontmatter。
 */
const LINK_TARGETS = {
  agents: 'AGENTS.md',
  claude: 'CLAUDE.md',
  trae: '.trae/rules/project_rules.md',
  'trae-cn': '.trae/rules/project_rules_cn.md',
  workbuddy: '.workbuddy/rules/project.md',
  zcode: '.zcode/rules/project.md',
  windsurf: '.windsurf/rules/project.md',
  copilot: '.github/copilot-instructions.md',
  cline: '.clinerules',
};

/**
 * 需要 YAML frontmatter 才能"始终生效"的工具。生成完整文件而非链接。
 */
const FRONTMATTER_TARGETS = {
  codebuddy: '.codebuddy/rules/project/RULE.mdc',
  qoder: '.qoder/rules/project.md',
  cursor: '.cursor/rules/project.mdc',
};

/** 子规则可分发到的工具（{0} 由模块名替换） */
const MODULE_TARGETS = {
  qoder: '.qoder/rules/mod-{0}.md',
  codebuddy: '.codebuddy/rules/mod-{0}/RULE.mdc',
  cursor: '.cursor/rules/mod-{0}.mdc',
  workbuddy: '.workbuddy/rules/mod-{0}.md',
};

/**
 * 默认工具集刻意收窄：只覆盖当前实际使用的工具。
 * 多生成一份就多一处待同步目标，没有收益。
 */
const DEFAULT_TOOLS = ['agents', 'claude', 'workbuddy', 'codebuddy'];

const FRONTMATTER = `---
trigger: always_on
description: C# OOXML 到 PDF 转换库的开发规范、Git 提交范围限制、进度沉淀与字体裁剪红线
alwaysApply: true
enabled: true
---

`;

// ---------------------------------------------------------------- 参数解析

function parseArgs(argv) {
  const opts = { tools: null, copy: false, check: false, force: false };
  for (const arg of argv) {
    if (arg === '--copy') opts.copy = true;
    else if (arg === '--check') opts.check = true;
    else if (arg === '--force') opts.force = true;
    else if (arg === '--help' || arg === '-h') opts.help = true;
    else if (arg.startsWith('--tools=')) {
      opts.tools = arg.slice('--tools='.length).split(',').map((s) => s.trim()).filter(Boolean);
    } else {
      console.error(`未知参数：${arg}`);
      process.exit(64);
    }
  }
  return opts;
}

const opts = parseArgs(process.argv.slice(2));

if (opts.help) {
  console.log(fs.readFileSync(fileURLToPath(import.meta.url), 'utf8').split('*/')[0]);
  process.exit(0);
}

if (!fs.existsSync(SOURCE_ABS)) {
  console.error(`找不到规则源：${SOURCE_ABS}`);
  process.exit(1);
}

const tools = opts.tools ?? DEFAULT_TOOLS;
const sourceContent = fs.readFileSync(SOURCE_ABS, 'utf8');

const result = { ok: [], skip: [], fail: [], drift: [] };

// ---------------------------------------------------------------- 工具函数

/** 统一换行与首尾空白，避免 CRLF / 末尾换行造成假漂移 */
function normBody(text) {
  return text.replace(/\r\n/g, '\n').trim();
}

function stripMark(text) {
  return text.replace(GEN_MARK, '');
}

/** 取规则正文：去掉生成标记、frontmatter 与首尾空白，只留可比较的部分 */
function bodyOf(targetAbs) {
  // 先去前导空白，否则 frontmatter 正则匹配不到行首的 ---
  const raw = stripMark(fs.readFileSync(targetAbs, 'utf8')).replace(/^\s+/, '');
  return normBody(raw.replace(/^---[\s\S]*?\n---/, ''));
}

/** 目标若是指向本源的符号链接，返回 true；否则返回 false（普通文件或指向别处） */
function isLinkToSource(targetAbs) {
  try {
    const st = fs.lstatSync(targetAbs);
    if (!st.isSymbolicLink()) return false;
    const link = fs.readlinkSync(targetAbs);
    return path.resolve(path.dirname(targetAbs), link) === SOURCE_ABS;
  } catch {
    return false;
  }
}

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

function reportDrift(label, reason) {
  result.drift.push({ label, reason });
}

// ---------------------------------------------------------------- 同步单文件

function syncLink(relTarget, label) {
  const targetAbs = path.join(ROOT, relTarget);

  if (isLinkToSource(targetAbs)) {
    result.ok.push(`${label}（已就绪）`);
    return;
  }

  if (fs.existsSync(targetAbs)) {
    const st = fs.lstatSync(targetAbs);
    if (!st.isSymbolicLink()) {
      // 普通文件：只有带本脚本生成标记的副本才允许覆盖，
      // 其余可能是用户或 IDE 手工维护的，绝不擅自删除
      if (!fs.readFileSync(targetAbs, 'utf8').includes(GEN_MARK)) {
        result.skip.push(`${label}（已存在普通文件）`);
        return;
      }
      if (opts.check) {
        if (bodyOf(targetAbs) !== normBody(sourceContent)) reportDrift(label, '副本内容已漂移');
        else result.ok.push(`${label}（副本已就绪）`);
        return;
      }
      fs.unlinkSync(targetAbs);
    } else {
      // 指向别处的链接，可安全重建
      if (opts.check) {
        reportDrift(label, '链接指向了错误的源');
        return;
      }
      fs.unlinkSync(targetAbs);
    }
  }

  if (opts.check) {
    reportDrift(label, '未建立');
    return;
  }

  ensureDir(path.dirname(targetAbs));

  if (opts.copy) {
    fs.writeFileSync(targetAbs, `${GEN_MARK}\n\n${sourceContent}`, 'utf8');
    result.ok.push(`${label}（副本）`);
    return;
  }

  const relTargetFromLink = path.relative(path.dirname(targetAbs), SOURCE_ABS);
  try {
    fs.symlinkSync(relTargetFromLink, targetAbs, 'file');
    result.ok.push(`${label}（符号链接）`);
  } catch (err) {
    result.fail.push({ label, reason: err.message });
  }
}

function syncFrontmatter(relTarget, label) {
  const targetAbs = path.join(ROOT, relTarget);
  const content = `${FRONTMATTER}${sourceContent}`;

  const exists = fs.existsSync(targetAbs);
  if (exists) {
    const isLink = fs.lstatSync(targetAbs).isSymbolicLink();
    const ours = !isLink && fs.readFileSync(targetAbs, 'utf8').includes(GEN_MARK);

    if (opts.check) {
      // 只比正文：frontmatter 允许工具自行调整（如改 description、加 globs），
      // 正文不一致才是真的漏同步
      if (isLink || bodyOf(targetAbs) !== normBody(sourceContent)) {
        reportDrift(label, '正文与 .ai/rules.md 不一致');
      } else {
        result.ok.push(`${label}（已就绪）`);
      }
      return;
    }

    if (!ours && !isLink && !opts.force) {
      // 非本脚本生成的普通文件，覆盖会丢内容，跳过并提示
      result.skip.push(`${label}（非本脚本生成，需 --force 才覆盖）`);
      return;
    }
    if (isLink) fs.unlinkSync(targetAbs);
  }

  if (opts.check) {
    reportDrift(label, '文件不存在');
    return;
  }

  ensureDir(path.dirname(targetAbs));
  fs.writeFileSync(targetAbs, `${GEN_MARK}\n${content}`, 'utf8');
  result.ok.push(`${label}（生成）`);
}

function syncModule(relTarget, label, moduleFile) {
  const targetAbs = path.join(ROOT, relTarget);

  const isLinkTo = (abs, src) => {
    try {
      const st = fs.lstatSync(abs);
      if (!st.isSymbolicLink()) return false;
      return path.resolve(path.dirname(abs), fs.readlinkSync(abs)) === src;
    } catch {
      return false;
    }
  };

  if (isLinkTo(targetAbs, moduleFile)) {
    result.ok.push(`${label}（已就绪）`);
    return;
  }

  if (fs.existsSync(targetAbs)) {
    const st = fs.lstatSync(targetAbs);
    if (!st.isSymbolicLink()) {
      result.skip.push(`${label}（已存在普通文件）`);
      return;
    }
    if (!opts.check) fs.unlinkSync(targetAbs);
  }

  if (opts.check) {
    reportDrift(label, '未建立链接');
    return;
  }

  ensureDir(path.dirname(targetAbs));
  if (opts.copy) {
    const body = fs.readFileSync(moduleFile, 'utf8');
    fs.writeFileSync(targetAbs, `${GEN_MARK}\n\n${body}`, 'utf8');
    result.ok.push(`${label}（副本）`);
    return;
  }
  try {
    fs.symlinkSync(path.relative(path.dirname(targetAbs), moduleFile), targetAbs, 'file');
    result.ok.push(`${label}（符号链接）`);
  } catch (err) {
    result.fail.push({ label, reason: err.message });
  }
}

// ---------------------------------------------------------------- 主流程

for (const key of tools) {
  if (FRONTMATTER_TARGETS[key]) {
    const rel = FRONTMATTER_TARGETS[key];
    syncFrontmatter(rel, `(${key}) ${rel}`);
  } else if (LINK_TARGETS[key]) {
    const rel = LINK_TARGETS[key];
    syncLink(rel, `(${key}) ${rel}`);
  } else {
    console.warn(`未知工具键：${key}（可用：${[...Object.keys(LINK_TARGETS), ...Object.keys(FRONTMATTER_TARGETS)].join(', ')}）`);
  }
}

// 子规则
if (fs.existsSync(MODULES_DIR)) {
  const modules = fs.readdirSync(MODULES_DIR).filter((f) => f.endsWith('.md'));
  for (const file of modules) {
    const moduleFile = path.join(MODULES_DIR, file);
    const base = file.replace(/\.md$/, '');
    for (const [key, tpl] of Object.entries(MODULE_TARGETS)) {
      if (!tools.includes(key)) continue;
      const rel = tpl.replace('{0}', base);
      syncModule(rel, `(${key}) ${rel}`, moduleFile);
    }
  }
}

// ---------------------------------------------------------------- 输出

const tag = opts.check ? '[检查]' : '[同步]';

for (const item of result.ok) console.log(`  OK    ${item}`);
for (const item of result.skip) {
  console.log(`  SKIP  ${item}`);
  console.log('        该文件不是本脚本生成的，未做任何改动。确认无需保留后手动备份删除，再重新执行。');
}
for (const d of result.drift) console.log(`  DRIFT ${d.label} —— ${d.reason}`);
for (const f of result.fail) {
  console.log(`  FAIL  ${f.label}`);
  console.log(`        原因：${f.reason}`);
}

console.log('');

if (result.fail.length > 0) {
  console.log('符号链接创建失败。解决方案（任选其一，然后重新执行本脚本）：');
  console.log('  1. 开启 Windows 开发者模式：设置 → 系统 → 开发者选项 → 开发人员模式');
  console.log('  2. 以管理员身份运行终端后执行');
  console.log('  3. 本地组策略授予当前账号「创建符号链接」权限');
  console.log('  4. 实在无法开权限时，加 --copy 改为生成副本（配合 --check 可检测漂移）');
  process.exit(1);
}

if (opts.check) {
  if (result.drift.length > 0) {
    console.log(`${result.drift.length} 个目标与 .ai 不同步，请运行 node scripts/link-ai-rules.mjs 修复。`);
    process.exit(2);
  }
  console.log('全部目标与 .ai 一致。');
} else {
  console.log(`规则源：${SOURCE_REL}　已同步 ${result.ok.length} 个目标。`);
  console.log('只需维护 .ai/ 一处；改完重跑本脚本即可。');
}
