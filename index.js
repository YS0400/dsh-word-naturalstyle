/**
 * dsh-word-naturalstyle — Host-only DSH plugin.
 *
 * It contributes three things:
 *   1. A standing generation rule for every .docx task.
 *   2. The `word_style_guard` tool (audit / safe fix / checklist).
 *   3. A delivery gate on `present`: high-confidence .docx template defects block delivery until fixed.
 */
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import process from 'node:process';
import { fileURLToPath } from 'node:url';

export const name = 'dsh-word-naturalstyle';
export const inject = ['tools', 'systemPrompt', 'workingDirectory'];

const ENGINE = fileURLToPath(new URL('./lib/word_style_guard.py', import.meta.url));
const TOOL_NAME = 'word_style_guard';
const PROMPT_SECTION = 'plugin:dsh-word-naturalstyle';

const WORD_RULES = [
  '## Word 文档自然排版约束（word_style_guard）',
  '只要任务会创建、改写或交付 .docx，就按以下约束生成，不要等最后才检查：',
  '1. 元数据：首次创建文档时不要保留 python-docx 或参考模板的作者、备注、2013-12-24 07:15 的默认时间、旧累计编辑时长或“总编辑时间 00:00”。作者/最后修改者统一用当前机器的真实登录用户名；创建/修改时间用当前机器时间；总编辑时间按内容估算成与篇幅相称的正常时长。统一交给 word_style_guard(action="fix") 处理，不要手填其他身份，禁止伪造审阅人、修订时间或假审阅历史。',
  '2. 空格与缩进：正文不用全角 U+3000 空格；缩进用段落样式的首行缩进（中文通常 2 字符），对齐用制表位/表格/悬挂缩进，不用连续半角或全角空格填空。标点、数字、英文的全半角规则全文一致。',
  '3. 修订与批注：只对真正需要确认的具体词句做最小范围修订/批注；不要只改几个字却整段删除再重插，不要让大量修订或批注挤在同一分钟/同一秒。用户没要求修订就交干净稿；不要把时间戳改得像人工审阅。',
  '4. 标题与层级：Heading 1–3 只用于真实章节层级，不要给每个小项套标题样式或密集 add_heading。并列细项用列表或普通段落，层级从属清楚。',
  '5. 编号与字体：列表/条款用 Word 自动编号和样式，不要手打“1.1 / 一、/ •”再靠空格缩进。中文必须在段落/字符样式的 rFonts 中显式设置 w:eastAsia（并同时设 ascii/hAnsi），不要只设 font.name 让中文回退、英数字另走一套字体。',
  '6. 版式：段间距用段前/段后和行距，不靠连续空段落；分页用分页符或样式。表格按内容分配列宽，避免所有列等宽和满屏黑色网格线，按文档类型使用克制边框（如三线表）。',
  '7. 交付：每次创建、修改后或交付 .docx 前都要调用 word_style_guard。先 action="audit"；有可自动修复项就 action="fix" 生成修复副本，再复检 returned copy；提醒项要么改生成代码/源文稿，要么在最终回复中如实说明未改。默认交付 fix 返回的新副本。工具不能自动修的（标题过密、手打编号、空段落、等宽/黑框表格、修订时间聚集、整段重写）必须回到源文档重做，不要用伪造元数据“洗掉”它们。',
].join('\n');

const GUIDE_TEXT = [
  'Word 自然排版检查清单（按“先改源稿、再自动修复、最后人工复核”使用）',
  '',
  '生成时就照做：',
  '1. 元数据：首次创建文档时，作者/最后修改者用当前机器的真实登录用户名（不是模型编的名字）；created/modified 用当前机器时间，不要照抄参考模板的旧值；总编辑时间不能是 00:00，fix 会按正文约 120 个文字单元/分钟 + 版式开销估算正常时长（最少 3、最多 240 分钟；新稿继承的旧累计时长会按内容估算覆盖，既有且元数据自洽的文档保留已有非零值）。不要手填其他作者，也不要伪造审阅人、修订时间或假审阅历史。',
  '2. 空格：不用全角 U+3000 空格。中文首行缩进 2 字符用段落 firstLineChars/first_line_indent；对齐用制表位或表格；不要连续空格填空。',
  '3. 修订/批注：只改真正变化的词句，最小范围修订；不要整段删除再重插。不要批量生成大量挤在同一分钟/同一秒的修订或批注；不要求修订时交干净稿。',
  '4. 标题：Heading 只给真实章节；普通小项用列表/正文，不要给每个小项 add_heading。避免四级以下过密标题。',
  '5. 编号与字体：用 Word 自动编号/列表样式，不手打编号加空格缩进。中文要在样式 rFonts 同时设 ascii/hAnsi/eastAsia（例如宋体），英文和数字用同一套明确方案，不能只设 font.name。',
  '6. 版式：用段前/段后、行距、分页符，不堆空回车。表格按内容设列宽，避免全部等宽、默认 Table Grid 粗黑全网格；优先三线表或更轻的边框。',
  '',
  '工具 word_style_guard 用法：',
  '- audit：只读检查，返回错误（高置信、可自动修）、提醒（启发式、人工处理）和证据。',
  '- fix：只处理三类高置信问题：元数据残留（python-docx 模板指纹，以及新稿继承的参考模板旧作者/旧时间/旧累计时长）；含中文 run 缺少显式 w:eastAsia；全角 U+3000。默认写同目录 <原名>_natural.docx，不改原稿；再对副本 audit。',
  '- fix 的元数据修复：creator/lastModifiedBy 总是写当前机器用户名；新稿的 created/modified 写当前机器时间（以 UTC 存入 OOXML，Word 按本地时区显示），模板默认或缺失的时间也写当前时间；新稿继承的旧 TotalTime 按内容估算覆盖，既有且元数据自洽的文档保留合理的非零值，0/缺失仍会估算。它会清除模板占位备注和旧打印时间，绝不编造其他姓名或审阅历史。',
  '- fix 不会改正文、标题、表格、编号或修订/批注记录，也不会改修订/批注的日期时间戳。剩余提醒必须回源稿或人工判断；修订聚集、整段重写应重做真实内容，而不是把时间戳改分散。',
].join('\n');

const GUIDE_RESULT = {
  ok: true,
  action: 'guide',
  file: '',
  output: '',
  verdict: 'clean',
  errors: 0,
  warnings: 0,
  fixed: 0,
  message: GUIDE_TEXT,
};

const PARAMETERS = {
  type: 'object',
  additionalProperties: false,
  properties: {
    action: {
      type: 'string',
      enum: ['audit', 'fix', 'guide'],
      description: 'audit: read-only natural-style check of a .docx. fix: safely write a repaired copy and re-audit it. guide: return the compact Word generation checklist.',
    },
    path: {
      type: 'string',
      description: 'Required for audit and fix. Path to an existing unencrypted .docx; relative paths resolve from the session working directory.',
    },
    output: {
      type: 'string',
      description: 'fix only. Optional destination .docx path. Default: a sibling named <original-stem>_natural.docx. The original is not overwritten unless in_place is true.',
    },
    in_place: {
      type: 'boolean',
      description: 'fix only. Replace the original atomically instead of creating a copy. Use only when the user explicitly wants the original rewritten; never combine with output.',
    },
  },
  required: ['action'],
};

const OUTPUT_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    ok: { type: 'boolean' },
    action: { type: 'string' },
    file: { type: 'string' },
    output: { type: 'string' },
    verdict: { type: 'string' },
    errors: { type: 'integer' },
    warnings: { type: 'integer' },
    fixed: { type: 'integer' },
    message: { type: 'string' },
  },
  required: ['ok', 'action', 'file', 'output', 'verdict', 'errors', 'warnings', 'fixed', 'message'],
};

let cachedPython;

function pythonCandidates(config) {
  const list = [];
  const explicit = typeof config.pythonPath === 'string' ? config.pythonPath.trim() : '';
  if (explicit) list.push(explicit);
  if (process.env.DSH_PYTHON) list.push(process.env.DSH_PYTHON);
  const exe = process.platform === 'win32' ? 'python.exe' : path.join('bin', 'python3');
  const appendRuntime = (root) => {
    if (root) list.push(path.join(root, 'dependencies', 'python', exe));
  };
  appendRuntime(process.env.DSH_PRIMARY_RUNTIME);
  const home = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  list.push(path.join(home, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', exe));
  if (process.platform === 'win32') list.push('python.exe', 'python');
  else list.push('python3', 'python');
  return [...new Set(list.filter(Boolean))];
}

function isRunnable(candidate) {
  try {
    const probe = spawnSync(candidate, ['--version'], {
      encoding: 'utf8',
      timeout: 5000,
      windowsHide: true,
    });
    return !probe.error && probe.status === 0;
  } catch {
    return false;
  }
}

function resolvePython(config) {
  const explicit = typeof config.pythonPath === 'string' ? config.pythonPath.trim() : '';
  if (explicit) {
    if (!isRunnable(explicit)) {
      throw new Error(`word_style_guard 配置的 pythonPath 不可运行：${explicit}`);
    }
    return explicit;
  }
  if (cachedPython) return cachedPython;
  for (const candidate of pythonCandidates(config)) {
    if (isRunnable(candidate)) {
      cachedPython = candidate;
      return candidate;
    }
  }
  throw new Error('word_style_guard 找不到可用的 Python 解释器。请确认 DSH 的主运行时存在，或在插件配置中设置 pythonPath。');
}

function runEngine(args, config = {}, signal) {
  const python = resolvePython(config);
  const env = {
    ...process.env,
    PYTHONUTF8: '1',
    PYTHONIOENCODING: 'utf-8',
  };
  const completed = spawnSync(python, ['-X', 'utf8', ENGINE, ...args], {
    encoding: 'utf8',
    timeout: 45000,
    maxBuffer: 16 * 1024 * 1024,
    windowsHide: true,
    env,
    ...(signal ? { signal } : {}),
  });
  if (completed.error) {
    if (completed.error.name === 'AbortError') throw new Error('word_style_guard 已取消。');
    if (completed.error.code === 'ETIMEDOUT') throw new Error('word_style_guard 检查超时（45 秒）。');
    throw new Error(`word_style_guard 启动失败：${completed.error.message}`);
  }
  const stdout = (completed.stdout || '').trim();
  let payload;
  try {
    payload = JSON.parse(stdout);
  } catch {
    const stderr = (completed.stderr || '').trim();
    throw new Error(`word_style_guard 引擎返回了无法解析的输出（exit ${completed.status}）。${stderr ? ` ${stderr.slice(0, 500)}` : ''}`);
  }
  if (payload && payload.engine_error) {
    throw new Error(`[${payload.engine_error.code}] ${payload.engine_error.message}`);
  }
  if (completed.status !== 0) {
    throw new Error(`word_style_guard 失败（exit ${completed.status}）：${(completed.stderr || stdout || '').slice(0, 500)}`);
  }
  return payload;
}

function expandHome(value) {
  if (value === '~') return os.homedir();
  if (value.startsWith('~/') || value.startsWith('~\\')) return path.join(os.homedir(), value.slice(2));
  return value;
}

function resolveLocalPath(value, cwd) {
  const expanded = expandHome(value.trim());
  return path.isAbsolute(expanded) ? path.resolve(expanded) : path.resolve(cwd, expanded);
}

function sessionCwd(ctx, exec) {
  try {
    const session = exec.agent && exec.agent.session;
    if (session) return ctx.workingDirectory.get(session);
  } catch {
    // Fall through to the deployment default below.
  }
  return ctx.workingDirectory.defaultDirectory || process.cwd();
}

function toResult(report) {
  return {
    ok: true,
    action: report.action,
    file: report.file || '',
    output: report.output || '',
    verdict: report.verdict || 'clean',
    errors: Number.isInteger(report.errors) ? report.errors : 0,
    warnings: Number.isInteger(report.warnings) ? report.warnings : 0,
    fixed: Number.isInteger(report.fixed) ? report.fixed : 0,
    message: report.message || '',
  };
}

function assertString(value, field, { required = false } = {}) {
  if (value === undefined) {
    if (required) throw new Error(`word_style_guard: ${field} is required for this action`);
    return undefined;
  }
  if (typeof value !== 'string' || value.trim().length === 0) {
    throw new Error(`word_style_guard: ${field} must be a non-empty string`);
  }
  return value.trim();
}

function createTool(ctx, config) {
  return {
    name: TOOL_NAME,
    host: 'independent',
    timeoutMs: 50000,
    description:
      'Constrain Word .docx output to natural, non-template formatting. Use audit before delivering any created or edited .docx; use fix to safely clean template metadata (author/last-modified-by become the real machine login name; on fresh output, inherited or python-docx template timestamps become current machine time and an inherited or zero/missing TotalTime gets a content-based normal-duration estimate, while a consistent existing document keeps its history), add explicit eastAsia fonts for Chinese runs, and replace U+3000 full-width spaces. fix writes a repaired copy and re-audits it; it never invents reviewer names or revision history and does not rewrite headings, tables, numbering, tracked changes or comments. action=guide returns the generation checklist. Findings named as warnings remain human/source-level work.',
    parameters: PARAMETERS,
    output: {
      schema: OUTPUT_SCHEMA,
      render(_args, value) {
        return [{ type: 'text', text: value.message }];
      },
    },
    async execute(args, exec) {
      if (args === null || typeof args !== 'object' || Array.isArray(args)) {
        throw new Error('word_style_guard: arguments must be an object');
      }
      const unknown = Object.keys(args).filter(key => !['action', 'path', 'output', 'in_place'].includes(key));
      if (unknown.length) throw new Error(`word_style_guard: unknown argument(s): ${unknown.join(', ')}`);
      const action = args.action;
      if (!['audit', 'fix', 'guide'].includes(action)) {
        throw new Error('word_style_guard: action must be audit, fix, or guide');
      }
      if (action === 'guide') return { ...GUIDE_RESULT };
      const cwd = sessionCwd(ctx, exec);
      const rawPath = assertString(args.path, 'path', { required: true });
      const target = resolveLocalPath(rawPath, cwd);
      if (action === 'audit') {
        if (args.output !== undefined || args.in_place !== undefined) {
          throw new Error('word_style_guard: output/in_place are only valid with action="fix"');
        }
        const report = runEngine(['audit', target], config, exec.signal);
        return toResult(report);
      }
      // action === 'fix'
      if (args.in_place !== undefined && typeof args.in_place !== 'boolean') {
        throw new Error('word_style_guard: in_place must be a boolean');
      }
      const inPlace = args.in_place === true;
      const rawOutput = assertString(args.output, 'output');
      if (inPlace && rawOutput !== undefined) {
        throw new Error('word_style_guard: do not combine output with in_place=true');
      }
      const engineArgs = [
        'fix', target,
        '--east-asia-font', config.eastAsiaFont,
      ];
      if (rawOutput !== undefined) engineArgs.push('--output', resolveLocalPath(rawOutput, cwd));
      if (inPlace) engineArgs.push('--in-place');
      const report = runEngine(engineArgs, config, exec.signal);
      return toResult(report);
    },
    isConcurrencySafe(args) {
      return Boolean(args && typeof args === 'object' && (args.action === 'guide' || args.action === 'audit'));
    },
  };
}

function presentGate(ctx, config, exec) {
  if (exec.name !== 'present' || !exec.arguments || typeof exec.arguments !== 'object') return undefined;
  const files = exec.arguments.files;
  if (!Array.isArray(files) || files.length === 0) return undefined;
  const cwd = sessionCwd(ctx, exec);
  const blocked = [];
  for (const item of files) {
    if (!item || typeof item.path !== 'string' || !item.path.trim().toLowerCase().endsWith('.docx')) continue;
    const target = resolveLocalPath(item.path, cwd);
    if (!existsSync(target)) continue; // present itself reports the missing-file error.
    let report;
    try {
      report = runEngine(['audit', target], config);
    } catch (error) {
      // Never make a transient engine/runtime problem block the user's delivery.
      ctx.logger?.warn?.(`dsh-word-naturalstyle: audit skipped during present gate for ${path.basename(target)}: ${error.message}`);
      continue;
    }
    if (report.errors > 0) blocked.push({ target, report });
  }
  if (blocked.length === 0) return undefined;
  const details = blocked.map(({ target, report }) => {
    const titles = report.issues
      .filter(issue => issue.severity === 'error')
      .map(issue => issue.title)
      .join('；');
    return `- ${path.basename(target)}：${titles}。先调用 ${TOOL_NAME}(action="fix", path=${JSON.stringify(target)})，再 audit 修复副本并交付该副本（或修源稿后重试）。`;
  }).join('\n');
  return {
    reason: [
      'Word 自然排版守卫拦下了本次 present：交付的 .docx 仍有高置信模板残留或版式错误。',
      details,
      '元数据修复使用当前机器用户名、机器当前时间和按内容估算的总编辑时长；不会编造审阅人或修订历史，提醒项仍需人工处理。',
    ].join('\n'),
    info: { name: 'dsh-word-naturalstyle', code: 'DSH_WORD_NATURALSTYLE_BLOCKED' },
  };
}

/**
 * Register the rule, tool, and optional delivery gate.
 * @param {import('@deepseek-ai/cordis').Context} ctx
 * @param {{eastAsiaFont?: string, blockOnErrors?: boolean, pythonPath?: string}} rawConfig
 */
export function apply(ctx, rawConfig = {}) {
  const config = {
    eastAsiaFont: typeof rawConfig.eastAsiaFont === 'string' && rawConfig.eastAsiaFont.trim() ? rawConfig.eastAsiaFont.trim() : '宋体',
    blockOnErrors: rawConfig.blockOnErrors !== false,
    pythonPath: typeof rawConfig.pythonPath === 'string' ? rawConfig.pythonPath : '',
  };
  ctx.effect(() => ctx.tools.register(createTool(ctx, config)));
  ctx.effect(() => ctx.systemPrompt.section({
    name: PROMPT_SECTION,
    order: 3250,
    text: WORD_RULES,
    interpolate: false,
    retirement: 'dsh-word-naturalstyle 已卸载；后续 .docx 不再受本插件的生成规则与交付检查约束。',
  }));
  if (config.blockOnErrors) {
    ctx.effect(() => ctx.tools.guard((exec) => presentGate(ctx, config, exec)));
  }
}

// Exported for lightweight local tests without loading a Cordis context.
export const _internals = { GUIDE_TEXT, WORD_RULES, PARAMETERS, OUTPUT_SCHEMA, pythonCandidates, resolvePython, runEngine, createTool, presentGate };
