import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.dirname(here);
const work = fs.mkdtempSync(path.join(os.tmpdir(), 'wsg-node-'));
const mod = await import(pathToFileURL(path.join(root, 'index.js')).href);
const { createTool, presentGate, resolvePython } = mod._internals;
const generated = spawnSync(resolvePython({}), ['-X', 'utf8', path.join(here, 'make_fixtures.py'), work], {
  encoding: 'utf8',
  windowsHide: true,
});
assert.equal(generated.status, 0, generated.stderr || generated.stdout);
const config = { eastAsiaFont: '宋体', blockOnErrors: true, pythonPath: '' };
const ctx = {
  workingDirectory: { get: () => work, defaultDirectory: work },
  logger: { warn: message => console.error('[fake logger]', message) },
};
const tool = createTool(ctx, config);
const exec = { agent: { session: {} }, signal: AbortSignal.timeout(60000) };

try {
const guide = await tool.execute({ action: 'guide' }, exec);
assert.equal(guide.ok, true);
assert.match(guide.message, /word_style_guard/);
assert.match(guide.message, /当前机器的真实登录用户名/);
assert.match(guide.message, /总编辑时间不能是 00:00/);

const auditBad = await tool.execute({ action: 'audit', path: 'bad.docx' }, exec);
console.log('audit bad:', auditBad.verdict, auditBad.errors, 'errors', auditBad.warnings, 'warnings');
assert.equal(auditBad.verdict, 'blocked');
assert.ok(auditBad.errors >= 3);
assert.match(auditBad.message, /python-docx/);
assert.match(auditBad.message, /U\+3000/);

const fixed = await tool.execute({ action: 'fix', path: 'bad.docx', output: 'bad_fixed.docx' }, exec);
console.log('fix bad:', fixed.verdict, fixed.errors, 'errors', fixed.warnings, 'warnings; applied', fixed.fixed);
assert.equal(fixed.ok, true);
assert.equal(fixed.errors, 0);
assert.ok(fixed.fixed >= 3);
assert.equal(fixed.output, path.join(work, 'bad_fixed.docx'));
assert.ok(fs.existsSync(fixed.output));
assert.equal(fs.existsSync(path.join(work, 'bad_fixed_natural.docx')), false);
assert.ok(fixed.message.includes(os.userInfo().username), 'fix message should name the real machine account');
assert.match(fixed.message, /总编辑时间 = \d+ 分钟/);
assert.match(fixed.message, /非实测计时/);

const auditClean = await tool.execute({ action: 'audit', path: 'clean.docx' }, exec);
console.log('audit clean:', auditClean.verdict, auditClean.errors, 'errors', auditClean.warnings, 'warnings');
assert.equal(auditClean.verdict, 'clean');

const blocked = presentGate(ctx, config, { name: 'present', arguments: { files: [{ path: 'bad.docx' }] } });
assert.ok(blocked && /拦下/.test(blocked.reason));
assert.equal(blocked.info.code, 'DSH_WORD_NATURALSTYLE_BLOCKED');
assert.equal(blocked.info.name, 'dsh-word-naturalstyle');
assert.match(blocked.reason, /word_style_guard/);
const allowedWarnings = presentGate(ctx, config, { name: 'present', arguments: { files: [{ path: 'bad_fixed.docx' }] } });
assert.equal(allowedWarnings, undefined, 'warnings only must be allowed through the delivery gate');
const allowedClean = presentGate(ctx, config, { name: 'present', arguments: { files: [{ path: 'clean.docx' }] } });
assert.equal(allowedClean, undefined);
assert.equal(presentGate(ctx, config, { name: 'read', arguments: { files: [{ path: 'bad.docx' }] } }), undefined);

let rejected = false;
try {
  await tool.execute({ action: 'audit', path: 'nope.docx' }, exec);
} catch (error) {
  rejected = /FILE_NOT_FOUND/.test(error.message);
}
assert.equal(rejected, true);

let invalid = false;
try {
  await tool.execute({ action: 'audit', path: 'clean.docx', output: 'x.docx' }, exec);
} catch (error) {
  invalid = /only valid/.test(error.message);
}
assert.equal(invalid, true);

const inplaceSource = path.join(work, 'inplace.docx');
fs.copyFileSync(path.join(work, 'bad.docx'), inplaceSource);
const inplace = await tool.execute({ action: 'fix', path: 'inplace.docx', in_place: true }, exec);
assert.equal(inplace.errors, 0);
assert.equal(inplace.output, inplaceSource);
assert.match(inplace.message, /原地写回/);
const inplaceAudit = await tool.execute({ action: 'audit', path: 'inplace.docx' }, exec);
assert.equal(inplaceAudit.errors, 0);
console.log('node smoke ok');
} finally {
  fs.rmSync(work, { recursive: true, force: true });
}
