import { spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { mkdtemp, rm, readFile, stat, writeFile, copyFile, rename, unlink } from 'node:fs/promises';
import { homedir, tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { constants } from 'node:fs';
import { reportRtf } from './report.mjs';
import { wordMarkdownFormat } from './word-markdown.mjs';
const hosts = {
  word: ['replace', 'insert', 'document'],
  excel: ['formula', 'table'],
  powerpoint: ['slides'],
};

export function runOffice(root, input) {
  return new Promise((resolve, reject) => {
    const mac = process.platform === 'darwin';
    const binary = mac ? '/usr/bin/osascript' : join(root, 'native', 'Office.exe');
    const script = join(root, 'native', 'office-mac.js');
    const args = mac ? ['-l', 'JavaScript', script] : [];
    const child = spawn(binary, args, { windowsHide: true, stdio: ['pipe', 'pipe', 'ignore'] });
    const chunks = [];
    let length = 0;
    const timer = setTimeout(() => child.kill(), 95000);
    child.once('error', (e) => {
      clearTimeout(timer);
      reject(e);
    });
    child.stdout.on('data', (chunk) => {
      length += chunk.length;
      if (length > 6000000) child.kill();
      else chunks.push(chunk);
    });
    child.stdin.on('error', () => {});
    child.once('close', (code) => {
      clearTimeout(timer);
      try {
        if (code !== 0)
          throw Error('Office 未响应。请在目标应用打开文档，并允许系统请求的自动化访问。');
        const response = JSON.parse(
          Buffer.concat(chunks)
            .toString('utf8')
            .replace(/^\uFEFF/, ''),
        );
        if (!response.ok) throw Error(response.message || 'Office 未完成操作。');
        resolve(response.value);
      } catch (e) {
        reject(e);
      }
    });
    child.stdin.end(JSON.stringify(input), 'utf8');
  });
}

export function createOfficeSession(
  host,
  root,
  { run = runOffice, saveDeck, openDeck, importDirectory } = {},
) {
  const targets = new Map();
  let busy = false,
    closed = false;
  function remember(entry) {
    while (targets.size >= 32) targets.delete(targets.keys().next().value);
    const token = randomUUID();
    targets.set(token, entry);
    return token;
  }
  // Each presentation has an id of its own, and keeps it while others come to the front. The page
  // can tell whether a read and a place to insert are in the same one, and learns nothing else.
  const presentations = [];
  function documentId(guard) {
    let known = presentations.find((one) => isDeepStrictEqual(one.guard, guard));
    if (!known) {
      known = { guard, id: randomUUID() };
      if (presentations.push(known) > 32) presentations.shift();
    }
    return known.id;
  }
  function bindPresentation(guard, snapshot) {
    return {
      token: remember({ guard, snapshot, kind: 'presentation' }),
      documentId: documentId(guard),
      snapshot,
    };
  }
  async function dispatch(action, data = {}) {
    if (closed) throw Error('工作台已关闭。');
    if (action === 'release') {
      targets.delete(data.token);
      return;
    }
    if (busy) throw Error('上一项 Office 操作仍在进行。');
    busy = true;
    let temp;
    try {
      const office = (op, body = {}) => run(root, { host, op, ...body });
      if (action === 'selection' || action === 'target') {
        const kind = action === 'selection' ? 'replace' : data.kind;
        if (action === 'target' && !hosts[host].includes(kind))
          throw Error('当前应用不支持这项写入。');
        const { guard, ...view } = await office(action, { kind });
        const token = remember({ guard, kind, canWrite: action === 'target' || view.writable });
        return { ...view, token };
      }
      if (
        action === 'presentation' &&
        host === 'powerpoint' &&
        ['all', 'selected'].includes(data.scope)
      ) {
        const { guard, snapshot } = await office(action, { scope: data.scope });
        return bindPresentation(guard, snapshot);
      }
      if (action === 'presentationCopy' && host === 'powerpoint') {
        temp = await mkdtemp(join(tmpdir(), 'triobridge-copy-'));
        const file = join(temp, 'presentation.pptx');
        await office('presentationCopy', { file });
        if ((await stat(file)).size > 65_000_000)
          throw Error('当前稿过大，请通过文件选择器打开 PPTX 工作副本。');
        return (await readFile(file)).toString('base64');
      }
      if (action === 'presentationTarget' && host === 'powerpoint') {
        if (data.position !== undefined && data.position !== 'selected')
          throw Error('插入位置无效。');
        const { guard, target } = await office(
          action,
          data.position ? { position: data.position } : {},
        );
        if (
          data.position &&
          (!target.afterSlideId || !target.slideIds.includes(target.afterSlideId))
        )
          throw Error('请在 PowerPoint 的缩略图中只选中一页，再插入。');
        return {
          token: remember({ guard, target, kind: 'presentation-insert' }),
          documentId: documentId(guard),
          target,
        };
      }
      const entry = targets.get(data.token);
      // PowerPoint's Apply and insert keep More tools' wording: it reads slides before writing,
      // and the box rewords them. Every other write comes from the box alone.
      if (action !== 'create' && !entry)
        throw Error(
          host === 'powerpoint' && action !== 'write'
            ? '写入位置已过期，请重新读取。'
            : '写入位置已过期。请重新选中内容后再发送。',
        );
      if (action === 'write' && entry.canWrite) {
        const wordText = host === 'word' && ['replace', 'insert'].includes(entry.kind);
        if (
          data.value == null ||
          (wordText ? typeof data.value !== 'string' : JSON.stringify(data.value).length > 2000000)
        )
          throw Error('写入内容无效或过大。');
        const body = { kind: entry.kind, guard: entry.guard, value: data.value };
        const formatting = wordText ? wordMarkdownFormat(data.value) : null;
        if (formatting) {
          temp = await mkdtemp(join(tmpdir(), 'triobridge-word-'));
          body.file = join(temp, randomUUID() + '.htm');
          body.block = formatting.block;
          await writeFile(
            body.file,
            '\uFEFF<!doctype html><html><head><meta charset="utf-8"></head><body>' +
              formatting.html +
              '</body></html>',
            { mode: 0o600 },
          );
          delete body.value;
        } else if (entry.kind === 'document') {
          temp = await mkdtemp(join(tmpdir(), 'triobridge-report-'));
          body.file = join(temp, 'report.rtf');
          await writeFile(body.file, reportRtf(data.value), { mode: 0o600 });
          delete body.value;
        }
        const value = await office('write', body);
        targets.delete(data.token);
        return value;
      }
      if (
        host === 'powerpoint' &&
        action === 'presentationDetails' &&
        entry.kind === 'presentation'
      ) {
        // What the read left out, for its own slides. It changes nothing, so the token stays good.
        const { ids } = data;
        const read = new Set(entry.snapshot.slides.map((slide) => slide.id));
        if (!Array.isArray(ids) || !ids.length || ids.length > 5 || ids.some((id) => !read.has(id)))
          throw Error('要读取的页面无效。');
        return await office('presentationDetails', { guard: entry.guard, ids });
      }
      if (host === 'powerpoint' && action === 'edit' && entry.kind === 'presentation') {
        const { proposal } = data;
        if (!proposal || !Array.isArray(proposal.changes) || proposal.changes.length > 600)
          throw Error('幻灯片改动无效。');
        const { left = [] } =
          (await office('edit', {
            guard: entry.guard,
            snapshot: entry.snapshot,
            proposal,
          })) ?? {};
        const asked =
          proposal.changes.length + (proposal.actions?.length ?? 0) + (proposal.slideOrder ? 1 : 0);
        // PowerPoint took nothing, so the slides are still the ones this token was given for.
        if (asked && left.length === asked) return { left };
        targets.delete(data.token);
        if (!data.refresh) return { left };
        const { scope, slides, slideIds } = entry.snapshot;
        const ids = slides.map((slide) => slide.id);
        const sameIds = (a, b) => isDeepStrictEqual([...a].sort(), [...b].sort());
        const reread = async (view) => {
          // The write succeeded even if the user closed the deck before readback.
          const now = await office('presentation', view).catch(() => undefined);
          return now && isDeepStrictEqual(now.guard, entry.guard) ? now : undefined;
        };
        // A successful edit consumes the old token. Bind the next one only to the
        // same document and slides, even when a second deck has identical IDs.
        const now = await reread({ scope });
        if (
          now &&
          now.snapshot.scope === scope &&
          sameIds(
            now.snapshot.slides.map((slide) => slide.id),
            ids,
          ) &&
          sameIds(now.snapshot.slideIds, slideIds)
        )
          return { ...bindPresentation(now.guard, now.snapshot), left };
        // Something else is selected by now. The edited slides are read by ID, only to say what
        // became of the changes.
        const after = (await reread({ scope: 'all', ids }))?.snapshot;
        return { left, ...(after && { after }) };
      }
      if (
        host === 'powerpoint' &&
        (action === 'create' || (action === 'append' && entry.kind === 'presentation-insert'))
      ) {
        if (action === 'append' && (!Number.isSafeInteger(data.count) || data.count < 1))
          throw Error('待插入页数无效。');
        const anchor =
          action === 'append' ? (entry.target.afterSlideId ?? data.afterSlideId) : undefined;
        if (
          action === 'append' &&
          ((data.afterSlideId !== undefined && data.afterSlideId !== anchor) ||
            (anchor !== undefined && !entry.target.slideIds.includes(anchor)))
        )
          throw Error('目标页面已经改变，请重新读取。');
        if (typeof data.base64 !== 'string' || data.base64.length > 90000000)
          throw Error('演示稿文件过大。');
        const bytes = Buffer.from(data.base64, 'base64');
        if (bytes.length < 22 || bytes.readUInt32LE(0) !== 0x04034b50)
          throw Error('演示稿格式无效。');
        // PowerPoint can open its own temporary directory without an interactive macOS file grant.
        const macImport = action === 'append' && process.platform === 'darwin';
        const importRoot =
          importDirectory ??
          (macImport
            ? join(homedir(), 'Library/Containers/com.microsoft.Powerpoint/Data/tmp')
            : tmpdir());
        temp = await mkdtemp(join(importRoot, 'triobridge-deck-'));
        const file = join(temp, macImport ? 'TrioBridge-' + randomUUID() + '.pptx' : 'deck.pptx');
        await writeFile(file, bytes, { mode: 0o600 });
        if (action === 'create') {
          const destination = await saveDeck();
          if (!destination) throw Error('已取消保存演示稿。');
          const pending = join(dirname(destination), '.triobridge-' + randomUUID() + '.pptx');
          try {
            await copyFile(file, pending, constants.COPYFILE_EXCL);
            await rename(pending, destination);
          } finally {
            await unlink(pending).catch(() => {});
          }
          try {
            if (openDeck) await openDeck(destination);
            else await office('openDeck', { file: destination });
          } catch {
            throw Error('演示稿已保存。请在 PowerPoint 中打开刚保存的文件。');
          }
          return;
        }
        await office('append', {
          file,
          guard: entry.guard,
          target: entry.target,
          count: data.count,
          ...(anchor ? { afterSlideId: anchor } : {}),
        });
        targets.delete(data.token);
        return;
      }
      throw Error('此操作不适用于当前文档。');
    } finally {
      if (temp) await rm(temp, { recursive: true, force: true });
      busy = false;
    }
  }
  return {
    close() {
      closed = true;
      targets.clear();
    },
    async invoke(action, data) {
      try {
        return { ok: true, value: await dispatch(action, data) };
      } catch (e) {
        return { ok: false, message: String(e.message).slice(0, 360) };
      }
    },
  };
}
