import { spawn } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import {
  mkdtemp,
  rm,
  readdir,
  readFile,
  stat,
  writeFile,
  copyFile,
  rename,
  unlink,
} from 'node:fs/promises';
import { homedir, tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { constants, rmSync } from 'node:fs';
import { reportRtf } from './report.mjs';
import { wordMarkdownFormat } from './word-markdown.mjs';
import { withoutNulls } from './checks.mjs';
import * as documentSteps from './document-steps.mjs';
import { carryOut, checkedSteps } from './workbook-steps.mjs';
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

// A helper has 95 seconds, and PowerPoint for Mac takes about an eighth of one for each object it
// reads. What is too much for one helper is asked for in groups of slides of about this many
// objects, which leaves room for a slower Mac and for the writing.
const GROUP = 200;
// A quick read asks for no fonts and colors, which is most of the work.
const QUICK_GROUP = 1000;
const leftOut = ({ slideId, shapeId }, why) => ({ slideId, shapeId, why });
function inGroups(sizes, most = GROUP) {
  const groups = [];
  let total = 0;
  for (const { id, objects } of sizes) {
    const size = objects + 2;
    if (!groups.length || total + size > most) {
      groups.push([]);
      total = 0;
    }
    groups[groups.length - 1].push(id);
    total += size;
  }
  return groups;
}
const sizesOf = (slides) => slides.map(({ id, shapes = [] }) => ({ id, objects: shapes.length }));
/** A read with some of its slides as they are now. */
const withSlides = (snapshot, slides) => {
  const now = new Map(slides.map((slide) => [slide.id, slide]));
  return { ...snapshot, slides: snapshot.slides.map((slide) => now.get(slide.id) ?? slide) };
};
// Copies of slides that were taken out, for Undo: a folder each, until they are back or the
// window closes. One left behind by a window that was killed goes after a day.
const KEPT = 'triobridge-kept-';
const MOST_KEPT = 60;
async function clearLeftBehind() {
  const names = await readdir(tmpdir()).catch(() => []);
  for (const name of names.filter((one) => one.startsWith(KEPT))) {
    const folder = join(tmpdir(), name);
    const { mtimeMs = Date.now() } = await stat(folder).catch(() => ({}));
    if (Date.now() - mtimeMs > 86_400_000)
      await rm(folder, { recursive: true, force: true }).catch(() => {});
  }
}
const isSlideId = (one) => typeof one === 'string' && /^\d{1,12}$/.test(one);
const isColor = (value) => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
const TEXTS = 20;
/** Whether a text box is what the window makes: nothing else reaches PowerPoint. */
function isNewText({ slideId, box } = {}) {
  if (!isSlideId(slideId) || !box || typeof box !== 'object') return false;
  const { name, text, fontName, fontSize, fontColor, bold, alignment } = box;
  const within = (value, most) => Number.isFinite(value) && value >= 0 && value <= most;
  return (
    /^TrioBridge [a-z0-9]{1,12}$/.test(name) &&
    typeof text === 'string' &&
    text.length > 0 &&
    text.length <= 4000 &&
    // A paragraph ends in \r here.
    !/[\u0000-\u0008\u000a-\u000c\u000e-\u001f]/.test(text) &&
    ['left', 'top', 'width', 'height'].every((key) => within(box[key], 10_000)) &&
    within(fontSize, 400) &&
    isColor(fontColor) &&
    (fontName === undefined || (typeof fontName === 'string' && fontName.length <= 80)) &&
    (bold === undefined || typeof bold === 'boolean') &&
    ['Left', 'Center', 'Right'].includes(alignment)
  );
}
/** What can be behind a slide: one or two colors, or nothing of its own. */
const isBackground = (fill) =>
  fill === null ||
  (fill?.kind === 'solid' && isColor(fill.color)) ||
  (fill?.kind === 'gradient' && isColor(fill.from) && isColor(fill.to));
// What a helper says when every change it was given is for words edited since.
const SLIDES_CHANGED = '页面或内容已变化，尚未应用改动。请重新读取并生成方案。';

/**
 * The name of a file and where it is, by what its helper tells it from others with. One that was
 * never saved has its name in the place of a place.
 */
export function fileOf(guard) {
  const [own, place] = Array.isArray(guard)
    ? guard
    : [undefined, typeof guard === 'string' ? guard : guard?.name];
  if (typeof place !== 'string' || !place) return null;
  let name =
    own ||
    place
      .split(/[?#]/)[0]
      .split(/[\\/:]/)
      .pop();
  if (!own && /^https?:/i.test(place))
    try {
      name = decodeURIComponent(name);
    } catch {
      // Then it is told as it stands there.
    }
  return { name, place };
}

export function createOfficeSession(
  host,
  root,
  { run = runOffice, saveDeck, openDeck, importDirectory } = {},
) {
  // PowerPoint can open its own temporary directory without an interactive macOS file grant.
  const importRoot = () =>
    importDirectory ??
    (process.platform === 'darwin'
      ? join(homedir(), 'Library/Containers/com.microsoft.Powerpoint/Data/tmp')
      : tmpdir());
  const targets = new Map();
  const kept = new Map();
  // Slides that were put back, by the ID they had: the one they have now.
  const renamed = new Map();
  const latest = (id) => (renamed.has(id) ? latest(renamed.get(id)) : id);
  let busy = false,
    closed = false;
  function remember(entry) {
    while (targets.size >= 32) targets.delete(targets.keys().next().value);
    const token = randomUUID();
    targets.set(token, entry);
    return token;
  }
  // How the file that was read last is told from others: the conversation is about that one.
  let last;
  // Each presentation has an id of its own, and keeps it while others come to the front. The page
  // can tell whether a read and a place to insert are in the same one, and learns nothing else.
  const presentations = [];
  function documentId(guard) {
    last = guard;
    let known = presentations.find((one) => isDeepStrictEqual(one.guard, guard));
    if (!known) {
      known = { guard, id: randomUUID() };
      if (presentations.push(known) > 32) presentations.shift();
    }
    return known.id;
  }
  // Workbooks have such ids as well. One that was saved under another name keeps its own: the old
  // name isn't open any more, the new one wasn't before, and it has the same sheets.
  const workbooks = [];
  function workbookId({ guard, open, info }) {
    last = guard;
    const sheets = info.sheets.map(({ name }) => name).sort();
    const renamed = (one) =>
      !open.includes(one.guard) &&
      !one.open.includes(guard) &&
      isDeepStrictEqual(one.sheets, sheets);
    let known = workbooks.find((one) => one.guard === guard) ?? workbooks.findLast(renamed);
    if (!known) {
      known = { id: randomUUID() };
      if (workbooks.push(known) > 32) workbooks.shift();
    }
    return Object.assign(known, { guard, open, sheets }).id;
  }
  // And documents: the one that was saved anew has most of its paragraphs still.
  const documents = [];
  // What a helper found out about the document that was read or changed last, for the next one.
  let told;
  const has = (all, one) => all.some((other) => isDeepStrictEqual(other, one));
  function wordId({ guard, open, info }) {
    last = guard;
    const texts = info.paragraphs.map(({ text }) => text).filter((text) => text.trim());
    const renamed = (one) => {
      const there = new Set(texts);
      const kept = one.texts.filter((text) => there.has(text)).length;
      return !has(open, one.guard) && !has(one.open, guard) && kept * 2 > one.texts.length;
    };
    let known =
      documents.find((one) => isDeepStrictEqual(one.guard, guard)) ?? documents.findLast(renamed);
    if (!known) {
      known = { id: randomUUID() };
      if (documents.push(known) > 32) documents.shift();
    }
    return Object.assign(known, { guard, open, texts }).id;
  }
  function bindPresentation({ guard, snapshot, grouped, quick }) {
    return {
      token: remember({ guard, snapshot, grouped, quick, kind: 'presentation' }),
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
    if (action === 'file' && last) return fileOf(last);
    if (busy) throw Error('上一项 Office 操作仍在进行。');
    busy = true;
    let temp;
    try {
      const office = (op, body = {}) => run(root, { host, op, ...body });
      const slidesById = async (guard, scope, sizes, lean) => {
        const slides = [];
        let skipped = 0;
        for (const ids of inGroups(sizes, lean ? QUICK_GROUP : GROUP)) {
          const { snapshot } = await office('presentation', {
            scope,
            ids,
            guard,
            ...(lean && { lean }),
          });
          slides.push(...snapshot.slides);
          skipped += snapshot.skipped ?? 0;
        }
        return { slides, skipped };
      };
      // Too many slides for one helper: it says how many objects each has, and nothing more.
      const readSlides = async (view) => {
        const read = await office('presentation', view);
        if (!read.sizes) return read;
        const { guard, sizes, snapshot } = read;
        const slides = await slidesById(guard, snapshot.scope, sizes);
        return { guard, snapshot: { ...snapshot, ...slides }, grouped: true };
      };
      // The whole deck without how its texts look, but for the selected slides.
      const readQuickly = async () => {
        const read = await office('presentation', { scope: 'all', lean: true });
        const { guard, selected, sizes, snapshot } = read;
        if (!sizes) return read;
        const { slides, skipped } = await slidesById(guard, 'all', sizes, true);
        const wanted = sizes.filter(({ id }) => selected.length <= 3 && selected.includes(id));
        const full = wanted.length ? (await slidesById(guard, 'all', wanted)).slides : [];
        return { guard, selected, snapshot: withSlides({ ...snapshot, slides, skipped }, full) };
      };
      // The slides after an edit, once it has been written: reading them may fail.
      const afterEdit = async (entry, sizes, token, reordered) => {
        const { guard, snapshot, grouped, quick } = entry;
        // The rest of a deck that was read quickly is as it was. A new order is read afresh.
        if (quick) {
          const slides = await slidesById(guard, 'all', sizes).catch(() => undefined);
          if (!slides || reordered) return {};
          entry.snapshot = withSlides(snapshot, slides.slides);
          return { token, documentId: documentId(guard), snapshot: entry.snapshot };
        }
        // Of a deck this large, only the slides that changed are read again.
        if (grouped) {
          const slides = await slidesById(guard, 'all', sizes).catch(() => undefined);
          return slides ? { after: { ...snapshot, ...slides } } : {};
        }
        const { scope, slides, slideIds } = snapshot;
        const ids = slides.map((slide) => slide.id);
        const sameIds = (a, b) => isDeepStrictEqual([...a].sort(), [...b].sort());
        const reread = async (read) => {
          // The write succeeded even if the user closed the deck before readback.
          const now = await read().catch(() => undefined);
          return now && isDeepStrictEqual(now.guard, guard) ? now : undefined;
        };
        // The next edit can start from these only when they are the same slides of the same
        // document, even when a second deck has identical IDs.
        const now = await reread(() => readSlides({ scope }));
        if (
          now &&
          now.snapshot.scope === scope &&
          sameIds(
            now.snapshot.slides.map((slide) => slide.id),
            ids,
          ) &&
          sameIds(now.snapshot.slideIds, slideIds)
        )
          return bindPresentation(now);
        // Something else is selected by now. The edited slides are read by ID, only to say what
        // became of the changes.
        const after = (await reread(() => office('presentation', { scope: 'all', ids })))?.snapshot;
        return after ? { after } : {};
      };
      // Nothing has been read yet. That none is open is an answer, too.
      if (action === 'file') return fileOf(await office('file').catch(() => null));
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
        return bindPresentation(await readSlides({ scope: data.scope }));
      }
      if (action === 'document' && host === 'word') {
        const read = await documentSteps.readAll(office, told);
        told = read.known;
        return { id: wordId(read), ...withoutNulls(read.info) };
      }
      if (action === 'documentRun' && host === 'word') {
        const known = documents.find(({ id }) => id === data.id);
        if (!known) throw Error('要改动的文档无效。');
        const steps = documentSteps.checkedSteps(data.steps);
        const track = data.track === true;
        const { known: found, ...done } = await documentSteps.runSteps(
          ...[office, known.guard, steps, track, told],
        );
        told = found;
        return withoutNulls(done);
      }
      if (action === 'workbook' && host === 'excel') {
        const read = await office('workbook');
        return { id: workbookId(read), ...withoutNulls(read.info) };
      }
      if (action === 'workbookRun' && host === 'excel') {
        const known = workbooks.find(({ id }) => id === data.id);
        if (!known) throw Error('要改动的工作簿无效。');
        return await carryOut(office, known.guard, checkedSteps(data.steps));
      }
      if (action === 'presentationOverview' && host === 'powerpoint') {
        const read = await readQuickly();
        return { ...bindPresentation({ ...read, quick: true }), selected: read.selected };
      }
      if (action === 'duplicate' && host === 'powerpoint') {
        const { id, after } = data;
        const from = presentations.find((one) => one.id === data.documentId);
        if (!from || !isSlideId(id) || (after !== null && !isSlideId(after)))
          throw Error('要复制的页面无效。');
        await office('duplicate', {
          guard: from.guard,
          id: latest(id),
          after: after === null ? null : latest(after),
        });
        return;
      }
      if (action === 'writeTexts' && host === 'powerpoint') {
        const from = presentations.find((one) => one.id === data.documentId);
        const { boxes } = data;
        if (!from || !Array.isArray(boxes) || !boxes.length || !boxes.every(isNewText))
          throw Error('要加上的文字无效。');
        // One text takes a Mac about a fifth of a second.
        for (let i = 0; i < boxes.length; i += TEXTS)
          await office('writeTexts', {
            guard: from.guard,
            boxes: boxes
              .slice(i, i + TEXTS)
              .map(({ slideId, box }) => ({ slideId: latest(slideId), box })),
          });
        return;
      }
      if (action === 'eraseShapes' && host === 'powerpoint') {
        const from = presentations.find((one) => one.id === data.documentId);
        const { objects } = data;
        const named = ({ slideId, shapeId, name } = {}) =>
          isSlideId(slideId) &&
          [shapeId, name].every((one) => typeof one === 'string' && one.length <= 255) &&
          shapeId !== '';
        if (!from || !Array.isArray(objects) || !objects.length || !objects.every(named))
          throw Error('要删除的对象无效。');
        await office('eraseShapes', {
          guard: from.guard,
          objects: objects.map(({ slideId, shapeId, name }) => ({
            slideId: latest(slideId),
            shapeId,
            name,
          })),
        });
        return;
      }
      if (action === 'remove' && host === 'powerpoint') {
        const { ids } = data;
        const from = presentations.find((one) => one.id === data.documentId);
        if (!from || !Array.isArray(ids) || !ids.length || !ids.every(isSlideId))
          throw Error('要删除的页面无效。');
        // What was made here needn't come back.
        if (data.keep === false) {
          await office('remove', { guard: from.guard, ids });
          return;
        }
        await clearLeftBehind();
        const folder = await mkdtemp(join(tmpdir(), KEPT));
        try {
          const { order, kept: slides } = await office('remove', {
            guard: from.guard,
            ids,
            folder,
          });
          const token = randomUUID();
          // Each slide goes back after the nearest one before it that is still there.
          const ahead = (id) => order.slice(0, order.indexOf(id)).reverse();
          kept.set(token, {
            guard: from.guard,
            folder,
            slides: slides.map(({ id, ...copy }) => ({ id, after: ahead(id), ...copy })),
          });
          for (const [old, { folder: gone }] of [...kept].slice(0, -MOST_KEPT)) {
            kept.delete(old);
            await rm(gone, { recursive: true, force: true });
          }
          return { token };
        } catch (error) {
          await rm(folder, { recursive: true, force: true });
          throw error;
        }
      }
      if (action === 'restore' && host === 'powerpoint') {
        const entry = kept.get(data.token);
        if (!entry) throw Error('这些页面已经放回，或留底已经清除。可以用 PowerPoint 的撤销。');
        const { guard, folder, slides } = entry;
        const own = new Set(slides.map(({ id }) => id));
        const again = [];
        for (const { file: copy, like, ...slide } of slides) {
          const after = slide.after.map((id) => (own.has(id) ? id : latest(id)));
          let file;
          if (copy) {
            // On a Mac each slide is a presentation of its own, which PowerPoint opens.
            temp ??= await mkdtemp(join(importRoot(), 'triobridge-deck-'));
            file = join(temp, `TrioBridge-${randomUUID()}.pptm`);
            await copyFile(join(folder, copy), file);
          }
          again.push({
            ...slide,
            after,
            ...(file && { file }),
            ...(like && { like: latest(like) }),
          });
        }
        const { ids } = await office('restore', { guard, folder, slides: again });
        for (const [old, id] of Object.entries(ids)) {
          renamed.set(old, id);
          // It may be the one it had, or had before that: no name leads away from it any more.
          renamed.delete(id);
        }
        kept.delete(data.token);
        await rm(folder, { recursive: true, force: true });
        return { ids };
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
        const { ids, notes } = data;
        const read = new Set(entry.snapshot.slides.map((slide) => slide.id));
        if (!Array.isArray(ids) || !ids.length || ids.length > 5 || ids.some((id) => !read.has(id)))
          throw Error('要读取的页面无效。');
        return await office('presentationDetails', {
          guard: entry.guard,
          ids,
          ...(notes === true && { notes }),
        });
      }
      if (
        host === 'powerpoint' &&
        action === 'presentationSlides' &&
        entry.kind === 'presentation'
      ) {
        // The same slides in full. What was read of them before gives way to what they are now.
        const { ids } = data;
        const found = entry.snapshot.slides.filter(
          ({ id }) => Array.isArray(ids) && ids.includes(id),
        );
        if (!found.length || found.length !== ids.length) throw Error('要读取的页面无效。');
        const { slides } = await slidesById(entry.guard, 'all', sizesOf(found));
        entry.snapshot = withSlides(entry.snapshot, slides);
        return { slides };
      }
      if (host === 'powerpoint' && action === 'edit' && entry.kind === 'presentation') {
        const { proposal } = data;
        if (!proposal || !Array.isArray(proposal.changes)) throw Error('幻灯片改动无效。');
        const { changes, actions = [], slideOrder, ...rest } = proposal;
        const { guard, snapshot } = entry;
        const touched = new Set([...changes, ...actions].map(({ slideId }) => slideId));
        const sizes = sizesOf(snapshot.slides.filter(({ id }) => touched.has(id)));
        // A new order alone has no slide to go with.
        const groups = touched.size ? inGroups(sizes) : [[]];
        const left = [];
        let written = false,
          conflict,
          untried = [];
        for (const [at, ids] of groups.entries()) {
          const on = ({ slideId }) => ids.includes(slideId);
          const part = { ...rest, changes: changes.filter(on) };
          if (actions.length) part.actions = actions.filter(on);
          if (slideOrder && !at) part.slideOrder = slideOrder;
          // A background taken from another slide needs that one too.
          const needed = [...ids, ...(part.actions ?? []).map(({ fill }) => fill?.sourceId)];
          const slides = snapshot.slides.filter(({ id }) => needed.includes(id));
          try {
            const reply = await office('edit', {
              guard,
              snapshot: { ...snapshot, slides },
              proposal: part,
            });
            left.push(...(reply?.left ?? []));
            written = true;
          } catch (error) {
            const edited = error.message === SLIDES_CHANGED && !part.slideOrder;
            if (edited && groups.length > 1) {
              conflict = error;
              left.push(...part.changes.map((change) => leftOut(change, 'changed')));
              continue;
            }
            if (!written) throw error;
            // What the groups before made stays. This one, and what follows it, is judged below.
            untried = groups.slice(at).flat();
            break;
          }
        }
        if (conflict && !written) throw conflict;
        const asked = changes.length + actions.length + (slideOrder ? 1 : 0);
        // The slides are still the ones this token was given for, or become them again with an
        // undo: more of the proposal, or the same again, can follow.
        if (asked && left.length === asked) return { left };
        const reply = data.refresh
          ? await afterEdit(entry, sizes, data.token, Boolean(slideOrder))
          : {};
        const lost = ({ slideId }) => untried.includes(slideId);
        const seen = reply.snapshot ?? reply.after;
        return {
          ...reply,
          left: [
            ...left,
            // The page compares each object with what was asked for, where they could be read.
            ...(seen ? [] : changes.filter(lost)).map((change) => leftOut(change, 'refused')),
            ...actions.filter(lost).map(({ slideId }) => ({ slideId, why: 'refused' })),
          ],
        };
      }
      if (
        host === 'powerpoint' &&
        (action === 'create' || (action === 'append' && entry.kind === 'presentation-insert'))
      ) {
        if (action === 'append' && (!Number.isSafeInteger(data.count) || data.count < 1))
          throw Error('待插入页数无效。');
        // What each slide has behind it: PowerPoint may drop that.
        const { backgrounds } = data;
        if (
          backgrounds !== undefined &&
          (!Array.isArray(backgrounds) ||
            backgrounds.length !== data.count ||
            !backgrounds.every(isBackground))
        )
          throw Error('新页的背景无效。');
        const anchor =
          action === 'append' ? (entry.target.afterSlideId ?? data.afterSlideId) : undefined;
        if (
          action === 'append' &&
          ((data.afterSlideId !== undefined && data.afterSlideId !== anchor) ||
            // null: at the front.
            (anchor !== undefined && anchor !== null && !entry.target.slideIds.includes(anchor)))
        )
          throw Error('目标页面已经改变，请重新读取。');
        if (typeof data.base64 !== 'string' || data.base64.length > 90000000)
          throw Error('演示稿文件过大。');
        const bytes = Buffer.from(data.base64, 'base64');
        if (bytes.length < 22 || bytes.readUInt32LE(0) !== 0x04034b50)
          throw Error('演示稿格式无效。');
        const macImport = action === 'append' && process.platform === 'darwin';
        temp = await mkdtemp(
          join(macImport ? importRoot() : (importDirectory ?? tmpdir()), 'triobridge-deck-'),
        );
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
          ...(backgrounds && { backgrounds }),
          ...(anchor !== undefined && { afterSlideId: anchor }),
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
      for (const { folder } of kept.values()) rmSync(folder, { recursive: true, force: true });
      kept.clear();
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
