import { act } from '@testing-library/react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import {
  isTextReadError,
  readSlides,
  slidesLabel,
} from '../src/components/assistant/powerpoint/read';
import { setUiLanguage } from '../src/i18n';
import { NO_SELECTION, NO_TEXT_SELECTION } from '../src/office/bridge';
import { createDemoPresentation } from '../src/office/presentation-demo';

beforeEach(() => act(() => setUiLanguage('zh-CN')));

describe('reading slides for a slide change', () => {
  it('labels what was read in both languages', async () => {
    const access = createDemoPresentation(vi.fn());
    const selected = await access.read('selected');
    const all = await access.read('all');
    expect(slidesLabel(selected)).toBe('选中的 1 页 · 4 个对象');
    expect(slidesLabel(all)).toBe('整份 3 页 · 12 个对象');
    act(() => setUiLanguage('en'));
    expect(slidesLabel(selected)).toBe('1 selected slide · 4 objects');
    expect(slidesLabel(all)).toBe('Whole deck, 3 slides · 12 objects');
  });

  it('reads the scope the words ask for, and fails when no slides come back', async () => {
    const access = createDemoPresentation(vi.fn());
    const read = vi.spyOn(access, 'read');
    expect((await readSlides(access, '第 2 页标题改短')).scope).toBe('all');
    expect(read).toHaveBeenLastCalledWith('all');
    expect((await readSlides(access, '更简洁')).scope).toBe('selected');
    read.mockResolvedValueOnce({ ...(await access.read('selected')), slides: [] });
    await expect(readSlides(access, '更简洁')).rejects.toThrow('请在左侧缩略图中选中至少一页。');
    await expect(
      readSlides({ ...access, capabilities: { ...access.capabilities, read: false } }, '更简洁'),
    ).rejects.toThrow('当前 PowerPoint 版本无法读取页面对象');
    await expect(readSlides(undefined, '更简洁')).rejects.toThrow('当前 PowerPoint 版本');
  });

  it('knows a text read that found no text selected', () => {
    expect(isTextReadError(new Error(NO_SELECTION))).toBe(true);
    expect(isTextReadError(new Error(NO_TEXT_SELECTION))).toBe(true);
    expect(isTextReadError(new Error('当前 Office 无法读取选区。可将内容粘贴到输入框。'))).toBe(
      false,
    );
    expect(isTextReadError(NO_SELECTION)).toBe(false);
  });
});
