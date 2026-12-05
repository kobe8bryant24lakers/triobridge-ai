import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { render } from '@testing-library/react';
import { describe, expect, it } from 'vitest';
import { Settings2 } from '../src/ui/icons';

const root = join(__dirname, '..');

function sources(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? sources(path) : [path];
  });
}

describe('icons', () => {
  it('renders the 16px variant below 18 and the 20px variant from 18', () => {
    for (const [size, width] of [
      [16, '16'],
      [17, '16'],
      [20, '20'],
      [34, '20'],
    ] as const) {
      const { container, unmount } = render(<Settings2 size={size} />);
      expect(container.querySelector('svg')).toHaveAttribute('width', width);
      unmount();
    }
    const { container } = render(<Settings2 />);
    expect(container.querySelector('svg')).toHaveAttribute('width', '16');
  });

  it('hides icons from assistive technology by default', () => {
    const { container } = render(<Settings2 size={16} className="spin" />);
    const svg = container.querySelector('svg')!;
    expect(svg).toHaveAttribute('aria-hidden', 'true');
    expect(svg).toHaveAttribute('data-fui-icon');
    expect(svg).toHaveClass('spin');
  });

  it('keeps lucide out of the app', () => {
    const offenders = sources(join(root, 'src')).filter((file) =>
      readFileSync(file, 'utf8').includes('lucide-react'),
    );
    expect(offenders).toEqual([]);
    const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'));
    expect({ ...pkg.dependencies, ...pkg.devDependencies }).not.toHaveProperty('lucide-react');
  });
});
