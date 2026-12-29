import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

function preview(files: string[]) {
  const dist = mkdtempSync(join(tmpdir(), 'office-embed-preview-'));
  try {
    for (const file of ['_headers', ...files]) copyFileSync(join('public', file), join(dist, file));
    return spawnSync(
      process.execPath,
      [
        'bin/publish-cos.mjs',
        '--dist',
        dist,
        '--dry-run',
        '--embed-only',
        '--bucket',
        'office-test-1',
        '--region',
        'ap-guangzhou',
        '--origin',
        'https://office.example.invalid',
      ],
      { encoding: 'utf8', env: {} },
    );
  } finally {
    rmSync(dist, { recursive: true, force: true });
  }
}

describe('embedded COS publication', () => {
  const catalogs = ['plugins.json', 'themes.json'];

  it('publishes both editor catalogs as revalidated JSON while excluding landing assets', () => {
    const result = preview([...catalogs, 'landing.css']);
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toContain('excluded=1 embedOnly=true');
    for (const name of catalogs) {
      const entries = result.stdout.split('\n').filter((line) => line.startsWith(name + ' '));
      expect(entries).toEqual([
        name + ' {"Cache-Control":"no-cache","Content-Type":"application/json; charset=utf-8"} gzip',
      ]);
    }
  });

  it.each(catalogs)('rejects a plan missing %s before any uploads', (missing) => {
    const result = preview(catalogs.filter((name) => name !== missing));
    expect(result.status).toBe(1);
    expect(result.stderr).toContain('publish_cos_missing_editor_catalog:' + missing);
  });
});
