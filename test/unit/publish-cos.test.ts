import { spawnSync } from 'node:child_process';
import { copyFileSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

const origins = 'https://example.invalid,https://*.example.invalid';

function preview(files: string[], built = origins, stated = ['--embed-origins', origins]) {
  const dist = mkdtempSync(join(tmpdir(), 'office-embed-preview-'));
  try {
    for (const file of ['_headers', ...files]) copyFileSync(join('public', file), join(dist, file));
    mkdirSync(join(dist, 'assets'));
    writeFileSync(join(dist, 'assets', 'editor-test.js'), `const allowed = parse(${built ? `'${built}'` : 'void 0'});`);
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
        ...stated,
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

  it.each(['', 'https://other.invalid'])('rejects a build made with other embedding origins: "%s"', (built) => {
    const result = preview(catalogs, built);
    expect(result.status).toBe(1);
    expect(result.stderr).toContain('publish_cos_embed_origins_not_built:' + origins);
  });

  it('must be told which origins may embed the editor', () => {
    const result = preview(catalogs, origins, []);
    expect(result.status).toBe(1);
    expect(result.stderr).toContain('--embed-origins is required');
  });
});
