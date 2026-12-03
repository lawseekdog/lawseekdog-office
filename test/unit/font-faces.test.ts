import { execFileSync } from 'node:child_process';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { FONT_FACES } from '../../lib/onlyoffice/font-faces.generated';

/**
 * The embedded font list names the face that renders each substitute name ("missing font -> replacement"). The
 * table is generated from the catalog, so it goes stale the moment a row is repointed.
 */
describe('substitute font names', () => {
  it('is generated from the catalog as it stands', () => {
    const root = resolve(__dirname, '../..');
    expect(() => execFileSync('node', ['bin/font-faces.mjs', '--check'], { cwd: root, stdio: 'pipe' })).not.toThrow();
  });

  it('names the open face behind the names Chinese documents ask for', () => {
    expect(FONT_FACES).toMatchObject({
      SimSun: 'Noto Serif SC',
      KaiTi: 'Noto Serif SC',
      FangSong: 'Noto Serif SC',
      // SimHei's file is a cut of Noto Sans SC that carries the SimHei name (docs/fonts.md).
      SimHei: 'Noto Sans SC',
      'Microsoft YaHei': 'Noto Sans SC',
      Calibri: 'Carlito',
      'Times New Roman': 'Liberation Serif',
    });
    expect(FONT_FACES['Noto Sans SC']).toBeUndefined();
  });
});
