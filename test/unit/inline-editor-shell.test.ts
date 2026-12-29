import { describe, expect, it } from 'vitest';
import { inlineEditorShellHtml } from '../../bin/inline-editor-shell.mjs';
import { secureEditorHtml } from '../../bin/editor-csp.mjs';

describe('inlineEditorShellHtml', () => {
  it('inlines theme-presentation.js and app-tokens.css and produces a CSP-hashed inline script', () => {
    const html = [
      '<!doctype html>',
      '<html><head>',
      '<script>var a = 1;</script>',
      '<script src="./theme-presentation.js"></script>',
      '<link rel="stylesheet" href="./ran-tokens.abc12345.css" />',
      '<link rel="stylesheet" href="./app-tokens.css" />',
      '</head><body></body></html>',
    ].join('\n');
    const inlined = inlineEditorShellHtml(html, '(function(){window.__tp=1;})();', ':root{--app-control-height:28px;}');
    expect(inlined).not.toContain('theme-presentation.js');
    expect(inlined).not.toContain('app-tokens.css');
    expect(inlined).toContain('<script>\n(function(){window.__tp=1;})();\n</script>');
    expect(inlined).toContain('<style>\n:root{--app-control-height:28px;}\n</style>');
    expect(inlined.indexOf('--app-control-height')).toBeGreaterThan(inlined.indexOf('ran-tokens.abc12345.css'));

    const secured = secureEditorHtml(inlined);
    const hashes = secured.match(/'sha256-[^']+'/g) ?? [];
    expect(hashes).toHaveLength(2);
  });

  it('escapes closing script and style tags defensively', () => {
    const html =
      '<html><head><script src="/theme-presentation.js"></script><link rel="stylesheet" href="/app-tokens.css"></head></html>';
    const inlined = inlineEditorShellHtml(html, 'var s = "</script>";', '/* </style> */');
    expect(inlined).toContain('<\\/script>');
    expect(inlined).toContain('<\\/style>');
  });
});
