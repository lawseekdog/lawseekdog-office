import { installEditorThemeFollow, resolveEditorUiTheme } from '../editor-theme';
import { isEmbedMode } from '../embed-mode';

/**
 * Default interface theme for the editor. The v9 loader picks `theme-white`
 * (flat white chrome) as the light default; we prefer the classic Office look
 * (`theme-classic-light`, per-app coloured toolbar header). The value goes
 * through `customization.uiTheme`, which api.js turns into the `uitheme=`
 * frame parameter -- and that parameter wins over the editor's own stored
 * choice at boot. So respect a theme the user has already picked in the
 * editor (same-origin `ui-theme-id`) and only fall back to classic when
 * there is none, otherwise every open would reset their preference.
 */
export const DEFAULT_UI_THEME = 'theme-classic-light';
export const UI_THEME_STORAGE_KEY = 'ui-theme-id';

export function resolveUiTheme(): string {
  // Follows the site's ranui theme (dark site -> theme-dark) unless the user
  // picked a theme inside the editor; see lib/editor-theme.ts.
  return resolveEditorUiTheme(DEFAULT_UI_THEME);
}

/** The light theme an editor on this page mounts in: the compact embed's flat white chrome, else the classic look. */
export function lightUiTheme(): string {
  try {
    return isEmbedMode() && new URLSearchParams(window.location.search).get('ui') === 'compact'
      ? 'theme-white'
      : DEFAULT_UI_THEME;
  } catch {
    return DEFAULT_UI_THEME;
  }
}

// Keep a mounted editor in step with the site theme (top-bar switch, OS
// switch in system mode, the host's office:theme) for the page's lifetime;
// turning back to light restores the theme the editor mounted in.
if (typeof document !== 'undefined' && typeof MutationObserver !== 'undefined') {
  installEditorThemeFollow(lightUiTheme());
}
