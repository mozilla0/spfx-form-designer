import { createTheme, IPalette, ISemanticColors, IStackProps, ITextProps, ITheme, PartialTheme } from '@fluentui/react';
import { IReadonlyTheme, ThemeProvider as SpThemeProvider } from '@microsoft/sp-component-base';
import { ServiceScope } from '@microsoft/sp-core-library';

/** Macht aus dem SharePoint-Theme (Website oder Abschnitt) ein Fluent-UI-Theme. */
export function toFluentTheme(theme: IReadonlyTheme | undefined): ITheme {
  if (!theme) {
    return createTheme();
  }
  const { palette, semanticColors, isInverted } = theme;
  return createTheme({ palette, semanticColors, isInverted } as PartialTheme);
}

/** Theme der Website für Erweiterungen (Form Customizer, Panel), die keinen Abschnitt kennen. */
export function readPageTheme(scope: ServiceScope): ITheme {
  try {
    const theme = scope.consume(SpThemeProvider.serviceKey).tryGetTheme();
    if (theme) {
      return toFluentTheme(theme);
    }
  } catch {
    // Dienst nicht verfügbar: auf die Theme-Tokens der Seite ausweichen.
  }
  const state = (window as unknown as { __themeState__?: { theme?: Partial<IPalette> } }).__themeState__;
  return state && state.theme ? createTheme({ palette: state.theme }) : createTheme();
}

/** CSS-Variablen für FormDesigner.module.scss, damit auch Abschnittshintergründe wirken. */
export function themeVariables(theme: ITheme): React.CSSProperties {
  const s: ISemanticColors = theme.semanticColors;
  const p = theme.palette;
  return {
    '--fd-surface': s.bodyBackground,
    '--fd-canvas': s.bodyStandoutBackground,
    '--fd-text': s.bodyText,
    '--fd-subtext': s.bodySubtext,
    '--fd-divider': s.bodyDivider,
    '--fd-border': s.bodySubtext,
    '--fd-input': s.inputBackground,
    '--fd-input-text': s.inputText,
    '--fd-hover': s.listItemBackgroundHovered,
    '--fd-primary': p.themePrimary,
    '--fd-on-primary': p.white,
    '--fd-selected': s.bodyStandoutBackground,
    '--fd-link': s.link,
    '--fd-error': s.errorText,
    '--fd-error-bg': s.errorBackground,
    '--fd-success-bg': s.successBackground,
    '--fd-warning-bg': s.warningBackground,
    '--fd-message-text': s.messageText
  } as React.CSSProperties;
}

/** Nebentext in der Farbe des Themes. */
export const subtext: ITextProps['styles'] = (_p, theme) => ({ root: { color: theme.semanticColors.bodySubtext, display: 'block' } });
/** Nebentext mit Abstand nach oben, z. B. unter einem Eingabefeld. */
export const subtextBelow: ITextProps['styles'] = (_p, theme) => ({ root: { color: theme.semanticColors.bodySubtext, display: 'block', marginTop: 4 } });
export const errorText: ITextProps['styles'] = (_p, theme) => ({ root: { color: theme.semanticColors.errorText, display: 'block', marginTop: 4 } });
export const footerBar: IStackProps['styles'] = (_p, theme) => ({ root: { borderTop: `1px solid ${theme.semanticColors.bodyDivider}`, paddingTop: 16 } });
