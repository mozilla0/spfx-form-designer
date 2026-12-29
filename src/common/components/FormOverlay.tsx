import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { ContextualMenu, DefaultButton, IconButton, MessageBar, MessageBarType, Modal, Panel, PanelType, Spinner, SpinnerSize, Stack } from '@fluentui/react';
import { DisplayMode, FormMode, IFormDefinition } from '../model';
import { IFormRequest } from '../formUrl';
import { allowNextNavigation, fdLog } from '../interceptor';
import { SpService } from '../spService';
import { FieldValues, ICurrentUser, ISpField } from '../spTypes';
import { FormHost } from './FormHost';
import { t } from '../i18n';
import { ITheme, ThemeProvider } from '@fluentui/react';
import { ElevatedCreate } from '../elevated';
import { MembershipCheck, resolveForm } from '../variants';

/** Formularkonfiguration eines Inhaltstyps der Liste. */
export interface IListFormConfig {
  contentTypeId: string;
  definition: IFormDefinition;
}

export interface IFormOverlayProps {
  theme: ITheme;
  sp: SpService;
  listId: string;
  request: IFormRequest;
  configs: IListFormConfig[];
  currentUser: ICurrentUser;
  displayMode: Exclude<DisplayMode, 'page'>;
  cssWidth: string | undefined;
  onClose: (saved: boolean) => void;
  /** Query-Parameter für Vorbelegung und form.urlParams. */
  urlParams?: Record<string, string>;
  isMember: MembershipCheck;
  createElevated?: ElevatedCreate;
}

interface ILoaded {
  config: IListFormConfig;
  fields: ISpField[];
  values: FieldValues;
}

function sameCt(a: string, b: string): boolean {
  const x = a.toLowerCase();
  const y = b.toLowerCase();
  return x === y || x.indexOf(y) === 0 || y.indexOf(x) === 0;
}

function fallbackToPage(url: string): void {
  allowNextNavigation(url);
  window.location.href = url;
}

function dragOptions(): { moveMenuItemText: string; closeMenuItemText: string; menu: typeof ContextualMenu; dragHandleSelector: string } {
  return { moveMenuItemText: t('Verschieben'), closeMenuItemText: t('Schliessen'), menu: ContextualMenu, dragHandleSelector: '.fd-dialog-handle' };
}

/** Lädt und zeigt ein Formular im Panel oder Dialog über der Listenansicht. */
export const FormOverlay: React.FC<IFormOverlayProps> = (p) => {
  const [loaded, setLoaded] = React.useState<ILoaded | undefined>(undefined);
  const [error, setError] = React.useState<string>('');
  const [mode, setMode] = React.useState<FormMode>(p.request.mode);

  React.useEffect(() => {
    let alive = true;
    const load = async (): Promise<void> => {
      let config: IListFormConfig | undefined;
      const req = p.request;
      if (req.contentTypeId) {
        config = p.configs.filter((c) => sameCt(c.contentTypeId, req.contentTypeId as string))[0];
      } else if (p.configs.length === 1) {
        config = p.configs[0];
      } else if (req.itemId) {
        const item = await p.sp.get(`/_api/web/lists(guid'${p.listId}')/items(${req.itemId})?$select=ContentTypeId`);
        config = p.configs.filter((c) => sameCt(c.contentTypeId, String(item.ContentTypeId)))[0];
      } else {
        config = p.configs[0];
      }
      if (!config) {
        fdLog('Content type without a Form Designer form – falling back to SharePoint', req);
        fallbackToPage(req.url);
        return;
      }
      const fields = await p.sp.getFields(p.listId, config.contentTypeId);
      const values = req.itemId && req.mode !== 'new' ? await p.sp.getItem(p.listId, req.itemId, fields) : {};
      if (alive) {
        setLoaded({ config, fields, values });
      }
    };
    load().catch((e: Error) => alive && setError(e.message));
    return () => {
      alive = false;
    };
  }, []);

  const resolved = loaded ? resolveForm(loaded.config.definition, mode, p.urlParams, p.isMember) : undefined;

  const body = (
    <div style={{ minHeight: 200 }}>
      {!loaded && !error && <Spinner size={SpinnerSize.large} label={t('Formular wird geladen …')} styles={{ root: { padding: 40 } }} />}
      {error && (
        <Stack tokens={{ childrenGap: 12 }} styles={{ root: { padding: 20 } }}>
          <MessageBar messageBarType={MessageBarType.error}>{t('Das Formular konnte nicht geladen werden.')} {error}</MessageBar>
          <DefaultButton text={t('Als ganze Seite öffnen')} onClick={() => fallbackToPage(p.request.url)} styles={{ root: { alignSelf: 'flex-start' } }} />
        </Stack>
      )}
      {loaded && resolved && (
        <FormHost
          key={mode}
          definition={resolved.definition}
          notice={resolved.notice}
          fields={loaded.fields}
          mode={mode}
          initialValues={loaded.values}
          currentUser={p.currentUser}
          sp={p.sp}
          onSubmit={(values) => p.sp.saveItem(p.listId, mode === 'new' ? undefined : p.request.itemId, loaded.fields, values)}
          onSaved={() => p.onClose(true)}
          createElevated={p.createElevated}
          onCancel={() => p.onClose(false)}
          onRequestEdit={p.request.itemId ? () => setMode('edit') : undefined}
          urlParams={p.urlParams}
        />
      )}
    </div>
  );

  if (p.displayMode === 'dialog') {
    return (
      <Modal
        isOpen
        onDismiss={() => p.onClose(false)}
        dragOptions={dragOptions()}
        isBlocking
        styles={{
          main: {
            width: `min(${p.cssWidth || '720px'}, 95vw)`,
            maxWidth: '95vw',
            maxHeight: '90vh',
            minWidth: 320,
            resize: 'both',
            overflow: 'auto'
          },
          scrollableContent: { overflow: 'visible', maxHeight: 'none' }
        }}
      >
        <div className="fd-dialog-handle" style={{ display: 'flex', justifyContent: 'flex-end', padding: '4px 4px 0', cursor: 'move' }}>
          <IconButton iconProps={{ iconName: 'Cancel' }} ariaLabel={t('Schliessen')} title={t('Schliessen')} onClick={() => p.onClose(false)} />
        </div>
        {body}
      </Modal>
    );
  }

  return (
    <Panel
      isOpen
      type={PanelType.custom}
      customWidth={p.cssWidth ? `min(${p.cssWidth}, 100vw)` : '640px'}
      isLightDismiss={false}
      closeButtonAriaLabel={t('Schliessen')}
      onDismiss={() => p.onClose(false)}
      styles={{ content: { padding: 0 }, scrollableContent: { overflowY: 'auto' } }}
    >
      {body}
    </Panel>
  );
};

/** Öffnet ein Formular über der Seite. Nach dem Speichern wird die Listenansicht neu geladen. */
let overlayOpen = false;

/** true, solange ein Formular im Panel oder Dialog offen ist. */
export function isOverlayOpen(): boolean {
  return overlayOpen;
}

export function openFormOverlay(props: Omit<IFormOverlayProps, 'onClose'>): void {
  if (overlayOpen) {
    return;
  }
  overlayOpen = true;
  const host = document.createElement('div');
  host.setAttribute('data-form-designer-overlay', 'true');
  document.body.appendChild(host);
  const close = (saved: boolean): void => {
    overlayOpen = false;
    ReactDOM.unmountComponentAtNode(host);
    if (host.parentNode) {
      host.parentNode.removeChild(host);
    }
    if (saved) {
      window.location.reload();
    }
  };
  ReactDOM.render(<ThemeProvider theme={props.theme}><FormOverlay {...props} onClose={close} /></ThemeProvider>, host);
}
