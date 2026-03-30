import * as React from 'react';
import {
  Panel, PanelType,
  PrimaryButton, DefaultButton,
  TextField, Dropdown, IDropdownOption,
  MessageBar, MessageBarType, Stack, Label
} from '@fluentui/react';
import Editor, { loader } from '@monaco-editor/react';

// Import only the editor API without language workers
import * as monaco from 'monaco-editor/esm/vs/editor/editor.api';

// Disable web workers — run everything on the main thread (SPFx compat)
// eslint-disable-next-line @typescript-eslint/no-explicit-any
(self as any).MonacoEnvironment = {
  getWorker: () => undefined as unknown as Worker
};

// Use locally bundled Monaco instead of CDN (required for SPO CSP)
loader.config({ monaco });

export interface IRegisterDialogProps {
  hidden: boolean;
  isEditing: boolean;
  targetUrl: string;
  componentId: string;
  title: string;
  location: string;
  scope: string;
  properties: string;
  registrationType: string;
  registrationId: string;
  sequence: string;
  registering: boolean;
  error: string;
  onFieldChange: (field: string, value: string) => void;
  onRegister: () => void;
  onDismiss: () => void;
  scopeDisabled?: boolean;
}

const locationOptions: IDropdownOption[] = [
  { key: 'ClientSideExtension.ApplicationCustomizer', text: 'ApplicationCustomizer' },
  { key: 'ClientSideExtension.ListViewCommandSet', text: 'ListViewCommandSet' },
  { key: 'ClientSideExtension.ListViewCommandSet.CommandBar', text: 'ListViewCommandSet.CommandBar' },
  { key: 'ClientSideExtension.ListViewCommandSet.ContextMenu', text: 'ListViewCommandSet.ContextMenu' },
  { key: 'ClientSideExtension.ListViewCommandSet.FieldCustomizer', text: 'FieldCustomizer' },
  { key: 'ClientSideExtension.FormCustomizer', text: 'FormCustomizer' },
  { key: 'ClientSideExtension.SearchQueryModifier', text: 'SearchQueryModifier' }
];

const scopeOptions: IDropdownOption[] = [
  { key: 'Web', text: 'Web' },
  { key: 'Site', text: 'Site' }
];

const registrationTypeOptions: IDropdownOption[] = [
  { key: 'None', text: 'None' },
  { key: 'List', text: 'List' },
  { key: 'ContentType', text: 'Content Type' },
  { key: 'ProgId', text: 'ProgId' },
  { key: 'FileExtension', text: 'File Extension' }
];

const registrationIdOptions: IDropdownOption[] = [
  { key: '', text: '(none)' },
  { key: '100', text: '100 — Custom List' },
  { key: '101', text: '101 — Document Library' },
  { key: '104', text: '104 — Announcements' },
  { key: '106', text: '106 — Events / Calendar' },
  { key: '107', text: '107 — Tasks' },
  { key: '119', text: '119 — Site Pages' },
  { key: '171', text: '171 — Promoted Links' }
];

export default class RegisterDialog extends React.Component<IRegisterDialogProps> {
  public render(): React.ReactElement {
    const {
      hidden, isEditing, targetUrl, componentId, title, location, scope,
      properties, registrationType, registrationId, sequence,
      registering, error, onFieldChange, onRegister, onDismiss, scopeDisabled
    } = this.props;

    const showRegistrationFields = location.startsWith('ClientSideExtension.ListViewCommandSet')
      || location === 'ClientSideExtension.FormCustomizer';

    return (
      <Panel
        isOpen={!hidden}
        onDismiss={onDismiss}
        headerText={isEditing ? 'Edit Extension' : 'Register Extension'}
        type={PanelType.medium}
        isFooterAtBottom={true}
        onRenderFooterContent={() => (
          <Stack horizontal tokens={{ childrenGap: 8 }} styles={{ root: { paddingBottom: 16 } }}>
            <PrimaryButton
              text={isEditing ? 'Update' : 'Register'}
              onClick={onRegister}
              disabled={registering || !componentId}
            />
            <DefaultButton
              text="Cancel"
              onClick={onDismiss}
              disabled={registering}
            />
          </Stack>
        )}
      >
        <Label styles={{ root: { fontSize: 12, color: '#605e5c', marginBottom: 12 } }}>
          Target: {targetUrl}
        </Label>
        {error && (
          <MessageBar
            messageBarType={MessageBarType.error}
            onDismiss={() => onFieldChange('registerError', '')}
            dismissButtonAriaLabel="Close"
            styles={{ root: { marginBottom: 12 } }}
          >
            {error}
          </MessageBar>
        )}
        <Stack tokens={{ childrenGap: 12 }}>
          <TextField
            label="Title"
            value={title}
            onChange={(_, v) => onFieldChange('registerTitle', v || '')}
          />
          <TextField
            label="Component Id"
            value={componentId}
            onChange={(_, v) => onFieldChange('registerComponentId', v || '')}
          />
          <Dropdown
            label="Location"
            selectedKey={location}
            options={locationOptions}
            onChange={(_, opt) => opt && onFieldChange('registerLocation', opt.key as string)}
          />
          <Dropdown
            label="Scope"
            selectedKey={scope}
            options={scopeOptions}
            disabled={!!scopeDisabled}
            onChange={(_, opt) => opt && onFieldChange('registerScope', opt.key as string)}
          />
          {showRegistrationFields && (
            <>
              <Dropdown
                label="Registration Type"
                selectedKey={registrationType}
                options={registrationTypeOptions}
                onChange={(_, opt) => opt && onFieldChange('registerRegistrationType', opt.key as string)}
              />
              <Dropdown
                label="Registration Id"
                selectedKey={registrationId}
                options={registrationIdOptions}
                onChange={(_, opt) => opt && onFieldChange('registerRegistrationId', opt.key as string)}
              />
            </>
          )}
          <TextField
            label="Sequence"
            placeholder="e.g. 10000"
            value={sequence}
            onChange={(_, v) => onFieldChange('registerSequence', v || '')}
          />
          <div>
            <Label>Client Side Component Properties (JSON)</Label>
            <div style={{ border: '1px solid #605e5c', borderRadius: 2 }}>
              <Editor
                height="200px"
                language="json"
                value={properties}
                onChange={(v) => onFieldChange('registerProperties', v || '')}
                options={{
                  minimap: { enabled: false },
                  lineNumbers: 'off',
                  scrollBeyondLastLine: false,
                  fontSize: 13,
                  wordWrap: 'on',
                  automaticLayout: true,
                  folding: false,
                  glyphMargin: false,
                  tabSize: 2
                }}
              />
            </div>
          </div>
        </Stack>
      </Panel>
    );
  }
}
