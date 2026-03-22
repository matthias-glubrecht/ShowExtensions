import * as React from 'react';
import styles from './ExtensionsList.module.scss';
import type { IExtensionsListProps } from './IExtensionsListProps';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import * as JSZip from 'jszip';
import {
  Pivot, PivotItem,
  PrimaryButton, DefaultButton, IconButton,
  Dialog, DialogType, DialogFooter,
  TextField, Dropdown, IDropdownOption,
  VirtualizedComboBox, IComboBox, IComboBoxOption,
  ContextualMenu, IContextualMenuItem,
  Spinner, SpinnerSize, MessageBar, MessageBarType
} from '@fluentui/react';

interface IUserCustomAction {
  Id: string;
  Title: string;
  ClientSideComponentId: string;
  ClientSideComponentProperties: string;
  Location: string;
  Scope: string;
}

interface ICatalogExtension {
  title: string;
  id: string;
  extensionType: string;
  packageName: string;
}

interface IExtensionsListState {
  webActions: IUserCustomAction[];
  siteActions: IUserCustomAction[];
  catalogExtensions: ICatalogExtension[];
  loadingWeb: boolean;
  loadingSite: boolean;
  loadingCatalog: boolean;
  error: string;
  // Custom URLs for site selection
  customWebUrl: string;
  customSiteUrl: string;
  availableWebs: IComboBoxOption[];
  availableSites: IComboBoxOption[];
  // Register dialog
  showRegisterDialog: boolean;
  registerComponentId: string;
  registerTitle: string;
  registerLocation: string;
  registerScope: string;
  registerProperties: string;
  registerRegistrationType: string;
  registerRegistrationId: string;
  registerSequence: string;
  registering: boolean;
  registerError: string;
  // Status message
  statusMessage: string;
  statusType: MessageBarType;
  // Context menu
  contextMenuTarget: MouseEvent | null;
  contextMenuValue: string;
  // ComboBox filters
  webFilter: string;
  siteFilter: string;
}

export default class ExtensionsList extends React.Component<IExtensionsListProps, IExtensionsListState> {

  private _webComboRef = React.createRef<IComboBox>();
  private _siteComboRef = React.createRef<IComboBox>();

  constructor(props: IExtensionsListProps) {
    super(props);
    this.state = {
      webActions: [],
      siteActions: [],
      catalogExtensions: [],
      loadingWeb: true,
      loadingSite: true,
      loadingCatalog: true,
      error: '',
      customWebUrl: props.siteUrl,
      customSiteUrl: props.siteCollectionUrl,
      availableWebs: [{ key: props.siteUrl, text: props.siteUrl }],
      availableSites: [{ key: props.siteCollectionUrl, text: props.siteCollectionUrl }],
      showRegisterDialog: false,
      registerComponentId: '',
      registerTitle: '',
      registerLocation: 'ClientSideExtension.ApplicationCustomizer',
      registerScope: 'Web',
      registerProperties: '',
      registerRegistrationType: 'None',
      registerRegistrationId: '',
      registerSequence: '',
      registering: false,
      registerError: '',
      statusMessage: '',
      statusType: MessageBarType.success,
      contextMenuTarget: null,
      contextMenuValue: '',
      webFilter: '',
      siteFilter: ''
    };
  }

  public componentDidMount(): void {
    this._loadWebActions();
    this._loadSiteActions();
    this._loadCatalogExtensions();
    if (this.props.enableSiteSelection) {
      this._loadAvailableWebs();
      this._loadAvailableSites();
    }
  }

  private get _effectiveWebUrl(): string {
    return this.state.customWebUrl || this.props.siteUrl;
  }

  private get _effectiveSiteUrl(): string {
    return this.state.customSiteUrl || this.props.siteCollectionUrl;
  }

  // ─── Load available webs (subwebs of current site collection) ───
  private async _loadAvailableWebs(): Promise<void> {
    try {
      const response = await this.props.spHttpClient.get(
        `${this.props.siteCollectionUrl}/_api/web/webs?$select=Title,Url`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) return;
      const data = await response.json();
      const webs: IComboBoxOption[] = [
        { key: this.props.siteUrl, text: `${this.props.siteUrl} (current)` }
      ];
      for (const w of (data.value || [])) {
        if (w.Url !== this.props.siteUrl) {
          webs.push({ key: w.Url, text: `${w.Title} — ${w.Url}` });
        }
      }
      this.setState({ availableWebs: webs });
    } catch (err) {
      console.error('[ExtensionsList] Error loading webs:', err);
    }
  }

  // ─── Load available site collections via Search (paginated, 500 per batch) ───
  private async _loadAvailableSites(): Promise<void> {
    const batchSize = 500;
    const sites: IComboBoxOption[] = [];
    let startRow = 0;
    let totalRows = 0;

    try {
      do {
        const response = await this.props.spHttpClient.get(
          `${this.props.siteUrl}/_api/search/query?querytext='contentclass:STS_Site'&selectproperties='Title,Path'&rowlimit=${batchSize}&startrow=${startRow}&trimduplicates=false`,
          SPHttpClient.configurations.v1
        );
        if (!response.ok) break;
        const data = await response.json();
        const results = data?.PrimaryQueryResult?.RelevantResults;
        if (!results) break;

        totalRows = results.TotalRows || 0;
        const rows = results.Table?.Rows || [];
        for (const row of rows) {
          const cells: { Key: string; Value: string }[] = row.Cells || [];
          const title = cells.find((c: { Key: string }) => c.Key === 'Title')?.Value || '';
          const path = cells.find((c: { Key: string }) => c.Key === 'Path')?.Value || '';
          if (path) {
            const normalized = path.replace(/\/$/, '');
            const isCurrent = normalized === this.props.siteCollectionUrl.replace(/\/$/, '');
            sites.push({
              key: normalized,
              text: isCurrent ? `${title} — ${path} (current)` : `${title} — ${path}`
            });
          }
        }
        startRow += batchSize;
      } while (startRow < totalRows);

      if (sites.length > 0) {
        this.setState({ availableSites: sites });
      }
    } catch (err) {
      console.error('[ExtensionsList] Error loading sites via search:', err);
    }
  }

  // ─── Load UserCustomActions at Web scope ───
  private async _loadWebActions(): Promise<void> {
    try {
      const response = await this.props.spHttpClient.get(
        `${this._effectiveWebUrl}/_api/web/UserCustomActions?$filter=Location eq 'ClientSideExtension.ApplicationCustomizer' or startswith(Location,'ClientSideExtension.')`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) throw new Error(`Web UserCustomActions: ${response.status}`);
      const data = await response.json();
      const actions: IUserCustomAction[] = (data.value || []).map(
        (a: { Id: string; Title: string; ClientSideComponentId: string; ClientSideComponentProperties: string; Location: string }) => ({
          Id: a.Id,
          Title: a.Title || '',
          ClientSideComponentId: a.ClientSideComponentId || '',
          ClientSideComponentProperties: a.ClientSideComponentProperties || '',
          Location: a.Location || '',
          Scope: 'Web'
        })
      );
      this.setState({ webActions: actions, loadingWeb: false });
    } catch (err) {
      console.error('[ExtensionsList] Error loading web actions:', err);
      this.setState({ webActions: [], loadingWeb: false, statusMessage: `Failed to load web extensions: ${(err as Error).message}`, statusType: MessageBarType.error });
    }
  }

  // ─── Load UserCustomActions at Site scope ───
  private async _loadSiteActions(): Promise<void> {
    try {
      const response = await this.props.spHttpClient.get(
        `${this._effectiveSiteUrl}/_api/site/UserCustomActions?$filter=Location eq 'ClientSideExtension.ApplicationCustomizer' or startswith(Location,'ClientSideExtension.')`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) throw new Error(`Site UserCustomActions: ${response.status}`);
      const data = await response.json();
      const actions: IUserCustomAction[] = (data.value || []).map(
        (a: { Id: string; Title: string; ClientSideComponentId: string; ClientSideComponentProperties: string; Location: string }) => ({
          Id: a.Id,
          Title: a.Title || '',
          ClientSideComponentId: a.ClientSideComponentId || '',
          ClientSideComponentProperties: a.ClientSideComponentProperties || '',
          Location: a.Location || '',
          Scope: 'Site'
        })
      );
      this.setState({ siteActions: actions, loadingSite: false });
    } catch (err) {
      console.error('[ExtensionsList] Error loading site actions:', err);
      this.setState({ siteActions: [], loadingSite: false, statusMessage: `Failed to load site extensions: ${(err as Error).message}`, statusType: MessageBarType.error });
    }
  }

  // ─── Load extensions from App Catalog .sppkg files ───
  private async _loadCatalogExtensions(): Promise<void> {
    try {
      const settingsResponse = await this.props.spHttpClient.get(
        `${this.props.siteUrl}/_api/SP_TenantSettings_Current`,
        SPHttpClient.configurations.v1
      );
      if (!settingsResponse.ok) throw new Error(`Tenant settings: ${settingsResponse.status}`);

      const settings = await settingsResponse.json();
      const appCatalogUrl: string = settings.CorporateCatalogUrl;
      if (!appCatalogUrl) throw new Error('No App Catalog URL found.');

      const filesResponse = await this.props.spHttpClient.get(
        `${appCatalogUrl}/_api/web/lists/getByTitle('Apps for SharePoint')/items?$select=Title,File/ServerRelativeUrl&$expand=File`,
        SPHttpClient.configurations.v1
      );
      if (!filesResponse.ok) throw new Error(`App Catalog items: ${filesResponse.status}`);

      const filesData = await filesResponse.json();
      const items: { Title?: string; File?: { ServerRelativeUrl?: string } }[] = filesData.value || [];
      const extensions: ICatalogExtension[] = [];

      for (const item of items) {
        const fileUrl = item.File?.ServerRelativeUrl;
        if (!fileUrl) continue;
        try {
          const fileResponse = await this.props.spHttpClient.get(
            `${appCatalogUrl}/_api/web/getfilebyserverrelativeurl('${encodeURIComponent(fileUrl)}')/$value`,
            SPHttpClient.configurations.v1
          );
          if (!fileResponse.ok) continue;

          const arrayBuffer = await fileResponse.arrayBuffer();
          const zip = await JSZip.loadAsync(arrayBuffer);
          const allFiles = Object.keys(zip.files);
          const extensionFiles = allFiles.filter(name => /Extension_[0-9a-f-]+\.xml$/i.test(name));

          for (const extFileName of extensionFiles) {
            const match = extFileName.match(/Extension_([0-9a-f-]+)\.xml$/i);
            const componentId = match ? match[1] : '';
            let title = '';
            let extensionType = '';
            try {
              const xmlContent = await zip.files[extFileName].async('text');
              const nameMatch = xmlContent.match(/Name="([^"]*)"/);
              title = nameMatch ? nameMatch[1] : '';
              const manifestMatch = xmlContent.match(/ComponentManifest="([^"]*)"/);
              if (manifestMatch) {
                const decoded = manifestMatch[1]
                  .replace(/&quot;/g, '"').replace(/&amp;/g, '&')
                  .replace(/&lt;/g, '<').replace(/&gt;/g, '>');
                try {
                  const manifest = JSON.parse(decoded);
                  extensionType = manifest.extensionType || '';
                } catch { /* skip */ }
              }
            } catch { /* skip */ }
            extensions.push({
              title: title || item.Title || 'Untitled',
              id: componentId,
              extensionType,
              packageName: item.Title || fileUrl.split('/').pop() || ''
            });
          }
        } catch { /* skip package */ }
      }
      this.setState({ catalogExtensions: extensions, loadingCatalog: false });
    } catch (err) {
      console.error('[ExtensionsList] Error loading catalog extensions:', err);
      this.setState({ loadingCatalog: false, error: (err as Error).message || 'Failed to load catalog' });
    }
  }

  // ─── Remove a UserCustomAction ───
  private async _removeAction(actionId: string, scope: 'Web' | 'Site'): Promise<void> {
    const baseUrl = scope === 'Web' ? this._effectiveWebUrl : this._effectiveSiteUrl;
    const endpoint = scope === 'Web'
      ? `${baseUrl}/_api/web/UserCustomActions('${actionId}')`
      : `${baseUrl}/_api/site/UserCustomActions('${actionId}')`;

    const options: ISPHttpClientOptions = {
      headers: {
        'X-HTTP-Method': 'DELETE',
        'If-Match': '*'
      }
    };

    try {
      const response = await this.props.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, options);
      if (!response.ok) throw new Error(`Delete failed: ${response.status}`);

      this.setState({
        statusMessage: `Removed custom action successfully.`,
        statusType: MessageBarType.success
      });

      // Reload the affected list
      if (scope === 'Web') {
        this.setState({ loadingWeb: true });
        await this._loadWebActions();
      } else {
        this.setState({ loadingSite: true });
        await this._loadSiteActions();
      }
    } catch (err) {
      this.setState({
        statusMessage: `Failed to remove: ${(err as Error).message}`,
        statusType: MessageBarType.error
      });
    }
  }

  // ─── Register a UserCustomAction ───
  private async _registerAction(): Promise<void> {
    const {
      registerComponentId, registerTitle, registerLocation, registerScope,
      registerProperties, registerRegistrationType, registerRegistrationId, registerSequence
    } = this.state;
    this.setState({ registering: true });

    const baseUrl = registerScope === 'Web' ? this._effectiveWebUrl : this._effectiveSiteUrl;
    const endpoint = registerScope === 'Web'
      ? `${baseUrl}/_api/web/UserCustomActions`
      : `${baseUrl}/_api/site/UserCustomActions`;

    const body: Record<string, string | number> = {
      Title: registerTitle,
      Location: registerLocation,
      ClientSideComponentId: registerComponentId
    };
    if (registerProperties) {
      body.ClientSideComponentProperties = registerProperties;
    }
    if (registerRegistrationType && registerRegistrationType !== 'None') {
      const regTypeMap: Record<string, number> = { 'List': 1, 'ContentType': 2, 'ProgId': 3, 'FileExtension': 4 };
      body.RegistrationType = regTypeMap[registerRegistrationType] || 0;
      if (registerRegistrationId) {
        body.RegistrationId = registerRegistrationId;
      }
    }
    if (registerSequence) {
      body.Sequence = parseInt(registerSequence, 10) || 0;
    }

    const options: ISPHttpClientOptions = {
      body: JSON.stringify(body)
    };

    try {
      const response = await this.props.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, options);
      if (!response.ok) {
        const errBody = await response.text();
        throw new Error(`${response.status}: ${errBody}`);
      }

      this.setState({
        showRegisterDialog: false,
        registering: false,
        registerError: '',
        statusMessage: 'Extension registered successfully.',
        statusType: MessageBarType.success
      });

      // Reload the affected scope
      if (registerScope === 'Web') {
        this.setState({ loadingWeb: true });
        await this._loadWebActions();
      } else {
        this.setState({ loadingSite: true });
        await this._loadSiteActions();
      }
    } catch (err) {
      this.setState({
        registering: false,
        registerError: `Registration failed: ${(err as Error).message}`
      });
    }
  }

  private _openRegisterDialog(componentId?: string, title?: string, extensionType?: string): void {
    let location = 'ClientSideExtension.ApplicationCustomizer';
    if (extensionType === 'ListViewCommandSet') location = 'ClientSideExtension.ListViewCommandSet';
    else if (extensionType === 'FieldCustomizer') location = 'ClientSideExtension.ListViewCommandSet.FieldCustomizer';

    this.setState({
      showRegisterDialog: true,
      registerComponentId: componentId || '',
      registerTitle: title || '',
      registerLocation: location,
      registerScope: 'Web',
      registerProperties: '',
      registerRegistrationType: (extensionType === 'ListViewCommandSet' || extensionType === 'FieldCustomizer') ? 'List' : 'None',
      registerRegistrationId: '',
      registerSequence: '',
      registering: false,
      registerError: ''
    });
  }

  // ─── Render ───
  public render(): React.ReactElement<IExtensionsListProps> {
    const { statusMessage, statusType } = this.state;

    return (
      <div className={styles.extensionsList}>
        <h2>Extensions Manager</h2>
        {statusMessage && (
          <MessageBar
            messageBarType={statusType}
            onDismiss={() => this.setState({ statusMessage: '' })}
            dismissButtonAriaLabel="Close"
          >
            {statusMessage}
          </MessageBar>
        )}
        <Pivot>
          <PivotItem headerText="Web Extensions">
            {this.props.enableSiteSelection && (
              <div className={styles.urlPicker}>
                <VirtualizedComboBox
                  componentRef={this._webComboRef}
                  label="Web"
                  selectedKey={this.state.customWebUrl}
                  options={this.state.webFilter
                    ? this.state.availableWebs.filter(o => o.text.toLowerCase().indexOf(this.state.webFilter.toLowerCase()) >= 0)
                    : this.state.availableWebs}
                  allowFreeform={true}
                  autoComplete="off"
                  onInputValueChange={(text) => {
                    this.setState({ webFilter: text || '' });
                    if (text) this._webComboRef.current?.focus(true);
                  }}
                  onChange={(_, opt, _idx, value) => {
                    const url = opt ? (opt.key as string) : (value || '');
                    this.setState({ customWebUrl: url, loadingWeb: true, webFilter: '' }, () => this._loadWebActions());
                  }}
                  styles={{ root: { flex: 1 } }}
                />
              </div>
            )}
            {this._renderActionsTab('Web')}
          </PivotItem>
          <PivotItem headerText="Site Extensions">
            {this.props.enableSiteSelection && (
              <div className={styles.urlPicker}>
                <VirtualizedComboBox
                  componentRef={this._siteComboRef}
                  label="Site Collection"
                  selectedKey={this.state.customSiteUrl}
                  options={this.state.siteFilter
                    ? this.state.availableSites.filter(o => o.text.toLowerCase().indexOf(this.state.siteFilter.toLowerCase()) >= 0)
                    : this.state.availableSites}
                  allowFreeform={true}
                  autoComplete="off"
                  onInputValueChange={(text) => {
                    this.setState({ siteFilter: text || '' });
                    if (text) this._siteComboRef.current?.focus(true);
                  }}
                  onChange={(_, opt, _idx, value) => {
                    const url = opt ? (opt.key as string) : (value || '');
                    this.setState({ customSiteUrl: url, loadingSite: true, siteFilter: '' }, () => this._loadSiteActions());
                  }}
                  styles={{ root: { flex: 1 } }}
                />
              </div>
            )}
            {this._renderActionsTab('Site')}
          </PivotItem>
          <PivotItem headerText="App Catalog">
            {this._renderCatalogTab()}
          </PivotItem>
        </Pivot>
        {this._renderRegisterDialog()}
        {this._renderContextMenu()}
      </div>
    );
  }

  private _renderContextMenu(): React.ReactElement | null {
    const { contextMenuTarget, contextMenuValue } = this.state;
    if (!contextMenuTarget) return null;

    const items: IContextualMenuItem[] = [
      {
        key: 'copy',
        text: 'Copy properties',
        iconProps: { iconName: 'Copy' },
        onClick: () => {
          navigator.clipboard.writeText(contextMenuValue).then(
            () => this.setState({ statusMessage: 'Properties copied to clipboard.', statusType: MessageBarType.success }),
            () => this.setState({ statusMessage: 'Failed to copy to clipboard.', statusType: MessageBarType.error })
          );
        }
      }
    ];

    return (
      <ContextualMenu
        items={items}
        target={contextMenuTarget}
        onDismiss={() => this.setState({ contextMenuTarget: null, contextMenuValue: '' })}
      />
    );
  }

  private _renderActionsTab(scope: 'Web' | 'Site'): React.ReactElement {
    const loading = scope === 'Web' ? this.state.loadingWeb : this.state.loadingSite;
    const actions = scope === 'Web' ? this.state.webActions : this.state.siteActions;

    if (loading) {
      return <Spinner size={SpinnerSize.medium} label={`Loading ${scope.toLowerCase()} extensions...`} />;
    }

    if (actions.length === 0) {
      return <p>No extensions registered at {scope.toLowerCase()} level.</p>;
    }

    return (
      <table className={styles.extensionsTable}>
        <thead>
          <tr>
            <th>Title</th>
            <th>Component Id</th>
            <th>Location</th>
            <th>Properties</th>
            <th />
          </tr>
        </thead>
        <tbody>
          {actions.map(action => (
            <tr key={action.Id}>
              <td>{action.Title}</td>
              <td>{action.ClientSideComponentId}</td>
              <td>{action.Location}</td>
              <td
                className={styles.propsCell}
                onContextMenu={(e) => {
                  e.preventDefault();
                  this.setState({ contextMenuTarget: e.nativeEvent, contextMenuValue: action.ClientSideComponentProperties || '' });
                }}
              >{action.ClientSideComponentProperties}</td>
              <td>
                <IconButton
                  iconProps={{ iconName: 'Delete' }}
                  title="Remove"
                  ariaLabel="Remove extension"
                  onClick={() => { this._removeAction(action.Id, scope).catch(console.error); }}
                />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  private _renderCatalogTab(): React.ReactElement {
    const { catalogExtensions, loadingCatalog } = this.state;

    if (loadingCatalog) {
      return <Spinner size={SpinnerSize.medium} label="Loading App Catalog extensions..." />;
    }

    if (catalogExtensions.length === 0) {
      return <p>No extensions found in the App Catalog.</p>;
    }

    return (
      <table className={styles.extensionsTable}>
        <thead>
          <tr>
            <th>Name</th>
            <th>Type</th>
            <th>Id</th>
            <th>Package</th>
            <th />
          </tr>
        </thead>
        <tbody>
          {catalogExtensions.map((ext, idx) => (
            <tr key={idx}>
              <td>{ext.title}</td>
              <td>{ext.extensionType}</td>
              <td>{ext.id}</td>
              <td>{ext.packageName}</td>
              <td>
                <IconButton
                  iconProps={{ iconName: 'Add' }}
                  title="Register"
                  ariaLabel="Register extension"
                  onClick={() => this._openRegisterDialog(ext.id, ext.title, ext.extensionType)}
                />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    );
  }

  private _renderRegisterDialog(): React.ReactElement {
    const {
      showRegisterDialog, registerComponentId, registerTitle,
      registerLocation, registerScope, registerProperties, registering,
      registerRegistrationType, registerRegistrationId, registerSequence,
      registerError
    } = this.state;

    const targetUrl = registerScope === 'Web' ? this._effectiveWebUrl : this._effectiveSiteUrl;

    const locationOptions: IDropdownOption[] = [
      { key: 'ClientSideExtension.ApplicationCustomizer', text: 'ApplicationCustomizer' },
      { key: 'ClientSideExtension.ListViewCommandSet', text: 'ListViewCommandSet' },
      { key: 'ClientSideExtension.ListViewCommandSet.FieldCustomizer', text: 'FieldCustomizer' }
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

    const showRegistrationFields = registerLocation === 'ClientSideExtension.ListViewCommandSet'
      || registerLocation === 'ClientSideExtension.ListViewCommandSet.FieldCustomizer';

    return (
      <Dialog
        hidden={!showRegisterDialog}
        onDismiss={() => this.setState({ showRegisterDialog: false })}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Register Extension',
          subText: `Target: ${targetUrl}`
        }}
        modalProps={{ isBlocking: true }}
        minWidth={480}
      >
        {registerError && (
          <MessageBar
            messageBarType={MessageBarType.error}
            onDismiss={() => this.setState({ registerError: '' })}
            dismissButtonAriaLabel="Close"
          >
            {registerError}
          </MessageBar>
        )}
        <TextField
          label="Title"
          value={registerTitle}
          onChange={(_, v) => this.setState({ registerTitle: v || '' })}
        />
        <TextField
          label="Component Id"
          value={registerComponentId}
          onChange={(_, v) => this.setState({ registerComponentId: v || '' })}
        />
        <Dropdown
          label="Location"
          selectedKey={registerLocation}
          options={locationOptions}
          onChange={(_, opt) => opt && this.setState({ registerLocation: opt.key as string })}
        />
        <Dropdown
          label="Scope"
          selectedKey={registerScope}
          options={scopeOptions}
          onChange={(_, opt) => opt && this.setState({ registerScope: opt.key as string })}
        />
        {showRegistrationFields && (
          <>
            <Dropdown
              label="Registration Type"
              selectedKey={registerRegistrationType}
              options={registrationTypeOptions}
              onChange={(_, opt) => opt && this.setState({ registerRegistrationType: opt.key as string })}
            />
            <TextField
              label="Registration Id"
              placeholder="e.g. 100 (GenericList), 101 (DocumentLibrary)"
              value={registerRegistrationId}
              onChange={(_, v) => this.setState({ registerRegistrationId: v || '' })}
            />
          </>
        )}
        <TextField
          label="Sequence"
          placeholder="e.g. 10000"
          value={registerSequence}
          onChange={(_, v) => this.setState({ registerSequence: v || '' })}
        />
        <TextField
          label="Client Side Component Properties (JSON)"
          multiline rows={3}
          value={registerProperties}
          onChange={(_, v) => this.setState({ registerProperties: v || '' })}
        />
        <DialogFooter>
          <PrimaryButton
            text="Register"
            onClick={() => { this._registerAction().catch(console.error); }}
            disabled={registering || !registerComponentId}
          />
          <DefaultButton
            text="Cancel"
            onClick={() => this.setState({ showRegisterDialog: false })}
            disabled={registering}
          />
        </DialogFooter>
      </Dialog>
    );
  }
}
