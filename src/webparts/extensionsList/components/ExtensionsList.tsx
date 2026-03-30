import * as React from 'react';
import styles from './ExtensionsList.module.scss';
import type { IExtensionsListProps } from './IExtensionsListProps';
import type { IExtensionsListState } from './IExtensionsListState';
import type { IUserCustomAction } from './IUserCustomAction';
import type { ICatalogExtension } from './ICatalogExtension';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import * as JSZip from 'jszip';
import {
  Pivot, PivotItem,
  Dropdown, IDropdownOption,
  IconButton,
  MessageBar, MessageBarType
} from '@fluentui/react';
import ActionsTab from './ActionsTab';
import CatalogTab from './CatalogTab';
import RegisterDialog from './RegisterDialog';
import WebTree from './WebTree';

export default class ExtensionsList extends React.Component<IExtensionsListProps, IExtensionsListState> {

  constructor(props: IExtensionsListProps) {
    super(props);
    this.state = {
      webActions: [],
      siteActions: [],
      catalogExtensions: [],
      loadingWeb: false,
      loadingSite: true,
      loadingCatalog: true,
      error: '',
      customWebUrl: props.siteUrl,
      customSiteUrl: props.siteCollectionUrl,
      availableSites: [{ key: props.siteCollectionUrl, text: props.siteCollectionUrl }],
      showRegisterDialog: false,
      editActionId: '',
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
      activeTab: 'Site'
    };
  }

  public componentDidMount(): void {
    this._loadSiteActions().catch(console.error);
    this._loadCatalogExtensions().catch(console.error);
    if (this.props.enableSiteSelection) {
      this._loadAvailableSites().catch(console.error);
    }
  }

  private get _effectiveWebUrl(): string {
    return this.state.customWebUrl || this.props.siteUrl;
  }

  private get _effectiveSiteUrl(): string {
    return this.state.customSiteUrl || this.props.siteCollectionUrl;
  }

  // ─── Load available site collections via Search (paginated, 500 per batch) ───
  private async _loadAvailableSites(): Promise<void> {
    const batchSize = 500;
    const sites: IDropdownOption[] = [];
    let startRow = 0;
    let totalRows = 0;
    const currentHost = new URL(this.props.siteUrl).host;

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
            try {
              if (new URL(path).host !== currentHost) continue;
            } catch { continue; }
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
        `${this._effectiveWebUrl}/_api/web/UserCustomActions`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) throw new Error(`Web UserCustomActions: ${response.status}`);
      const data = await response.json();
      const actions: IUserCustomAction[] = (data.value || [])
        .filter((a: { Location: string }) => a.Location && a.Location.indexOf('ClientSideExtension.') === 0)
        .map(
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
        `${this._effectiveSiteUrl}/_api/site/UserCustomActions`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) throw new Error(`Site UserCustomActions: ${response.status}`);
      const data = await response.json();
      const actions: IUserCustomAction[] = (data.value || [])
        .filter((a: { Location: string }) => a.Location && a.Location.indexOf('ClientSideExtension.') === 0)
        .map(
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
    const { editActionId } = this.state;
    const endpoint = editActionId
      ? (registerScope === 'Web'
        ? `${baseUrl}/_api/web/UserCustomActions('${editActionId}')`
        : `${baseUrl}/_api/site/UserCustomActions('${editActionId}')`)
      : (registerScope === 'Web'
        ? `${baseUrl}/_api/web/UserCustomActions`
        : `${baseUrl}/_api/site/UserCustomActions`);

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
      headers: editActionId ? { 'X-HTTP-Method': 'MERGE', 'If-Match': '*' } : {},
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
        editActionId: '',
        registering: false,
        registerError: '',
        statusMessage: editActionId ? 'Extension updated successfully.' : 'Extension registered successfully.',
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
    const locationMap: Record<string, string> = {
      'ApplicationCustomizer': 'ClientSideExtension.ApplicationCustomizer',
      'ListViewCommandSet': 'ClientSideExtension.ListViewCommandSet',
      'FieldCustomizer': 'ClientSideExtension.ListViewCommandSet.FieldCustomizer',
      'FormCustomizer': 'ClientSideExtension.FormCustomizer',
      'SearchQueryModifier': 'ClientSideExtension.SearchQueryModifier'
    };
    const location = (extensionType && locationMap[extensionType]) || 'ClientSideExtension.ApplicationCustomizer';
    const needsRegistration = location.startsWith('ClientSideExtension.ListViewCommandSet')
      || location === 'ClientSideExtension.FormCustomizer';

    this.setState({
      showRegisterDialog: true,
      editActionId: '',
      registerComponentId: componentId || '',
      registerTitle: title || '',
      registerLocation: location,
      registerScope: 'Web',
      registerProperties: '',
      registerRegistrationType: needsRegistration ? 'List' : 'None',
      registerRegistrationId: '',
      registerSequence: '',
      registering: false,
      registerError: ''
    });
  }

  private _openEditDialog(action: IUserCustomAction): void {
    this.setState({
      showRegisterDialog: true,
      editActionId: action.Id,
      registerComponentId: action.ClientSideComponentId,
      registerTitle: action.Title,
      registerLocation: action.Location,
      registerScope: action.Scope,
      registerProperties: action.ClientSideComponentProperties,
      registerRegistrationType: 'None',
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
        <Pivot
          defaultSelectedKey="Site"
          onLinkClick={(item) => {
            const key = item?.props.itemKey || '';
            this.setState({ activeTab: key, statusMessage: '' });
            if (key === 'Web' && this.state.customWebUrl && this.state.webActions.length === 0 && !this.state.loadingWeb) {
              this.setState({ loadingWeb: true }, () => this._loadWebActions().catch(console.error));
            }
          }}
        >
          <PivotItem headerText="Web Extensions" itemKey="Web">
            <div className={styles.webTabLayout}>
              <div className={styles.webTreePane}>
                <WebTree
                  spHttpClient={this.props.spHttpClient}
                  rootUrl={this._effectiveSiteUrl}
                  selectedUrl={this.state.customWebUrl}
                  onSelect={(url) => {
                    this.setState({
                      customWebUrl: url,
                      loadingWeb: true,
                      statusMessage: ''
                    }, () => this._loadWebActions().catch(console.error));
                  }}
                />
                <IconButton
                  iconProps={{ iconName: 'NavigateExternalInline' }}
                  title="Open in browser"
                  ariaLabel="Open web URL in browser"
                  onClick={() => window.open(this._effectiveWebUrl, '_blank', 'noopener,width=1280,height=800')}
                  styles={{ root: { marginTop: 8 } }}
                />
              </div>
              <div className={styles.webExtensionsPane}>
                <ActionsTab
                  scope="Web"
                  loading={this.state.loadingWeb}
                  actions={this.state.webActions}
                  onRemove={(actionId, scope) => { this._removeAction(actionId, scope).catch(console.error); }}              onEdit={(action) => this._openEditDialog(action)}                  onStatusChange={(message, type) => this.setState({ statusMessage: message, statusType: type })}
                />
              </div>
            </div>
          </PivotItem>
          <PivotItem headerText="Site Extensions" itemKey="Site">
            {this.props.enableSiteSelection && (
              <div className={styles.urlPicker}>
                <Dropdown
                  label="Site Collection"
                  selectedKey={this.state.customSiteUrl}
                  options={this.state.availableSites}
                  onChange={(_, opt) => {
                    if (!opt || (opt.key as string) === this.state.customSiteUrl) return;
                    const url = opt.key as string;
                    this.setState({
                      customSiteUrl: url,
                      customWebUrl: url,
                      loadingSite: true,
                      webActions: [],
                      loadingWeb: false,
                      statusMessage: ''
                    }, () => {
                      this._loadSiteActions().catch(console.error);
                    });
                  }}
                  styles={{ root: { flex: 1 } }}
                />
                <IconButton
                  iconProps={{ iconName: 'NavigateExternalInline' }}
                  title="Open in browser"
                  ariaLabel="Open site collection URL in browser"
                  onClick={() => window.open(this._effectiveSiteUrl, '_blank', 'noopener,width=1280,height=800')}
                />
              </div>
            )}
            <ActionsTab
              scope="Site"
              loading={this.state.loadingSite}
              actions={this.state.siteActions}
              onRemove={(actionId, scope) => { this._removeAction(actionId, scope).catch(console.error); }}
              onEdit={(action) => this._openEditDialog(action)}
              onStatusChange={(message, type) => this.setState({ statusMessage: message, statusType: type })}
            />
          </PivotItem>
          <PivotItem headerText="App Catalog" itemKey="Catalog">
            <CatalogTab
              extensions={this.state.catalogExtensions}
              loading={this.state.loadingCatalog}
              onRegister={(componentId, title, extensionType) => this._openRegisterDialog(componentId, title, extensionType)}
            />
          </PivotItem>
        </Pivot>
        <RegisterDialog
          hidden={!this.state.showRegisterDialog}
          isEditing={!!this.state.editActionId}
          scopeDisabled={!!this.state.editActionId}
          targetUrl={this.state.registerScope === 'Web' ? this._effectiveWebUrl : this._effectiveSiteUrl}
          componentId={this.state.registerComponentId}
          title={this.state.registerTitle}
          location={this.state.registerLocation}
          scope={this.state.registerScope}
          properties={this.state.registerProperties}
          registrationType={this.state.registerRegistrationType}
          registrationId={this.state.registerRegistrationId}
          sequence={this.state.registerSequence}
          registering={this.state.registering}
          error={this.state.registerError}
          onFieldChange={(field, value) => this.setState({ [field]: value } as unknown as Pick<IExtensionsListState, keyof IExtensionsListState>)}
          onRegister={() => { this._registerAction().catch(console.error); }}
          onDismiss={() => this.setState({ showRegisterDialog: false })}
        />
      </div>
    );
  }
}
