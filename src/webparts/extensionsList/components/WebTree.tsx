import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import { Icon, Label } from '@fluentui/react';
import styles from './ExtensionsList.module.scss';

export interface IWebTreeProps {
  spHttpClient: SPHttpClient;
  rootUrl: string;
  selectedUrl: string;
  onSelect: (url: string) => void;
}

interface IWebNode {
  url: string;
  title: string;
  serverRelativeUrl: string;
  children?: IWebNode[];
  loading: boolean;
  expanded: boolean;
}

interface IWebTreeState {
  root: IWebNode;
}

export default class WebTree extends React.Component<IWebTreeProps, IWebTreeState> {
  constructor(props: IWebTreeProps) {
    super(props);
    this.state = {
      root: {
        url: props.rootUrl,
        title: '/',
        serverRelativeUrl: '/',
        loading: false,
        expanded: false
      }
    };
  }

  public componentDidMount(): void {
    this._loadRootInfo().catch(console.error);
  }

  public componentDidUpdate(prevProps: IWebTreeProps): void {
    if (prevProps.rootUrl !== this.props.rootUrl) {
      const newRoot: IWebNode = {
        url: this.props.rootUrl,
        title: '/',
        serverRelativeUrl: '/',
        loading: false,
        expanded: false
      };
      this.setState({ root: newRoot }, () => {
        this._loadRootInfo().catch(console.error);
      });
    }
  }

  private async _loadRootInfo(): Promise<void> {
    try {
      const response = await this.props.spHttpClient.get(
        `${this.props.rootUrl}/_api/web?$select=Title,ServerRelativeUrl`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) return;
      const data = await response.json();
      this._updateNode(this.props.rootUrl, {
        title: data.Title || '/',
        serverRelativeUrl: data.ServerRelativeUrl || '/'
      });
      this._loadChildren(this.state.root).catch(console.error);
    } catch {
      this._loadChildren(this.state.root).catch(console.error);
    }
  }

  private async _loadChildren(node: IWebNode): Promise<void> {
    if (node.children !== undefined) return;

    this._updateNode(node.url, { loading: true });

    try {
      const response = await this.props.spHttpClient.get(
        `${node.url}/_api/web/webs?$select=Title,Url,ServerRelativeUrl`,
        SPHttpClient.configurations.v1
      );
      if (!response.ok) {
        this._updateNode(node.url, { loading: false, children: [] });
        return;
      }
      const data = await response.json();
      const children: IWebNode[] = (data.value || []).map(
        (w: { Title: string; Url: string; ServerRelativeUrl: string }) => ({
          url: w.Url,
          title: w.Title || w.Url,
          serverRelativeUrl: w.ServerRelativeUrl || '',
          loading: false,
          expanded: false
        })
      );
      this._updateNode(node.url, { loading: false, children, expanded: true });
    } catch {
      this._updateNode(node.url, { loading: false, children: [] });
    }
  }

  private _updateNode(url: string, updates: Partial<IWebNode>): void {
    this.setState(prev => ({
      root: this._applyUpdate(prev.root, url, updates)
    }));
  }

  private _applyUpdate(node: IWebNode, url: string, updates: Partial<IWebNode>): IWebNode {
    if (node.url === url) {
      return { ...node, ...updates };
    }
    if (!node.children) return node;
    return {
      ...node,
      children: node.children.map(c => this._applyUpdate(c, url, updates))
    };
  }

  private _toggleExpand(node: IWebNode): void {
    if (node.children === undefined) {
      this._loadChildren(node).catch(console.error);
    } else {
      this._updateNode(node.url, { expanded: !node.expanded });
    }
  }

  public render(): React.ReactElement {
    return (
      <div className={styles.webTree}>
        <Label styles={{ root: { fontSize: 12, color: '#605e5c', marginBottom: 4, wordBreak: 'break-all' } }}>
          {this.props.rootUrl}
        </Label>
        {this._renderNode(this.state.root, 0)}
      </div>
    );
  }

  private _renderNode(node: IWebNode, depth: number): React.ReactElement {
    const isSelected = node.url === this.props.selectedUrl;
    const hasChildren = node.children && node.children.length > 0;
    const canExpand = node.children === undefined || hasChildren;
    const displayText = `${node.title} (${node.serverRelativeUrl})`;

    return (
      <div key={node.url}>
        <div
          className={`${styles.webTreeNode} ${isSelected ? styles.webTreeNodeSelected : ''}`}
          style={{ paddingLeft: depth * 20 + 4 }}
          onClick={() => this.props.onSelect(node.url)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              this.props.onSelect(node.url);
            } else if (e.key === 'ArrowRight' && canExpand && !node.expanded) {
              e.preventDefault();
              this._toggleExpand(node);
            } else if (e.key === 'ArrowLeft' && node.expanded) {
              e.preventDefault();
              this._toggleExpand(node);
            }
          }}
          tabIndex={0}
          role="treeitem"
          aria-selected={isSelected}
          aria-expanded={canExpand ? node.expanded : undefined}
        >
          <span
            className={styles.webTreeExpander}
            onClick={(e) => {
              e.stopPropagation();
              if (canExpand) this._toggleExpand(node);
            }}
          >
            {node.loading
              ? <Icon iconName="ProgressRingDots" />
              : canExpand
                ? <Icon iconName={node.expanded ? 'ChevronDown' : 'ChevronRight'} />
                : <span style={{ width: 16 }} />}
          </span>
          <Icon iconName="Globe" className={styles.webTreeIcon} />
          <span className={styles.webTreeLabel} title={node.url}>{displayText}</span>
        </div>
        {node.expanded && node.children && node.children.map(child =>
          this._renderNode(child, depth + 1)
        )}
      </div>
    );
  }
}
