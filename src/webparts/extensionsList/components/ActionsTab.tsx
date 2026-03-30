import * as React from 'react';
import styles from './ExtensionsList.module.scss';
import { Spinner, SpinnerSize, IconButton,
  Dialog, DialogType, DialogFooter, PrimaryButton, DefaultButton,
  ContextualMenu, IContextualMenuItem, MessageBarType } from '@fluentui/react';
import type { IUserCustomAction } from './IUserCustomAction';

export interface IActionsTabProps {
  scope: 'Web' | 'Site';
  loading: boolean;
  actions: IUserCustomAction[];
  onRemove: (actionId: string, scope: 'Web' | 'Site') => void;
  onEdit: (action: IUserCustomAction) => void;
  onStatusChange: (message: string, type: MessageBarType) => void;
}

interface IActionsTabState {
  contextMenuTarget: MouseEvent | undefined;
  contextMenuValue: string;
  deleteActionId: string;
  deleteTitle: string;
}

export default class ActionsTab extends React.Component<IActionsTabProps, IActionsTabState> {
  constructor(props: IActionsTabProps) {
    super(props);
    this.state = {
      contextMenuTarget: undefined,
      contextMenuValue: '',
      deleteActionId: '',
      deleteTitle: ''
    };
  }

  public render(): React.ReactElement {
    const { scope, loading, actions } = this.props;

    if (loading) {
      return <Spinner size={SpinnerSize.medium} label={`Loading ${scope.toLowerCase()} extensions...`} />;
    }

    if (actions.length === 0) {
      return <p>No extensions registered at {scope.toLowerCase()} level.</p>;
    }

    return (
      <>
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
                    iconProps={{ iconName: 'Edit' }}
                    title="Edit"
                    ariaLabel="Edit extension"
                    onClick={() => this.props.onEdit(action)}
                  />
                  <IconButton
                    iconProps={{ iconName: 'Delete' }}
                    title="Remove"
                    ariaLabel="Remove extension"
                    onClick={() => this.setState({ deleteActionId: action.Id, deleteTitle: action.Title || action.ClientSideComponentId })}
                  />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {this._renderContextMenu()}
        {this._renderDeleteConfirmation()}
      </>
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
            () => this.props.onStatusChange('Properties copied to clipboard.', MessageBarType.success),
            () => this.props.onStatusChange('Failed to copy to clipboard.', MessageBarType.error)
          );
        }
      }
    ];

    return (
      <ContextualMenu
        items={items}
        target={contextMenuTarget}
        onDismiss={() => this.setState({ contextMenuTarget: undefined, contextMenuValue: '' })}
      />
    );
  }

  private _renderDeleteConfirmation(): React.ReactElement | null {
    const { deleteActionId, deleteTitle } = this.state;
    if (!deleteActionId) return null;

    return (
      <Dialog
        hidden={false}
        onDismiss={() => this.setState({ deleteActionId: '', deleteTitle: '' })}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Confirm Removal',
          subText: `Are you sure you want to remove "${deleteTitle}"?`
        }}
        modalProps={{ isBlocking: true }}
      >
        <DialogFooter>
          <PrimaryButton
            text="Remove"
            onClick={() => {
              this.props.onRemove(deleteActionId, this.props.scope);
              this.setState({ deleteActionId: '', deleteTitle: '' });
            }}
          />
          <DefaultButton
            text="Cancel"
            onClick={() => this.setState({ deleteActionId: '', deleteTitle: '' })}
          />
        </DialogFooter>
      </Dialog>
    );
  }
}
