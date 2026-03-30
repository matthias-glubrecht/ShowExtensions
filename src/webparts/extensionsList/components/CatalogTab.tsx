import * as React from 'react';
import styles from './ExtensionsList.module.scss';
import { Spinner, SpinnerSize, IconButton } from '@fluentui/react';
import type { ICatalogExtension } from './ICatalogExtension';

export interface ICatalogTabProps {
  extensions: ICatalogExtension[];
  loading: boolean;
  onRegister: (componentId: string, title: string, extensionType: string) => void;
}

export default class CatalogTab extends React.Component<ICatalogTabProps> {
  public render(): React.ReactElement {
    const { extensions, loading } = this.props;

    if (loading) {
      return <Spinner size={SpinnerSize.medium} label="Loading App Catalog extensions..." />;
    }

    if (extensions.length === 0) {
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
          {extensions.map((ext, idx) => (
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
                  onClick={() => this.props.onRegister(ext.id, ext.title, ext.extensionType)}
                />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    );
  }
}
