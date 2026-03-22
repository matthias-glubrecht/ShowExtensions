import { SPHttpClient } from '@microsoft/sp-http';

export interface IExtensionsListProps {
  spHttpClient: SPHttpClient;
  siteUrl: string;
  siteCollectionUrl: string;
  enableSiteSelection: boolean;
}
