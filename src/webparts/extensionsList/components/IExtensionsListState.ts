import { IDropdownOption } from '@fluentui/react';
import { MessageBarType } from '@fluentui/react';
import type { IUserCustomAction } from './IUserCustomAction';
import type { ICatalogExtension } from './ICatalogExtension';

export interface IExtensionsListState {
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
  availableSites: IDropdownOption[];
  // Register/Edit dialog
  showRegisterDialog: boolean;
  editActionId: string;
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
  // Active tab
  activeTab: string;
}
