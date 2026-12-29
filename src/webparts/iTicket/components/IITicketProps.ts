import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IITicketProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  userEmail?: string;
  spContext?: WebPartContext;
  selectedListTitle?: string;
  selectedListId?: string;
  webPartTitle?: string;
  statusColumnInternalName?: string;
  statusFiltersJson?: string;
  columnsJson?: string;
  pageSize?: number;
  enableSorting?: boolean;
  defaultSortColumn?: string;
  defaultSortAscending?: boolean;
  enablePagination?: boolean;
  classificationConfigJson?: string;
  classificationLanguageKeysJson?: string;
  commentsListTitle?: string;
  helpDictionaryListTitle?: string;
  logoUrl?: string;
  newFormFieldMappingJson?: string;
  editFormFieldMappingJson?: string;
  commentsFormFieldMappingJson?: string;
  internalDiscussionGroupName?: string;
  internalCommentsListTitle?: string;
  managerGroupName?: string;
  listTranslationKeys?: string;
  onOpenPropertyPane?: () => void;
}
