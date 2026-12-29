import * as React from 'react';
import styles from './ITicket.module.scss';
import type { IITicketProps } from './IITicketProps';
import ITicketApp from './iTicketApp/ITicketApp';
import { LanguageProvider } from '../context/LanguageContext';
import { SharePointService } from '../services/SharePoint/SharePointService';
import { escape } from '@microsoft/sp-lodash-subset';

/** Bridges the SPFx web-part props to the React application and localization provider. */
export default class ITicket extends React.Component<IITicketProps> {
  private _spService?: SharePointService;

  public componentDidMount(): void {
    if (this.props.spContext) {
      this._spService = new SharePointService(this.props.spContext);
    }
  }

  public render(): React.ReactElement<IITicketProps> {
    const {
      userDisplayName,
      userEmail,
      hasTeamsContext,
      spContext,
      selectedListTitle,
      selectedListId,
      webPartTitle,
      statusColumnInternalName,
      statusFiltersJson,
      columnsJson,
      pageSize,
      enableSorting,
      defaultSortColumn,
      defaultSortAscending,
      enablePagination,
      classificationConfigJson,
      classificationLanguageKeysJson,
      commentsListTitle,
      helpDictionaryListTitle,
      logoUrl,
      newFormFieldMappingJson,
      editFormFieldMappingJson,
      commentsFormFieldMappingJson,
      internalDiscussionGroupName,
      internalCommentsListTitle,
      managerGroupName,
      listTranslationKeys,
      onOpenPropertyPane
    } = this.props;

    if (!this._spService && spContext) {
      this._spService = new SharePointService(spContext);
    }

    return (
      <section className={`${styles.iTicket} ${hasTeamsContext ? styles.teams : ''}`}>
        <LanguageProvider
          helpDictionaryListTitle={helpDictionaryListTitle}
          spService={this._spService}
          listTranslationKeys={listTranslationKeys}
        >
          <ITicketApp
            userDisplayName={escape(userDisplayName)}
            userEmail={userEmail}
            spContext={spContext}
            selectedListTitle={selectedListTitle}
            selectedListId={selectedListId}
            webPartTitle={webPartTitle}
            statusColumnInternalName={statusColumnInternalName}
            statusFiltersJson={statusFiltersJson}
            columnsJson={columnsJson}
            pageSize={pageSize}
            enableSorting={enableSorting}
            defaultSortColumn={defaultSortColumn}
            defaultSortAscending={defaultSortAscending}
            enablePagination={enablePagination}
            classificationConfigJson={classificationConfigJson}
            classificationLanguageKeysJson={classificationLanguageKeysJson}
            commentsListTitle={commentsListTitle}
            logoUrl={logoUrl}
            newFormFieldMappingJson={newFormFieldMappingJson}
            editFormFieldMappingJson={editFormFieldMappingJson}
            commentsFormFieldMappingJson={commentsFormFieldMappingJson}
            internalDiscussionGroupName={internalDiscussionGroupName}
            internalCommentsListTitle={internalCommentsListTitle}
            managerGroupName={managerGroupName}
            onOpenPropertyPane={onOpenPropertyPane}
          />
        </LanguageProvider>
      </section>
    );
  }
}
