import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneDropdown,
  PropertyPaneToggle,
  PropertyPaneChoiceGroup,
  PropertyPaneFieldType,
  type IPropertyPaneField,
  type IPropertyPaneCustomFieldProps,
  type IPropertyPaneDropdownOption
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'ITicketWebPartStrings';
import ITicket from './components/ITicket';
import { IITicketProps } from './components/IITicketProps';
import { isCtrlShiftShortcut } from './keyboard';
import { SharePointService } from './services/SharePoint/SharePointService';
import {
  ISpFieldOption,
  DEFAULT_COLUMNS_CONFIG,
  COMMENT_FORM_FIELD_DEFS,
  DEFAULT_COMMENT_FORM_FIELD_MAPPINGS
} from './interfaces/IConfigModels';
import ColumnOrderPropertyPaneControl from './components/propertyPane/ColumnOrderPropertyPaneControl';
import FormFieldMappingPropertyPaneControl from './components/propertyPane/FormFieldMappingPropertyPaneControl';
/*
import {
  PropertyFieldCodeEditor,
  PropertyFieldCodeEditorLanguages
} from '@pnp/spfx-property-controls/lib/PropertyFieldCodeEditor';
*/
import { ConfigService, IWebPartConfig } from './utils/ConfigService';
import { IITicketListNames } from './constants/ListNames';

function CustomPropertyPaneField(props: IPropertyPaneCustomFieldProps): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
  return {
    type: PropertyPaneFieldType.Custom,
    targetProperty: props.key,
    properties: props
  };
}

const CHROME_STYLE_ID: string = 'iticket-portal-chrome-style';
const CHROME_HIDING_STYLES: string = `
  /* SharePoint Top Suite Bar, Navigation & Headers */
  #SuiteNavWrapper,
  #O365_NavHeader,
  #O365_MainLink_NavMenu,
  #suiteBarDelta,
  header[role="banner"],
  div[data-automationid="SuiteNav"],
  div[data-automation-id="SuiteNav"],
  #sp-header,
  #spHeader,
  #sp-site-header,
  div[role="region"][aria-label="SharePoint Site Header"],
  div[data-automationid="SiteHeader"],
  div[data-automation-id="SiteHeader"],
  div[data-automation-id="SiteHeaderOverlay"],
  div[data-automation-id="pageHeader"],
  div[data-automationid="pageHeader"],
  #spCommandBar,
  #sp-appBar,
  #spLeftNav,
  div[data-automation-id="leftNav"],
  #CommentsWrapper,

  /* SharePoint Bottom Footer, Edit Bar & Region */
  #sp-footer,
  #spSiteFooter,
  footer,
  footer[role="contentinfo"],
  div[role="contentinfo"],
  div[data-automationid="SiteFooter"],
  div[data-automation-id="SiteFooter"],
  div[data-automation-id="pageFooter"],
  div[data-automationid="pageFooter"],
  div[data-automation-id="footerRegion"],
  div[data-automation-id="pageFooter-placeholder"],
  div[data-automation-id="pageFooterContainer"],
  div[data-automation-id="CanvasBottomBar"],
  div[class*="pageFooter"],
  div[class*="siteFooter"],
  div[class*="sp-footer"] {
    display: none !important;
  }

  html,
  body {
    overflow-x: hidden !important;
  }

  div[data-automationid="AppChrome"] {
    margin: 0 !important;
    padding: 0 !important;
    border-radius: 0 !important;
  }

  body,
  #sppage-chrome-container,
  #spPageCanvasContent,
  div[data-automation-id="contentScrollRegion"],
  div[data-automation-id="contentScrollRegion"] > div {
    margin-top: 0 !important;
    margin-bottom: 0 !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
  }

  div[data-automation-id="contentScrollRegion"]::-webkit-scrollbar {
    width: 2px;
  }

  ::-webkit-scrollbar-track {
    box-shadow: inset 0 0 0 grey;
    border-radius: 5px;
  }

  div[data-automation-id="contentScrollRegion"]::-webkit-scrollbar-thumb {
    background: #71706f;
    border-radius: 10px;
  }

  #spPageCanvasContent,
  #spPageCanvasContent .SPCanvas,
  #spPageCanvasContent .SPCanvas-canvas,
  #spPageCanvasContent .CanvasComponent,
  #spPageCanvasContent div[data-automation-id="CanvasLayout"],
  #spPageCanvasContent div[data-automation-id="CanvasZone"],
  #spPageCanvasContent div[data-automation-id="CanvasZone-SectionContainer"],
  #spPageCanvasContent div[data-automation-id="CanvasSection"],
  #spPageCanvasContent .ControlZone {
    width: 100% !important;
    max-width: none !important;
    margin: 0 !important;
    padding: 0 !important;
  }
`;

export interface IITicketWebPartProps {
  description: string;
}

/**
 * SPFx lifecycle entry point. It loads central settings and field metadata,
 * then mounts the configured iTicket React application.
 */
export default class ITicketWebPart extends BaseClientSideWebPart<IITicketWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';
  private _isChromeHidden: boolean = false;

  private _spService?: SharePointService;
  private _configService?: ConfigService;
  private _config?: IWebPartConfig;
  private _configError?: string;
  private _fieldOptions: IPropertyPaneDropdownOption[] = [];
  private _spFields: ISpFieldOption[] = [];
  private _commentsSpFields: ISpFieldOption[] = [];
  private _fieldsFetched: boolean = false;

  public render(): void {
    if (this._configError) {
      ReactDom.render(React.createElement('div', { role: 'alert' }, `iTicket configuration could not be loaded: ${this._configError}`), this.domElement);
      return;
    }
    if (!this._config) {
      ReactDom.render(React.createElement('div', { role: 'status' }, 'Loading iTicket configuration…'), this.domElement);
      return;
    }
    // Ensure default initial JSON strings if not set
    const statusFiltersJson: string = typeof this._config.Status_Filter_Tabs === 'string'
      ? this._config.Status_Filter_Tabs
      : JSON.stringify(this._config.Status_Filter_Tabs);
    const columnsJson: string = this._config.columnsJson;
    const classificationConfigJson: string = JSON.stringify(this._config.classificationConfigJson);
    const newFormFieldMappingJson: string = JSON.stringify(this._config.newFormFieldMappingJson);
    const editFormFieldMappingJson: string = JSON.stringify(this._config.editFormFieldMappingJson);
    const commentsFormFieldMappingJson: string = this._config.commentsFormFieldMappingJson;

    const element: React.ReactElement<IITicketProps> = React.createElement(
      ITicket,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        userEmail: this.context.pageContext.user.email || this.context.pageContext.user.loginName,
        spContext: this.context,
        selectedListTitle: this._config.selectedListTitle,
        commentsListTitle: this._config.commentsListTitle,
        helpDictionaryListTitle: this._config.helpDictionaryListTitle,
        webPartTitle: this._config.webPartTitle,
        statusColumnInternalName: this._config.statusColumnInternalName,
        statusFiltersJson: statusFiltersJson,
        columnsJson: columnsJson,
        pageSize: this._config.pageSize,
        enableSorting: this._config.enableSorting,
        defaultSortColumn: this._config.defaultSortColumn,
        defaultSortAscending: this._config.defaultSortAscending,
        enablePagination: this._config.enablePagination,
        classificationConfigJson: classificationConfigJson,
        classificationLanguageKeysJson: typeof this._config.classificationLanguageKeysJson === 'string' ? this._config.classificationLanguageKeysJson : JSON.stringify(this._config.classificationLanguageKeysJson),
        logoUrl: this._config.logoUrl,
        newFormFieldMappingJson: newFormFieldMappingJson,
        editFormFieldMappingJson: editFormFieldMappingJson,
        commentsFormFieldMappingJson: commentsFormFieldMappingJson,
        internalDiscussionGroupName: this._config.internalDiscussionGroupName,
        internalCommentsListTitle: this._config.internalCommentsListTitle || IITicketListNames.InternalComments,
        managerGroupName: this._config.managerGroupName,
        listTranslationKeys: typeof this._config.listTranslationKeys === 'string' ? this._config.listTranslationKeys : JSON.stringify(this._config.listTranslationKeys),
      }
    );

    ReactDom.render(element, this.domElement);
  }

  /** Starts services and retrieves configuration before the first full render. */
  protected onInit(): Promise<void> {
    this._spService = new SharePointService(this.context);
    this._configService = new ConfigService(this.context);
    this._loadExternalStyles();
    this._applyChromeHidingStyles();
    document.addEventListener('keydown', this._onKeyDown);

    return Promise.all([this._getEnvironmentMessage(), this._configService.getConfig()])
      .then(([message, config]: [string, IWebPartConfig]): void => {
        this._environmentMessage = message;
        this._config = config;
      })
      .catch((error: Error): void => {
        this._configError = error.message || 'An unknown error occurred.';
      });
  }

  protected onPropertyPaneConfigurationStart(): void {
    if (!this._spService) {
      this._spService = new SharePointService(this.context);
    }
    const currentList: string = this._config ? this._config.selectedListTitle : '';
    if (currentList && !this._fieldsFetched) {
      this._loadListFields(currentList);
    }
    const commentsList: string = this._config ? this._config.commentsListTitle : '';
    if (commentsList) {
      this._loadCommentsListFields(commentsList);
    }
  }

  private _loadListFields(listTitleOrId: string): void {
    if (!this._spService) {
      this._spService = new SharePointService(this.context);
    }
    this._spService.getListFields(listTitleOrId).then((fields: ISpFieldOption[]): void => {
      this._spFields = fields;
      this._fieldOptions = fields.map((f: ISpFieldOption): IPropertyPaneDropdownOption => ({
        key: f.key,
        text: f.text
      }));
      this._fieldsFetched = true;

      this.context.propertyPane.refresh();
    }).catch((e): void => {
      console.warn('Could not load list fields', e);
    });
  }

  private _loadCommentsListFields(listTitleOrId: string): void {
    if (!this._spService) this._spService = new SharePointService(this.context);
    this._spService.getListFields(listTitleOrId).then((fields: ISpFieldOption[]): void => {
      this._commentsSpFields = fields;
      this.context.propertyPane.refresh();
    }).catch((e): void => {
      this._commentsSpFields = [];
      console.warn('Could not load Comments list fields', e);
    });
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: unknown, newValue: unknown): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    this.render();
  }

  private _onKeyDown = (event: KeyboardEvent): void => {
    if (!isCtrlShiftShortcut(event)) {
      return;
    }

    event.preventDefault();
    event.stopPropagation();

    this._toggleChromeVisibility();
  };

  private _toggleChromeVisibility = (): void => {
    if (this._isChromeHidden) {
      this._removeChromeHidingStyles();
    } else {
      this._applyChromeHidingStyles();
    }
  };

  private _applyChromeHidingStyles(): void {
    let style: HTMLElement | undefined = document.getElementById(CHROME_STYLE_ID) || undefined;

    if (!style) {
      style = document.createElement('style');
      style.id = CHROME_STYLE_ID;
      document.head.appendChild(style);
    }

    style.textContent = CHROME_HIDING_STYLES;
    this._isChromeHidden = true;
  }

  private _removeChromeHidingStyles(): void {
    const style: HTMLElement | undefined = document.getElementById(CHROME_STYLE_ID) || undefined;
    if (style) {
      style.remove();
    }
    this._isChromeHidden = false;
  }

  private _loadExternalStyles(): void {
    const loadStyle = (href: string, id: string): void => {
      if (!document.getElementById(id)) {
        const link: HTMLLinkElement = document.createElement('link');
        link.id = id;
        link.rel = 'stylesheet';
        link.href = href;
        document.head.appendChild(link);
      }
    };
    loadStyle('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap', 'iticket-font-inter');
    loadStyle('https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.2/css/all.min.css', 'iticket-font-awesome');
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (this.context.sdks.microsoftTeams) {
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams':
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    document.removeEventListener('keydown', this._onKeyDown);
    this._removeChromeHidingStyles();
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return { pages: [] };
    /* Legacy property-pane controls are retained below only for source history.
    return {
      pages: [
        {
          header: {
            description: 'Configure the iTicket data source, display, and table behavior. Form and routing configuration is maintained in the Prop_* SharePoint lists.'
          },
          groups: [
            {
              groupName: '2. Status Column',
              groupFields: [
                PropertyPaneDropdown('statusColumnInternalName', {
                  label: 'Status Column (from selected list)',
                  options: this._fieldOptions,
                  selectedKey: this.properties.statusColumnInternalName || 'Status'
                })
              ]
            },
            {
              groupName: '3. Table Columns & Display Order',
              groupFields: [
                CustomPropertyPaneField({
                  key: 'columnsOrderControl',
                  onRender: (domElement: HTMLElement): void => {
                    const elem: React.ReactElement = React.createElement(ColumnOrderPropertyPaneControl, {
                      valueJson: this.properties.columnsJson,
                      availableFields: this._spFields,
                      onChanged: (newJson: string): void => {
                        this.properties.columnsJson = newJson;
                        this.render();
                      }
                    });
                    ReactDom.render(elem, domElement);
                  },
                  onDispose: (domElement: HTMLElement): void => {
                    ReactDom.unmountComponentAtNode(domElement);
                  }
                })
              ]
            },
            {
              groupName: '4. Sorting & Pagination Settings',
              groupFields: [
                PropertyPaneToggle('enableSorting', {
                  label: 'Enable Column-Level Sorting',
                  checked: this.properties.enableSorting !== false
                }),
                PropertyPaneDropdown('defaultSortColumn', {
                  label: 'Default Sort Column',
                  options: [
                    { key: 'id', text: 'Ticket ID' },
                    { key: 'title', text: 'Title' },
                    { key: 'created', text: 'Created Date' },
                    { key: 'dueDate', text: 'Due Date' },
                    { key: 'status', text: 'Status' },
                    { key: 'requester', text: 'Requester' }
                  ],
                  selectedKey: this.properties.defaultSortColumn || 'id'
                }),
                PropertyPaneChoiceGroup('defaultSortAscending', {
                  label: 'Default Sort Direction',
                  options: [
                    { key: 'false', text: 'Descending (Newest / Highest first)' },
                    { key: 'true', text: 'Ascending (Oldest / Lowest first)' }
                  ]
                }),
                PropertyPaneToggle('enablePagination', {
                  label: 'Enable Table Pagination',
                  checked: this.properties.enablePagination !== false
                }),
                PropertyPaneDropdown('pageSize', {
                  label: 'Items Per Page (Default)',
                  options: [
                    { key: 5, text: '5 items' },
                    { key: 10, text: '10 items' },
                    { key: 15, text: '15 items' },
                    { key: 20, text: '20 items' },
                    { key: 25, text: '25 items' },
                    { key: 50, text: '50 items' },
                    { key: 100, text: '100 items' }
                  ],
                  selectedKey: this.properties.pageSize || 10
                })
              ]
            }
          ]
        },
        {
          header: {
            description: 'Comments Form Mapping'
          },
          groups: [
            {
              groupName: '1. Comments List Field Mapping',
              groupFields: [
                CustomPropertyPaneField({
                  key: 'commentsFormFieldMappingControl',
                  onRender: (domElement: HTMLElement): void => {
                    const elem: React.ReactElement = React.createElement(FormFieldMappingPropertyPaneControl, {
                      label: 'Comments List Field Mapping',
                      description: 'Map each field to the matching column in your Comments SharePoint list.',
                      valueJson: this.properties.commentsFormFieldMappingJson,
                      availableFields: this._commentsSpFields,
                      formFieldDefs: COMMENT_FORM_FIELD_DEFS,
                      defaultMappings: DEFAULT_COMMENT_FORM_FIELD_MAPPINGS,
                      hideRequiredToggle: true,
                      onChanged: (newJson: string): void => {
                        this.properties.commentsFormFieldMappingJson = newJson;
                        this.render();
                      }
                    });
                    ReactDom.render(elem, domElement);
                  },
                  onDispose: (domElement: HTMLElement): void => {
                    ReactDom.unmountComponentAtNode(domElement);
                  }
                })
              ]
            }
          ]
        }
      ]
    };
    */
  }
}
