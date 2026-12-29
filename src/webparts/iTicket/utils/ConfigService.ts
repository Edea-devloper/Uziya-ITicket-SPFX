import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IFormFieldMapping } from '../interfaces/IConfigModels';
import { CONFIGURATION_LIST_PATHS, CONFIGURATION_SITE_URL } from './configListUrls';

type IConfigValue = string | unknown;
type IClassificationConfig = Record<string, Record<string, Record<string, string>>>;

/**
 * Maps a Prop_Classification "Lang" choice value to the app's language key.
 * Accepts English names, native names and ISO codes. Blank/unknown values are
 * treated as English so rows created before the column existed keep working.
 */
function toLanguageKey(lang: unknown): string {
  const value: string = String(lang || '').trim().toLowerCase();
  if (/^(he|heb|hebrew|עברית)/.test(value)) return 'hebrew';
  if (/^(es|spa|spanish|espa[nñ]ol)/.test(value)) return 'spanish';
  return 'english';
}

export interface IWebPartConfig {
  newFormFieldMappingJson: IFormFieldMapping[];
  editFormFieldMappingJson: IFormFieldMapping[];
  teamsJson: string[];
  managerGroupName: string;
  /** Classification cascade per language key ('english' | 'hebrew' | 'spanish'). */
  classificationConfigJson: Record<string, IClassificationConfig>;
  selectedListTitle: string;
  commentsListTitle: string;
  internalCommentsListTitle: string;
  internalDiscussionGroupName: string;
  helpDictionaryListTitle: string;
  webPartTitle: string;
  logoUrl: string;
  siteUrl: string;
  statusColumnInternalName: string;
  columnsJson: string;
  pageSize: number;
  enableSorting: boolean;
  defaultSortColumn: string;
  defaultSortAscending: boolean;
  enablePagination: boolean;
  commentsFormFieldMappingJson: string;
  Status_Filter_Tabs: IConfigValue;
  listTranslationKeys: IConfigValue;
  classificationLanguageKeysJson: IConfigValue;
}

interface IFormFieldMappingRow {
  Title?: string;
  FormType?: string;
  ListColumnInternalName?: string;
  Label?: string;
  IsRequired?: boolean;
  ShowWeeks?: boolean;
}

interface ITeamRow { Title?: string; IsManagerGroup?: boolean; }
interface IClassificationRow { Title?: string; RequestType?: string; Category?: string; Team?: string; Lang?: string | string[]; }
interface ISettingRow { Title?: string; SettingValue?: string; ValueType?: string; }

/**
 * Reads and normalizes the central iTicket configuration lists once per browser
 * session. This keeps field mappings, teams, routing, and portal settings in
 * SharePoint rather than hard-coded throughout the application.
 */
export class ConfigService {
  private static cachedConfig: IWebPartConfig | undefined;
  private static loadingConfig: Promise<IWebPartConfig> | undefined;

  public constructor(private readonly context: WebPartContext) {}

  /** Retrieves cached configuration, or reloads it when an explicit refresh is requested. */
  public getConfig(refresh: boolean = false): Promise<IWebPartConfig> {
    if (refresh) {
      ConfigService.cachedConfig = undefined;
      ConfigService.loadingConfig = undefined;
    }
    if (ConfigService.cachedConfig) return Promise.resolve(ConfigService.cachedConfig);
    if (!ConfigService.loadingConfig) {
      ConfigService.loadingConfig = this.loadConfig().then(
        (config: IWebPartConfig): IWebPartConfig => {
          ConfigService.cachedConfig = config;
          ConfigService.loadingConfig = undefined;
          return config;
        },
        (error: Error): never => {
          ConfigService.loadingConfig = undefined;
          throw error;
        }
      );
    }
    return ConfigService.loadingConfig as Promise<IWebPartConfig>;
  }

  /** Loads the four Prop_ lists in parallel and turns their rows into app settings. */
  private async loadConfig(): Promise<IWebPartConfig> {
    // Teams personal apps do not have a stable SharePoint page context. Read
    // every configuration list from the centrally configured SharePoint site.
    const configuredSiteUrl: string = this.normalizeSiteUrl(CONFIGURATION_SITE_URL);
    const formMappingsUrl: string = this.withSiteUrl(CONFIGURATION_LIST_PATHS.formFieldMappings, configuredSiteUrl);
    const teamsUrl: string = this.withSiteUrl(CONFIGURATION_LIST_PATHS.teams, configuredSiteUrl);
    const classificationUrl: string = this.withSiteUrl(CONFIGURATION_LIST_PATHS.classification, configuredSiteUrl);
    const settingsUrl: string = this.withSiteUrl(CONFIGURATION_LIST_PATHS.settings, configuredSiteUrl);
    const [formRows, teamRows, classificationRows, settingRows] = await Promise.all([
      this.getRows<IFormFieldMappingRow>(formMappingsUrl, 'Title,FormType,ListColumnInternalName,Label,IsRequired,ShowWeeks,SortOrder', 'SortOrder'),
      this.getRows<ITeamRow>(teamsUrl, 'Title,IsManagerGroup,SortOrder', 'SortOrder'),
      this.getRows<IClassificationRow>(classificationUrl, 'Title,RequestType,Category,Team,Lang,SortOrder', 'SortOrder'),
      this.getRows<ISettingRow>(settingsUrl, 'Title,SettingValue,ValueType', 'Title')
    ]);

    const mapFields = (formType: string): IFormFieldMapping[] => formRows
      .filter((row): boolean => row.FormType === formType)
      .filter((row): boolean => Boolean(row.Title && row.ListColumnInternalName))
      .map((row): IFormFieldMapping => {
        const mapping: IFormFieldMapping = {
          formFieldKey: String(row.Title),
          listColumnInternalName: String(row.ListColumnInternalName),
          label: String(row.Label || ''),
          required: row.IsRequired === true
        };
        if (row.ShowWeeks === true) mapping.showWeeks = true;
        return mapping;
      });

    // Group the cascade by the row's Lang column so the UI can pick the set for
    // the selected language (falling back to English).
    const classificationConfigJson: Record<string, IClassificationConfig> = {};
    classificationRows.forEach((row): void => {
      const requestType: string = String(row.RequestType || '');
      const category: string = String(row.Category || '');
      const platform: string = String(row.Title || '');
      if (!requestType || !category || !platform) return;
      const langs: unknown[] = Array.isArray(row.Lang) ? (row.Lang.length ? row.Lang : ['']) : [row.Lang];
      langs.forEach((lang: unknown): void => {
        const key: string = toLanguageKey(lang);
        const config: IClassificationConfig = classificationConfigJson[key] || (classificationConfigJson[key] = {});
        if (!config[requestType]) config[requestType] = {};
        if (!config[requestType][category]) config[requestType][category] = {};
        config[requestType][category][platform] = String(row.Team || '');
      });
    });

    const settings: Record<string, IConfigValue> = {};
    settingRows.forEach((row): void => {
      if (!row.Title) return;
      const value: string = row.SettingValue || '';
      try {
        settings[row.Title] = row.ValueType === 'JSON' ? JSON.parse(value) : value;
      } catch (error) {
        throw new Error(`Prop_Settings item "${row.Title}" contains invalid JSON.`);
      }
    });
    const getSetting = (key: string): IConfigValue =>
      Object.prototype.hasOwnProperty.call(settings, key) ? settings[key] : '';
    const getTextSetting = (...keys: string[]): string => {
      for (const key of keys) {
        const value: IConfigValue = getSetting(key);
        if (typeof value === 'string' && value) return value;
      }
      return '';
    };
    const getJsonString = (key: string, fallback: string): string => {
      const value: IConfigValue = getSetting(key);
      return typeof value === 'string' ? value || fallback : JSON.stringify(value);
    };
    const getBooleanSetting = (key: string, fallback: boolean): boolean => {
      const value: IConfigValue = getSetting(key);
      return typeof value === 'boolean' ? value : fallback;
    };
    const getNumberSetting = (key: string, fallback: number): number => {
      const value: IConfigValue = getSetting(key);
      return typeof value === 'number' && isFinite(value) ? value : fallback;
    };

    return {
      newFormFieldMappingJson: mapFields('New'),
      editFormFieldMappingJson: mapFields('Edit'),
      teamsJson: teamRows.map((row): string => String(row.Title || '')).filter(Boolean),
      managerGroupName: String((teamRows.find((row): boolean => row.IsManagerGroup === true) || {}).Title || ''),
      classificationConfigJson,
      selectedListTitle: getTextSetting('TicketListTitle', 'selectedListTitle'),
      commentsListTitle: getTextSetting('CommentsListTitle', 'commentsListTitle'),
      internalCommentsListTitle: getTextSetting('Internal comments list title').trim(),
      // Supports one or more group names: a delimited string ("Group A; Group B")
      // or a JSON array when the Prop_Settings row's ValueType is JSON.
      internalDiscussionGroupName: ((): string => {
        const value: IConfigValue = getSetting('Internal IT Team Group');
        if (Array.isArray(value)) {
          return value.map((name: unknown): string => String(name || '').trim()).filter(Boolean).join(';');
        }
        return typeof value === 'string' ? value.trim() : '';
      })(),
      helpDictionaryListTitle: getTextSetting('HelpDictionaryListTitle', 'helpDictionaryListTitle'),
      webPartTitle: getTextSetting('WebPartTitle', 'webPartTitle'),
      logoUrl: getTextSetting('LogoUrl', 'logoUrl'),
      siteUrl: configuredSiteUrl,
      statusColumnInternalName: getTextSetting('StatusColumnInternalName', 'statusColumnInternalName') || 'Status',
      columnsJson: getJsonString('ColumnsJson', '[]'),
      pageSize: getNumberSetting('PageSize', 10),
      enableSorting: getBooleanSetting('EnableSorting', true),
      defaultSortColumn: getTextSetting('DefaultSortColumn', 'defaultSortColumn') || 'id',
      defaultSortAscending: getBooleanSetting('DefaultSortAscending', false),
      enablePagination: getBooleanSetting('EnablePagination', true),
      commentsFormFieldMappingJson: getJsonString('CommentsFormFieldMappingJson', '[]'),
      Status_Filter_Tabs: getSetting('Status_Filter_Tabs'),
      listTranslationKeys: getSetting('listTranslationKeys'),
      classificationLanguageKeysJson: getSetting('classificationLanguageKeysJson')
    };
  }

  private async getRows<T>(listUrl: string, select: string, orderBy: string): Promise<T[]> {
    const listTitle: string = this.getListTitle(listUrl);
    const webUrl: string = this.getWebUrl(listUrl);
    const url: string = `${webUrl}/_api/web/lists/getByTitle('${listTitle}')/items?$select=${select}&$orderby=${orderBy}&$top=5000`;
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });
    if (!response.ok) {
      throw new Error(`Unable to load configuration list "${listTitle}" (${response.status} ${response.statusText}).`);
    }
    const result: { value?: T[] } = await response.json();
    return result.value || [];
  }

  private getListTitle(listUrl: string): string {
    const match: RegExpMatchArray | null = listUrl.match(/\/Lists\/([^/?#]+)(?:\/|$)/i);
    if (!match || !match[1]) {
      throw new Error(`Invalid configuration list URL: "${listUrl}". Expected a URL containing /Lists/<list-title>/.`);
    }
    return decodeURIComponent(match[1]);
  }

  private getWebUrl(listUrl: string): string {
    const markerIndex: number = listUrl.toLowerCase().indexOf('/lists/');
    if (markerIndex < 0) {
      throw new Error(`Invalid configuration list URL: "${listUrl}". Expected a URL containing /Lists/.`);
    }
    return listUrl.substring(0, markerIndex).replace(/\/$/, '');
  }

  private normalizeSiteUrl(siteUrl: string): string {
    const value: string = String(siteUrl || '').trim().replace(/\/$/, '');
    if (!/^https:\/\/[^/]+(?:\/.*)?$/i.test(value)) {
      throw new Error('The configured iTicket configuration site URL must be an absolute HTTPS site URL.');
    }
    return value;
  }

  private withSiteUrl(listPath: string, siteUrl: string): string {
    return `${siteUrl}${listPath}`;
  }
}
