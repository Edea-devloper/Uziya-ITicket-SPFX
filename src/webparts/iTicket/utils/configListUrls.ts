/**
 * Central SharePoint site containing every iTicket configuration list.
 * Update this one value when the configuration lists move to another site.
 */
export const CONFIGURATION_SITE_URL = 'https://danziger2.sharepoint.com/sites/DanITPortal';

/** Paths of the configuration lists within CONFIGURATION_SITE_URL. */
export const CONFIGURATION_LIST_PATHS = {
  formFieldMappings: '/Lists/Prop_FormFieldMappings/AllItems.aspx',
  teams: '/Lists/Prop_Teams/AllItems.aspx',
  classification: '/Lists/Prop_Classification/AllItems.aspx',
  settings: '/Lists/Prop_Settings/AllItems.aspx'
} as const;
