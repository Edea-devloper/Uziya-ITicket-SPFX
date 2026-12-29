/** Fallback routing cascade; live list-backed configuration takes precedence. */
export const CLASSIFICATION_CONFIG: Record<string, Record<string, Record<string, string>>> = {
  "Request": {
    "Install": { "Software": "Iticket-ALL", "SolidWorks": "Iticket-ALL", "Other": "Iticket-ALL" },
    "Permissions": { "SharePoint": "Iticket-SharePoint", "M3": "Iticket-M3", "Network": "Iticket-System" },
    "Equipment": { "Screen": "Iticket-System", "Computer": "Iticket-System", "Peripherals": "Iticket-ALL" }
  },
  "Issue": {
    "Hardware": { "Laptop": "Iticket-ALL", "Screen": "Iticket-System", "Printer": "Iticket-ALL" },
    "Office 365": { "SharePoint": "Iticket-SharePoint", "Teams": "Iticket-SharePoint", "Outlook": "Iticket-ALL" },
    "IT Systems": { "M3": "Iticket-M3", "Other": "Iticket-M3" }
  }
};

export const DEFAULT_TEAMS: string[] = [
  "Iticket-ALL",
  "Iticket-SharePoint",
  "Iticket-M3",
  "Iticket-System"
];

export const DEFAULT_ASSIGNEES: string[] = [
  "Shahar Katz",
  "Uziya Haymi",
  "Dana Levi",
  "Amir Cohen"
];
