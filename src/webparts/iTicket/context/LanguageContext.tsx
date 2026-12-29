import * as React from 'react';
import { SharePointService } from '../services/SharePoint/SharePointService';
import { DEFAULT_TRANSLATIONS, DEFAULT_LIST_TRANSLATION_KEYS, ITranslationItem } from '../constants/TranslationKeys';

export type SupportedLanguage = 'english' | 'hebrew' | 'spanish';
export type LayoutDirection = 'ltr' | 'rtl';

export interface ILanguageContext {
  language: SupportedLanguage;
  dir: LayoutDirection;
  loading: boolean;
  setLanguage: (language: SupportedLanguage) => void;
  t: (key: string, ...args: (string | number)[]) => string;
  /** Looks up a HelpDictionary Title directly, without List Translation Keys aliases. */
  td: (title: string, ...args: (string | number)[]) => string;
}

function formatString(template: string, args: (string | number)[]): string {
  const safeTemplate = typeof template === 'string' ? template : String(template || '');
  if (!args || args.length === 0) return safeTemplate;
  let formatted = safeTemplate;
  args.forEach((arg, index) => {
    formatted = formatted.split(`{${index}}`).join(String(arg));
  });
  return formatted;
}

const defaultContext: ILanguageContext = {
  language: 'english',
  dir: 'ltr',
  loading: false,
  setLanguage: (): void => undefined,
  t: (key: string, ...args: (string | number)[]): string => formatString(key, args),
  td: (title: string, ...args: (string | number)[]): string => formatString(title, args)
};

export const LanguageContext = React.createContext<ILanguageContext>(defaultContext);

interface ILocale {
  language: SupportedLanguage;
  dir: LayoutDirection;
  columnName: keyof ITranslationItem;
}

const LANGUAGE_STORAGE_KEY = 'iticket-language';

function isSupportedLanguage(language: string | null): language is SupportedLanguage {
  return language === 'english' || language === 'hebrew' || language === 'spanish';
}

function getLocale(language: SupportedLanguage): ILocale {
  return {
    language,
    dir: language === 'hebrew' ? 'rtl' : 'ltr',
    columnName: language === 'hebrew'
      ? 'helpITicketHebrew'
      : language === 'spanish'
        ? 'helpITicketSpanish'
        : 'helpITicketEnglish'
  };
}

function detectLanguage(): ILocale {
  const browserLang: string = String(
    (navigator.languages && navigator.languages[0]) ||
    navigator.language ||
    'en'
  ).toLowerCase();

  if (browserLang.startsWith('he')) {
    return getLocale('hebrew');
  }
  if (browserLang.startsWith('es')) {
    return getLocale('spanish');
  }
  return getLocale('english');
}

function getInitialLocale(): ILocale {
  try {
    const savedLanguage: string | null = window.localStorage.getItem(LANGUAGE_STORAGE_KEY);
    if (isSupportedLanguage(savedLanguage)) {
      return getLocale(savedLanguage);
    }
  } catch (error) {
    console.warn('Unable to read the saved iTicket language preference.', error);
  }
  return detectLanguage();
}

function flattenKeysJson(obj: unknown): Record<string, string> {
  const map: Record<string, string> = {};
  if (!obj || typeof obj !== 'object') return map;

  const traverse = (current: unknown, path: string): void => {
    if (typeof current === 'string') {
      if (path) {
        map[path] = current;
        const norm = path.toLowerCase().replace(/[\s\-_.]/g, '');
        map[norm] = current;
        const screaming = path
          .replace(/([a-z0-9])([A-Z])/g, '$1_$2')
          .replace(/[.\s-]/g, '_')
          .toUpperCase();
        map[screaming] = current;

        // If path is nested (e.g. 'status.open' or 'app.myTicketsTab'), also index leaf key and normalized leaf key
        if (path.indexOf('.') !== -1) {
          const leafKey = path.substring(path.lastIndexOf('.') + 1);
          if (leafKey) {
            map[leafKey] = current;
            const normLeaf = leafKey.toLowerCase().replace(/[\s\-_.]/g, '');
            map[normLeaf] = current;
          }
        }
      }
    } else if (current && typeof current === 'object' && !Array.isArray(current)) {
      const keys = Object.keys(current as Record<string, unknown>);
      for (let i = 0; i < keys.length; i++) {
        const k = keys[i];
        const val = (current as Record<string, unknown>)[k];
        const nextPath = path ? `${path}.${k}` : k;
        traverse(val, nextPath);
      }
    }
  };

  traverse(obj, '');
  return map;
}

export interface ILanguageProviderProps {
  helpDictionaryListTitle?: string;
  spService?: SharePointService;
  listTranslationKeys?: string;
  children: React.ReactNode;
}

/** Loads translations and supplies the selected language and layout direction to child components. */
export const LanguageProvider: React.FC<ILanguageProviderProps> = ({
  helpDictionaryListTitle,
  spService,
  listTranslationKeys,
  children
}: ILanguageProviderProps): React.ReactElement => {
  const [locale, setLocale] = React.useState(getInitialLocale);
  const { language, dir, columnName } = locale;
  const setLanguage = React.useCallback((nextLanguage: SupportedLanguage): void => {
    setLocale(getLocale(nextLanguage));
    try {
      window.localStorage.setItem(LANGUAGE_STORAGE_KEY, nextLanguage);
    } catch (error) {
      console.warn('Unable to save the iTicket language preference.', error);
    }
  }, []);
  const [dictionary, setDictionary] = React.useState<Record<string, ITranslationItem>>({});
  const [loading, setLoading] = React.useState<boolean>(false);

  const listKeysMap: Record<string, string> = React.useMemo(() => {
    if (listTranslationKeys && listTranslationKeys.trim().length > 0) {
      try {
        const parsed = JSON.parse(listTranslationKeys);
        if (parsed && typeof parsed === 'object') {
          return flattenKeysJson(parsed);
        }
      } catch (e) {
        console.warn('Invalid listTranslationKeys JSON in Property Pane:', e);
      }
    }
    return flattenKeysJson(DEFAULT_LIST_TRANSLATION_KEYS);
  }, [listTranslationKeys]);

  React.useEffect(() => {
    const targetList = helpDictionaryListTitle || 'HelpDictionary';

    if (!spService || !targetList) {
      setDictionary({});
      setLoading(false);
      return;
    }

    let isMounted = true;
    setLoading(true);

    spService
      .getDictionaryItems(targetList)
      .then((data) => {
        if (isMounted) {
          setDictionary(data || {});
          setLoading(false);
        }
      })
      .catch((err) => {
        console.warn('Failed to load translations from HelpDictionary list', err);
        if (isMounted) {
          setDictionary({});
          setLoading(false);
        }
      });

    return () => {
      isMounted = false;
    };
  }, [helpDictionaryListTitle, spService]);

  const t = React.useCallback(
    (key: string, ...args: (string | number)[]): string => {
      if (!key) return '';
      const safeKey = String(key);

      let leafKey = safeKey;
      if (safeKey.indexOf('.') !== -1) {
        leafKey = safeKey.substring(safeKey.lastIndexOf('.') + 1);
      }
      const normKey = safeKey.toLowerCase().replace(/[\s\-_.]/g, '');
      const normLeaf = leafKey.toLowerCase().replace(/[\s\-_.]/g, '');

      // Determine SharePoint Title key from listKeysMap (Property Pane List Translation Keys Code Editor)
      let spTitleKey: string = safeKey;
      if (listKeysMap[safeKey] && typeof listKeysMap[safeKey] === 'string') {
        spTitleKey = listKeysMap[safeKey];
      } else if (listKeysMap[normKey] && typeof listKeysMap[normKey] === 'string') {
        spTitleKey = listKeysMap[normKey];
      } else if (listKeysMap[leafKey] && typeof listKeysMap[leafKey] === 'string') {
        spTitleKey = listKeysMap[leafKey];
      } else if (listKeysMap[normLeaf] && typeof listKeysMap[normLeaf] === 'string') {
        spTitleKey = listKeysMap[normLeaf];
      } else {
        const mapKeys = Object.keys(listKeysMap);
        for (let i = 0; i < mapKeys.length; i++) {
          const k = mapKeys[i];
          const v = listKeysMap[k];
          const normK = String(k || '').toLowerCase().replace(/[\s\-_.]/g, '');
          const normV = String(v || '').toLowerCase().replace(/[\s\-_.]/g, '');
          if (normK === normKey || normV === normKey || normK === normLeaf || normV === normLeaf) {
            spTitleKey = typeof v === 'string' ? v : String(v || '');
            break;
          }
        }
      }

      let titleLeaf = spTitleKey;
      if (spTitleKey.indexOf('_') !== -1) {
        titleLeaf = spTitleKey.substring(spTitleKey.lastIndexOf('_') + 1);
      } else if (spTitleKey.indexOf('.') !== -1) {
        titleLeaf = spTitleKey.substring(spTitleKey.lastIndexOf('.') + 1);
      }
      const normTitle = String(spTitleKey || '').toLowerCase().replace(/[\s\-_.]/g, '');
      const normTitleLeaf = titleLeaf.toLowerCase().replace(/[\s\-_.]/g, '');

      // 1. Check loaded SharePoint HelpDictionary list items
      let spItem: ITranslationItem | undefined =
        dictionary[spTitleKey] ||
        dictionary[safeKey] ||
        dictionary[leafKey] ||
        dictionary[titleLeaf];

      if (!spItem) {
        const dictKeys = Object.keys(dictionary);
        for (let i = 0; i < dictKeys.length; i++) {
          const dk = dictKeys[i];
          const normDk = String(dk || '').toLowerCase().replace(/[\s\-_.]/g, '');
          if (
            normDk === normTitle ||
            normDk === normKey ||
            normDk === normLeaf ||
            normDk === normTitleLeaf
          ) {
            spItem = dictionary[dk];
            break;
          }
        }
      }

      if (spItem && typeof spItem[columnName] === 'string' && spItem[columnName]!.trim() !== '') {
        return formatString(spItem[columnName]!, args);
      }
      if (spItem && typeof spItem.helpITicketEnglish === 'string' && spItem.helpITicketEnglish.trim() !== '') {
        return formatString(spItem.helpITicketEnglish, args);
      }

      // 2. Check static DEFAULT_TRANSLATIONS fallback
      let defItem: ITranslationItem | undefined =
        DEFAULT_TRANSLATIONS[spTitleKey] ||
        DEFAULT_TRANSLATIONS[safeKey] ||
        DEFAULT_TRANSLATIONS[leafKey] ||
        DEFAULT_TRANSLATIONS[titleLeaf];

      if (!defItem) {
        const defKeys = Object.keys(DEFAULT_TRANSLATIONS);
        for (let i = 0; i < defKeys.length; i++) {
          const dk = defKeys[i];
          const normDk = String(dk || '').toLowerCase().replace(/[\s\-_.]/g, '');
          if (
            normDk === normTitle ||
            normDk === normKey ||
            normDk === normLeaf ||
            normDk === normTitleLeaf
          ) {
            defItem = DEFAULT_TRANSLATIONS[dk];
            break;
          }
        }
      }

      if (defItem && typeof defItem[columnName] === 'string' && defItem[columnName]!.trim() !== '') {
        return formatString(defItem[columnName]!, args);
      }
      if (defItem && typeof defItem.helpITicketEnglish === 'string' && defItem.helpITicketEnglish.trim() !== '') {
        return formatString(defItem.helpITicketEnglish, args);
      }

      // 3. Safe fallback string
      return formatString(safeKey, args);
    },
    [dictionary, columnName, listKeysMap]
  );

  const td = React.useCallback(
    (title: string, ...args: (string | number)[]): string => {
      if (!title) return '';
      const directTitle: string = String(title).trim();
      const normalizedTitle: string = directTitle.toLowerCase().replace(/[\s\-_.]/g, '');
      let item: ITranslationItem | undefined = dictionary[directTitle];

      if (!item) {
        const dictionaryTitles: string[] = Object.keys(dictionary);
        for (let i: number = 0; i < dictionaryTitles.length; i++) {
          const dictionaryTitle: string = dictionaryTitles[i];
          if (dictionaryTitle.toLowerCase().replace(/[\s\-_.]/g, '') === normalizedTitle) {
            item = dictionary[dictionaryTitle];
            break;
          }
        }
      }

      if (item && typeof item[columnName] === 'string' && item[columnName]!.trim() !== '') {
        return formatString(item[columnName]!, args);
      }
      if (item && typeof item.helpITicketEnglish === 'string' && item.helpITicketEnglish.trim() !== '') {
        return formatString(item.helpITicketEnglish, args);
      }
      return formatString(directTitle, args);
    },
    [dictionary, columnName]
  );

  const contextValue: ILanguageContext = React.useMemo(
    () => ({
      language,
      dir,
      loading,
      setLanguage,
      t,
      td
    }),
    [language, dir, loading, setLanguage, t, td]
  );

  return <LanguageContext.Provider value={contextValue}>{children}</LanguageContext.Provider>;
};

export const useTranslation = (): ILanguageContext => React.useContext(LanguageContext);
