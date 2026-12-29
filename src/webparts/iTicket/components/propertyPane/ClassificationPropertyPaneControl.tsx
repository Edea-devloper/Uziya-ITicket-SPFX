import * as React from 'react';
import { CLASSIFICATION_CONFIG } from '../../constants/ClassificationConstants';
import { IClassificationLanguageKeys } from '../../interfaces/IConfigModels';

export interface IClassificationPropertyPaneControlProps {
  label?: string;
  valueJson?: string;
  siteGroups?: string[];
  languageKeysJson?: string;
  onChanged: (newValueJson: string) => void;
  onLanguageKeysChanged: (newValueJson: string) => void;
}

const TranslationKeyInput: React.FC<{ label: string; value: string; onChange: (value: string) => void }> = ({ label, value, onChange }): React.ReactElement => (
  <div>
    <div style={{ fontSize: 11, fontWeight: 600, color: '#323130', marginBottom: 4 }}>{label}</div>
    <input
      type="text"
      value={value}
      placeholder="HelpDictionary Title (optional)"
      aria-label={`${label} language key`}
      onChange={(e: React.ChangeEvent<HTMLInputElement>): void => onChange(e.target.value)}
      style={{ width: '100%', boxSizing: 'border-box', padding: '5px 7px', border: '1px solid #8a8886', borderRadius: 4, fontSize: 12 }}
    />
  </div>
);

/** Administrator editor for the request type, category, platform, and team cascade. */
export const ClassificationPropertyPaneControl: React.FC<IClassificationPropertyPaneControlProps> = ({
  label = 'Classification Cascade & Team Auto-Routing',
  valueJson,
  siteGroups = [],
  languageKeysJson,
  onChanged,
  onLanguageKeysChanged
}: IClassificationPropertyPaneControlProps): React.ReactElement => {
  const [config, setConfig] = React.useState<Record<string, Record<string, Record<string, string>>>>(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (typeof parsed === 'object' && parsed !== null && Object.keys(parsed).length > 0) {
          return parsed;
        }
      }
    } catch {
      // ignore
    }
    return CLASSIFICATION_CONFIG;
  });

  const availableTeams: string[] = siteGroups;

  const [isJsonMode, setIsJsonMode] = React.useState<boolean>(false);
  const [showTranslations, setShowTranslations] = React.useState<boolean>(false);
  const [rawJsonText, setRawJsonText] = React.useState<string>(JSON.stringify(config, null, 2));
  const [jsonError, setJsonError] = React.useState<string>('');

  const [activeType, setActiveType] = React.useState<string>(() => Object.keys(config)[0] || 'Request');
  const [newTypeName, setNewTypeName] = React.useState<string>('');
  const [newCatName, setNewCatName] = React.useState<string>('');
  const [newPlatName, setNewPlatName] = React.useState<string>('');
  const [newPlatTeam, setNewPlatTeam] = React.useState<string>('');
  const [targetCatForPlat, setTargetCatForPlat] = React.useState<string>('');
  const [newCategoryByType, setNewCategoryByType] = React.useState<Record<string, string>>({});
  const [newPlatformByPath, setNewPlatformByPath] = React.useState<Record<string, string>>({});
  const [newPlatformTeamByPath, setNewPlatformTeamByPath] = React.useState<Record<string, string>>({});
  const [languageKeys, setLanguageKeys] = React.useState<IClassificationLanguageKeys>(() => {
    try {
      const parsed: unknown = languageKeysJson ? JSON.parse(languageKeysJson) : {};
      return typeof parsed === 'object' && parsed !== null ? parsed as IClassificationLanguageKeys : {};
    } catch {
      return {};
    }
  });

  // Sync state if valueJson changes
  React.useEffect(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (typeof parsed === 'object' && parsed !== null && Object.keys(parsed).length > 0) {
          setConfig(parsed);
          setRawJsonText(JSON.stringify(parsed, null, 2));
        }
      }
    } catch {
      // ignore
    }
  }, [valueJson]);

  React.useEffect(() => {
    try {
      const parsed: unknown = languageKeysJson ? JSON.parse(languageKeysJson) : {};
      setLanguageKeys(typeof parsed === 'object' && parsed !== null ? parsed as IClassificationLanguageKeys : {});
    } catch {
      setLanguageKeys({});
    }
  }, [languageKeysJson]);

  const updateConfig = (newConfig: Record<string, Record<string, Record<string, string>>>): void => {
    setConfig(newConfig);
    const jsonStr = JSON.stringify(newConfig);
    setRawJsonText(JSON.stringify(newConfig, null, 2));
    onChanged(jsonStr);
  };

  const handleJsonSave = (): void => {
    try {
      const parsed = JSON.parse(rawJsonText);
      if (typeof parsed !== 'object' || parsed === null) {
        setJsonError('Must be a valid JSON object');
        return;
      }
      setJsonError('');
      updateConfig(parsed);
      setIsJsonMode(false);
    } catch (e: unknown) {
      setJsonError(e instanceof Error ? e.message : 'Invalid JSON');
    }
  };

  const handleAddType = (): void => {
    const trimmed = newTypeName.trim();
    if (!trimmed || config[trimmed]) return;
    const updated = { ...config, [trimmed]: {} };
    updateConfig(updated);
    setActiveType(trimmed);
    setNewTypeName('');
  };

  const handleRemoveType = (typeToRemove: string): void => {
    if (Object.keys(config).length <= 1) return;
    if (!window.confirm(`Delete the "${typeToRemove}" Request Type card and all of its Categories and Platforms?`)) return;
    const updated = { ...config };
    delete updated[typeToRemove];
    updateConfig(updated);
    if (activeType === typeToRemove) {
      setActiveType(Object.keys(updated)[0] || '');
    }
  };

  const handleAddCategory = (): void => {
    const trimmed = newCatName.trim();
    if (!trimmed || !activeType || config[activeType]?.[trimmed]) return;
    const updated = {
      ...config,
      [activeType]: {
        ...(config[activeType] || {}),
        [trimmed]: {}
      }
    };
    updateConfig(updated);
    setNewCatName('');
  };

  const handleRemoveCategory = (catToRemove: string): void => {
    if (!activeType || !config[activeType]) return;
    if (!window.confirm(`Delete the "${catToRemove}" Category and all of its Platforms?`)) return;
    const updatedCat = { ...config[activeType] };
    delete updatedCat[catToRemove];
    const updated = {
      ...config,
      [activeType]: updatedCat
    };
    updateConfig(updated);
  };

  const handleAddPlatform = (categoryName: string): void => {
    const trimmedPlat = newPlatName.trim();
    const team = newPlatTeam.trim() || availableTeams[0] || 'Iticket-ALL';
    if (!trimmedPlat || !activeType || !categoryName) return;

    const updated = {
      ...config,
      [activeType]: {
        ...config[activeType],
        [categoryName]: {
          ...(config[activeType]?.[categoryName] || {}),
          [trimmedPlat]: team
        }
      }
    };
    updateConfig(updated);
    setNewPlatName('');
    setTargetCatForPlat('');
  };

  const handlePlatformTeamChange = (categoryName: string, platName: string, newTeam: string): void => {
    if (!activeType) return;
    const updated = {
      ...config,
      [activeType]: {
        ...config[activeType],
        [categoryName]: {
          ...(config[activeType]?.[categoryName] || {}),
          [platName]: newTeam
        }
      }
    };
    updateConfig(updated);
  };

  const handleRemovePlatform = (categoryName: string, platToRemove: string): void => {
    if (!activeType || !config[activeType]?.[categoryName]) return;
    if (!window.confirm(`Delete the "${platToRemove}" Platform?`)) return;
    const updatedPlats = { ...config[activeType][categoryName] };
    delete updatedPlats[platToRemove];
    const updated = {
      ...config,
      [activeType]: {
        ...config[activeType],
        [categoryName]: updatedPlats
      }
    };
    updateConfig(updated);
  };

  const handleResetDefaults = (): void => {
    updateConfig(CLASSIFICATION_CONFIG);
    setActiveType(Object.keys(CLASSIFICATION_CONFIG)[0] || 'Request');
  };

  const updateLanguageKeys = (updated: IClassificationLanguageKeys): void => {
    setLanguageKeys(updated);
    onLanguageKeysChanged(JSON.stringify(updated));
  };

  const updateRequestTypeKey = (requestType: string, key: string): void => {
    updateLanguageKeys({ ...languageKeys, requestTypes: { ...languageKeys.requestTypes, [requestType]: key } });
  };

  const updateCategoryKey = (requestType: string, category: string, key: string): void => {
    updateLanguageKeys({
      ...languageKeys,
      categories: {
        ...languageKeys.categories,
        [requestType]: { ...languageKeys.categories?.[requestType], [category]: key }
      }
    });
  };

  const updatePlatformKey = (requestType: string, category: string, platform: string, key: string): void => {
    updateLanguageKeys({
      ...languageKeys,
      platforms: {
        ...languageKeys.platforms,
        [requestType]: {
          ...languageKeys.platforms?.[requestType],
          [category]: { ...languageKeys.platforms?.[requestType]?.[category], [platform]: key }
        }
      }
    });
  };

  const addCategoryToCard = (requestType: string): void => {
    const category: string = (newCategoryByType[requestType] || '').trim();
    if (!category || config[requestType]?.[category]) return;
    updateConfig({ ...config, [requestType]: { ...config[requestType], [category]: {} } });
    setNewCategoryByType({ ...newCategoryByType, [requestType]: '' });
  };

  const removeCategoryFromCard = (requestType: string, category: string): void => {
    if (!window.confirm(`Delete the "${category}" Category and all of its Platforms?`)) return;
    const categories = { ...config[requestType] };
    delete categories[category];
    updateConfig({ ...config, [requestType]: categories });
  };

  const updatePlatformTeamInCard = (requestType: string, category: string, platform: string, team: string): void => {
    updateConfig({
      ...config,
      [requestType]: {
        ...config[requestType],
        [category]: { ...config[requestType][category], [platform]: team }
      }
    });
  };

  const addPlatformToCard = (requestType: string, category: string): void => {
    const path: string = `${requestType}::${category}`;
    const platform: string = (newPlatformByPath[path] || '').trim();
    if (!platform || config[requestType]?.[category]?.[platform]) return;
    const team: string = newPlatformTeamByPath[path] || availableTeams[0] || '';
    updateConfig({
      ...config,
      [requestType]: {
        ...config[requestType],
        [category]: { ...config[requestType][category], [platform]: team }
      }
    });
    setNewPlatformByPath({ ...newPlatformByPath, [path]: '' });
  };

  const removePlatformFromCard = (requestType: string, category: string, platform: string): void => {
    if (!window.confirm(`Delete the "${platform}" Platform?`)) return;
    const platforms = { ...config[requestType][category] };
    delete platforms[platform];
    updateConfig({ ...config, [requestType]: { ...config[requestType], [category]: platforms } });
  };

  const typesList = Object.keys(config);
  const currentCategories = activeType && config[activeType] ? config[activeType] : {};

  if (!isJsonMode) {
    return (
      <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 }}>
          <div style={{ fontWeight: 600, color: '#201f1e' }}>{label}</div>
          <button type="button" onClick={() => setIsJsonMode(true)} style={{ border: 'none', background: 'transparent', color: '#0078d4', cursor: 'pointer', fontSize: 11.5, fontWeight: 600 }}>Edit as JSON</button>
        </div>
        <p style={{ margin: '0 0 10px', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
          Each card is one Request Type. Configure its Categories, Platforms, SharePoint routing group, and optional HelpDictionary Titles together. These Titles are looked up directly in SharePoint; they do not need an entry in List Translation Keys JSON.
        </p>
        {typesList.map((requestType: string) => (
          <div key={requestType} style={{ border: '1px solid #c7e0f4', borderRadius: 8, overflow: 'hidden', marginBottom: 12, background: '#fff' }}>
            <div style={{ background: '#f3f8fc', padding: '9px 10px', borderBottom: '1px solid #c7e0f4', display: 'flex', gap: 8, alignItems: 'center', justifyContent: 'space-between' }}>
              <div style={{ fontWeight: 700, color: '#005a9e' }}>Request Type: {requestType}</div>
              {typesList.length > 1 && <button type="button" onClick={() => handleRemoveType(requestType)} title="Remove request type" style={{ border: 'none', background: 'transparent', color: '#a80000', cursor: 'pointer' }}><i className="fa-solid fa-trash-can" /></button>}
            </div>
            <div style={{ padding: 10 }}>
              <TranslationKeyInput label="Translation key for this Request Type" value={languageKeys.requestTypes?.[requestType] || ''} onChange={(key: string) => updateRequestTypeKey(requestType, key)} />
              {Object.keys(config[requestType] || {}).map((category: string) => {
                const path: string = `${requestType}::${category}`;
                const platforms = config[requestType][category] || {};
                return (
                  <div key={category} style={{ marginTop: 12, border: '1px solid #e1dfdd', borderRadius: 6, padding: 8, background: '#faf9f8' }}>
                    <div style={{ display: 'flex', gap: 8, alignItems: 'center', justifyContent: 'space-between', marginBottom: 8 }}>
                      <div style={{ fontWeight: 700, fontSize: 12, color: '#323130' }}>Category: {category}</div>
                      <button type="button" onClick={() => removeCategoryFromCard(requestType, category)} title="Remove category" style={{ border: 'none', background: 'transparent', color: '#a80000', cursor: 'pointer' }}><i className="fa-solid fa-trash-can" /></button>
                    </div>
                    <TranslationKeyInput label="Translation key for this Category" value={languageKeys.categories?.[requestType]?.[category] || ''} onChange={(key: string) => updateCategoryKey(requestType, category, key)} />
                    {Object.keys(platforms).map((platform: string) => (
                      <div key={platform} style={{ marginTop: 8, paddingTop: 8, borderTop: '1px solid #edebe9' }}>
                        <div style={{ display: 'flex', gap: 6, alignItems: 'center', marginBottom: 6 }}>
                          <div style={{ flex: 1, fontSize: 12, fontWeight: 600 }}>Platform: {platform}</div>
                          <select value={platforms[platform]} onChange={(e) => updatePlatformTeamInCard(requestType, category, platform, e.target.value)} style={{ width: 150, padding: '4px', fontSize: 11, border: '1px solid #8a8886', borderRadius: 4 }}>
                            {availableTeams.map((team: string) => <option key={team} value={team}>{team}</option>)}
                            {availableTeams.indexOf(platforms[platform]) === -1 && <option value={platforms[platform]}>{platforms[platform] || 'No group selected'}</option>}
                          </select>
                          <button type="button" onClick={() => removePlatformFromCard(requestType, category, platform)} title="Remove platform" style={{ border: 'none', background: 'transparent', color: '#a80000', cursor: 'pointer' }}>×</button>
                        </div>
                        <TranslationKeyInput label="Translation key for this Platform" value={languageKeys.platforms?.[requestType]?.[category]?.[platform] || ''} onChange={(key: string) => updatePlatformKey(requestType, category, platform, key)} />
                      </div>
                    ))}
                    <div style={{ display: 'flex', gap: 5, marginTop: 9 }}>
                      <input value={newPlatformByPath[path] || ''} placeholder="New Platform" onChange={(e) => setNewPlatformByPath({ ...newPlatformByPath, [path]: e.target.value })} style={{ flex: 1, minWidth: 0, padding: '4px 6px', fontSize: 11, border: '1px solid #8a8886', borderRadius: 4 }} />
                      <select value={newPlatformTeamByPath[path] || availableTeams[0] || ''} onChange={(e) => setNewPlatformTeamByPath({ ...newPlatformTeamByPath, [path]: e.target.value })} style={{ width: 135, padding: 4, fontSize: 11, border: '1px solid #8a8886', borderRadius: 4 }}>
                        <option value="">Select group</option>
                        {availableTeams.map((team: string) => <option key={team} value={team}>{team}</option>)}
                      </select>
                      <button type="button" onClick={() => addPlatformToCard(requestType, category)} disabled={!(newPlatformByPath[path] || '').trim()} style={{ padding: '4px 7px', border: 'none', borderRadius: 4, color: '#fff', background: (newPlatformByPath[path] || '').trim() ? '#0078d4' : '#c8c6c4', fontSize: 11 }}>Add</button>
                    </div>
                  </div>
                );
              })}
              <div style={{ display: 'flex', gap: 6, marginTop: 10 }}>
                <input value={newCategoryByType[requestType] || ''} placeholder="New Category" onChange={(e) => setNewCategoryByType({ ...newCategoryByType, [requestType]: e.target.value })} style={{ flex: 1, padding: '5px 7px', fontSize: 12, border: '1px solid #8a8886', borderRadius: 4 }} />
                <button type="button" onClick={() => addCategoryToCard(requestType)} disabled={!(newCategoryByType[requestType] || '').trim()} style={{ padding: '5px 8px', border: 'none', borderRadius: 4, color: '#fff', background: (newCategoryByType[requestType] || '').trim() ? '#0078d4' : '#c8c6c4', fontSize: 12 }}>Add Category</button>
              </div>
            </div>
          </div>
        ))}
        <div style={{ border: '1px dashed #0078d4', borderRadius: 8, padding: 10, background: '#f8fbfd' }}>
          <div style={{ fontWeight: 700, fontSize: 12, marginBottom: 6, color: '#005a9e' }}>Add Request Type Card</div>
          <div style={{ display: 'flex', gap: 6 }}>
            <input value={newTypeName} placeholder="English Request Type value" onChange={(e) => setNewTypeName(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') handleAddType(); }} style={{ flex: 1, padding: '5px 7px', border: '1px solid #8a8886', borderRadius: 4, fontSize: 12 }} />
            <button type="button" onClick={handleAddType} disabled={!newTypeName.trim()} style={{ padding: '5px 9px', border: 'none', borderRadius: 4, color: '#fff', background: newTypeName.trim() ? '#0078d4' : '#c8c6c4', fontSize: 12, fontWeight: 600 }}>Add Card</button>
          </div>
        </div>
        <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: 10 }}><button type="button" onClick={handleResetDefaults} style={{ border: 'none', background: 'transparent', color: '#0078d4', cursor: 'pointer', fontSize: 11.5, textDecoration: 'underline' }}>Reset to Default Classification</button></div>
      </div>
    );
  }

  if (showTranslations) {
    return (
      <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
          <div style={{ fontWeight: 600, color: '#201f1e' }}>Dropdown Value Translations</div>
          <button type="button" onClick={() => setShowTranslations(false)} style={{ border: 'none', background: 'transparent', color: '#0078d4', cursor: 'pointer', fontSize: 12 }}>← Back to routing</button>
        </div>
        <div style={{ background: '#f3f8fc', border: '1px solid #c7e0f4', borderRadius: 6, padding: '9px 10px', marginBottom: 12, fontSize: 11.5, lineHeight: '1.4' }}>
          Enter the <strong>HelpDictionary Title</strong> for each option value. The English value shown on the left is always what is saved and used for routing; only the text users see is translated.
        </div>
        {typesList.map((requestType: string) => (
          <div key={requestType} style={{ border: '1px solid #d2d0ce', borderRadius: 6, padding: 10, marginBottom: 10, background: '#faf9f8' }}>
            <TranslationKeyInput label={`Request Type: ${requestType}`} value={languageKeys.requestTypes?.[requestType] || ''} onChange={(key: string) => updateRequestTypeKey(requestType, key)} />
            {Object.keys(config[requestType] || {}).map((category: string) => (
              <div key={category} style={{ marginTop: 10, paddingTop: 9, paddingLeft: 9, borderTop: '1px solid #e1dfdd', borderLeft: '3px solid #c7e0f4' }}>
                <TranslationKeyInput label={`Category: ${category}`} value={languageKeys.categories?.[requestType]?.[category] || ''} onChange={(key: string) => updateCategoryKey(requestType, category, key)} />
                {Object.keys(config[requestType][category] || {}).map((platform: string) => (
                  <div key={platform} style={{ marginTop: 7, paddingLeft: 9 }}>
                    <TranslationKeyInput label={`Platform: ${platform}`} value={languageKeys.platforms?.[requestType]?.[category]?.[platform] || ''} onChange={(key: string) => updatePlatformKey(requestType, category, platform, key)} />
                  </div>
                ))}
              </div>
            ))}
          </div>
        ))}
      </div>
    );
  }

  return (
    <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 }}>
        <div style={{ fontWeight: 600, color: '#201f1e' }}>{label}</div>
        <button
          type="button"
          onClick={() => {
            if (!isJsonMode) setRawJsonText(JSON.stringify(config, null, 2));
            setIsJsonMode(!isJsonMode);
          }}
          style={{
            border: 'none',
            background: 'transparent',
            color: '#0078d4',
            cursor: 'pointer',
            fontSize: 11.5,
            fontWeight: 600
          }}
        >
          {isJsonMode ? 'Visual Mode' : 'Edit as JSON'}
        </button>
      </div>

      <p style={{ margin: '0 0 10px 0', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
        Configure the 3-level cascade (<strong>Request Type → Category → Platform</strong>) and the team (SharePoint Group) assigned automatically when a user creates a new ticket.
      </p>

      <button type="button" onClick={() => setShowTranslations(true)} style={{ width: '100%', marginBottom: 12, padding: '8px 10px', border: '1px solid #0078d4', borderRadius: 5, background: '#f3f8fc', color: '#005a9e', cursor: 'pointer', fontWeight: 600, textAlign: 'left' }}>
        <span style={{ display: 'block', fontSize: 12 }}>Translate dropdown values</span>
        <span style={{ display: 'block', fontSize: 11, fontWeight: 400, marginTop: 2 }}>Set a separate HelpDictionary key for every Request Type, Category, and Platform value.</span>
      </button>

      <div
        style={{
          background: '#f3f8fc',
          border: '1px solid #c7e0f4',
          borderRadius: 6,
          padding: '9px 10px',
          marginBottom: 12
        }}
      >
        <div style={{ fontWeight: 700, fontSize: 12, color: '#005a9e', marginBottom: 6 }}>How automatic routing works</div>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 5, fontSize: 11.5, color: '#323130' }}>
          <div><strong>1. Request Type</strong> - create the top-level choice, such as Hardware or Software.</div>
          <div><strong>2. Category</strong> - add categories under the selected request type.</div>
          <div><strong>3. Platform and Team</strong> - add a platform and select the SharePoint Group that should receive the ticket.</div>
        </div>
        <div style={{ marginTop: 7, paddingTop: 6, borderTop: '1px solid #c7e0f4', fontSize: 11, color: '#605e5c' }}>
          Example: <strong>Hardware</strong> → <strong>Laptop</strong> → <strong>Windows</strong> → <strong>Iticket-IT</strong>
        </div>
      </div>

      {isJsonMode ? (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
          <div style={{ fontSize: 11.5, color: '#605e5c' }}>
            Advanced mode: edit the same routing configuration as JSON, then select <strong>Apply JSON</strong> to save it.
          </div>
          <textarea
            rows={14}
            value={rawJsonText}
            onChange={(e) => setRawJsonText(e.target.value)}
            style={{
              width: '100%',
              boxSizing: 'border-box',
              fontFamily: 'Consolas, monospace',
              fontSize: 11.5,
              padding: 8,
              borderRadius: 4,
              border: jsonError ? '1px solid #a80000' : '1px solid #8a8886'
            }}
          />
          {jsonError && <div style={{ color: '#a80000', fontSize: 11 }}>{jsonError}</div>}
          <div style={{ display: 'flex', gap: 6, justifyContent: 'flex-end' }}>
            <button
              type="button"
              onClick={() => setIsJsonMode(false)}
              style={{ padding: '4px 10px', background: '#fff', border: '1px solid #8a8886', borderRadius: 4, cursor: 'pointer', fontSize: 12 }}
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleJsonSave}
              style={{ padding: '4px 12px', background: '#0078d4', color: '#fff', border: 'none', borderRadius: 4, cursor: 'pointer', fontSize: 12, fontWeight: 600 }}
            >
              Apply JSON
            </button>
          </div>
        </div>
      ) : (
        <div>
          {/* Request Types Tabs */}
          <div style={{ fontSize: 11.5, fontWeight: 700, color: '#323130', marginBottom: 5 }}>Step 1: Request Types</div>
          <div style={{ fontSize: 11, color: '#605e5c', marginBottom: 6 }}>Select a request type to manage its categories and platforms.</div>
          <div style={{ display: 'flex', gap: 4, borderBottom: '1px solid #e1dfdd', paddingBottom: 4, marginBottom: 10, flexWrap: 'wrap' }}>
            {typesList.map((t) => (
              <div
                key={t}
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  gap: 4,
                  padding: '4px 8px',
                  borderRadius: 4,
                  background: activeType === t ? '#0078d4' : '#f3f2f1',
                  color: activeType === t ? '#fff' : '#323130',
                  fontWeight: activeType === t ? 600 : 400,
                  fontSize: 12,
                  cursor: 'pointer'
                }}
                onClick={() => setActiveType(t)}
              >
                <span>{t}</span>
                {typesList.length > 1 && (
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      handleRemoveType(t);
                    }}
                    style={{
                      border: 'none',
                      background: 'transparent',
                      color: activeType === t ? '#ffcccc' : '#a80000',
                      cursor: 'pointer',
                      fontSize: 11,
                      padding: 0
                    }}
                    title="Remove Request Type"
                  >
                    ×
                  </button>
                )}
              </div>
            ))}
          </div>

          {/* Add Request Type */}
          <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', marginBottom: 4 }}>Add a new request type</div>
          <div style={{ display: 'flex', gap: 6, marginBottom: 12 }}>
            <input
              type="text"
              placeholder="+ New Request Type"
              value={newTypeName}
              onChange={(e) => setNewTypeName(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleAddType();
              }}
              style={{
                flex: 1,
                padding: '4px 8px',
                borderRadius: 4,
                border: '1px solid #8a8886',
                fontSize: 12,
                background: '#fff'
              }}
            />
            <button
              type="button"
              onClick={handleAddType}
              disabled={!newTypeName.trim()}
              style={{
                padding: '4px 10px',
                background: newTypeName.trim() ? '#0078d4' : '#c8c6c4',
                color: '#fff',
                border: 'none',
                borderRadius: 4,
                cursor: newTypeName.trim() ? 'pointer' : 'default',
                fontSize: 12,
                fontWeight: 600
              }}
            >
              Add Type
            </button>
          </div>

          {/* Categories & Platforms for activeType */}
          <div style={{ fontSize: 11.5, fontWeight: 700, color: '#323130', marginBottom: 5 }}>
            Step 2 and 3: Categories, Platforms and Teams
          </div>
          <div style={{ fontSize: 11, color: '#605e5c', marginBottom: 6 }}>
            Configure the routing path for <strong>{activeType || 'the selected request type'}</strong>. Each platform can be assigned to a different team.
          </div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10, marginBottom: 12 }}>
            {Object.keys(currentCategories).length > 0 ? Object.keys(currentCategories).map((catName) => {
              const plats = currentCategories[catName] || {};
              const platKeys = Object.keys(plats);

              return (
                <div
                  key={catName}
                  style={{
                    background: '#f8f9fa',
                    border: '1px solid #e1dfdd',
                    borderRadius: 6,
                    padding: 8
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6, borderBottom: '1px solid #edebe9', paddingBottom: 4 }}>
                    <div style={{ fontWeight: 600, fontSize: 12.5, color: '#0078d4' }}>
                      <i className="fa-solid fa-folder-open" style={{ marginRight: 6 }} />
                      {catName}
                    </div>
                    <button
                      type="button"
                      onClick={() => handleRemoveCategory(catName)}
                      style={{
                        border: 'none',
                        background: 'transparent',
                        color: '#a80000',
                        cursor: 'pointer',
                        fontSize: 11
                      }}
                      title="Remove Category"
                    >
                      <i className="fa-solid fa-trash-can" />
                    </button>
                  </div>

                  {/* Platforms under Category */}
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 4, marginBottom: 6 }}>
                    {platKeys.map((plat) => (
                      <div
                        key={plat}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          gap: 6,
                          background: '#fff',
                          border: '1px solid #edebe9',
                          borderRadius: 4,
                          padding: '3px 6px',
                          fontSize: 11.5
                        }}
                      >
                        <span style={{ fontWeight: 500, minWidth: 70, color: '#323130' }}>{plat}:</span>
                        <select
                          value={plats[plat]}
                          onChange={(e) => handlePlatformTeamChange(catName, plat, e.target.value)}
                          style={{
                            flex: 1,
                            padding: '2px 4px',
                            borderRadius: 3,
                            border: '1px solid #c8c6c4',
                            fontSize: 11,
                            background: '#faf9f8'
                          }}
                        >
                          {availableTeams.map((tm) => (
                            <option key={tm} value={tm}>
                              {tm}
                            </option>
                          ))}
                          {availableTeams.indexOf(plats[plat]) === -1 && (
                            <option value={plats[plat]}>{plats[plat]}</option>
                          )}
                        </select>
                        <button
                          type="button"
                          onClick={() => handleRemovePlatform(catName, plat)}
                          style={{
                            border: 'none',
                            background: 'transparent',
                            color: '#a80000',
                            cursor: 'pointer',
                            fontSize: 11,
                            padding: '0 2px'
                          }}
                          title="Remove Platform"
                        >
                          ×
                        </button>
                      </div>
                    ))}
                  </div>

                  {/* Add Platform inline */}
                  {targetCatForPlat === catName ? (
                    <div style={{ display: 'flex', gap: 4, background: '#f3f2f1', padding: 4, borderRadius: 4 }}>
                      <input
                        type="text"
                        placeholder="Platform"
                        value={newPlatName}
                        onChange={(e) => setNewPlatName(e.target.value)}
                        style={{ flex: 1, padding: '3px 6px', fontSize: 11, border: '1px solid #8a8886', borderRadius: 3 }}
                      />
                      <select
                        value={newPlatTeam || availableTeams[0]}
                        onChange={(e) => setNewPlatTeam(e.target.value)}
                        style={{ width: 100, fontSize: 11, border: '1px solid #8a8886', borderRadius: 3 }}
                      >
                        {availableTeams.map((tm) => (
                          <option key={tm} value={tm}>{tm}</option>
                        ))}
                      </select>
                      <button
                        type="button"
                        onClick={() => handleAddPlatform(catName)}
                        disabled={!newPlatName.trim()}
                        style={{ padding: '3px 8px', background: '#0078d4', color: '#fff', border: 'none', borderRadius: 3, fontSize: 11, cursor: 'pointer' }}
                      >
                        Save
                      </button>
                      <button
                        type="button"
                        onClick={() => setTargetCatForPlat('')}
                        style={{ padding: '3px 6px', background: '#fff', border: '1px solid #8a8886', borderRadius: 3, fontSize: 11, cursor: 'pointer' }}
                      >
                        Cancel
                      </button>
                    </div>
                  ) : (
                    <button
                      type="button"
                      onClick={() => {
                        setTargetCatForPlat(catName);
                        setNewPlatName('');
                        setNewPlatTeam(availableTeams[0] || 'Iticket-ALL');
                      }}
                      style={{
                        border: 'none',
                        background: 'transparent',
                        color: '#0078d4',
                        cursor: 'pointer',
                        fontSize: 11,
                        padding: '2px 0',
                        fontWeight: 600
                      }}
                    >
                      + Add Platform
                    </button>
                  )}
                </div>
              );
            }) : (
              <div style={{ background: '#faf9f8', border: '1px dashed #c8c6c4', borderRadius: 6, padding: '10px', color: '#605e5c', fontSize: 11.5 }}>
                No categories have been added for <strong>{activeType || 'this request type'}</strong> yet. Use the field below to create the first category.
              </div>
            )}
          </div>

          {/* Add Category */}
          <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', marginBottom: 4 }}>Add a category under {activeType || 'the selected request type'}</div>
          <div style={{ display: 'flex', gap: 6, marginBottom: 12 }}>
            <input
              type="text"
              placeholder={`+ New Category under ${activeType}`}
              value={newCatName}
              onChange={(e) => setNewCatName(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') handleAddCategory();
              }}
              style={{
                flex: 1,
                padding: '4px 8px',
                borderRadius: 4,
                border: '1px solid #8a8886',
                fontSize: 12,
                background: '#fff'
              }}
            />
            <button
              type="button"
              onClick={handleAddCategory}
              disabled={!newCatName.trim()}
              style={{
                padding: '4px 10px',
                background: newCatName.trim() ? '#0078d4' : '#c8c6c4',
                color: '#fff',
                border: 'none',
                borderRadius: 4,
                cursor: newCatName.trim() ? 'pointer' : 'default',
                fontSize: 12,
                fontWeight: 600
              }}
            >
              Add Category
            </button>
          </div>

          <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
            <button
              type="button"
              onClick={handleResetDefaults}
              style={{
                border: 'none',
                background: 'transparent',
                color: '#0078d4',
                cursor: 'pointer',
                fontSize: 11.5,
                textDecoration: 'underline'
              }}
            >
              Reset to Default Classification
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

export default ClassificationPropertyPaneControl;
