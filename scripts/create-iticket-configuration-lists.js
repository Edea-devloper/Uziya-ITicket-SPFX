/*
 * Run in the browser console while viewing the iTicket Site Page.
 *
 * Creates and seeds exactly the lists read by utils/ConfigService.ts:
 *   Prop_FormFieldMappings, Prop_Teams, Prop_Classification, Prop_Settings.
 *
 * The old property-pane values are read from this page's CanvasContent1, so they
 * can be migrated without copying large JSON values from the page source manually.
 * The script never overwrites existing list rows unless OVERWRITE_EXISTING_ROWS is true.
 */
(async () => {
  const OVERWRITE_EXISTING_ROWS = false;
  // Set to true to select a downloaded SharePoint page-source .txt/.html file.
  // Leave false to read the iTicket web part from the currently open Site Page.
  const IMPORT_FROM_PAGE_SOURCE_FILE = false;
  const WEB_PART_ID = '9a600cc9-71df-41f0-b47e-7fd3234353b1';
  // _spPageContextInfo is not exposed on every modern SharePoint page. Derive
  // the current web and Site Page path from the browser URL instead.
  const currentUrl = new URL(window.location.href);
  const sitePathMatch = currentUrl.pathname.match(/^(.*?)(?:\/SitePages\/|\/Lists\/)/i);
  const siteUrl = currentUrl.origin + (sitePathMatch ? sitePathMatch[1] : '');
  const pageServerRelativeUrl = currentUrl.pathname;
  let digest;

  const log = (...args) => console.log('%c[iTicket configuration]', 'color:#0078d4;font-weight:bold', ...args);
  const escapeOData = (value) => String(value).replace(/'/g, "''");
  const escapeXml = (value) => String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  async function refreshDigest() {
    const response = await fetch(`${siteUrl}/_api/contextinfo`, {
      method: 'POST', headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'same-origin'
    });
    if (!response.ok) throw new Error(`Could not obtain request digest (${response.status}).`);
    digest = (await response.json()).FormDigestValue;
  }

  async function sp(path, method = 'GET', body) {
    const headers = { Accept: 'application/json;odata=nometadata' };
    if (method !== 'GET') {
      headers['Content-Type'] = 'application/json;odata=nometadata';
      headers['X-RequestDigest'] = digest;
    }
    const response = await fetch(`${siteUrl}/_api/${path}`, {
      method, headers, credentials: 'same-origin', body: body === undefined ? undefined : JSON.stringify(body)
    });
    const text = await response.text();
    if (!response.ok) throw new Error(`${method} ${path} failed (${response.status}): ${text.slice(0, 500)}`);
    return text ? JSON.parse(text) : undefined;
  }

  function fieldXml(field) {
    const attributes = `DisplayName="${escapeXml(field.name)}" Name="${escapeXml(field.name)}" StaticName="${escapeXml(field.name)}"`;
    const required = field.required ? ' Required="TRUE"' : '';
    if (field.type === 'Text') return `<Field Type="Text" ${attributes}${required} MaxLength="255" />`;
    if (field.type === 'Note') return `<Field Type="Note" ${attributes}${required} NumLines="12" RichText="FALSE" />`;
    if (field.type === 'Boolean') return `<Field Type="Boolean" ${attributes}><Default>${field.defaultValue ? 1 : 0}</Default></Field>`;
    if (field.type === 'Number') return `<Field Type="Number" ${attributes}${required} Decimals="0" />`;
    if (field.type === 'Choice') return `<Field Type="Choice" ${attributes}${required} Format="Dropdown" FillInChoice="FALSE"><CHOICES>${field.choices.map((choice) => `<CHOICE>${escapeXml(choice)}</CHOICE>`).join('')}</CHOICES></Field>`;
    throw new Error(`Unsupported field type: ${field.type}`);
  }

  async function findList(title) {
    const data = await sp(`web/lists?$filter=Title eq '${escapeOData(title)}'&$select=Id,Title,ListItemEntityTypeFullName`);
    return (data.value || [])[0];
  }

  async function ensureList(definition) {
    let list = await findList(definition.title);
    if (!list) {
      await sp('web/lists', 'POST', { BaseTemplate: 100, Title: definition.title, Description: definition.description });
      list = await findList(definition.title);
      log(`Created ${definition.title}.`);
    } else log(`Reusing ${definition.title}.`);

    const fields = await sp(`web/lists(guid'${list.Id}')/fields?$select=InternalName`);
    const existing = new Set((fields.value || []).map((field) => field.InternalName));
    for (const field of definition.fields) {
      if (!existing.has(field.name)) {
        await sp(`web/lists(guid'${list.Id}')/fields/createfieldasxml`, 'POST', {
          parameters: { SchemaXml: fieldXml(field), Options: 8 }
        });
        log(`  Added column ${field.name}.`);
      }
    }
    return list;
  }

  function getPropertiesFromCanvasContent(canvasContent) {
    let controls;
    if (canvasContent.trim().startsWith('[')) {
      // Modern pages store the canvas as a JSON array.
      controls = JSON.parse(canvasContent);
    } else {
      // Some pages return legacy HTML with JSON held in data-sp-controldata.
      const document = new DOMParser().parseFromString(canvasContent, 'text/html');
      controls = Array.from(document.querySelectorAll('[data-sp-controldata]')).map((element) => {
        const controlData = element.getAttribute('data-sp-controldata');
        return JSON.parse(controlData || '{}');
      });
    }
    const findControl = (value) => {
      if (!value || typeof value !== 'object') return undefined;
      const candidate = value;
      const properties = candidate.webPartData?.properties || candidate.properties;
      if (
        candidate.id === WEB_PART_ID ||
        candidate.webPartId === WEB_PART_ID ||
        candidate.webPartData?.id === WEB_PART_ID ||
        (properties && ('selectedListTitle' in properties || 'statusFiltersJson' in properties || 'classificationConfigJson' in properties))
      ) return candidate;
      for (const child of Object.values(candidate)) {
        const result = findControl(child);
        if (result) return result;
      }
      return undefined;
    };
    const control = controls.map(findControl).find(Boolean);
    if (!control) {
      throw new Error(`iTicket web part ${WEB_PART_ID} was not found on this page. Open the published page that contains iTicket, not a copy or an edit shell.`);
    }
    return control.webPartData?.properties || control.properties || {};
  }

  function getPropertiesFromPageSource(pageSource) {
    // "View source" pages contain a JSON object assigned to this variable.
    // Its page.Content.CanvasContent1 is the exact saved property-pane data.
    const contextMatch = pageSource.match(/(?:const|let|var)\s+spClientSidePageContext\s*=\s*({[\s\S]*?})\s*;\s*try\s*\{/i);
    if (!contextMatch) {
      throw new Error('The selected file does not contain spClientSidePageContext. Select the full SharePoint page-source file.');
    }
    let pageContext;
    try {
      pageContext = JSON.parse(contextMatch[1]);
    } catch {
      throw new Error('The page-source context could not be parsed as JSON. Select the complete, unedited page-source file.');
    }
    const canvasContent = pageContext?.page?.Content?.CanvasContent1 || pageContext?.page?.CanvasContent1 || '';
    if (!canvasContent) {
      throw new Error('CanvasContent1 was not found in the selected page-source file.');
    }
    return getPropertiesFromCanvasContent(canvasContent);
  }

  async function readPageSourceFile() {
    return new Promise((resolve, reject) => {
      const input = document.createElement('input');
      input.type = 'file';
      input.accept = '.txt,.html,text/plain,text/html';
      input.onchange = () => {
        const file = input.files && input.files[0];
        if (!file) { reject(new Error('No page-source file was selected.')); return; }
        const reader = new FileReader();
        reader.onerror = () => reject(new Error(`Could not read "${file.name}".`));
        reader.onload = () => resolve(String(reader.result || ''));
        reader.readAsText(file);
      };
      input.click();
    });
  }

  async function getOldWebPartProperties() {
    if (IMPORT_FROM_PAGE_SOURCE_FILE) {
      const pageSource = await readPageSourceFile();
      return getPropertiesFromPageSource(pageSource);
    }
    if (!/\/SitePages\//i.test(pageServerRelativeUrl)) {
      throw new Error('Open the iTicket Site Page before running this script, or set IMPORT_FROM_PAGE_SOURCE_FILE to true.');
    }
    const page = await sp(`web/getfilebyserverrelativeurl('${escapeOData(pageServerRelativeUrl)}')/listitemallfields?$select=CanvasContent1,LayoutWebpartsContent`);
    return getPropertiesFromCanvasContent(page.CanvasContent1 || page.LayoutWebpartsContent || '');
  }

  function parseJson(value, key, fallback) {
    if (!value) return fallback;
    try { return JSON.parse(value); }
    catch { throw new Error(`The old ${key} property is not valid JSON.`); }
  }

  function buildSeedRows(properties) {
    const newMappings = parseJson(properties.newFormFieldMappingJson, 'newFormFieldMappingJson', []);
    const editMappings = parseJson(properties.editFormFieldMappingJson, 'editFormFieldMappingJson', []);
    const classifications = parseJson(properties.classificationConfigJson, 'classificationConfigJson', {});
    const formRows = [];
    [...newMappings, ...editMappings].forEach((mapping, index) => formRows.push({
      Title: mapping.formFieldKey,
      FormType: index < newMappings.length ? 'New' : 'Edit',
      ListColumnInternalName: mapping.listColumnInternalName,
      Label: mapping.label || '', IsRequired: !!mapping.required,
      ShowWeeks: !!mapping.showWeeks, SortOrder: (index < newMappings.length ? index : index - newMappings.length) + 1
    }));

    const classificationRows = [];
    Object.keys(classifications).forEach((requestType) => Object.keys(classifications[requestType] || {}).forEach((category) =>
      Object.keys(classifications[requestType][category] || {}).forEach((platform) => classificationRows.push({
        Title: platform, RequestType: requestType, Category: category,
        Team: classifications[requestType][category][platform] || '', SortOrder: classificationRows.length + 1
      }))
    ));

    const managerGroupName = properties.managerGroupName || 'ITicket-Manager';
    const teams = [...new Set([managerGroupName, ...classificationRows.map((row) => row.Team).filter(Boolean)])];
    return {
      formRows,
      teamRows: teams.map((title, index) => ({ Title: title, IsManagerGroup: title === managerGroupName, SortOrder: index + 1 })),
      classificationRows,
      settingRows: [
        { Title: 'TicketListTitle', SettingValue: properties.selectedListTitle || '', ValueType: 'Text' },
        { Title: 'CommentsListTitle', SettingValue: properties.commentsListTitle || '', ValueType: 'Text' },
        { Title: 'HelpDictionaryListTitle', SettingValue: properties.helpDictionaryListTitle || '', ValueType: 'Text' },
        { Title: 'WebPartTitle', SettingValue: properties.webPartTitle || '', ValueType: 'Text' },
        { Title: 'LogoUrl', SettingValue: properties.logoUrl || '', ValueType: 'Text' },
        { Title: 'StatusColumnInternalName', SettingValue: properties.statusColumnInternalName || 'Status', ValueType: 'Text' },
        { Title: 'ColumnsJson', SettingValue: properties.columnsJson || '[]', ValueType: 'JSON' },
        { Title: 'PageSize', SettingValue: JSON.stringify(properties.pageSize || 10), ValueType: 'JSON' },
        { Title: 'EnableSorting', SettingValue: JSON.stringify(properties.enableSorting !== false), ValueType: 'JSON' },
        { Title: 'DefaultSortColumn', SettingValue: properties.defaultSortColumn || 'id', ValueType: 'Text' },
        { Title: 'DefaultSortAscending', SettingValue: JSON.stringify(properties.defaultSortAscending === true || String(properties.defaultSortAscending) === 'true'), ValueType: 'JSON' },
        { Title: 'EnablePagination', SettingValue: JSON.stringify(properties.enablePagination !== false), ValueType: 'JSON' },
        { Title: 'CommentsFormFieldMappingJson', SettingValue: properties.commentsFormFieldMappingJson || '[]', ValueType: 'JSON' },
        { Title: 'Status_Filter_Tabs', SettingValue: properties.statusFiltersJson || '[]', ValueType: 'JSON' },
        { Title: 'listTranslationKeys', SettingValue: properties.listTranslationKeys || '{}', ValueType: 'JSON' },
        { Title: 'classificationLanguageKeysJson', SettingValue: properties.classificationLanguageKeysJson || '{}', ValueType: 'JSON' }
      ]
    };
  }

  // A platform can occur in more than one request-type/category combination,
  // and a form-field key can occur in both New and Edit forms. Use the full
  // logical key rather than Title alone when deciding whether a row exists.
  function rowKey(listTitle, item) {
    if (listTitle === 'Prop_FormFieldMappings') return `${item.FormType || ''}|${item.Title || ''}`;
    if (listTitle === 'Prop_Classification') return `${item.RequestType || ''}|${item.Category || ''}|${item.Title || ''}`;
    return String(item.Title || '');
  }

  function identitySelect(listTitle) {
    if (listTitle === 'Prop_FormFieldMappings') return 'Id,Title,FormType';
    if (listTitle === 'Prop_Classification') return 'Id,Title,RequestType,Category';
    return 'Id,Title';
  }

  async function upsertRows(list, rows) {
    const existing = await sp(`web/lists(guid'${list.Id}')/items?$select=${identitySelect(list.Title)}&$top=5000`);
    const byKey = new Map((existing.value || []).map((item) => [rowKey(list.Title, item), item]));
    for (const row of rows) {
      const oldItem = byKey.get(rowKey(list.Title, row));
      if (oldItem) { log(`  Kept existing ${list.Title}: ${rowKey(list.Title, row)}`); continue; }
      // odata=nometadata requests must not send the legacy __metadata wrapper.
      await sp(`web/lists(guid'${list.Id}')/items`, 'POST', row);
    }
  }

  // REST MERGE is separate so existing rows can be refreshed when explicitly requested.
  async function mergeExistingRows(list, rows) {
    if (!OVERWRITE_EXISTING_ROWS) return;
    const existing = await sp(`web/lists(guid'${list.Id}')/items?$select=${identitySelect(list.Title)}&$top=5000`);
    const byKey = new Map((existing.value || []).map((item) => [rowKey(list.Title, item), item]));
    for (const row of rows) {
      const item = byKey.get(rowKey(list.Title, row));
      if (item) {
        const response = await fetch(`${siteUrl}/_api/web/lists(guid'${list.Id}')/items(${item.Id})`, {
          method: 'POST', credentials: 'same-origin',
          headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-RequestDigest': digest, 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' },
          body: JSON.stringify(row)
        });
        if (!response.ok) throw new Error(`Could not update ${list.Title} item "${row.Title}" (${response.status}).`);
      }
    }
  }

  const definitions = [
    { title: 'Prop_FormFieldMappings', description: 'New and Edit iTicket form field mappings', fields: [{ name: 'FormType', type: 'Choice', choices: ['New', 'Edit'], required: true }, { name: 'ListColumnInternalName', type: 'Text', required: true }, { name: 'Label', type: 'Text' }, { name: 'IsRequired', type: 'Boolean' }, { name: 'ShowWeeks', type: 'Boolean' }, { name: 'SortOrder', type: 'Number', required: true }] },
    { title: 'Prop_Teams', description: 'iTicket routing teams and manager group', fields: [{ name: 'IsManagerGroup', type: 'Boolean' }, { name: 'SortOrder', type: 'Number', required: true }] },
    { title: 'Prop_Classification', description: 'iTicket request type, category, platform and team routing', fields: [{ name: 'RequestType', type: 'Text', required: true }, { name: 'Category', type: 'Text', required: true }, { name: 'Team', type: 'Text' }, { name: 'SortOrder', type: 'Number', required: true }] },
    { title: 'Prop_Settings', description: 'iTicket JSON and text settings', fields: [{ name: 'SettingValue', type: 'Note', required: true }, { name: 'ValueType', type: 'Choice', choices: ['Text', 'JSON'], required: true }] }
  ];

  try {
    await refreshDigest();
    const seed = buildSeedRows(await getOldWebPartProperties());
    log(`Found ${seed.formRows.length} form mappings, ${seed.teamRows.length} teams, ${seed.classificationRows.length} classifications and ${seed.settingRows.length} settings.`);
    const lists = await Promise.all(definitions.map(ensureList));
    await upsertRows(lists[0], seed.formRows);
    await upsertRows(lists[1], seed.teamRows);
    await upsertRows(lists[2], seed.classificationRows);
    await upsertRows(lists[3], seed.settingRows);
    await Promise.all([mergeExistingRows(lists[0], seed.formRows), mergeExistingRows(lists[1], seed.teamRows), mergeExistingRows(lists[2], seed.classificationRows), mergeExistingRows(lists[3], seed.settingRows)]);
    log('Done. Refresh the iTicket page after deploying the list-backed web part.');
  } catch (error) { console.error('[iTicket configuration] Failed:', error); }
})();
