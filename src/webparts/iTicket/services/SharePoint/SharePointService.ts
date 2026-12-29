import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ICommentMention, ITicket, ITicketLogItem, ITicketCommentItem } from '../../interfaces/ITicket';
import { IITicketListNames } from '../../constants/ListNames';
import { ISpListOption, ISpFieldOption, STANDARD_TICKET_FIELDS } from '../../interfaces/IConfigModels';
import { CONFIGURATION_SITE_URL } from '../../utils/configListUrls';
import { IPeoplePickerContext, IPeoplePickerUserItem, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import SPPeopleSearchService from '@pnp/spfx-controls-react/lib/services/PeopleSearchService';


/**
 * Central data-access layer for iTicket. Components use this service to
 * retrieve, create, update, and delete SharePoint data instead of calling
 * SharePoint REST endpoints directly.
 */
export class SharePointService {
  private context?: WebPartContext;
  private webUrl: string;

  constructor(context?: WebPartContext) {
    this.context = context;
    // Do not use the Teams/SharePoint host page URL. All iTicket list, group
    // and user-profile SharePoint requests belong to the configured site.
    this.webUrl = CONFIGURATION_SITE_URL.replace(/\/$/, '');
  }

  private api(path: string): string {
    return `${this.webUrl}/_api/${path}`;
  }

  private getListUrl(listTitleOrId: string, suffix: string = ''): string {
    const isGuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(listTitleOrId);
    if (isGuid) {
      return this.api(`web/lists(guid'${listTitleOrId}')${suffix}`);
    }
    return this.api(`web/lists/getByTitle('${encodeURIComponent(listTitleOrId)}')${suffix}`);
  }

  /**
   * Fetch all non-hidden generic lists from the configured iTicket site.
   */
  public async getSiteLists(): Promise<ISpListOption[]> {
    if (!this.context || !this.webUrl) {
      return [
        { key: IITicketListNames.Tickets, text: `${IITicketListNames.Tickets} (Demo)` },
        { key: 'ITicket Tickets', text: 'ITicket Tickets' },
        { key: 'Tickets', text: 'Tickets' },
        { key: 'Helpdesk Tickets', text: 'Helpdesk Tickets' }
      ];
    }

    try {
      const url: string = this.api("web/lists?$filter=Hidden eq false and BaseType eq 0&$select=Id,Title,ItemCount&$orderby=Title");
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (!res.ok) {
        return [
          { key: IITicketListNames.Tickets, text: IITicketListNames.Tickets }
        ];
      }
      const json: { value: Array<{ Id: string; Title: string; ItemCount?: number }> } = await res.json();
      const lists: ISpListOption[] = (json.value || []).map(l => ({
        key: l.Title,
        text: `${l.Title}${l.ItemCount !== undefined ? ` (${l.ItemCount} items)` : ''}`,
        itemCount: l.ItemCount
      }));

      return lists.length > 0 ? lists : [{ key: IITicketListNames.Tickets, text: IITicketListNames.Tickets }];
    } catch (e) {
      console.warn('getSiteLists error, using fallback:', e);
      return [
        { key: IITicketListNames.Tickets, text: IITicketListNames.Tickets }
      ];
    }
  }

  private _groupUsersCache: Map<string, string[]> = new Map<string, string[]>();
  private _currentUserGroupsPromise: Promise<string[]> | undefined;
  private _peopleSearchService?: SPPeopleSearchService;

  /** Fetch all SharePoint groups that the signed-in user belongs to. */
  /** Retrieves the current user's SharePoint groups for manager and IT access checks. */
  public async getCurrentUserGroups(): Promise<string[]> {
    const ctx = this.context;
    if (!ctx || !this.webUrl) return [];

    if (!this._currentUserGroupsPromise) {
      this._currentUserGroupsPromise = (async (): Promise<string[]> => {
        try {
          const url: string = this.api('web/currentuser?$select=Groups/Title&$expand=Groups');
          const res: SPHttpClientResponse = await ctx.spHttpClient.get(
            url,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
          );
          if (!res.ok) return [];

          const json: { Groups?: Array<{ Title?: string }> } = await res.json();
          return (json.Groups || []).map((group: { Title?: string }): string => (group.Title || '').trim()).filter(Boolean);
        } catch (e) {
          console.warn('Could not fetch current user groups:', e);
          return [];
        }
      })();
    }

    return this._currentUserGroupsPromise;
  }

  /** Check whether the signed-in user directly belongs to a SharePoint group. */
  /** Returns true if the current user belongs to the group, or to any of the groups when an array is given. */
  public async isCurrentUserMemberOfGroup(groupName: string | string[]): Promise<boolean> {
    const expected: string[] = (Array.isArray(groupName) ? groupName : [groupName])
      .map((name: string): string => (name || '').trim().toLowerCase())
      .filter(Boolean);
    if (expected.length === 0) return false;

    try {
      const groups: string[] = await this.getCurrentUserGroups();
      return groups.some(
        (groupTitle: string): boolean => expected.indexOf(groupTitle.trim().toLowerCase()) !== -1
      );
    } catch (e) {
      console.warn(`Could not verify membership of group(s) "${expected.join(', ')}":`, e);
      return false;
    }
  }

  /**
   * Fetch SharePoint Site Groups
   */
  public async getSiteGroups(): Promise<Array<{ id: number; title: string }>> {
    if (!this.context || !this.webUrl) {
      return [];
    }
    try {
      const url: string = this.api('web/sitegroups?$select=Id,Title&$orderby=Title');
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (!res.ok) return [];
      const json: { value?: Array<{ Id: number; Title: string }> } = await res.json();
      return (json.value || []).map((g: { Id: number; Title: string }) => ({ id: Number(g.Id), title: String(g.Title || '') }));
    } catch {
      return [];
    }
  }

  /**
   * Fetch Users belonging to a SharePoint Group
   */
  public async getGroupUsers(groupName: string): Promise<string[]> {
    if (!this.context || !this.webUrl || !groupName) {
      return [];
    }
    const cleanGroup: string = groupName.trim();
    if (!cleanGroup) return [];

    if (this._groupUsersCache.has(cleanGroup)) {
      return this._groupUsersCache.get(cleanGroup) || [];
    }

    try {
      const url: string = this.api(`web/sitegroups/getByName('${encodeURIComponent(cleanGroup)}')/users?$filter=PrincipalType eq 1&$select=Id,Title,Email,UserPrincipalName`);
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (res.ok) {
        const json: { value?: Array<{ Id: number; Title: string }> } = await res.json();
        const users: string[] = (json.value || [])
          .map((u: { Id: number; Title: string }) => String(u.Title || '').trim())
          .filter((t: string) => t.length > 0 && !/system|sharing/i.test(t));

        if (users.length > 0) {
          this._groupUsersCache.set(cleanGroup, users);
          return users;
        }
      }

      // If getByName fails (e.g. special characters), query sitegroups and find matching group
      const allGroupsUrl: string = this.api('web/sitegroups?$expand=Users&$select=Id,Title,Users/Id,Users/Title,Users/PrincipalType');
      const allRes: SPHttpClientResponse = await this.context.spHttpClient.get(
        allGroupsUrl,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (allRes.ok) {
        const allJson: { value?: Array<{ Title: string; Users?: Array<{ Title: string; PrincipalType: number }> }> } = await allRes.json();
        const found = (allJson.value || []).find((g: { Title: string }) => g.Title && g.Title.toLowerCase() === cleanGroup.toLowerCase());
        if (found && found.Users) {
          const users: string[] = found.Users
            .filter((u: { Title: string; PrincipalType: number }) => u.PrincipalType === 1 || u.PrincipalType === undefined)
            .map((u: { Title: string; PrincipalType: number }) => String(u.Title || '').trim())
            .filter((t: string) => t.length > 0 && !/system|sharing/i.test(t));
          if (users.length > 0) {
            this._groupUsersCache.set(cleanGroup, users);
            return users;
          }
        }
      }
    } catch (e) {
      console.warn(`Could not load users for group "${groupName}":`, e);
    }

    return [];
  }

  /**
   * Fetch list fields/columns for the selected list
   */
  /** Retrieves list field metadata used to validate mappings and serialize values correctly. */
  public async getListFields(listTitleOrId: string, strict: boolean = false): Promise<ISpFieldOption[]> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      if (strict) throw new Error('SharePoint context and a list name are required.');
      return STANDARD_TICKET_FIELDS.map(f => ({
        key: f.internalName,
        text: f.displayName,
        type: 'Text'
      }));
    }

    try {
      const url: string = this.getListUrl(listTitleOrId, "/fields?$filter=Hidden eq false and ReadOnlyField eq false&$select=InternalName,Title,TypeAsString,LookupList,LookupField&$orderby=Title");
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (!res.ok) {
        if (strict) {
          throw new Error(`Unable to load fields for "${listTitleOrId}" (${res.status} ${res.statusText}).`);
        }
        return STANDARD_TICKET_FIELDS.map(f => ({
          key: f.internalName,
          text: f.displayName,
          type: 'Text'
        }));
      }
      const json: { value: Array<{ InternalName: string; Title: string; TypeAsString: string; LookupList?: string; LookupField?: string }> } = await res.json();
      const fields: ISpFieldOption[] = (json.value || []).map(f => ({
        key: f.InternalName,
        text: `${f.Title} (${f.InternalName})`,
        type: f.TypeAsString,
        lookupListId: f.LookupList ? String(f.LookupList).replace(/[{}]/g, '') : undefined,
        lookupField: f.LookupField || undefined
      }));

      if (strict && fields.length === 0) {
        throw new Error(`The list "${listTitleOrId}" has no readable fields.`);
      }
      return fields.length > 0 ? fields : STANDARD_TICKET_FIELDS.map(f => ({
        key: f.internalName,
        text: f.displayName,
        type: 'Text'
      }));
    } catch (e) {
      if (strict) throw e;
      console.warn('getListFields error, using fallback:', e);
      return STANDARD_TICKET_FIELDS.map(f => ({
        key: f.internalName,
        text: f.displayName,
        type: 'Text'
      }));
    }
  }

  public async getStatusChoices(listTitleOrId?: string, statusColumnName?: string): Promise<string[]> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      return ['New', 'In Progress', 'Waiting', 'Closed', 'Rejected'];
    }

    const colName = statusColumnName || 'TicketStatus';
    try {
      const url = this.getListUrl(listTitleOrId, `/fields?$filter=InternalName eq '${colName}' or Title eq '${colName}' or InternalName eq 'TicketStatus' or InternalName eq 'Status'`);
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (res.ok) {
        const data = await res.json();
        const fields = data.value || [];
        for (const field of fields) {
          if (field.Choices && Array.isArray(field.Choices) && field.Choices.length > 0) {
            return field.Choices;
          }
          if (field.Choices && typeof field.Choices === 'object' && 'results' in field.Choices && Array.isArray(field.Choices.results) && field.Choices.results.length > 0) {
            return field.Choices.results;
          }
        }
      }
    } catch (e) {
      console.warn('Could not load status choices from list', e);
    }

    return ['New', 'In Progress', 'Waiting', 'Closed', 'Rejected'];
  }

  /**
   * Fetch the configured Choices for an arbitrary list column, used to populate
   * dropdowns dynamically when a form field is mapped to a Choice-type column.
   */
  public async getFieldChoices(listTitleOrId: string | undefined, internalName: string | undefined): Promise<string[]> {
    if (!this.context || !this.webUrl || !listTitleOrId || !internalName) {
      return [];
    }
    try {
      const url = this.getListUrl(listTitleOrId, `/fields?$filter=InternalName eq '${internalName}'`);
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (res.ok) {
        const data = await res.json();
        const fields = data.value || [];
        for (const field of fields) {
          if (field.Choices && Array.isArray(field.Choices) && field.Choices.length > 0) {
            return field.Choices;
          }
          if (field.Choices && typeof field.Choices === 'object' && 'results' in field.Choices && Array.isArray(field.Choices.results) && field.Choices.results.length > 0) {
            return field.Choices.results;
          }
        }
      }
    } catch (e) {
      console.warn(`Could not load choices for field '${internalName}'`, e);
    }
    return [];
  }

  private _listFieldNamesCache: Map<string, Set<string>> = new Map();

  private async getListFieldInternalNames(listTitleOrId: string): Promise<Set<string>> {
    if (this._listFieldNamesCache.has(listTitleOrId)) {
      return this._listFieldNamesCache.get(listTitleOrId)!;
    }
    try {
      const fields = await this.getListFields(listTitleOrId);
      const set = new Set<string>(fields.map(f => f.key));
      this._listFieldNamesCache.set(listTitleOrId, set);
      return set;
    } catch {
      return new Set<string>();
    }
  }

  private spValueToText(value: unknown): string {
    if (value === undefined || value === null) return '';
    if (Array.isArray(value)) return value.map((entry: unknown): string => this.spValueToText(entry)).filter(Boolean).join(', ');
    if (typeof value === 'object') {
      const record: Record<string, unknown> = value as Record<string, unknown>;
      if (Array.isArray(record.results)) return this.spValueToText(record.results);
      if (record.LookupValue !== undefined) return String(record.LookupValue);
      if (record.Title !== undefined) return String(record.Title);
      if (record.DisplayName !== undefined) return String(record.DisplayName);
      if (record.EMail !== undefined) return String(record.EMail);
      if (record.Label !== undefined) return String(record.Label);
      if (record.Description !== undefined) return String(record.Description);
      if (record.Url !== undefined) return String(record.Url);
    }
    return String(value);
  }

  private extractPersonEmail(val: unknown): string | undefined {
    if (!val) return undefined;
    if (typeof val === 'string') {
      const trimmed = val.trim();
      if (trimmed.indexOf('@') !== -1 && !trimmed.includes(' ')) return trimmed;
      if (trimmed.indexOf('|') !== -1) {
        const parts = trimmed.split('|');
        const emailPart = parts[parts.length - 1];
        if (emailPart && emailPart.includes('@')) return emailPart.trim();
      }
      return undefined;
    }
    if (typeof val === 'object') {
      const record = val as Record<string, unknown>;
      if (record.EMail && typeof record.EMail === 'string' && record.EMail.includes('@')) return record.EMail.trim();
      if (record.Email && typeof record.Email === 'string' && record.Email.includes('@')) return record.Email.trim();
      if (record.UserPrincipalName && typeof record.UserPrincipalName === 'string' && record.UserPrincipalName.includes('@')) return record.UserPrincipalName.trim();
      if (record.UserName && typeof record.UserName === 'string' && record.UserName.includes('@')) return record.UserName.trim();
      if (record.Name && typeof record.Name === 'string') {
        const nameStr = record.Name.trim();
        if (nameStr.includes('@')) {
          const parts = nameStr.split('|');
          const emailPart = parts[parts.length - 1];
          if (emailPart && emailPart.includes('@')) return emailPart.trim();
        }
      }
    }
    return undefined;
  }

  private mapSpItemToTicket(
    i: Record<string, unknown>,
    statusColumnName?: string,
    fieldMappings?: Record<string, string>
  ): ITicket {
    const mappedValue = (formFieldKey: string, fallbackNames: string[]): unknown => {
      const mappedName: string | undefined = fieldMappings?.[formFieldKey];
      if (mappedName && i[mappedName] !== undefined && i[mappedName] !== null) return i[mappedName];
      for (const name of fallbackNames) {
        if (i[name] !== undefined && i[name] !== null) return i[name];
      }
      return undefined;
    };

    let statusVal: string = 'New';
    if (statusColumnName && i[statusColumnName] !== undefined && i[statusColumnName] !== null) {
      statusVal = this.spValueToText(i[statusColumnName]);
    } else if (i.TicketStatus !== undefined && i.TicketStatus !== null) {
      statusVal = this.spValueToText(i.TicketStatus);
    } else if (i.Status !== undefined && i.Status !== null) {
      statusVal = this.spValueToText(i.Status);
    } else if (i.State !== undefined && i.State !== null) {
      statusVal = this.spValueToText(i.State);
    }

    const mappedStatus: unknown = mappedValue('status', []);
    if (mappedStatus !== undefined) statusVal = this.spValueToText(mappedStatus);

    const descVal: string = this.spValueToText(mappedValue('description', ['TicketDescription', 'Description', 'Description0']));
    const titleVal: string = this.spValueToText(mappedValue('title', ['Title']));
    const teamVal: string = this.spValueToText(mappedValue('team', ['AssignedTeam']));
    const ownerVal: string = this.spValueToText(mappedValue('owner', ['TreatmentBy', 'AssigneeName', 'Assignee', 'TreatedBy']));
    const startDateVal: unknown = mappedValue('startDate', ['StartDate']);
    const dueDateVal: unknown = mappedValue('dueDate', ['DueDate']);
    const criticalVal: unknown = mappedValue('critical', ['IsCritical', 'Critical']);
    const notifyVal: unknown = mappedValue('notify', ['NotifyRequester', 'NotifyOnTreatmentStart']);
    const rejectReasonVal: unknown = mappedValue('rejectReason', ['RejectReason']);
    const faultDescriptionVal: unknown = mappedValue('faultDescription', ['FaultDescription']);

    const reqNameVal: string | undefined = i.RequesterName
      ? this.spValueToText(i.RequesterName)
      : i.Requester
      ? this.spValueToText(i.Requester)
      : i.Author && typeof i.Author === 'object' && 'Title' in (i.Author as Record<string, unknown>)
      ? String((i.Author as Record<string, unknown>).Title)
      : undefined;

    const mappedRequester = mappedValue('requester', ['RequesterName', 'Requester']);
    const reqEmailVal: string | undefined =
      this.extractPersonEmail(mappedRequester) ||
      this.extractPersonEmail(i.RequesterName) ||
      this.extractPersonEmail(i.Requester) ||
      this.extractPersonEmail(i.RequesterEmail) ||
      this.extractPersonEmail(i.Author);

    const mappedOwner = mappedValue('owner', ['TreatmentBy', 'AssigneeName', 'Assignee', 'TreatedBy']);
    const assigneeVal: string | undefined = ownerVal || undefined;
    const assigneeEmailVal: string | undefined =
      this.extractPersonEmail(mappedOwner) ||
      this.extractPersonEmail(i.TreatmentBy) ||
      this.extractPersonEmail(i.TreatedBy) ||
      this.extractPersonEmail(i.AssigneeName) ||
      this.extractPersonEmail(i.Assignee) ||
      this.extractPersonEmail(i.AssigneeEmail);
    const isCrit: boolean = Boolean(criticalVal);
    const isNotify: boolean = Boolean(notifyVal);

    let attachedFiles: string[] = [];
    const attachmentUrls: Record<string, string> = {};
    const addAttachment = (attachment: { FileName?: string; ServerRelativeUrl?: string }): void => {
      const fileName: string = attachment.FileName || '';
      if (!fileName) return;
      attachedFiles.push(fileName);
      if (attachment.ServerRelativeUrl) {
        // ServerRelativeUrl already contains the site path (for example,
        // /sites/EdeaCode/Lists/ITicket/Attachments/122/file.jpg). Resolve it
        // against the configured site instead of prefixing the full site URL,
        // which would duplicate the path and result in a 404.
        const attachmentUrl: URL = new URL(attachment.ServerRelativeUrl, this.webUrl);
        // SharePoint normally serves the raw file URL as a download. web=1
        // explicitly launches supported Office formats in Office for the web.
        if (/\.(docx?|xlsx?|xlsm|pptx?|ppsx?)$/i.test(fileName)) {
          attachmentUrl.searchParams.set('web', '1');
        }
        attachmentUrls[fileName] = attachmentUrl.toString();
      }
    };
    if (Array.isArray(i.AttachmentFiles)) {
      (i.AttachmentFiles as Array<{ FileName?: string; ServerRelativeUrl?: string }>).forEach(addAttachment);
    } else if (i.AttachmentFiles && typeof i.AttachmentFiles === 'object' && 'results' in (i.AttachmentFiles as Record<string, unknown>)) {
      const results = (i.AttachmentFiles as { results: Array<{ FileName?: string; ServerRelativeUrl?: string }> }).results;
      if (Array.isArray(results)) {
        results.forEach(addAttachment);
      }
    }

    return {
      ...i,
      id: Number(i.Id || i.ID),
      title: titleVal,
      description: descVal,
      faultDescription: faultDescriptionVal ? this.spValueToText(faultDescriptionVal) : undefined,
      requestType: this.spValueToText(i.RequestType || i.requestType || i.Request_x0020_Type),
      category: this.spValueToText(i.Category || i.category),
      platform: this.spValueToText(i.Platform || i.platform || i.Subcategory || i.subcategory),
      assignedTeam: teamVal,
      requester: reqNameVal || '—',
      requesterEmail: reqEmailVal,
      language: this.spValueToText(i.Language || i.language),
      status: statusVal,
      treatedBy: assigneeVal,
      treatedByEmail: assigneeEmailVal,
      reAssign: Boolean(i.ReAssign || i.reAssign),
      reAssignDate: i.ReAssignDate ? String(i.ReAssignDate) : undefined,
      reClassify: Boolean(i.ReClassify || i.Reclassify || i.reClassify || i.reclassify),
      startDate: startDateVal ? String(startDateVal) : undefined,
      dueDate: dueDateVal ? String(dueDateVal) : undefined,
      critical: isCrit,
      notifyOnTreatmentStart: isNotify,
      rejectReason: this.spValueToText(rejectReasonVal),
      completedDate: i.CompletedDate ? String(i.CompletedDate) : undefined,
      closedDate: i.ClosedDate ? String(i.ClosedDate) : undefined,
      reopenedDate: i.ReopenedDate ? String(i.ReopenedDate) : undefined,
      returnToInProgress: Boolean(i.ReturnToInProgress || i.returnToInProgress),
      autoCloseDate: i.AutoCloseDate ? String(i.AutoCloseDate) : undefined,
      created: i.Created ? String(i.Created) : undefined,
      modified: i.Modified ? String(i.Modified) : undefined,
      files: attachedFiles,
      attachmentUrls
    };
  }

  private buildSpItemPayload(item: Partial<ITicket>, fieldSet?: Set<string>, fieldMappings?: Record<string, string>): Record<string, unknown> {
    const body: Record<string, unknown> = {};

    const mappedName = (formFieldKey: string): string | undefined => fieldMappings?.[formFieldKey];

    const findField = (candidates: Array<string | undefined>): string | undefined => {
      const activeCandidates = candidates.filter((c): c is string => Boolean(c));
      if (!fieldSet || fieldSet.size === 0) return activeCandidates[0];
      const fieldList: string[] = Array.from(fieldSet);
      for (let i = 0; i < activeCandidates.length; i++) {
        const candLower = activeCandidates[i].toLowerCase();
        for (let j = 0; j < fieldList.length; j++) {
          if (fieldList[j].toLowerCase() === candLower) return fieldList[j];
        }
      }
      return undefined;
    };

    if (item.title !== undefined) {
      const titleCol = findField([mappedName('title'), 'Title', 'title']) || 'Title';
      body[titleCol] = item.title;
    }

    if (item.description !== undefined) {
      const descCol = findField([mappedName('description'), 'TicketDescription', 'Description', 'Description0', 'ticketdescription']);
      if (descCol) body[descCol] = item.description;
    }

    if (item.faultDescription !== undefined) {
      const faultCol = findField([mappedName('faultDescription'), 'FaultDescription', 'faultdescription']);
      if (faultCol) body[faultCol] = item.faultDescription;
    }

    if (item.requester !== undefined) {
      const reqCol = findField([mappedName('requester'), 'RequesterName', 'Requester', 'requestername', 'requester']) || 'RequesterName';
      body[reqCol] = item.requester;
    }

    if (item.requesterEmail !== undefined) {
      const reqEmailCol = findField(['RequesterEmail', 'requesteremail']);
      if (reqEmailCol) body[reqEmailCol] = item.requesterEmail;
    }

    if (item.requestType !== undefined) {
      const reqTypeCol = findField([mappedName('requestType'), 'RequestType', 'requesttype', 'Request_x0020_Type']);
      if (reqTypeCol) body[reqTypeCol] = item.requestType;
    }

    if (item.category !== undefined) {
      const catCol = findField([mappedName('category'), 'Category', 'category']);
      if (catCol) body[catCol] = item.category;
    }

    if (item.platform !== undefined) {
      const platCol = findField([mappedName('platform'), 'Platform', 'platform', 'Subcategory', 'subcategory']);
      if (platCol) body[platCol] = item.platform;
    }

    if (item.assignedTeam !== undefined) {
      const teamCol = findField([mappedName('team'), 'AssignedTeam', 'Team', 'assignedteam', 'team']);
      if (teamCol) body[teamCol] = item.assignedTeam;
    }

    if (item.status !== undefined) {
      const statusCol = findField([mappedName('status'), 'TicketStatus', 'Status', 'State', 'ticketstatus', 'status']) || 'TicketStatus';
      body[statusCol] = item.status;
    }

    if (item.treatedBy !== undefined) {
      const ownerCol = findField([mappedName('owner'), 'TreatmentBy', 'AssigneeName', 'Assignee', 'TreatedBy', 'treatmentby', 'assigneename', 'assignee', 'treatedby']) || 'AssigneeName';
      body[ownerCol] = item.treatedBy;
    }

    if (item.reAssign !== undefined) {
      const reassignCol = findField(['ReAssign', 'reassign']);
      if (reassignCol) body[reassignCol] = Boolean(item.reAssign);
    }

    if (item.reAssignDate !== undefined) {
      const reassignDateCol = findField(['ReAssignDate', 'reassigndate']);
      if (reassignDateCol) body[reassignDateCol] = item.reAssignDate ? new Date(item.reAssignDate).toISOString() : null;
    }

    if (item.reClassify !== undefined) {
      const reclassifyCol = findField(['ReClassify', 'Reclassify', 'reClassify', 'reclassify']);
      if (reclassifyCol) body[reclassifyCol] = Boolean(item.reClassify);
    }

    if (item.startDate !== undefined) {
      const startCol = findField([mappedName('startDate'), 'StartDate', 'startdate']);
      if (startCol) body[startCol] = item.startDate ? new Date(item.startDate).toISOString() : null;
    }

    if (item.dueDate !== undefined) {
      const dueCol = findField([mappedName('dueDate'), 'DueDate', 'duedate']);
      if (dueCol) body[dueCol] = item.dueDate ? new Date(item.dueDate).toISOString() : null;
    }

    if (item.critical !== undefined) {
      const critCol = findField([mappedName('critical'), 'IsCritical', 'Critical', 'iscritical', 'critical']) || 'IsCritical';
      body[critCol] = Boolean(item.critical);
    }

    if (item.notifyOnTreatmentStart !== undefined) {
      const notifyCol = findField([mappedName('notify'), 'NotifyRequester', 'NotifyOnTreatmentStart', 'notifyrequester']) || 'NotifyRequester';
      body[notifyCol] = Boolean(item.notifyOnTreatmentStart);
    }

    if (item.rejectReason !== undefined) {
      const rejectCol = findField([mappedName('rejectReason'), 'RejectReason', 'rejectreason']);
      if (rejectCol) body[rejectCol] = item.rejectReason;
    }

    // These timestamps are optional list columns.  Write them only when the
    // corresponding action changes the workflow state.
    if (item.completedDate !== undefined) {
      const completedCol = findField(['CompletedDate', 'completeddate']);
      if (completedCol) body[completedCol] = item.completedDate ? new Date(item.completedDate).toISOString() : null;
    }

    if (item.closedDate !== undefined) {
      const closedCol = findField(['ClosedDate', 'closeddate']);
      if (closedCol) body[closedCol] = item.closedDate ? new Date(item.closedDate).toISOString() : null;
    }

    if (item.reopenedDate !== undefined) {
      const reopenedCol = findField(['ReopenedDate', 'reopeneddate']);
      if (reopenedCol) body[reopenedCol] = item.reopenedDate ? new Date(item.reopenedDate).toISOString() : null;
    }

    if (item.returnToInProgress !== undefined) {
      const returnToInProgressCol = findField(['ReturnToInProgress', 'returntoinprogress']);
      if (returnToInProgressCol) body[returnToInProgressCol] = Boolean(item.returnToInProgress);
    }

    return body;
  }

  private async resolvePrincipalId(value: unknown, preferGroup: boolean = false): Promise<number> {
    if (typeof value === 'number') return value;
    if (value && typeof value === 'object') {
      const record: Record<string, unknown> = value as Record<string, unknown>;
      const objectId: number = Number(record.Id || record.ID);
      if (objectId > 0) return objectId;
      value = record.EMail || record.Email || record.LoginName || record.Title || '';
    }

    const userText: string = String(value || '').trim();
    if (!userText || !this.context) throw new Error('A selected Person value could not be resolved.');
    const escaped: string = userText.replace(/'/g, "''");

    const resolveGroup = async (): Promise<number | undefined> => {
      const groups: Array<{ id: number; title: string }> = await this.getSiteGroups();
      const group: { id: number; title: string } | undefined = groups.find(
        (entry: { id: number; title: string }): boolean => entry.title.toLowerCase() === userText.toLowerCase()
      );
      return group && group.id > 0 ? group.id : undefined;
    };

    if (preferGroup) {
      const preferredGroupId: number | undefined = await resolveGroup();
      if (preferredGroupId) return preferredGroupId;
    }

    const siteUsersUrl: string = this.api(`web/siteusers?$select=Id,Title,Email,LoginName&$filter=Email eq '${escaped}' or LoginName eq '${escaped}' or Title eq '${escaped}'&$top=1`);
    const siteUsersRes: SPHttpClientResponse = await this.context.spHttpClient.get(
      siteUsersUrl,
      SPHttpClient.configurations.v1,
      { headers: { 'Accept': 'application/json;odata=nometadata' } }
    );
    if (siteUsersRes.ok) {
      const users: { value?: Array<{ Id: number }> } = await siteUsersRes.json();
      if (users.value && users.value[0] && Number(users.value[0].Id) > 0) return Number(users.value[0].Id);
    }

    if (!preferGroup) {
      const groupId: number | undefined = await resolveGroup();
      if (groupId) return groupId;
    }

    const ensureRes: SPHttpClientResponse = await this.context.spHttpClient.post(
      this.api('web/ensureuser'),
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify({ logonName: userText })
      }
    );
    if (ensureRes.ok) {
      const ensured: { Id?: number } = await ensureRes.json();
      if (Number(ensured.Id) > 0) return Number(ensured.Id);
    }
    throw new Error(`The SharePoint user or group "${userText}" could not be resolved.`);
  }

  private async resolveLookupId(field: ISpFieldOption, value: unknown): Promise<number> {
    if (typeof value === 'number') return value;
    if (value && typeof value === 'object') {
      const record: Record<string, unknown> = value as Record<string, unknown>;
      const objectId: number = Number(record.Id || record.ID);
      if (objectId > 0) return objectId;
      value = record.Title || record.Value || '';
    }
    const numericId: number = Number(value);
    if (numericId > 0 && String(numericId) === String(value).trim()) return numericId;
    if (!field.lookupListId || !this.context) throw new Error(`Lookup column "${field.text}" requires a valid list item.`);

    const lookupField: string = field.lookupField || 'Title';
    const escaped: string = String(value || '').replace(/'/g, "''");
    const url: string = this.getListUrl(field.lookupListId, `/items?$select=Id,${lookupField}&$filter=${lookupField} eq '${escaped}'&$top=1`);
    const res: SPHttpClientResponse = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1,
      { headers: { 'Accept': 'application/json;odata=nometadata' } }
    );
    if (res.ok) {
      const matches: { value?: Array<{ Id: number }> } = await res.json();
      if (matches.value && matches.value[0] && Number(matches.value[0].Id) > 0) return Number(matches.value[0].Id);
    }
    throw new Error(`The value "${String(value)}" was not found for lookup column "${field.text}".`);
  }

  /** Converts people, lookup, date, and ordinary values into the SharePoint REST payload format. */
  private async serializePayloadForFields(
    body: Record<string, unknown>,
    fields: ISpFieldOption[],
    item: Partial<ITicket>,
    fieldMappings?: Record<string, string>
  ): Promise<Record<string, unknown>> {
    const serialized: Record<string, unknown> = {};
    const fieldMap: Map<string, ISpFieldOption> = new Map<string, ISpFieldOption>(
      fields.map((field: ISpFieldOption): [string, ISpFieldOption] => [field.key.toLowerCase(), field])
    );

    for (const key of Object.keys(body)) {
      const field: ISpFieldOption | undefined = fieldMap.get(key.toLowerCase());
      const value: unknown = body[key];
      if (!field) {
        serialized[key] = value;
        continue;
      }

      if (field.type === 'User' || field.type === 'UserMulti') {
        let userValues: unknown[] = Array.isArray(value) ? value : [value];
        const requesterField: boolean = key === 'RequesterName' || key === 'Requester' || fieldMappings?.requester === key;
        if (requesterField && item.requesterEmail) userValues = [item.requesterEmail];
        const userIds: number[] = [];
        const isTeamPrincipal: boolean = fieldMappings?.team === key || key.toLowerCase() === 'assignedteam' || key.toLowerCase() === 'team';
        for (const userValue of userValues.filter((entry: unknown): boolean => entry !== undefined && entry !== null && entry !== '')) {
          userIds.push(await this.resolvePrincipalId(userValue, isTeamPrincipal));
        }
        serialized[`${field.key}Id`] = field.type === 'UserMulti' ? { results: userIds } : (userIds[0] || null);
      } else if (field.type === 'Lookup' || field.type === 'LookupMulti') {
        const lookupValues: unknown[] = Array.isArray(value) ? value : [value];
        const lookupIds: number[] = [];
        for (const lookupValue of lookupValues.filter((entry: unknown): boolean => entry !== undefined && entry !== null && entry !== '')) {
          lookupIds.push(await this.resolveLookupId(field, lookupValue));
        }
        serialized[`${field.key}Id`] = field.type === 'LookupMulti' ? { results: lookupIds } : (lookupIds[0] || null);
      } else if (field.type === 'MultiChoice') {
        const choices: unknown[] = Array.isArray(value) ? value : String(value || '').split(';').map((choice: string): string => choice.trim()).filter(Boolean);
        serialized[field.key] = { results: choices };
      } else if (field.type === 'Boolean') {
        serialized[field.key] = Boolean(value);
      } else if (field.type === 'Number' || field.type === 'Currency') {
        serialized[field.key] = value === '' || value === null ? null : Number(value);
      } else if (field.type === 'Text' || field.type === 'Note' || field.type === 'Choice') {
        serialized[field.key] = value === null || value === undefined ? '' : String(value);
      } else {
        serialized[field.key] = value;
      }
    }
    return serialized;
  }

  /** Retrieves dashboard tickets and maps SharePoint fields to the ITicket model. */
  public async getTickets(
    listTitleOrId?: string,
    statusColumnName?: string,
    selectedColumnNames: string[] = [],
    fieldMappings?: Record<string, string>,
    onlyCurrentUserTickets: boolean = false
  ): Promise<ITicket[]> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      return [];
    }
    try {
      const currentUserId: number = onlyCurrentUserTickets
        ? Number(this.context.pageContext.legacyPageContext.userId || 0)
        : 0;
      // Do not fall back to an unrestricted query when the current user's
      // SharePoint identity is unavailable.
      if (onlyCurrentUserTickets && currentUserId <= 0) return [];

      const fields: ISpFieldOption[] = await this.getListFields(listTitleOrId);
      const mappedColumnNames: string[] = fieldMappings
        ? Object.keys(fieldMappings).map((key: string): string => fieldMappings[key]).filter(Boolean)
        : [];
      const selectedNames: Set<string> = new Set<string>(
        selectedColumnNames.concat(statusColumnName ? [statusColumnName] : [], mappedColumnNames).map((name: string): string => name.toLowerCase())
      );
      // Requester identity is required for authorization checks even when it is
      // not part of the configured edit-form mappings.
      selectedNames.add('requestername');
      selectedNames.add('requester');
      selectedNames.add('author');
      selectedNames.add('treatmentby');
      selectedNames.add('treatedby');
      selectedNames.add('assigneename');
      selectedNames.add('assignee');
      const expandableFields: ISpFieldOption[] = fields.filter((field: ISpFieldOption): boolean =>
        selectedNames.has(field.key.toLowerCase()) &&
        (field.type === 'User' || field.type === 'UserMulti' || field.type === 'Lookup' || field.type === 'LookupMulti')
      );
      const expandParts: string[] = ['AttachmentFiles'].concat(expandableFields.map((field: ISpFieldOption): string => field.key));
      const selectParts: string[] = ['*', 'AttachmentFiles/FileName', 'AttachmentFiles/ServerRelativeUrl'].concat(
        expandableFields.reduce((parts: string[], field: ISpFieldOption): string[] => {
          parts.push(`${field.key}/Id`, `${field.key}/Title`);
          if (field.type === 'User' || field.type === 'UserMulti') {
            parts.push(`${field.key}/EMail`, `${field.key}/Name`);
          }
          return parts;
        }, [])
      );
      const url: string = this.getListUrl(
        listTitleOrId,
        `/items?$top=500&$orderby=Id desc${onlyCurrentUserTickets ? `&$filter=AuthorId eq ${currentUserId}` : ''}&$select=${selectParts.join(',')}&$expand=${expandParts.join(',')}`
      );
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (!res.ok) {
        console.error(`SP getTickets failed with HTTP ${res.status} for list '${listTitleOrId}'`);
        return [];
      }
      const json: { value: Array<Record<string, unknown>> } = await res.json();
      const items: Array<Record<string, unknown>> = json.value || [];
      return items.map((i: Record<string, unknown>): ITicket => this.mapSpItemToTicket(i, statusColumnName, fieldMappings));
    } catch (e) {
      console.error('SP getTickets error:', e);
      return [];
    }
  }

  /** Retrieves one ticket for the details drawer, including its configured fields. */
  public async getTicketById(
    id: number,
    listTitleOrId?: string,
    statusColumnName?: string,
    selectedColumnNames: string[] = [],
    fieldMappings?: Record<string, string>
  ): Promise<ITicket | undefined> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      return undefined;
    }
    try {
      const fields: ISpFieldOption[] = await this.getListFields(listTitleOrId);
      const mappedColumnNames: string[] = fieldMappings
        ? Object.keys(fieldMappings).map((key: string): string => fieldMappings[key]).filter(Boolean)
        : [];
      const selectedNames: Set<string> = new Set<string>(
        selectedColumnNames.concat(statusColumnName ? [statusColumnName] : [], mappedColumnNames).map((name: string): string => name.toLowerCase())
      );
      selectedNames.add('requestername');
      selectedNames.add('requester');
      selectedNames.add('author');
      selectedNames.add('treatmentby');
      selectedNames.add('treatedby');
      selectedNames.add('assigneename');
      selectedNames.add('assignee');
      const expandableFields: ISpFieldOption[] = fields.filter((field: ISpFieldOption): boolean =>
        selectedNames.has(field.key.toLowerCase()) &&
        (field.type === 'User' || field.type === 'UserMulti' || field.type === 'Lookup' || field.type === 'LookupMulti')
      );
      const expandParts: string[] = ['AttachmentFiles'].concat(expandableFields.map((field: ISpFieldOption): string => field.key));
      const selectParts: string[] = ['*', 'AttachmentFiles/FileName', 'AttachmentFiles/ServerRelativeUrl'].concat(
        expandableFields.reduce((parts: string[], field: ISpFieldOption): string[] => {
          parts.push(`${field.key}/Id`, `${field.key}/Title`);
          if (field.type === 'User' || field.type === 'UserMulti') {
            parts.push(`${field.key}/EMail`, `${field.key}/Name`);
          }
          return parts;
        }, [])
      );
      const url: string = this.getListUrl(
        listTitleOrId,
        `/items(${id})?$select=${selectParts.join(',')}&$expand=${expandParts.join(',')}`
      );
      const res: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );
      if (!res.ok) {
        return undefined;
      }
      const i: Record<string, unknown> = await res.json();
      return this.mapSpItemToTicket(i, statusColumnName, fieldMappings);
    } catch (e) {
      console.error('SP getTicketById error:', e);
      return undefined;
    }
  }

  /** Saves a new ticket item and returns the persisted SharePoint record. */
  public async createTicket(item: Partial<ITicket>, listTitleOrId?: string, fieldMappings?: Record<string, string>): Promise<ITicket> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      throw new Error('SharePoint context or selected list is not configured.');
    }

    const fields: ISpFieldOption[] = await this.getListFields(listTitleOrId);
    const fieldSet: Set<string> = new Set<string>(fields.map((field: ISpFieldOption): string => field.key));
    const url: string = this.getListUrl(listTitleOrId, '/items');
    const rawBody: Record<string, unknown> = this.buildSpItemPayload(item, fieldSet, fieldMappings);
    if (item.language !== undefined) {
      rawBody.Language = item.language;
    }
    const body: Record<string, unknown> = await this.serializePayloadForFields(rawBody, fields, item, fieldMappings);

    const res: SPHttpClientResponse = await this.context.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify(body)
      }
    );
    if (!res.ok) {
      const err = await res.text();
      throw new Error(`SP create failed (${res.status}): ${err}`);
    }
    const createdJson: { Id: number } = await res.json();
    const loaded: ITicket | undefined = await this.getTicketById(createdJson.Id, listTitleOrId, undefined, [], fieldMappings);
    return loaded || ({ ...item, id: createdJson.Id } as ITicket);
  }

  /** Updates only the supplied ticket fields by using SharePoint's MERGE operation. */
  public async updateTicket(id: number, patch: Partial<ITicket>, listTitleOrId?: string, fieldMappings?: Record<string, string>): Promise<void> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      return;
    }

    try {
      const fields: ISpFieldOption[] = await this.getListFields(listTitleOrId);
      const fieldSet: Set<string> = new Set<string>(fields.map((field: ISpFieldOption): string => field.key));
      const url: string = this.getListUrl(listTitleOrId, `/items(${id})`);
      const rawBody: Record<string, unknown> = this.buildSpItemPayload(patch, fieldSet, fieldMappings);
      const body: Record<string, unknown> = await this.serializePayloadForFields(rawBody, fields, patch, fieldMappings);

      const res: SPHttpClientResponse = await this.context.spHttpClient.fetch(
        url,
        SPHttpClient.configurations.v1,
        {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'MERGE'
          },
          body: JSON.stringify(body)
        }
      );
      if (!res.ok && res.status !== 204) {
        const err = await res.text();
        console.error(`SP update returned status ${res.status}: ${err}`);
        throw new Error(`SP update failed (${res.status}): ${err}`);
      }
    } catch (e) {
      console.error('SP updateTicket error:', e);
      throw e;
    }
  }

  /** Uploads selected files as SharePoint attachments for an existing ticket. */
  public async uploadAttachments(itemId: number, files: File[], listTitleOrId?: string): Promise<void> {
    if (!this.context || !this.webUrl || !listTitleOrId || !files || files.length === 0) {
      return;
    }

    for (const file of files) {
      try {
        const cleanName: string = file.name.replace(/'/g, "''");
        const url: string = this.getListUrl(listTitleOrId, `/items(${itemId})/AttachmentFiles/add(FileName='${cleanName}')`);
        const buffer: ArrayBuffer = await new Promise<ArrayBuffer>((resolve, reject): void => {
          const reader: FileReader = new FileReader();
          reader.onload = (): void => resolve(reader.result as ArrayBuffer);
          reader.onerror = (): void => reject(reader.error);
          reader.readAsArrayBuffer(file);
        });

        const res: SPHttpClientResponse = await this.context.spHttpClient.post(
          url,
          SPHttpClient.configurations.v1,
          {
            headers: {
              'Accept': 'application/json;odata=nometadata'
            },
            body: buffer
          }
        );
        if (!res.ok) {
          const errText: string = await res.text();
          console.error(`Error uploading attachment ${file.name} (status ${res.status}): ${errText}`);
        }
      } catch (e) {
        console.error(`Error uploading file ${file.name}:`, e);
      }
    }
  }

  /**
   * Returns the SharePoint REST download endpoint for a list-item attachment.
   * This URL is intended for a normal browser navigation (for example, an
   * anchor with target="_blank"), not an SPHttpClient request.
   */
  public getAttachmentDownloadUrl(itemId: number, fileName: string, listTitleOrId?: string): string | undefined {
    if (!this.webUrl || !listTitleOrId || !fileName) {
      return undefined;
    }

    // Escape the OData string delimiter, then encode URL-reserved characters
    // in the filename so names containing spaces, #, or Unicode still work.
    const encodedName: string = encodeURIComponent(fileName.replace(/'/g, "''"));
    return this.getListUrl(
      listTitleOrId,
      `/items(${itemId})/AttachmentFiles/getByFileName('${encodedName}')/$value`
    );
  }

  /** Deletes one attachment from a ticket after the user removes it in the drawer. */
  public async deleteAttachment(itemId: number, fileName: string, listTitleOrId?: string): Promise<void> {
    if (!this.context || !this.webUrl || !listTitleOrId || !fileName) {
      return;
    }

    try {
      const cleanName: string = fileName.replace(/'/g, "''");
      const url: string = this.getListUrl(listTitleOrId, `/items(${itemId})/AttachmentFiles/getByFileName('${cleanName}')`);
      const res: SPHttpClientResponse = await this.context.spHttpClient.fetch(
        url,
        SPHttpClient.configurations.v1,
        {
          method: 'POST',
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'IF-MATCH': '*',
            'X-HTTP-Method': 'DELETE'
          }
        }
      );
      if (!res.ok && res.status !== 200 && res.status !== 204) {
        const errText: string = await res.text();
        console.error(`Error deleting attachment ${fileName} (status ${res.status}): ${errText}`);
      }
    } catch (e) {
      console.error(`Error deleting file ${fileName}:`, e);
    }
  }

  /** Retrieves public or internal discussion records linked to a ticket. */
  public async getComments(
    ticketId: number,
    commentsListTitle?: string,
    fieldMappings?: Record<string, string>,
    strict: boolean = false
  ): Promise<ITicketCommentItem[]> {
    if (!this.context || !this.webUrl || !ticketId) {
      if (strict) throw new Error('SharePoint context and a ticket ID are required to load comments.');
      return [];
    }

    const fmtCommentTime = (isoString?: string): string => {
      if (!isoString) return '';
      try {
        const d = new Date(isoString);
        if (isNaN(d.getTime())) return String(isoString);
        const mm = ('0' + (d.getMonth() + 1)).slice(-2);
        const dd = ('0' + d.getDate()).slice(-2);
        const hh = ('0' + d.getHours()).slice(-2);
        const min = ('0' + d.getMinutes()).slice(-2);
        return `${mm}/${dd} ${hh}:${min}`;
      } catch {
        return String(isoString);
      }
    };

    const targetList = commentsListTitle || IITicketListNames.Comments;

    const tryQuery = async (listName: string): Promise<ITicketCommentItem[]> => {
      try {
        const fields: ISpFieldOption[] = await this.getListFields(listName, strict);
        const fieldSet: Set<string> = new Set<string>(fields.map((field: ISpFieldOption): string => field.key));
        if (fieldSet.size === 0) {
          if (strict) throw new Error(`The comments list "${listName}" has no readable fields.`);
          return [];
        }

        const mappedTicketRef = fieldMappings?.ticketRef;
        const ticketRefName: string | undefined = mappedTicketRef || (fieldSet.has('TicketRef') ? 'TicketRef' : fieldSet.has('TicketID') ? 'TicketID' : undefined);
        const ticketRefField: ISpFieldOption | undefined = fields.find((field: ISpFieldOption): boolean => field.key === ticketRefName);
        let filterQuery = '';
        if (ticketRefName && ticketRefField && (ticketRefField.type === 'Lookup' || ticketRefField.type === 'LookupMulti')) {
          filterQuery = `${ticketRefName}Id eq ${ticketId}`;
        } else if (mappedTicketRef) {
          filterQuery = `${mappedTicketRef} eq ${ticketId} or ${mappedTicketRef} eq '${ticketId}'`;
        } else if (fieldSet.has('TicketRef')) {
          filterQuery = `TicketRef eq ${ticketId} or TicketRef eq '${ticketId}'`;
        } else if (fieldSet.has('TicketID')) {
          filterQuery = `TicketID eq ${ticketId} or TicketID eq '${ticketId}'`;
        }

        const mappedWho = fieldMappings?.commentBy;
        const whoField: ISpFieldOption | undefined = fields.find((field: ISpFieldOption): boolean => field.key === mappedWho);
        const expandWho: boolean = Boolean(whoField && (whoField.type === 'User' || whoField.type === 'UserMulti' || whoField.type === 'Lookup' || whoField.type === 'LookupMulti'));
        const expandedNames: string[] = ['Author'];
        if (expandWho && mappedWho && mappedWho !== 'Author') expandedNames.push(mappedWho);
        const expandedSelects: string[] = ['Author/Id', 'Author/Title', 'Author/EMail'];
        if (expandWho && mappedWho && mappedWho !== 'Author') {
          expandedSelects.push(`${mappedWho}/Id`, `${mappedWho}/Title`);
          if (whoField?.type === 'User' || whoField?.type === 'UserMulti') expandedSelects.push(`${mappedWho}/EMail`);
        }
        const selectPart: string = `$select=*,${expandedSelects.join(',')}&$expand=${expandedNames.join(',')}&`;
        const filterPart = filterQuery
          ? `?${selectPart}$filter=${encodeURIComponent(filterQuery)}&$orderby=Created asc`
          : `?${selectPart}$orderby=Created asc`;
        const url = this.getListUrl(listName, `/items${filterPart}`);
        const res: SPHttpClientResponse = await this.context!.spHttpClient.get(
          url,
          SPHttpClient.configurations.v1,
          { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );

        const mappedText = fieldMappings?.commentText;

        const mapComment = (i: Record<string, unknown>): ITicketCommentItem => {
          const mappedWhoValue: string = mappedWho && i[mappedWho] !== undefined
            ? this.spValueToText(i[mappedWho])
            : '';
          const createdByValue: string = this.spValueToText(i.Author || i.Editor || '');
          const legacyWhoValue: string = this.spValueToText(i.CommentBy || i.CommentedBy || '');
          const whoStr: string = mappedWhoValue && mappedWhoValue !== '—'
            ? mappedWhoValue
            : createdByValue || legacyWhoValue || 'Unknown user';

          let textStr = '';
          if (mappedText && i[mappedText] !== undefined) textStr = String(i[mappedText]);
          else textStr = String(i.CommentText || i.Comment || i.Body || i.Title || '');

          const dateStr: string = String(i.Created || '');

          return {
            id: Number(i.Id),
            who: whoStr,
            text: textStr,
            when: fmtCommentTime(dateStr)
          };
        };

        if (!res.ok) {
          // If filtered request failed (e.g. Type mismatch on filter), fetch all and filter in JS
          const fallbackUrl = this.getListUrl(listName, `/items?${selectPart}$top=500&$orderby=Created asc`);
          const fallbackRes = await this.context!.spHttpClient.get(
            fallbackUrl,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
          );
          if (!fallbackRes.ok) {
            if (strict) {
              throw new Error(`Unable to load comments from "${listName}" (${fallbackRes.status} ${fallbackRes.statusText}).`);
            }
            return [];
          }
          const fbJson = await fallbackRes.json();
          const items = (fbJson.value || []).filter((i: Record<string, unknown>) => {
            const mappedRefValue: unknown = ticketRefName
              ? (i[ticketRefName] !== undefined ? i[ticketRefName] : i[`${ticketRefName}Id`])
              : undefined;
            const mappedRefRecord: Record<string, unknown> | undefined = mappedRefValue && typeof mappedRefValue === 'object'
              ? mappedRefValue as Record<string, unknown>
              : undefined;
            const refVal = mappedRefValue !== undefined
              ? String(mappedRefRecord?.Id || mappedRefRecord?.LookupId || this.spValueToText(mappedRefValue))
              : i.TicketRef !== undefined ? String(i.TicketRef) : i.TicketID !== undefined ? String(i.TicketID) : '';
            return refVal === String(ticketId);
          });
          return items.map(mapComment);
        }

        const json = await res.json();
        return (json.value || []).map(mapComment);
      } catch (e) {
        if (strict) throw e;
        console.warn(`Querying comments from ${listName} failed:`, e);
        return [];
      }
    };

    // The selected Comments list is authoritative. Falling back to another list
    // can expose unrelated/stale discussion entries when this ticket has no replies.
    return tryQuery(targetList);
  }

  /** Saves a public or internal comment, including configured @mention users. */
  public async addComment(
    ticketId: number,
    commentText: string,
    who: string,
    commentsListTitle?: string,
    fieldMappings?: Record<string, string>,
    mentionedUsers: ICommentMention[] = [],
    strict: boolean = false
  ): Promise<ITicketCommentItem | undefined> {
    if (!this.context || !this.webUrl || !ticketId || !commentText) {
      if (strict) throw new Error('SharePoint context, ticket ID, and comment text are required.');
      return undefined;
    }

    const targetList = commentsListTitle || IITicketListNames.Comments;
    try {
      const fields: ISpFieldOption[] = await this.getListFields(targetList, strict);
      const fieldSet: Set<string> = new Set<string>(fields.map((field: ISpFieldOption): string => field.key));
      if (strict && fieldSet.size === 0) {
        throw new Error(`The comments list "${targetList}" has no readable fields.`);
      }
      const url = this.getListUrl(targetList, '/items');

      const body: Record<string, unknown> = {
        Title: `Comment for #${ticketId}`
      };

      const mappedWho = fieldMappings?.commentBy;
      const mappedText = fieldMappings?.commentText;
      const mappedTicketRef = fieldMappings?.ticketRef;

      if (mentionedUsers.length > 0) {
        const mentionedUsersField: ISpFieldOption | undefined = fields.find(
          (field: ISpFieldOption): boolean => field.key.toLowerCase() === 'mentionedusers'
        );
        if (!mentionedUsersField || mentionedUsersField.type !== 'UserMulti') {
          throw new Error('The comments list must have a multi-select People column with internal name "MentionedUsers" to save mentions.');
        }
        body[mentionedUsersField.key] = mentionedUsers.map((person: ICommentMention): string => person.loginName);
      }

      if (mappedText) {
        body[mappedText] = commentText;
      } else if (fieldSet.has('CommentText')) {
        body.CommentText = commentText;
      } else if (fieldSet.has('Comment')) {
        body.Comment = commentText;
      } else if (fieldSet.has('Body')) {
        body.Body = commentText;
      }

      if (mappedWho) {
        body[mappedWho] = who;
      } else if (fieldSet.has('CommentBy')) {
        body.CommentBy = who;
      } else if (fieldSet.has('CommentedBy')) {
        body.CommentedBy = who;
      }

      if (mappedTicketRef) {
        body[mappedTicketRef] = ticketId;
      } else if (fieldSet.has('TicketRef')) {
        body.TicketRef = ticketId;
      } else if (fieldSet.has('TicketID')) {
        body.TicketID = ticketId;
      }

      const payload: Record<string, unknown> = await this.serializePayloadForFields(body, fields, {}, fieldMappings);
      if (mentionedUsers.length > 0) {
        const mentionedUsersField: ISpFieldOption | undefined = fields.find(
          (field: ISpFieldOption): boolean => field.key.toLowerCase() === 'mentionedusers'
        );
        if (mentionedUsersField?.type === 'UserMulti') {
          const serializedIds: unknown = payload[`${mentionedUsersField.key}Id`];
          if (
            !serializedIds ||
            typeof serializedIds !== 'object' ||
            !Array.isArray((serializedIds as Record<string, unknown>).results)
          ) {
            throw new Error('Mentioned users could not be serialized as SharePoint user IDs.');
          }
          payload[`${mentionedUsersField.key}Id`] = (serializedIds as { results: number[] }).results;
        }
      }
      const res: SPHttpClientResponse = await this.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata'
          },
          body: JSON.stringify(payload)
        }
      );

      if (!res.ok) {
        const err = await res.text();
        console.error(`addComment failed (${res.status}): ${err}`);
        throw new Error(`SP comment create failed (${res.status}): ${err}`);
      }

      const createdJson = await res.json();
      const d = new Date();
      const mm = ('0' + (d.getMonth() + 1)).slice(-2);
      const dd = ('0' + d.getDate()).slice(-2);
      const hh = ('0' + d.getHours()).slice(-2);
      const min = ('0' + d.getMinutes()).slice(-2);
      return {
        id: createdJson.Id,
        who,
        text: commentText,
        when: `${mm}/${dd} ${hh}:${min}`
      };
    } catch (e) {
      console.error('addComment error:', e);
      throw e;
    }
  }

  /** Searches the SharePoint people picker so comment authors can select @mentions. */
  public async searchPeople(query: string): Promise<ICommentMention[]> {
    if (!this.context || !this.webUrl) {
      throw new Error('SharePoint context is required to search for people.');
    }

    const trimmedQuery: string = query.trim();
    if (!trimmedQuery) return [];

    if (!this._peopleSearchService) {
      const pickerContext: IPeoplePickerContext = {
        absoluteUrl: this.webUrl,
        msGraphClientFactory: this.context.msGraphClientFactory,
        spHttpClient: this.context.spHttpClient
      };
      this._peopleSearchService = new SPPeopleSearchService(pickerContext, false);
    }

    const results: IPeoplePickerUserItem[] = await this._peopleSearchService.searchPeople(
      trimmedQuery,
      10,
      [PrincipalType.User],
      this.webUrl,
      undefined,
      true,
      false
    );
    return results.map((person: IPeoplePickerUserItem): ICommentMention => ({
      displayName: person.text,
      email: person.secondaryText || '',
      loginName: person.loginName
    }));
  }

  public async getTicketLogs(itemId: number, listTitleOrId?: string, fallbackTicket?: ITicket, statusColumnName?: string): Promise<ITicketLogItem[]> {
    return this.getItemVersions(itemId, listTitleOrId, fallbackTicket, statusColumnName);
  }

  public async getSiteUsers(): Promise<string[]> {
    return this.getGroupUsers('Members');
  }

  /** Reads native SharePoint item versions and converts them into the ticket timeline. */
  public async getItemVersions(itemId: number, listTitleOrId?: string, fallbackTicket?: ITicket, statusColumnName?: string): Promise<ITicketLogItem[]> {
    const fmtTimelineTime = (dateStr?: string): string => {
      if (!dateStr) return '';
      const str: string = String(dateStr).trim();
      const isoMatch: RegExpMatchArray | null = str.match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})/);
      if (isoMatch) {
        const mm: string = isoMatch[2];
        const dd: string = isoMatch[3];
        const hh: string = isoMatch[4];
        const min: string = isoMatch[5];
        return `${mm}/${dd} ${hh}:${min}`;
      }
      const cleanStr: string = str.replace(/Z$/i, '');
      const d: Date = new Date(cleanStr);
      if (isNaN(d.getTime())) return str;
      const mm: string = ('0' + (d.getMonth() + 1)).slice(-2);
      const dd: string = ('0' + d.getDate()).slice(-2);
      const hh: string = ('0' + d.getHours()).slice(-2);
      const min: string = ('0' + d.getMinutes()).slice(-2);
      return `${mm}/${dd} ${hh}:${min}`;
    };

    const getEditorName = (ver: Record<string, unknown>): string => {
      if (ver.Editor && typeof ver.Editor === 'object') {
        const ed: Record<string, unknown> = ver.Editor as Record<string, unknown>;
        if (ed.LookupValue) return String(ed.LookupValue);
        if (ed.Title) return String(ed.Title);
      }
      if (ver.Editor) return this.spValueToText(ver.Editor);
      return 'System';
    };

    const getVersionStatus = (ver: Record<string, unknown>): string => {
      if (statusColumnName && ver[statusColumnName] !== undefined && ver[statusColumnName] !== null) {
        return this.spValueToText(ver[statusColumnName]);
      }
      return this.spValueToText(ver.TicketStatus || ver.Status || ver.State || '');
    };

    if (this.context && this.webUrl && listTitleOrId && itemId) {
      try {
        const url: string = this.getListUrl(listTitleOrId, `/items(${itemId})/Versions?$top=100`);
        const res: SPHttpClientResponse = await this.context.spHttpClient.get(
          url,
          SPHttpClient.configurations.v1,
          { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );

        if (res.ok) {
          const data: { value?: Array<Record<string, unknown>> } = await res.json();
          const versions: Array<Record<string, unknown>> = data.value || [];

          if (versions.length > 0) {
            // Sort ascending by VersionId or Created date
            versions.sort((a: Record<string, unknown>, b: Record<string, unknown>): number => {
              const aId: number = Number(a.VersionId || 0);
              const bId: number = Number(b.VersionId || 0);
              if (aId !== bId) return aId - bId;
              return new Date(String(a.Created || 0)).getTime() - new Date(String(b.Created || 0)).getTime();
            });

            const timeline: ITicketLogItem[] = [];

            for (let idx = 0; idx < versions.length; idx++) {
              const curr: Record<string, unknown> = versions[idx];
              const prev: Record<string, unknown> | null = idx > 0 ? versions[idx - 1] : null;
              const time: string = fmtTimelineTime(String(curr.Created || ''));
              const editor: string = getEditorName(curr);

              if (idx === 0) {
                // First Version: Item creation
                const creator: string = this.spValueToText(curr.RequesterName || curr.Requester || editor || 'User');
                timeline.push({ w: `Ticket created by ${creator}`, t: time });

                if (curr.AssignedTeam) {
                  timeline.push({ w: `Auto-routed to team ${this.spValueToText(curr.AssignedTeam)}`, t: time });
                }
                const firstAssignee = curr.AssigneeName || curr.Assignee || curr.TreatedBy;
                if (firstAssignee) {
                  timeline.push({ w: `${this.spValueToText(firstAssignee)} took ownership`, t: time });
                }
              } else if (prev) {
                const timelineCountBeforeVersion: number = timeline.length;
                // 1. Assignee changed
                const prevAssignee: string = this.spValueToText(prev.AssigneeName || prev.Assignee || prev.TreatedBy || '');
                const currAssignee: string = this.spValueToText(curr.AssigneeName || curr.Assignee || curr.TreatedBy || '');
                if (currAssignee && currAssignee !== prevAssignee) {
                  if (currAssignee === editor) {
                    timeline.push({ w: `${currAssignee} took ownership`, t: time });
                  } else {
                    timeline.push({ w: `Assignee changed to ${currAssignee} by ${editor}`, t: time });
                  }
                } else if (prevAssignee && !currAssignee) {
                  timeline.push({ w: `Assignee unassigned by ${editor}`, t: time });
                }

                // 2. Status changed
                const prevStatus: string = getVersionStatus(prev);
                const currStatus: string = getVersionStatus(curr);
                if (currStatus && currStatus !== prevStatus) {
                  if (/reject/i.test(currStatus)) {
                    const reason: string = curr.RejectReason ? `: ${curr.RejectReason}` : '';
                    timeline.push({ w: `Ticket closed as Rejected${reason} by ${editor}`, t: time });
                  } else {
                    timeline.push({ w: `Status changed: ${prevStatus || 'New'} → ${currStatus}`, t: time });
                  }
                }

                // 4. Title changed
                if (curr.Title && curr.Title !== prev.Title) {
                  timeline.push({ w: `Title changed to "${curr.Title}" by ${editor}`, t: time });
                }

                // 5. Description changed
                const prevDesc: string = String(prev.TicketDescription || prev.Description || prev.Description0 || '');
                const currDesc: string = String(curr.TicketDescription || curr.Description || curr.Description0 || '');
                if (currDesc && currDesc !== prevDesc) {
                  timeline.push({ w: `Description updated by ${editor}`, t: time });
                }

                // 6. Start Date changed
                const prevStart: string = prev.StartDate ? String(prev.StartDate).slice(0, 10) : '';
                const currStart: string = curr.StartDate ? String(curr.StartDate).slice(0, 10) : '';
                if (currStart !== prevStart && (currStart || prevStart)) {
                  timeline.push({ w: `Start date changed to ${currStart || 'None'} by ${editor}`, t: time });
                }

                // 7. Due Date changed
                const prevDue: string = prev.DueDate ? String(prev.DueDate).slice(0, 10) : '';
                const currDue: string = curr.DueDate ? String(curr.DueDate).slice(0, 10) : '';
                if (currDue !== prevDue && (currDue || prevDue)) {
                  timeline.push({ w: `Due date changed to ${currDue || 'None'} by ${editor}`, t: time });
                }

                // 8. Critical flag changed
                const prevCrit: boolean = Boolean(prev.IsCritical !== undefined ? prev.IsCritical : prev.Critical);
                const currCrit: boolean = Boolean(curr.IsCritical !== undefined ? curr.IsCritical : curr.Critical);
                if (prevCrit !== currCrit) {
                  timeline.push({ w: `Critical flag changed to ${currCrit ? 'Yes' : 'No'} by ${editor}`, t: time });
                }

                // 9. Notify requester changed
                const prevNotify: boolean = Boolean(prev.NotifyRequester !== undefined ? prev.NotifyRequester : prev.NotifyOnTreatmentStart);
                const currNotify: boolean = Boolean(curr.NotifyRequester !== undefined ? curr.NotifyRequester : curr.NotifyOnTreatmentStart);
                if (prevNotify !== currNotify) {
                  timeline.push({ w: `Notify requester changed to ${currNotify ? 'Yes' : 'No'} by ${editor}`, t: time });
                }

                // 10. Classification & Team changes (grouped into 1 log entry if multiple changed at the same time)
                const prevReqType: string = this.spValueToText(prev.RequestType);
                const currReqType: string = this.spValueToText(curr.RequestType);
                const isReqTypeChanged: boolean = Boolean(currReqType && currReqType !== prevReqType);

                const prevCat: string = this.spValueToText(prev.Category);
                const currCat: string = this.spValueToText(curr.Category);
                const isCatChanged: boolean = Boolean(currCat && currCat !== prevCat);

                const prevPlat: string = this.spValueToText(prev.Platform);
                const currPlat: string = this.spValueToText(curr.Platform);
                const isPlatChanged: boolean = Boolean(currPlat && currPlat !== prevPlat);

                const prevTeam: string = this.spValueToText(prev.AssignedTeam);
                const currTeam: string = this.spValueToText(curr.AssignedTeam);
                const isTeamChanged: boolean = Boolean(currTeam && currTeam !== prevTeam);

                const classChanges: string[] = [];
                if (isReqTypeChanged) {
                  classChanges.push(prevReqType ? `Request Type (${prevReqType} → ${currReqType})` : `Request Type (${currReqType})`);
                }
                if (isCatChanged) {
                  classChanges.push(prevCat ? `Category (${prevCat} → ${currCat})` : `Category (${currCat})`);
                }
                if (isPlatChanged) {
                  classChanges.push(prevPlat ? `Platform (${prevPlat} → ${currPlat})` : `Platform (${currPlat})`);
                }
                if (isTeamChanged) {
                  classChanges.push(prevTeam ? `Team (${prevTeam} → ${currTeam})` : `Team (${currTeam})`);
                }

                if (classChanges.length > 1) {
                  timeline.push({ w: `Classification changed: ${classChanges.join(' · ')} by ${editor}`, t: time });
                } else if (classChanges.length === 1) {
                  if (isReqTypeChanged) {
                    timeline.push({ w: prevReqType ? `Request type changed: ${prevReqType} → ${currReqType} by ${editor}` : `Request type changed to ${currReqType} by ${editor}`, t: time });
                  } else if (isCatChanged) {
                    timeline.push({ w: prevCat ? `Category changed: ${prevCat} → ${currCat} by ${editor}` : `Category changed to ${currCat} by ${editor}`, t: time });
                  } else if (isPlatChanged) {
                    timeline.push({ w: prevPlat ? `Platform changed: ${prevPlat} → ${currPlat} by ${editor}` : `Platform changed to ${currPlat} by ${editor}`, t: time });
                  } else if (isTeamChanged) {
                    timeline.push({ w: prevTeam ? `Assigned team changed: ${prevTeam} → ${currTeam} by ${editor}` : `Assigned team changed to ${currTeam} by ${editor}`, t: time });
                  }
                }

                // 11. Reject Reason updated independently
                if (curr.RejectReason && curr.RejectReason !== prev.RejectReason && currStatus === prevStatus) {
                  timeline.push({ w: `Reject reason updated by ${editor}`, t: time });
                }

                // 12. Attachment changed
                if (curr.Attachments !== undefined && prev.Attachments !== undefined && curr.Attachments !== prev.Attachments) {
                  timeline.push({ w: `Attachment ${curr.Attachments ? 'added' : 'removed'} by ${editor}`, t: time });
                }

                // SharePoint's version API reports attachments as a boolean.
                // Adding/removing a file while other files still exist leaves
                // that value true, but still creates a version. If that
                // version has no other tracked change, record it as attachment
                // activity so it remains visible after reopening the ticket.
                if (curr.Attachments !== undefined && curr.Attachments === prev.Attachments && timeline.length === timelineCountBeforeVersion) {
                  timeline.push({ w: `Attachment updated by ${editor}`, t: time });
                }
              }
            }

            if (timeline.length > 0) {
              return timeline.reverse();
            }
          }
        }
      } catch (e) {
        console.warn('Could not load version history from SharePoint list:', e);
      }
    }

    // Baseline fallback if list versioning is not enabled (descending order)
    const fallbackList: ITicketLogItem[] = [];
    if (fallbackTicket) {
      const createdTime: string = fmtTimelineTime(fallbackTicket.created || new Date().toISOString());
      fallbackList.push({
        w: `Ticket created by ${fallbackTicket.requester || 'User'}`,
        t: createdTime
      });
      if (fallbackTicket.assignedTeam) {
        fallbackList.push({
          w: `Auto-routed to team ${fallbackTicket.assignedTeam}`,
          t: createdTime
        });
      }
      if (fallbackTicket.treatedBy) {
        fallbackList.push({
          w: `${fallbackTicket.treatedBy} took ownership`,
          t: fmtTimelineTime(fallbackTicket.modified || fallbackTicket.created || new Date().toISOString())
        });
      }
      if (fallbackTicket.log && fallbackTicket.log.length > 0) {
        fallbackList.push(...fallbackTicket.log);
      }
    }

    return fallbackList.reverse();
  }

  public async getCurrentUserInfo(displayName: string, email?: string): Promise<{ displayName: string; email: string; photoUrl: string; role: string }> {
    const webUrl: string = this.webUrl;
    const userEmail: string = email || this.context?.pageContext?.user?.email || this.context?.pageContext?.user?.loginName || '';
    const photoUrl: string = userEmail && webUrl
      ? `${webUrl}/_layouts/15/userphoto.aspx?size=M&accountname=${encodeURIComponent(userEmail)}`
      : '';

    let role: string = 'Employee';

    // 1. Check if user is a SharePoint Site Admin
    if (this.context?.pageContext?.legacyPageContext?.isSiteAdmin) {
      role = 'System Admin';
    }

    if (this.context && webUrl) {
      try {
        // 2. Query web/currentuser for IsSiteAdmin and Groups
        const currentUserUrl: string = this.api('web/currentuser?$select=Id,Title,Email,IsSiteAdmin&$expand=Groups($select=Title)');
        const cuRes: SPHttpClientResponse = await this.context.spHttpClient.get(
          currentUserUrl,
          SPHttpClient.configurations.v1,
          { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );
        if (cuRes.ok) {
          const cuData: { IsSiteAdmin?: boolean; Groups?: Array<{ Title: string }> } = await cuRes.json();
          if (cuData.IsSiteAdmin) {
            role = 'System Admin';
          } else if (cuData.Groups && cuData.Groups.some((g: { Title: string }): boolean =>
            /admin|owner|manager|lead/i.test(g.Title)
          )) {
            role = 'System Admin';
          }
        }
      } catch (e) {
        console.warn('Could not query web/currentuser:', e);
      }

    } else {
      role = 'System Admin';
    }

    return { displayName, email: userEmail, photoUrl, role };
  }

  /**
   * Fetch translation dictionary items from HelpDictionary SharePoint list
   */
  public async getDictionaryItems(listTitleOrId: string): Promise<Record<string, { helpITicketEnglish?: string; helpITicketHebrew?: string; helpITicketSpanish?: string }>> {
    if (!this.context || !this.webUrl || !listTitleOrId) {
      return {};
    }

    const getPropStr = (item: Record<string, unknown>, name: string): string => {
      if (!item) return '';
      if (typeof item[name] === 'string') return item[name] as string;
      const lower = name.toLowerCase();
      for (const k of Object.keys(item)) {
        if (k.toLowerCase() === lower && typeof item[k] === 'string') {
          return item[k] as string;
        }
      }
      return '';
    };

    const parseItems = (valueArr: Array<Record<string, unknown>>): Record<string, { helpITicketEnglish?: string; helpITicketHebrew?: string; helpITicketSpanish?: string }> => {
      const map: Record<string, { helpITicketEnglish?: string; helpITicketHebrew?: string; helpITicketSpanish?: string }> = {};
      valueArr.forEach(item => {
        const titleVal = getPropStr(item, 'Title');
        if (titleVal) {
          const key = titleVal.trim();
          map[key] = {
            helpITicketEnglish: getPropStr(item, 'helpITicketEnglish'),
            helpITicketHebrew: getPropStr(item, 'helpITicketHebrew'),
            helpITicketSpanish: getPropStr(item, 'helpITicketSpanish')
          };
        }
      });
      return map;
    };

    try {
      const endpoint = this.getListUrl(listTitleOrId, "/items?$select=Title,helpITicketEnglish,helpITicketHebrew,helpITicketSpanish&$top=5000");
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        endpoint,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (response.ok) {
        const json: { value?: Array<Record<string, unknown>> } = await response.json();
        if (json.value && Array.isArray(json.value)) {
          const resMap = parseItems(json.value);
          if (Object.keys(resMap).length > 0) {
            return resMap;
          }
        }
      }

      // Fallback: fetch without $select in case internal column names vary in casing
      const fallbackEndpoint = this.getListUrl(listTitleOrId, "/items?$top=5000");
      const fallbackResp: SPHttpClientResponse = await this.context.spHttpClient.get(
        fallbackEndpoint,
        SPHttpClient.configurations.v1,
        { headers: { 'Accept': 'application/json;odata=nometadata' } }
      );

      if (fallbackResp.ok) {
        const json: { value?: Array<Record<string, unknown>> } = await fallbackResp.json();
        if (json.value && Array.isArray(json.value)) {
          return parseItems(json.value);
        }
      }

      return {};
    } catch (e) {
      console.warn(`Error loading dictionary items from ${listTitleOrId}:`, e);
      return {};
    }
  }

}
