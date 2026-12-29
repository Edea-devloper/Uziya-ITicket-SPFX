/** Shared contracts and fallback definitions for list-driven iTicket configuration. */
export interface IStatusFilterConfig {
  id: string;
  displayName: string;
  statusValues: string[];
  icon?: string;
  badgeClass?: string;
}

export interface IColumnDisplayConfig {
  internalName: string;
  displayName: string;
  order: number;
  visible: boolean;
  sortable?: boolean;
  width?: string;
}

export interface ISpListOption {
  key: string;
  text: string;
  itemCount?: number;
}

export interface ISpFieldOption {
  key: string;
  text: string;
  type: string;
  lookupListId?: string;
  lookupField?: string;
}

/** Maps a fixed "New Ticket" form field to an actual SharePoint list column, so the
 *  form works even when a tenant's list uses different internal column names. */
export interface IFormFieldMapping {
  formFieldKey: string;
  listColumnInternalName: string;
  label: string;
  required: boolean;
  showWeeks?: boolean;
}

/** HelpDictionary keys for the English values used in the classification cascade. */
export interface IClassificationLanguageKeys {
  requestTypes?: Record<string, string>;
  categories?: Record<string, Record<string, string>>;
  platforms?: Record<string, Record<string, Record<string, string>>>;
}

/** Logical fields available on the create-ticket form before tenant mappings are applied. */
export const NEW_FORM_FIELD_DEFS: { key: string; defaultLabel: string; defaultInternalName: string }[] = [
  { key: 'title', defaultLabel: 'Title', defaultInternalName: 'Title' },
  { key: 'description', defaultLabel: 'Description', defaultInternalName: 'TicketDescription' },
  { key: 'team', defaultLabel: 'Routed Team', defaultInternalName: 'AssignedTeam' },
  { key: 'startDate', defaultLabel: 'Start Date', defaultInternalName: 'StartDate' },
  { key: 'dueDate', defaultLabel: 'Due Date', defaultInternalName: 'DueDate' },
  { key: 'critical', defaultLabel: 'Critical \\ Outage', defaultInternalName: 'IsCritical' },
  { key: 'notify', defaultLabel: 'Update me when treatment starts', defaultInternalName: 'NotifyRequester' }
];

export const DEFAULT_NEW_FORM_FIELD_MAPPINGS: IFormFieldMapping[] = NEW_FORM_FIELD_DEFS.map(
  (d): IFormFieldMapping => ({
    formFieldKey: d.key,
    listColumnInternalName: d.defaultInternalName,
    label: d.defaultLabel,
    required: d.key === 'title',
    showWeeks: d.key === 'startDate' || d.key === 'dueDate' ? true : undefined
  })
);

/** Logical fields available in the ticket drawer before tenant mappings are applied. */
export const EDIT_FORM_FIELD_DEFS: { key: string; defaultLabel: string; defaultInternalName: string }[] = [
  { key: 'team', defaultLabel: 'Team', defaultInternalName: 'AssignedTeam' },
  { key: 'status', defaultLabel: 'Status', defaultInternalName: 'TicketStatus' },
  { key: 'owner', defaultLabel: 'Assignee', defaultInternalName: 'AssigneeName' },
  { key: 'startDate', defaultLabel: 'Start Date', defaultInternalName: 'StartDate' },
  { key: 'dueDate', defaultLabel: 'Due Date', defaultInternalName: 'DueDate' },
  { key: 'critical', defaultLabel: 'Critical \\ Outage', defaultInternalName: 'IsCritical' },
  { key: 'notify', defaultLabel: 'Notify on treatment start', defaultInternalName: 'NotifyRequester' },
  { key: 'title', defaultLabel: 'Title', defaultInternalName: 'Title' },
  { key: 'description', defaultLabel: 'Description', defaultInternalName: 'TicketDescription' },
  { key: 'faultDescription', defaultLabel: 'Fault Description', defaultInternalName: 'FaultDescription' },
  { key: 'rejectReason', defaultLabel: 'Reject Reason', defaultInternalName: 'RejectReason' }
];

export const DEFAULT_EDIT_FORM_FIELD_MAPPINGS: IFormFieldMapping[] = EDIT_FORM_FIELD_DEFS.map(
  (d): IFormFieldMapping => ({
    formFieldKey: d.key,
    listColumnInternalName: d.defaultInternalName,
    label: d.defaultLabel,
    required: d.key === 'rejectReason' || d.key === 'title',
    showWeeks: d.key === 'startDate' || d.key === 'dueDate' ? true : undefined
  })
);

/** Logical comment fields used to map a comments list to the discussion UI. */
export const COMMENT_FORM_FIELD_DEFS: { key: string; defaultLabel: string; defaultInternalName: string }[] = [
  { key: 'commentText', defaultLabel: 'Comment Text', defaultInternalName: 'CommentText' },
  { key: 'commentBy', defaultLabel: 'Comment By', defaultInternalName: 'CommentBy' },
  { key: 'ticketRef', defaultLabel: 'Ticket Reference ID', defaultInternalName: 'TicketRef' }
];

export const DEFAULT_COMMENT_FORM_FIELD_MAPPINGS: IFormFieldMapping[] = COMMENT_FORM_FIELD_DEFS.map(
  (d): IFormFieldMapping => ({
    formFieldKey: d.key,
    listColumnInternalName: d.defaultInternalName,
    label: d.defaultLabel,
    required: true
  })
);

export const DEFAULT_STATUS_FILTERS: IStatusFilterConfig[] = [
  {
    id: 'open',
    displayName: 'Open',
    statusValues: ['Open', 'Draft', 'New', 'Assigned', 'In Progress', 'InProgress', 'Waiting', 'Pending'],
    icon: 'fa-inbox',
    badgeClass: 'b-new'
  },
  {
    id: 'new',
    displayName: 'New',
    statusValues: ['New', 'Draft', 'Submitted'],
    icon: 'fa-circle-plus',
    badgeClass: 'b-new'
  },
  {
    id: 'inProgress',
    displayName: 'In Progress',
    statusValues: ['InProgress', 'In Progress', 'Working', 'Active', 'Under Review'],
    icon: 'fa-wrench',
    badgeClass: 'b-prog'
  },
  {
    id: 'waiting',
    displayName: 'Waiting',
    statusValues: ['Waiting', 'Pending', 'On Hold', 'Blocked', 'Need Info'],
    icon: 'fa-hourglass-half',
    badgeClass: 'b-wait'
  },
  {
    id: 'closed',
    displayName: 'Closed',
    statusValues: ['Closed', 'Rejected', 'Resolved', 'Done', 'Cancelled', 'Completed'],
    icon: 'fa-circle-check',
    badgeClass: 'b-done'
  }
];

export const DEFAULT_COLUMNS_CONFIG: IColumnDisplayConfig[] = [
  { internalName: 'title', displayName: 'Ticket', order: 1, visible: true, sortable: true },
  { internalName: 'requester', displayName: 'Requester', order: 2, visible: true, sortable: true },
  { internalName: 'status', displayName: 'Status', order: 3, visible: true, sortable: true },
  { internalName: 'category', displayName: 'Classification', order: 4, visible: true, sortable: true },
  { internalName: 'treatedBy', displayName: 'Assignee', order: 5, visible: true, sortable: true },
  { internalName: 'dueDate', displayName: 'Due Date', order: 6, visible: true, sortable: true },
  { internalName: 'created', displayName: 'Created', order: 7, visible: true, sortable: true }
];

export const STANDARD_TICKET_FIELDS: { internalName: string; displayName: string }[] = [
  { internalName: 'title', displayName: 'Ticket' },
  { internalName: 'id', displayName: 'ID' },
  { internalName: 'requester', displayName: 'Requester' },
  { internalName: 'RequesterName', displayName: 'Requester Name' },
  { internalName: 'status', displayName: 'Status' },
  { internalName: 'TicketStatus', displayName: 'Ticket Status' },
  { internalName: 'category', displayName: 'Classification' },
  { internalName: 'Category', displayName: 'Category' },
  { internalName: 'platform', displayName: 'Platform' },
  { internalName: 'Platform', displayName: 'Platform' },
  { internalName: 'requestType', displayName: 'Request Type' },
  { internalName: 'RequestType', displayName: 'Request Type' },
  { internalName: 'assignedTeam', displayName: 'Assigned Team' },
  { internalName: 'AssignedTeam', displayName: 'Assigned Team' },
  { internalName: 'treatedBy', displayName: 'Assignee' },
  { internalName: 'AssigneeName', displayName: 'Assignee Name' },
  { internalName: 'dueDate', displayName: 'Due Date' },
  { internalName: 'DueDate', displayName: 'Due Date' },
  { internalName: 'startDate', displayName: 'Start Date' },
  { internalName: 'StartDate', displayName: 'Start Date' },
  { internalName: 'created', displayName: 'Created' },
  { internalName: 'Created', displayName: 'Created' },
  { internalName: 'modified', displayName: 'Modified' },
  { internalName: 'Modified', displayName: 'Modified' },
  { internalName: 'critical', displayName: 'Critical' },
  { internalName: 'IsCritical', displayName: 'Is Critical' },
  { internalName: 'notifyOnTreatmentStart', displayName: 'Notify Requester' },
  { internalName: 'NotifyRequester', displayName: 'Notify Requester' },
  { internalName: 'description', displayName: 'Description' },
  { internalName: 'TicketDescription', displayName: 'Ticket Description' },
  { internalName: 'rejectReason', displayName: 'Reject Reason' },
  { internalName: 'RejectReason', displayName: 'Reject Reason' }
];
