export interface ITicketLogItem {
  w: string;
  t: string;
}

export interface ITicketCommentItem {
  id?: number;
  who: string;
  text: string;
  when: string;
  isInternal?: boolean;
}

export interface ICommentMention {
  displayName: string;
  email: string;
  loginName: string;
}

/** Normalized ticket model used by the UI regardless of the underlying list column names. */
export interface ITicket {
  /** Raw SharePoint fields retained for property-pane selected dashboard columns. */
  [fieldInternalName: string]: unknown;
  id: number;
  title: string;
  description?: string;
  faultDescription?: string;
  requestType?: string;
  category?: string;
  platform?: string;
  assignedTeam?: string;
  requester?: string;
  requesterEmail?: string;
  language?: string;
  status?: 'New' | 'InProgress' | 'Waiting' | 'Closed' | 'Rejected' | string;
  treatedBy?: string;
  treatedByEmail?: string;
  reAssign?: boolean;
  reAssignDate?: string;
  reClassify?: boolean;
  startDate?: string; // ISO YYYY-MM-DD
  dueDate?: string; // ISO YYYY-MM-DD
  critical?: boolean;
  notifyOnTreatmentStart?: boolean;
  rejectReason?: string;
  completedDate?: string;
  closedDate?: string;
  reopenedDate?: string;
  returnToInProgress?: boolean;
  autoCloseDate?: string;
  created?: string;
  modified?: string;
  files?: string[];
  /** SharePoint file URLs used for browser/Office preview of attachments. */
  attachmentUrls?: Record<string, string>;
  log?: ITicketLogItem[];
  comments?: ITicketCommentItem[];
}
