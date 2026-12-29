import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { IColumnDisplayConfig, IStatusFilterConfig } from '../../interfaces/IConfigModels';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';
import { getIsoWeekNumber } from '../../utils/dateUtils';

/**
 * Shared rendering helpers for a single ticket's field values, used by both
 * the desktop/tablet table (TicketRow) and the mobile card list
 * (TicketCard) so the two views always stay in sync with the configured
 * columns and stay visually consistent.
 */

export type TFunc = (key: string, ...args: (string | number)[]) => string;

const DEFAULT_STATUS_META: Record<string, { cls: string; lbl: string }> = {
  New: { cls: 'b-new', lbl: 'New' },
  InProgress: { cls: 'b-prog', lbl: 'In Progress' },
  'In Progress': { cls: 'b-prog', lbl: 'In Progress' },
  Waiting: { cls: 'b-wait', lbl: 'Waiting' },
  Closed: { cls: 'b-done', lbl: 'Closed' },
  Rejected: { cls: 'b-rej', lbl: 'Rejected' },
  Draft: { cls: 'b-new', lbl: 'Draft' },
  Assigned: { cls: 'b-prog', lbl: 'Assigned' },
  Resolved: { cls: 'b-done', lbl: 'Resolved' }
};

export const UserAvatar: React.FC<{ name?: string; email?: string }> = ({ name, email }) => {
  const [hasError, setHasError] = React.useState<boolean>(false);


  const cleanEmail = email ? email.trim() : '';
  const photoUrl: string | undefined = cleanEmail && typeof window !== 'undefined'
    ? `${window.location.origin}/_layouts/15/userphoto.aspx?size=M&accountname=${encodeURIComponent(cleanEmail)}`
    : undefined;

  if (photoUrl && !hasError) {
    return (
      <img
        src={photoUrl}
        alt={name || 'User'}
        className="avatar"
        onError={() => setHasError(true)}
        onLoad={(e) => {
          const img = e.currentTarget;
          if (img.naturalWidth <= 1 || img.naturalHeight <= 1) {
            setHasError(true);
          }
        }}
      />
    );
  }

  return (
    <span
      className="avatar"
      role="img"
      aria-label={name || 'User'}
      title={name || 'User'}
      style={{ background: '#64748b' }}
    >
      <i className="fa-solid fa-user" aria-hidden="true" />
    </span>
  );
};

export function avatar(name?: string, email?: string): React.ReactElement {
  return <UserAvatar name={name} email={email} />;
}

interface IPersonValue {
  name: string;
  email: string;
}

/** Extract identities from expanded SharePoint Person or Person/Group values. */
function getPersonValues(value: unknown): IPersonValue[] | undefined {
  const values: unknown[] = Array.isArray(value)
    ? value
    : value && typeof value === 'object' && Array.isArray((value as Record<string, unknown>).results)
    ? (value as Record<string, unknown>).results as unknown[]
    : [value];

  const people: IPersonValue[] = [];
  for (const entry of values) {
    if (!entry || typeof entry !== 'object') return undefined;
    const person: Record<string, unknown> = entry as Record<string, unknown>;
    const emailValue: unknown = person.EMail || person.Email || person.UserPrincipalName;
    const nameValue: unknown = person.Title || person.DisplayName || person.Name;
    // EMail is returned by the SharePoint REST expansion for Person fields.
    // Requiring it prevents Lookup fields from being mistaken for people.
    if (typeof emailValue !== 'string' || !emailValue.trim() || typeof nameValue !== 'string' || !nameValue.trim()) {
      return undefined;
    }
    people.push({ name: nameValue.trim(), email: emailValue.trim() });
  }
  return people.length > 0 ? people : undefined;
}

function renderPersonValue(value: unknown): React.ReactNode | undefined {
  const people: IPersonValue[] | undefined = getPersonValues(value);
  if (!people) return undefined;

  return (
    <div className="who">
      {people.map((person: IPersonValue, index: number): React.ReactElement => (
        <React.Fragment key={`${person.email}-${index}`}>
          <UserAvatar name={person.name} email={person.email} />
          <span className="nm">{person.name}</span>
        </React.Fragment>
      ))}
    </div>
  );
}

export function fmtDate(iso?: string): string {
  if (!iso) return '—';
  const clean: string = iso.slice(0, 10);
  const parts: string[] = clean.split('-');
  if (parts.length === 3) {
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }
  return clean;
}

export function dueClass(dueDate?: string, status?: string): string {
  if (!dueDate || status === 'Closed' || status === 'Rejected') return '';
  const today: Date = new Date();
  today.setHours(0, 0, 0, 0);
  const due: Date = new Date(dueDate.slice(0, 10) + 'T00:00:00');
  const diff: number = (due.getTime() - today.getTime()) / (24 * 3600 * 1000);
  return diff < 0 ? 'late' : diff <= 1 ? 'soon' : '';
}

/** Convert REST values from any supported SharePoint column into readable text. */
export function displaySharePointValue(value: unknown, translateFn?: (key: string, defaultVal?: string) => string): string {
  if (value === undefined || value === null || value === '') return '—';
  if (typeof value === 'boolean') {
    return translateFn
      ? value
        ? translateFn(TRANSLATION_KEYS.ROW_YES, 'Yes')
        : translateFn(TRANSLATION_KEYS.ROW_NO, 'No')
      : value
      ? 'Yes'
      : 'No';
  }
  if (typeof value === 'string' || typeof value === 'number') return String(value);

  if (Array.isArray(value)) {
    return value.map((part: unknown): string => displaySharePointValue(part, translateFn)).filter((part: string): boolean => part !== '—').join(', ') || '—';
  }

  if (typeof value === 'object') {
    const record: Record<string, unknown> = value as Record<string, unknown>;
    if (Array.isArray(record.results)) return displaySharePointValue(record.results, translateFn);
    if (record.Title !== undefined) return String(record.Title);
    if (record.title !== undefined) return String(record.title);
    if (record.Description !== undefined && record.Url !== undefined) return String(record.Description || record.Url);
    if (record.Url !== undefined) return String(record.Url);
    if (record.Label !== undefined) return String(record.Label);
    if (record.Value !== undefined) return String(record.Value);
  }

  return String(value);
}

export interface ITicketBadge {
  cls: string;
  lbl: string;
}

function getBadgeText(st: string, t: TFunc): string {
  const s = st.trim().toLowerCase().replace(/[\s\-_]/g, '');
  if (s === 'new' || s === 'draft' || s === 'open') return t(TRANSLATION_KEYS.STATUS_NEW, st);
  // Re-Assign remains the persisted workflow status; present it as In Progress.
  if (s === 'inprogress' || s === 'working' || s === 'active' || s === 'reassign') return t(TRANSLATION_KEYS.STATUS_IN_PROGRESS, 'In Progress');
  if (s === 'waiting' || s === 'pending' || s === 'onhold') return t(TRANSLATION_KEYS.STATUS_WAITING, st);
  if (s === 'closed' || s === 'resolved' || s === 'done') return t(TRANSLATION_KEYS.STATUS_CLOSED, st);
  if (s === 'rejected' || s === 'cancelled') return t(TRANSLATION_KEYS.STATUS_REJECTED, st);
  return st;
}

/** Resolves the status badge (CSS class + translated label) for a ticket, honoring
 *  any configured status-filter badge-class overrides. */
export function getTicketStatusBadge(
  ticket: ITicket,
  statusFilters: IStatusFilterConfig[] | undefined,
  t: TFunc
): ITicketBadge {
  const statusStr: string = ticket.status || 'New';
  const cleanStatus: string = statusStr.trim().toLowerCase().replace(/[\s\-_]/g, '');

  let cls: string = 'b-new';
  if (cleanStatus === 'inprogress' || cleanStatus === 'working' || cleanStatus === 'active' || cleanStatus === 'reassign') {
    cls = 'b-prog';
  } else if (cleanStatus === 'waiting' || cleanStatus === 'pending' || cleanStatus === 'onhold' || cleanStatus === 'blocked') {
    cls = 'b-wait';
  } else if (cleanStatus === 'closed' || cleanStatus === 'resolved' || cleanStatus === 'done' || cleanStatus === 'completed') {
    cls = 'b-done';
  } else if (cleanStatus === 'rejected' || cleanStatus === 'reject' || cleanStatus === 'cancelled') {
    cls = 'b-rej';
  } else if (DEFAULT_STATUS_META[statusStr]?.cls) {
    cls = DEFAULT_STATUS_META[statusStr].cls;
  }

  const lbl: string = getBadgeText(statusStr, t);

  if (statusFilters && statusFilters.length > 0) {
    for (const sf of statusFilters) {
      if (
        sf.statusValues.some(
          (val: string): boolean => val.trim().toLowerCase().replace(/[\s\-_]/g, '') === cleanStatus
        )
      ) {
        if (sf.badgeClass) cls = sf.badgeClass;
        break;
      }
    }
  }

  return { cls, lbl };
}

export type TicketFieldRenderer = (internalName: string) => React.ReactNode;

/** Builds a per-field renderer for one ticket, shared by the table row and the mobile card. */
export function createTicketFieldRenderer(ticket: ITicket, badge: ITicketBadge, t: TFunc): TicketFieldRenderer {
  const getTranslatedRequestType: (reqType?: string) => string = (reqType?: string): string => {
    if (!reqType) return '';
    const clean = reqType.trim();
    if (!clean) return '';

    const trDirect = t(clean);
    if (trDirect && trDirect !== clean) return trDirect;

    const norm = clean.toLowerCase().replace(/[\s\-_.]/g, '');
    const trNorm = t(`values.${norm}`);
    if (trNorm && trNorm !== `values.${norm}`) return trNorm;

    const trReq = t(`requestType.${norm}`);
    if (trReq && trReq !== `requestType.${norm}`) return trReq;

    return clean;
  };

  const getIsoWeekText = (dateISO?: string): string => {
    const weekNum = getIsoWeekNumber(dateISO);
    if (weekNum === undefined) return '';
    return `${t(TRANSLATION_KEYS.ROW_WEEK, 'Week')} ${weekNum}`;
  };

  return (internalName: string): React.ReactNode => {
    const normName = internalName.toLowerCase();
    switch (normName) {
      case 'title':
        return (
          <div className="t-title">
            <b>
              {ticket.critical ? (
                <span className="crit" title={t(TRANSLATION_KEYS.ROW_CRITICAL_TICKET, 'Critical ticket')}>
                  <i className="fa-solid fa-triangle-exclamation" />
                </span>
              ) : null}
              {ticket.title}
            </b>
            <span className="mono">
              #{ticket.id} {ticket.assignedTeam ? `· ${ticket.assignedTeam}` : ''}
            </span>
          </div>
        );

      case 'id':
        return <span className="mono">#{ticket.id}</span>;

      case 'requester':
      case 'requestername':
        return (
          <div className="who">
            {avatar(ticket.requester, ticket.requesterEmail)}
            <div>
              <div className="nm">{ticket.requester || t(TRANSLATION_KEYS.SIDEBAR_DEFAULT_USER, 'User')}</div>
              {ticket.requestType && <div className="tm">{getTranslatedRequestType(ticket.requestType)}</div>}
            </div>
          </div>
        );

      case 'status':
      case 'ticketstatus':
        return <span className={`badge ${badge.cls}`}>{badge.lbl}</span>;

      case 'category': {
        const category: string = ticket.category || t(TRANSLATION_KEYS.ROW_GENERAL_CATEGORY, 'General');
        return (
          <span className="tag">
            {t(category) !== category ? t(category) : category} {ticket.platform ? `· ${ticket.platform}` : ''}
          </span>
        );
      }

      case 'platform':
        return ticket.platform ? <span className="tag">{ticket.platform}</span> : <span className="mono">—</span>;

      case 'assignedteam':
        return ticket.assignedTeam ? (
          <span className="tag">{ticket.assignedTeam}</span>
        ) : (
          <span className="mono">—</span>
        );

      case 'requesttype':
        return ticket.requestType ? (
          <span className="tag">{getTranslatedRequestType(ticket.requestType)}</span>
        ) : (
          <span className="mono">—</span>
        );

      case 'treatedby':
      case 'assigneename':
      case 'assignee':
        return ticket.treatedBy ? (
          <div className="who">
            {avatar(ticket.treatedBy, ticket.treatedByEmail)}
            <span className="nm">{ticket.treatedBy}</span>
          </div>
        ) : (
          <span className="mono">{t(TRANSLATION_KEYS.ROW_UNASSIGNED, '— Unassigned —')}</span>
        );

      case 'duedate':
        return ticket.dueDate ? (
          <div className={`dateCell ${dueClass(ticket.dueDate, ticket.status)}`}>
            <span className="d">{fmtDate(ticket.dueDate)}</span>
            <span className="w">{getIsoWeekText(ticket.dueDate)}</span>
          </div>
        ) : (
          <span className="mono">—</span>
        );

      case 'startdate':
        return ticket.startDate ? (
          <div className="dateCell">
            <span className="d">{fmtDate(ticket.startDate)}</span>
            <span className="w">{getIsoWeekText(ticket.startDate)}</span>
          </div>
        ) : (
          <span className="mono">—</span>
        );

      case 'created':
        return ticket.created ? (
          <div className="dateCell">
            <span className="d">{fmtDate(ticket.created)}</span>
            <span className="w">{getIsoWeekText(ticket.created)}</span>
          </div>
        ) : (
          <span className="mono">—</span>
        );

      case 'modified':
        return ticket.modified ? (
          <div className="dateCell">
            <span className="d">{fmtDate(ticket.modified)}</span>
            <span className="w">{getIsoWeekText(ticket.modified)}</span>
          </div>
        ) : (
          <span className="mono">—</span>
        );

      case 'critical':
      case 'iscritical':
        return ticket.critical ? (
          <span className="crit" title={t(TRANSLATION_KEYS.ROW_CRITICAL_TICKET, 'Critical ticket')}>
            <i className="fa-solid fa-triangle-exclamation" /> {t(TRANSLATION_KEYS.ROW_YES, 'Yes')}
          </span>
        ) : (
          <span className="mono">{t(TRANSLATION_KEYS.ROW_NO, 'No')}</span>
        );

      case 'notifyrequester':
      case 'notifyontreatmentstart':
      case 'notify':
        return ticket.notifyOnTreatmentStart ? (
          <span>{t(TRANSLATION_KEYS.ROW_YES, 'Yes')}</span>
        ) : (
          <span className="mono">{t(TRANSLATION_KEYS.ROW_NO, 'No')}</span>
        );

      case 'description':
      case 'ticketdescription':
        return (
          <span
            style={{
              maxWidth: 240,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              display: 'inline-block'
            }}
          >
            {ticket.description || '—'}
          </span>
        );

      case 'rejectreason':
        return (
          <span
            style={{
              maxWidth: 200,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              display: 'inline-block'
            }}
          >
            {ticket.rejectReason || '—'}
          </span>
        );

      default: {
        const rawVal = ((ticket as unknown) as Record<string, unknown>)[internalName];
        const personValue: React.ReactNode | undefined = renderPersonValue(rawVal);
        if (personValue) return personValue;
        const displayValue: string = displaySharePointValue(rawVal, (key: string, defaultVal?: string): string =>
          defaultVal === undefined ? t(key) : t(key, defaultVal)
        );
        return displayValue === '—' ? <span className="mono">—</span> : displayValue;
      }
    }
  };
}

/** Resolves a translated, human-friendly display name for a configured column,
 *  shared by the table header row and the mobile card field labels. */
export function getColumnDisplayName(col: IColumnDisplayConfig, t: TFunc): string {
  if (!col) return '';
  const defaultFallback: string = col.displayName || col.internalName || '';
  const raw: string = `${col.internalName || ''} ${col.displayName || ''}`.toLowerCase().replace(/[\s\-_.]/g, '');

  let columnKey: string = col.internalName || '';

  if (raw === 'id' || raw.indexOf('ticketid') !== -1) {
    columnKey = 'id';
  } else if (raw.indexOf('requester') !== -1) {
    columnKey = 'requester';
  } else if (raw.indexOf('status') !== -1 || raw.indexOf('state') !== -1) {
    columnKey = 'status';
  } else if (raw.indexOf('classification') !== -1) {
    columnKey = 'classification';
  } else if (raw.indexOf('category') !== -1) {
    columnKey = 'category';
  } else if (raw.indexOf('assignee') !== -1 || raw.indexOf('treatedby') !== -1 || raw.indexOf('owner') !== -1) {
    columnKey = 'assignee';
  } else if (raw.indexOf('duedate') !== -1 || raw === 'due') {
    columnKey = 'dueDate';
  } else if (raw.indexOf('startdate') !== -1 || raw === 'start') {
    columnKey = 'startDate';
  } else if (raw.indexOf('created') !== -1) {
    columnKey = 'created';
  } else if (raw.indexOf('modified') !== -1) {
    columnKey = 'modified';
  } else if (raw.indexOf('platform') !== -1) {
    columnKey = 'platform';
  } else if (raw.indexOf('requesttype') !== -1) {
    columnKey = 'requestType';
  } else if (raw.indexOf('team') !== -1) {
    columnKey = 'team';
  } else if (raw.indexOf('critical') !== -1) {
    columnKey = 'critical';
  } else if (raw.indexOf('notify') !== -1) {
    columnKey = 'notifyRequester';
  } else if (raw.indexOf('description') !== -1) {
    columnKey = 'description';
  } else if (raw.indexOf('reject') !== -1) {
    columnKey = 'rejectReason';
  } else if (raw.indexOf('title') !== -1 || raw.indexOf('ticket') !== -1) {
    columnKey = 'ticket';
  }

  const candidates: string[] = [
    `columns.${columnKey}`,
    columnKey,
    `columns.${col.internalName}`,
    col.internalName || '',
    col.displayName || ''
  ];

  for (let i = 0; i < candidates.length; i++) {
    const cand = candidates[i];
    if (cand) {
      const tr = t(cand);
      if (tr && tr !== cand && tr !== `columns.${columnKey}` && tr !== `columns.${col.internalName}`) {
        return tr;
      }
    }
  }

  return defaultFallback;
}
