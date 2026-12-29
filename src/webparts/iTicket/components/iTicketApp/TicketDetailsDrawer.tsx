import * as React from 'react';
import { createPortal } from 'react-dom';
import { ICommentMention, ITicket, ITicketLogItem, ITicketCommentItem } from '../../interfaces/ITicket';
import { IFormFieldMapping, ISpFieldOption } from '../../interfaces/IConfigModels';
import { DEFAULT_TEAMS, DEFAULT_ASSIGNEES } from '../../constants/ClassificationConstants';
import { SharePointService } from '../../services/SharePoint/SharePointService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { PeoplePicker, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import { IPersonaProps } from '@fluentui/react/lib/Persona';
import FaultDescriptionControl from './FaultDescriptionControl';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';
import { getIsoWeekNumber } from '../../utils/dateUtils';
import { CONFIGURATION_SITE_URL } from '../../utils/configListUrls';
import { ReclassifyModal } from './ReclassifyModal';
import InternalDiscussion from './InternalDiscussion';
import { IITicketListNames } from '../../constants/ListNames';

export interface ITicketDetailsDrawerProps {
  ticket?: ITicket;
  isOpen: boolean;
  currentUser: string;
  currentUserEmail?: string;
  canUseManagerActions?: boolean;
  spContext?: WebPartContext;
  statusOptions?: string[];
  availableTeams?: string[];
  availableAssignees?: string[];
  spService?: SharePointService;
  selectedList?: string;
  commentsListTitle?: string;
  commentsFieldMappings?: Record<string, string>;
  internalCommentsListTitle?: string;
  canViewInternalDiscussion?: boolean;
  fieldMappings?: IFormFieldMapping[];
  availableFields?: ISpFieldOption[];
  classificationConfig?: Record<string, Record<string, Record<string, string>>>;
  onClose: () => void;
  onSave: (updatedTicket: ITicket, newLogItems: ITicketLogItem[], newFiles?: File[], removedFiles?: string[]) => Promise<void>;
  onAddComment: (ticketId: number, comment: string, mentionedUsers?: ICommentMention[]) => Promise<ITicketCommentItem | void>;
  onAddInternalComment: (ticketId: number, comment: string, mentionedUsers?: ICommentMention[]) => Promise<ITicketCommentItem | void>;
  onReassign: (ticketId: number, user: string, email?: string) => Promise<void>;
  onReclassify?: (
    ticketId: number,
    newRequestType: string,
    newCategory: string,
    newPlatform: string,
    newTeam: string
  ) => Promise<void>;
  onShowToast: (msg: string) => void;
}

function avatar(name?: string): React.ReactElement {
  const init: string = name ? name.trim().split(/\s+/).map((x: string): string => x[0]).slice(0, 2).join('').toUpperCase() : '?';
  let hash: number = 0;
  if (name) {
    for (let i: number = 0; i < name.length; i++) {
      hash = (hash + name.charCodeAt(i)) % 360;
    }
  }
  return (
    <span
      className="avatar"
      style={{ background: `linear-gradient(135deg, hsl(${hash}, 65%, 52%), hsl(${(hash + 50) % 360}, 70%, 45%))` }}
    >
      {init}
    </span>
  );
}

function fmtDate(iso?: string): string {
  if (!iso) return '—';
  const clean: string = iso.slice(0, 10);
  const parts: string[] = clean.split('-');
  if (parts.length === 3) {
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }
  return clean;
}

function fmtDateNow(): string {
  const d: Date = new Date();
  const mm: string = ('0' + (d.getMonth() + 1)).slice(-2);
  const dd: string = ('0' + d.getDate()).slice(-2);
  const hh: string = ('0' + d.getHours()).slice(-2);
  const min: string = ('0' + d.getMinutes()).slice(-2);
  return `${mm}/${dd} ${hh}:${min}`;
}

/** Displays and saves ticket details, workflow actions, attachments, and discussions. */
export const TicketDetailsDrawer: React.FC<ITicketDetailsDrawerProps> = ({
  ticket,
  isOpen,
  currentUser,
  currentUserEmail,
  canUseManagerActions = false,
  spContext,
  statusOptions,
  availableTeams,
  availableAssignees,
  spService,
  selectedList,
  commentsListTitle,
  commentsFieldMappings,
  internalCommentsListTitle = IITicketListNames.InternalComments,
  canViewInternalDiscussion = false,
  fieldMappings,
  availableFields,
  classificationConfig,
  onClose,
  onSave,
  onAddComment,
  onAddInternalComment,
  onReassign,
  onReclassify,
  onShowToast
}: ITicketDetailsDrawerProps): React.ReactElement => {
  const { t, language, dir } = useTranslation();

  const getIsoWeekText = (dateISO?: string): string => {
    const weekNum = getIsoWeekNumber(dateISO);
    if (weekNum === undefined) return '';
    return `${t(TRANSLATION_KEYS.ROW_WEEK, 'Week')} ${weekNum}`;
  };

  const teamsToRender: string[] = availableTeams && availableTeams.length > 0 ? availableTeams : DEFAULT_TEAMS;

  const [team, setTeam] = React.useState<string>('');
  const [status, setStatus] = React.useState<string>('New');
  const [owner, setOwner] = React.useState<string>('');
  const [startDate, setStartDate] = React.useState<string>('');
  const [dueDate, setDueDate] = React.useState<string>('');
  const [critical, setCritical] = React.useState<boolean>(false);
  const [notify, setNotify] = React.useState<boolean>(false);
  const [title, setTitle] = React.useState<string>('');
  const [description, setDescription] = React.useState<string>('');
  const [faultDescription, setFaultDescription] = React.useState<string>('');
  const [rejectReason, setRejectReason] = React.useState<string>('');
  const [files, setFiles] = React.useState<string[]>([]);
  const [newFilesToUpload, setNewFilesToUpload] = React.useState<File[]>([]);
  const [removedFiles, setRemovedFiles] = React.useState<string[]>([]);
  const [timelineItems, setTimelineItems] = React.useState<ITicketLogItem[]>([]);
  // SharePoint version history only exposes an Attachments true/false value.
  // Keep file-specific events created in this drawer separately so adding a
  // second file (where that boolean remains true) is still visible.
  const [attachmentActivityItems, setAttachmentActivityItems] = React.useState<ITicketLogItem[]>([]);
  const [loadingTimeline, setLoadingTimeline] = React.useState<boolean>(false);
  const [dynamicAssignees, setDynamicAssignees] = React.useState<string[]>([]);
  const [loadingAssignees, setLoadingAssignees] = React.useState<boolean>(false);
  const [isCurrentUserTeamMember, setIsCurrentUserTeamMember] = React.useState<boolean>(false);
  const [commentsList, setCommentsList] = React.useState<ITicketCommentItem[]>([]);
  const [loadingComments, setLoadingComments] = React.useState<boolean>(false);
  const [saving, setSaving] = React.useState<boolean>(false);
  const [sendingComment, setSendingComment] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [mentionedUsers, setMentionedUsers] = React.useState<ICommentMention[]>([]);
  const [mentionSearch, setMentionSearch] = React.useState<{ start: number; end: number; query: string } | undefined>();
  const [mentionSuggestions, setMentionSuggestions] = React.useState<ICommentMention[]>([]);
  const [mentionSearchLoading, setMentionSearchLoading] = React.useState<boolean>(false);
  const [mentionSearchError, setMentionSearchError] = React.useState<string>('');
  const [activeMentionSuggestion, setActiveMentionSuggestion] = React.useState<number>(0);
  const [choiceOptions, setChoiceOptions] = React.useState<Record<string, string[]>>({});
  const [isReassignOpen, setIsReassignOpen] = React.useState<boolean>(false);
  const [isReclassifyOpen, setIsReclassifyOpen] = React.useState<boolean>(false);
  const [reassignUser, setReassignUser] = React.useState<string>('');
  const [reassignUserEmail, setReassignUserEmail] = React.useState<string>('');
  const [reassigning, setReassigning] = React.useState<boolean>(false);
  const [activeDiscussionTab, setActiveDiscussionTab] = React.useState<'public' | 'internal'>('public');

  const rejectReasonRef = React.useRef<HTMLTextAreaElement>(null);
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const commentInputRef = React.useRef<HTMLTextAreaElement>(null);
  const publicDiscussionTabRef = React.useRef<HTMLButtonElement>(null);
  const internalDiscussionTabRef = React.useRef<HTMLButtonElement>(null);
  const lastInitializedTicketKeyRef = React.useRef<string | undefined>(undefined);
  const attachmentActivityTicketIdRef = React.useRef<number | undefined>(undefined);

  React.useLayoutEffect((): void => {
    const textarea: HTMLTextAreaElement | null = commentInputRef.current;
    if (!textarea) return;
    textarea.style.height = 'auto';
    textarea.style.height = `${textarea.scrollHeight}px`;
  }, [newComment]);

  React.useEffect(() => {
    setActiveDiscussionTab('public');
  }, [ticket?.id, isOpen]);

  React.useEffect((): void => {
    // Closing the drawer temporarily removes ticket from props. Keep its
    // activity until another ticket is opened, so close/reopen does not erase
    // the file-specific events that SharePoint cannot name in version history.
    if (ticket?.id !== undefined && attachmentActivityTicketIdRef.current !== ticket.id) {
      attachmentActivityTicketIdRef.current = ticket.id;
      setAttachmentActivityItems([]);
    }
  }, [ticket?.id]);

  React.useEffect(() => {
    if (!canViewInternalDiscussion && activeDiscussionTab === 'internal') {
      setActiveDiscussionTab('public');
    }
  }, [canViewInternalDiscussion, activeDiscussionTab]);

  const handleDiscussionTabKeyDown = (event: React.KeyboardEvent<HTMLButtonElement>): void => {
    if (event.key === 'ArrowRight' || event.key === 'ArrowLeft' || event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      let nextTab: 'public' | 'internal' = 'public';
      if (canViewInternalDiscussion) {
        if (event.key === 'End' ||
          event.key === 'ArrowRight' && activeDiscussionTab === 'public' ||
          event.key === 'ArrowLeft' && activeDiscussionTab === 'internal') {
          nextTab = 'internal';
        }
      }
      setActiveDiscussionTab(nextTab);
      (nextTab === 'public' ? publicDiscussionTabRef : internalDiscussionTabRef).current?.focus();
    }
  };

  const ticketFormKey: string | undefined = ticket
    ? JSON.stringify([
      ticket.id,
      ticket.assignedTeam,
      ticket.status,
      ticket.treatedBy,
      ticket.startDate,
      ticket.dueDate,
      ticket.critical,
      ticket.notifyOnTreatmentStart,
      ticket.title,
      ticket.description,
      ticket.faultDescription,
      ticket.rejectReason,
      ticket.files
    ])
    : undefined;

  React.useEffect(() => {
    if (!isOpen) return;

    const previousOverflow: string = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return (): void => {
      document.body.style.overflow = previousOverflow;
    };
  }, [isOpen]);

  React.useEffect(() => {
    if (!mentionSearch || !mentionSearch.query.trim() || !spService) {
      setMentionSuggestions([]);
      setMentionSearchLoading(false);
      setMentionSearchError('');
      return;
    }

    let isCurrent = true;
    setMentionSuggestions([]);
    setMentionSearchError('');
    const timer = window.setTimeout((): void => {
      setMentionSearchLoading(true);
      spService.searchPeople(mentionSearch.query)
        .then((people: ICommentMention[]): void => {
          if (isCurrent) {
            setMentionSuggestions(people);
            setActiveMentionSuggestion(0);
            setMentionSearchLoading(false);
          }
        })
        .catch((error: unknown): void => {
          if (isCurrent) {
            console.warn('Failed to search for comment mention suggestions.', error);
            setMentionSuggestions([]);
            setMentionSearchError('Unable to search people. Please try again.');
            setMentionSearchLoading(false);
          }
        });
    }, 250);

    return (): void => {
      isCurrent = false;
      window.clearTimeout(timer);
    };
  }, [mentionSearch, spService]);

  React.useEffect(() => {
    if (!ticket || !isOpen) {
      lastInitializedTicketKeyRef.current = undefined;
      return;
    }

    const formKey: string = JSON.stringify([ticketFormKey, teamsToRender[0]]);
    if (lastInitializedTicketKeyRef.current !== formKey) {
      lastInitializedTicketKeyRef.current = formKey;
      setTeam(ticket.assignedTeam || teamsToRender[0]);
      setStatus(ticket.status || 'New');
      setOwner(ticket.treatedBy || '');
      setStartDate(ticket.startDate ? ticket.startDate.slice(0, 10) : '');
      setDueDate(ticket.dueDate ? ticket.dueDate.slice(0, 10) : '');
      setCritical(Boolean(ticket.critical));
      setNotify(Boolean(ticket.notifyOnTreatmentStart));
      setTitle(ticket.title || '');
      setDescription(ticket.description || '');
      setFaultDescription(ticket.faultDescription || '');
      setRejectReason(ticket.rejectReason || '');
      setFiles(ticket.files ? [...ticket.files] : []);
      setNewFilesToUpload([]);
      setRemovedFiles([]);
      setNewComment('');
      setMentionedUsers([]);
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      setIsReassignOpen(false);
      setReassignUser('');
      setReassignUserEmail('');
    }
  }, [ticket, ticketFormKey, isOpen, teamsToRender]);

  React.useEffect(() => {
    if (ticket?.id !== undefined && isOpen && fieldMappings && availableFields && spService && selectedList) {
      fieldMappings.forEach(mItem => {
        const field = availableFields.find(f => f.key === mItem.listColumnInternalName);
        if (mItem.formFieldKey !== 'team' && mItem.formFieldKey !== 'status' && mItem.formFieldKey !== 'owner') {
          if (field && (field.type === 'Choice' || field.type === 'MultiChoice')) {
            spService.getFieldChoices(selectedList, field.key).then((choices: string[]): void => {
              if (choices && choices.length > 0) {
                setChoiceOptions(prev => ({ ...prev, [mItem.formFieldKey]: choices }));
              }
            }).catch((e: unknown): void => {
              console.warn('Failed to load choices', e);
            });
          }
        }
      });
    } else if (!isOpen) {
      setChoiceOptions({});
    }
  }, [ticket?.id, isOpen, fieldMappings, availableFields, spService, selectedList]);

  // Load live comments from HelpDeskComments list
  React.useEffect(() => {
    if (ticket && isOpen) {
      let isMounted = true;
      setLoadingComments(true);
      if (spService) {
        spService
          .getComments(ticket.id, commentsListTitle, commentsFieldMappings)
          .then((items: ITicketCommentItem[]): void => {
            if (isMounted) {
              setCommentsList(items);
              setLoadingComments(false);
            }
          })
          .catch((): void => {
            if (isMounted) {
              setCommentsList(ticket.comments || []);
              setLoadingComments(false);
            }
          });
      } else {
        setCommentsList(ticket.comments || []);
        setLoadingComments(false);
      }
      return (): void => {
        isMounted = false;
      };
    }
  }, [ticket?.id, isOpen, spService, commentsListTitle, commentsFieldMappings]);

  // Load users dynamically from the selected Team (SharePoint Group)
  React.useEffect(() => {
    if (!team || !isOpen) {
      setDynamicAssignees([]);
      return;
    }
    let isMounted = true;
    const fallbackList = availableAssignees && availableAssignees.length > 0 ? availableAssignees : DEFAULT_ASSIGNEES;
    if (spService) {
      setLoadingAssignees(true);
      spService
        .getGroupUsers(team)
        .then((users: string[]): void => {
          if (isMounted) {
            if (users && users.length > 0) {
              setDynamicAssignees(users);
            } else {
              setDynamicAssignees(fallbackList);
            }
            setLoadingAssignees(false);
          }
        })
        .catch((): void => {
          if (isMounted) {
            setDynamicAssignees(fallbackList);
            setLoadingAssignees(false);
          }
        });
    } else {
      setDynamicAssignees(fallbackList);
    }
    return (): void => {
      isMounted = false;
    };
  }, [team, isOpen, spService, availableAssignees]);

  // Team values represent SharePoint groups. Members of the ticket's selected
  // group can access the same quick actions as users in the manager group.
  React.useEffect(() => {
    let isMounted: boolean = true;
    setIsCurrentUserTeamMember(false);

    if (isOpen && team && spService) {
      spService.isCurrentUserMemberOfGroup(team)
        .then((isMember: boolean): void => {
          if (isMounted) setIsCurrentUserTeamMember(isMember);
        })
        .catch((): void => {
          if (isMounted) setIsCurrentUserTeamMember(false);
        });
    }

    return (): void => {
      isMounted = false;
    };
  }, [isOpen, team, spService]);

  // Load live SharePoint version history for timeline
  React.useEffect(() => {
    if (ticket && isOpen) {
      let isMounted = true;
      setLoadingTimeline(true);
      if (spService && selectedList) {
        spService
          .getItemVersions(
            ticket.id,
            selectedList,
            ticket,
            fieldMappings?.find((mapping: IFormFieldMapping): boolean => mapping.formFieldKey === 'status')?.listColumnInternalName
          )
          .then((items: ITicketLogItem[]): void => {
            if (isMounted) {
              setTimelineItems(items);
              setLoadingTimeline(false);
            }
          })
          .catch((): void => {
            if (isMounted) {
              setTimelineItems(ticket.log || []);
              setLoadingTimeline(false);
            }
          });
      } else {
        setTimelineItems(ticket.log || []);
        setLoadingTimeline(false);
      }
      return (): void => {
        isMounted = false;
      };
    }
  }, [ticket?.id, ticket?.modified, ticket?.status, ticket?.treatedBy, ticket?.requestType, ticket?.category, ticket?.platform, isOpen, spService, selectedList]);

  const visibleTimelineItems: ITicketLogItem[] = React.useMemo((): ITicketLogItem[] => {
    const seen: Record<string, boolean> = {};
    return [...attachmentActivityItems, ...timelineItems].filter((item: ITicketLogItem): boolean => {
      const key: string = `${item.w}|${item.t}`;
      if (seen[key]) return false;
      seen[key] = true;
      return true;
    });
  }, [attachmentActivityItems, timelineItems]);

  const optionsToRender: string[] = React.useMemo((): string[] => {
    const base: string[] = statusOptions && statusOptions.length > 0
      ? statusOptions
      : ['New', 'In Progress', 'Waiting', 'Closed', 'Rejected'];
    if (ticket && ticket.status && base.indexOf(ticket.status) === -1) {
      return [ticket.status, ...base];
    }
    return base;
  }, [statusOptions, ticket]);

  const getStatusTranslation = (st: string): string => {
    const s = (st || 'New').trim().toLowerCase().replace(/[\s\-_]/g, '');
    if (s === 'new' || s === 'draft' || s === 'submitted' || s === 'open') return t(TRANSLATION_KEYS.STATUS_NEW, st);
    // The stored Re-Assign value drives reassignment workflow, but is shown as In Progress.
    if (s === 'inprogress' || s === 'working' || s === 'active' || s === 'reassign') return t(TRANSLATION_KEYS.STATUS_IN_PROGRESS, 'In Progress');
    if (s === 'waiting' || s === 'pending' || s === 'onhold' || s === 'blocked') return t(TRANSLATION_KEYS.STATUS_WAITING, st);
    if (s === 'rejected' || s === 'closedrejected' || s === 'reject' || s === 'cancelled') return t(TRANSLATION_KEYS.STATUS_REJECTED, st);
    if (s === 'completed') {
      if (language === 'hebrew') return 'הושלם';
      if (language === 'spanish') return 'Completado';
      return 'Completed';
    }
    if (s === 'closed' || s === 'closedresolved' || s === 'resolved' || s === 'done') return t(TRANSLATION_KEYS.STATUS_CLOSED, st);
    return st;
  };

  const translateTimelineMessage = (wText?: string): string => {
    if (!wText) return '';
    const raw = String(wText).trim();
    if (!raw) return '';

    // SharePoint's version editor can be a service account instead of a ticket
    // participant. Status history deliberately shows the transition only.
    const statusMatch = raw.match(/^Status changed:\s*(.*?)\s*→\s*(.*?)(?:\s*by\s*.*)?$/i);
    if (statusMatch) {
      const prevSt = getStatusTranslation(statusMatch[1]);
      const currSt = getStatusTranslation(statusMatch[2]);
      if (language === 'hebrew') return `סטטוס שונה: ${prevSt} ← ${currSt}`;
      if (language === 'spanish') return `Estado cambiado: ${prevSt} → ${currSt}`;
      return `Status changed: ${prevSt} → ${currSt}`;
    }

    const createdMatch = raw.match(/^Ticket created by\s*(.*)$/i);
    if (createdMatch) {
      if (language === 'hebrew') return `פנייה נוצרה על ידי ${createdMatch[1]}`;
      if (language === 'spanish') return `Ticket creado por ${createdMatch[1]}`;
      return `Ticket created by ${createdMatch[1]}`;
    }

    const tookOwnershipMatch = raw.match(/^(.*?)\s+took ownership$/i);
    if (tookOwnershipMatch) {
      if (language === 'hebrew') return `${tookOwnershipMatch[1]} לקח/ה אחריות`;
      if (language === 'spanish') return `${tookOwnershipMatch[1]} tomó la propiedad`;
      return `${tookOwnershipMatch[1]} took ownership`;
    }

    const assigneeChangedMatch = raw.match(/^Assignee changed to\s*(.*?)\s*by\s*(.*)$/i);
    if (assigneeChangedMatch) {
      if (language === 'hebrew') return `מטפל שונה ל-${assigneeChangedMatch[1]} על ידי ${assigneeChangedMatch[2]}`;
      if (language === 'spanish') return `Asignado cambiado a ${assigneeChangedMatch[1]} por ${assigneeChangedMatch[2]}`;
      return `Assignee changed to ${assigneeChangedMatch[1]} by ${assigneeChangedMatch[2]}`;
    }

    const unassignedMatch = raw.match(/^Assignee unassigned by\s*(.*)$/i);
    if (unassignedMatch) {
      if (language === 'hebrew') return `הסרת מינוי מטפל על ידי ${unassignedMatch[1]}`;
      if (language === 'spanish') return `Asignación eliminada por ${unassignedMatch[1]}`;
      return `Assignee unassigned by ${unassignedMatch[1]}`;
    }

    const rejectedMatch = raw.match(/^Ticket closed as Rejected(.*?)\s*by\s*(.*)$/i);
    if (rejectedMatch) {
      if (language === 'hebrew') return `פנייה נסגרה כנדחתה${rejectedMatch[1]} על ידי ${rejectedMatch[2]}`;
      if (language === 'spanish') return `Ticket cerrado como Rechazado${rejectedMatch[1]} por ${rejectedMatch[2]}`;
      return `Ticket closed as Rejected${rejectedMatch[1]} by ${rejectedMatch[2]}`;
    }

    const autoRoutedMatch = raw.match(/^Auto-routed to team\s*(.*)$/i);
    if (autoRoutedMatch) {
      if (language === 'hebrew') return `נותב אוטומטית לצוות ${autoRoutedMatch[1]}`;
      if (language === 'spanish') return `Enrutado automáticamente al equipo ${autoRoutedMatch[1]}`;
      return `Auto-routed to team ${autoRoutedMatch[1]}`;
    }

    const teamChangedMatch = raw.match(/^Assigned team changed to\s*(.*?)\s*by\s*(.*)$/i);
    if (teamChangedMatch) {
      if (language === 'hebrew') return `צוות מטפל שונה ל-${teamChangedMatch[1]} על ידי ${teamChangedMatch[2]}`;
      if (language === 'spanish') return `Equipo asignado cambiado a ${teamChangedMatch[1]} por ${teamChangedMatch[2]}`;
      return `Assigned team changed to ${teamChangedMatch[1]} by ${teamChangedMatch[2]}`;
    }

    const titleChangedMatch = raw.match(/^Title changed to "(.*?)" by (.*)$/i);
    if (titleChangedMatch) {
      if (language === 'hebrew') return `נושא שונה ל-"${titleChangedMatch[1]}" על ידי ${titleChangedMatch[2]}`;
      if (language === 'spanish') return `Título cambiado a "${titleChangedMatch[1]}" por ${titleChangedMatch[2]}`;
      return `Title changed to "${titleChangedMatch[1]}" by ${titleChangedMatch[2]}`;
    }

    const descUpdatedMatch = raw.match(/^Description updated by (.*)$/i);
    if (descUpdatedMatch) {
      if (language === 'hebrew') return `תיאור עודכן על ידי ${descUpdatedMatch[1]}`;
      if (language === 'spanish') return `Descripción actualizada por ${descUpdatedMatch[1]}`;
      return `Description updated by ${descUpdatedMatch[1]}`;
    }

    const faultDescMatch = raw.match(/^Fault description updated by (.*)$/i);
    if (faultDescMatch) {
      if (language === 'hebrew') return `תיאור תקלה עודכן על ידי ${faultDescMatch[1]}`;
      if (language === 'spanish') return `Descripción de falla actualizada por ${faultDescMatch[1]}`;
      return `Fault description updated by ${faultDescMatch[1]}`;
    }

    const startDateMatch = raw.match(/^Start date changed to (.*?) by (.*)$/i);
    if (startDateMatch) {
      if (language === 'hebrew') return `תאריך התחלה שונה ל-${startDateMatch[1]} על ידי ${startDateMatch[2]}`;
      if (language === 'spanish') return `Fecha de inicio cambiada a ${startDateMatch[1]} por ${startDateMatch[2]}`;
      return `Start date changed to ${startDateMatch[1]} by ${startDateMatch[2]}`;
    }

    const dueDateMatch = raw.match(/^Due date changed to (.*?) by (.*)$/i);
    if (dueDateMatch) {
      if (language === 'hebrew') return `תאריך יעד שונה ל-${dueDateMatch[1]} על ידי ${dueDateMatch[2]}`;
      if (language === 'spanish') return `Fecha de vencimiento cambiada a ${dueDateMatch[1]} por ${dueDateMatch[2]}`;
      return `Due date changed to ${dueDateMatch[1]} by ${dueDateMatch[2]}`;
    }

    const criticalMatch = raw.match(/^Critical flag changed to (.*?) by (.*)$/i);
    if (criticalMatch) {
      const val = criticalMatch[1];
      const editor = criticalMatch[2];
      if (language === 'hebrew') return `סימון קריטי שונה ל-${val === 'Yes' || val === 'כן' ? 'כן' : val === 'No' || val === 'לא' ? 'לא' : val} על ידי ${editor}`;
      if (language === 'spanish') return `Indicador crítico cambiado a ${val === 'Yes' || val === 'Sí' ? 'Sí' : val === 'No' ? 'No' : val} por ${editor}`;
      return `Critical flag changed to ${val} by ${editor}`;
    }

    const notifyMatch = raw.match(/^Notify requester changed to (.*?) by (.*)$/i);
    if (notifyMatch) {
      const val = notifyMatch[1];
      const editor = notifyMatch[2];
      if (language === 'hebrew') return `עדכון הפונה שונה ל-${val === 'Yes' || val === 'כן' ? 'כן' : val === 'No' || val === 'לא' ? 'לא' : val} על ידי ${editor}`;
      if (language === 'spanish') return `Notificar al solicitante cambiado a ${val === 'Yes' || val === 'Sí' ? 'Sí' : val === 'No' ? 'No' : val} por ${editor}`;
      return `Notify requester changed to ${val} by ${editor}`;
    }

    const attachAddWithFileMatch = raw.match(/^Attachment added \((.*?)\) by (.*)$/i);
    if (attachAddWithFileMatch) {
      if (language === 'hebrew') return `קובץ מצורף נוסף (${attachAddWithFileMatch[1]}) על ידי ${attachAddWithFileMatch[2]}`;
      if (language === 'spanish') return `Archivo adjunto agregado (${attachAddWithFileMatch[1]}) por ${attachAddWithFileMatch[2]}`;
      return `Attachment added (${attachAddWithFileMatch[1]}) by ${attachAddWithFileMatch[2]}`;
    }

    const attachAddSimpleMatch = raw.match(/^Attachment added by (.*)$/i);
    if (attachAddSimpleMatch) {
      if (language === 'hebrew') return `קובץ מצורף נוסף על ידי ${attachAddSimpleMatch[1]}`;
      if (language === 'spanish') return `Archivo adjunto agregado por ${attachAddSimpleMatch[1]}`;
      return `Attachment added by ${attachAddSimpleMatch[1]}`;
    }

    const attachRmWithFileMatch = raw.match(/^Attachment removed \((.*?)\) by (.*)$/i);
    if (attachRmWithFileMatch) {
      if (language === 'hebrew') return `קובץ מצורף הוסר (${attachRmWithFileMatch[1]}) על ידי ${attachRmWithFileMatch[2]}`;
      if (language === 'spanish') return `Archivo adjunto eliminado (${attachRmWithFileMatch[1]}) por ${attachRmWithFileMatch[2]}`;
      return `Attachment removed (${attachRmWithFileMatch[1]}) by ${attachRmWithFileMatch[2]}`;
    }

    const attachRmSimpleMatch = raw.match(/^Attachment removed by (.*)$/i);
    if (attachRmSimpleMatch) {
      if (language === 'hebrew') return `קובץ מצורף הוסר על ידי ${attachRmSimpleMatch[1]}`;
      if (language === 'spanish') return `Archivo adjunto eliminado por ${attachRmSimpleMatch[1]}`;
      return `Attachment removed by ${attachRmSimpleMatch[1]}`;
    }

    const emailSentMatch = raw.match(/^Update email sent to requester by (.*)$/i);
    if (emailSentMatch) {
      if (language === 'hebrew') return `מייל עדכון נשלח לפונה על ידי ${emailSentMatch[1]}`;
      if (language === 'spanish') return `Correo de actualización enviado al solicitante por ${emailSentMatch[1]}`;
      return `Update email sent to requester by ${emailSentMatch[1]}`;
    }

    return raw;
  };

  const m: { cls: string; lbl: string } = React.useMemo((): { cls: string; lbl: string } => {
    const s = (status || 'New').trim().toLowerCase().replace(/[\s\-_]/g, '');
    let cls = 'b-new';
    if (s === 'new' || s === 'draft' || s === 'submitted' || s === 'open') cls = 'b-new';
    else if (s === 'inprogress' || s === 'working' || s === 'active' || s === 'reassign') cls = 'b-prog';
    else if (s === 'waiting' || s === 'pending' || s === 'onhold' || s === 'blocked') cls = 'b-wait';
    else if (s === 'rejected' || s === 'closedrejected' || s === 'reject' || s === 'cancelled') cls = 'b-rej';
    else if (s === 'closed' || s === 'closedresolved' || s === 'resolved' || s === 'done' || s === 'completed') cls = 'b-done';
    return { cls, lbl: getStatusTranslation(status) };
  }, [status, t]);

  if (!ticket) {
    return <></>;
  }

  const titleHeader: string = ticket.title && ticket.title.length > 36 ? ticket.title.slice(0, 36) + '…' : ticket.title;
  const normalize = (value?: string): string => (value || '').trim().toLowerCase().replace(/[\s\-_]/g, '');
  const hasFaultDescription: boolean = faultDescription
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .trim().length > 0;
  const isCompleted: boolean = normalize(ticket.status) === 'completed';
  const isClosed: boolean = normalize(ticket.status) === 'closed';
  const isFinalStatus: boolean = isCompleted || isClosed;
  const isNewStatus: boolean = normalize(status) === 'new';
  const currentUserNameNormalized: string = currentUser.trim().toLowerCase();
  const currentUserEmailNormalized: string = (currentUserEmail || '').trim().toLowerCase();
  const isRequester: boolean = (ticket.requester || '').trim().toLowerCase() === currentUserNameNormalized ||
    Boolean(currentUserEmailNormalized && (ticket.requesterEmail || '').trim().toLowerCase() === currentUserEmailNormalized);
  const isAssignedUser: boolean = Boolean(ticket.treatedBy) &&
    ((ticket.treatedBy || '').trim().toLowerCase() === currentUserNameNormalized ||
     Boolean(currentUserEmailNormalized && (ticket.treatedByEmail || '').trim().toLowerCase() === currentUserEmailNormalized));
  const canEditFaultDescription: boolean = isAssignedUser && !isFinalStatus;
  const canUseDiscussion: boolean = isRequester || isAssignedUser;
  // Requesters may add supporting files after submitting a ticket, even though
  // they cannot edit its treatment fields.
  const canAddAttachments: boolean = isRequester || canEditFaultDescription;
  const canRemoveAttachments: boolean = isRequester || canEditFaultDescription;
  const canUseQuickActions: boolean = canUseManagerActions || isCurrentUserTeamMember || isAssignedUser ||
    (isCompleted && isRequester);
  const canReturnToInProgress: boolean = isFinalStatus && canUseQuickActions;
  const showManagerActions: boolean = canUseQuickActions;
  const canReclassify: boolean = (canUseManagerActions || isAssignedUser || isCurrentUserTeamMember || !ticket.treatedBy) && !isClosed;
  // New tickets must be assigned/started before they can be submitted.
  const canSubmitTicket: boolean = !isNewStatus && !isFinalStatus && (canEditFaultDescription || showManagerActions);
  const lockStandardFields: boolean = true;

  const handleAssignToMe = async (): Promise<void> => {
    const currentStatus: string = status || ticket.status || 'New';
    const normalizedStatus: string = currentStatus.trim().toLowerCase().replace(/[\s\-_]/g, '');
    if (isAssignedUser && normalizedStatus === 'inprogress') {
      onShowToast('Ticket is already assigned to you');
      return;
    }

    const inProgOpt: string = optionsToRender.find((o: string): boolean => /progress/i.test(o)) || 'In Progress';
    const newStatus: string = normalizedStatus === 'new' || normalizedStatus === 'draft' || normalizedStatus === 'open' || normalizedStatus === 'completed'
      ? inProgOpt
      : currentStatus;
    const now: string = fmtDateNow();
    const newLogs: ITicketLogItem[] = [];
    if (currentUser !== (ticket.treatedBy || '')) {
      newLogs.push({ w: `${currentUser} took ownership`, t: now });
    }
    if (newStatus !== ticket.status) {
      newLogs.push({ w: `Status changed: ${ticket.status || 'New'} → ${newStatus} by ${currentUser}`, t: now });
    }

    const updatedTicket: ITicket = {
      ...ticket,
      treatedBy: currentUser,
      status: newStatus,
      log: [...newLogs, ...(ticket.log || [])]
    };

    setOwner(currentUser);
    setStatus(newStatus);
    setSaving(true);
    try {
      await onSave(updatedTicket, newLogs);
      if (newLogs.length > 0) {
        setTimelineItems((previous: ITicketLogItem[]): ITicketLogItem[] => [...newLogs, ...previous]);
      }
    } catch {
      // The parent reports persistence errors and keeps this drawer open.
    } finally {
      setSaving(false);
    }
  };

  const handleReturnToInProgress = async (): Promise<void> => {
    const inProgOpt: string = optionsToRender.find((o: string): boolean => /progress/i.test(o)) || 'In Progress';
    if (status === inProgOpt && ticket.status === inProgOpt) {
      onShowToast('Ticket is already In Progress');
      return;
    }
    const now: string = fmtDateNow();
    const newLogs: ITicketLogItem[] = status !== inProgOpt
      ? [{ w: `Status changed: ${ticket.status || 'New'} → ${inProgOpt} by ${currentUser}`, t: now }]
      : [];
    const updatedTicket: ITicket = {
      ...ticket,
      status: inProgOpt,
      rejectReason: '',
      reopenedDate: new Date().toISOString(),
      returnToInProgress: true,
      log: [...newLogs, ...(ticket.log || [])]
    };

    setStatus(inProgOpt);
    setRejectReason('');
    setSaving(true);
    try {
      await onSave(updatedTicket, newLogs);
      if (newLogs.length > 0) {
        setTimelineItems((previous: ITicketLogItem[]): ITicketLogItem[] => [...newLogs, ...previous]);
      }
      onShowToast(t(TRANSLATION_KEYS.APP_TOAST_RETURNED_IN_PROGRESS, 'Status returned to In Progress'));
    } catch {
      // The parent reports persistence errors and keeps this drawer open.
    } finally {
      setSaving(false);
    }
  };

  const handleFileRemove = async (index: number): Promise<void> => {
    const fileToRemove: string = files[index];
    if (!fileToRemove) return;

    if (isRequester) {
      const filesBeforeRemoval: string[] = [...files];
      const remainingFiles: string[] = files.filter((_, fileIndex: number): boolean => fileIndex !== index);
      const attachmentLog: ITicketLogItem[] = [{
        w: `Attachment removed (${fileToRemove}) by ${currentUser}`,
        t: fmtDateNow()
      }];
      setFiles(remainingFiles);
      setSaving(true);
      try {
        await onSave({ ...ticket, files: remainingFiles }, attachmentLog, [], [fileToRemove]);
        setAttachmentActivityItems((prev: ITicketLogItem[]): ITicketLogItem[] => [...attachmentLog, ...prev]);
      } catch {
        // The parent displays the SharePoint error; restore the attachment list.
        setFiles(filesBeforeRemoval);
      } finally {
        setSaving(false);
      }
      return;
    }

    if (ticket && ticket.files && ticket.files.indexOf(fileToRemove) !== -1) {
      setRemovedFiles((prev: string[]): string[] => [...prev, fileToRemove]);
    }
    setNewFilesToUpload((prev: File[]): File[] => prev.filter((f: File): boolean => f.name !== fileToRemove));
    setFiles((prev: string[]): string[] => prev.filter((_, i: number): boolean => i !== index));
  };

  const handleFileAdd = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    if (e.target.files && e.target.files.length > 0) {
      const addedFiles: File[] = Array.from(e.target.files);
      const addedNames: string[] = addedFiles.map((f: File): string => f.name);
      e.target.value = '';

      // A requester does not have access to the normal ticket Submit action.
      // Upload their additional files immediately so the Attach file action is
      // useful after the ticket has been submitted (including final statuses).
      if (isRequester) {
        const filesBeforeUpload: string[] = [...files];
        const attachmentLog: ITicketLogItem[] = [{
          w: `Attachment added (${addedNames.join(', ')}) by ${currentUser}`,
          t: fmtDateNow()
        }];
        // Show the selected files while the upload is running. onSave refreshes
        // the ticket from SharePoint, so do not append them again afterwards.
        setFiles([...filesBeforeUpload, ...addedNames]);
        setSaving(true);
        try {
          await onSave({ ...ticket, files: [...files, ...addedNames] }, attachmentLog, addedFiles);
          setAttachmentActivityItems((prev: ITicketLogItem[]): ITicketLogItem[] => [...attachmentLog, ...prev]);
        } catch {
          // The parent displays the SharePoint error; undo the optimistic display.
          setFiles(filesBeforeUpload);
        } finally {
          setSaving(false);
        }
        return;
      }

      setNewFilesToUpload((prev: File[]): File[] => [...prev, ...addedFiles]);
      setFiles((prev: string[]): string[] => [...prev, ...addedNames]);
    }
  };

  const handleCommentChange = (event: React.ChangeEvent<HTMLTextAreaElement>): void => {
    const value: string = event.currentTarget.value;
    const caret: number = event.currentTarget.selectionStart === null
      ? value.length
      : event.currentTarget.selectionStart;
    setNewComment(value);

    const beforeCaret: string = value.slice(0, caret);
    const match: RegExpMatchArray | null = beforeCaret.match(/(^|[^\w@])@([^\s@]*)$/);
    if (match && match.index !== undefined) {
      const start: number = match.index + match[1].length;
      setMentionSearch({ start, end: caret, query: match[2] });
    } else {
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      setMentionSearchError('');
    }
  };

  const selectMention = (person: ICommentMention): void => {
    if (!mentionSearch) return;
    const insertedMention: string = `@${person.displayName} `;
    const updatedComment: string = `${newComment.slice(0, mentionSearch.start)}${insertedMention}${newComment.slice(mentionSearch.end)}`;
    setNewComment(updatedComment);
    setMentionedUsers((current: ICommentMention[]): ICommentMention[] =>
      current.some((selected: ICommentMention): boolean => selected.loginName.toLowerCase() === person.loginName.toLowerCase())
        ? current
        : [...current, person]
    );
    setMentionSearch(undefined);
    setMentionSuggestions([]);
    setMentionSearchError('');
    window.setTimeout((): void => {
      const input: HTMLTextAreaElement | null = commentInputRef.current;
      if (input) {
        const caret: number = mentionSearch.start + insertedMention.length;
        input.focus();
        input.setSelectionRange(caret, caret);
      }
    }, 0);
  };

  const handleCommentSend = async (): Promise<void> => {
    const val: string = newComment.trim();
    if (!val || sendingComment || !canUseDiscussion) return;
    setSendingComment(true);
    try {
      const added = await onAddComment(ticket.id, val, mentionedUsers);
      if (added) {
        setCommentsList((prev: ITicketCommentItem[]): ITicketCommentItem[] => [...prev, added]);
      }
      setNewComment('');
      setMentionedUsers([]);
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      onShowToast(t(TRANSLATION_KEYS.APP_TOAST_COMMENT_ADDED, 'Comment added'));
    } catch (e) {
      console.error('Failed to add comment', e);
      onShowToast(t(TRANSLATION_KEYS.APP_TOAST_COMMENT_ERROR, 'Failed to add comment'));
    } finally {
      setSendingComment(false);
    }
  };

  const handleCommentKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>): void => {
    if (mentionSearch && e.key === 'ArrowDown' && mentionSuggestions.length > 0) {
      e.preventDefault();
      setActiveMentionSuggestion((current: number): number => (current + 1) % mentionSuggestions.length);
      return;
    }
    if (mentionSearch && e.key === 'ArrowUp' && mentionSuggestions.length > 0) {
      e.preventDefault();
      setActiveMentionSuggestion((current: number): number => (current - 1 + mentionSuggestions.length) % mentionSuggestions.length);
      return;
    }
    if (mentionSearch && e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      if (mentionSuggestions[activeMentionSuggestion]) {
        selectMention(mentionSuggestions[activeMentionSuggestion]);
      }
      return;
    }
    if (mentionSearch && e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      return;
    }
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleCommentSend().catch((): void => { /* handled */ });
    }
  };

  const handleReassignSave = async (): Promise<void> => {
    if (!reassignUser || reassigning) return;
    setReassigning(true);
    try {
      await onReassign(ticket.id, reassignUser, reassignUserEmail || undefined);
      setIsReassignOpen(false);
      onClose();
    } finally {
      setReassigning(false);
    }
  };

  const handleSave = async (): Promise<void> => {
    if (saving || !canSubmitTicket) return;
    const currentStatus: string = ticket.status || 'New';
    // Once the reassigned user submits the work, a Re-Assign ticket follows
    // the same completion path as an In Progress ticket.
    const shouldCompleteOnSubmit: boolean = isAssignedUser &&
      (normalize(currentStatus) === 'inprogress' || normalize(currentStatus) === 'reassign');
    if (shouldCompleteOnSubmit && !hasFaultDescription) {
      onShowToast('Fault Description is required before completing the ticket');
      return;
    }
    const completionStatus: string = optionsToRender.find((option: string): boolean => /completed/i.test(option)) ||
      optionsToRender.find((option: string): boolean => /closed/i.test(option)) || 'Completed';
    const submittedStatus: string = shouldCompleteOnSubmit ? completionStatus : status;
    const isRejected: boolean = /reject/i.test(submittedStatus);
    if (isRejected && !rejectReason.trim()) {
      onShowToast(t(TRANSLATION_KEYS.APP_TOAST_REJECT_REASON_REQUIRED, 'A Reject closure requires a reason'));
      rejectReasonRef.current?.focus();
      return;
    }

    const newLogs: ITicketLogItem[] = [];
    const now: string = fmtDateNow();

    if (owner !== (ticket.treatedBy || '') && owner) {
      if (owner === currentUser) {
        newLogs.push({ w: `${owner} took ownership`, t: now });
      } else {
        newLogs.push({ w: `Assignee changed to ${owner} by ${currentUser}`, t: now });
      }
    } else if (!owner && (ticket.treatedBy || '')) {
      newLogs.push({ w: `Assignee unassigned by ${currentUser}`, t: now });
    }

    if (submittedStatus !== ticket.status) {
      if (isRejected) {
        const reason: string = rejectReason.trim() ? `: ${rejectReason.trim()}` : '';
        newLogs.push({ w: `Ticket closed as Rejected${reason} by ${currentUser}`, t: now });
      } else {
        newLogs.push({ w: `Status changed: ${ticket.status || 'New'} → ${submittedStatus} by ${currentUser}`, t: now });
      }

      if (notify && /new/i.test(ticket.status || '') && /progress/i.test(submittedStatus)) {
        newLogs.push({ w: `Update email sent to requester by ${currentUser}`, t: now });
      }
    }

    if (team !== (ticket.assignedTeam || '')) {
      newLogs.push({ w: `Assigned team changed to ${team} by ${currentUser}`, t: now });
    }

    if (title.trim() && title.trim() !== (ticket.title || '').trim()) {
      newLogs.push({ w: `Title changed to "${title.trim()}" by ${currentUser}`, t: now });
    }

    if (description.trim() !== (ticket.description || '').trim()) {
      newLogs.push({ w: `Description updated by ${currentUser}`, t: now });
    }

    if (faultDescription.trim() !== (ticket.faultDescription || '').trim()) {
      newLogs.push({ w: `Fault description updated by ${currentUser}`, t: now });
    }

    const prevStart: string = ticket.startDate ? ticket.startDate.slice(0, 10) : '';
    if ((startDate || '') !== prevStart && (startDate || prevStart)) {
      newLogs.push({ w: `Start date changed to ${startDate || 'None'} by ${currentUser}`, t: now });
    }

    const prevDue: string = ticket.dueDate ? ticket.dueDate.slice(0, 10) : '';
    if ((dueDate || '') !== prevDue && (dueDate || prevDue)) {
      newLogs.push({ w: `Due date changed to ${dueDate || 'None'} by ${currentUser}`, t: now });
    }

    if (critical !== Boolean(ticket.critical)) {
      newLogs.push({ w: `Critical flag changed to ${critical ? 'Yes' : 'No'} by ${currentUser}`, t: now });
    }

    if (notify !== Boolean(ticket.notifyOnTreatmentStart)) {
      newLogs.push({ w: `Notify requester changed to ${notify ? 'Yes' : 'No'} by ${currentUser}`, t: now });
    }

    if (newFilesToUpload.length > 0) {
      newLogs.push({ w: `Attachment added (${newFilesToUpload.map((f: File): string => f.name).join(', ')}) by ${currentUser}`, t: now });
    }

    if (removedFiles.length > 0) {
      newLogs.push({ w: `Attachment removed (${removedFiles.join(', ')}) by ${currentUser}`, t: now });
    }

    const updated: ITicket = {
      ...ticket,
      title: title.trim() || ticket.title,
      description: description.trim() || ticket.description,
      faultDescription: faultDescription.trim(),
      assignedTeam: team,
      status: submittedStatus,
      treatedBy: owner,
      startDate: startDate || undefined,
      dueDate: dueDate || undefined,
      critical,
      notifyOnTreatmentStart: notify,
      rejectReason: isRejected ? rejectReason.trim() : ticket.rejectReason,
      ...(shouldCompleteOnSubmit
        ? (/closed/i.test(submittedStatus) ? { closedDate: new Date().toISOString() } : { completedDate: new Date().toISOString() })
        : {}),
      files: [...files],
      log: [...newLogs, ...(ticket.log || [])]
    };

    if (newLogs.length > 0) {
      setTimelineItems((prev: ITicketLogItem[]): ITicketLogItem[] => [...newLogs, ...prev]);
    }

    setSaving(true);
    try {
      await onSave(updated, newLogs, newFilesToUpload, removedFiles);
      onClose();
    } catch {
      // The parent reports the SharePoint error. Keep the drawer open so the
      // user can correct the value and retry.
    } finally {
      setSaving(false);
    }
  };

  const getMapping = (key: string): IFormFieldMapping | undefined => fieldMappings?.find(mItem => mItem.formFieldKey === key);
  const isFieldRequired = (key: string): boolean => getMapping(key)?.required ?? (key === 'title' || key === 'faultDescription');
  const showWeeks = (key: string): boolean => getMapping(key)?.showWeeks ?? true;

  const renderInput = (key: string, value: string, setValue: (v: string) => void, placeholder: string = "", multiline: boolean = false, type: string = "text", rows: number = 2): React.ReactElement => {
    const isReq = isFieldRequired(key);
    const m = getMapping(key);
    const choiceOpts = choiceOptions[m?.formFieldKey || ''];
    const disabled: boolean = key !== 'faultDescription' || !canEditFaultDescription;
    if (choiceOpts && choiceOpts.length > 0) {
      return (
        <select
          id={`d${key.charAt(0).toUpperCase() + key.slice(1)}`}
          value={value}
          onChange={e => setValue(e.target.value)}
          required={isReq}
          disabled={disabled}
        >
          <option value="">{t(TRANSLATION_KEYS.DRAWER_SELECT_OPTION_PREFIX, m?.label || key)}</option>
          {choiceOpts.map(opt => <option key={opt} value={opt}>{opt}</option>)}
        </select>
      );
    }
    if (multiline) {
      return (
        <textarea
          id={`d${key.charAt(0).toUpperCase() + key.slice(1)}`}
          rows={rows}
          placeholder={placeholder}
          value={value}
          onChange={(e: React.ChangeEvent<HTMLTextAreaElement>): void => setValue(e.target.value)}
          required={isReq}
          disabled={key === 'faultDescription' && disabled}
          readOnly={key !== 'faultDescription' && disabled}
          ref={key === 'rejectReason' ? rejectReasonRef : undefined}
        />
      );
    }
    return (
      <input
        type={type}
        id={`d${key.charAt(0).toUpperCase() + key.slice(1)}`}
        placeholder={placeholder}
        value={value}
        onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setValue(e.target.value)}
        required={isReq}
        disabled={disabled}
      />
    );
  };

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

  return createPortal(
    <div className="ticket-details-portal" dir={dir}>
      <div className={`drawer-veil ${isOpen ? 'open' : ''}`} id="veil" />
      <aside className={`drawer ${isOpen ? 'open' : ''}`} id="drawer" aria-label={t(TRANSLATION_KEYS.DRAWER_TICKET_DETAILS_ARIA, 'Ticket details')}>
        <div className="drawer-head">
          <div className="r1">
            <button className="close" id="drawerClose" type="button" onClick={onClose}>
              <i className="fa-solid fa-xmark" />
            </button>
            <h2>
              #<span id="dId">{ticket.id}</span> · <span id="dTitleH">{titleHeader}</span>
            </h2>
            <span className={`badge ${m.cls}`} id="dBadge">
              {m.lbl}
            </span>
          </div>
          <div className="meta">
            <span>
              <b>{t(TRANSLATION_KEYS.DRAWER_REQUESTER_LABEL, 'Requester:')}</b> <span id="dBy">{ticket.requester || '—'}</span>
            </span>
            <span>
              <b>{t(TRANSLATION_KEYS.DRAWER_CREATED_LABEL, 'Created:')}</b>{' '}
              <span id="dWhen">
                {fmtDate(ticket.created)} · {getIsoWeekText(ticket.created)}
              </span>
            </span>
            <span>
              <b>{t(TRANSLATION_KEYS.DRAWER_CLASSIFICATION_LABEL, 'Classification:')}</b>{' '}
              <span id="dCascade">
                {getTranslatedRequestType(ticket.requestType)} → {ticket.category ? (t(ticket.category) !== ticket.category ? t(ticket.category) : ticket.category) : ''} → {ticket.platform}
              </span>
              {canReclassify && (
                <button
                  type="button"
                  style={{
                    marginLeft: '8px',
                    padding: '2px 8px',
                    fontSize: '11.5px',
                    fontWeight: 600,
                    color: '#0078d4',
                    background: '#eff6fc',
                    border: '1px solid #c7e0f4',
                    borderRadius: '4px',
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '4px'
                  }}
                  onClick={(): void => setIsReclassifyOpen(true)}
                  title={t('Reclassify / Reroute Request', 'Reclassify / Reroute Request')}
                >
                  <i className="fa-solid fa-route" />
                  {t('Reclassify / Reroute', 'Reclassify / Reroute')}
                </button>
              )}
            </span>
          </div>
          <div className={`crit-banner ${critical ? 'on' : ''}`} id="dCritBanner">
            <i className="fa-solid fa-triangle-exclamation" /> {t(TRANSLATION_KEYS.DRAWER_CRITICAL_BANNER, 'Critical ticket — requires immediate attention')}
          </div>
        </div>

        <div className="drawer-body">
          <div className="row-3">
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_TEAM_LABEL, getMapping('team')?.label || 'Team')} {isFieldRequired('team') && <span style={{ color: '#e81123' }}>*</span>}</label>
              <select id="dTeam" value={team} disabled={lockStandardFields} onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => setTeam(e.target.value)} required={isFieldRequired('team')}>
                {team && teamsToRender.indexOf(team) === -1 && (
                  <option value={team}>{team}</option>
                )}
                {teamsToRender.map((tItem: string): React.ReactElement => (
                  <option key={tItem} value={tItem}>
                    {tItem}
                  </option>
                ))}
              </select>
            </div>
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_STATUS_LABEL, getMapping('status')?.label || 'Status')} {isFieldRequired('status') && <span style={{ color: '#e81123' }}>*</span>}</label>
              <select id="dStatus" value={status} disabled={lockStandardFields} onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => setStatus(e.target.value)} required={isFieldRequired('status')}>
                {optionsToRender.map((opt: string): React.ReactElement => (
                  <option key={opt} value={opt}>
                    {getStatusTranslation(opt)}
                  </option>
                ))}
              </select>
            </div>
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_ASSIGNEE_LABEL, getMapping('owner')?.label || 'Assignee')} {isFieldRequired('owner') && <span style={{ color: '#e81123' }}>*</span>} {loadingAssignees ? t(TRANSLATION_KEYS.DRAWER_ASSIGNEE_LOADING, '(Loading...)') : ''}</label>
              <select id="dOwner" value={owner} disabled={lockStandardFields} onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => setOwner(e.target.value)} required={isFieldRequired('owner')}>
                <option value="">{t(TRANSLATION_KEYS.DRAWER_UNASSIGNED_OPTION, '— Unassigned —')}</option>
                {owner && dynamicAssignees.indexOf(owner) === -1 && (
                  <option value={owner}>{owner}</option>
                )}
                {dynamicAssignees.map((u: string): React.ReactElement => (
                  <option key={u} value={u}>
                    {u}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {showManagerActions && (
            <div className="quick-links">
              {!isFinalStatus && (
                <button id="btnMe" type="button" disabled={saving} onClick={(): void => { handleAssignToMe().catch((): void => { /* handled */ }); }}>
                  <i className="fa-solid fa-hand" /> {t(TRANSLATION_KEYS.DRAWER_ASSIGN_TO_ME_BTN, 'Assign to me')}
                </button>
              )}
              {canReturnToInProgress && (
                <button id="btnReopen" type="button" disabled={saving} onClick={(): void => { handleReturnToInProgress().catch((): void => { /* handled */ }); }}>
                  <i className="fa-solid fa-rotate-right" /> {t(TRANSLATION_KEYS.DRAWER_RETURN_TO_IN_PROGRESS_BTN, 'Return to In Progress')}
                </button>
              )}
              {!isFinalStatus && (
                <button id="btnReassign" type="button" disabled={saving || reassigning} onClick={(): void => setIsReassignOpen(true)}>
                  <i className="fa-solid fa-user-pen" /> {t(TRANSLATION_KEYS.DRAWER_REASSIGN_BTN, 'ReAssign')}
                </button>
              )}
            </div>
          )}

          <div className={`reject-box ${/reject/i.test(status) ? 'on' : ''}`} id="rejectBox">
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_REJECT_REASON_LABEL, getMapping('rejectReason')?.label || 'Reject reason')} {isFieldRequired('rejectReason') && <span style={{ color: '#e81123' }}>*</span>}</label>
              {renderInput('rejectReason', rejectReason, setRejectReason, t(TRANSLATION_KEYS.DRAWER_REJECT_REASON_PLACEHOLDER, 'Why is this ticket being rejected?'), true, 'text', 2)}
            </div>
          </div>

          <div className="row-3">
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_START_DATE_LABEL, getMapping('startDate')?.label || 'Start Date')} {isFieldRequired('startDate') && <span style={{ color: '#e81123' }}>*</span>}</label>
              {renderInput('startDate', startDate, setStartDate, '', false, 'date')}
              {showWeeks('startDate') && (
                <div className="wk" id="dStartWk">
                  {getIsoWeekText(startDate)}
                </div>
              )}
            </div>
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_DUE_DATE_LABEL, getMapping('dueDate')?.label || 'Due Date')} {isFieldRequired('dueDate') && <span style={{ color: '#e81123' }}>*</span>}</label>
              {renderInput('dueDate', dueDate, setDueDate, '', false, 'date')}
              {showWeeks('dueDate') && (
                <div className="wk" id="dDueWk">
                  {getIsoWeekText(dueDate)}
                </div>
              )}
            </div>
            <div className="field">
              <label>{t(TRANSLATION_KEYS.DRAWER_OPTIONS_LABEL, 'Options')}</label>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8, paddingTop: 4 }}>
                <label className="switch">
                  <input
                    type="checkbox"
                    id="dCritical"
                    checked={critical}
                    disabled={lockStandardFields}
                    onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setCritical(e.target.checked)}
                  />{' '}
                  {t(TRANSLATION_KEYS.DRAWER_CRITICAL_OPTION, getMapping('critical')?.label || 'Critical \\ Outage')}
                </label>
                <label className="switch">
                  <input
                    type="checkbox"
                    id="dNotify"
                    checked={notify}
                    disabled={lockStandardFields}
                    onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setNotify(e.target.checked)}
                  />{' '}
                  {t(TRANSLATION_KEYS.DRAWER_NOTIFY_OPTION, getMapping('notify')?.label || 'Notify on treatment start')}
                </label>
              </div>
            </div>
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.DRAWER_TITLE_LABEL, getMapping('title')?.label || 'Title')} {isFieldRequired('title') && <span style={{ color: '#e81123' }}>*</span>}</label>
            {renderInput('title', title, setTitle, t(TRANSLATION_KEYS.DRAWER_TITLE_PLACEHOLDER, 'Update ticket title...'))}
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.DRAWER_DESCRIPTION_LABEL, getMapping('description')?.label || 'Description')} {isFieldRequired('description') && <span style={{ color: '#e81123' }}>*</span>}</label>
            {renderInput('description', description, setDescription, t(TRANSLATION_KEYS.DRAWER_DESCRIPTION_PLACEHOLDER, 'Add or update description...'), true, 'text', 4)}
          </div>

          <FaultDescriptionControl
            value={faultDescription}
            label={t(TRANSLATION_KEYS.DRAWER_FAULT_DESCRIPTION_LABEL, getMapping('faultDescription')?.label || 'Fault Description')}
            required={true}
            readOnly={!canEditFaultDescription}
            onChange={setFaultDescription}
          />

          <div className="field">
            <label>{t(TRANSLATION_KEYS.DRAWER_ATTACHMENTS_LABEL, 'Attachments')}</label>
            <div id="dFiles">
              {files.length > 0 ? (
                files.map((f: string, i: number): React.ReactElement => {
                  const attachmentUrl: string | undefined = ticket?.attachmentUrls?.[f] || (ticket?.id !== undefined
                    ? spService?.getAttachmentDownloadUrl(ticket.id, f, selectedList)
                    : undefined);

                  return (
                    <span className="file-chip" key={i}>
                      {attachmentUrl ? (
                        <a href={attachmentUrl} target="_blank" rel="noopener noreferrer" data-interception="off">
                          <i className="fa-solid fa-file" /> {f}
                        </a>
                      ) : (
                        <span><i className="fa-solid fa-file" /> {f}</span>
                      )}
                      <button
                        className="rm"
                        type="button"
                        disabled={!canRemoveAttachments || saving}
                        onClick={(): void => { handleFileRemove(i).catch((): void => { /* handled above */ }); }}
                      >
                        <i className="fa-solid fa-xmark" />
                      </button>
                    </span>
                  );
                })
              ) : (
                <span style={{ color: 'var(--text-3)', fontSize: 13 }}>{t(TRANSLATION_KEYS.DRAWER_NO_ATTACHMENTS, 'No attachments.')}</span>
              )}
            </div>
            <button className="link-btn" type="button" disabled={!canAddAttachments || saving} onClick={(): void => fileInputRef.current?.click()}>
              <i className="fa-solid fa-paperclip" /> {t(TRANSLATION_KEYS.DRAWER_ATTACH_FILE_BTN, 'Attach file')}
            </button>
            <input type="file" id="dFileInput" multiple hidden ref={fileInputRef} disabled={!canAddAttachments || saving} onChange={(event: React.ChangeEvent<HTMLInputElement>): void => { handleFileAdd(event).catch((): void => { /* handled above */ }); }} />
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.DRAWER_TIMELINE_LABEL, 'Timeline')}</label>
            <div className="timeline" id="dLog">
              {loadingTimeline && visibleTimelineItems.length === 0 ? (
                <div style={{ color: 'var(--text-3)', fontSize: 13, display: 'flex', alignItems: 'center', gap: 8, padding: '4px 0' }}>
                  <i className="fa-solid fa-spinner fa-spin" /> {t(TRANSLATION_KEYS.DRAWER_LOADING_TIMELINE, 'Loading timeline...')}
                </div>
              ) : visibleTimelineItems.length > 0 ? (
                visibleTimelineItems.map((l: ITicketLogItem, idx: number): React.ReactElement => (
                  <div className="tl-item" key={idx}>
                    <span className="dot" />
                    <div>
                      <div className="w">{translateTimelineMessage(l.w)}</div>
                      <div className="when">{l.t}</div>
                    </div>
                  </div>
                ))
              ) : (
                <span style={{ color: 'var(--text-3)', fontSize: 13 }}>{t(TRANSLATION_KEYS.DRAWER_NO_HISTORY, 'No history entries.')}</span>
              )}
            </div>
          </div>

          <div className="discussion-tabs" role="tablist" aria-label="Ticket discussions">
            <button
              ref={publicDiscussionTabRef}
              id="publicDiscussionTab"
              type="button"
              role="tab"
              aria-selected={activeDiscussionTab === 'public'}
              aria-controls="publicDiscussionPanel"
              tabIndex={activeDiscussionTab === 'public' ? 0 : -1}
              className={`discussion-tab ${activeDiscussionTab === 'public' ? 'active' : ''}`}
              onClick={(): void => setActiveDiscussionTab('public')}
              onKeyDown={handleDiscussionTabKeyDown}
            >
              Public Discussion
            </button>
            {canViewInternalDiscussion && (
              <button
                ref={internalDiscussionTabRef}
                id="internalDiscussionTab"
                type="button"
                role="tab"
                aria-selected={activeDiscussionTab === 'internal'}
                aria-controls="internalDiscussionPanel"
                tabIndex={activeDiscussionTab === 'internal' ? 0 : -1}
                className={`discussion-tab internal ${activeDiscussionTab === 'internal' ? 'active' : ''}`}
                onClick={(): void => setActiveDiscussionTab('internal')}
                onKeyDown={handleDiscussionTabKeyDown}
              >
                <i className="fa-solid fa-lock" /> Internal IT Discussion
              </button>
            )}
          </div>
          <div
            className="discussion-tab-panel"
            id="publicDiscussionPanel"
            role="tabpanel"
            aria-labelledby="publicDiscussionTab"
            hidden={activeDiscussionTab !== 'public'}
          >
          <div className="field">
            <label>{t(TRANSLATION_KEYS.DRAWER_DISCUSSION_LABEL, 'Discussion')}</label>
            <div className="comments" id="dComments">
              {loadingComments && commentsList.length === 0 ? (
                <div style={{ color: 'var(--text-3)', fontSize: 13, display: 'flex', alignItems: 'center', gap: 8, padding: '6px 2px' }}>
                  <i className="fa-solid fa-spinner fa-spin" /> {t(TRANSLATION_KEYS.DRAWER_LOADING_COMMENTS, 'Loading comments...')}
                </div>
              ) : commentsList.length > 0 ? (
                commentsList.map((c: ITicketCommentItem, idx: number): React.ReactElement => (
                  <div className="comment" key={c.id || idx}>
                    {avatar(c.who)}
                    <div className="cw">
                      <b>{c.who}</b> · <span style={{ color: 'var(--text-3)', fontSize: '11.5px' }}>{c.when}</span>
                      <div className="comment-text">{c.text}</div>
                    </div>
                  </div>
                ))
              ) : (
                <div style={{ color: 'var(--text-3)', fontSize: 13, padding: '6px 2px' }}>
                  {t(TRANSLATION_KEYS.DRAWER_NO_COMMENTS, 'No comments yet — be the first to reply.')}
                </div>
              )}
            </div>
            <div className="comment-composer" style={{ marginTop: 10 }}>
              <div className="comment-box">
                <textarea
                  id="dCommentInput"
                  ref={commentInputRef}
                  rows={1}
                  placeholder={t(TRANSLATION_KEYS.DRAWER_ADD_COMMENT_PLACEHOLDER, 'Add a comment or update...')}
                  value={newComment}
                  disabled={sendingComment || !canUseDiscussion}
                  onChange={handleCommentChange}
                  onKeyDown={handleCommentKeyDown}
                  aria-autocomplete="list"
                  aria-controls="comment-mention-suggestions"
                  aria-expanded={Boolean(mentionSearch && mentionSearch.query && mentionSuggestions.length > 0)}
                />
                <button
                  id="dCommentSend"
                  type="button"
                  disabled={sendingComment || !canUseDiscussion || !newComment.trim()}
                  onClick={(): void => {
                    handleCommentSend().catch((): void => { /* handled */ });
                  }}
                >
                  {sendingComment ? <i className="fa-solid fa-spinner fa-spin" /> : <i className="fa-solid fa-paper-plane" />}
                </button>
              </div>
              {mentionSearch && mentionSearch.query.trim() && (
                <div className="mention-suggestions" id="comment-mention-suggestions" role="listbox" aria-label="People suggestions">
                  {mentionSearchLoading ? (
                    <div className="mention-suggestion-status" role="status">
                      <i className="fa-solid fa-spinner fa-spin" /> Searching people...
                    </div>
                  ) : mentionSearchError ? (
                    <div className="mention-suggestion-status" role="alert">{mentionSearchError}</div>
                  ) : mentionSuggestions.length > 0 ? (
                    mentionSuggestions.map((person: ICommentMention, index: number): React.ReactElement => (
                      <button
                        className={`mention-suggestion ${activeMentionSuggestion === index ? 'active' : ''}`}
                        key={person.loginName}
                        type="button"
                        role="option"
                        aria-selected={activeMentionSuggestion === index}
                        onMouseDown={(event: React.MouseEvent<HTMLButtonElement>): void => event.preventDefault()}
                        onClick={(): void => selectMention(person)}
                      >
                        <span className="mention-avatar">{person.displayName.trim().charAt(0).toUpperCase()}</span>
                        <span className="mention-person">
                          <b>{person.displayName}</b>
                          {person.email && <small>{person.email}</small>}
                        </span>
                      </button>
                    ))
                  ) : (
                    <div className="mention-suggestion-status">No people found.</div>
                  )}
                </div>
              )}
              {mentionedUsers.length > 0 && (
                <div className="mentioned-users" aria-label="Selected mentioned users">
                  {mentionedUsers.map((person: ICommentMention): React.ReactElement => (
                    <span className="mentioned-user" key={person.loginName}>
                      @{person.displayName}
                      <button
                        type="button"
                        aria-label={`Remove ${person.displayName} mention`}
                        onClick={(): void => setMentionedUsers((current: ICommentMention[]): ICommentMention[] =>
                          current.filter((selected: ICommentMention): boolean => selected.loginName !== person.loginName)
                        )}
                      >
                        <i className="fa-solid fa-xmark" />
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          </div>
          </div>

          {canViewInternalDiscussion && (
            <div
              className="discussion-tab-panel"
              id="internalDiscussionPanel"
              role="tabpanel"
              aria-labelledby="internalDiscussionTab"
              hidden={activeDiscussionTab !== 'internal'}
            >
              {activeDiscussionTab === 'internal' && (
                <InternalDiscussion
                  ticketId={ticket.id}
                  isOpen={isOpen}
                  listTitle={internalCommentsListTitle}
                  fieldMappings={commentsFieldMappings}
                  canWrite={canViewInternalDiscussion}
                  spService={spService}
                  onAddComment={onAddInternalComment}
                  onShowToast={onShowToast}
                />
              )}
            </div>
          )}
        </div>

        <div className="drawer-foot">
          <button className="btn-secondary" id="drawerCancel" type="button" onClick={onClose}>
            {t(TRANSLATION_KEYS.DRAWER_CLOSE_BTN, 'Close')}
          </button>
          <button className="btn-primary submit-button" id="drawerSave" type="button" disabled={saving || !canSubmitTicket} onClick={handleSave}>
            <i className="fa-solid fa-paper-plane" /> {saving ? t(TRANSLATION_KEYS.MODAL_SUBMITTING_BTN, 'Submitting...') : t(TRANSLATION_KEYS.DRAWER_SUBMIT_BTN, 'Submit')}
          </button>
        </div>
      </aside>
      <div className={`overlay ${isReassignOpen ? 'open' : ''}`} role="dialog" aria-modal="true" aria-label="Reassign ticket">
        <div className="modal reassign-modal">
          <div className="modal-head">
            <h2>ReAssign ticket #{ticket.id}</h2>
            <button className="close" type="button" aria-label="Close" onClick={(): void => setIsReassignOpen(false)}>
              <i className="fa-solid fa-xmark" />
            </button>
          </div>
          <div className="modal-body">
            {spContext ? (
              <PeoplePicker
                context={{ absoluteUrl: CONFIGURATION_SITE_URL, msGraphClientFactory: spContext.msGraphClientFactory, spHttpClient: spContext.spHttpClient }}
                titleText="Person"
                personSelectionLimit={1}
                principalTypes={[PrincipalType.User]}
                ensureUser={true}
                required={true}
                onChange={(items: IPersonaProps[]): void => {
                  const selected: IPersonaProps | undefined = items[0];
                  setReassignUser(selected ? String(selected.text || selected.secondaryText || '') : '');
                  setReassignUserEmail(selected ? String(selected.secondaryText || '') : '');
                }}
              />
            ) : <div className="field"><label>Person</label><select value={reassignUser} onChange={(e): void => { setReassignUser(e.target.value); setReassignUserEmail(''); }}><option value="">— Select —</option>{dynamicAssignees.map(u => <option key={u}>{u}</option>)}</select></div>}
          </div>
          <div className="modal-foot">
            <button className="btn-secondary" type="button" onClick={(): void => setIsReassignOpen(false)}>Cancel</button>
            <button className="btn-primary" type="button" disabled={!reassignUser || reassigning} onClick={handleReassignSave}>Save</button>
          </div>
        </div>
      </div>

      <ReclassifyModal
        isOpen={isReclassifyOpen}
        ticket={ticket}
        classificationConfig={classificationConfig}
        availableTeams={availableTeams}
        onClose={(): void => setIsReclassifyOpen(false)}
        onConfirm={async (ticketId, newReq, newCat, newPlat, newTeam): Promise<void> => {
          if (onReclassify) {
            await onReclassify(ticketId, newReq, newCat, newPlat, newTeam);
          }
        }}
      />
    </div>,
    document.body
  );
};

export default TicketDetailsDrawer;
