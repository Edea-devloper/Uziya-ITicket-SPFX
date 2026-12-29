import * as React from 'react';
import { ICommentMention, ITicketCommentItem } from '../../interfaces/ITicket';
import { SharePointService } from '../../services/SharePoint/SharePointService';

export interface IInternalDiscussionProps {
  ticketId: number;
  isOpen: boolean;
  listTitle: string;
  fieldMappings?: Record<string, string>;
  canWrite: boolean;
  spService?: SharePointService;
  onAddComment: (
    ticketId: number,
    comment: string,
    mentionedUsers?: ICommentMention[]
  ) => Promise<ITicketCommentItem | void>;
  onShowToast: (message: string) => void;
}

function initials(name: string): string {
  return name.trim().split(/\s+/).slice(0, 2).map((part: string): string => part[0] || '').join('').toUpperCase() || '?';
}

/** Renders the permission-controlled IT-only conversation and saves @mentions. */
export const InternalDiscussion: React.FC<IInternalDiscussionProps> = ({
  ticketId,
  isOpen,
  listTitle,
  fieldMappings,
  canWrite,
  spService,
  onAddComment,
  onShowToast
}: IInternalDiscussionProps): React.ReactElement => {
  const [comments, setComments] = React.useState<ITicketCommentItem[]>([]);
  const [loading, setLoading] = React.useState<boolean>(false);
  const [loadError, setLoadError] = React.useState<string>('');
  const [sending, setSending] = React.useState<boolean>(false);
  const [newComment, setNewComment] = React.useState<string>('');
  const [mentionedUsers, setMentionedUsers] = React.useState<ICommentMention[]>([]);
  const [mentionSearch, setMentionSearch] = React.useState<{ start: number; end: number; query: string } | undefined>();
  const [mentionSuggestions, setMentionSuggestions] = React.useState<ICommentMention[]>([]);
  const [mentionSearchLoading, setMentionSearchLoading] = React.useState<boolean>(false);
  const [mentionSearchError, setMentionSearchError] = React.useState<string>('');
  const [activeMentionSuggestion, setActiveMentionSuggestion] = React.useState<number>(0);
  const inputRef = React.useRef<HTMLTextAreaElement>(null);

  React.useLayoutEffect((): void => {
    const textarea: HTMLTextAreaElement | null = inputRef.current;
    if (!textarea) return;
    textarea.style.height = 'auto';
    textarea.style.height = `${textarea.scrollHeight}px`;
  }, [newComment]);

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
            console.warn('Failed to search for internal discussion mention suggestions.', error);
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
    if (!isOpen || !spService) {
      setComments([]);
      setLoadError('');
      return;
    }

    let isCurrent = true;
    setLoading(true);
    setLoadError('');
    spService.getComments(ticketId, listTitle, fieldMappings, true)
      .then((items: ITicketCommentItem[]): void => {
        if (isCurrent) {
          setComments(items);
          setLoading(false);
        }
      }, (error: unknown): void => {
        if (isCurrent) {
          console.error('Failed to load internal discussion. Verify the internal list permissions and configuration.', error);
          setComments([]);
          const reason: string = error instanceof Error ? ` Details: ${error.message}` : '';
          setLoadError(
            `Internal discussion could not be loaded. Verify that "${listTitle}" exists and that the configured IT group has Read access.${reason}`
          );
          setLoading(false);
        }
      });

    return (): void => {
      isCurrent = false;
    };
  }, [ticketId, isOpen, spService, listTitle, fieldMappings]);

  const handleCommentChange = (event: React.ChangeEvent<HTMLTextAreaElement>): void => {
    const value: string = event.currentTarget.value;
    const caret: number = event.currentTarget.selectionStart === null ? value.length : event.currentTarget.selectionStart;
    setNewComment(value);

    const match: RegExpMatchArray | null = value.slice(0, caret).match(/(^|[^\w@])@([^\s@]*)$/);
    if (match && match.index !== undefined) {
      setMentionSearch({ start: match.index + match[1].length, end: caret, query: match[2] });
    } else {
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      setMentionSearchError('');
    }
  };

  const selectMention = (person: ICommentMention): void => {
    if (!mentionSearch) return;
    const mention: string = `@${person.displayName} `;
    setNewComment(`${newComment.slice(0, mentionSearch.start)}${mention}${newComment.slice(mentionSearch.end)}`);
    setMentionedUsers((current: ICommentMention[]): ICommentMention[] =>
      current.some((selected: ICommentMention): boolean => selected.loginName.toLowerCase() === person.loginName.toLowerCase())
        ? current
        : [...current, person]
    );
    setMentionSearch(undefined);
    setMentionSuggestions([]);
    setMentionSearchError('');
    window.setTimeout((): void => {
      if (!inputRef.current) return;
      const caret: number = mentionSearch.start + mention.length;
      inputRef.current.focus();
      inputRef.current.setSelectionRange(caret, caret);
    }, 0);
  };

  const sendComment = async (): Promise<void> => {
    const text: string = newComment.trim();
    if (!text || sending || !canWrite || loading || loadError) return;

    setSending(true);
    try {
      const added: ITicketCommentItem | void = await onAddComment(ticketId, text, mentionedUsers);
      if (!added) throw new Error('The internal comment was not saved.');
      setComments((previous: ITicketCommentItem[]): ITicketCommentItem[] => [...previous, added]);
      setNewComment('');
      setMentionedUsers([]);
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      onShowToast('Internal comment added');
    } catch (error) {
      console.error('Failed to add internal comment', error);
      onShowToast('Failed to add internal comment');
    } finally {
      setSending(false);
    }
  };

  const handleKeyDown = (event: React.KeyboardEvent<HTMLTextAreaElement>): void => {
    if (mentionSearch && event.key === 'ArrowDown' && mentionSuggestions.length > 0) {
      event.preventDefault();
      setActiveMentionSuggestion((current: number): number => (current + 1) % mentionSuggestions.length);
      return;
    }
    if (mentionSearch && event.key === 'ArrowUp' && mentionSuggestions.length > 0) {
      event.preventDefault();
      setActiveMentionSuggestion((current: number): number => (current - 1 + mentionSuggestions.length) % mentionSuggestions.length);
      return;
    }
    if (mentionSearch && event.key === 'Enter' && !event.shiftKey && mentionSuggestions[activeMentionSuggestion]) {
      event.preventDefault();
      selectMention(mentionSuggestions[activeMentionSuggestion]);
      return;
    }
    if (mentionSearch && event.key === 'Escape') {
      setMentionSearch(undefined);
      setMentionSuggestions([]);
      return;
    }
    if (event.key === 'Enter' && !event.shiftKey) {
      event.preventDefault();
      sendComment().catch((): void => { /* handled */ });
    }
  };

  return (
    <div className="field internal-discussion-section">
      <div className="internal-discussion-heading">
        <div>
          <label>Internal IT Discussion</label>
          <span className="internal-discussion-badge"><i className="fa-solid fa-lock" /> IT only</span>
        </div>
        <span className="internal-discussion-caption">Private team conversation</span>
      </div>
      <div className="internal-discussion-list comments" aria-live="polite">
        {loading && comments.length === 0 ? (
          <div className="internal-discussion-status" role="status"><i className="fa-solid fa-spinner fa-spin" /> Loading internal discussion...</div>
        ) : loadError ? (
          <div className="internal-discussion-error" role="alert">{loadError}</div>
        ) : comments.length > 0 ? (
          comments.map((comment: ITicketCommentItem, index: number): React.ReactElement => (
            <div className="comment" key={comment.id || index}>
              <span className="avatar internal-discussion-avatar">{initials(comment.who)}</span>
              <div className="cw">
                <b>{comment.who}</b> · <span className="internal-discussion-date">{comment.when}</span>
                <div className="comment-text">{comment.text}</div>
              </div>
            </div>
          ))
        ) : null}
      </div>
      <div className="internal-discussion-composer comment-composer">
        <div className="comment-box">
          <textarea
            ref={inputRef}
            id="dInternalCommentInput"
            rows={1}
            placeholder="Add an internal comment or @mention a teammate..."
            value={newComment}
            disabled={!canWrite || loading || Boolean(loadError) || sending}
            onChange={handleCommentChange}
            onKeyDown={handleKeyDown}
            aria-autocomplete="list"
            aria-controls="internal-comment-mention-suggestions"
            aria-expanded={Boolean(mentionSearch && mentionSearch.query && mentionSuggestions.length > 0)}
          />
          <button
            id="dInternalCommentSend"
            type="button"
            disabled={!canWrite || loading || Boolean(loadError) || sending || !newComment.trim()}
            onClick={(): void => { sendComment().catch((): void => { /* handled */ }); }}
            aria-label="Send internal comment"
          >
            {sending ? <i className="fa-solid fa-spinner fa-spin" /> : <i className="fa-solid fa-paper-plane" />}
          </button>
        </div>
        {mentionSearch && mentionSearch.query.trim() && (
          <div className="mention-suggestions" id="internal-comment-mention-suggestions" role="listbox" aria-label="People suggestions">
            {mentionSearchLoading ? (
              <div className="mention-suggestion-status" role="status"><i className="fa-solid fa-spinner fa-spin" /> Searching people...</div>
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
                  <span className="mention-person"><b>{person.displayName}</b>{person.email && <small>{person.email}</small>}</span>
                </button>
              ))
            ) : (
              <div className="mention-suggestion-status">No people found.</div>
            )}
          </div>
        )}
        {mentionedUsers.length > 0 && (
          <div className="mentioned-users" aria-label="Selected internal mentions">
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
  );
};

export default InternalDiscussion;
