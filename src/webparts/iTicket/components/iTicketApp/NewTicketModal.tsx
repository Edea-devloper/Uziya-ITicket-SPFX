import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { CLASSIFICATION_CONFIG } from '../../constants/ClassificationConstants';
import { IClassificationLanguageKeys, IFormFieldMapping, ISpFieldOption } from '../../interfaces/IConfigModels';
import { SharePointService } from '../../services/SharePoint/SharePointService';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';
import { getIsoWeekNumber } from '../../utils/dateUtils';

export interface INewTicketModalProps {
  isOpen: boolean;
  nextId: number;
  currentUser: string;
  classificationConfig?: Record<string, Record<string, Record<string, string>>>;
  classificationLanguageKeysJson?: string;
  fieldMappings?: IFormFieldMapping[];
  availableFields?: ISpFieldOption[];
  spService?: SharePointService;
  selectedList?: string;
  onClose: () => void;
  onSubmit: (ticket: Partial<ITicket>, files: File[]) => Promise<void>;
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

const pad2 = (n: number): string => (n < 10 ? '0' + String(n) : String(n));

const getLocalTodayISO = (): string => {
  const d = new Date();
  const year = d.getFullYear();
  const month = pad2(d.getMonth() + 1);
  const day = pad2(d.getDate());
  return `${year}-${month}-${day}`;
};

const addDaysISO = (baseDateISO: string, days: number = 1): string => {
  if (!baseDateISO) return '';
  const parts = baseDateISO.split('-');
  if (parts.length === 3) {
    const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    d.setDate(d.getDate() + days);
    const year = d.getFullYear();
    const month = pad2(d.getMonth() + 1);
    const day = pad2(d.getDate());
    return `${year}-${month}-${day}`;
  }
  return '';
};

/** Collects, validates, and submits a new ticket with optional file attachments. */
export const NewTicketModal: React.FC<INewTicketModalProps> = ({
  isOpen,
  nextId,
  currentUser,
  classificationConfig,
  classificationLanguageKeysJson,
  fieldMappings,
  availableFields,
  spService,
  selectedList,
  onClose,
  onSubmit
}: INewTicketModalProps): React.ReactElement => {
  const { t, td } = useTranslation();

  const getIsoWeekText = (dateISO?: string): string => {
    const weekNum = getIsoWeekNumber(dateISO);
    if (weekNum === undefined) return '';
    return `${t(TRANSLATION_KEYS.ROW_WEEK, 'Week')} ${weekNum}`;
  };

  const initialStart = getLocalTodayISO();
  const initialDue = addDaysISO(initialStart, 1);

  const [requestType, setRequestType] = React.useState<string>('');
  const [category, setCategory] = React.useState<string>('');
  const [platform, setPlatform] = React.useState<string>('');
  const [title, setTitle] = React.useState<string>('');
  const [description, setDescription] = React.useState<string>('');
  const [startDate, setStartDate] = React.useState<string>(initialStart);
  const [dueDate, setDueDate] = React.useState<string>(initialDue);
  const [notify, setNotify] = React.useState<boolean>(false);
  const [critical, setCritical] = React.useState<boolean>(false);
  const [selectedFiles, setSelectedFiles] = React.useState<File[]>([]);
  const [dragActive, setDragActive] = React.useState<boolean>(false);
  const [submitting, setSubmitting] = React.useState<boolean>(false);
  const [choiceOptions, setChoiceOptions] = React.useState<Record<string, string[]>>({});

  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const config: Record<string, Record<string, Record<string, string>>> =
    classificationConfig || CLASSIFICATION_CONFIG;

  const classificationLanguageKeys: IClassificationLanguageKeys = React.useMemo(() => {
    try {
      const parsed: unknown = classificationLanguageKeysJson ? JSON.parse(classificationLanguageKeysJson) : {};
      return typeof parsed === 'object' && parsed !== null ? parsed as IClassificationLanguageKeys : {};
    } catch {
      return {};
    }
  }, [classificationLanguageKeysJson]);

  React.useEffect(() => {
    if (isOpen) {
      const today = getLocalTodayISO();
      const defaultDue = addDaysISO(today, 1);
      setRequestType('');
      setCategory('');
      setPlatform('');
      setTitle('');
      setDescription('');
      setStartDate(today);
      setDueDate(defaultDue);
      setNotify(false);
      setCritical(false);
      setSelectedFiles([]);
      setDragActive(false);
      setSubmitting(false);

      if (fieldMappings && availableFields && spService && selectedList) {
        fieldMappings.forEach(mItem => {
          const field = availableFields.find(f => f.key === mItem.listColumnInternalName);
          if (field && (field.type === 'Choice' || field.type === 'MultiChoice')) {
            spService.getFieldChoices(selectedList, field.key).then((choices: string[]): void => {
              if (choices && choices.length > 0) {
                setChoiceOptions(prev => ({ ...prev, [mItem.formFieldKey]: choices }));
              }
            }).catch((e: unknown): void => {
              console.warn('Failed to load choices', e);
            });
          }
        });
      }
    } else {
      setChoiceOptions({});
    }
  }, [isOpen, fieldMappings, availableFields, spService, selectedList]);

  if (!isOpen) {
    return <></>;
  }

  const resolvedTeam: string =
    requestType && category && platform && config[requestType]?.[category]?.[platform]
      ? config[requestType][category][platform]
      : '';

  const getMapping = (key: string): IFormFieldMapping | undefined => fieldMappings?.find(mItem => mItem.formFieldKey === key);
  const isFieldRequired = (key: string): boolean => getMapping(key)?.required ?? (key === 'title');

  const isValid: boolean = Boolean(
    requestType && category && platform &&
    (!isFieldRequired('title') || title.trim()) &&
    (!isFieldRequired('description') || description.trim()) &&
    (!isFieldRequired('startDate') || startDate) &&
    (!isFieldRequired('dueDate') || dueDate)
  );

  const requestTypes: string[] = Object.keys(config);
  const categories: string[] = requestType ? Object.keys(config[requestType] || {}) : [];
  const platforms: string[] = requestType && category ? Object.keys(config[requestType]?.[category] || {}) : [];

  // Keep option values in English for routing and SharePoint storage; translate labels only.
  const getOptionLabel = (value: string, languageKey?: string): string => {
    if (!languageKey) return value;
    const translated: string = td(languageKey);
    return translated === languageKey ? value : translated;
  };

  const handleDrag = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === 'dragenter' || e.type === 'dragover') {
      setDragActive(true);
    } else if (e.type === 'dragleave') {
      setDragActive(false);
    }
  };

  const handleDrop = async (e: React.DragEvent<HTMLDivElement>): Promise<void> => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      const files = Array.from(e.dataTransfer.files);
      const safeFiles = await Promise.all(files.map(async (f: File) => {
        const buf = await f.arrayBuffer();
        return new File([buf], f.name, { type: f.type });
      }));
      setSelectedFiles((prev: File[]): File[] => [...prev, ...safeFiles]);
    }
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const input: HTMLInputElement = e.currentTarget;
    if (input.files && input.files.length > 0) {
      const files = Array.from(input.files);
      input.value = '';
      const safeFiles = await Promise.all(files.map(async (f: File) => {
        const buf = await f.arrayBuffer();
        return new File([buf], f.name, { type: f.type });
      }));
      setSelectedFiles((prev: File[]): File[] => [...prev, ...safeFiles]);
    }
  };

  const handleRemoveFile = (index: number): void => {
    setSelectedFiles((prev: File[]): File[] => prev.filter((_, i: number): boolean => i !== index));
  };

  const handleSubmit = async (): Promise<void> => {
    if (!isValid || submitting) return;
    setSubmitting(true);
    try {
      await onSubmit(
        {
          id: nextId,
          title: title.trim(),
          description: description.trim() || '—',
          requestType,
          category,
          platform,
          assignedTeam: resolvedTeam || 'Iticket-ALL',
          requester: currentUser,
          status: 'New',
          startDate: startDate || getLocalTodayISO(),
          dueDate: dueDate || addDaysISO(startDate || getLocalTodayISO(), 1),
          critical,
          notifyOnTreatmentStart: notify,
          files: selectedFiles.map((f: File): string => f.name)
        },
        selectedFiles
      );
      onClose();
    } catch (e) {
      console.error('Error submitting ticket', e);
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div
      className="overlay open"
      id="overlay"
    >
      <div className="modal" role="dialog" aria-modal="true" onClick={(e: React.MouseEvent<HTMLDivElement>): void => e.stopPropagation()}>
        <div className="modal-head">
          <span className="m-ic">
            <i className="fa-solid fa-plus" />
          </span>
          <div>
            <h2>{t(TRANSLATION_KEYS.MODAL_NEW_SERVICE_TICKET, 'New Service Ticket')}</h2>
            <p>
              {t(TRANSLATION_KEYS.MODAL_REQUEST_HEADER, nextId, currentUser, fmtDate(getLocalTodayISO()))}
            </p>
          </div>
          <button className="close" id="mClose" type="button" onClick={onClose}>
            <i className="fa-solid fa-xmark" />
          </button>
        </div>

        <div className="modal-body">
          <div className="cascade">
            <div className="c-title">
              {t(TRANSLATION_KEYS.MODAL_CLASSIFICATION_HEADER, 'Classification: Request Type → Category → Platform')}
            </div>
            <div className="row-3">
              <div className="field">
                <label>{t(TRANSLATION_KEYS.MODAL_REQUEST_TYPE_LABEL, 'Request Type')} <span style={{ color: '#e81123' }}>*</span></label>
                <select
                  id="mType"
                  value={requestType}
                  onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => {
                    setRequestType(e.target.value);
                    setCategory('');
                    setPlatform('');
                  }}
                >
                  <option value="">{t(TRANSLATION_KEYS.MODAL_SELECT_PLACEHOLDER, 'Select...')}</option>
                  {requestTypes.map((ty: string): React.ReactElement => (
                    <option key={ty} value={ty}>
                      {getOptionLabel(ty, classificationLanguageKeys.requestTypes?.[ty])}
                    </option>
                  ))}
                </select>
              </div>
              <div className="field">
                <label>{t(TRANSLATION_KEYS.MODAL_CATEGORY_LABEL, 'Category')} <span style={{ color: '#e81123' }}>*</span></label>
                <select
                  id="mCat"
                  disabled={!requestType}
                  value={category}
                  onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => {
                    setCategory(e.target.value);
                    setPlatform('');
                  }}
                >
                  <option value="">{t(TRANSLATION_KEYS.MODAL_SELECT_PLACEHOLDER, 'Select...')}</option>
                  {categories.map((c: string): React.ReactElement => (
                    <option key={c} value={c}>
                      {getOptionLabel(c, classificationLanguageKeys.categories?.[requestType]?.[c])}
                    </option>
                  ))}
                </select>
              </div>
              <div className="field">
                <label>{t(TRANSLATION_KEYS.MODAL_PLATFORM_LABEL, 'Platform')} <span style={{ color: '#e81123' }}>*</span></label>
                <select
                  id="mPlat"
                  disabled={!category}
                  value={platform}
                  onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => setPlatform(e.target.value)}
                >
                  <option value="">{t(TRANSLATION_KEYS.MODAL_SELECT_PLACEHOLDER, 'Select...')}</option>
                  {platforms.map((p: string): React.ReactElement => (
                    <option key={p} value={p}>
                      {getOptionLabel(p, classificationLanguageKeys.platforms?.[requestType]?.[category]?.[p])}
                    </option>
                  ))}
                </select>
              </div>
            </div>
            <div className={`team-hint ${resolvedTeam ? 'on' : ''}`} id="teamHint">
              <i className="fa-solid fa-circle-check" /> {t(TRANSLATION_KEYS.MODAL_TEAM_ROUTING_HINT, 'Ticket will be routed to team:')} <b id="teamHintName">{resolvedTeam}</b>
            </div>
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.MODAL_TITLE_LABEL, getMapping('title')?.label || 'Title')} {isFieldRequired('title') && <span style={{ color: '#e81123' }}>*</span>}</label>
            <input
              type="text"
              id="mTitle"
              placeholder={t(TRANSLATION_KEYS.MODAL_TITLE_PLACEHOLDER, 'A short, clear summary of the request')}
              value={title}
              onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setTitle(e.target.value)}
            />
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.MODAL_DESCRIPTION_LABEL, getMapping('description')?.label || 'Description')} {isFieldRequired('description') && <span style={{ color: '#e81123' }}>*</span>}</label>
            <textarea
              id="mDesc"
              rows={4}
              dir="auto"
              placeholder={t(TRANSLATION_KEYS.MODAL_DESCRIPTION_PLACEHOLDER, 'What happened, when, and in which system? Please add screenshots as attachments.')}
              value={description}
              onChange={(e: React.ChangeEvent<HTMLTextAreaElement>): void => setDescription(e.target.value)}
            />
          </div>

          <div className="row-2">
            <div className="field">
              <label>{t(TRANSLATION_KEYS.MODAL_START_DATE_LABEL, getMapping('startDate')?.label || 'Start Date')}</label>
              <input
                type="date"
                id="mStart"
                value={startDate}
                onChange={(e: React.ChangeEvent<HTMLInputElement>): void => {
                  const newStart: string = e.target.value;
                  setStartDate(newStart);
                  if (newStart) {
                    setDueDate(addDaysISO(newStart, 1));
                  }
                }}
              />
              {getMapping('startDate')?.showWeeks !== false && (
                <div className="wk" id="mStartWk">
                  {getIsoWeekText(startDate)}
                </div>
              )}
            </div>
            <div className="field">
              <label>{t(TRANSLATION_KEYS.MODAL_DUE_DATE_LABEL, getMapping('dueDate')?.label || 'Due Date')}</label>
              {choiceOptions.dueDate && choiceOptions.dueDate.length > 0 ? (
                <select
                  id="mDue"
                  value={dueDate}
                  onChange={(e: React.ChangeEvent<HTMLSelectElement>): void => setDueDate(e.target.value)}
                >
                  <option value="">{t(TRANSLATION_KEYS.MODAL_SELECT_PLACEHOLDER, 'Select...')}</option>
                  {choiceOptions.dueDate.map((o: string): React.ReactElement => (
                    <option key={o} value={o}>{o}</option>
                  ))}
                </select>
              ) : (
                <input
                  type="date"
                  id="mDue"
                  value={dueDate}
                  onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setDueDate(e.target.value)}
                />
              )}
              {!choiceOptions.dueDate && getMapping('dueDate')?.showWeeks !== false && (
                <div className="wk" id="mDueWk">
                  {getIsoWeekText(dueDate)}
                </div>
              )}
            </div>
          </div>

          <div className="field">
            <label>{t(TRANSLATION_KEYS.MODAL_ATTACHMENTS_LABEL, getMapping('attachments')?.label || 'Attachments')}</label>
            <div
              className={`attach ${dragActive ? 'drag' : ''}`}
              id="attach"
              onDragEnter={handleDrag}
              onDragOver={handleDrag}
              onDragLeave={handleDrag}
              onDrop={handleDrop}
            >
              {selectedFiles.length === 0 && <span id="attachEmpty">{t(TRANSLATION_KEYS.MODAL_DRAG_FILES_HERE, 'Drag files here or ')}</span>}
              <button className="link" type="button" onClick={(): void => fileInputRef.current?.click()}>
                <i className="fa-solid fa-paperclip" /> {t(TRANSLATION_KEYS.MODAL_BROWSE, 'browse')}
              </button>
              <div id="attachFiles" style={{ marginTop: selectedFiles.length > 0 ? 8 : 0 }}>
                {selectedFiles.map((file: File, i: number): React.ReactElement => (
                  <span className="file-chip" key={i}>
                    <i className="fa-solid fa-file" /> {file.name}
                    <button
                      className="rm"
                      type="button"
                      onClick={(e: React.MouseEvent<HTMLButtonElement>): void => {
                        e.stopPropagation();
                        handleRemoveFile(i);
                      }}
                    >
                      <i className="fa-solid fa-xmark" />
                    </button>
                  </span>
                ))}
              </div>
              <input type="file" id="fileInput" multiple hidden ref={fileInputRef} onChange={handleFileChange} />
            </div>
          </div>

          <div className="switches">
            <label className="switch">
              <input
                type="checkbox"
                id="mNotify"
                checked={notify}
                onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setNotify(e.target.checked)}
              />{' '}
              {t(TRANSLATION_KEYS.MODAL_NOTIFY_LABEL, getMapping('notify')?.label || 'Update me when treatment starts')}
            </label>
            <label className="switch">
              <input
                type="checkbox"
                id="mCritical"
                checked={critical}
                onChange={(e: React.ChangeEvent<HTMLInputElement>): void => setCritical(e.target.checked)}
              />{' '}
              {t(TRANSLATION_KEYS.MODAL_CRITICAL_LABEL, getMapping('critical')?.label || 'Critical \\ Outage')}
            </label>
          </div>
        </div>

        <div className="modal-foot">
          <button className="btn-secondary" id="mCancel" type="button" onClick={onClose}>
            {t(TRANSLATION_KEYS.MODAL_CANCEL_BTN, 'Cancel')}
          </button>
          <button className="btn-primary" id="mSubmit" type="button" disabled={!isValid || submitting} onClick={handleSubmit}>
            <i className="fa-solid fa-paper-plane" /> {submitting ? t(TRANSLATION_KEYS.MODAL_SUBMITTING_BTN, 'Submitting...') : t(TRANSLATION_KEYS.MODAL_SUBMIT_BTN, 'Submit Ticket')}
          </button>
        </div>
      </div>
    </div>
  );
};

export default NewTicketModal;
