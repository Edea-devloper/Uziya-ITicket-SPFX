import * as React from 'react';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface IFaultDescriptionControlProps {
  value: string;
  label: string;
  required?: boolean;
  readOnly: boolean;
  onChange: (html: string) => void;
}

const getPlainText = (html: string): string => html
  .replace(/<style[^>]*>[\s\S]*?<\/style>/gi, '')
  .replace(/<script[^>]*>[\s\S]*?<\/script>/gi, '')
  .replace(/<[^>]+>/g, ' ')
  .replace(/&nbsp;/gi, ' ')
  .replace(/&amp;/gi, '&')
  .replace(/\s+/g, ' ')
  .trim();

/** Edits formatted fault or resolution notes and returns HTML to the ticket form. */
export const FaultDescriptionControl: React.FC<IFaultDescriptionControlProps> = ({
  value,
  label,
  required = false,
  readOnly,
  onChange
}: IFaultDescriptionControlProps): React.ReactElement => {
  const { t } = useTranslation();
  const editorRef = React.useRef<HTMLDivElement>(null);
  const plainText: string = getPlainText(value);

  React.useEffect((): void => {
    const editor: HTMLDivElement | null = editorRef.current;
    if (editor && document.activeElement !== editor && editor.innerHTML !== value) {
      editor.innerHTML = value;
    }
  }, [value, readOnly]);

  const runCommand = (command: string, commandValue?: string): void => {
    editorRef.current?.focus();
    document.execCommand(command, false, commandValue);
    if (editorRef.current) onChange(editorRef.current.innerHTML);
  };

  const addLink = (): void => {
    const url: string | null = window.prompt('Enter the link URL');
    if (url) runCommand('createLink', url);
  };

  const toolbarButton = (command: string, icon: string, title: string, commandValue?: string): React.ReactElement => (
    <button
      type="button"
      title={title}
      aria-label={title}
      onMouseDown={(event: React.MouseEvent<HTMLButtonElement>): void => event.preventDefault()}
      onClick={(): void => runCommand(command, commandValue)}
    >
      <i className={`fa-solid ${icon}`} aria-hidden="true" />
    </button>
  );

  return (
    <section className={`fault-description-control ${readOnly ? 'read-only' : 'edit-mode'}`} aria-labelledby="faultDescriptionHeading">
      <div className="fault-description-head">
        <div className="fault-description-heading">
          <span className="fault-description-icon" aria-hidden="true"><i className="fa-solid fa-screwdriver-wrench" /></span>
          <div>
            <h3 id="faultDescriptionHeading">{label}{required && <span style={{ color: '#e81123' }}> *</span>}</h3>
            <p>{readOnly ? t(TRANSLATION_KEYS.DRAWER_FAULT_DESC_READONLY, 'Recorded diagnostic and resolution details') : t(TRANSLATION_KEYS.DRAWER_FAULT_DESC_EDITABLE, 'Describe the fault, diagnosis, and work performed')}</p>
          </div>
        </div>
        <span className={`fault-description-mode ${readOnly ? 'locked' : ''}`}>
          <i className={`fa-solid ${readOnly ? 'fa-lock' : 'fa-pen'}`} aria-hidden="true" />
          {readOnly ? t(TRANSLATION_KEYS.DRAWER_READONLY_BADGE, 'Read only') : t(TRANSLATION_KEYS.DRAWER_EDITABLE_BADGE, 'Editable')}
        </span>
      </div>

      <div className="fault-description-body">
        {!readOnly && (
          <div className="fault-description-toolbar" role="toolbar" aria-label="Fault description formatting">
            <select aria-label="Text style" defaultValue="p" onChange={(event): void => runCommand('formatBlock', event.target.value)}>
              <option value="p">Normal text</option>
              <option value="h2">Heading 2</option>
              <option value="h3">Heading 3</option>
            </select>
            <span className="toolbar-divider" />
            {toolbarButton('bold', 'fa-bold', 'Bold')}
            {toolbarButton('italic', 'fa-italic', 'Italic')}
            {toolbarButton('underline', 'fa-underline', 'Underline')}
            <span className="toolbar-divider" />
            {toolbarButton('insertUnorderedList', 'fa-list-ul', 'Bulleted list')}
            {toolbarButton('insertOrderedList', 'fa-list-ol', 'Numbered list')}
            <button type="button" title="Insert link" aria-label="Insert link" onMouseDown={(event): void => event.preventDefault()} onClick={addLink}>
              <i className="fa-solid fa-link" aria-hidden="true" />
            </button>
            {toolbarButton('removeFormat', 'fa-eraser', 'Clear formatting')}
          </div>
        )}

        {readOnly && !plainText ? (
          <div className="fault-description-empty"><i className="fa-regular fa-clipboard" aria-hidden="true" /><span>{t(TRANSLATION_KEYS.DRAWER_NO_FAULT_DESC, 'No fault description has been provided.')}</span></div>
        ) : (
          <div
            ref={editorRef}
            className="fault-description-editor"
            contentEditable={!readOnly}
            dir="ltr"
            suppressContentEditableWarning={true}
            role="textbox"
            aria-multiline="true"
            aria-readonly={readOnly}
            data-placeholder="Enter detailed fault symptoms, investigation findings, root cause, and resolution steps..."
            onInput={(event: React.FormEvent<HTMLDivElement>): void => onChange(event.currentTarget.innerHTML)}
          />
        )}
      </div>

      <div className="fault-description-foot">
        <span><i className={`fa-solid ${readOnly ? 'fa-shield-halved' : 'fa-circle-info'}`} aria-hidden="true" />{readOnly ? t(TRANSLATION_KEYS.DRAWER_FAULT_DESC_FOOT_READONLY, 'Only the assigned user can update this section while the ticket is In Progress.') : t(TRANSLATION_KEYS.DRAWER_FAULT_DESC_FOOT_EDITABLE, 'Use formatting to make diagnostic steps and outcomes easy to scan.')}</span>
        <span className="fault-description-count">{plainText.length.toLocaleString()} {t(TRANSLATION_KEYS.DRAWER_CHAR_COUNT, 'characters')}</span>
      </div>
    </section>
  );
};

export default FaultDescriptionControl;
