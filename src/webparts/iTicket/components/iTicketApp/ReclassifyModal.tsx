import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { CLASSIFICATION_CONFIG, DEFAULT_TEAMS } from '../../constants/ClassificationConstants';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface IReclassifyModalProps {
  isOpen: boolean;
  ticket?: ITicket;
  classificationConfig?: Record<string, Record<string, Record<string, string>>>;
  availableTeams?: string[];
  onClose: () => void;
  onConfirm: (
    ticketId: number,
    newRequestType: string,
    newCategory: string,
    newPlatform: string,
    newTeam: string
  ) => Promise<void>;
}

/** Lets an agent choose a new classification before saving the resulting route. */
export const ReclassifyModal: React.FC<IReclassifyModalProps> = ({
  isOpen,
  ticket,
  classificationConfig,
  availableTeams,
  onClose,
  onConfirm
}: IReclassifyModalProps): React.ReactElement => {
  const { t } = useTranslation();

  const config: Record<string, Record<string, Record<string, string>>> =
    classificationConfig || CLASSIFICATION_CONFIG;

  const [requestType, setRequestType] = React.useState<string>('');
  const [category, setCategory] = React.useState<string>('');
  const [platform, setPlatform] = React.useState<string>('');
  const [selectedTeam, setSelectedTeam] = React.useState<string>('');
  const [submitting, setSubmitting] = React.useState<boolean>(false);

  // Initialize selections when modal opens or ticket changes
  React.useEffect(() => {
    if (isOpen && ticket) {
      const curReq = ticket.requestType || Object.keys(config)[0] || '';
      const validCategories = curReq ? Object.keys(config[curReq] || {}) : [];
      const curCat = (ticket.category && validCategories.indexOf(ticket.category) !== -1)
        ? ticket.category
        : (validCategories[0] || '');
      const validPlatforms = (curReq && curCat) ? Object.keys(config[curReq]?.[curCat] || {}) : [];
      const curPlat = (ticket.platform && validPlatforms.indexOf(ticket.platform) !== -1)
        ? ticket.platform
        : (validPlatforms[0] || '');

      setRequestType(curReq);
      setCategory(curCat);
      setPlatform(curPlat);

      const autoTeam = (curReq && curCat && curPlat && config[curReq]?.[curCat]?.[curPlat])
        ? config[curReq][curCat][curPlat]
        : (ticket.assignedTeam || '');
      setSelectedTeam(autoTeam);
      setSubmitting(false);
    }
  }, [isOpen, ticket, config]);

  if (!isOpen || !ticket) {
    return <></>;
  }

  const requestTypes: string[] = Object.keys(config);
  const categories: string[] = requestType ? Object.keys(config[requestType] || {}) : [];
  const platforms: string[] = requestType && category ? Object.keys(config[requestType]?.[category] || {}) : [];

  const autoResolvedTeam: string = (requestType && category && platform && config[requestType]?.[category]?.[platform])
    ? config[requestType][category][platform]
    : '';

  const handleRequestTypeChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
    const newReq = e.target.value;
    const newCats = newReq ? Object.keys(config[newReq] || {}) : [];
    const newCat = newCats[0] || '';
    const newPlats = (newReq && newCat) ? Object.keys(config[newReq]?.[newCat] || {}) : [];
    const newPlat = newPlats[0] || '';
    const newAutoTeam = (newReq && newCat && newPlat && config[newReq]?.[newCat]?.[newPlat]) || '';

    setRequestType(newReq);
    setCategory(newCat);
    setPlatform(newPlat);
    if (newAutoTeam) setSelectedTeam(newAutoTeam);
  };

  const handleCategoryChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
    const newCat = e.target.value;
    const newPlats = (requestType && newCat) ? Object.keys(config[requestType]?.[newCat] || {}) : [];
    const newPlat = newPlats[0] || '';
    const newAutoTeam = (requestType && newCat && newPlat && config[requestType]?.[newCat]?.[newPlat]) || '';

    setCategory(newCat);
    setPlatform(newPlat);
    if (newAutoTeam) setSelectedTeam(newAutoTeam);
  };

  const handlePlatformChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
    const newPlat = e.target.value;
    const newAutoTeam = (requestType && category && newPlat && config[requestType]?.[category]?.[newPlat]) || '';
    setPlatform(newPlat);
    if (newAutoTeam) setSelectedTeam(newAutoTeam);
  };

  const teamsToRender: string[] = Array.from(new Set<string>([
    ...(availableTeams && availableTeams.length > 0 ? availableTeams : DEFAULT_TEAMS),
    ...(autoResolvedTeam ? [autoResolvedTeam] : []),
    ...(ticket.assignedTeam ? [ticket.assignedTeam] : []),
    ...(selectedTeam ? [selectedTeam] : [])
  ]));

  const currentTeamStr: string =
    ticket.assignedTeam ||
    (ticket.requestType && ticket.category && ticket.platform && config[ticket.requestType]?.[ticket.category]?.[ticket.platform]) ||
    '—';

  const currentClassificationStr = `${ticket.requestType || '—'} → ${ticket.category || '—'} → ${ticket.platform || '—'}`;
  const newClassificationStr = `${requestType || '—'} → ${category || '—'} → ${platform || '—'}`;
  const isTeamChanging = Boolean(selectedTeam && currentTeamStr && currentTeamStr !== '—' && selectedTeam.trim().toLowerCase() !== currentTeamStr.trim().toLowerCase());
  const isClassificationChanging = currentClassificationStr !== newClassificationStr || isTeamChanging;

  const handleSubmit = async (): Promise<void> => {
    if (!requestType || !category || !platform || !selectedTeam || submitting) return;
    setSubmitting(true);
    try {
      await onConfirm(ticket.id, requestType, category, platform, selectedTeam);
      onClose();
    } catch {
      setSubmitting(false);
    }
  };

  return (
    <div
      className="overlay open"
      id="reclassifyOverlay"
      style={{ zIndex: 12000 }}
      onClick={onClose}
    >
      <div
        className="modal"
        style={{ maxWidth: '620px', width: '92vw', margin: 'auto' }}
        role="dialog"
        aria-modal="true"
        onClick={(e: React.MouseEvent<HTMLDivElement>): void => e.stopPropagation()}
      >
        <div className="modal-head">
          <span className="m-ic">
            <i className="fa-solid fa-route" />
          </span>
          <div>
            <h2>{t('Reclassify / Reroute Request', 'Reclassify / Reroute Request')}</h2>
            <p>
              #{ticket.id} · {ticket.title}
            </p>
          </div>
          <button className="close" type="button" onClick={onClose} disabled={submitting}>
            <i className="fa-solid fa-xmark" />
          </button>
        </div>

        <div className="modal-body" style={{ display: 'flex', flexDirection: 'column', gap: '16px', padding: '20px' }}>

          {/* Classification & Routing Comparison Preview Card */}
          <div style={{
            background: 'var(--bg, #f8f9fc)',
            border: '1px solid var(--line, #e1e4ed)',
            borderRadius: '10px',
            padding: '14px 16px',
            display: 'flex',
            flexDirection: 'column',
            gap: '12px'
          }}>
            <div style={{ fontSize: '11px', fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.5px', color: 'var(--text-3, #667085)' }}>
              {t('Routing Preview Comparison', 'Routing Preview Comparison')}
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr auto 1fr', gap: '12px', alignItems: 'center' }}>
              {/* Current */}
              <div style={{
                background: '#fff',
                border: '1px solid var(--line, #e1e4ed)',
                borderRadius: '8px',
                padding: '10px 12px',
                display: 'flex',
                flexDirection: 'column',
                gap: '4px'
              }}>
                <span style={{ fontSize: '11px', color: 'var(--text-3, #667085)', fontWeight: 600 }}>{t('Current', 'Current')}</span>
                <span style={{ fontSize: '13px', fontWeight: 600, color: 'var(--text, #101828)' }}>{currentClassificationStr}</span>
                <span style={{ fontSize: '11.5px', color: '#334155', marginTop: '2px', fontWeight: 600 }}>
                  <i className="fa-solid fa-users" style={{ marginRight: '4px', color: '#64748b' }} />
                  {currentTeamStr}
                </span>
              </div>

              <i className="fa-solid fa-arrow-right" style={{ color: '#0078d4', fontSize: '14px' }} />

              {/* New */}
              <div style={{
                background: '#f0f6ff',
                border: '1px solid #0078d4',
                borderRadius: '8px',
                padding: '10px 12px',
                display: 'flex',
                flexDirection: 'column',
                gap: '4px'
              }}>
                <span style={{ fontSize: '11px', color: '#0078d4', fontWeight: 700 }}>{t('New Target', 'New Target')}</span>
                <span style={{ fontSize: '13px', fontWeight: 600, color: '#0f2744' }}>{newClassificationStr}</span>
                <span style={{ fontSize: '11.5px', color: '#005a9e', marginTop: '2px', fontWeight: 600 }}>
                  <i className="fa-solid fa-users" style={{ marginRight: '4px' }} />
                  {selectedTeam || '—'}
                </span>
              </div>
            </div>

            {isTeamChanging && (
              <div style={{
                background: '#fff8e6',
                border: '1px solid #ffe599',
                borderRadius: '6px',
                padding: '8px 12px',
                fontSize: '12px',
                color: '#8a5d00',
                display: 'flex',
                alignItems: 'center',
                gap: '8px'
              }}>
                <i className="fa-solid fa-paper-plane" style={{ color: '#d97706' }} />
                <span>
                  {t(
                    `Rerouting request assignment from "${currentTeamStr}" to "${selectedTeam}".`,
                    `Rerouting request assignment from "${currentTeamStr}" to "${selectedTeam}".`
                  )}
                </span>
              </div>
            )}
          </div>

          {/* Form Dropdowns */}
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '14px' }}>
            <div className="field">
              <label style={{ fontWeight: 600, fontSize: '12.5px', marginBottom: '4px', display: 'block' }}>
                {t(TRANSLATION_KEYS.columns.requestType, 'Request Type')} <span style={{ color: '#e81123' }}>*</span>
              </label>
              <select value={requestType} onChange={handleRequestTypeChange} disabled={submitting}>
                <option value="">{t('— Select Request Type —', '— Select Request Type —')}</option>
                {requestTypes.map(rt => (
                  <option key={rt} value={rt}>{rt}</option>
                ))}
              </select>
            </div>

            <div className="field">
              <label style={{ fontWeight: 600, fontSize: '12.5px', marginBottom: '4px', display: 'block' }}>
                {t(TRANSLATION_KEYS.columns.category, 'Category')} <span style={{ color: '#e81123' }}>*</span>
              </label>
              <select value={category} onChange={handleCategoryChange} disabled={!requestType || submitting}>
                <option value="">{t('— Select Category —', '— Select Category —')}</option>
                {categories.map(cat => (
                  <option key={cat} value={cat}>{cat}</option>
                ))}
              </select>
            </div>

            <div className="field">
              <label style={{ fontWeight: 600, fontSize: '12.5px', marginBottom: '4px', display: 'block' }}>
                {t(TRANSLATION_KEYS.columns.platform, 'Subcategory / Platform')} <span style={{ color: '#e81123' }}>*</span>
              </label>
              <select value={platform} onChange={handlePlatformChange} disabled={!category || submitting}>
                <option value="">{t('— Select Platform —', '— Select Platform —')}</option>
                {platforms.map(plat => (
                  <option key={plat} value={plat}>{plat}</option>
                ))}
              </select>
            </div>

            <div className="field">
              <label style={{ fontWeight: 600, fontSize: '12.5px', marginBottom: '4px', display: 'block' }}>
                {t(TRANSLATION_KEYS.columns.team, 'Assigned Team')} <span style={{ color: '#e81123' }}>*</span>
              </label>
              <select value={selectedTeam} onChange={(e) => setSelectedTeam(e.target.value)} disabled={submitting}>
                {teamsToRender.map(tm => (
                  <option key={tm} value={tm}>
                    {tm} {tm === autoResolvedTeam ? `(${t('Auto-resolved', 'Auto-resolved')})` : ''}
                  </option>
                ))}
              </select>
            </div>
          </div>
        </div>

        <div className="modal-foot">
          <button className="btn-secondary" type="button" onClick={onClose} disabled={submitting}>
            {t('Cancel', 'Cancel')}
          </button>
          <button
            className="btn-primary"
            type="button"
            onClick={handleSubmit}
            disabled={!requestType || !category || !platform || !selectedTeam || !isClassificationChanging || submitting}
          >
            {submitting ? (
              <>
                <i className="fa-solid fa-spinner fa-spin" style={{ marginRight: '6px' }} />
                {t('Saving & Rerouting...', 'Saving & Rerouting...')}
              </>
            ) : (
              <>
                <i className="fa-solid fa-check" style={{ marginRight: '6px' }} />
                {t('Confirm Reclassify & Reroute', 'Confirm Reclassify & Reroute')}
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
};
