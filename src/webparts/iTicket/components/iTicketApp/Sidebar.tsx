import * as React from 'react';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface ISidebarProps {
  openCount: number;
  userName: string;
  userRole?: string;
  userPhotoUrl?: string;
  logoUrl?: string;
  /** Whether the off-canvas mobile drawer is currently open (≤600px layouts). */
  isMobileOpen?: boolean;
  /** Closes the off-canvas mobile drawer, e.g. after picking a nav item. */
  onCloseMobile?: () => void;
}

/** Shows portal identity, current-user details, and mobile navigation state. */
export const Sidebar: React.FC<ISidebarProps> = ({
  openCount,
  userName,
  userRole,
  userPhotoUrl,
  logoUrl,
  isMobileOpen = false,
  onCloseMobile
}: ISidebarProps): React.ReactElement => {
  const { t } = useTranslation();
  const [photoError, setPhotoError] = React.useState<boolean>(false);
  const [logoError, setLogoError] = React.useState<boolean>(false);

  React.useEffect((): void => setLogoError(false), [logoUrl]);

  const displayUserRole = userRole || t(TRANSLATION_KEYS.SIDEBAR_DEFAULT_ROLE, 'System Admin');
  const displayUserName = userName || t(TRANSLATION_KEYS.SIDEBAR_DEFAULT_USER, 'User');

  const showPhoto: boolean = Boolean(userPhotoUrl && !photoError);
  const showCustomLogo: boolean = Boolean(logoUrl && !logoError);

  return (
    <aside className={`sidebar ${isMobileOpen ? 'open' : ''}`}>
      <div className="logo">
        <span className={`mark ${showCustomLogo ? 'custom-logo' : ''}`}>
          {showCustomLogo ? (
            <img
              src={logoUrl}
              alt={t(TRANSLATION_KEYS.SIDEBAR_LOGO_ALT, 'Logo')}
              className="custom-logo-img"
              onError={(): void => setLogoError(true)}
            />
          ) : (
            <i className="fa-solid fa-headset" />
          )}
        </span>
        <div>
          <b>{t(TRANSLATION_KEYS.SIDEBAR_HELPDESK_TITLE, 'Dan-IT-Portal')}</b>
          <small>{t(TRANSLATION_KEYS.SIDEBAR_POWERED_BY, 'Powered by SharePoint Online')}</small>
        </div>
      </div>
      <nav className="nav">
        <div className="section">{t(TRANSLATION_KEYS.SIDEBAR_GENERAL_SECTION, 'General')}</div>
        <button className="nav-item active" type="button" onClick={onCloseMobile}>
          <span className="ic">
            <i className="fa-solid fa-ticket" />
          </span>
          <span className="lbl">{t(TRANSLATION_KEYS.SIDEBAR_TICKETS_NAV, 'Tickets')}</span>
          <span className="count" id="navCount">
            {openCount}
          </span>
        </button>
      </nav>
      <div className="spacer" />
      <div className="user-card">
        {showPhoto ? (
          <img
            src={userPhotoUrl}
            alt={displayUserName}
            className="avatar"
            style={{ objectFit: 'cover' }}
            onError={(): void => setPhotoError(true)}
          />
        ) : (
          <span className="avatar" role="img" aria-label={displayUserName} title={displayUserName}>
            <i className="fa-solid fa-user" aria-hidden="true" />
          </span>
        )}
        <div>
          <div className="nm">{displayUserName}</div>
          <div className="rl">{displayUserRole}</div>
        </div>
      </div>
    </aside>
  );
};

export default Sidebar;
