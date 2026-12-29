import * as React from 'react';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface IConfigurationPromptProps {
  onOpenPropertyPane?: () => void;
}

/** Guides an administrator to configuration when no ticket list is available. */
export const ConfigurationPrompt: React.FC<IConfigurationPromptProps> = ({
  onOpenPropertyPane
}: IConfigurationPromptProps): React.ReactElement => {
  const { t } = useTranslation();

  return (
    <div
      style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        padding: '60px 24px',
        minHeight: '70vh',
        textAlign: 'center',
        background: 'var(--bg, #f2f4f8)',
        color: 'var(--text, #101828)'
      }}
    >
      <div
        style={{
          background: '#ffffff',
          border: '1px solid #e2e8f0',
          borderRadius: 16,
          padding: '40px 36px',
          maxWidth: 580,
          width: '100%',
          boxShadow: '0 10px 30px rgba(16, 24, 40, 0.08)'
        }}
      >
        <div
          style={{
            width: 64,
            height: 64,
            borderRadius: 16,
            background: 'linear-gradient(135deg, #2f6bff, #08b6c9)',
            display: 'grid',
            placeItems: 'center',
            color: '#ffffff',
            fontSize: 26,
            margin: '0 auto 20px',
            boxShadow: '0 6px 20px rgba(47, 107, 255, 0.35)'
          }}
        >
          <i className="fa-solid fa-sliders" />
        </div>

        <h2 style={{ fontSize: 22, fontWeight: 700, margin: '0 0 10px', color: '#101828' }}>
          {t(TRANSLATION_KEYS.CONFIG_TITLE, 'Select SharePoint Ticket List')}
        </h2>
        <p style={{ fontSize: 14, color: '#5c6675', margin: '0 0 26px', lineHeight: 1.5 }}>
          {t(TRANSLATION_KEYS.CONFIG_SUBTITLE, 'Please open the property pane and select your SharePoint List to load live service tickets into the dashboard.')}
        </p>

        <div
          style={{
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))',
            gap: 12,
            marginBottom: 28,
            textAlign: 'left'
          }}
        >
          <div
            style={{
              background: '#f8fafc',
              border: '1px solid #e2e8f0',
              borderRadius: 10,
              padding: '12px 14px'
            }}
          >
            <div style={{ fontSize: 12, fontWeight: 700, color: '#2f6bff', marginBottom: 4 }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP1_TITLE, 'Step 1: List')}
            </div>
            <div style={{ fontSize: 12, color: '#475569' }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP1_DESC, 'Select target SharePoint ticket list.')}
            </div>
          </div>

          <div
            style={{
              background: '#f8fafc',
              border: '1px solid #e2e8f0',
              borderRadius: 10,
              padding: '12px 14px'
            }}
          >
            <div style={{ fontSize: 12, fontWeight: 700, color: '#2f6bff', marginBottom: 4 }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP2_TITLE, 'Step 2: Status')}
            </div>
            <div style={{ fontSize: 12, color: '#475569' }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP2_DESC, 'Map status column & multi-status filter tabs.')}
            </div>
          </div>

          <div
            style={{
              background: '#f8fafc',
              border: '1px solid #e2e8f0',
              borderRadius: 10,
              padding: '12px 14px'
            }}
          >
            <div style={{ fontSize: 12, fontWeight: 700, color: '#2f6bff', marginBottom: 4 }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP3_TITLE, 'Step 3: Columns')}
            </div>
            <div style={{ fontSize: 12, color: '#475569' }}>
              {t(TRANSLATION_KEYS.CONFIG_STEP3_DESC, 'Select display columns, order & pagination.')}
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', gap: 12, justifyContent: 'center', flexWrap: 'wrap' }}>
          {onOpenPropertyPane && (
            <button
              type="button"
              onClick={onOpenPropertyPane}
              className="btn-primary"
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 8,
                padding: '11px 24px',
                fontSize: 14,
                fontWeight: 600,
                borderRadius: 10,
                border: 'none',
                background: 'linear-gradient(135deg, #2f6bff, #1f54d6)',
                color: '#ffffff',
                cursor: 'pointer',
                boxShadow: '0 4px 14px rgba(47, 107, 255, 0.35)'
              }}
            >
              <i className="fa-solid fa-gear" /> {t(TRANSLATION_KEYS.CONFIG_CONFIGURE_BTN, 'Configure Web Part')}
            </button>
          )}
        </div>
      </div>
    </div>
  );
};

export default ConfigurationPrompt;
