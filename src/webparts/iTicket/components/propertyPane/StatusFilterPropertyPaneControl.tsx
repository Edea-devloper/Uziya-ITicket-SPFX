import * as React from 'react';
import { IStatusFilterConfig, DEFAULT_STATUS_FILTERS } from '../../interfaces/IConfigModels';

export interface IStatusFilterPropertyPaneControlProps {
  label?: string;
  valueJson?: string;
  onChanged: (newValueJson: string) => void;
}

/** Administrator editor for the ticket-status tabs shown on the dashboard. */
export const StatusFilterPropertyPaneControl: React.FC<IStatusFilterPropertyPaneControlProps> = ({
  label = 'Status Filter Tabs & Mappings',
  valueJson,
  onChanged
}: IStatusFilterPropertyPaneControlProps): React.ReactElement => {
  const [filters, setFilters] = React.useState<IStatusFilterConfig[]>(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed;
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_STATUS_FILTERS;
  });

  // Keep state in sync if valueJson changes externally
  React.useEffect(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          setFilters(parsed);
        }
      }
    } catch {
      // ignore
    }
  }, [valueJson]);

  const updateFilters = (updated: IStatusFilterConfig[]): void => {
    setFilters(updated);
    onChanged(JSON.stringify(updated));
  };

  const handleNameChange = (index: number, newName: string): void => {
    const updated = [...filters];
    updated[index] = { ...updated[index], displayName: newName };
    updateFilters(updated);
  };

  const handleValuesChange = (index: number, rawValues: string): void => {
    const valuesArray = rawValues
      .split(',')
      .map((s: string): string => s.trim())
      .filter((s: string): boolean => s.length > 0);
    const updated = [...filters];
    updated[index] = { ...updated[index], statusValues: valuesArray };
    updateFilters(updated);
  };

  const handleAddTab = (): void => {
    const newId = `status_${Date.now()}`;
    const newTab: IStatusFilterConfig = {
      id: newId,
      displayName: 'New Status',
      statusValues: ['New', 'Draft'],
      icon: 'fa-tag',
      badgeClass: 'b-new'
    };
    updateFilters([...filters, newTab]);
  };

  const handleDeleteTab = (index: number): void => {
    if (filters.length <= 1) return;
    const updated = filters.filter((_, i) => i !== index);
    updateFilters(updated);
  };

  const handleResetDefaults = (): void => {
    updateFilters(DEFAULT_STATUS_FILTERS);
  };

  return (
    <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
      <div style={{ fontWeight: 600, marginBottom: 6, color: '#201f1e' }}>{label}</div>
      <p style={{ margin: '0 0 10px 0', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
        Configure tabs shown in the dashboard filter bar. Separate multiple status values with commas (e.g. <code>Open, Draft, New</code>).
      </p>

      <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
        {filters.map((f, idx) => (
          <div
            key={f.id || idx}
            style={{
              background: '#f8f9fa',
              border: '1px solid #e1dfdd',
              borderRadius: 6,
              padding: '10px 12px',
              position: 'relative'
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 6 }}>
              <span style={{ fontWeight: 600, fontSize: 12, color: '#005a9e' }}>
                Tab #{idx + 1}: {f.displayName}
              </span>
              {filters.length > 1 && (
                <button
                  type="button"
                  title="Remove Tab"
                  onClick={() => handleDeleteTab(idx)}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#a80000',
                    cursor: 'pointer',
                    fontSize: 12,
                    padding: '2px 6px'
                  }}
                >
                  ✕ Remove
                </button>
              )}
            </div>

            <div style={{ marginBottom: 6 }}>
              <label style={{ display: 'block', fontSize: 11, fontWeight: 500, color: '#605e5c', marginBottom: 2 }}>
                Display Name (Tab Label):
              </label>
              <input
                type="text"
                value={f.displayName}
                onChange={(e) => handleNameChange(idx, e.target.value)}
                style={{
                  width: '100%',
                  padding: '5px 8px',
                  borderRadius: 4,
                  border: '1px solid #8a8886',
                  fontSize: 12,
                  boxSizing: 'border-box'
                }}
              />
            </div>

            <div>
              <label style={{ display: 'block', fontSize: 11, fontWeight: 500, color: '#605e5c', marginBottom: 2 }}>
                Mapped Status Values (comma separated):
              </label>
              <input
                type="text"
                value={f.statusValues.join(', ')}
                onChange={(e) => handleValuesChange(idx, e.target.value)}
                placeholder="e.g. Open, Draft, New"
                style={{
                  width: '100%',
                  padding: '5px 8px',
                  borderRadius: 4,
                  border: '1px solid #8a8886',
                  fontSize: 12,
                  boxSizing: 'border-box'
                }}
              />
            </div>
          </div>
        ))}
      </div>

      <div style={{ display: 'flex', gap: 8, marginTop: 12 }}>
        <button
          type="button"
          onClick={handleAddTab}
          style={{
            flex: 1,
            background: '#0078d4',
            color: '#fff',
            border: 'none',
            borderRadius: 4,
            padding: '6px 12px',
            fontSize: 12,
            fontWeight: 600,
            cursor: 'pointer'
          }}
        >
          + Add Filter Tab
        </button>
        <button
          type="button"
          onClick={handleResetDefaults}
          style={{
            background: '#f3f2f1',
            color: '#323130',
            border: '1px solid #8a8886',
            borderRadius: 4,
            padding: '6px 10px',
            fontSize: 12,
            cursor: 'pointer'
          }}
        >
          Reset Defaults
        </button>
      </div>
    </div>
  );
};

export default StatusFilterPropertyPaneControl;
