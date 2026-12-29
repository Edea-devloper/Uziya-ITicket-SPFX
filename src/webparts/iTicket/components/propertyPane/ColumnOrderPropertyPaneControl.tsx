import * as React from 'react';
import { IColumnDisplayConfig, DEFAULT_COLUMNS_CONFIG, ISpFieldOption } from '../../interfaces/IConfigModels';

export interface IColumnOrderPropertyPaneControlProps {
  label?: string;
  valueJson?: string;
  availableFields?: ISpFieldOption[];
  onChanged: (newValueJson: string) => void;
}

/** Administrator editor for dashboard column order, labels, and visibility. */
export const ColumnOrderPropertyPaneControl: React.FC<IColumnOrderPropertyPaneControlProps> = ({
  label = 'Table Columns & Display Order',
  valueJson,
  availableFields = [],
  onChanged
}: IColumnOrderPropertyPaneControlProps): React.ReactElement => {
  const [columns, setColumns] = React.useState<IColumnDisplayConfig[]>(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.sort((a, b) => a.order - b.order);
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_COLUMNS_CONFIG;
  });

  React.useEffect(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          setColumns(parsed.sort((a, b) => a.order - b.order));
        }
      }
    } catch {
      // ignore
    }
  }, [valueJson]);

  const updateColumns = (updated: IColumnDisplayConfig[]): void => {
    // Re-index order numbers 1..N
    const reindexed = updated.map((col, idx) => ({ ...col, order: idx + 1 }));
    setColumns(reindexed);
    onChanged(JSON.stringify(reindexed));
  };

  const handleToggleVisible = (index: number): void => {
    const updated = [...columns];
    updated[index] = { ...updated[index], visible: !updated[index].visible };
    updateColumns(updated);
  };

  const handleNameChange = (index: number, newName: string): void => {
    const updated = [...columns];
    updated[index] = { ...updated[index], displayName: newName };
    updateColumns(updated);
  };

  const handleMoveUp = (index: number): void => {
    if (index <= 0) return;
    const updated = [...columns];
    const temp = updated[index - 1];
    updated[index - 1] = updated[index];
    updated[index] = temp;
    updateColumns(updated);
  };

  const handleMoveDown = (index: number): void => {
    if (index >= columns.length - 1) return;
    const updated = [...columns];
    const temp = updated[index + 1];
    updated[index + 1] = updated[index];
    updated[index] = temp;
    updateColumns(updated);
  };

  const handleResetDefaults = (): void => {
    updateColumns(DEFAULT_COLUMNS_CONFIG);
  };

  const handleAddField = (fieldKey: string, fieldTitle: string): void => {
    if (!fieldKey || columns.some(c => c.internalName.toLowerCase() === fieldKey.toLowerCase())) {
      return;
    }
    const newCol: IColumnDisplayConfig = {
      internalName: fieldKey,
      displayName: fieldTitle || fieldKey,
      order: columns.length + 1,
      visible: true,
      sortable: true
    };
    updateColumns([...columns, newCol]);
  };

  const handleRemoveField = (index: number): void => {
    updateColumns(columns.filter((_, idx) => idx !== index));
  };

  return (
    <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
      <div style={{ fontWeight: 600, marginBottom: 6, color: '#201f1e' }}>{label}</div>
      <p style={{ margin: '0 0 10px 0', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
        Select which columns appear in the table and arrange their sequence using the Up / Down arrows.
      </p>

      <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
        {columns.map((col, idx) => (
          <div
            key={col.internalName || idx}
            style={{
              background: col.visible ? '#ffffff' : '#f3f2f1',
              border: '1px solid #d2d0ce',
              borderRadius: 4,
              padding: '6px 8px',
              display: 'flex',
              alignItems: 'center',
              gap: 8,
              opacity: col.visible ? 1 : 0.65
            }}
          >
            <input
              type="checkbox"
              id={`chk_col_${idx}`}
              checked={col.visible}
              onChange={() => handleToggleVisible(idx)}
              style={{ cursor: 'pointer' }}
              title="Show / Hide column"
            />

            <span style={{ fontSize: 11, fontWeight: 700, color: '#8a8886', minWidth: 16 }}>
              {idx + 1}.
            </span>

            <div style={{ flex: 1 }}>
              <input
                type="text"
                value={col.displayName}
                onChange={(e) => handleNameChange(idx, e.target.value)}
                placeholder="Column header title"
                style={{
                  width: '100%',
                  padding: '3px 6px',
                  borderRadius: 3,
                  border: '1px solid #8a8886',
                  fontSize: 12,
                  boxSizing: 'border-box'
                }}
              />
              <div style={{ fontSize: 10, color: '#a19f9d', marginTop: 2 }}>
                Field: <code>{col.internalName}</code>
              </div>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
              <button
                type="button"
                disabled={idx === 0}
                onClick={() => handleMoveUp(idx)}
                title="Move Up"
                style={{
                  background: idx === 0 ? '#f3f2f1' : '#edebe9',
                  border: '1px solid #c8c6c4',
                  borderRadius: 2,
                  padding: '2px 5px',
                  fontSize: 10,
                  cursor: idx === 0 ? 'default' : 'pointer',
                  lineHeight: 1
                }}
              >
                ▲
              </button>
              <button
                type="button"
                disabled={idx === columns.length - 1}
                onClick={() => handleMoveDown(idx)}
                title="Move Down"
                style={{
                  background: idx === columns.length - 1 ? '#f3f2f1' : '#edebe9',
                  border: '1px solid #c8c6c4',
                  borderRadius: 2,
                  padding: '2px 5px',
                  fontSize: 10,
                  cursor: idx === columns.length - 1 ? 'default' : 'pointer',
                  lineHeight: 1
                }}
              >
                ▼
              </button>
              <button
                type="button"
                onClick={() => handleRemoveField(idx)}
                title="Remove column"
                aria-label={`Remove ${col.displayName} column`}
                style={{
                  background: '#fde7e9',
                  color: '#a4262c',
                  border: '1px solid #f1aeb5',
                  borderRadius: 2,
                  padding: '2px 5px',
                  fontSize: 10,
                  cursor: 'pointer',
                  lineHeight: 1
                }}
              >
                Remove
              </button>
            </div>
          </div>
        ))}
      </div>

      {availableFields.length > 0 && (
        <div style={{ marginTop: 10 }}>
          <label style={{ display: 'block', fontSize: 11, fontWeight: 500, color: '#605e5c', marginBottom: 2 }}>
            Add Additional Field from List:
          </label>
          <select
            defaultValue=""
            onChange={(e) => {
              if (e.target.value) {
                const opt = availableFields.find(f => f.key === e.target.value);
                handleAddField(e.target.value, opt?.text?.split(' (')[0] || e.target.value);
                e.target.value = '';
              }
            }}
            style={{
              width: '100%',
              padding: '5px 8px',
              borderRadius: 4,
              border: '1px solid #8a8886',
              fontSize: 12,
              boxSizing: 'border-box'
            }}
          >
            <option value="">-- Select field to add --</option>
            {availableFields
              .filter(f => !columns.some(c => c.internalName.toLowerCase() === f.key.toLowerCase()))
              .map(f => (
                <option key={f.key} value={f.key}>
                  {f.text}
                </option>
              ))}
          </select>
        </div>
      )}

      <div style={{ marginTop: 10, textAlign: 'right' }}>
        <button
          type="button"
          onClick={handleResetDefaults}
          style={{
            background: '#f3f2f1',
            color: '#323130',
            border: '1px solid #8a8886',
            borderRadius: 4,
            padding: '4px 10px',
            fontSize: 11,
            cursor: 'pointer'
          }}
        >
          Reset Columns to Default
        </button>
      </div>
    </div>
  );
};

export default ColumnOrderPropertyPaneControl;
