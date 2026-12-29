import * as React from 'react';
import { IFormFieldMapping, ISpFieldOption } from '../../interfaces/IConfigModels';

export interface IFormFieldMappingPropertyPaneControlProps {
  label?: string;
  description?: string;
  valueJson?: string;
  availableFields?: ISpFieldOption[];
  formFieldDefs: { key: string; defaultLabel: string; defaultInternalName: string }[];
  defaultMappings: IFormFieldMapping[];
  onChanged: (newValueJson: string) => void;
  hideRequiredToggle?: boolean;
}

function buildInitialMappings(
  valueJson: string | undefined,
  formFieldDefs: { key: string; defaultLabel: string; defaultInternalName: string }[]
): IFormFieldMapping[] {
  let parsed: IFormFieldMapping[] = [];
  try {
    if (valueJson) {
      const raw = JSON.parse(valueJson);
      if (Array.isArray(raw)) {
        parsed = raw;
      }
    }
  } catch {
    // ignore
  }

  // Always render one row per known form field, in the form's fixed display order.
  return formFieldDefs.map((def) => {
    const existing = parsed.find((m) => m.formFieldKey === def.key);
    return (
      existing || {
        formFieldKey: def.key,
        listColumnInternalName: def.defaultInternalName,
        label: def.defaultLabel,
        required: def.key === 'title' || def.key === 'rejectReason',
        showWeeks: def.key === 'startDate' || def.key === 'dueDate' ? true : undefined
      }
    );
  });
}

/** Administrator editor that maps logical form fields to SharePoint internal names. */
export const FormFieldMappingPropertyPaneControl: React.FC<IFormFieldMappingPropertyPaneControlProps> = ({
  label = 'Form Field Mapping',
  description = 'Map each form field to the matching column in your SharePoint list.',
  valueJson,
  availableFields = [],
  formFieldDefs,
  defaultMappings,
  onChanged,
  hideRequiredToggle = false
}: IFormFieldMappingPropertyPaneControlProps): React.ReactElement => {
  const [mappings, setMappings] = React.useState<IFormFieldMapping[]>(() => buildInitialMappings(valueJson, formFieldDefs));

  React.useEffect(() => {
    setMappings(buildInitialMappings(valueJson, formFieldDefs));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [valueJson, formFieldDefs]);

  const updateRow = (index: number, patch: Partial<IFormFieldMapping>): void => {
    const updated: IFormFieldMapping[] = mappings.map((m, i) => (i === index ? { ...m, ...patch } : m));
    setMappings(updated);
    onChanged(JSON.stringify(updated));
  };

  const handleResetDefaults = (): void => {
    setMappings(defaultMappings);
    onChanged(JSON.stringify(defaultMappings));
  };

  return (
    <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
      <div style={{ fontWeight: 600, marginBottom: 6, color: '#201f1e' }}>{label}</div>
      <p style={{ margin: '0 0 10px 0', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
        {description}
      </p>

      <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
        {mappings.map((m, idx) => {
          const def = formFieldDefs.find((d) => d.key === m.formFieldKey);
          return (
            <div key={m.formFieldKey} style={{ border: '1px solid #d2d0ce', borderRadius: 6, padding: '10px 12px', background: '#faf9f8' }}>
              <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 8, color: '#323130' }}>
                {def?.defaultLabel || m.formFieldKey}
              </div>

              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                <div>
                  <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', textTransform: 'uppercase', marginBottom: 4 }}>List Column</div>
                  <select
                    value={m.listColumnInternalName}
                    title={m.listColumnInternalName}
                    onChange={(e) => updateRow(idx, { listColumnInternalName: e.target.value })}
                    style={{
                      width: '100%',
                      padding: '4px 6px',
                      borderRadius: 4,
                      border: '1px solid #8a8886',
                      fontSize: 12,
                      boxSizing: 'border-box'
                    }}
                  >
                    {!availableFields.some((f) => f.key === m.listColumnInternalName) && (
                      <option value={m.listColumnInternalName}>{m.listColumnInternalName}</option>
                    )}
                    {availableFields.map((f) => (
                      <option key={f.key} value={f.key} title={f.text}>
                        {f.text}
                      </option>
                    ))}
                  </select>
                </div>

                <div style={{ display: 'flex', gap: 16 }}>
                  {!hideRequiredToggle && (
                    <div style={{ flex: 1 }}>
                      <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', textTransform: 'uppercase', marginBottom: 4 }}>Required</div>
                      <select
                        value={m.required ? 'yes' : 'no'}
                        title={m.required ? 'Yes' : 'No'}
                        onChange={(e) => updateRow(idx, { required: e.target.value === 'yes' })}
                        style={{
                          width: '100%',
                          padding: '4px 6px',
                          borderRadius: 4,
                          border: '1px solid #8a8886',
                          fontSize: 12,
                          boxSizing: 'border-box'
                        }}
                      >
                        <option value="no">No</option>
                        <option value="yes">Yes</option>
                      </select>
                    </div>
                  )}

                  {(m.formFieldKey === 'startDate' || m.formFieldKey === 'dueDate') && (
                    <div style={{ flex: 1 }}>
                      <div style={{ fontSize: 11, fontWeight: 600, color: '#605e5c', textTransform: 'uppercase', marginBottom: 4 }}>Show Weeks</div>
                      <label style={{ display: 'flex', alignItems: 'center', fontSize: 12, color: '#323130', height: 26, cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={m.showWeeks !== false}
                          onChange={(e) => updateRow(idx, { showWeeks: e.target.checked })}
                          style={{ margin: '0 6px 0 0', cursor: 'pointer' }}
                        />
                        Yes
                      </label>
                    </div>
                  )}
                </div>
              </div>
            </div>
          );
        })}
      </div>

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
          Reset Mapping to Default
        </button>
      </div>
    </div>
  );
};

export default FormFieldMappingPropertyPaneControl;
