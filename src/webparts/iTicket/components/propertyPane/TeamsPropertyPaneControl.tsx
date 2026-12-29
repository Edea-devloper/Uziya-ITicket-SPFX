import * as React from 'react';
import { DEFAULT_TEAMS } from '../../constants/ClassificationConstants';
import { SharePointService } from '../../services/SharePoint/SharePointService';

export interface ITeamsPropertyPaneControlProps {
  label?: string;
  valueJson?: string;
  spService?: SharePointService;
  onChanged: (newValueJson: string) => void;
}

/** Administrator editor for available routing teams. */
export const TeamsPropertyPaneControl: React.FC<ITeamsPropertyPaneControlProps> = ({
  label = 'Teams (SharePoint Groups)',
  valueJson,
  spService,
  onChanged
}: ITeamsPropertyPaneControlProps): React.ReactElement => {
  const [teams, setTeams] = React.useState<string[]>(() => {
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
    return DEFAULT_TEAMS;
  });

  const [newTeamName, setNewTeamName] = React.useState<string>('');
  const [siteGroups, setSiteGroups] = React.useState<Array<{ id: number; title: string }>>([]);

  React.useEffect(() => {
    try {
      if (valueJson) {
        const parsed = JSON.parse(valueJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          setTeams(parsed);
        }
      }
    } catch {
      // ignore
    }
  }, [valueJson]);

  React.useEffect(() => {
    if (spService) {
      spService.getSiteGroups().then((groups: Array<{ id: number; title: string }>) => {
        setSiteGroups(groups);
      }).catch(() => {
        // ignore
      });
    }
  }, [spService]);

  const updateTeams = (updated: string[]): void => {
    setTeams(updated);
    onChanged(JSON.stringify(updated));
  };

  const handleAddTeam = (): void => {
    const trimmed = newTeamName.trim();
    if (!trimmed || teams.indexOf(trimmed) !== -1) return;
    updateTeams([...teams, trimmed]);
    setNewTeamName('');
  };

  const handleRemoveTeam = (index: number): void => {
    if (teams.length <= 1) return;
    const updated = teams.filter((_, i) => i !== index);
    updateTeams(updated);
  };

  const handleResetDefaults = (): void => {
    updateTeams(DEFAULT_TEAMS);
  };

  return (
    <div style={{ fontFamily: 'Segoe UI, sans-serif', fontSize: 13, color: '#323130', marginTop: 8 }}>
      <div style={{ fontWeight: 600, marginBottom: 6, color: '#201f1e' }}>{label}</div>
      <p style={{ margin: '0 0 10px 0', fontSize: 11.5, color: '#605e5c', lineHeight: '1.4' }}>
        Each team represents a <strong>SharePoint Group</strong>. When a ticket is assigned to a team, users from that SharePoint Group are dynamically loaded as available assignees.
      </p>

      <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginBottom: 12 }}>
        {teams.map((t, idx) => (
          <div
            key={idx}
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              background: '#f8f9fa',
              border: '1px solid #e1dfdd',
              borderRadius: 6,
              padding: '6px 10px'
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <i className="fa-solid fa-users" style={{ color: '#2f6bff', fontSize: 12 }} />
              <span style={{ fontWeight: 600, fontSize: 12.5 }}>{t}</span>
            </div>
            <button
              type="button"
              onClick={() => handleRemoveTeam(idx)}
              style={{
                border: 'none',
                background: 'transparent',
                color: '#a80000',
                cursor: 'pointer',
                fontSize: 12,
                padding: '2px 6px'
              }}
              title="Remove team"
            >
              <i className="fa-solid fa-trash-can" />
            </button>
          </div>
        ))}
      </div>

      {/* Add team section */}
      <div style={{ background: '#f3f2f1', padding: 8, borderRadius: 6, marginBottom: 10 }}>
        <div style={{ fontSize: 11.5, fontWeight: 600, marginBottom: 6, color: '#323130' }}>Add Team / SharePoint Group:</div>
        
        {siteGroups.length > 0 && (
          <div style={{ marginBottom: 6 }}>
            <select
              style={{
                width: '100%',
                padding: '5px 8px',
                borderRadius: 4,
                border: '1px solid #8a8886',
                fontSize: 12,
                background: '#fff'
              }}
              onChange={(e) => {
                if (e.target.value) {
                  setNewTeamName(e.target.value);
                }
              }}
              value=""
            >
              <option value="">— Pick from SharePoint Site Groups —</option>
              {siteGroups.map((g) => (
                <option key={g.id} value={g.title}>
                  {g.title}
                </option>
              ))}
            </select>
          </div>
        )}

        <div style={{ display: 'flex', gap: 6 }}>
          <input
            type="text"
            placeholder="Team / Group Name"
            value={newTeamName}
            onChange={(e) => setNewTeamName(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') handleAddTeam();
            }}
            style={{
              flex: 1,
              padding: '5px 8px',
              borderRadius: 4,
              border: '1px solid #8a8886',
              fontSize: 12,
              background: '#fff'
            }}
          />
          <button
            type="button"
            onClick={handleAddTeam}
            disabled={!newTeamName.trim()}
            style={{
              padding: '5px 12px',
              background: newTeamName.trim() ? '#0078d4' : '#c8c6c4',
              color: '#fff',
              border: 'none',
              borderRadius: 4,
              cursor: newTeamName.trim() ? 'pointer' : 'default',
              fontSize: 12,
              fontWeight: 600
            }}
          >
            Add
          </button>
        </div>
      </div>

      <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
        <button
          type="button"
          onClick={handleResetDefaults}
          style={{
            border: 'none',
            background: 'transparent',
            color: '#0078d4',
            cursor: 'pointer',
            fontSize: 11.5,
            textDecoration: 'underline'
          }}
        >
          Reset to Default Teams
        </button>
      </div>
    </div>
  );
};

export default TeamsPropertyPaneControl;
