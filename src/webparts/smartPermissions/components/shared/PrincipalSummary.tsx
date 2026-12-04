import * as React from 'react';
import { Badge, Button, Text, makeStyles, tokens } from '@fluentui/react-components';
import { Person24Regular, People24Regular, PersonWarning16Regular } from '@fluentui/react-icons';
import * as strings from 'SmartPermissionsWebPartStrings';
import { PermissionEntry, UserPermissionInfo } from '../../models/models';
import { formatString, formatNumber } from '../../utils/localeUtils';
import { applyPermFilters } from './permFilters';
import { isExternalUser, externalUserEmail } from './externalUsers';
import { broadClaimLabel } from './broadClaims';
import { roleBadgeColor } from './roleBadge';

const useStyles = makeStyles({
  table: {
    width: '100%',
    borderCollapse: 'collapse',
    fontSize: tokens.fontSizeBase200,
  },
  th: {
    textAlign: 'left',
    padding: '6px 8px',
    borderBottom: `2px solid ${tokens.colorNeutralStroke1}`,
    fontWeight: tokens.fontWeightSemibold,
    whiteSpace: 'nowrap',
  },
  td: {
    padding: '6px 8px',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    verticalAlign: 'top',
  },
});

const PAGE_SIZE = 200;

interface PrincipalRow {
  key: string;
  user: UserPermissionInfo;
  objects: Set<string>;
  roles: string[];
  roleTypeKinds: Record<string, number>;
}

export interface PrincipalSummaryProps {
  /** The entries to summarize — normally the report's already-filtered rows. */
  entries: PermissionEntry[];
  excludeLimitedAccess: boolean;
  filterExternalOnly: boolean;
  excludeSharingLinks: boolean;
  /** Called with the principal's display name when a row is chosen, to show that principal's objects. */
  onSelect: (displayName: string) => void;
}

// The report pivoted by who instead of by what: one row per user or group, with how many
// objects it can reach. Counts include inherited objects (an inheriting object lists its
// source's assignments), so "this guest can reach 37 objects" means 37 rows of the report.
export const PrincipalSummary: React.FC<PrincipalSummaryProps> = ({
  entries,
  excludeLimitedAccess,
  filterExternalOnly,
  excludeSharingLinks,
  onSelect,
}) => {
  const styles = useStyles();
  const [visible, setVisible] = React.useState(PAGE_SIZE);

  const rows = React.useMemo(() => {
    const byKey = new Map<string, PrincipalRow>();
    for (const e of entries) {
      const entryId = `${e.objectType}|${e.siteUrl}|${e.serverRelativeUrl}`;
      for (const u of applyPermFilters(e.uniquePermissions, excludeLimitedAccess, filterExternalOnly, excludeSharingLinks)) {
        const key = (u.loginName || u.displayName).toLowerCase();
        if (!key) continue;
        let row = byKey.get(key);
        if (!row) {
          row = { key, user: u, objects: new Set<string>(), roles: [], roleTypeKinds: {} };
          byKey.set(key, row);
        }
        row.objects.add(entryId);
        for (const r of u.roles) {
          if (row.roles.indexOf(r) === -1) row.roles.push(r);
        }
        if (u.roleTypeKinds) Object.assign(row.roleTypeKinds, u.roleTypeKinds);
      }
    }
    return Array.from(byKey.values()).sort(
      (a, b) => b.objects.size - a.objects.size || a.user.displayName.localeCompare(b.user.displayName),
    );
  }, [entries, excludeLimitedAccess, filterExternalOnly, excludeSharingLinks]);

  // A new filter produces a different list; start from the top of it again.
  React.useEffect(() => { setVisible(PAGE_SIZE); }, [rows]);

  if (rows.length === 0) return null;

  return (
    <>
      <div style={{ overflowX: 'auto' }}>
        <table className={styles.table} aria-label={strings.ViewByPrincipal}>
          <thead>
            <tr>
              <th className={styles.th}>{strings.UserGroupColumnHeader}</th>
              <th className={styles.th}>{strings.TypeColumnHeader}</th>
              <th className={styles.th}>{strings.ObjectsColumnHeader}</th>
              <th className={styles.th}>{strings.PermissionLevelColumnHeader}</th>
            </tr>
          </thead>
          <tbody>
            {rows.slice(0, visible).map((row) => {
              const u = row.user;
              const name = u.displayName || u.loginName;
              const broad = broadClaimLabel(u);
              const external = isExternalUser(u);
              const email = external ? externalUserEmail(u.loginName) : '';
              return (
                <tr key={row.key}>
                  <td className={styles.td}>
                    <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                      {external ? (
                        <PersonWarning16Regular aria-hidden="true" style={{ flexShrink: 0, color: tokens.colorPaletteRedForeground1 }} />
                      ) : u.principalType === 'User' ? (
                        <Person24Regular aria-hidden="true" style={{ fontSize: '14px', flexShrink: 0 }} />
                      ) : (
                        <People24Regular aria-hidden="true" style={{ fontSize: '14px', flexShrink: 0 }} />
                      )}
                      <Button
                        appearance="transparent"
                        size="small"
                        style={{ minWidth: 'unset', padding: '0 4px', fontWeight: tokens.fontWeightRegular }}
                        title={formatString(strings.ShowObjectsForLabel, name)}
                        aria-label={formatString(strings.ShowObjectsForLabel, name)}
                        onClick={() => onSelect(u.displayName || u.loginName)}
                      >
                        {broad ? `${broad} ${strings.TenantWideAccessSuffix}` : name}
                      </Button>
                    </span>
                    {email && email !== name && (
                      <div style={{ fontSize: tokens.fontSizeBase100, color: tokens.colorNeutralForeground3, paddingInlineStart: '22px' }}>
                        {email}
                      </div>
                    )}
                  </td>
                  <td className={styles.td}>
                    <Text style={{ fontSize: tokens.fontSizeBase200 }}>
                      {u.principalType === 'SecurityGroup'
                        ? strings.SecurityGroupType
                        : u.principalType === 'SharePointGroup'
                        ? strings.SpGroupType
                        : strings.UserType}
                    </Text>
                  </td>
                  <td className={styles.td}>{formatNumber(row.objects.size)}</td>
                  <td className={styles.td}>
                    {row.roles.map((r) => (
                      <Badge
                        key={r}
                        appearance="filled"
                        color={roleBadgeColor([r], row.roleTypeKinds)}
                        size="small"
                        style={{ marginRight: '4px', marginBottom: '2px' }}
                      >
                        {r}
                      </Badge>
                    ))}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {visible < rows.length && (
        <div style={{ textAlign: 'center' }}>
          <Button appearance="secondary" onClick={() => setVisible((c) => c + PAGE_SIZE)}>
            {formatString(strings.LoadMoreRemainingButton, formatNumber(rows.length - visible))}
          </Button>
        </div>
      )}
    </>
  );
};
