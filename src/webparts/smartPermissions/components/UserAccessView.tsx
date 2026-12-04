import * as React from 'react';
import {
  Button,
  Field,
  Badge,
  Text,
  Title3,
  Body1,
  Spinner,
  MessageBar,
  MessageBarBody,
  MessageBarActions,
  ProgressBar,
  Combobox,
  Option,
  OptionGroup,
  makeStyles,
  tokens,
} from '@fluentui/react-components';
import { ArrowLeft24Regular, ArrowDownload24Regular, History24Regular, Delete24Regular } from '@fluentui/react-icons';

import * as strings from 'SmartPermissionsWebPartStrings';
import { formatString, formatDateTime, formatNumber } from '../utils/localeUtils';
import { SharePointService, isAbortError } from '../services/SharePointService';
import { ExcelExportService } from '../services/ExcelExportService';
import { SortableHeader } from './shared/SortableHeader';
import { useConfirmDialog } from './shared/ConfirmDialog';
import { objectTypeLabel } from './shared/objectTypeLabel';
import { ReportHistoryService } from '../services/ReportHistoryService';
import { SiteUserInfo, PermissionEntry, ObjectType, StoredUserAccessReport } from '../models/models';
import { requestNotificationPermission, showNotification } from '../utils/notifications';
import { roleBadgeColor } from './shared/roleBadge';
import { SiteOwnersLinks } from './shared/SiteOwnersLinks';
import { isSharingLinkPrincipal } from './shared/sharingLinks';

// ── Styles ────────────────────────────────────────────────────────────────────

const useStyles = makeStyles({
  root: {
    padding: tokens.spacingVerticalL,
    maxWidth: '1100px',
    margin: '0 auto',
    minHeight: '500px',
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    marginBottom: tokens.spacingVerticalL,
  },
  scanArea: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalS,
    padding: tokens.spacingVerticalM,
    background: tokens.colorNeutralBackground3,
    borderRadius: tokens.borderRadiusMedium,
    marginBottom: tokens.spacingVerticalM,
  },
  scanRow: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalM,
    flexWrap: 'wrap',
  },
  accessTable: {
    width: '100%',
    borderCollapse: 'collapse',
    fontSize: tokens.fontSizeBase200,
  },
  accessTh: {
    textAlign: 'left',
    padding: '6px 8px',
    borderBottom: `2px solid ${tokens.colorNeutralStroke1}`,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground2,
    position: 'sticky',
    top: 0,
    background: tokens.colorNeutralBackground1,
    zIndex: 1,
  },
  accessTd: {
    padding: '5px 8px',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    verticalAlign: 'top',
  },
  historyTable: {
    width: '100%',
    borderCollapse: 'collapse' as const,
    fontSize: tokens.fontSizeBase200,
  },
  historyTh: {
    textAlign: 'left' as const,
    padding: '8px',
    borderBottom: `2px solid ${tokens.colorNeutralStroke1}`,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground2,
    whiteSpace: 'nowrap' as const,
    position: 'sticky' as const,
    top: 0,
    background: tokens.colorNeutralBackground1,
    zIndex: 1,
  },
  historyTd: {
    padding: '8px',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    verticalAlign: 'middle' as const,
  },
});

// ── System account filter ─────────────────────────────────────────────────────

function isSystemAccount(u: SiteUserInfo): boolean {
  const ln = u.loginName.toLowerCase();
  return (
    ln.startsWith('sharepoint\\') ||
    ln.startsWith('nt authority\\') ||
    ln.startsWith('c:0(.s|') ||
    ln.startsWith('c:0!.s|') ||
    ln.indexOf('spsearch') !== -1 ||
    ln.indexOf('spapp') !== -1 ||
    u.displayName === 'System Account'
  );
}

function formatElapsed(seconds: number): string {
  const m = Math.floor(seconds / 60);
  const sec = seconds % 60;
  const s = sec < 10 ? `0${sec}` : String(sec);
  return `${m}:${s}`;
}

// ── Component ─────────────────────────────────────────────────────────────────

const MAX_USER_OPTIONS = 100;

export interface UserAccessViewProps {
  sp: SharePointService;
  excel: ExcelExportService;
  siteUrl: string;
  includeHidden: boolean;
  excludeLimitedAccess: boolean;
  excludeSharingLinks: boolean;
  prefillLogin?: string;
  onPrefillUsed?: () => void;
  onBack: () => void;
  /** Reports whether a scan is running so the host can confirm before navigating away. */
  onBusyChange?: (busy: boolean) => void;
}

export const UserAccessView: React.FC<UserAccessViewProps> = ({ sp, excel, siteUrl, includeHidden, excludeLimitedAccess, excludeSharingLinks, prefillLogin, onPrefillUsed, onBack, onBusyChange }) => {
  const styles = useStyles();
  const { confirm, dialog: confirmDialog } = useConfirmDialog();

  // ── Connection ──
  const [isConnecting, setIsConnecting] = React.useState(false);
  const [connectStatus, setConnectStatus] = React.useState('');
  const [connectError, setConnectError] = React.useState('');
  const [isConnected, setIsConnected] = React.useState(false);
  const [siteUsers, setSiteUsers] = React.useState<SiteUserInfo[]>([]);

  // ── User access ──
  const [selectedUser, setSelectedUser] = React.useState('');
  // Display name of the selected user. Users found through the tenant-wide search aren't in
  // siteUsers, so looking the name up there later would fall back to the raw claims login.
  const [selectedUserName, setSelectedUserName] = React.useState('');
  const [userFilter, setUserFilter] = React.useState('');
  // Tenant-wide people-picker suggestions for users not in the site's list
  const [tenantSuggestions, setTenantSuggestions] = React.useState<SiteUserInfo[]>([]);
  const [userAccessBusy, setUserAccessBusy] = React.useState(false);
  const [userAccessStatus, setUserAccessStatus] = React.useState('');
  const [userAccessItems, setUserAccessItems] = React.useState<PermissionEntry[]>([]);
  const [isFullSiteAccess, setIsFullSiteAccess] = React.useState(false);
  const [userAccessError, setUserAccessError] = React.useState('');
  const [roleAssignmentsDenied, setRoleAssignmentsDenied] = React.useState(false);
  const [userAccessIncomplete, setUserAccessIncomplete] = React.useState(false);
  const [siteOwners, setSiteOwners] = React.useState<{ title: string; email: string }[]>([]);

  // ── Pagination ──
  const PAGE_SIZE = 200;
  const [visibleCount, setVisibleCount] = React.useState(PAGE_SIZE);

  // Reset pagination when results change
  React.useEffect(() => { setVisibleCount(PAGE_SIZE); }, [userAccessItems]);

  React.useEffect(() => {
    if (!roleAssignmentsDenied || !siteUrl) return;
    sp.getSiteOwners(siteUrl.trim()).then(setSiteOwners).catch(() => {});
  }, [roleAssignmentsDenied, siteUrl]);

  // ── Sort ──
  const [sortCol, setSortCol] = React.useState<'type' | 'name' | 'path' | 'permission' | 'via'>('type');
  const [sortAsc, setSortAsc] = React.useState(true);

  const displayAccessItems = React.useMemo(() => {
    let result = userAccessItems;
    if (excludeLimitedAccess) result = result.filter((e) => e.uniquePermissions.some((p) => p.roles.length > 0));
    if (excludeSharingLinks) result = result.filter((e) => e.uniquePermissions.some((p) => !isSharingLinkPrincipal(p)));
    return result;
  }, [userAccessItems, excludeLimitedAccess, excludeSharingLinks]);

  // Derived from the filtered list (displayAccessItems), not the raw scan
  // results — otherwise the "site-level access" banner below could reference
  // a site row that excludeLimitedAccess has actually filtered out of view.
  const hasSiteEntry = displayAccessItems.some((i) => i.objectType === ObjectType.Site);

  const TYPE_ORDER: Record<string, number> = {
    [ObjectType.Site]: 0,
    [ObjectType.Library]: 1,
    [ObjectType.List]: 2,
    [ObjectType.Folder]: 3,
    [ObjectType.File]: 4,
  };

  // Sites with tens of thousands of users would otherwise mount one DOM option each
  // every time the filter changes; show the first batch and ask the user to narrow it.
  const matchingUsers = React.useMemo(() => {
    const q = userFilter.toLowerCase();
    if (!q) return siteUsers;
    return siteUsers.filter(
      (u) =>
        u.displayName.toLowerCase().includes(q) ||
        u.loginName.toLowerCase().includes(q) ||
        (u.email != null && u.email.toLowerCase().includes(q)),
    );
  }, [siteUsers, userFilter]);
  const visibleUsers = React.useMemo(() => matchingUsers.slice(0, MAX_USER_OPTIONS), [matchingUsers]);

  const sortedAccessItems = React.useMemo(() => {
    return [...displayAccessItems].sort((a, b) => {
      let diff = 0;
      if (sortCol === 'type') {
        diff = (TYPE_ORDER[a.objectType] ?? 5) - (TYPE_ORDER[b.objectType] ?? 5);
      } else if (sortCol === 'name') {
        const va = a.name, vb = b.name;
        diff = va < vb ? -1 : va > vb ? 1 : 0;
      } else if (sortCol === 'path') {
        const va = a.serverRelativeUrl, vb = b.serverRelativeUrl;
        diff = va < vb ? -1 : va > vb ? 1 : 0;
      } else if (sortCol === 'via') {
        const va = (a.uniquePermissions[0]?.accessVia ?? []).join(', ');
        const vb = (b.uniquePermissions[0]?.accessVia ?? []).join(', ');
        diff = va.localeCompare(vb);
      } else {
        const va = (a.uniquePermissions[0]?.roles ?? []).join(',');
        const vb = (b.uniquePermissions[0]?.roles ?? []).join(',');
        diff = va < vb ? -1 : va > vb ? 1 : 0;
      }
      if (diff !== 0) return sortAsc ? diff : -diff;
      // Secondary sort: Site → Library → List → Folder → File, then by path
      const typeDiff = (TYPE_ORDER[a.objectType] ?? 5) - (TYPE_ORDER[b.objectType] ?? 5);
      if (typeDiff !== 0) return typeDiff;
      return a.serverRelativeUrl.localeCompare(b.serverRelativeUrl);
    });
  }, [displayAccessItems, sortCol, sortAsc]);

  const handleSort = (col: typeof sortCol): void => {
    if (sortCol === col) { setSortAsc((v) => !v); } else { setSortCol(col); setSortAsc(true); }
  };

  const sortInd = (col: typeof sortCol): string =>
    sortCol !== col ? '' : sortAsc ? ' ▲' : ' ▼';

  // ── History ──
  const historyService = React.useRef(new ReportHistoryService(sp.currentUserKey));
  const [showHistory, setShowHistory] = React.useState(false);
  const [historyItems, setHistoryItems] = React.useState<StoredUserAccessReport[]>([]);
  const [exportingHistoryId, setExportingHistoryId] = React.useState<string | null>(null);
  const scanStartRef = React.useRef<number>(0);

  React.useEffect(() => {
    historyService.current.getAllUserAccess()
      .then(setHistoryItems)
      .catch(() => { /* IndexedDB unavailable */ });
  }, []);

  const handleHistoryExport = async (item: StoredUserAccessReport): Promise<void> => {
    setExportingHistoryId(item.id);
    setExportError('');
    try {
      await excel.exportUserAccess(item.entries, item.siteUrl, item.userDisplayName);
    } catch (err: any) {
      setExportError(formatString(strings.ExportErrorPrefix, err?.message ?? String(err)));
    } finally {
      setExportingHistoryId(null);
    }
  };

  const handleHistoryDelete = async (id: string): Promise<void> => {
    await historyService.current.deleteUserAccess(id).catch(() => { /* ignore */ });
    setHistoryItems((prev) => prev.filter((r) => r.id !== id));
  };

  // ── Export ──
  const [isExporting, setIsExporting] = React.useState(false);
  const [graphPermissionRequired, setGraphPermissionRequired] = React.useState(false);
  const [exportError, setExportError] = React.useState('');

  const handleExport = async (): Promise<void> => {
    const user = siteUsers.find((u) => u.loginName === selectedUser);
    const exportName = selectedUserName || user?.displayName || selectedUser;
    setIsExporting(true);
    setExportError('');
    try {
      await excel.exportUserAccess(sortedAccessItems, siteUrl.trim(), exportName);
    } catch (err: any) {
      setExportError(formatString(strings.ExportErrorPrefix, err?.message ?? String(err)));
    } finally {
      setIsExporting(false);
    }
  };

  // ── Scan timer ──
  const [scanElapsed, setScanElapsed] = React.useState(0);
  const timerRef = React.useRef<ReturnType<typeof setInterval> | null>(null);

  // Move focus into the History panel when it opens (see the same effect in the Report view).
  const historyPanelRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    if (showHistory) historyPanelRef.current?.focus();
  }, [showHistory]);

  const abortRef = React.useRef<AbortController | null>(null);
  const mountedRef = React.useRef(true);
  const prefillHandledRef = React.useRef(false);

  // Leaving the view must stop any in-flight scan instead of letting it run on unseen.
  React.useEffect(() => {
    mountedRef.current = true;
    return () => {
      mountedRef.current = false;
      abortRef.current?.abort();
    };
  }, []);

  React.useEffect(() => {
    onBusyChange?.(userAccessBusy);
    return () => onBusyChange?.(false);
  }, [userAccessBusy]);

  React.useEffect(() => {
    if (userAccessBusy) {
      setScanElapsed(0);
      timerRef.current = setInterval(() => setScanElapsed((s) => s + 1), 1000);
    }
    return () => {
      if (timerRef.current) {
        clearInterval(timerRef.current);
        timerRef.current = null;
      }
    };
  }, [userAccessBusy]);

  // ── Connect ──────────────────────────────────────────────────────────────

  const handleConnect = async (): Promise<void> => {
    abortRef.current?.abort();
    abortRef.current = new AbortController();
    // The aborted scan no longer owns the busy flag (see handleUserSelect's finally).
    setUserAccessBusy(false);

    setIsConnecting(true);
    setConnectError('');
    setConnectStatus(strings.LoadingUsersStatus);
    setIsConnected(false);
    setSiteUsers([]);
    setSelectedUser('');
    setUserAccessItems([]);
    setUserAccessStatus('');

    try {
      const rawUsers = await sp.getSiteUsers(siteUrl.trim(), abortRef.current.signal);
      const users = rawUsers.filter((u) => !isSystemAccount(u));
      setSiteUsers(users);
      setIsConnected(true);
      setConnectStatus(formatString(users.length === 1 ? strings.ConnectedUserSingular : strings.ConnectedUserPlural, users.length));

      // Auto-scan for prefill user (from Explorer cross-navigation). The
      // display name is passed explicitly because the siteUsers state update
      // hasn't committed yet when handleUserSelect runs.
      if (prefillLogin && !prefillHandledRef.current) {
        prefillHandledRef.current = true;
        onPrefillUsed?.();
        const match = users.find((u) => u.loginName === prefillLogin);
        setUserFilter(match?.displayName ?? prefillLogin);
        handleUserSelect(prefillLogin, match?.displayName).catch((e) =>
          console.error('[SmartPermissions] prefill handleUserSelect failed:', e),
        );
      }
    } catch (err: any) {
      setConnectError(formatString(strings.ConnectionFailedError, err?.message ?? String(err)));
      setConnectStatus('');
    } finally {
      setIsConnecting(false);
    }
  };

  // Auto-connect on mount
  React.useEffect(() => {
    handleConnect().catch((e) => console.error('[SmartPermissions] UserAccess handleConnect failed:', e));
  }, []);

  // Debounced tenant-wide people search: users who have access via an AAD
  // group but never visited the site are missing from siteusers — offer them
  // as "Not in this site" suggestions once the filter has 3+ characters.
  React.useEffect(() => {
    const q = userFilter.trim();
    // Nothing to suggest once the box just shows the user that was picked.
    if (q.length < 3 || !isConnected || userAccessBusy || q === selectedUserName) {
      setTenantSuggestions([]);
      return;
    }
    // A slower response for earlier text must not replace the suggestions for newer text.
    let ignore = false;
    const timer = setTimeout(() => {
      sp.searchTenantUsers(siteUrl.trim(), q)
        .then((results) => {
          if (ignore) return;
          const existing = new Set(siteUsers.map((u) => u.loginName.toLowerCase()));
          setTenantSuggestions(results.filter((r) => !existing.has(r.loginName.toLowerCase())));
        })
        .catch(() => { if (!ignore) setTenantSuggestions([]); });
    }, 300);
    return () => { ignore = true; clearTimeout(timer); };
  }, [userFilter, isConnected, userAccessBusy, siteUsers, selectedUserName]);

  // ── User selection ───────────────────────────────────────────────────────

  const handleUserSelect = async (login: string, knownDisplayName?: string): Promise<void> => {
    setSelectedUser(login);
    if (!login) return;

    requestNotificationPermission();
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;
    scanStartRef.current = Date.now();

    setUserAccessBusy(true);
    setIsFullSiteAccess(false);
    setUserAccessItems([]);
    setUserAccessError('');
    setGraphPermissionRequired(false);
    setRoleAssignmentsDenied(false);
    setUserAccessIncomplete(false);
    setSiteOwners([]);
    const displayName =
      knownDisplayName ?? siteUsers.find((u) => u.loginName === login)?.displayName ?? login;
    setSelectedUserName(displayName);
    setUserAccessStatus(formatString(strings.CheckingAccessForStatus, displayName));

    try {
      const { fullSiteAccess, items, graphPermissionRequired: graphPerm, roleAssignmentsDenied: raDenied, incomplete } = await sp.getUserAccess(
        siteUrl.trim(),
        login,
        (msg) => { if (mountedRef.current) setUserAccessStatus(msg); },
        controller.signal,
        includeHidden,
      );
      if (!mountedRef.current) return;

      // Cancelled (by the user, or superseded by a newer scan): the service returns
      // whatever it had gathered, which is incomplete. Don't present it as a finished
      // result, announce it, or save it to history.
      if (controller.signal.aborted) {
        if (abortRef.current === controller) {
          setUserAccessItems([]);
          setUserAccessStatus(strings.CancelledStatus);
        }
        return;
      }

      setIsFullSiteAccess(fullSiteAccess);
      setUserAccessItems(items);
      setGraphPermissionRequired(graphPerm);
      setRoleAssignmentsDenied(raDenied);
      setUserAccessIncomplete(!!incomplete);
      const statusMsg = fullSiteAccess
        ? strings.FullSiteAccessDetectedStatus
        : items.length > 0
        ? formatString(items.length === 1 ? strings.AccessibleLocationsFoundSingular : strings.AccessibleLocationsFoundPlural, items.length)
        : raDenied
        ? ''
        : strings.NoAccessibleLocationsFoundStatus;
      setUserAccessStatus(fullSiteAccess ? '' : statusMsg);

      showNotification(
        strings.UserAccessScanCompleteNotificationTitle,
        formatString(strings.UserAccessScanCompleteNotificationBody, displayName, statusMsg),
      );

      // Save to history (errors swallowed — never block the user)
      const storedReport: StoredUserAccessReport = {
        id: Date.now().toString(),
        timestamp: new Date().toISOString(),
        siteUrl: siteUrl.trim(),
        userLoginName: login,
        userDisplayName: displayName,
        summary: {
          accessibleLocations: items.length,
          fullSiteAccess,
          durationSeconds: Math.round((Date.now() - scanStartRef.current) / 1000),
        },
        entries: items,
      };
      historyService.current.addUserAccess(storedReport)
        .then(() => historyService.current.getAllUserAccess())
        .then(setHistoryItems)
        .catch(() => { /* storage unavailable */ });
    } catch (err: any) {
      if (!mountedRef.current) return;
      if (isAbortError(err)) {
        if (abortRef.current === controller) setUserAccessStatus(strings.CancelledStatus);
      } else {
        setUserAccessError(err?.message ?? String(err));
      }
    } finally {
      // A newer scan owns the busy flag once it has replaced this controller.
      if (mountedRef.current && abortRef.current === controller) setUserAccessBusy(false);
    }
  };

  // ── Render ────────────────────────────────────────────────────────────────

  return (
    <div className={styles.root}>
      {confirmDialog}
      {/* Screen reader announcements */}
      <div role="status" aria-live="polite" style={{ position: 'absolute', width: '1px', height: '1px', overflow: 'hidden', clip: 'rect(0,0,0,0)' }}>
        {!userAccessBusy && userAccessStatus ? userAccessStatus : ''}
      </div>

      {/* Header */}
      <div className={styles.header}>
        <Button
          appearance="subtle"
          icon={<ArrowLeft24Regular />}
          onClick={() => {
            if (!userAccessBusy) { onBack(); return; }
            confirm({
              title: strings.ScanInProgressLabel,
              body: strings.ScanInProgressConfirm,
              confirmLabel: strings.LeaveButton,
              cancelLabel: strings.StayButton,
              onConfirm: onBack,
            });
          }}
          disabled={isConnecting}
          aria-label={strings.BackToHomeLabel}
        >
          {strings.BackButton}
        </Button>
        <Title3 style={{ flex: 1 }}>{strings.UserAccessCardTitle}</Title3>
        {selectedUser && !userAccessBusy && isConnected && (
          <Button
            appearance="secondary"
            onClick={() => {
              setSelectedUser('');
              setSelectedUserName('');
              setUserFilter('');
              setUserAccessItems([]);
              setUserAccessStatus('');
              setIsFullSiteAccess(false);
              setUserAccessError('');
              setGraphPermissionRequired(false);
              // Warnings from the previous result must not stay on screen with nothing selected.
              setRoleAssignmentsDenied(false);
              setUserAccessIncomplete(false);
              setSiteOwners([]);
              setExportError('');
              setVisibleCount(PAGE_SIZE);
            }}
          >
            {strings.NewScanButton}
          </Button>
        )}
        <Button
          appearance="subtle"
          icon={<History24Regular />}
          onClick={() => setShowHistory((v) => !v)}
          disabled={isConnecting}
        >
          {strings.HistoryButton}{historyItems.length > 0 ? ` (${historyItems.length})` : ''}
        </Button>
      </div>

      {/* ── History panel ── */}
      {showHistory && (
        <div ref={historyPanelRef} tabIndex={-1} role="region" aria-label={strings.HistoryButton} style={{ outline: 'none' }}>
          <div style={{ marginBottom: tokens.spacingVerticalM, display: 'flex', alignItems: 'center' }}>
            <Button appearance="subtle" icon={<ArrowLeft24Regular />} onClick={() => setShowHistory(false)}>
              {strings.BackToScanButton}
            </Button>
            {historyItems.length > 0 && (
              <Button
                appearance="subtle"
                icon={<Delete24Regular />}
                style={{ marginLeft: 'auto' }}
                onClick={() => confirm({
                  title: strings.ClearHistoryButton,
                  body: strings.ClearHistoryConfirmBody,
                  confirmLabel: strings.DeleteButton,
                  cancelLabel: strings.CancelButton,
                  onConfirm: () => {
                    historyService.current.clearUserAccessReports()
                      .then(() => setHistoryItems([]))
                      .catch(() => { /* storage unavailable */ });
                  },
                })}
              >
                {strings.ClearHistoryButton}
              </Button>
            )}
          </div>
          {exportError && (
            <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>{exportError}</MessageBarBody>
            </MessageBar>
          )}
          {historyItems.length === 0 ? (
            <Body1 style={{ color: tokens.colorNeutralForeground3 }}>{strings.NoUserAccessScansSavedYet}</Body1>
          ) : (
            <table className={styles.historyTable} aria-label={strings.HistoryButton}>
              <thead>
                <tr>
                  <th className={styles.historyTh}>{strings.DateTimeColumnHeader}</th>
                  <th className={styles.historyTh}>{strings.UserColumnHeader}</th>
                  <th className={styles.historyTh}>{strings.SiteColumnHeader}</th>
                  <th className={styles.historyTh}>{strings.LocationsColumnHeader}</th>
                  <th className={styles.historyTh} aria-label={strings.ExportButton} />
                </tr>
              </thead>
              <tbody>
                {historyItems.map((item) => (
                  <tr key={item.id}>
                    <td className={styles.historyTd} style={{ whiteSpace: 'nowrap' }}>
                      {formatDateTime(item.timestamp)}
                    </td>
                    <td className={styles.historyTd}>
                      {item.userDisplayName}
                      {item.summary.fullSiteAccess && (
                        <Badge appearance="filled" color="danger" size="small" style={{ marginLeft: '6px' }}>{strings.FullControlBadge}</Badge>
                      )}
                    </td>
                    <td className={styles.historyTd}>
                      <Text style={{ fontSize: tokens.fontSizeBase200, wordBreak: 'break-all' }}>
                        {item.siteUrl}
                      </Text>
                    </td>
                    <td className={styles.historyTd}>{item.summary.accessibleLocations}</td>
                    <td className={styles.historyTd}>
                      <div style={{ display: 'flex', gap: tokens.spacingHorizontalS }}>
                        <Button
                          size="small"
                          appearance="primary"
                          icon={<ArrowDownload24Regular />}
                          onClick={() => handleHistoryExport(item)}
                          disabled={exportingHistoryId === item.id || item.entries.length === 0}
                        >
                          {exportingHistoryId === item.id ? strings.ExportingStatus : strings.ExportButton}
                        </Button>
                        <Button
                          size="small"
                          appearance="subtle"
                          icon={<Delete24Regular />}
                          onClick={() => confirm({
                            title: strings.DeleteThisRecordTitle,
                            body: strings.ConfirmDeleteReportBody,
                            confirmLabel: strings.DeleteButton,
                            cancelLabel: strings.CancelButton,
                            onConfirm: () => { handleHistoryDelete(item.id).catch(() => { /* storage unavailable */ }); },
                          })}
                          title={strings.DeleteThisRecordTitle}
                          aria-label={strings.DeleteThisRecordTitle}
                        />
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}

      {!showHistory && connectError && (
        <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{connectError}</MessageBarBody>
          <MessageBarActions>
            <Button
              size="small"
              onClick={() => { handleConnect().catch((e) => console.error('[SmartPermissions] UserAccess handleConnect failed:', e)); }}
              disabled={isConnecting}
            >
              {strings.RetryButton}
            </Button>
          </MessageBarActions>
        </MessageBar>
      )}
      {!showHistory && connectStatus && !connectError && (
        <Body1
          style={{
            color: isConnected
              ? tokens.colorStatusSuccessForeground1
              : tokens.colorNeutralForeground3,
            marginBottom: tokens.spacingVerticalM,
          }}
        >
          {connectStatus}
        </Body1>
      )}

      {!showHistory && isConnected && (
        <>
          <div style={{ marginBottom: tokens.spacingVerticalM }}>
            <Field label={strings.SelectAUserFieldLabel}>
              <Combobox
                placeholder={strings.SearchUsersPlaceholder}
                value={userFilter}
                onInput={(e) => setUserFilter((e.target as HTMLInputElement).value)}
                onOptionSelect={(_, d) => {
                  setUserFilter(d.optionText ?? '');
                  handleUserSelect(d.optionValue ?? '', d.optionText).catch((err) =>
                    console.error('[SmartPermissions] handleUserSelect failed:', err),
                  );
                }}
                disabled={userAccessBusy}
                style={{ maxWidth: '400px' }}
                aria-label={strings.SelectAUserToCheckAccessLabel}
              >
                {visibleUsers.map((u) => (
                  <Option key={u.loginName} value={u.loginName} text={u.displayName}>
                    {u.email ? `${u.displayName} (${u.email})` : u.displayName}
                  </Option>
                ))}
                {matchingUsers.length > visibleUsers.length && (
                  <Option disabled value="" text="">
                    {formatString(strings.RefineUserSearchHint, visibleUsers.length, formatNumber(matchingUsers.length))}
                  </Option>
                )}
                {tenantSuggestions.length > 0 && (
                  <OptionGroup label={strings.NotInThisSiteLabel}>
                    {tenantSuggestions.map((u) => (
                      <Option key={u.loginName} value={u.loginName} text={u.displayName}>
                        {u.email ? `${u.displayName} (${u.email})` : u.displayName}
                      </Option>
                    ))}
                  </OptionGroup>
                )}
              </Combobox>
            </Field>
          </div>

          {userAccessBusy && (
            <div className={styles.scanArea} role="group" aria-label={strings.ScanInProgressLabel}>
              <ProgressBar aria-label={strings.ScanningUserAccessLabel} />
              <div className={styles.scanRow}>
                <Spinner size="tiny" aria-label={strings.ScanningStatus} />
                <Text>{userAccessStatus}</Text>
                <Text style={{ color: tokens.colorNeutralForeground3, marginLeft: 'auto' }}>
                  {formatElapsed(scanElapsed)}
                </Text>
              </div>
              <div className={styles.scanRow}>
                <Button appearance="secondary" size="small" onClick={() => abortRef.current?.abort()}>
                  {strings.CancelButton}
                </Button>
                <Body1 style={{ color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 }}>
                  {strings.ScanningStatus}
                </Body1>
              </div>
            </div>
          )}

          {userAccessError && (
            <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>{userAccessError}</MessageBarBody>
            </MessageBar>
          )}

          {!userAccessBusy && isFullSiteAccess && (
            <MessageBar intent="info" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>
                {strings.FullControlAccessPre} <strong>{strings.FullControlWord}</strong> {strings.FullControlAccessPost}
              </MessageBarBody>
            </MessageBar>
          )}

          {!userAccessBusy && graphPermissionRequired && (
            <MessageBar intent="warning" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>
                {strings.SiteLevelPermissionCouldNotBeDeterminedPre} <strong>{strings.GroupMemberReadAllWord}</strong> {strings.SiteLevelPermissionCouldNotBeDeterminedMid}{' '}
                <strong>{strings.SharePointAdminCenterPath}</strong>.
              </MessageBarBody>
            </MessageBar>
          )}

          {!userAccessBusy && roleAssignmentsDenied && (
            <MessageBar
              intent={userAccessItems.length > 0 ? 'info' : 'warning'}
              style={{ marginBottom: tokens.spacingVerticalM }}
            >
              <MessageBarBody>
                {userAccessItems.length > 0 ? (
                  <>
                    {strings.ShowingSiteLevelAccessOnlyPre} <strong>{strings.SiteLevelAccessOnlyWord}</strong> {strings.ShowingSiteLevelAccessOnlyMid}{' '}
                    <strong>{strings.SiteOwnerWord}</strong>.
                  </>
                ) : (
                  <>
                    {strings.UserAccessCouldNotBeDeterminedPre} <strong>{strings.ManagePermissionsWord}</strong> {strings.UserAccessCouldNotBeDeterminedPost}
                  </>
                )}
                <SiteOwnersLinks owners={siteOwners} />
              </MessageBarBody>
            </MessageBar>
          )}

          {!userAccessBusy && userAccessStatus && !userAccessError && !isFullSiteAccess && (
            <Body1
              style={{
                color: tokens.colorNeutralForeground3,
                marginBottom: tokens.spacingVerticalM,
              }}
            >
              {userAccessStatus}
            </Body1>
          )}

          {!userAccessBusy && userAccessItems.length > 0 && (
            <div style={{ display: 'flex', gap: tokens.spacingHorizontalS, justifyContent: 'flex-end', marginBottom: tokens.spacingVerticalS }}>
              <Button
                appearance="secondary"
                icon={<ArrowDownload24Regular />}
                onClick={() => handleExport().catch((e) => console.error('[SmartPermissions] handleExport failed:', e))}
                disabled={isExporting}
              >
                {isExporting ? strings.ExportingStatus : strings.ExportToExcelButton}
              </Button>
              <Button
                appearance="secondary"
                icon={<ArrowDownload24Regular />}
                onClick={() => {
                  const user = siteUsers.find((u) => u.loginName === selectedUser);
                  setExportError('');
                  try {
                    excel.exportUserAccessCsv(sortedAccessItems, siteUrl.trim(), selectedUserName || user?.displayName || selectedUser);
                  } catch (err: any) {
                    setExportError(formatString(strings.ExportErrorPrefix, err?.message ?? String(err)));
                  }
                }}
                disabled={isExporting}
              >
                {strings.ExportToCsvButton}
              </Button>
            </div>
          )}
          {exportError && (
            <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalS }}>
              <MessageBarBody>{exportError}</MessageBarBody>
            </MessageBar>
          )}
          {!userAccessBusy && hasSiteEntry && !isFullSiteAccess && (
            <MessageBar intent="info" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>
                {strings.SiteLevelAccessBannerPre}{' '}
                <strong>{strings.UniquePermissionAssignmentsWord}</strong> {strings.SiteLevelAccessBannerPost}
              </MessageBarBody>
            </MessageBar>
          )}
          {!userAccessBusy && userAccessIncomplete && (
            <MessageBar intent="warning" style={{ marginBottom: tokens.spacingVerticalS }}>
              <MessageBarBody>{strings.UserAccessIncompleteMessage}</MessageBarBody>
            </MessageBar>
          )}
          {!userAccessBusy && userAccessItems.length > 0 && sortedAccessItems.length === 0 && (
            <Body1 style={{ color: tokens.colorNeutralForeground3 }}>{strings.NoResultsMatchFilters}</Body1>
          )}
          {!userAccessBusy && sortedAccessItems.length > 0 && (
            <div style={{ overflowX: 'auto' }}>
              <table className={styles.accessTable} aria-label={strings.UserAccessResultsLabel}>
              <thead>
                <tr>
                  {(
                    [
                      { col: 'type', label: strings.TypeColumnHeader },
                      { col: 'name', label: strings.NameColumnHeader },
                      { col: 'path', label: strings.PathColumnHeader },
                      { col: 'permission', label: strings.PermissionLevelColumnHeader },
                      { col: 'via', label: strings.AccessViaColumnHeader },
                    ] as { col: typeof sortCol; label: string }[]
                  ).map(({ col, label }) => (
                    <SortableHeader
                      key={col}
                      className={styles.accessTh}
                      label={label}
                      active={sortCol === col}
                      ascending={sortAsc}
                      onSort={() => handleSort(col)}
                    />
                  ))}
                </tr>
              </thead>
              <tbody>
                {sortedAccessItems.slice(0, visibleCount).map((item, i) => (
                  <tr key={`${item.serverRelativeUrl}|${item.objectType}|${i}`}>
                    <td className={styles.accessTd}>
                      <Badge
                        appearance="filled"
                        color={
                          item.objectType === ObjectType.Site
                            ? 'brand'
                            : item.objectType === ObjectType.Library
                            ? 'informative'
                            : item.objectType === ObjectType.List
                            ? 'success'
                            : item.objectType === ObjectType.Folder
                            ? 'warning'
                            : undefined
                        }
                        size="small"
                      >
                        {objectTypeLabel(item.objectType)}
                      </Badge>
                    </td>
                    <td
                      className={styles.accessTd}
                      style={{ paddingLeft: `${item.depth * 12}px` }}
                    >
                      {item.name}
                    </td>
                    <td className={styles.accessTd}>
                      <Text
                        style={{
                          fontSize: tokens.fontSizeBase100,
                          color: tokens.colorNeutralForeground3,
                        }}
                      >
                        {item.serverRelativeUrl}
                      </Text>
                    </td>
                    <td className={styles.accessTd}>
                      {item.uniquePermissions[0]?.roles.map((r) => (
                        <Badge
                          key={r}
                          appearance="filled"
                          color={roleBadgeColor([r], item.uniquePermissions[0]?.roleTypeKinds)}
                          size="small"
                          style={{ marginRight: '4px', marginBottom: '2px' }}
                        >
                          {r}
                        </Badge>
                      ))}
                    </td>
                    <td className={styles.accessTd}>
                      {item.uniquePermissions[0]?.accessVia?.map((v) => (
                        <Badge
                          key={v}
                          appearance="outline"
                          size="small"
                          style={{ marginRight: '4px', marginBottom: '2px' }}
                        >
                          {v}
                        </Badge>
                      ))}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
            </div>
          )}
          {!userAccessBusy && visibleCount < sortedAccessItems.length && (
            <div style={{ textAlign: 'center', marginTop: tokens.spacingVerticalM }}>
              <Button
                appearance="secondary"
                onClick={() => setVisibleCount((c) => c + PAGE_SIZE)}
              >
                {formatString(strings.LoadMoreRemainingButton, formatNumber(sortedAccessItems.length - visibleCount))}
              </Button>
            </div>
          )}
        </>
      )}
    </div>
  );
};
