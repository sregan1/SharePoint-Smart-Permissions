import * as React from 'react';
import {
  Button,
  Field,
  Input,
  Badge,
  Text,
  Title3,
  Body1,
  Spinner,
  Checkbox,
  MessageBar,
  MessageBarBody,
  MessageBarActions,
  Select,
  Tooltip,
  ToggleButton,
  makeStyles,
  tokens,
} from '@fluentui/react-components';
import {
  ArrowLeft24Regular,
  Folder24Regular,
  Document24Regular,
  ChevronRight16Regular,
  ChevronDown16Regular,
  ArrowCircleDown16Regular,
  Link16Regular,
  PersonWarning16Regular,
  Filter16Regular,
  Search16Regular,
  Copy16Regular,
} from '@fluentui/react-icons';

import * as strings from 'SmartPermissionsWebPartStrings';
import { formatString } from '../utils/localeUtils';
import { SharePointService } from '../services/SharePointService';
import {
  LibraryInfo,
  FolderFileNode,
  UserPermissionInfo,
} from '../models/models';
import { PermTable } from './shared/PermTable';
import { SiteOwnersLinks } from './shared/SiteOwnersLinks';
import { isExternalUser } from './shared/externalUsers';
import { applyPermFilters } from './shared/permFilters';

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
  twoCol: {
    display: 'grid',
    gridTemplateColumns: '280px 1fr',
    gap: tokens.spacingHorizontalM,
    minHeight: '400px',
    '@media (max-width: 700px)': {
      gridTemplateColumns: '1fr',
    },
  },
  twoColNarrow: {
    gridTemplateColumns: '1fr',
  },
  treePanelNarrow: {
    borderRight: 'none',
    paddingRight: 0,
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    paddingBottom: tokens.spacingVerticalM,
    maxHeight: '300px',
  },
  permPanelNarrow: {
    paddingLeft: 0,
    maxHeight: 'none',
  },
  treePanel: {
    borderRight: `1px solid ${tokens.colorNeutralStroke2}`,
    paddingRight: tokens.spacingHorizontalM,
    overflowY: 'auto',
    maxHeight: '600px',
    // Stacked layout: the divider and side padding no longer separate two columns.
    '@media (max-width: 700px)': {
      borderRight: 'none',
      paddingRight: 0,
      borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
      paddingBottom: tokens.spacingVerticalM,
      maxHeight: '300px',
    },
  },
  permPanel: {
    paddingLeft: tokens.spacingHorizontalM,
    overflowY: 'auto',
    maxHeight: '600px',
    '@media (max-width: 700px)': {
      paddingLeft: 0,
      maxHeight: 'none',
    },
  },
  treeNode: {
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
    padding: '3px 4px',
    borderRadius: tokens.borderRadiusSmall,
    cursor: 'pointer',
    userSelect: 'none',
    ':hover': {
      background: tokens.colorNeutralBackground1Hover,
    },
  },
  treeNodeSelected: {
    background: tokens.colorNeutralBackground1Selected,
    '@media (forced-colors: active)': {
      outline: '2px solid Highlight',
      outlineOffset: '-2px',
    },
  },
  optionsBar: {
    display: 'flex',
    flexDirection: 'column',
    gap: tokens.spacingVerticalXS,
    marginBottom: tokens.spacingVerticalM,
  },
  inheritedBanner: {
    display: 'flex',
    alignItems: 'center',
    gap: tokens.spacingHorizontalS,
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    background: tokens.colorBrandBackground2,
    borderLeft: `3px solid ${tokens.colorBrandForeground1}`,
    borderRadius: tokens.borderRadiusSmall,
    marginBottom: tokens.spacingVerticalM,
  },
});

// ── Custom indicator icons ────────────────────────────────────────────────────

// Arrow inside a triangle — indicates external user access below
function ArrowTriangleDown({ style }: { style?: React.CSSProperties }): React.ReactElement {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" style={style}>
      <path d="M8 2L14.5 13.5H1.5L8 2Z" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round"/>
      <path d="M8 6v4M6 8.5L8 10.5L10 8.5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round"/>
    </svg>
  );
}

// Circle and triangle icons side by side — indicates both unique permissions and external
// user access below; self-explanatory from the two individual legend entries
function ArrowCircleAndTriangleDown({ style }: { style?: React.CSSProperties }): React.ReactElement {
  return (
    <svg width="28" height="14" viewBox="0 0 30 16" fill="none" style={style}>
      <circle cx="7" cy="8" r="5.5" stroke="currentColor" strokeWidth="1.5"/>
      <path d="M7 5v5M5.5 8.5L7 10L8.5 8.5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round"/>
      <path d="M22 2L29 14H15L22 2Z" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round"/>
      <path d="M22 6v5M20.5 9L22 10.5L23.5 9" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round"/>
    </svg>
  );
}


const srOnly: React.CSSProperties = {
  position: 'absolute',
  width: '1px',
  height: '1px',
  overflow: 'hidden',
  clip: 'rect(0,0,0,0)',
  whiteSpace: 'nowrap',
};

// ── Folder tree node ──────────────────────────────────────────────────────────

interface TreeNodeProps {
  node: FolderFileNode;
  depth: number;
  selectedUrl: string;
  focusedUrl: string;
  expandedUrls: Set<string>;
  onRowClick: (node: FolderFileNode) => void;
  onToggle: (node: FolderFileNode) => void;
  registerRef: (url: string, el: HTMLDivElement | null) => void;
  showUniqueOnly: boolean;
  filterExternalOnly: boolean;
  externalAccessUrls: Set<string>;
  /** Position among the visible siblings (1-based) and how many there are, for assistive tech. */
  posInSet?: number;
  setSize?: number;
  /**
   * Bumped by the parent on every in-place node mutation. Not read directly —
   * its purpose is to be a prop that changes on every tree mutation, so that
   * if TreeNode is ever wrapped in React.memo, a mutation is still guaranteed
   * to trigger a re-render even though `node`'s own reference doesn't change.
   */
  structureVersion: number;
}

// Expansion state lives in the parent (expandedUrls) so the view can compute
// the flat list of visible nodes for keyboard navigation; keyboard events are
// handled on the role="tree" container via a roving tabindex.
const TreeNode: React.FC<TreeNodeProps> = ({
  node,
  depth,
  selectedUrl,
  focusedUrl,
  expandedUrls,
  onRowClick,
  onToggle,
  registerRef,
  showUniqueOnly,
  filterExternalOnly,
  externalAccessUrls,
  posInSet,
  setSize,
  structureVersion,
}) => {
  const styles = useStyles();
  const expanded = expandedUrls.has(node.serverRelativeUrl);

  const isSelected = node.serverRelativeUrl === selectedUrl;

  // The children as rendered (after the active filters), so the group, its owner link and the
  // sibling counts below all agree.
  const visibleChildren = expanded
    ? node.children.filter((c) =>
        (!showUniqueOnly || c.hasUniquePermissions || c.hasUniquePermissionsBelow) &&
        (!filterExternalOnly || c.hasExternalUsers || c.hasExternalUsersBelow))
    : [];
  // Ids tie the row to its child group and to a load error, since the group is rendered as a
  // sibling of the row (inside a role="none" wrapper), not inside it.
  const domKey = encodeURIComponent(node.serverRelativeUrl).replace(/%/g, '_');
  const groupId = `tree-group-${domKey}`;
  const errorId = `tree-error-${domKey}`;
  const showError = expanded && !!node.loadError;

  return (
    <div role="none">
      <div
        role="treeitem"
        aria-expanded={node.isFolder && node.hasChildren ? expanded : undefined}
        aria-selected={isSelected}
        aria-level={depth + 1}
        aria-posinset={posInSet}
        aria-setsize={setSize}
        aria-owns={visibleChildren.length > 0 ? groupId : undefined}
        aria-busy={node.isLoading || undefined}
        aria-describedby={showError ? errorId : undefined}
        tabIndex={node.serverRelativeUrl === focusedUrl ? 0 : -1}
        ref={(el) => registerRef(node.serverRelativeUrl, el)}
        className={`${styles.treeNode} ${isSelected ? styles.treeNodeSelected : ''}`}
        style={{ paddingInlineStart: `${depth * 16 + 4}px` }}
        onClick={(e) => { e.stopPropagation(); onRowClick(node); }}
        data-structure-version={structureVersion}
      >
        {node.isFolder && node.hasChildren ? (
          // The chevron is its own mouse target: clicking the row selects (and only ever
          // expands), so an expanded folder's permissions can be inspected without
          // collapsing it. Keyboard users expand/collapse with the arrow keys.
          <span
            aria-hidden="true"
            style={{ display: 'inline-flex', flexShrink: 0, cursor: 'pointer' }}
            onClick={(e) => { e.stopPropagation(); onToggle(node); }}
          >
            {expanded ? <ChevronDown16Regular /> : <ChevronRight16Regular />}
          </span>
        ) : (
          <span style={{ width: '16px', flexShrink: 0 }} />
        )}

        {node.isFolder ? (
          <Folder24Regular style={{ fontSize: '16px', flexShrink: 0 }} />
        ) : (
          <Document24Regular style={{ fontSize: '16px', flexShrink: 0 }} />
        )}

        <Text style={{ flexGrow: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {node.name}
        </Text>

        {node.hasUniquePermissionsBelow && node.hasExternalUsersBelow && (
          <Tooltip content={strings.ContainsUniqueAndExternalTooltip} relationship="description">
            <span style={{ display: 'inline-flex', flexShrink: 0 }}>
              <ArrowCircleAndTriangleDown style={{ color: tokens.colorNeutralForeground3 }} />
              <span style={srOnly}>{strings.ContainsUniqueAndExternalTooltip}</span>
            </span>
          </Tooltip>
        )}
        {node.hasUniquePermissionsBelow && !node.hasExternalUsersBelow && (
          <Tooltip content={strings.ContainsUniqueTooltip} relationship="description">
            <span style={{ display: 'inline-flex', flexShrink: 0 }}>
              <ArrowCircleDown16Regular aria-hidden="true" style={{ color: tokens.colorNeutralForeground3 }} />
              <span style={srOnly}>{strings.ContainsUniqueTooltip}</span>
            </span>
          </Tooltip>
        )}
        {node.hasExternalUsersBelow && !node.hasUniquePermissionsBelow && (
          <Tooltip content={strings.ContainsExternalTooltip} relationship="description">
            <span style={{ display: 'inline-flex', flexShrink: 0 }}>
              <ArrowTriangleDown style={{ color: tokens.colorNeutralForeground3 }} />
              <span style={srOnly}>{strings.ContainsExternalTooltip}</span>
            </span>
          </Tooltip>
        )}
        {node.hasUniquePermissions && (
          <Badge appearance="filled" color="warning" size="small" style={{ flexShrink: 0 }}>
            {strings.UniqueBadge}
          </Badge>
        )}
        {node.hasUniquePermissions && (node.hasExternalUsers || externalAccessUrls.has(node.serverRelativeUrl)) && (
          <Tooltip content={strings.ExternalAccessDetectedTooltip} relationship="description">
            <span style={{ display: 'inline-flex', flexShrink: 0 }}>
              <PersonWarning16Regular
                aria-hidden="true"
                style={{ color: tokens.colorPaletteRedForeground1 }}
              />
              <span style={srOnly}>{strings.ExternalAccessDetectedTooltip}</span>
            </span>
          </Tooltip>
        )}
        {node.isLoading && (
          <Spinner size="extra-tiny" aria-label={strings.LoadingLabel} style={{ flexShrink: 0 }} />
        )}
      </div>

      {showError && (
        <div
          id={errorId}
          role="none"
          style={{
            paddingInlineStart: `${(depth + 1) * 16 + 24}px`,
            color: tokens.colorPaletteRedForeground1,
            fontSize: tokens.fontSizeBase200,
          }}
        >
          {node.loadError}
        </div>
      )}

      {visibleChildren.length > 0 && (
        <div role="group" id={groupId}>
          {visibleChildren
            .map((child, index) => (
              <TreeNode
                key={child.serverRelativeUrl}
                node={child}
                posInSet={index + 1}
                setSize={visibleChildren.length}
                depth={depth + 1}
                selectedUrl={selectedUrl}
                focusedUrl={focusedUrl}
                expandedUrls={expandedUrls}
                onRowClick={onRowClick}
                onToggle={onToggle}
                registerRef={registerRef}
                showUniqueOnly={showUniqueOnly}
                filterExternalOnly={filterExternalOnly}
                externalAccessUrls={externalAccessUrls}
                structureVersion={structureVersion}
              />
            ))}
        </div>
      )}
    </div>
  );
};

// ── Main view ─────────────────────────────────────────────────────────────────

// Last library picked in the Explorer, remembered per site because library URLs are site-specific.
const lastLibraryKey = (siteUrl: string): string =>
  `sp-smart-perms-explorerLibrary|${siteUrl.trim().replace(/\/+$/, '').toLowerCase()}`;

function readLastLibrary(siteUrl: string): string {
  try { return localStorage.getItem(lastLibraryKey(siteUrl)) ?? ''; } catch { return ''; }
}

function saveLastLibrary(siteUrl: string, libraryUrl: string): void {
  try { localStorage.setItem(lastLibraryKey(siteUrl), libraryUrl); } catch { /* storage unavailable — skip remembering */ }
}

export interface PermissionsExplorerViewProps {
  sp: SharePointService;
  siteUrl: string;
  includeHidden: boolean;
  excludeLimitedAccess: boolean;
  excludeSharingLinks: boolean;
  onBack: () => void;
  onNavigateToUserAccess?: (loginName: string) => void;
  /** Server-relative URL of an item to reveal and select once the library has loaded (shared link). */
  deepLinkItem?: string;
}

const SEARCH_LIMIT = 50;

export const PermissionsExplorerView: React.FC<PermissionsExplorerViewProps> = ({ sp, siteUrl, includeHidden, excludeLimitedAccess, excludeSharingLinks, onBack, onNavigateToUserAccess, deepLinkItem }) => {
  const styles = useStyles();

  // ── Connection ──
  const [isConnecting, setIsConnecting] = React.useState(false);
  const [connectStatus, setConnectStatus] = React.useState('');
  const [connectError, setConnectError] = React.useState('');
  const [isConnected, setIsConnected] = React.useState(false);

  // ── Libraries ──
  const [libraries, setLibraries] = React.useState<LibraryInfo[]>([]);

  // ── Browse tab ──
  const [selectedLibrary, setSelectedLibrary] = React.useState('');
  const [rootNodes, setRootNodes] = React.useState<FolderFileNode[]>([]);
  // Tree expansion + keyboard focus (roving tabindex) state
  const [expandedUrls, setExpandedUrls] = React.useState<Set<string>>(new Set());
  const [focusedUrl, setFocusedUrl] = React.useState('');
  const nodeRefs = React.useRef<Map<string, HTMLDivElement>>(new Map());
  // True while keyboard focus is somewhere in the tree (set by focus/blur on the container).
  const treeHadFocusRef = React.useRef(false);

  // Layout follows the width of this part, not the window: it is usually placed in a page
  // section that is much narrower than the viewport.
  const rootRef = React.useRef<HTMLDivElement>(null);
  const [narrow, setNarrow] = React.useState(false);
  React.useEffect(() => {
    const el = rootRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver((entries) => {
      const width = entries[0]?.contentRect.width ?? 0;
      if (width > 0) setNarrow(width < 700);
    });
    observer.observe(el);
    return () => observer.disconnect();
  }, []);
  const [showUniqueOnly, setShowUniqueOnly] = React.useState(false);
  const [filterExternalOnly, setFilterExternalOnly] = React.useState(false);
  const [externalAccessUrls, setExternalAccessUrls] = React.useState<Set<string>>(new Set());
  const [permissionsDenied, setPermissionsDenied] = React.useState(false);
  const [myPermLevel, setMyPermLevel] = React.useState('');
  const [siteOwners, setSiteOwners] = React.useState<{ title: string; email: string }[]>([]);
  const [treeStatus, setTreeStatus] = React.useState('');
  const [selectedNode, setSelectedNode] = React.useState<FolderFileNode | null>(null);
  const [nodePerms, setNodePerms] = React.useState<UserPermissionInfo[]>([]);
  const [nodeHasUnique, setNodeHasUnique] = React.useState(false);
  const [nodeLoading, setNodeLoading] = React.useState(false);
  const [nodeError, setNodeError] = React.useState('');
  const [expandGroups, setExpandGroups] = React.useState(false);
  const [showParentPerms, setShowParentPerms] = React.useState(true);
  const [parentPermsLoading, setParentPermsLoading] = React.useState(false);
  const [parentPerms, setParentPerms] = React.useState<UserPermissionInfo[] | null>(null);
  const [parentPermsName, setParentPermsName] = React.useState('');
  const [parentPermsError, setParentPermsError] = React.useState('');

  // ── Search + shared link ──
  const [searchTerm, setSearchTerm] = React.useState('');
  const [searching, setSearching] = React.useState(false);
  const [searchError, setSearchError] = React.useState('');
  const [searchResults, setSearchResults] = React.useState<{ name: string; serverRelativeUrl: string; isFolder: boolean }[] | null>(null);
  const [searchCapped, setSearchCapped] = React.useState(false);
  const [linkCopied, setLinkCopied] = React.useState(false);
  // The shared-link item is revealed once, after the first library load.
  const deepLinkRef = React.useRef<string | undefined>(deepLinkItem);
  // The current tree roots, readable from async code that runs before the next render.
  const rootNodesRef = React.useRef<FolderFileNode[]>([]);

  const abortRef = React.useRef<AbortController | null>(null);
  // Aborts the previous library's background prefetch and external-user scan when the
  // user switches libraries — the generation guard only discarded their results, while
  // the requests themselves kept consuming the tenant's throttle budget.
  const libAbortRef = React.useRef<AbortController | null>(null);
  const libSignal = (): AbortSignal | undefined => libAbortRef.current?.signal;
  const rawNodePermsRef = React.useRef<UserPermissionInfo[]>([]);
  const rawParentPermsRef = React.useRef<UserPermissionInfo[] | null>(null);
  const groupMemberCacheRef = React.useRef<Map<string, UserPermissionInfo[]>>(new Map());
  const folderCacheRef = React.useRef<Map<string, FolderFileNode[]>>(new Map());
  // Bumped at the start of every loadLibrary call. Background work (probes,
  // prefetches, external-user scans) captures the generation active when it
  // started and checks it before applying state — so a library switch that
  // happens mid-flight can't have a stale result bleed into the new view.
  const loadGenerationRef = React.useRef(0);
  const selectionRef = React.useRef(0);
  // Bumped alongside every tree mutation so the render can be forced even if
  // TreeNode is ever wrapped in React.memo in the future — plain node
  // mutation + array-copy (below) works today only because TreeNode isn't
  // memoized; a memoized TreeNode wouldn't see a changed `node` prop
  // reference on mutation-in-place.
  const [structureVersion, setStructureVersion] = React.useState(0);
  const touchTree = React.useCallback((): void => {
    setRootNodes((prev) => [...prev]);
    setStructureVersion((v) => v + 1);
  }, []);

  // ── Connect ──────────────────────────────────────────────────────────────

  const handleConnect = async (): Promise<void> => {
    abortRef.current?.abort();
    abortRef.current = new AbortController();

    setIsConnecting(true);
    setConnectError('');
    setConnectStatus(strings.ConnectingStatus);
    setIsConnected(false);
    setLibraries([]);
    setRootNodes([]);
    setTreeStatus('');

    try {
      const libs = await sp.getLibraries(siteUrl.trim(), abortRef.current.signal, includeHidden);

      setLibraries(libs);
      setIsConnected(true);
      setConnectStatus(
        formatString(libs.length === 1 ? strings.ConnectedLibrarySingular : strings.ConnectedLibraryPlural, libs.length),
      );

      if (libs.length > 0) {
        // Last library picked on this site, else the default Shared Documents library, else the first.
        const remembered = readLastLibrary(siteUrl);
        const linkedItem = deepLinkRef.current;
        // The library that contains a shared link's item (the deepest root that is a prefix).
        const linkedLibrary = linkedItem
          ? libs
              .filter((l) => linkedItem.toLowerCase().indexOf(l.serverRelativeUrl.replace(/\/+$/, '').toLowerCase() + '/') === 0)
              .sort((a, b) => b.serverRelativeUrl.length - a.serverRelativeUrl.length)[0]
          : undefined;
        const initial =
          linkedLibrary ??
          libs.find((l) => l.serverRelativeUrl === remembered) ??
          libs.find((l) => /\/Shared(%20| )Documents$/i.test(l.serverRelativeUrl)) ??
          libs[0];
        setSelectedLibrary(initial.serverRelativeUrl);
        loadLibrary(initial)
          .then(() => {
            if (!linkedLibrary || !linkedItem) return undefined;
            deepLinkRef.current = undefined;
            return revealPath(linkedItem, initial.serverRelativeUrl);
          })
          .catch((e) => console.error('[SmartPermissions] loadLibrary failed:', e));
      }
    } catch (err: any) {
      setConnectError(formatString(strings.ConnectionFailedError, err?.message ?? String(err)));
      setConnectStatus('');
    } finally {
      setIsConnecting(false);
    }
  };

  // ── Load library root ────────────────────────────────────────────────────

  const loadLibrary = async (lib: LibraryInfo): Promise<void> => {
    const myGeneration = ++loadGenerationRef.current;
    libAbortRef.current?.abort();
    libAbortRef.current = new AbortController();
    const isStale = (): boolean => loadGenerationRef.current !== myGeneration;

    setRootNodes([]);
    rootNodesRef.current = [];
    setSearchResults(null);
    setSearchError('');
    setTreeStatus('');
    setSelectedNode(null);
    setNodePerms([]);
    setExternalAccessUrls(new Set());
    setExpandedUrls(new Set());
    setFocusedUrl('');
    nodeRefs.current.clear();
    setPermissionsDenied(false);
    setMyPermLevel('');
    setSiteOwners([]);
    rawNodePermsRef.current = [];
    rawParentPermsRef.current = null;
    groupMemberCacheRef.current.clear();
    folderCacheRef.current.clear();

    try {
      const nodes = await sp.getFolderContents(
        siteUrl.trim(),
        lib.serverRelativeUrl,
        libSignal(),
      );
      if (isStale()) return; // user switched libraries again while this fetch was in flight
      setRootNodes(nodes);
      rootNodesRef.current = nodes;
      setFocusedUrl(nodes[0]?.serverRelativeUrl ?? '');
      if (nodes.length === 0) setTreeStatus(strings.LibraryEmptyStatus);

      // Show the library's own permissions straight away instead of an empty panel.
      // This also covers the role-assignment denial check that used to be a separate probe.
      handleSelectNode({
        name: lib.title,
        serverRelativeUrl: lib.serverRelativeUrl,
        isFolder: true,
        isLibraryRoot: true,
        hasChildren: false,
        children: [],
      }).catch((e) => console.error('[SmartPermissions] select library root failed:', e));

      // Background scan for external users on root-level nodes.
      scanExternalUsers(nodes, myGeneration);

      // Pre-fetch one level deep for each root folder to detect hasUniquePermissionsBelow
      // at load time rather than requiring the user to expand each folder first.
      // Results are stored in folderCacheRef so expanding a folder skips the API call.
      // Bounded by scanConcurrency — previously fired one request per root folder
      // simultaneously with no cap, risking throttling on wide libraries.
      const signal = libSignal();
      const prefetchTasks = nodes.filter((n) => n.isFolder).map((folder) => async (): Promise<undefined> => {
        try {
          const children = await sp.getFolderContents(siteUrl.trim(), folder.serverRelativeUrl, signal);
          if (isStale()) return undefined;
          // Set parent now so propagation works correctly when the external-user scan fires.
          children.forEach((c) => { c.parent = folder; });
          folderCacheRef.current.set(folder.serverRelativeUrl, children);
          if (children.some((c) => c.hasUniquePermissions)) {
            folder.hasUniquePermissionsBelow = true;
            touchTree();
          }
          // Scan pre-fetched children so icons appear at library-load time,
          // not only after the user expands the folder.
          scanExternalUsers(children, myGeneration);
        } catch { /* ignore prefetch errors */ }
        return undefined;
      });
      sp.runConcurrent(prefetchTasks, sp.scanConcurrency).catch(() => { /* ignore — background prefetch */ });
    } catch (err: any) {
      if (isStale()) return;
      setTreeStatus(formatString(strings.ErrorLoadingLibrary, err?.message ?? String(err)));
    }
  };

  const handleLibraryChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
    const url = e.target.value;
    setSelectedLibrary(url);
    saveLastLibrary(siteUrl, url);
    const lib = libraries.find((l) => l.serverRelativeUrl === url);
    if (lib) void loadLibrary(lib);
  };

  // ── Load folder children ─────────────────────────────────────────────────

  const loadChildren = React.useCallback(async (node: FolderFileNode): Promise<void> => {
    // Snapshot (don't bump) — this call rides on whichever library load is
    // current; if the user switches libraries while it's in flight, the
    // generation changes and the guards below discard the stale result.
    const myGeneration = loadGenerationRef.current;
    node.isLoading = true;
    node.loadError = undefined;
    touchTree();

    try {
      const cached = folderCacheRef.current.get(node.serverRelativeUrl);
      const children = cached ?? await sp.getFolderContents(
        siteUrl.trim(),
        node.serverRelativeUrl,
        libSignal(),
      );
      if (loadGenerationRef.current !== myGeneration) return;
      if (!cached) folderCacheRef.current.set(node.serverRelativeUrl, children);
      node.children = children.map((c) => {
        c.parent = node;
        return c;
      });

      if (children.some((c) => c.hasUniquePermissions)) {
        propagateUniqueBelow(node);
      }

      // If this folder has external user access, inherited children share that access.
      if (node.hasExternalUsers) {
        for (const child of children) {
          if (!child.hasUniquePermissions) child.hasExternalUsers = true;
        }
      }

      // Background scan for external users on newly loaded children.
      scanExternalUsers(children, myGeneration);

      // Pre-fetch one level deeper for each folder child so their icons are ready
      // before the user expands them — same pattern used in loadLibrary for depth-0.
      // Bounded by scanConcurrency — previously fired one request per child folder
      // simultaneously with no cap, and each expansion multiplied it further.
      const prefetchSignal = libSignal();
      const prefetchTasks = children
        .filter((c) => c.isFolder && c.hasChildren && !folderCacheRef.current.has(c.serverRelativeUrl))
        .map((folder) => async (): Promise<undefined> => {
          try {
            const grandchildren = await sp.getFolderContents(siteUrl.trim(), folder.serverRelativeUrl, prefetchSignal);
            if (loadGenerationRef.current !== myGeneration) return undefined;
            grandchildren.forEach((gc) => { gc.parent = folder; });
            folderCacheRef.current.set(folder.serverRelativeUrl, grandchildren);
            if (grandchildren.some((gc) => gc.hasUniquePermissions)) {
              propagateUniqueBelow(folder);
              touchTree();
            }
            scanExternalUsers(grandchildren, myGeneration);
          } catch { /* ignore */ }
          return undefined;
        });
      sp.runConcurrent(prefetchTasks, sp.scanConcurrency).catch(() => { /* ignore — background prefetch */ });
    } catch {
      // Rendered as inline, non-navigable text (see FolderFileNode.loadError) —
      // a synthetic child node here previously collided on an empty-string key
      // and was reachable via arrow-key tree navigation like a real item.
      node.loadError = strings.ErrorLoadingContents;
      node.children = [];
    } finally {
      node.isLoading = false;
      touchTree();
    }
  }, [siteUrl, touchTree]);

  const propagateUniqueBelow = (node: FolderFileNode): void => {
    node.hasUniquePermissionsBelow = true;
    if (node.parent) propagateUniqueBelow(node.parent);
  };

  const propagateExternalBelow = (node: FolderFileNode): void => {
    node.hasExternalUsersBelow = true;
    if (node.parent) propagateExternalBelow(node.parent);
  };

  // Propagate external-user access DOWN through already-loaded descendants.
  // Stops at unique-permission boundaries — those have their own scope and are scanned separately.
  const propagateExternalDown = (node: FolderFileNode): void => {
    for (const child of node.children) {
      if (!child.hasUniquePermissions) {
        child.hasExternalUsers = true;
        propagateExternalDown(child);
      }
    }
  };

  // ── Tree expansion + keyboard navigation ─────────────────────────────────

  const registerNodeRef = React.useCallback((url: string, el: HTMLDivElement | null): void => {
    if (el) { nodeRefs.current.set(url, el); } else { nodeRefs.current.delete(url); }
  }, []);

  const nodeVisible = (n: FolderFileNode): boolean =>
    (!showUniqueOnly || !!n.hasUniquePermissions || !!n.hasUniquePermissionsBelow) &&
    (!filterExternalOnly || !!n.hasExternalUsers || !!n.hasExternalUsersBelow);

  const visibleRoots = rootNodes.filter(nodeVisible);

  // Flat list of currently rendered nodes, mirroring the render filters —
  // this is the keyboard navigation order. Memoized: this previously walked
  // the entire (possibly large) tree on every Arrow/Home/End keypress.
  const flattenVisible = React.useMemo((): FolderFileNode[] => {
    const out: FolderFileNode[] = [];
    const visit = (nodes: FolderFileNode[]): void => {
      for (const n of nodes.filter(nodeVisible)) {
        out.push(n);
        if (n.isFolder && expandedUrls.has(n.serverRelativeUrl)) visit(n.children);
      }
    };
    visit(rootNodes);
    return out;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rootNodes, structureVersion, expandedUrls, showUniqueOnly, filterExternalOnly]);

  // If a filter (or a collapse) removes the focused node, no treeitem would have
  // tabIndex=0 and the tree could no longer be tabbed into — fall back to the first row.
  React.useEffect(() => {
    if (flattenVisible.length === 0) return;
    if (!flattenVisible.some((n) => n.serverRelativeUrl === focusedUrl)) {
      const first = flattenVisible[0].serverRelativeUrl;
      setFocusedUrl(first);
      // The focused row was just removed (collapsed or filtered away), which drops DOM focus
      // to <body>. If the user was in the tree, put it back on the row that took over.
      if (treeHadFocusRef.current && (!document.activeElement || document.activeElement === document.body)) {
        window.requestAnimationFrame(() => nodeRefs.current.get(first)?.focus());
      }
    }
  }, [flattenVisible, focusedUrl]);

  const toggleExpand = (node: FolderFileNode): void => {
    if (!node.isFolder || !node.hasChildren) return;
    const isOpen = expandedUrls.has(node.serverRelativeUrl);
    if (!isOpen && node.children.length === 0) {
      loadChildren(node).catch((e) => console.error('[SmartPermissions] loadChildren failed:', e));
    }
    setExpandedUrls((prev) => {
      const next = new Set(prev);
      if (next.has(node.serverRelativeUrl)) { next.delete(node.serverRelativeUrl); } else { next.add(node.serverRelativeUrl); }
      return next;
    });
  };

  // Expands the tree down to `itemUrl` (loading each folder on the way), then selects it. Used
  // by search results and shared links; filters are cleared so the target can't be hidden.
  const revealPath = async (itemUrl: string, libraryUrl: string): Promise<void> => {
    const lib = libraryUrl.replace(/\/+$/, '');
    if (itemUrl.toLowerCase().indexOf(lib.toLowerCase() + '/') !== 0) return;
    const generation = loadGenerationRef.current;
    const segments = itemUrl.substring(lib.length + 1).split('/').filter(Boolean);
    setShowUniqueOnly(false);
    setFilterExternalOnly(false);

    let level = rootNodesRef.current;
    let currentUrl = lib;
    let target: FolderFileNode | undefined;
    const toExpand: string[] = [];
    for (let i = 0; i < segments.length; i++) {
      currentUrl = `${currentUrl}/${segments[i]}`;
      const node = level.find((n) => n.serverRelativeUrl.toLowerCase() === currentUrl.toLowerCase());
      if (!node) return; // renamed, moved or deleted since the link was made
      if (i === segments.length - 1) { target = node; break; }
      if (node.children.length === 0 && node.hasChildren) await loadChildren(node);
      if (loadGenerationRef.current !== generation) return; // the user switched libraries meanwhile
      toExpand.push(node.serverRelativeUrl);
      level = node.children;
    }
    if (!target) return;
    const found = target;
    setExpandedUrls((prev) => {
      const next = new Set(Array.from(prev));
      toExpand.forEach((u) => next.add(u));
      return next;
    });
    setFocusedUrl(found.serverRelativeUrl);
    handleSelectNode(found).catch((e) => console.error('[SmartPermissions] reveal select failed:', e));
    window.requestAnimationFrame(() => nodeRefs.current.get(found.serverRelativeUrl)?.scrollIntoView?.({ block: 'nearest' }));
  };

  const runSearch = async (): Promise<void> => {
    const term = searchTerm.trim();
    if (!term || !selectedLibrary) return;
    setSearching(true);
    setSearchError('');
    setSearchResults(null);
    try {
      const result = await sp.searchLibrary(siteUrl.trim(), selectedLibrary, term, SEARCH_LIMIT, abortRef.current?.signal);
      setSearchResults(result.items);
      setSearchCapped(result.capped);
    } catch {
      setSearchError(strings.SearchError);
    } finally {
      setSearching(false);
    }
  };

  const handleCopyLink = (node: FolderFileNode): void => {
    try {
      const url = new URL(window.location.href);
      url.searchParams.set('spsp_site', siteUrl.trim());
      url.searchParams.set('spsp_item', node.serverRelativeUrl);
      navigator.clipboard.writeText(url.toString())
        .then(() => {
          setLinkCopied(true);
          window.setTimeout(() => setLinkCopied(false), 1500);
        })
        .catch(() => { /* clipboard blocked */ });
    } catch { /* clipboard or URL unavailable */ }
  };

  const handleRowClick = (node: FolderFileNode): void => {
    setFocusedUrl(node.serverRelativeUrl);
    if (node.isFolder && node.hasChildren && !expandedUrls.has(node.serverRelativeUrl)) toggleExpand(node);
    handleSelectNode(node).catch((e) => console.error('[SmartPermissions] handleSelectNode failed:', e));
  };

  const focusNode = (node: FolderFileNode | undefined): void => {
    if (!node) return;
    setFocusedUrl(node.serverRelativeUrl);
    nodeRefs.current.get(node.serverRelativeUrl)?.focus();
  };

  const handleTreeKeyDown = (e: React.KeyboardEvent): void => {
    const visible = flattenVisible;
    if (visible.length === 0) return;
    const idx = visible.findIndex((n) => n.serverRelativeUrl === focusedUrl);
    const current = idx >= 0 ? visible[idx] : visible[0];

    switch (e.key) {
      case 'ArrowDown':
        focusNode(visible[Math.min(idx < 0 ? 0 : idx + 1, visible.length - 1)]);
        break;
      case 'ArrowUp':
        focusNode(visible[Math.max(idx - 1, 0)]);
        break;
      case 'ArrowRight':
        if (current.isFolder && current.hasChildren && !expandedUrls.has(current.serverRelativeUrl)) {
          toggleExpand(current);
        } else if (current.isFolder && expandedUrls.has(current.serverRelativeUrl) && idx + 1 < visible.length) {
          focusNode(visible[idx + 1]);
        }
        break;
      case 'ArrowLeft':
        if (current.isFolder && expandedUrls.has(current.serverRelativeUrl)) {
          toggleExpand(current);
        } else if (current.parent) {
          focusNode(current.parent);
        }
        break;
      case 'Home':
        focusNode(visible[0]);
        break;
      case 'End':
        focusNode(visible[visible.length - 1]);
        break;
      case 'Enter':
      case ' ':
        handleRowClick(current);
        break;
      default:
        return; // don't preventDefault on unhandled keys
    }
    e.preventDefault();
  };

  // Background scan: checks only unique-permission nodes (inherited ones are skipped — no API
  // call needed). Uses one direct RoleAssignments fetch per node instead of two calls.
  // `generation` is the loadLibrary/loadChildren generation active when this scan was
  // started — if the user has since switched libraries, results are discarded instead
  // of being applied to whatever is now on screen.
  const scanExternalUsers = (nodes: FolderFileNode[], generation: number): void => {
    const uniqueNodes = nodes.filter((n) => n.hasUniquePermissions);
    if (!uniqueNodes.length) return;
    const tasks = uniqueNodes.map((node) => async (): Promise<undefined> => {
      if (abortRef.current?.signal.aborted || loadGenerationRef.current !== generation) return undefined;
      const hasExt = await sp.scanNodeForExternalUsers(siteUrl.trim(), node, libSignal());
      if (loadGenerationRef.current !== generation) return undefined;
      if (hasExt === 'denied') {
        setPermissionsDenied(true);
      } else if (hasExt) {
        node.hasExternalUsers = true;
        if (node.parent) propagateExternalBelow(node.parent);
        propagateExternalDown(node);  // mark already-loaded descendants that inherit
        setExternalAccessUrls((prev) => { const next = new Set(Array.from(prev)); next.add(node.serverRelativeUrl); return next; });
        touchTree();
      }
      return undefined;
    });
    sp.runConcurrent(tasks, sp.scanConcurrency).catch(() => { /* ignore — background scan */ });
  };

  // ── Expand groups helper ──────────────────────────────────────────────────

  // Read at call time, so a load that started before the checkbox was toggled still
  // honors the current setting instead of the one captured in its closure.
  const expandGroupsRef = React.useRef(expandGroups);
  expandGroupsRef.current = expandGroups;

  const withGroupExpansion = React.useCallback(async (users: UserPermissionInfo[]): Promise<UserPermissionInfo[]> => {
    const expandGroups = expandGroupsRef.current;
    // Fetch all group members in parallel, using a session cache to avoid repeat calls
    await Promise.all(
      users
        .filter((u) => expandGroups && (u.principalType === 'SharePointGroup' || u.principalType === 'SecurityGroup'))
        .map(async (u) => {
          const key = u.loginName || u.displayName;
          if (!groupMemberCacheRef.current.has(key)) {
            try {
              const members = await sp.getGroupMembers(
                siteUrl.trim(),
                u.displayName,
                u.loginName,
                u.principalType,
                abortRef.current?.signal,
                u.groupId,
              );
              groupMemberCacheRef.current.set(key, members);
            } catch {
              // One group that can't be expanded (e.g. the Graph permission isn't approved
              // yet) must not hide the whole permissions list — show the group unexpanded.
              // Not cached, so it is retried once the cause is fixed.
            }
          }
        }),
    );

    const expanded: UserPermissionInfo[] = [];
    for (const u of users) {
      expanded.push(u);
      if (expandGroups && (u.principalType === 'SharePointGroup' || u.principalType === 'SecurityGroup')) {
        const key = u.loginName || u.displayName;
        const members = groupMemberCacheRef.current.get(key) ?? [];
        members.forEach((m) => expanded.push({ ...m, roles: [...u.roles] }));
      }
    }
    return expanded;
  }, [siteUrl]);

  // ── Select node ──────────────────────────────────────────────────────────

  const handleSelectNode = async (node: FolderFileNode): Promise<void> => {
    // Rapid clicks start overlapping loads; only the latest selection may write results.
    const mySelection = ++selectionRef.current;
    const isCurrentSelection = (): boolean => selectionRef.current === mySelection;
    const keepParentPerms = showParentPerms;
    setSelectedNode(node);
    setNodeLoading(true);
    setNodePerms([]);
    setNodeHasUnique(false);
    setNodeError('');
    setMyPermLevel('');
    setParentPerms(null);
    setParentPermsName('');
    setParentPermsError('');
    setParentPermsLoading(false); // a superseded parent fetch no longer clears this itself
    rawNodePermsRef.current = [];
    rawParentPermsRef.current = null;

    try {
      const { hasUnique, users, permissionDenied } = await sp.getItemPermissions(
        siteUrl.trim(),
        node,
        abortRef.current?.signal,
      );
      if (!isCurrentSelection()) return;
      // Per node: a denial on one item used to hide the group-expansion and
      // parent-permissions controls for every other item until the library reloaded.
      setPermissionsDenied(permissionDenied);
      if (permissionDenied) {
        sp.getEffectivePermissions(siteUrl.trim(), node, abortRef.current?.signal)
          .then(setMyPermLevel)
          .catch(() => {});
      }
      rawNodePermsRef.current = users;
      if (users.some(isExternalUser)) {
        setExternalAccessUrls((prev) => {
          const next = new Set(Array.from(prev));
          next.add(node.serverRelativeUrl);
          return next;
        });
      }
      const resolvedHasUnique = permissionDenied ? (node.hasUniquePermissions ?? false) : hasUnique;
      setNodeHasUnique(resolvedHasUnique);
      const expandedUsers = await withGroupExpansion(users);
      if (!isCurrentSelection()) return;
      setNodePerms(expandedUsers);
      if (!resolvedHasUnique && keepParentPerms) {
        handleShowParentPerms(node).catch((e) => console.error('[SmartPermissions] handleShowParentPerms failed:', e));
      }
    } catch (err: any) {
      if (isCurrentSelection()) setNodeError(err?.message ?? String(err));
    } finally {
      if (isCurrentSelection()) setNodeLoading(false);
    }
  };

  React.useEffect(() => {
    if (!selectedNode) return;
    // A slow expansion for the node that was selected when the box was toggled must not
    // overwrite the table of a node selected since.
    const selection = selectionRef.current;
    const isCurrentSelection = (): boolean => selectionRef.current === selection;
    // Re-expand node permissions (only relevant when the node has unique permissions).
    if (rawNodePermsRef.current.length > 0) {
      setNodeLoading(true);
      setNodePerms([]);
      setNodeError('');
      withGroupExpansion(rawNodePermsRef.current)
        .then((expanded) => {
          if (!isCurrentSelection()) return;
          setNodePerms(expanded);
          setNodeLoading(false);
        })
        .catch((e: any) => {
          if (!isCurrentSelection()) return;
          setNodeError(e?.message ?? String(e));
          setNodeLoading(false);
        });
    }
    // Always re-expand parent permissions — inherited items rely solely on this path.
    if (showParentPerms && rawParentPermsRef.current !== null) {
      setParentPerms(null);
      withGroupExpansion(rawParentPermsRef.current)
        .then((expanded) => { if (isCurrentSelection()) setParentPerms(expanded); })
        .catch((e: any) => { if (isCurrentSelection()) setParentPermsError(e?.message ?? String(e)); });
    }
  }, [expandGroups]);

  React.useEffect(() => {
    if (!permissionsDenied || !siteUrl) return;
    sp.getSiteOwners(siteUrl.trim()).then(setSiteOwners).catch(() => {});
  }, [permissionsDenied, siteUrl]);

  // ── Show parent permissions ──────────────────────────────────────────────

  const handleShowParentPerms = async (nodeOverride?: FolderFileNode): Promise<void> => {
    const target = nodeOverride ?? selectedNode;
    if (!target) return;
    // Only the latest selection may write results: a slower fetch for a node clicked
    // earlier must not put its parent's permissions under the current node.
    const selection = selectionRef.current;
    const isCurrentSelection = (): boolean => selectionRef.current === selection;
    setParentPermsLoading(true);
    setParentPermsError('');
    try {
      const result = await sp.getParentPermissions(
        siteUrl.trim(),
        target.serverRelativeUrl,
        abortRef.current?.signal,
      );
      if (!isCurrentSelection()) return;
      if (result) {
        rawParentPermsRef.current = result.users;
        setParentPermsName(result.name);
        const expandedParent = await withGroupExpansion(result.users);
        if (!isCurrentSelection()) return;
        setParentPerms(expandedParent);
      } else {
        rawParentPermsRef.current = [];
        setParentPerms([]);
        setParentPermsName('');
      }
    } catch (err: any) {
      if (isCurrentSelection()) setParentPermsError(err?.message ?? String(err));
    } finally {
      if (isCurrentSelection()) setParentPermsLoading(false);
    }
  };

  const handleParentPermsCheckbox = (_: unknown, d: { checked: boolean | 'mixed' }): void => {
    const checked = !!d.checked;
    setShowParentPerms(checked);
    if (checked) {
      setParentPerms(null);
      setParentPermsName('');
      setParentPermsError('');
      handleShowParentPerms().catch((e) => console.error('[SmartPermissions] handleShowParentPerms failed:', e));
    } else {
      setParentPerms(null);
      setParentPermsName('');
      setParentPermsError('');
    }
  };

  // Auto-connect on mount. Cleanup aborts in-flight work on unmount (e.g. the
  // user navigates away from Explorer) — without this, background scans kept
  // running and calling setState on an unmounted component.
  React.useEffect(() => {
    handleConnect().catch((e) => console.error('[SmartPermissions] handleConnect failed:', e));
    return () => {
      loadGenerationRef.current++; // invalidate any in-flight generation-guarded callbacks
      abortRef.current?.abort();
      libAbortRef.current?.abort();
    };
  }, []);

  // Computed once per render instead of re-filtering nodePerms up to 3× in the
  // permission panel below (each call re-filters the same, potentially large,
  // expanded-group list).
  const filteredNodePerms = React.useMemo(
    () => applyPermFilters(nodePerms, excludeLimitedAccess, filterExternalOnly, excludeSharingLinks),
    [nodePerms, excludeLimitedAccess, filterExternalOnly, excludeSharingLinks],
  );

  // ── Render ────────────────────────────────────────────────────────────────

  return (
    <div className={styles.root} ref={rootRef}>
      {/* Header */}
      <div className={styles.header}>
        <Button
          appearance="subtle"
          icon={<ArrowLeft24Regular />}
          onClick={onBack}
          disabled={isConnecting}
          aria-label={strings.BackToHomeLabel}
        >
          {strings.BackButton}
        </Button>
        <Title3>{strings.ExplorerCardTitle}</Title3>
      </div>

      {connectError && (
        <MessageBar intent="error" style={{ marginBottom: tokens.spacingVerticalM }}>
          <MessageBarBody>{connectError}</MessageBarBody>
          <MessageBarActions>
            <Button
              size="small"
              onClick={() => { handleConnect().catch((e) => console.error('[SmartPermissions] retry connect failed:', e)); }}
            >
              {strings.RetryButton}
            </Button>
          </MessageBarActions>
        </MessageBar>
      )}
      {connectStatus && !connectError && (
        <Body1
          role="status"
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

      {isConnected && (
        <>
          {libraries.length === 0 && (
            <MessageBar intent="info" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>{strings.NoLibrariesFoundStatus}</MessageBarBody>
            </MessageBar>
          )}

          {/* Library picker */}
          <div style={{ marginBottom: tokens.spacingVerticalM }}>
            <Field label={strings.LibraryFieldLabel}>
              <Select
                value={selectedLibrary}
                onChange={handleLibraryChange}
                style={{ maxWidth: '400px' }}
              >
                {libraries.map((lib) => (
                  <option key={lib.serverRelativeUrl} value={lib.serverRelativeUrl}>
                    {lib.noCrawl ? formatString(strings.HiddenFromSearchSuffix, lib.title) : lib.title}
                  </option>
                ))}
              </Select>
            </Field>
          </div>

          {/* Find a file or folder by name in the selected library */}
          <div style={{ marginBottom: tokens.spacingVerticalM }}>
            <div style={{ display: 'flex', gap: tokens.spacingHorizontalS, flexWrap: 'wrap', alignItems: 'center' }}>
              <Input
                value={searchTerm}
                onChange={(_, d) => setSearchTerm(d.value)}
                onKeyDown={(e) => { if (e.key === 'Enter') { runSearch().catch(() => { /* reported in the UI */ }); } }}
                placeholder={strings.SearchLibraryPlaceholder}
                aria-label={strings.SearchLibraryPlaceholder}
                contentBefore={<Search16Regular aria-hidden="true" />}
                style={{ minWidth: '200px', flexGrow: 1, maxWidth: '400px' }}
              />
              <Button
                appearance="secondary"
                disabled={searching || !searchTerm.trim() || !selectedLibrary}
                onClick={() => { runSearch().catch(() => { /* reported in the UI */ }); }}
              >
                {strings.SearchButton}
              </Button>
              {searching && <Spinner size="tiny" aria-label={strings.LoadingLabel} />}
            </div>
            {searchError && (
              <MessageBar intent="warning" style={{ marginTop: tokens.spacingVerticalS }}>
                <MessageBarBody>{searchError}</MessageBarBody>
              </MessageBar>
            )}
            {searchResults && searchResults.length === 0 && (
              <Body1 role="status" style={{ display: 'block', marginTop: tokens.spacingVerticalS, color: tokens.colorNeutralForeground3 }}>
                {strings.SearchNoResults}
              </Body1>
            )}
            {searchResults && searchResults.length > 0 && (
              <div
                role="list"
                aria-label={strings.SearchResultsLabel}
                style={{ marginTop: tokens.spacingVerticalS, maxHeight: '200px', overflowY: 'auto' }}
              >
                {searchResults.map((r) => (
                  <div key={r.serverRelativeUrl} role="listitem" style={{ display: 'flex', alignItems: 'center', gap: tokens.spacingHorizontalS }}>
                    <Button
                      appearance="transparent"
                      size="small"
                      icon={r.isFolder ? <Folder24Regular style={{ fontSize: '16px' }} /> : <Document24Regular style={{ fontSize: '16px' }} />}
                      title={r.serverRelativeUrl}
                      onClick={() => { revealPath(r.serverRelativeUrl, selectedLibrary).catch((e) => console.error('[SmartPermissions] reveal failed:', e)); }}
                    >
                      {r.name}
                    </Button>
                    <Text size={100} style={{ color: tokens.colorNeutralForeground3, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {r.serverRelativeUrl.substring(0, r.serverRelativeUrl.lastIndexOf('/')) || '/'}
                    </Text>
                  </div>
                ))}
                {searchCapped && (
                  <Text role="status" size={100} style={{ display: 'block', color: tokens.colorNeutralForeground3 }}>
                    {formatString(strings.SearchResultsCapped, SEARCH_LIMIT)}
                  </Text>
                )}
              </div>
            )}
          </div>

          {/* Toggles + icon legend */}
          <div style={{ marginBottom: tokens.spacingVerticalM, display: 'flex', flexDirection: 'column', gap: tokens.spacingVerticalXS }}>
            <div style={{ display: 'flex', gap: tokens.spacingHorizontalS, flexWrap: 'wrap' }}>
              <ToggleButton
                size="small"
                checked={showUniqueOnly}
                onClick={() => setShowUniqueOnly((prev) => !prev)}
                icon={<Filter16Regular />}
              >
                {strings.UniquePermissionsOnlyToggle}
              </ToggleButton>
              <ToggleButton
                size="small"
                checked={filterExternalOnly}
                onClick={() => setFilterExternalOnly((prev) => !prev)}
                icon={<PersonWarning16Regular />}
              >
                {strings.ExternalUsersOnlyToggle}
              </ToggleButton>
            </div>
            <div style={{ display: 'flex', alignItems: 'center', gap: tokens.spacingHorizontalL, flexWrap: 'wrap' }}>
              <Text size={100} style={{ color: tokens.colorNeutralForeground3 }}>{strings.LegendLabel}</Text>
              <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <Badge appearance="filled" color="warning" size="small">{strings.UniqueBadge}</Badge>
                <Text size={100} style={{ color: tokens.colorNeutralForeground3 }}>{strings.LegendItemHasUnique}</Text>
              </span>
              <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <ArrowCircleDown16Regular aria-hidden="true" style={{ color: tokens.colorNeutralForeground3 }} />
                <Text size={100} style={{ color: tokens.colorNeutralForeground3 }}>{strings.LegendContainsUniqueBelow}</Text>
              </span>
              <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <ArrowTriangleDown aria-hidden="true" style={{ color: tokens.colorNeutralForeground3 }} />
                <Text size={100} style={{ color: tokens.colorNeutralForeground3 }}>{strings.LegendContainsExternalBelow}</Text>
              </span>
              <span style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <PersonWarning16Regular aria-hidden="true" style={{ color: tokens.colorPaletteRedForeground1 }} />
                <Text size={100} style={{ color: tokens.colorNeutralForeground3 }}>{strings.LegendExternalOnItem}</Text>
              </span>
            </div>
          </div>

          {permissionsDenied && (
            <MessageBar intent="info" style={{ marginBottom: tokens.spacingVerticalM }}>
              <MessageBarBody>
                <strong>{strings.ViewingWithMemberAccessTitle}</strong> {strings.ViewingWithMemberAccessDesc1}{' '}
                <strong>{strings.ManagePermissionsWord}</strong> {strings.ViewingWithMemberAccessDesc2}{' '}
                <strong>{strings.UserAccessWord}</strong> {strings.ViewingWithMemberAccessDesc3}
                <SiteOwnersLinks owners={siteOwners} />
              </MessageBarBody>
            </MessageBar>
          )}

          <div className={`${styles.twoCol}${narrow ? ` ${styles.twoColNarrow}` : ''}`}>
            {/* Tree panel */}
            <div className={`${styles.treePanel}${narrow ? ` ${styles.treePanelNarrow}` : ''}`}>
              {treeStatus && (
                <Body1 role="status" style={{ color: tokens.colorNeutralForeground3 }}>
                  {treeStatus}
                </Body1>
              )}
              <div
                role="tree"
                aria-label={strings.FoldersAndFilesLabel}
                onKeyDown={handleTreeKeyDown}
                onFocus={() => { treeHadFocusRef.current = true; }}
                onBlur={(e) => {
                  // Only a move to a real element outside the tree counts as leaving it; a row
                  // being removed from the DOM has no relatedTarget and must not clear this.
                  const next = e.relatedTarget as Node | null;
                  if (next && !e.currentTarget.contains(next)) treeHadFocusRef.current = false;
                }}
              >
              {visibleRoots
                .map((node, index) => (
                  <TreeNode
                    key={node.serverRelativeUrl}
                    node={node}
                    posInSet={index + 1}
                    setSize={visibleRoots.length}
                    depth={0}
                    selectedUrl={selectedNode?.serverRelativeUrl ?? ''}
                    focusedUrl={focusedUrl}
                    expandedUrls={expandedUrls}
                    onRowClick={handleRowClick}
                    onToggle={toggleExpand}
                    registerRef={registerNodeRef}
                    showUniqueOnly={showUniqueOnly}
                    filterExternalOnly={filterExternalOnly}
                    externalAccessUrls={externalAccessUrls}
                    structureVersion={structureVersion}
                  />
                ))}
              </div>
            </div>

            {/* Permissions panel */}
            <div className={`${styles.permPanel}${narrow ? ` ${styles.permPanelNarrow}` : ''}`}>
              {!selectedNode && (
                <Body1 style={{ color: tokens.colorNeutralForeground3 }}>
                  {strings.SelectFolderOrFilePrompt}
                </Body1>
              )}

              {selectedNode && (
                <>
                  {/* Item name + badge */}
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: tokens.spacingHorizontalS,
                      marginBottom: tokens.spacingVerticalM,
                      flexWrap: 'wrap',
                    }}
                  >
                    <Text weight="semibold">{selectedNode.name}</Text>
                    {nodeHasUnique ? (
                      <Badge appearance="filled" color="warning">{strings.UniquePermissionsBadge}</Badge>
                    ) : !nodeLoading && !nodeError ? (
                      <Badge appearance="filled" color="informative">{strings.InheritedBadge}</Badge>
                    ) : null}
                    {!selectedNode.isLibraryRoot && (
                      <Button
                        appearance="subtle"
                        size="small"
                        icon={<Copy16Regular />}
                        onClick={() => handleCopyLink(selectedNode)}
                      >
                        {linkCopied ? strings.LinkCopied : strings.CopyLinkButton}
                      </Button>
                    )}
                  </div>

                  {/* Options — always at top */}
                  <div className={styles.optionsBar}>
                    {!permissionsDenied && (
                      <Checkbox
                        label={strings.ExpandGroupMembersLabel}
                        checked={expandGroups}
                        onChange={(_, d) => setExpandGroups(!!d.checked)}
                      />
                    )}
                    {!permissionsDenied && !nodeLoading && !nodeError && !nodeHasUnique && (
                      <Checkbox
                        label={strings.ShowParentPermissionsLabel}
                        checked={showParentPerms}
                        onChange={handleParentPermsCheckbox}
                      />
                    )}
                  </div>

                  {nodeLoading && <Spinner size="small" aria-label={strings.LoadingLabel} />}

                  {nodeError && (
                    <MessageBar intent="error">
                      <MessageBarBody>{nodeError}</MessageBarBody>
                    </MessageBar>
                  )}

                  {/* Inherited banner */}
                  {!nodeLoading && !nodeError && !nodeHasUnique && (
                    <>
                      <div className={styles.inheritedBanner}>
                        <Link16Regular style={{ flexShrink: 0, color: tokens.colorBrandForeground1 }} />
                        <Body1>{strings.InheritsFromParentText}</Body1>
                      </div>
                      {permissionsDenied && myPermLevel && (
                        <MessageBar intent="success" style={{ marginTop: tokens.spacingVerticalS }}>
                          <MessageBarBody>
                            <strong>{strings.YourAccessLabel}</strong> {myPermLevel}
                          </MessageBarBody>
                        </MessageBar>
                      )}
                    </>
                  )}

                  {/* Unique permissions table */}
                  {!nodeLoading && !nodeError && nodeHasUnique && (
                    permissionsDenied && filteredNodePerms.length === 0
                      ? (
                        <>
                          {myPermLevel && (
                            <MessageBar intent="success" style={{ marginBottom: tokens.spacingVerticalS }}>
                              <MessageBarBody>
                                <strong>{strings.YourAccessLabel}</strong> {myPermLevel}
                              </MessageBarBody>
                            </MessageBar>
                          )}
                          <Body1 style={{ color: tokens.colorNeutralForeground3 }}>
                            {strings.PermissionsNotVisibleNodeText}
                          </Body1>
                        </>
                      )
                      : filteredNodePerms.length === 0 && filterExternalOnly
                        ? (
                          <Body1 style={{ color: tokens.colorNeutralForeground3 }}>
                            {strings.NoExternalUsersDirectAccessText}
                          </Body1>
                        ) : (
                          <PermTable
                            users={filteredNodePerms}
                            onCheckAccess={onNavigateToUserAccess}
                          />
                        )
                  )}

                  {/* Parent permissions */}
                  {!nodeLoading && !nodeError && !nodeHasUnique && showParentPerms && (
                    <>
                      {parentPermsLoading && (
                        <Spinner size="small" aria-label={strings.LoadingLabel} style={{ marginTop: tokens.spacingVerticalS }} />
                      )}
                      {parentPermsError && (
                        <MessageBar intent="error" style={{ marginTop: tokens.spacingVerticalS }}>
                          <MessageBarBody>{parentPermsError}</MessageBarBody>
                        </MessageBar>
                      )}
                      {!parentPermsLoading && !parentPermsError && parentPerms && (
                        <>
                          <Text
                            size={200}
                            style={{
                              color: tokens.colorNeutralForeground3,
                              marginBottom: tokens.spacingVerticalS,
                              display: 'block',
                            }}
                          >
                            {strings.InheritedFromLabel} <strong>{parentPermsName}</strong>
                          </Text>
                          {parentPerms.length === 0 ? (
                            <Body1 style={{ color: tokens.colorNeutralForeground3 }}>
                              {permissionsDenied
                                ? strings.ParentPermissionsNotVisibleText
                                : strings.NoPermissionsFoundOnParentText}
                            </Body1>
                          ) : (
                            <PermTable
                              users={applyPermFilters(parentPerms, excludeLimitedAccess, filterExternalOnly, excludeSharingLinks)}
                              onCheckAccess={onNavigateToUserAccess}
                            />
                          )}
                        </>
                      )}
                    </>
                  )}
                </>
              )}
            </div>
          </div>
        </>
      )}
    </div>
  );
};
