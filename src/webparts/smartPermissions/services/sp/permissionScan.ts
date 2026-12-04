import {
  UserPermissionInfo, PermissionEntry, ReportOptions, ReportScope, ObjectType, ScanProgress,
} from '../../models/models';
import {
  SpApiClient, TaskQueue, Semaphore, valueArray, isPermissionDenied, isSystemLibrary, isLibraryTemplate,
  folderApi, fileApi, listApi, toPermissionInfoList, isSystemFolder,
} from './spCore';
import { getAllSites } from './siteDiscovery';
import { getGroupMembers } from './groups';

// ── Permissions Report scan ──────────────────────────────────────────────────

/**
 * Sentinel for "this container's permissions could not be read". Compared by reference:
 * anything inheriting it is flagged incomplete instead of being reported as having no
 * access (or as having a more distant ancestor's permissions). Never mutated.
 */
const UNKNOWN_PERMS: UserPermissionInfo[] = [];

export async function scanPermissions(client: SpApiClient, 
    options: ReportOptions,
    onProgress: (progress: ScanProgress) => void,
    signal?: AbortSignal,
    onEntry?: (entry: PermissionEntry) => void,
  ): Promise<{
    entries: PermissionEntry[];
    groupPermissionDenied: boolean;
    roleAssignmentsDenied: boolean;
    deniedPaths: string[];
    throttleAborted: boolean;
    sitesTotal: number;
    sitesScanned: number;
  }> {
    const entries: PermissionEntry[] = [];
    const flags: ScanFlags = {
      groupPermissionDenied: false,
      roleAssignmentsDenied: false,
      deniedPaths: [],
      throttleAborted: false,
      memberCache: new Map<string, UserPermissionInfo[]>(),
      // Every request of the scan goes through this, so the parallelism added at each level
      // of the folder walk still never exceeds the user's concurrency setting in total.
      limiter: new Semaphore(client.scanConcurrency),
    };
    const emit0 = (message: string): void =>
      onProgress({ message, scanned: entries.length, libsDone: 0, libsTotal: 0 });
    let sitesTotal = 0;
    let sitesScanned = 0;

    if (options.allSites) {
      emit0('Discovering site collections…');
      const sites = await getAllSites(client, options.siteUrl, signal);
      sitesTotal = sites.length;
      for (const site of sites) {
        if (signal?.aborted) break;
        // Sustained throttling has tripped the client's breaker: every further
        // request would fail anyway, and continuing to send them is what keeps
        // the tenant throttled. Stop and let the caller report partial results.
        if (client.isCircuitOpen) {
          flags.throttleAborted = true;
          break;
        }
        emit0(`Scanning: ${site.title}`);
        await scanSiteTree(client, site.url, options, entries, onProgress, signal, onEntry, flags);
        sitesScanned++;
      }
    } else {
      sitesTotal = 1;
      await scanSiteTree(client, options.siteUrl, options, entries, onProgress, signal, onEntry, flags);
      sitesScanned = 1;
    }

    return {
      entries,
      groupPermissionDenied: flags.groupPermissionDenied,
      roleAssignmentsDenied: flags.roleAssignmentsDenied,
      deniedPaths: flags.deniedPaths,
      throttleAborted: flags.throttleAborted,
      sitesTotal,
      sitesScanned,
    };
  }

  interface ScanFlags {
    groupPermissionDenied: boolean;
    roleAssignmentsDenied: boolean;
    deniedPaths: string[];
    /** Set when sustained throttling ended the scan before all sites were visited. */
    throttleAborted: boolean;
    /**
     * Expanded group members shared across the whole scan (all sites/subsites), so a
     * security group that appears on hundreds of sites is fetched once, not once per site.
     */
    memberCache?: Map<string, UserPermissionInfo[]>;
    /** Scan-wide cap on requests in flight (see scanPermissions). */
    limiter?: Semaphore;
  }

  // Runs one request through the scan's shared limiter, when there is one.
  function limited<T>(flags: ScanFlags | undefined, fn: () => Promise<T>): Promise<T> {
    return flags?.limiter ? flags.limiter.run(fn) : fn();
  }

  // Scans a web and, when includeSubsites is set, recurses depth-first into
  // its subwebs (each subweb re-fetches its own /webs).
async function scanSiteTree(client: SpApiClient,
    siteUrl: string,
    options: ReportOptions,
    entries: PermissionEntry[],
    onProgress: (progress: ScanProgress) => void,
    signal?: AbortSignal,
    onEntry?: (entry: PermissionEntry) => void,
    flags?: ScanFlags,
  ): Promise<void> {
    await scanSite(client, siteUrl, options, entries, onProgress, signal, onEntry, flags);
    if (!options.includeSubsites || signal?.aborted) return;

    let subwebs: any[] = [];
    try {
      subwebs = await client.getJsonPaged(
        `${siteUrl}/_api/web/webs?$select=Title,Url&$top=500`,
        signal,
      );
    } catch { return; /* no access to subwebs — skip silently */ }

    for (const web of subwebs) {
      if (signal?.aborted) break;
      if (!web.Url) continue;
      onProgress({ message: `Scanning subsite: ${web.Title ?? web.Url}`, scanned: entries.length, libsDone: 0, libsTotal: 0 });
      await scanSiteTree(client, web.Url, options, entries, onProgress, signal, onEntry, flags);
    }
  }

async function scanSite(client: SpApiClient, 
    siteUrl: string,
    options: ReportOptions,
    entries: PermissionEntry[],
    onProgress: (progress: ScanProgress) => void,
    signal?: AbortSignal,
    onEntry?: (entry: PermissionEntry) => void,
    flags?: ScanFlags,
  ): Promise<void> {
    const startIndex = entries.length;
    let libsDone = 0;
    let libsTotal = 0;
    const emit = (message: string): void =>
      onProgress({ message, scanned: entries.length, libsDone, libsTotal });

    // ── Site-level permissions ────────────────────────────────────────────
    emit(`Loading site permissions: ${siteUrl}`);
    let sitePerms: UserPermissionInfo[] = [];
    let siteEntryRef: PermissionEntry | undefined;

    try {
      const webData = await client.getJson(
        `${siteUrl}/_api/web` +
          `?$select=Title,Url,ServerRelativeUrl,HasUniqueRoleAssignments` +
          `&$expand=RoleAssignments/Member,RoleAssignments/RoleDefinitionBindings`, 0, signal
      );
      sitePerms = toPermissionInfoList(valueArray(webData.RoleAssignments));
      const siteEntry: PermissionEntry = {
        objectType: ObjectType.Site,
        name: webData.Title ?? siteUrl,
        serverRelativeUrl: webData.ServerRelativeUrl ?? '',
        siteUrl,
        // A subsite can inherit from its parent web; the root web always reports true.
        hasUniquePermissions: webData.HasUniqueRoleAssignments !== false,
        depth: 0,
        uniquePermissions: sitePerms,
      };
      entries.push(siteEntry);
      siteEntryRef = siteEntry;
      onEntry?.(siteEntry);
    } catch (err: any) {
      const denied = isPermissionDenied(err);
      if (denied && flags) {
        flags.roleAssignmentsDenied = true;
        flags.deniedPaths.push(siteUrl);
      }
      // Lists and items that inherit from the site get these unreadable permissions:
      // flag them as unknown rather than reporting them as having no access.
      sitePerms = UNKNOWN_PERMS;
      // Fallback: no role assignments, just record the site.
      try {
        const webData = await client.getJson(
          `${siteUrl}/_api/web?$select=Title,Url,ServerRelativeUrl`, 0, signal
        );
        const siteEntry: PermissionEntry = {
          objectType: ObjectType.Site,
          name: webData.Title ?? siteUrl,
          serverRelativeUrl: webData.ServerRelativeUrl ?? '',
          siteUrl,
          hasUniquePermissions: true,
          depth: 0,
          uniquePermissions: [],
          scanIncomplete: denied ? undefined : true,
        };
        entries.push(siteEntry);
        siteEntryRef = siteEntry; // so a later list-listing failure can still flag it
        onEntry?.(siteEntry);
      } catch { /* skip */ }
    }

    if (options.scope !== ReportScope.Site) {
      // ── Lists & libraries ─────────────────────────────────────────────────
      // All visible lists are included (generic lists carry permissions too);
      // only library-like templates are walked for folders/files. The query is
      // kept simple ($filter without deep $expand) so SPO applies it reliably.
      emit('Loading lists and libraries…');
      let libs: any[] = [];

      const filterClause = options.includeHidden
        ? ''
        : `$filter=${encodeURIComponent('Hidden eq false')}&`;

      try {
        libs = await client.getJsonPaged(
          `${siteUrl}/_api/web/lists?${filterClause}` +
            `$select=Title,BaseTemplate,HasUniqueRoleAssignments,NoCrawl,IsSiteAssetsLibrary,RootFolder/ServerRelativeUrl` +
            `&$expand=RootFolder&$top=500`,
          signal,
        );
      } catch (err: any) {
        // Not "this site has no lists" — the listing itself failed, so the site's
        // results are incomplete. Flag the site entry rather than reporting it as done.
        if (isPermissionDenied(err) && flags) {
          flags.roleAssignmentsDenied = true;
          flags.deniedPaths.push(siteUrl);
        }
        if (siteEntryRef) siteEntryRef.scanIncomplete = true;
      }

      if (!options.includeHidden) {
        libs = libs.filter((l: any) => !isSystemLibrary(l));
      }
      if (options.libraryUrls) {
        const allowed = new Set(options.libraryUrls);
        libs = libs.filter((l: any) => allowed.has(l.RootFolder?.ServerRelativeUrl ?? ''));
      }

      libsTotal = libs.length;
      emit('Starting scan…');

      // Lists are scanned concurrently (capped at scanConcurrency); each list
      // writes into its own local array so concurrent walks don't interleave
      // entries. Arrays are concatenated in original list order after the
      // drain, preserving the parent-before-child ordering the export relies
      // on. Within one library the folder walk stays a sequential DFS.
      const libResults: PermissionEntry[][] = libs.map(() => []);
      const queue = new TaskQueue(client.scanConcurrency);

      libs.forEach((lib: any, libIndex: number) => {
        queue.add(async () => {
          if (signal?.aborted) return;
          emit(`Scanning: ${lib.Title}`);
          const local = libResults[libIndex];
          const libUrl: string = lib.RootFolder?.ServerRelativeUrl ?? '';
          const isLib = isLibraryTemplate(lib.BaseTemplate ?? 0);

          let libPerms = sitePerms;
          // Inheriting from a site whose permissions couldn't be read.
          let libIncomplete = sitePerms === UNKNOWN_PERMS;
          if (lib.HasUniqueRoleAssignments && libUrl) {
            try {
              const raData = await limited(flags, () => client.getJson(
                `${listApi(siteUrl, libUrl)}/RoleAssignments` +
                  `?$expand=Member,RoleDefinitionBindings` +
                  `&$select=Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind`, 0, signal
              ));
              libPerms = toPermissionInfoList(valueArray(raData));
              libIncomplete = false; // its own ACL was read
            } catch (err: any) {
              // This list genuinely has unique permissions we couldn't read (denied or
              // transient) — don't present the site's permissions as its own.
              libIncomplete = true;
              // Its contents inherit these unreadable permissions: flag them as unknown
              // rather than reporting them as having no access.
              libPerms = UNKNOWN_PERMS;
              if (isPermissionDenied(err) && flags) {
                flags.roleAssignmentsDenied = true;
                flags.deniedPaths.push(new URL(siteUrl).origin + libUrl); // libUrl is server-relative
              }
            }
          }

          const libEntry: PermissionEntry = {
            objectType: isLib ? ObjectType.Library : ObjectType.List,
            name: lib.Title,
            serverRelativeUrl: libUrl,
            siteUrl,
            hasUniquePermissions: !!lib.HasUniqueRoleAssignments,
            depth: 1,
            uniquePermissions: libPerms,
            noCrawl: lib.NoCrawl ? true : undefined,
            scanIncomplete: libIncomplete || undefined,
          };
          local.push(libEntry);
          onEntry?.(libEntry);

          if (
            isLib && libUrl &&
            (options.scope === ReportScope.Folder || options.scope === ReportScope.Item)
          ) {
            try {
              await walkFolder(client,
                siteUrl,
                libUrl,
                2,
                1,
                options,
                local,
                libPerms,
                emit,
                signal,
                onEntry,
                flags,
              );
            } catch { /* partial results OK */ }
          }

          libsDone++;
          emit(`Scanned: ${lib.Title}`);
        });
      });

      await queue.drain();
      for (const arr of libResults) entries.push(...arr);
    }

    if (options.expandGroups && !signal?.aborted) {
      // memberCache: group → expanded UserPermissionInfo[] (avoids re-fetching the same group).
      // Scan-wide; SharePoint group names ("Members", "Owners") repeat across sites, so their
      // keys are prefixed with the site, while AAD groups are global and share one entry.
      const memberCache = flags?.memberCache ?? new Map<string, UserPermissionInfo[]>();
      // expandedCache: original perms array reference → expanded array reference.
      // Inherited entries share the SAME parentPerms object reference, so this eliminates
      // duplicate expanded arrays for the thousands of entries that inherit from the same source.
      const expandedCache = new Map<UserPermissionInfo[], UserPermissionInfo[]>();

      // Fetch every distinct group up front, concurrently (bounded by the scan concurrency),
      // instead of one at a time as the loop below meets it. The loop then mostly reads
      // the cache; a group that failed here is retried once there and flags its entry.
      const pendingGroups = new Map<string, UserPermissionInfo>();
      for (const entry of entries.slice(startIndex)) {
        for (const up of entry.uniquePermissions) {
          if (up.principalType !== 'SharePointGroup' && up.principalType !== 'SecurityGroup') continue;
          const groupKey = up.loginName || up.displayName;
          const cacheKey = up.principalType === 'SharePointGroup' ? `${siteUrl}|${groupKey}` : groupKey;
          if (!memberCache.has(cacheKey) && !pendingGroups.has(cacheKey)) pendingGroups.set(cacheKey, up);
        }
      }
      await client.runConcurrent(
        Array.from(pendingGroups, ([cacheKey, up]) => async (): Promise<undefined> => {
          if (signal?.aborted) return undefined;
          try {
            memberCache.set(
              cacheKey,
              await getGroupMembers(client, siteUrl, up.displayName, up.loginName, up.principalType, signal, up.groupId),
            );
          } catch (err: any) {
            if (err?.isGraphPermissionError) {
              // Won't change during this scan: remember it and show the one-time notice.
              if (flags) flags.groupPermissionDenied = true;
              memberCache.set(cacheKey, []);
            }
            // Any other failure stays uncached so the loop below retries it.
          }
          return undefined;
        }),
        client.scanConcurrency,
      );

      for (const entry of entries.slice(startIndex)) {
        if (signal?.aborted) break;

        if (expandedCache.has(entry.uniquePermissions)) {
          entry.uniquePermissions = expandedCache.get(entry.uniquePermissions)!;
          continue;
        }

        const originalRef = entry.uniquePermissions;
        const expanded: UserPermissionInfo[] = [];
        let expansionFailed = false;
        for (const up of originalRef) {
          expanded.push(up);
          if (up.principalType === 'SharePointGroup' || up.principalType === 'SecurityGroup') {
            const groupKey = up.loginName || up.displayName;
            const cacheKey = up.principalType === 'SharePointGroup' ? `${siteUrl}|${groupKey}` : groupKey;
            let members: UserPermissionInfo[];
            if (memberCache.has(cacheKey)) {
              members = memberCache.get(cacheKey)!;
            } else {
              let cacheResult = true;
              try {
                members = await getGroupMembers(client, siteUrl, up.displayName, up.loginName, up.principalType, signal, up.groupId);
              } catch (err: any) {
                members = [];
                if (err?.isGraphPermissionError) {
                  // Won't change during this scan: remember it and show the one-time notice.
                  if (flags) flags.groupPermissionDenied = true;
                } else {
                  // Transient or unknown failure: don't remember it as "no members" for the
                  // rest of the scan, and don't present this entry as fully expanded.
                  cacheResult = false;
                  expansionFailed = true;
                }
              }
              if (cacheResult) memberCache.set(cacheKey, members);
            }
            members.forEach((m) => expanded.push({ ...m, roles: [...up.roles], roleTypeKinds: up.roleTypeKinds, sourceGroup: up.displayName }));
          }
        }
        entry.uniquePermissions = expanded;
        if (expansionFailed) {
          entry.scanIncomplete = true;
        } else {
          expandedCache.set(originalRef, expanded);
        }
      }
    }
  }

async function walkFolder(client: SpApiClient, 
    siteUrl: string,
    folderUrl: string,
    depth: number,
    currentLevel: number,
    options: ReportOptions,
    results: PermissionEntry[],
    parentPerms: UserPermissionInfo[],
    onProgress: (msg: string) => void,
    signal?: AbortSignal,
    onEntry?: (entry: PermissionEntry) => void,
    flags?: ScanFlags,
  ): Promise<void> {
    if (signal?.aborted) return;

    const apiBase = folderApi(siteUrl, folderUrl);
    let subFolders: any[] = [];
    let files: any[] = [];
    let uniquePermsLoaded = false;

    const fetchEnriched = (): Promise<[any[], any[]]> =>
      Promise.all([
        limited(flags, () => client.getJsonPaged(
          `${apiBase}/Folders` +
            `?$select=Name,ServerRelativeUrl,ItemCount,ListItemAllFields/HasUniqueRoleAssignments` +
            `&$expand=ListItemAllFields&$top=2000`,
          signal,
        )),
        options.scope === ReportScope.Item
          ? limited(flags, () => client.getJsonPaged(
              `${apiBase}/Files` +
                `?$select=Name,ServerRelativeUrl,ListItemAllFields/HasUniqueRoleAssignments` +
                `&$expand=ListItemAllFields&$top=2000`,
              signal,
            ))
          : Promise.resolve([]),
      ]);

    try {
      [subFolders, files] = await fetchEnriched();
      uniquePermsLoaded = true;
    } catch {
      // Cancelled: don't retry, fall back, or flag the parent incomplete.
      if (signal?.aborted) return;
      // One retry of the enriched (unique-flags) query before giving up
      // richness — a single transient failure here previously dropped every
      // unique-permission flag for the whole subtree silently.
      try {
        [subFolders, files] = await fetchEnriched();
        uniquePermsLoaded = true;
      } catch {
        if (signal?.aborted) return;
        try {
          [subFolders, files] = await Promise.all([
            limited(flags, () => client.getJsonPaged(
              `${apiBase}/Folders?$select=Name,ServerRelativeUrl,ItemCount&$top=2000`,
              signal,
            )),
            options.scope === ReportScope.Item
              ? limited(flags, () => client.getJsonPaged(
                  `${apiBase}/Files?$select=Name,ServerRelativeUrl&$top=2000`,
                  signal,
                ))
              : Promise.resolve([]),
          ]);
        } catch {
          // The whole subtree below folderUrl was skipped: mark its parent entry
          // incomplete (it was pushed just before we recursed, so search from the end).
          for (let i = results.length - 1; i >= 0; i--) {
            if (results[i].serverRelativeUrl === folderUrl) {
              results[i].scanIncomplete = true;
              break;
            }
          }
          return;
        }
      }
    }
    // When the enriched query never succeeded, every entry below inherits the
    // parent's permissions as a best-effort fallback — flag them as
    // unknown/incomplete rather than presenting that as a confirmed result.
    // Also incomplete when the parent's own permissions were unreadable (UNKNOWN_PERMS).
    const branchIncomplete = !uniquePermsLoaded || parentPerms === UNKNOWN_PERMS;

    const visibleFolders = subFolders.filter((f: any) => !isSystemFolder(f.Name));

    // Read every unique item's ACL at this level concurrently instead of one at a time. The
    // requests go through the scan's shared limiter, so the total in flight still respects the
    // concurrency setting; results are consumed below in the original order, so the entries
    // (and their parent-before-child ordering) are unchanged.
    type AclResult = { perms: UserPermissionInfo[] } | { err: unknown };
    const readAcl = (itemApi: string): Promise<AclResult> =>
      limited(flags, () => client.getJson(
        `${itemApi}/ListItemAllFields/RoleAssignments` +
          `?$expand=Member,RoleDefinitionBindings` +
          `&$select=Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind`, 0, signal
      )).then(
        (raData): AclResult => ({ perms: toPermissionInfoList(valueArray(raData)) }),
        (err): AclResult => ({ err }),
      );
    const folderAcls = new Map<any, Promise<AclResult>>();
    const fileAcls = new Map<any, Promise<AclResult>>();
    if (uniquePermsLoaded) {
      for (const f of visibleFolders) {
        if (f.ListItemAllFields?.HasUniqueRoleAssignments) folderAcls.set(f, readAcl(folderApi(siteUrl, f.ServerRelativeUrl)));
      }
      if (options.scope === ReportScope.Item) {
        for (const f of files) {
          if (f.ListItemAllFields?.HasUniqueRoleAssignments) fileAcls.set(f, readAcl(fileApi(siteUrl, f.ServerRelativeUrl)));
        }
      }
    }

    for (const subfolder of visibleFolders) {
      if (signal?.aborted) break;

      let folderPerms = parentPerms;
      // What this entry displays. Differs from folderPerms (what children inherit
      // from) only when the ACL is unreadable: showing the parent's permissions as
      // this folder's own would be wrong.
      let entryPerms = parentPerms;
      let hasUnique = false;
      let folderIncomplete = branchIncomplete;

      const folderAcl = folderAcls.get(subfolder);
      if (folderAcl) {
        try {
          const acl = await folderAcl;
          if ('err' in acl) throw acl.err;
          folderPerms = acl.perms;
          entryPerms = folderPerms;
          hasUnique = true;
          // Its own ACL was read, so it is complete even below an unreadable parent
          // (this branch only runs when the unique-flags listing loaded).
          folderIncomplete = false;
        } catch (err: any) {
          // The listing already told us this folder has unique permissions; we just
          // can't read them. Report it as unique-but-unreadable instead of as
          // inherited with the parent's permissions.
          hasUnique = true;
          entryPerms = [];
          folderIncomplete = true;
          // Children inherit this folder's unreadable ACL, not its parent's.
          folderPerms = UNKNOWN_PERMS;
          if (isPermissionDenied(err) && flags) {
            flags.roleAssignmentsDenied = true;
            flags.deniedPaths.push(subfolder.ServerRelativeUrl);
          }
        }
      }

      const folderEntry: PermissionEntry = {
        objectType: ObjectType.Folder,
        name: subfolder.Name,
        serverRelativeUrl: subfolder.ServerRelativeUrl,
        siteUrl,
        hasUniquePermissions: hasUnique,
        depth,
        uniquePermissions: entryPerms,
        scanIncomplete: folderIncomplete || undefined,
      };
      results.push(folderEntry);
      onEntry?.(folderEntry);
      onProgress(subfolder.Name);

      const shouldRecurse =
        options.scope === ReportScope.Item || currentLevel < options.folderDepth;
      if (shouldRecurse) {
        try {
          await walkFolder(client, 
            siteUrl,
            subfolder.ServerRelativeUrl,
            depth + 1,
            currentLevel + 1,
            options,
            results,
            folderPerms,
            onProgress,
            signal,
            onEntry,
            flags,
          );
        } catch { /* continue */ }
      }
    }

    if (options.scope !== ReportScope.Item) return;

    for (const file of files) {
      if (signal?.aborted) break;

      let filePerms = parentPerms;
      let hasUnique = false;
      let fileIncomplete = branchIncomplete;

      const fileAcl = fileAcls.get(file);
      if (fileAcl) {
        try {
          const acl = await fileAcl;
          if ('err' in acl) throw acl.err;
          filePerms = acl.perms;
          hasUnique = true;
          fileIncomplete = false; // own ACL read; see the folder case above
        } catch (err: any) {
          // Known-unique but unreadable (see the folder case above).
          hasUnique = true;
          filePerms = [];
          fileIncomplete = true;
          if (isPermissionDenied(err) && flags) {
            flags.roleAssignmentsDenied = true;
            flags.deniedPaths.push(file.ServerRelativeUrl);
          }
        }
      }

      const fileEntry: PermissionEntry = {
        objectType: ObjectType.File,
        name: file.Name,
        serverRelativeUrl: file.ServerRelativeUrl,
        siteUrl,
        hasUniquePermissions: hasUnique,
        depth,
        uniquePermissions: filePerms,
        scanIncomplete: fileIncomplete || undefined,
      };
      results.push(fileEntry);
      onEntry?.(fileEntry);
      onProgress(file.Name);
    }
  }
