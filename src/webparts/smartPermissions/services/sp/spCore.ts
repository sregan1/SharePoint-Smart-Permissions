import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { UserPermissionInfo } from '../../models/models';

// Escape single-quotes in OData string literals (SQL-style doubling).
export function odata(s: string): string {
  return s.replace(/'/g, "''");
}

// Folders SharePoint creates and manages itself. They are skipped when walking
// a library so audits only show user content. Matching is case-insensitive.
// Any other folder — including user folders that merely start with "_"
// (e.g. "_Sales Manager") — is NOT filtered.
//   Forms     — library views/templates folder at the library root
//   _cts      — content type folders
//   _w, _t    — web preview and thumbnail folders in picture libraries
//   _private, _catalogs, _layouts — site-level system folders
//   _vti_*    — FrontPage/versioning folders (e.g. _vti_history)
const SYSTEM_FOLDER_NAMES = ['forms', '_cts', '_w', '_t', '_private', '_catalogs', '_layouts'];
export function isSystemFolder(name: string): boolean {
  const n = name.toLowerCase();
  return SYSTEM_FOLDER_NAMES.indexOf(n) !== -1 || n.indexOf('_vti_') === 0;
}

// API bases for a folder/file/list addressed by server-relative path. The
// *ByServerRelativePath(decodedUrl=...) forms plus URI-encoding handle names
// containing &, #, % and other characters that break the legacy
// GetFolderByServerRelativeUrl('...') form (& truncates the query string,
// # and % break URL parsing — items in such paths silently vanished).
export function folderApi(siteUrl: string, serverRelativeUrl: string): string {
  return `${siteUrl}/_api/web/GetFolderByServerRelativePath(decodedUrl='${encodeURIComponent(odata(serverRelativeUrl))}')`;
}
export function fileApi(siteUrl: string, serverRelativeUrl: string): string {
  return `${siteUrl}/_api/web/GetFileByServerRelativePath(decodedUrl='${encodeURIComponent(odata(serverRelativeUrl))}')`;
}
export function listApi(siteUrl: string, serverRelativeUrl: string): string {
  return `${siteUrl}/_api/web/GetListUsingPath(decodedUrl='${encodeURIComponent(odata(serverRelativeUrl))}')`;
}

// Counting semaphore: at most `max` callers are inside run() at once. A slot is held only for
// the duration of fn (a single request), never while waiting on other work, so it can be
// shared by parallel code at several levels without any risk of deadlock.
export class Semaphore {
  private active = 0;
  private readonly waiters: (() => void)[] = [];
  private readonly max: number;
  constructor(max: number) {
    this.max = Math.max(1, Math.floor(max) || 1);
  }

  private acquire(): Promise<void> {
    if (this.active < this.max) {
      this.active++;
      return Promise.resolve();
    }
    return new Promise<void>((resolve) => this.waiters.push(resolve));
  }

  private release(): void {
    const next = this.waiters.shift();
    if (next) next(); // hand the slot straight to the next waiter
    else this.active--;
  }

  public async run<T>(fn: () => Promise<T>): Promise<T> {
    await this.acquire();
    try {
      return await fn();
    } finally {
      this.release();
    }
  }
}

// Single shared work queue with a global concurrency cap. Unlike nested
// runConcurrent pools (which multiply: N workers each spawning N more per
// recursion level), tasks here can enqueue follow-up tasks — e.g. recursive
// folder walks — while total in-flight work stays capped at `concurrency`.
export class TaskQueue {
  private active = 0;
  private pending: (() => Promise<void>)[] = [];
  private idleResolvers: (() => void)[] = [];

  private readonly concurrency: number;

  constructor(concurrency: number) {
    // A NaN/0/negative cap would make pump() start nothing, so drain() would never resolve.
    this.concurrency = isFinite(concurrency) && concurrency >= 1 ? Math.floor(concurrency) : 1;
  }

  add(task: () => Promise<void>): void {
    this.pending.push(task);
    this.pump();
  }

  private pump(): void {
    while (this.active < this.concurrency && this.pending.length > 0) {
      const task = this.pending.shift()!;
      this.active++;
      const onDone = (): void => {
        this.active--;
        this.pump();
        if (this.active === 0 && this.pending.length === 0) {
          this.idleResolvers.splice(0).forEach((resolve) => resolve());
        }
      };
      // Individual task errors don't stop the queue.
      task().then(onDone, onDone);
    }
  }

  drain(): Promise<void> {
    if (this.active === 0 && this.pending.length === 0) return Promise.resolve();
    return new Promise((resolve) => this.idleResolvers.push(resolve));
  }
}

// Cancellation is an expected outcome, not a failure. Giving it the standard
// 'AbortError' name lets views tell a user cancel from a real error.
export function createAbortError(): Error {
  const err = new Error('Request aborted');
  err.name = 'AbortError';
  return err;
}

export function isAbortError(err: any): boolean {
  return err?.name === 'AbortError';
}

// Verbose diagnostic logging, opt-in via
// localStorage.setItem('smartPermissionsDebug', '1'). Used for output that is
// either too noisy for normal operation or carries PII (audited users' emails,
// logins, AAD object ids, group topology) that shouldn't sit in the console by
// default.
export function debugLog(...args: unknown[]): void {
  try {
    if (window.localStorage?.getItem('smartPermissionsDebug') === '1') {
      // eslint-disable-next-line no-console
      console.debug(...args);
    }
  } catch { /* localStorage unavailable (e.g. private browsing) */ }
}

export function isDebugEnabled(): boolean {
  try {
    return window.localStorage?.getItem('smartPermissionsDebug') === '1';
  } catch {
    return false;
  }
}

// Detect Graph API permission errors (HTTP 401/403 or well-known message patterns).
// Exported so views can use it without duplicating the detection logic.
export function isGraphPermissionError(err: any): boolean {
  const msg = String(err?.message ?? err ?? '').toLowerCase();
  return (
    err?.statusCode === 401 ||
    err?.statusCode === 403 ||
    msg.includes('forbidden') ||
    msg.includes('unauthorized') ||
    msg.includes('accessdenied') ||
    msg.includes('does not represent a site')
  );
}

// Map numeric SPO PrincipalType to label string.
export function principalTypeLabel(type: number): string {
  if (type === 4) return 'SecurityGroup';
  if (type === 8) return 'SharePointGroup';
  return 'User';
}

// Normalise role-definition-binding arrays: SPO REST returns a direct array
// with odata=nometadata; legacy verbose mode wraps it in { results: [] }.
export function rdbArray(bindings: any): any[] {
  if (Array.isArray(bindings)) return bindings;
  if (Array.isArray(bindings?.value)) return bindings.value;
  if (Array.isArray(bindings?.results)) return bindings.results;
  return [];
}

// Normalise top-level value arrays (same odata format issue).
export function valueArray(data: any): any[] {
  if (Array.isArray(data)) return data;
  if (Array.isArray(data?.value)) return data.value;
  if (Array.isArray(data?.results)) return data.results;
  return [];
}

// Extract the Azure AD object GUID from a SharePoint claims login name.
// M365 Groups:        c:0o.c|federateddirectoryclaimprovider|{GUID}
// M365 Group owners:  c:0o.c|federateddirectoryclaimprovider|{GUID}_o
// Security Groups:    c:0t.c|tenant|{GUID}  /  c:0p.c|s2s|{GUID}
// The _o suffix indicates the owners slice of an M365 group — requires /groups/{id}/owners.
export const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
export function extractAadGroupInfo(loginName: string): { id: string; isOwners: boolean } | null {
  let last = loginName.split('|').pop() ?? '';
  const isOwners = last.endsWith('_o');
  if (isOwners) last = last.slice(0, -2);
  return GUID_RE.test(last) ? { id: last, isOwners } : null;
}

// Returns true when an API error indicates the current user lacks read permission on
// role assignments (HTTP 403 Forbidden or 401 Unauthorized).
export function isPermissionDenied(err: any): boolean {
  if (err?.statusCode === 403 || err?.statusCode === 401) return true;
  const msg = String(err?.message ?? '');
  return msg.includes('HTTP 403') || msg.includes('HTTP 401');
}

// Translate an EffectiveBasePermissions {High, Low} bitmask to the highest matching
// SharePoint permission level name. SP REST returns High/Low as strings — callers
// must parseInt before passing in.
export function spBitmaskToLevel(high: number, low: number): string {
  void high; // High bits not needed for the levels we distinguish
  const lo = low >>> 0; // treat as unsigned 32-bit
  if (lo & 0x02000000 || lo & 0x40000000) return 'Full Control'; // ManagePermissions | ManageWeb
  if (lo & 0x00000800) {                                          // ManageLists
    // Edit and Design both include ManageLists; Design adds ApproveItems/customization.
    return lo & 0x00000010 || lo & 0x00080000 ? 'Design' : 'Edit';
  }
  if (lo & 0x00000004) return 'Contribute';                       // EditListItems
  if (lo & 0x00000001) return 'Read';                             // ViewListItems
  return 'Limited access';
}

// SharePoint RoleTypeKind values for the two auto-assigned system roles that
// carry no meaningful permission of their own: 1 = Guest ("Limited Access"),
// 7 = System ("Web-Only Limited Access"). Language-invariant — unlike Name,
// these don't change on localized tenants (DE "Eingeschränkter Zugriff", FR
// "Accès limité", ...). Falls back to the name check when RoleTypeKind wasn't
// requested/returned.
const SYSTEM_ROLE_TYPE_KINDS = new Set([1, 7]);

// Returns true for system-assigned pass-through roles that carry no meaningful permission
// of their own and should be hidden from all results ("Limited Access" and its web-scoped
// variant are both auto-assigned by SharePoint and are never explicitly granted).
//
// Checks RoleTypeKind AND the name, rather than only falling back to the name
// when RoleTypeKind is missing: some tenants return a RoleTypeKind for "Web-Only
// Limited Access" that isn't 1 or 7 (observed in production — see the report
// row this was fixed from), which previously let it slip through untouched
// since a numeric RoleTypeKind short-circuited the name check entirely.
export function isSystemRole(role: { Name?: string; RoleTypeKind?: number } | string): boolean {
  const roleTypeKind = typeof role === 'string' ? undefined : role.RoleTypeKind;
  if (typeof roleTypeKind === 'number' && SYSTEM_ROLE_TYPE_KINDS.has(roleTypeKind)) return true;
  const name = typeof role === 'string' ? role : role.Name ?? '';
  const l = name.toLowerCase();
  return l === 'limited access' || l === 'web-only limited access' || l.startsWith('system.');
}

// Classifies a role by access tier using its language-invariant RoleTypeKind
// when known (5 = Administrator/Full Control, 3/4/6 = Contributor/
// WebDesigner/Editor "edit-level", 2 = Reader "read-level"), falling back to
// the English name for custom permission levels or when RoleTypeKind wasn't
// fetched — same defensive pattern as isSystemRole.
export function roleAccessTier(name: string, roleTypeKind?: number): 'admin' | 'edit' | 'read' | 'other' {
  switch (roleTypeKind) {
    case 5: return 'admin';
    case 3: case 4: case 6: return 'edit';
    case 2: return 'read';
  }
  const l = name.toLowerCase();
  if (l.includes('full control')) return 'admin';
  if (l.includes('edit') || l.includes('contribute') || l.includes('design')) return 'edit';
  if (l.includes('read') || l.includes('view')) return 'read';
  return 'other';
}

// Known system/infrastructure library URL suffixes (lowercased, site-relative).
// Checked as a suffix so they match regardless of site path prefix.
export const SYSTEM_LIB_SUFFIXES = [
  '/formservertemplates', // Form Templates
  '/style library',       // Style Library
];

// Returns true if this list entry should be treated as a system/hidden library
// and excluded when includeHidden is false. NoCrawl is deliberately NOT
// treated as system: admins sometimes mark sensitive libraries NoCrawl to
// hide them from search, which is exactly what an auditor needs to see —
// those are included and flagged via PermissionEntry.noCrawl instead.
export function isSystemLibrary(lib: any): boolean {
  if (lib.IsSiteAssetsLibrary) return true;
  const url = ((lib.RootFolder?.ServerRelativeUrl) ?? '').toLowerCase();
  return SYSTEM_LIB_SUFFIXES.some((s) => url.endsWith(s));
}

// Base templates that behave like document libraries (have Files/Folders and
// can be walked): 101 = Document Library, 109 = Picture Library, 119 = Site
// Pages. Everything else is a generic list, reported at list level only.
export const LIBRARY_TEMPLATES = [101, 109, 119];
export function isLibraryTemplate(baseTemplate: number): boolean {
  return LIBRARY_TEMPLATES.indexOf(baseTemplate) !== -1;
}

const MAX_ATTEMPTS = 4;
// Consecutive throttled responses after which the client stops issuing requests
// entirely. Without this, a throttled tenant-wide scan grinds through hundreds of
// sites failing on every one, and that continued traffic is exactly what keeps
// SharePoint's throttle applied. Better to stop and tell the user.
const THROTTLE_CIRCUIT_LIMIT = 10;
const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

export const THROTTLE_ABORT_MESSAGE =
  'SharePoint is throttling this tenant, so the scan was stopped to let it recover. ' +
  'Wait several minutes, then retry with a lower "Concurrent requests" value in Settings.';

// Shared API client: SPFx context plus the throttling-aware fetch helpers and
// user-tunable scan settings. All sp/ modules take this as their first argument.
export class SpApiClient {
  public readonly context: WebPartContext;
  /** Max concurrent API requests during scans. Settable from Settings. */
  public scanConcurrency = 4;
  /** Max group members fetched before capping. Settable from Settings. */
  public groupMemberCap = 500;

  // Tenant-wide throttle gate. SharePoint throttles per user/tenant, not per
  // request, so a 429 on any one call means every other in-flight call is about
  // to be throttled too. Retrying each request on its own schedule (the previous
  // behavior) meant N concurrent workers kept hammering a server that had just
  // asked us to stop, escalating a brief throttle into a tenant-wide lockout
  // that takes down unrelated SharePoint traffic. Instead, one 429 parks every
  // request behind a shared deadline.
  private throttledUntil = 0;
  private consecutiveThrottles = 0;
  private circuitOpen = false;
  /** Count of throttled responses seen this session — surfaced for diagnostics. */
  public throttleEventCount = 0;
  /**
   * Collections that were probably read only in part: paging hit its safety cap, or a single
   * full page of a $top-limited query came back with no continuation link (SharePoint then
   * silently drops the rest). Compare before/after a scan, like throttleEventCount.
   */
  public truncationCount = 0;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /** True while the shared throttle gate is holding requests back. */
  public get isThrottled(): boolean {
    return Date.now() < this.throttledUntil;
  }

  /**
   * True once sustained throttling has tripped the circuit breaker. Long-running
   * scans should check this between items and stop early rather than queue more
   * work that is certain to fail.
   */
  public get isCircuitOpen(): boolean {
    return this.circuitOpen;
  }

  /** Clears throttle state so a new scan can start fresh after a cooldown. */
  public resetThrottleState(): void {
    this.throttledUntil = 0;
    this.consecutiveThrottles = 0;
    this.circuitOpen = false;
    this.throttleEventCount = 0;
  }

  private async waitForThrottleGate(signal?: AbortSignal): Promise<void> {
    // Re-check in slices rather than one long sleep so an abort stays responsive.
    while (!signal?.aborted && Date.now() < this.throttledUntil) {
      await sleep(Math.min(this.throttledUntil - Date.now(), 1000));
    }
  }

  // SharePoint signals throttling in more ways than a 429. Under sustained load
  // it redirects requests to /_layouts/15/Throttle.htm, which comes back as a
  // 406 and/or an HTML body where JSON was expected — never as 429. Checking
  // only the status code meant this form of throttling went entirely undetected,
  // so the gate never engaged and the client kept hammering a tenant that had
  // already started refusing traffic.
  private isThrottleResponse(resp: SPHttpClientResponse): boolean {
    if (resp.status === 429 || resp.status === 503) return true;
    if ((resp.url ?? '').toLowerCase().includes('throttle.htm')) return true;
    // Every call here explicitly asks for JSON, so a 406 whose body isn't JSON is the
    // throttle page; a 406 that does carry JSON is a genuine error for that one endpoint
    // and must not retry four times or count toward the circuit breaker.
    if (resp.status === 406 && !(resp.headers.get('content-type') ?? '').includes('json')) return true;
    if (resp.status === 200 && (resp.headers.get('content-type') ?? '').includes('text/html')) {
      return true;
    }
    return false;
  }

  private noteThrottled(resp: SPHttpClientResponse, attempt: number): void {
    this.throttleEventCount++;
    // With N workers in flight, one throttle event produces N near-simultaneous 429s.
    // Only the first response of a window counts toward the breaker; the rest arrive
    // while the shared gate is already closed and carry no new information.
    if (Date.now() >= this.throttledUntil) this.consecutiveThrottles++;
    if (this.consecutiveThrottles >= THROTTLE_CIRCUIT_LIMIT) this.circuitOpen = true;
    const header = parseInt(resp.headers.get('Retry-After') ?? '', 10);
    // Fall back to exponential backoff when Retry-After is absent, and clamp:
    // a missing/garbage header shouldn't mean a 1-second retry storm, nor should
    // an outlier value stall a scan for many minutes.
    const seconds = Number.isFinite(header) && header > 0
      ? Math.min(header, 120)
      : Math.min(5 * 2 ** attempt, 60);
    const until = Date.now() + seconds * 1000;
    if (until > this.throttledUntil) this.throttledUntil = until;
  }

  // Single retry/throttle path shared by getJson and postJson. Retries 429/503
  // behind the shared gate, and thrown/rejected requests (network blips) with
  // capped exponential backoff and jitter — a rejected fetch previously got no
  // retry at all, which fed spurious "permission denied"/"inherited" results
  // into callers that treat any thrown error as a permission failure.
  private async send(
    doRequest: () => Promise<SPHttpClientResponse>,
    attempt: number,
    signal?: AbortSignal,
  ): Promise<any> {
    // Once the breaker is open, fail immediately without touching the network.
    if (this.circuitOpen) throw new Error(THROTTLE_ABORT_MESSAGE);
    await this.waitForThrottleGate(signal);
    if (signal?.aborted) throw createAbortError();

    let resp: SPHttpClientResponse;
    try {
      resp = await doRequest();
    } catch (err) {
      if (signal?.aborted || attempt >= MAX_ATTEMPTS) throw err;
      await sleep(Math.min(1000 * 2 ** attempt, 8000) + Math.random() * 500);
      return this.send(doRequest, attempt + 1, signal);
    }

    if (this.isThrottleResponse(resp)) {
      this.noteThrottled(resp, attempt);
      if (this.circuitOpen || attempt >= MAX_ATTEMPTS) {
        throw new Error(THROTTLE_ABORT_MESSAGE);
      }
      return this.send(doRequest, attempt + 1, signal);
    }

    // Gateway errors (502/504) are transient under load; a single 500 gets one retry too.
    // They aren't throttling, so they stay off the shared gate and the circuit breaker.
    if (
      (resp.status === 502 || resp.status === 504 || (resp.status === 500 && attempt < 1)) &&
      attempt < MAX_ATTEMPTS && !signal?.aborted
    ) {
      await sleep(Math.min(1000 * 2 ** attempt, 8000) + Math.random() * 500);
      return this.send(doRequest, attempt + 1, signal);
    }

    // A clean response means the tenant is serving us again — only a *run* of
    // throttles should trip the breaker, not throttles scattered across an
    // otherwise healthy scan.
    this.consecutiveThrottles = 0;

    if (!resp.ok) {
      const txt = await resp.text();
      const httpError: any = new Error(`HTTP ${resp.status} — ${txt.substring(0, 300)}`);
      httpError.statusCode = resp.status;
      throw httpError;
    }
    return resp.json();
  }

  public getJson(url: string, attempt = 0, signal?: AbortSignal, config = SPHttpClient.configurations.v1): Promise<any> {
    return this.send(() => this.context.spHttpClient.get(url, config), attempt, signal);
  }

  // POST counterpart to getJson. Needed for endpoints that only accept POST
  // (notably _api/search/postquery, where the query is a structured body rather
  // than URL parameters).
  public postJson(
    url: string,
    body: unknown,
    attempt = 0,
    signal?: AbortSignal,
    headers: Record<string, string> = {},
  ): Promise<any> {
    return this.send(
      () => this.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          ...headers,
        },
        body: JSON.stringify(body),
      }),
      attempt,
      signal,
    );
  }

  // Fetches a collection endpoint and follows server-side paging links so
  // results beyond the $top page size are not silently dropped. maxPages is a
  // safety valve against runaway loops on enormous collections.
  public async getJsonPaged(url: string, signal?: AbortSignal, maxPages = 50): Promise<any[]> {
    const all: any[] = [];
    let next: string | undefined = url;
    let pages = 0;
    let lastPageCount = 0;
    for (; next && pages < maxPages && !signal?.aborted; pages++) {
      const data = await this.getJson(next, 0, signal);
      const items = valueArray(data);
      all.push(...items);
      lastPageCount = items.length;
      next = data?.['odata.nextLink'] ?? data?.['@odata.nextLink'] ?? data?.d?.__next;
    }
    if (!signal?.aborted) {
      const top = parseInt(/[?&]\$top=(\d+)/i.exec(url)?.[1] ?? '', 10);
      if (next || (pages === 1 && Number.isFinite(top) && top > 0 && lastPageCount >= top)) {
        this.truncationCount++;
      }
    }
    return all;
  }
  public async runConcurrent<T>(
    tasks: (() => Promise<T | undefined>)[],
    concurrency = 5,
  ): Promise<(T | undefined)[]> {
    if (tasks.length === 0) return [];
    const results: (T | undefined)[] = new Array(tasks.length);
    let idx = 0;
    const worker = async () => {
      while (idx < tasks.length) {
        const i = idx++;
        try { results[i] = await tasks[i](); }
        catch { results[i] = undefined; }
      }
    };
    await Promise.all(Array.from({ length: Math.min(concurrency, tasks.length) }, worker));
    return results;
  }

}

export function toPermissionInfoList(roleAssignments: any[]): UserPermissionInfo[] {
    const result: UserPermissionInfo[] = [];
    for (const ra of roleAssignments) {
      const bindings = rdbArray(ra.RoleDefinitionBindings).filter((r: any) => !isSystemRole(r));
      const roles = bindings.map((r: any) => r.Name as string);
      const roleTypeKinds: Record<string, number> = {};
      for (const b of bindings) {
        if (typeof b.RoleTypeKind === 'number') roleTypeKinds[b.Name] = b.RoleTypeKind;
      }
      // Push the principal even when it has no non-system roles left (e.g. a
      // user or SharingLinks group whose only binding was "Limited Access").
      // Dropping it here would remove it before "Exclude Limited Access" /
      // "Exclude Sharing Links" ever get applied, making those checkboxes
      // unable to affect it either way.
      const principalType = principalTypeLabel(ra.Member?.PrincipalType ?? 1);
      result.push({
        loginName: ra.Member?.LoginName ?? '',
        displayName: ra.Member?.Title ?? '',
        principalType,
        roles,
        roleTypeKinds: Object.keys(roleTypeKinds).length > 0 ? roleTypeKinds : undefined,
        groupId: principalType === 'SharePointGroup' ? (ra.Member?.Id as number | undefined) : undefined,
      });
    }
    return result;
  }

export function extractRoles(
    roleAssignments: any[],
    userLogin: string,
    groupLogins: Set<string>,
  ): { roles: string[]; roleTypeKinds: Record<string, number> } {
    const roles = new Set<string>();
    const roleTypeKinds: Record<string, number> = {};
    for (const ra of roleAssignments) {
      const memberLogin: string = ra.Member?.LoginName ?? '';
      const match =
        memberLogin.toLowerCase() === userLogin.toLowerCase() ||
        groupLogins.has(memberLogin.toLowerCase());
      if (match) {
        for (const rb of rdbArray(ra.RoleDefinitionBindings)) {
          if (!isSystemRole(rb)) {
            roles.add(rb.Name);
            if (typeof rb.RoleTypeKind === 'number') roleTypeKinds[rb.Name] = rb.RoleTypeKind;
          }
        }
      }
    }
    return { roles: Array.from(roles), roleTypeKinds };
  }
