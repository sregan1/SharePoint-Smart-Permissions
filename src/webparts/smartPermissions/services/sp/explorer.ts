import { FolderFileNode, UserPermissionInfo } from '../../models/models';
import {
  SpApiClient, valueArray, folderApi, fileApi, listApi, isPermissionDenied, spBitmaskToLevel,
  toPermissionInfoList, isSystemFolder,
} from './spCore';

// ── Real-time audit (Permissions Explorer) ──────────────────────────────────

export interface LibrarySearchHit {
  name: string;
  serverRelativeUrl: string;
  isFolder: boolean;
}

// Finds files and folders whose name contains `term`, anywhere in one library. Uses a CAML
// query through RenderListDataAsStream (live, security-trimmed, not dependent on the search
// index). On libraries over the list-view threshold SharePoint refuses a name filter, which
// surfaces as an error the caller reports.
export async function searchLibrary(client: SpApiClient,
    siteUrl: string,
    libraryUrl: string,
    term: string,
    limit: number,
    signal?: AbortSignal,
  ): Promise<{ items: LibrarySearchHit[]; capped: boolean }> {
    const xml = (v: string): string =>
      v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
    const viewXml =
      '<View Scope="RecursiveAll"><Query><Where><Contains>' +
      `<FieldRef Name="FileLeafRef"/><Value Type="Text">${xml(term)}</Value>` +
      '</Contains></Where></Query>' +
      '<ViewFields><FieldRef Name="FileLeafRef"/><FieldRef Name="FileRef"/><FieldRef Name="FSObjType"/></ViewFields>' +
      `<RowLimit>${limit + 1}</RowLimit></View>`;
    const data = await client.postJson(
      `${listApi(siteUrl, libraryUrl)}/RenderListDataAsStream`,
      { parameters: { RenderOptions: 2, ViewXml: viewXml } },
      0,
      signal,
    );
    const rows: any[] = Array.isArray(data?.Row) ? data.Row : [];
    const items = rows
      .filter((r) => typeof r?.FileRef === 'string' && r.FileRef)
      .map((r): LibrarySearchHit => ({
        name: String(r.FileLeafRef ?? r.FileRef.substring(r.FileRef.lastIndexOf('/') + 1)),
        serverRelativeUrl: String(r.FileRef),
        isFolder: String(r.FSObjType) === '1',
      }));
    return { items: items.slice(0, limit), capped: items.length > limit };
  }

export async function getFolderContents(client: SpApiClient, 
    siteUrl: string,
    folderUrl: string,
    signal?: AbortSignal,
  ): Promise<FolderFileNode[]> {
    const apiBase = folderApi(siteUrl, folderUrl);

    const toNodes = (folders: any[], filesArr: any[], withUnique: boolean): FolderFileNode[] => {
      const nodes: FolderFileNode[] = [];
      for (const sub of folders.filter((f: any) => !isSystemFolder(f.Name))) {
        nodes.push({
          name: sub.Name,
          serverRelativeUrl: sub.ServerRelativeUrl,
          isFolder: true,
          hasChildren: (sub.ItemCount ?? 0) > 0,
          hasUniquePermissions: withUnique
            ? !!sub.ListItemAllFields?.HasUniqueRoleAssignments
            : undefined,
          children: [],
        });
      }
      for (const file of filesArr) {
        nodes.push({
          name: file.Name,
          serverRelativeUrl: file.ServerRelativeUrl,
          isFolder: false,
          hasChildren: false,
          hasUniquePermissions: withUnique
            ? !!file.ListItemAllFields?.HasUniqueRoleAssignments
            : undefined,
          children: [],
        });
      }
      return nodes.sort((a, b) => {
        if (a.isFolder !== b.isFolder) return a.isFolder ? -1 : 1;
        return a.name.localeCompare(b.name);
      });
    };

    try {
      const [folders, filesArr] = await Promise.all([
        client.getJsonPaged(
          `${apiBase}/Folders` +
            `?$select=Name,ServerRelativeUrl,ItemCount,ListItemAllFields/HasUniqueRoleAssignments` +
            `&$expand=ListItemAllFields&$top=2000`,
          signal,
        ),
        client.getJsonPaged(
          `${apiBase}/Files` +
            `?$select=Name,ServerRelativeUrl,ListItemAllFields/HasUniqueRoleAssignments` +
            `&$expand=ListItemAllFields&$top=2000`,
          signal,
        ),
      ]);
      return toNodes(folders, filesArr, true);
    } catch (err) {
      // Cancelled (e.g. the user switched libraries): don't send the fallback requests.
      if (signal?.aborted) throw err;
      // Fallback: no HasUniqueRoleAssignments, fresh requests.
      const [folders, filesArr] = await Promise.all([
        client.getJsonPaged(
          `${apiBase}/Folders?$select=Name,ServerRelativeUrl,ItemCount&$top=2000`,
          signal,
        ),
        client.getJsonPaged(
          `${apiBase}/Files?$select=Name,ServerRelativeUrl&$top=2000`,
          signal,
        ),
      ]);
      return toNodes(folders, filesArr, false);
    }
  }

export async function getItemPermissions(client: SpApiClient, 
    siteUrl: string,
    node: FolderFileNode,
    signal?: AbortSignal,
  ): Promise<{ hasUnique: boolean; users: UserPermissionInfo[]; permissionDenied?: boolean }> {
    // A library root has no list item, so ListItemAllFields can't report its permissions —
    // query the list itself.
    const base = node.isLibraryRoot
      ? listApi(siteUrl, node.serverRelativeUrl)
      : node.isFolder
        ? `${folderApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`
        : `${fileApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`;

    try {
      const itemData = await client.getJson(`${base}?$select=HasUniqueRoleAssignments`, 0, signal);
      if (!itemData.HasUniqueRoleAssignments) return { hasUnique: false, users: [] };

      const raData = await client.getJson(
        `${base}/RoleAssignments` +
          `?$expand=Member,RoleDefinitionBindings` +
          `&$select=Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind`, 0, signal
      );
      return { hasUnique: true, users: toPermissionInfoList(valueArray(raData)) };
    } catch (err) {
      return { hasUnique: false, users: [], permissionDenied: isPermissionDenied(err) };
    }
  }

  // Checks a single tree node for external users without re-fetching HasUniqueRoleAssignments
  // (already known from the tree). Returns false immediately for inherited nodes.
  // Returns 'denied' when the current user lacks ManagePermissions on this item.
export async function scanNodeForExternalUsers(client: SpApiClient, 
    siteUrl: string,
    node: FolderFileNode,
    signal?: AbortSignal,
  ): Promise<boolean | 'denied'> {
    if (!node.hasUniquePermissions || signal?.aborted) return false;
    const base = node.isFolder
      ? `${folderApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`
      : `${fileApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`;
    try {
      const raData = await client.getJson(
        `${base}/RoleAssignments?$expand=Member&$select=Member/LoginName`, 0, signal
      );
      return valueArray(raData).some((ra: any) =>
        (ra.Member?.LoginName ?? '').toLowerCase().includes('#ext#'),
      );
    } catch (err) {
      return isPermissionDenied(err) ? 'denied' : false;
    }
  }

export async function getParentPermissions(client: SpApiClient, 
    siteUrl: string,
    serverRelativeUrl: string,
    signal?: AbortSignal,
  ): Promise<{ name: string; serverRelativeUrl: string; users: UserPermissionInfo[] } | null> {
    const siteServerRelUrl = new URL(siteUrl).pathname.replace(/\/$/, '');
    let currentUrl = serverRelativeUrl.replace(/\/$/, '');

    while (!signal?.aborted) {
      const lastSlash = currentUrl.lastIndexOf('/');
      if (lastSlash < 0) return null;
      // lastSlash === 0 steps up to '', which is the root site collection's own path.
      currentUrl = currentUrl.substring(0, lastSlash);

      if (currentUrl === siteServerRelUrl) {
        try {
          const webData = await client.getJson(
            `${siteUrl}/_api/web` +
              `?$select=Title,ServerRelativeUrl` +
              `&$expand=RoleAssignments/Member,RoleAssignments/RoleDefinitionBindings`, 0, signal
          );
          return {
            name: webData.Title ?? siteUrl,
            serverRelativeUrl: webData.ServerRelativeUrl ?? currentUrl,
            users: toPermissionInfoList(valueArray(webData.RoleAssignments)),
          };
        } catch {
          return null;
        }
      }

      try {
        let base = `${folderApi(siteUrl, currentUrl)}/ListItemAllFields`;
        let itemData: any = await client.getJson(`${base}?$select=HasUniqueRoleAssignments`, 0, signal).catch(() => null);
        if (typeof itemData?.HasUniqueRoleAssignments !== 'boolean') {
          // A library's root folder has no list item of its own, so ask the list itself —
          // otherwise a library with unique permissions is skipped and the site's shown.
          base = listApi(siteUrl, currentUrl);
          itemData = await client.getJson(`${base}?$select=HasUniqueRoleAssignments`, 0, signal).catch(() => null);
        }

        if (itemData?.HasUniqueRoleAssignments) {
          const raData = await client.getJson(
            `${base}/RoleAssignments` +
              `?$expand=Member,RoleDefinitionBindings` +
              `&$select=Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind`, 0, signal
          );
          return {
            name: currentUrl.substring(currentUrl.lastIndexOf('/') + 1),
            serverRelativeUrl: currentUrl,
            users: toPermissionInfoList(valueArray(raData)),
          };
        }
      } catch {
        // continue walking up
      }
    }

    return null;
  }

export async function getEffectivePermissions(client: SpApiClient, 
    siteUrl: string,
    node: FolderFileNode,
    signal?: AbortSignal,
  ): Promise<string> {
    const base = node.isLibraryRoot
      ? listApi(siteUrl, node.serverRelativeUrl)
      : node.isFolder
        ? `${folderApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`
        : `${fileApi(siteUrl, node.serverRelativeUrl)}/ListItemAllFields`;
    try {
      const data = await client.getJson(`${base}?$select=EffectiveBasePermissions`, 0, signal);
      if (signal?.aborted) return '';
      return spBitmaskToLevel(
        parseInt(data.EffectiveBasePermissions?.High ?? '0', 10),
        parseInt(data.EffectiveBasePermissions?.Low ?? '0', 10),
      );
    } catch {
      return '';
    }
  }
