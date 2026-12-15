/**
 * Shared Microsoft Graph API configuration.
 * All Graph requests targeting the EnYu Editors SharePoint site should use
 * these constants so the root URL is maintained in one place.
 *
 * SharePoint site: https://acccnusa.sharepoint.com/sites/enyueditors
 * Library / folder: Shared Documents › General
 */

/** SharePoint folder browser URL (for reference/links only — not usable in fetch calls). */
export const SP_ENYU_DRIVE_ROOT =
  'https://acccnusa.sharepoint.com/sites/enyueditors/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Fenyueditors%2FShared%20Documents%2FGeneral&viewid=8059c88a%2D1194%2D4065%2Db31a%2D3749f1c293f2';

/** Microsoft Graph API drive root derived from SP_ENYU_DRIVE_ROOT.
 *  Site: acccnusa.sharepoint.com/sites/enyueditors — default "Shared Documents" library.
 *  Use this constant in all fetch() / Graph API calls.
 */
export const SP_ENYU_GRAPH_DRIVE_ROOT =
  'https://graph.microsoft.com/v1.0/sites/acccnusa.sharepoint.com:/sites/enyueditors:/drive';

/** Sub-folder inside the document library where EnYu working files live. */
export const SP_ENYU_GENERAL_FOLDER = 'General/Website Dev/ENYU Co-workers Resources/Projects';

/** Sharing link for enyustatus.xlsx. Used first so a folder rename does not break lookup. */
export const SP_ENYU_EXCEL_SHARING_URL =
  'https://acccnusa.sharepoint.com/:x:/s/enyueditors/IQBWLGK2yYQ8RqFLigv4EauzAaib1Db6wZUQ9ICM5-u9gc0';

const SP_ENYU_SITE_GRAPH_URL = 'https://graph.microsoft.com/v1.0/sites/acccnusa.sharepoint.com:/sites/enyueditors';
let _resolvedDriveRoot: string | null = null;

/**
 * Resolves the proper Graph API drive root for the enyueditors SharePoint site.
 * Makes a single GET to resolve the site ID, then returns
 * `https://graph.microsoft.com/v1.0/sites/{id}/drive`.
 * Result is cached after the first call.
 */
export async function resolveSiteGraphDriveRoot(msToken: string): Promise<string> {
  if (_resolvedDriveRoot) return _resolvedDriveRoot;
  const res = await fetch(SP_ENYU_SITE_GRAPH_URL, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  const data = await res.json() as { id: string };
  _resolvedDriveRoot = `https://graph.microsoft.com/v1.0/sites/${data.id}/drive`;
  return _resolvedDriveRoot;
}

export type SharePointFolderChild = {
  name: string;
  webUrl: string;
};

export async function listSharePointFolder(
  msToken: string,
  folderPath: string,
): Promise<{ id: string; name: string; webUrl: string; folders: SharePointFolderChild[]; files: SharePointFolderChild[] }> {
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const path = folderPath.replace(/^\/+|\/+$/g, '');
  const base = `${driveRoot}/root:/${encodeURI(path)}`;
  const headers = { Authorization: `Bearer ${msToken}` };
  const [folderRes, kidsRes] = await Promise.all([
    fetch(`${base}?$select=id,name,webUrl`, { headers }),
    fetch(`${base}:/children?$select=name,webUrl,folder,file&$top=200`, { headers }),
  ]);
  if (!folderRes.ok) {
    const body = await folderRes.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || folderRes.statusText);
  }
  if (!kidsRes.ok) {
    const body = await kidsRes.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || kidsRes.statusText);
  }
  const folder = await folderRes.json() as { id: string; name: string; webUrl: string };
  const kids = await kidsRes.json() as { value: Array<{ name: string; webUrl: string; folder?: unknown; file?: unknown }> };
  const byName = (a: SharePointFolderChild, b: SharePointFolderChild) =>
    a.name.localeCompare(b.name, undefined, { numeric: true });
  const folders = (kids.value || [])
    .filter((item) => item.folder)
    .map((item) => ({ name: item.name, webUrl: item.webUrl }))
    .sort(byName);
  const files = (kids.value || [])
    .filter((item) => item.file && !item.name.startsWith('~$'))
    .map((item) => ({ name: item.name, webUrl: item.webUrl }))
    .sort(byName);
  return { id: folder.id, name: folder.name, webUrl: folder.webUrl, folders, files };
}

/** Organization sharing URL (`:f:/s/...`), matching SharePoint "Copy link". */
export async function createSharePointFolderSharingUrl(msToken: string, itemId: string): Promise<string> {
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const attempts = [
    { type: 'edit', scope: 'organization' },
    { type: 'view', scope: 'organization' },
  ] as const;
  let lastError = 'Could not create a SharePoint sharing link';
  for (const body of attempts) {
    const res = await fetch(`${driveRoot}/items/${encodeURIComponent(itemId)}/createLink`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${msToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(body),
    });
    if (res.ok) {
      const data = await res.json() as { link?: { webUrl?: string } };
      if (data.link?.webUrl) return data.link.webUrl;
      lastError = 'SharePoint createLink returned no webUrl';
      continue;
    }
    const payload = await res.json().catch(() => ({})) as { error?: { message?: string } };
    lastError = payload.error?.message || res.statusText;
  }
  throw new Error(lastError);
}

/**
 * Finds the Excel workbook (MS_MAIN_EXCEL_FILE_NAME) in SP_ENYU_GENERAL_FOLDER.
 * If not found and `buildContent` is provided, creates the file with that content.
 * Returns `{ itemId, driveRoot }` for immediate use in subsequent Graph calls.
 */
async function searchDriveForNamedFile(
  driveRoot: string,
  msToken: string,
  fileName: string,
): Promise<{ id: string; parentPath: string } | null> {
  const res = await fetch(
    `${driveRoot}/root/search(q='${encodeURIComponent(fileName)}')?$select=id,name,parentReference&$top=25`,
    { headers: { Authorization: `Bearer ${msToken}` } },
  );
  if (!res.ok) return null;
  const data = await res.json() as {
    value?: Array<{ id: string; name: string; parentReference?: { path?: string } }>;
  };
  const match = (data.value || []).find((item) => item.name.toLowerCase() === fileName.toLowerCase());
  if (!match) return null;
  const parentPath = (match.parentReference?.path || '')
    .replace(/^\/drives?\/[^/]+\/root:/, '')
    .replace(/^\/+/, '');
  return { id: match.id, parentPath };
}

export async function findOrCreateExcelFile(
  msToken: string,
  log: (s: string) => void = () => {},
  buildContent?: () => Uint8Array,
): Promise<{ itemId: string; driveRoot: string }> {
  const { MS_MAIN_EXCEL_FILE_NAME } = await import('./freedCampCredentials');
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const authHeaders = { Authorization: `Bearer ${msToken}` };

  try {
    const shared = await resolveSharePointSharingUrl(msToken, SP_ENYU_EXCEL_SHARING_URL);
    log(`Found existing file via sharing link: ${shared.name} (id: ${shared.id})`);
    return { itemId: shared.id, driveRoot };
  } catch (error) {
    log(`Sharing link for ${MS_MAIN_EXCEL_FILE_NAME} failed: ${(error as Error)?.message || String(error)}. Trying the folder path…`);
  }

  const findRes = await fetch(
    `${driveRoot}/root:/${SP_ENYU_GENERAL_FOLDER}/${MS_MAIN_EXCEL_FILE_NAME}`,
    { headers: authHeaders },
  );
  if (findRes.ok) {
    const item = await findRes.json() as { id: string; };
    log(`Found existing file: ${MS_MAIN_EXCEL_FILE_NAME} (id: ${item.id})`);
    return { itemId: item.id as string, driveRoot };
  }

  log(`${MS_MAIN_EXCEL_FILE_NAME} was not at ${SP_ENYU_GENERAL_FOLDER}. Searching the library by file name…`);
  const found = await searchDriveForNamedFile(driveRoot, msToken, MS_MAIN_EXCEL_FILE_NAME);
  if (found) {
    log(`Found existing file: ${MS_MAIN_EXCEL_FILE_NAME} under ${found.parentPath || '(library root)'} (id: ${found.id})`);
    return { itemId: found.id, driveRoot };
  }

  if (!buildContent) {
    const body = await findRes.json().catch(() => ({}));
    throw new Error(
      `Could not find ${MS_MAIN_EXCEL_FILE_NAME}. It is no longer at ${SP_ENYU_GENERAL_FOLDER}, and a library search found no file with that name. ${(body as any)?.error?.message || findRes.statusText}`,
    );
  }

  log(`File not found, creating ${MS_MAIN_EXCEL_FILE_NAME}…`);
  const content = buildContent();
  const createRes = await fetch(
    `${driveRoot}/root:/${SP_ENYU_GENERAL_FOLDER}/${MS_MAIN_EXCEL_FILE_NAME}:/content`,
    {
      method: 'PUT',
      headers: { ...authHeaders, 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
      body: content.buffer as ArrayBuffer,
    },
  );
  if (!createRes.ok) {
    const body = await createRes.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || createRes.statusText);
  }
  const created = await createRes.json() as { id: string; };
  log(`Created file: ${MS_MAIN_EXCEL_FILE_NAME} (id: ${created.id})`);
  return { itemId: created.id as string, driveRoot };
}

function encodeSharingUrl(url: string): string {
  const b64 = btoa(url).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
  return 'u!' + b64;
}

async function resolveSharePointSharingUrl(msToken: string, sharingUrl: string): Promise<{ id: string; name: string; parentReference?: { path?: string; driveId?: string } }> {
  const encoded = encodeSharingUrl(sharingUrl.trim());
  const res = await fetch(
    `https://graph.microsoft.com/v1.0/shares/${encoded}/driveItem?$select=id,name,parentReference`,
    { headers: { Authorization: `Bearer ${msToken}` } }
  );
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  return await res.json() as { id: string; name: string; parentReference?: { path?: string; driveId?: string } };
}

export interface ResolvedSharePointPath {
  driveId?: string;
  driveRootUrl?: string;
  path: string;
}

function normalizeSharePointWebUrl(value: string): { driveRootUrl: string; path: string } | null {
  try {
    const url = new URL(value);
    const pathname = decodeURIComponent(url.pathname);

    // Prefer explicit SharePoint query params that point to the actual file/folder
    const params = url.searchParams;
    const idParam = params.get('id');
    const viewPathParam = params.get('viewpath') || params.get('view') || params.get('newTargetListUrl');
    // If `id` is present it often contains the encoded path to the document library root
    if (idParam) {
      try {
        const decodedId = decodeURIComponent(idParam);
        // id often like "/sites/enyueditors/Shared Documents/General/..."
        const idMatch = decodedId.match(/^\/(sites|teams|personal)\/[^/]+\/(.*)/i);
        if (idMatch) {
          const siteRoot = decodedId.match(/^\/(?:sites|teams|personal)\/[^/]+/i)?.[0].slice(1); // remove leading /
          const relative = idMatch[2].replace(/^\/+/, '');
          const normalizedPath = relative.startsWith('Shared Documents/')
            ? relative.slice('Shared Documents/'.length)
            : relative;
          return {
            driveRootUrl: `https://graph.microsoft.com/v1.0/sites/${url.hostname}:/${siteRoot}:/drive`,
            path: normalizedPath,
          };
        }
      } catch {
        // fall through to other heuristics
      }
    }

    // If viewpath/newTargetListUrl contains the library path, prefer that
    if (viewPathParam) {
      try {
        const decoded = decodeURIComponent(viewPathParam);
        const siteRootMatch = decoded.match(/^\/(sites|teams|personal)\/[^/]+\//i);
        if (siteRootMatch) {
          const siteRoot = decoded.match(/^\/((?:sites|teams|personal)\/[^/]+)\//i)?.[1];
          const relativePath = decoded.slice(siteRootMatch[0].length).replace(/^\/+/, '');
          const normalizedPath = relativePath.startsWith('Shared Documents/')
            ? relativePath.slice('Shared Documents/'.length)
            : relativePath;
          return {
            driveRootUrl: `https://graph.microsoft.com/v1.0/sites/${url.hostname}:/${siteRoot}:/drive`,
            path: normalizedPath,
          };
        }
      } catch {
        // ignore
      }
    }

    // Fallback: parse pathname as before
    const siteRootMatch = pathname.match(/^\/(sites|teams|personal)\/[^/]+\//i);
    if (!siteRootMatch) return null;

    const siteRoot = pathname.match(/^\/((?:sites|teams|personal)\/[^/]+)\//i)?.[1];
    if (!siteRoot) return null;

    const relativePath = pathname.slice(siteRootMatch[0].length).replace(/^\/+/, '');
    const normalizedPath = relativePath.startsWith('Shared Documents/')
      ? relativePath.slice('Shared Documents/'.length)
      : relativePath;

    return {
      driveRootUrl: `https://graph.microsoft.com/v1.0/sites/${url.hostname}:/${siteRoot}:/drive`,
      path: normalizedPath,
    };
  } catch {
    return null;
  }
}

export async function resolveSharePointPath(rawValue: string, msToken?: string): Promise<ResolvedSharePointPath> {
  const originalValue = rawValue.trim();
  let value = originalValue;
  if (!value.startsWith('http://') && !value.startsWith('https://')) {
    return { path: value.replace(/^\/+/, '') };
  }
  if (value.startsWith('https://graph.microsoft.com')) {
    const driveRootMatch = value.match(/\/drive\/root:(\/.*?)(?:$|\/|\?)/);
    if (driveRootMatch) return { path: driveRootMatch[1].replace(/^\/+/, '') };
    const siteRootMatch = value.match(/\/sites\/[^/]+:[^/]+:.*?\/drive\/root:(\/.*?)(?:$|\/|\?)/);
    if (siteRootMatch) return { path: siteRootMatch[1].replace(/^\/+/, '') };
  }
  if (value.startsWith('https://')) {
    if (!msToken) {
      throw new Error(`Cannot resolve SharePoint sharing URL without msToken: ${rawValue}`);
    }

    // If the URL contains a sourcedoc (GUID) and a file name, try to resolve
    // the document by id first, then fall back to searching by filename.
    try {
      const parsed = new URL(value);
      const params = parsed.searchParams;
      const sourceDoc = params.get('sourcedoc');
      const fileName = params.get('file') ? decodeURIComponent(params.get('file') as string) : undefined;

      if (sourceDoc) {
        // Attempt to infer site from the path (e.g. /sites/enyueditors appears in pathname)
        const siteMatch = parsed.pathname.match(/\/sites\/([^/]+)/i)?.[1];
        const driveRootUrl = siteMatch
          ? `https://graph.microsoft.com/v1.0/sites/${parsed.hostname}:/sites/${siteMatch}:/drive`
          : undefined;

        // Try to fetch the item directly by id (sourcedoc might be the drive/item id)
        if (driveRootUrl) {
          try {
            const itemRes = await fetch(`${driveRootUrl}/items/${encodeURIComponent(sourceDoc)}`, {
              headers: { Authorization: `Bearer ${msToken}` },
            });
            if (itemRes.ok) {
              const item = await itemRes.json() as { id: string; name: string; parentReference?: { path?: string; driveId?: string } };
              const parentPath = item.parentReference?.path ?? '';
              const normalizedParentPath = parentPath.replace(/^\/drives?\/[^/]+\/root:/, '').replace(/^\/+/, '');
              return {
                driveId: item.parentReference?.driveId,
                driveRootUrl,
                path: `${normalizedParentPath}/${item.name}`.replace(/^\/+/, ''),
              };
            }
          } catch {
            // fall through to search
          }
        }

        // If direct id lookup failed, try searching by filename if available
        if (fileName && driveRootUrl) {
          try {
            const searchRes = await fetch(`${driveRootUrl}/root/search(q='${encodeURIComponent(fileName)}')`, {
              headers: { Authorization: `Bearer ${msToken}` },
            });
            if (searchRes.ok) {
              const searchData = await searchRes.json() as { value?: Array<any> };
              const match = (searchData.value || []).find((it: any) => it.name === fileName);
              if (match) {
                const parentPath = match.parentReference?.path ?? '';
                const normalizedParentPath = parentPath.replace(/^\/drives?\/[^/]+\/root:/, '').replace(/^\/+/, '');
                return {
                  driveId: match.parentReference?.driveId,
                  driveRootUrl,
                  path: `${normalizedParentPath}/${match.name}`.replace(/^\/+/, ''),
                };
              }
            }
          } catch {
            // fall through to generic sharing resolution below
          }
        }
      } else {
        const genericWeb = normalizeSharePointWebUrl(value);
        if (genericWeb) {
          return { driveRootUrl: genericWeb.driveRootUrl, path: genericWeb.path };
        }
      }

    } catch {
      // ignore URL parse errors and continue to generic sharing resolution
    }

    // Fallback to resolving a sharing URL via Graph if previous attempts didn't work
    const shareItem = await resolveSharePointSharingUrl(msToken, value);
    const shareItemPath = shareItem.parentReference?.path;
    if (!shareItemPath) {
      throw new Error(`Unable to resolve path from SharePoint sharing URL: ${rawValue}`);
    }
    const normalizedParentPath = shareItemPath.replace(/^\/drives?\/[^/]+\/root:/, '').replace(/^\/+/, '');
    return {
      driveId: shareItem.parentReference?.driveId,
      path: `${normalizedParentPath}/${shareItem.name}`.replace(/^\/+/, ''),
    };
  }
  return { path: value.replace(/^\/+/, '') };
}

export async function joinSharePointPath(msToken: string, basePath: string, relativePath: string): Promise<ResolvedSharePointPath> {
  const base = await resolveSharePointPath(basePath, msToken);
  const normalizedBase = base.path.replace(/[\/]+$/g, '');
  const normalizedRelative = relativePath.replace(/^[\/]+/g, '');
  return {
    driveId: base.driveId,
    driveRootUrl: base.driveRootUrl,
    path: `${normalizedBase}/${normalizedRelative}`,
  };
}


async function getDriveItemByPath(msToken: string, driveRoot: string, itemPath: string, driveId?: string, driveRootUrl?: string): Promise<{ id: string; name: string; webUrl: string }> {
  const path = itemPath.replace(/^\/+/, '');
  const url = driveId
    ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(driveId)}/root:/${encodeURI(path)}`
    : driveRootUrl
      ? `${driveRootUrl}/root:/${encodeURI(path)}`
      : `${driveRoot}/root:/${encodeURI(path)}`;
  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  return await res.json() as { id: string; name: string; webUrl: string };
}

export interface SharePointFileRef {
  driveId: string;
  itemId: string;
  name: string;
  webUrl?: string;
  folderName?: string;
}

export interface SiblingFileInfo extends SharePointFileRef {
  webUrl: string;
  lastModified: string;
  lastModifiedBy?: string;
  folderName?: string;
}

/** Files in the same folder as `fileUrl`, newest first. `currentName` is the file the link points to. */
export async function listSiblingFiles(msToken: string, fileUrl: string): Promise<{ files: SiblingFileInfo[]; currentName: string }> {
  const resolved = await resolveSharePointPath(fileUrl, msToken);
  const segments = resolved.path.replace(/^\/+|\/+$/g, '').split('/');
  const currentName = segments.pop() || '';
  const files = await listFilesInResolvedFolder(msToken, { ...resolved, path: segments.join('/') });
  return { files, currentName };
}

/** Files in `subFolder` under `mainFolder` (a SharePoint link or path), newest first. */
export async function listFolderFiles(msToken: string, mainFolder: string, subFolder: string): Promise<SiblingFileInfo[]> {
  const resolved = await joinSharePointPath(msToken, mainFolder, subFolder);
  return listFilesInResolvedFolder(msToken, resolved);
}

/** Files from several article subfolders. A missing or empty folder is skipped. */
export async function listFoldersFiles(msToken: string, mainFolder: string, subFolders: string[]): Promise<SiblingFileInfo[]> {
  const groups = await Promise.all(subFolders.map(async (subFolder) => {
    try {
      const files = await listFolderFiles(msToken, mainFolder, subFolder);
      return files.map((file) => ({ ...file, folderName: subFolder }));
    } catch {
      return [] as SiblingFileInfo[];
    }
  }));
  return groups.flat();
}

/** Files in the first child folder of `mainFolder` whose name matches `folderMatch`. */
export async function listMatchingSubfolderFiles(
  msToken: string,
  mainFolder: string,
  folderMatch: RegExp,
): Promise<SiblingFileInfo[]> {
  const resolved = await resolveSharePointPath(mainFolder, msToken);
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const folderPath = resolved.path.replace(/^\/+|\/+$/g, '');
  const base = resolved.driveId
    ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(resolved.driveId)}`
    : resolved.driveRootUrl ?? driveRoot;
  const folderUrl = folderPath ? `${base}/root:/${encodeURI(folderPath)}:/children` : `${base}/root/children`;
  const res = await fetch(`${folderUrl}?$select=id,name,folder,parentReference&$top=200`, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  const data = await res.json() as {
    value: Array<{ name: string; folder?: unknown }>;
  };
  const match = (data.value || []).find((item) => item.folder && folderMatch.test(item.name));
  if (!match) {
    throw new Error(`No folder matching ${folderMatch} under article folder`);
  }
  return listFilesInResolvedFolder(msToken, {
    ...resolved,
    path: `${folderPath}/${match.name}`.replace(/^\/+/, ''),
  });
}

export async function downloadDriveItemContent(msToken: string, file: SharePointFileRef): Promise<ArrayBuffer> {
  if (!file.driveId || !file.itemId) {
    throw new Error(`Cannot download ${file.name || 'file'}: missing drive/item id`);
  }
  const url = `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(file.driveId)}/items/${encodeURIComponent(file.itemId)}/content`;
  const res = await fetch(url, { headers: { Authorization: `Bearer ${msToken}` } });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  return res.arrayBuffer();
}

async function listFilesInResolvedFolder(msToken: string, resolved: ResolvedSharePointPath): Promise<SiblingFileInfo[]> {
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const folderPath = resolved.path.replace(/^\/+|\/+$/g, '');
  const base = resolved.driveId
    ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(resolved.driveId)}`
    : resolved.driveRootUrl ?? driveRoot;
  const folderUrl = folderPath ? `${base}/root:/${encodeURI(folderPath)}:/children` : `${base}/root/children`;
  const res = await fetch(`${folderUrl}?$select=id,name,webUrl,lastModifiedDateTime,lastModifiedBy,file,parentReference&$top=200`, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  const data = await res.json() as {
    value: Array<{
      id: string;
      name: string;
      webUrl: string;
      lastModifiedDateTime: string;
      lastModifiedBy?: { user?: { displayName?: string } };
      file?: unknown;
      parentReference?: { driveId?: string };
    }>;
  };
  const files = data.value
    .filter((item) => item.file && !item.name.startsWith('~$'))
    .map((item) => ({
      driveId: item.parentReference?.driveId || resolved.driveId || '',
      itemId: item.id,
      name: item.name,
      webUrl: item.webUrl,
      lastModified: item.lastModifiedDateTime,
      lastModifiedBy: item.lastModifiedBy?.user?.displayName,
    }))
    .sort((a, b) => b.lastModified.localeCompare(a.lastModified));
  return files;
}

async function resolveDriveIdForRoot(msToken: string, driveRootUrl: string): Promise<string> {
  const res = await fetch(`${driveRootUrl}?$select=id`, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || res.statusText);
  }
  const data = await res.json() as { id: string };
  return data.id;
}

interface WaitFileResultRes {
  webUrl: string;
  status: string;  //"failed",
  error: {
    code: string;  //"nameAlreadyExists",
    message: string; //"Name already exists",
    target: string; //;"01BDEZ3HBZS2ZJTK6F5RHYYUWYSG65AZTZ"
   }
}
async function waitForGraphCopyCompletion(location: string, authHeaders: Record<string, string>, log:DebugLog): Promise<string> {
  const start = Date.now();
  while (true) {
    const res = await fetch(location, { headers: authHeaders });
    if (res.status === 202) {
      log.doLog(`Waiting ${location}`)
      if (Date.now() - start > 20000) {
        log.doLog(`Waiting ${location} Tiomeout!!`)
        throw new Error('Timed out waiting for Graph copy operation to complete');
      }
      await new Promise((resolve) => setTimeout(resolve, 500));
      continue;
    }
    if (!res.ok) {
      const body = await res.json().catch(() => ({}));
      log.doLog(`Waiting ${location} error! ${(body as any).error}`)
      //throw new Error((body as any)?.error?.message || res.statusText);
      return location;
    }
    const rr = await res.json() as WaitFileResultRes;
    log.doLog(`Waiting ${location} got res ${JSON.stringify(rr)}`);
    if (rr.status === 'failed' || rr.status === 'inProgress') {
      continue;
    }
    return location;
  }
}

interface DebugLog {
    doLog: (msg: string, critical?: boolean) => void;
}

export async function copySharePointFile(
  msToken: string,
  sourceFile: string | SharePointFileRef,
  destinationFolderUrl: string,
  log: DebugLog
): Promise<string> {
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const sourceFileUrl = typeof sourceFile === 'string' ? sourceFile : sourceFile.name;
  const destinationPathResult = await resolveSharePointPath(destinationFolderUrl, msToken);
  const destPath = destinationPathResult.path.replace(/\/+$/, '');

  let sourceItem: { id: string; name: string };
  let sourceDriveRoot: string;
  if (typeof sourceFile === 'string') {
    const sourcePathResult = await resolveSharePointPath(sourceFile, msToken);
    sourceItem = await getDriveItemByPath(
      msToken,
      driveRoot,
      sourcePathResult.path,
      sourcePathResult.driveId,
      sourcePathResult.driveRootUrl,
    );
    sourceDriveRoot = sourcePathResult.driveId
      ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(sourcePathResult.driveId)}`
      : sourcePathResult.driveRootUrl ?? driveRoot;
  } else {
    sourceItem = { id: sourceFile.itemId, name: sourceFile.name };
    sourceDriveRoot = sourceFile.driveId
      ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(sourceFile.driveId)}`
      : driveRoot;
  }

  log.doLog(`Copy share point file ${sourceFileUrl} to ${destinationFolderUrl} resolved sourceItem ${sourceItem?.name}`);

  const sourceInfoRes = await fetch(`${sourceDriveRoot}/items/${encodeURIComponent(sourceItem.id)}?$select=webUrl,parentReference`, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (sourceInfoRes.ok) {
    const sourceInfo = await sourceInfoRes.json() as { webUrl: string; parentReference?: { path?: string } };
    const sourceFolder = decodeURIComponent(sourceInfo.parentReference?.path ?? '')
      .replace(/^\/drives?\/[^/]+\/root:/, '').replace(/^\/drive\/root:/, '').replace(/^\/+|\/+$/g, '');
    if (sourceFolder && sourceFolder.toLowerCase() === destPath.replace(/^\/+/, '').toLowerCase()) {
      log.doLog(`Copy share point file: ${sourceItem.name} is already in ${destPath}, using it without copying`);
      return sourceInfo.webUrl;
    }
  }

  const destinationDriveId = destinationPathResult.driveId
    ?? (destinationPathResult.driveRootUrl ? await resolveDriveIdForRoot(msToken, destinationPathResult.driveRootUrl) : undefined);
  const parentReference = {
    driveId: destinationDriveId,
    path: destPath ? `/drive/root:/${destPath}` : '/drive/root:',
  };
  const copyRes = await fetch(`${sourceDriveRoot}/items/${encodeURIComponent(sourceItem.id)}/copy?@microsoft.graph.conflictBehavior=replace`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${msToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      parentReference,
      name: sourceItem.name,
    }),
  });
  if (!copyRes.ok && copyRes.status !== 202) {
    log.doLog(`Copy share point file ${sourceFileUrl} to ${destinationFolderUrl} copy error`);
    const body = await copyRes.json().catch(() => ({}));
    throw new Error((body as any)?.error?.message || copyRes.statusText);
  }
  const location = copyRes.headers.get('Location');
  if (!location) {
    log.doLog(`Copy share point file ${sourceFileUrl} to ${destinationFolderUrl} no location`);
    throw new Error('Graph copy response did not include Location header');
  }
  log.doLog(`Copy share point file ${sourceFileUrl} to ${destinationFolderUrl} got location ${location}`);
  const result = await waitForGraphCopyCompletion(location, { Authorization: `Bearer ${msToken}` }, log);
  //result has this format:   {
//   "@odata.context": "https://acccnusa.sharepoint.com/sites/enyueditors/_api/v2.1/$metadata#drives('b!xwQ0UHWhIEWIjAbRaEc163pG3pJF4mNMiu8wVwNbWg1l_K7CJIsATIcOLrIKBWJY')/operations/$entity",
//   "id": "70f2a6d4-2472-4f48-b0c4-c9e8c9067f99",
//   "createdDateTime": "0001-01-01T00:00:00Z",
//   "lastActionDateTime": "0001-01-01T00:00:00Z",
//   "status": "failed",
//   "error": {
//     "code": "nameAlreadyExists",
//     "message": "Name already exists",
//     "target": "01BDEZ3HBZS2ZJTK6F5RHYYUWYSG65AZTZ"
//   }
  // }
  
  // After the copy operation completes, resolve the newly copied item's webUrl
  try {
    const itemPath = `${destPath}/${sourceItem.name}`.replace(/^\/+/, '');
    const newItem = await getDriveItemByPath(
      msToken,
      driveRoot,
      itemPath,
      destinationDriveId,
      destinationPathResult.driveRootUrl,
    );
    return newItem.webUrl;
  } catch (err) {
    // If we fail to resolve the copied item for any reason, fall back to returning
    // the operation location (so callers still get a non-empty string) and log.
    log.doLog(`copySharePointFile: failed to resolve copied item webUrl: ${(err as any)?.message || err}`);
    return result;
  }
}

export type SharePointFolderRef = {
  id: string;
  name: string;
  webUrl: string;
};

async function readGraphError(res: Response): Promise<string> {
  const body = await res.json().catch(() => ({})) as { error?: { message?: string } };
  return body.error?.message || res.statusText || `HTTP ${res.status}`;
}

/** Find an existing child folder by name, or create it if missing. */
async function ensureSharePointChildFolder(
  msToken: string,
  driveRoot: string,
  parentId: string | 'root',
  folderName: string,
): Promise<SharePointFolderRef> {
  const name = folderName.trim();
  if (!name) throw new Error('Folder name cannot be empty.');
  const headers = { Authorization: `Bearer ${msToken}` };
  const encoded = encodeURIComponent(name);
  const getUrl = parentId === 'root'
    ? `${driveRoot}/root:/${encoded}?$select=id,name,webUrl,folder`
    : `${driveRoot}/items/${encodeURIComponent(parentId)}:/${encoded}?$select=id,name,webUrl,folder`;

  const existing = await fetch(getUrl, { headers });
  if (existing.ok) {
    const data = await existing.json() as SharePointFolderRef & { folder?: unknown };
    if (!data.folder) {
      throw new Error(`A file named "${name}" already exists on SharePoint where a folder is needed.`);
    }
    return { id: data.id, name: data.name, webUrl: data.webUrl };
  }
  if (existing.status !== 404) {
    throw new Error(`Could not check SharePoint folder "${name}": ${await readGraphError(existing)}`);
  }

  const createUrl = parentId === 'root'
    ? `${driveRoot}/root/children`
    : `${driveRoot}/items/${encodeURIComponent(parentId)}/children`;
  const created = await fetch(createUrl, {
    method: 'POST',
    headers: { ...headers, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      name,
      folder: {},
      '@microsoft.graph.conflictBehavior': 'fail',
    }),
  });
  if (created.ok) {
    const data = await created.json() as SharePointFolderRef;
    return { id: data.id, name: data.name, webUrl: data.webUrl };
  }
  if (created.status === 409) {
    const retry = await fetch(getUrl, { headers });
    if (retry.ok) {
      const data = await retry.json() as SharePointFolderRef;
      return { id: data.id, name: data.name, webUrl: data.webUrl };
    }
  }
  throw new Error(`Could not create SharePoint folder "${name}": ${await readGraphError(created)}`);
}

/** Ensure every folder segment in a slash-delimited path (e.g. `General/Enyu 2026/2026-12`) exists. */
export async function ensureSharePointFolderPath(
  msToken: string,
  folderPath: string,
): Promise<SharePointFolderRef> {
  const segments = folderPath.replace(/^\/+|\/+$/g, '').split('/').map((s) => s.trim()).filter(Boolean);
  if (segments.length === 0) {
    throw new Error('SharePoint folder path cannot be empty.');
  }
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  let current: SharePointFolderRef | null = null;
  for (const segment of segments) {
    current = await ensureSharePointChildFolder(msToken, driveRoot, current ? current.id : 'root', segment);
  }
  return current!;
}

const SIMPLE_UPLOAD_LIMIT_BYTES = 4 * 1024 * 1024;
const UPLOAD_CHUNK_SIZE_BYTES = 10 * 320 * 1024; // 3.2 MiB (multiple of 320 KiB required by Graph)

/** Upload a browser File into a SharePoint folder keeping its original filename. */
export async function uploadFileToSharePointFolder(
  msToken: string,
  folderId: string,
  file: File,
  driveId?: string,
): Promise<{ id: string; name: string; webUrl: string }> {
  const driveRoot = driveId
    ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(driveId)}`
    : await resolveSiteGraphDriveRoot(msToken);
  const safeName = file.name.replace(/[/\\]+/g, '_').trim() || 'upload';
  const encodedName = encodeURIComponent(safeName);

  if (file.size <= SIMPLE_UPLOAD_LIMIT_BYTES) {
    const res = await fetch(
      `${driveRoot}/items/${encodeURIComponent(folderId)}:/${encodedName}:/content`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${msToken}`,
          'Content-Type': file.type || 'application/octet-stream',
        },
        body: await file.arrayBuffer(),
      },
    );
    if (!res.ok) {
      throw new Error(`Could not upload "${safeName}": ${await readGraphError(res)}`);
    }
    const data = await res.json() as { id: string; name: string; webUrl: string };
    return { id: data.id, name: data.name, webUrl: data.webUrl };
  }

  const sessionRes = await fetch(
    `${driveRoot}/items/${encodeURIComponent(folderId)}:/${encodedName}:/createUploadSession`,
    {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${msToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        item: {
          '@microsoft.graph.conflictBehavior': 'replace',
          name: safeName,
        },
      }),
    },
  );
  if (!sessionRes.ok) {
    throw new Error(`Could not start upload for "${safeName}": ${await readGraphError(sessionRes)}`);
  }
  const session = await sessionRes.json() as { uploadUrl?: string };
  if (!session.uploadUrl) {
    throw new Error(`SharePoint did not return an uploadUrl for "${safeName}".`);
  }

  let offset = 0;
  let uploaded: { id?: string; name?: string; webUrl?: string } | null = null;
  while (offset < file.size) {
    const end = Math.min(offset + UPLOAD_CHUNK_SIZE_BYTES, file.size);
    const chunk = await file.slice(offset, end).arrayBuffer();
    const putRes = await fetch(session.uploadUrl, {
      method: 'PUT',
      headers: {
        'Content-Length': String(chunk.byteLength),
        'Content-Range': `bytes ${offset}-${end - 1}/${file.size}`,
      },
      body: chunk,
    });
    if (!putRes.ok && putRes.status !== 202) {
      throw new Error(`Upload failed for "${safeName}": ${await readGraphError(putRes)}`);
    }
    if (putRes.status === 200 || putRes.status === 201) {
      uploaded = await putRes.json() as { id?: string; name?: string; webUrl?: string };
    }
    offset = end;
  }

  return {
    id: uploaded?.id || '',
    name: uploaded?.name || safeName,
    webUrl: uploaded?.webUrl || '',
  };
}

/** Upload into the same SharePoint folder as `source`, leaving `source` itself in place. */
export async function uploadFileNextToDriveItem(
  msToken: string,
  source: SharePointFileRef,
  file: File,
): Promise<SiblingFileInfo> {
  if (!source.driveId || !source.itemId) {
    throw new Error(`Cannot find the folder of ${source.name || 'the PDF'}.`);
  }
  const infoRes = await fetch(
    `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(source.driveId)}/items/${encodeURIComponent(source.itemId)}?$select=parentReference`,
    { headers: { Authorization: `Bearer ${msToken}` } },
  );
  if (!infoRes.ok) {
    const body = await infoRes.json().catch(() => ({}));
    throw new Error((body as { error?: { message?: string } })?.error?.message || infoRes.statusText);
  }
  const info = await infoRes.json() as { parentReference?: { id?: string; driveId?: string } };
  const folderId = info.parentReference?.id;
  const driveId = info.parentReference?.driveId || source.driveId;
  if (!folderId) {
    throw new Error(`Cannot find the folder of ${source.name}.`);
  }
  const saved = await uploadFileToSharePointFolder(msToken, folderId, file, driveId);
  return {
    driveId,
    itemId: saved.id,
    name: saved.name,
    webUrl: saved.webUrl,
    lastModified: new Date().toISOString(),
    folderName: source.folderName,
  };
}

export type CreateProjectFromScratchResult = {
  folderId: string;
  folderName: string;
  fullPath: string;
  webUrl: string;
  sharingUrl: string;
  uploadedFiles: string[];
  sharingWarning?: string;
};

/**
 * Create `<parentPath>/<folderName>` on SharePoint, create all project subfolders,
 * upload the given files into `uploadSubfolder`, and return an organization sharing link.
 */
export async function createProjectFolderFromScratch(
  msToken: string,
  options: {
    parentPath: string;
    folderName: string;
    subfolders: readonly string[];
    uploadSubfolder: string;
    files: File[];
    onProgress?: (message: string) => void;
  },
): Promise<CreateProjectFromScratchResult> {
  const { parentPath, folderName, subfolders, uploadSubfolder, files, onProgress } = options;
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);

  onProgress?.(`Checking SharePoint folder ${parentPath}…`);
  const parentFolder = await ensureSharePointFolderPath(msToken, parentPath);

  onProgress?.(`Creating project folder “${folderName}”…`);
  const projectFolder = await ensureSharePointChildFolder(msToken, driveRoot, parentFolder.id, folderName);

  onProgress?.(`Creating ${subfolders.length} subfolders…`);
  const createdSubfolders = await Promise.all(
    subfolders.map((sub) => ensureSharePointChildFolder(msToken, driveRoot, projectFolder.id, sub)),
  );
  const uploadTarget = createdSubfolders.find((item) => item.name === uploadSubfolder)
    || await ensureSharePointChildFolder(msToken, driveRoot, projectFolder.id, uploadSubfolder);

  const uploadedFiles: string[] = [];
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    onProgress?.(`Uploading ${file.name} (${i + 1}/${files.length})…`);
    const saved = await uploadFileToSharePointFolder(msToken, uploadTarget.id, file);
    uploadedFiles.push(saved.name);
  }

  onProgress?.('Creating SharePoint sharing link…');
  let sharingUrl = projectFolder.webUrl;
  let sharingWarning: string | undefined;
  try {
    sharingUrl = await createSharePointFolderSharingUrl(msToken, projectFolder.id);
  } catch (error) {
    sharingWarning = (error as Error)?.message || String(error);
  }

  return {
    folderId: projectFolder.id,
    folderName: projectFolder.name,
    fullPath: `${parentPath.replace(/\/+$/, '')}/${projectFolder.name}`,
    webUrl: projectFolder.webUrl,
    sharingUrl,
    uploadedFiles,
    sharingWarning,
  };
}

/**
 * Move a project's SharePoint folder to the SharePoint Recycle Bin.
 * Refuses to delete top-level year/month folders (requires a project folder inside them).
 */
export async function deleteSharePointProjectFolder(
  msToken: string,
  folderUrl: string,
): Promise<{ path: string }> {
  const driveRoot = await resolveSiteGraphDriveRoot(msToken);
  const resolved = await resolveSharePointPath(folderUrl, msToken);
  const cleanPath = resolved.path.replace(/^\/+|\/+$/g, '');
  const segments = cleanPath.split('/').filter(Boolean);
  const last = segments[segments.length - 1] || '';
  const isProtectedParent = segments.length < 3
    || /^general$/i.test(last)
    || /^enyu\s*\d{4}$/i.test(last)
    || /^\d{4}-\d{1,2}$/.test(last);
  if (isProtectedParent) {
    throw new Error(`Refused to delete protected SharePoint folder: ${cleanPath || '(root)'}`);
  }

  const encodedPath = segments.map(encodeURIComponent).join('/');
  const itemBase = resolved.driveId
    ? `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(resolved.driveId)}`
    : (resolved.driveRootUrl || driveRoot);
  const getRes = await fetch(`${itemBase}/root:/${encodedPath}?$select=id,name,folder`, {
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (getRes.status === 404) {
    return { path: cleanPath };
  }
  if (!getRes.ok) {
    throw new Error(`Could not locate SharePoint folder "${cleanPath}": ${await readGraphError(getRes)}`);
  }
  const item = await getRes.json() as { id?: string; folder?: unknown };
  if (!item.id || !item.folder) {
    throw new Error(`SharePoint item at "${cleanPath}" is not a folder.`);
  }
  const delRes = await fetch(`${itemBase}/items/${encodeURIComponent(item.id)}`, {
    method: 'DELETE',
    headers: { Authorization: `Bearer ${msToken}` },
  });
  if (!delRes.ok && delRes.status !== 204) {
    throw new Error(`Could not delete SharePoint folder "${cleanPath}": ${await readGraphError(delRes)}`);
  }
  return { path: cleanPath };
}
