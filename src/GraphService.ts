// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// <GetUserSnippet>
import { Client, GraphRequestOptions, PageCollection, PageIterator, ResponseType } from '@microsoft/microsoft-graph-client';
import { AuthCodeMSALBrowserAuthenticationProvider } from '@microsoft/microsoft-graph-client/authProviders/authCodeMsalBrowser';
import { endOfWeek, startOfWeek } from 'date-fns';
import { fromZonedTime } from 'date-fns-tz';
import { User, Event } from '@microsoft/microsoft-graph-types';

let graphClient: Client | undefined = undefined;

function ensureClient(authProvider: AuthCodeMSALBrowserAuthenticationProvider) {
  if (!graphClient) {
    graphClient = Client.initWithMiddleware({
      authProvider: authProvider
    });
  }

  return graphClient;
}

export async function getUser(authProvider: AuthCodeMSALBrowserAuthenticationProvider): Promise<User> {
  ensureClient(authProvider);

  // Return the /me API endpoint result as a User object
  const user: User = await graphClient!.api('/me')
    // Only retrieve the specific fields needed
    .select('displayName,mail,mailboxSettings,userPrincipalName')
    .get();

  return user;
}
// </GetUserSnippet>

export type LibraryEntry = {
  id: string;
  name: string;
  path: string;
  drivePath?: string;
  type: 'folder' | 'file';
  size?: number;
  webUrl?: string;
  mimeType?: string | null;
  sharedUrl?: string;
};

type BibliotecaFileEntry = {
  id: string;
  name: string;
  path: string;
  type: 'folder' | 'file';
  size?: number;
  webUrl?: string;
  mimeType?: string | null;
};

type BibliotecaFile = {
  source?: {
    path?: string;
  };
  entries: BibliotecaFileEntry[];
};

function encodeDrivePath(drivePath: string): string {
  return drivePath
    .split('/')
    .filter(Boolean)
    .map(segment => encodeURIComponent(segment))
    .join('/');
}

function normalizePath(value: string | undefined): string {
  return (value || '')
    .replaceAll('\\', '/')
    .replace(/^\/+|\/+$/g, '');
}

function joinDrivePath(...parts: Array<string | undefined>): string | undefined {
  const result = parts
    .map(normalizePath)
    .filter(Boolean)
    .join('/');

  return result || undefined;
}

function getResourceRelativePath(library: BibliotecaFile, resourceName: string): string {
  const sourcePath = normalizePath(library.source?.path);
  const configuredPath = normalizePath(resourceName);

  if (!configuredPath) {
    return configuredPath;
  }

  if (sourcePath) {
    const sourcePrefix = `${sourcePath}/`;
    if (configuredPath.toLowerCase() === sourcePath.toLowerCase()) {
      return '';
    }

    if (configuredPath.toLowerCase().startsWith(sourcePrefix.toLowerCase())) {
      return configuredPath.substring(sourcePrefix.length);
    }
  }

  // Los JSON de recursos compartidos pueden incluir un directorio raíz que
  // no aparece en resourceName. Por ejemplo:
  // resourceName: "Biblioteca de Ciencias/Álgebra"
  // JSON:          "Biblioteca/Biblioteca de Ciencias/Álgebra"
  const configuredPathLower = configuredPath.toLowerCase();
  const matchingEntry = library.entries.find(entry => {
    const entryPath = normalizePath(entry.path).toLowerCase();
    return entryPath === configuredPathLower ||
      entryPath.endsWith('/' + configuredPathLower) ||
      entryPath.includes('/' + configuredPathLower + '/');
  });

  if (matchingEntry) {
    const entryPath = normalizePath(matchingEntry.path);
    const markerIndex = entryPath.toLowerCase().indexOf('/' + configuredPathLower);
    return markerIndex >= 0
      ? entryPath.substring(0, markerIndex + 1) + configuredPath
      : entryPath;
  }

  return configuredPath;
}

function isWithinPath(entryPath: string, rootPath: string): boolean {
  const normalizedEntryPath = normalizePath(entryPath).toLowerCase();
  const normalizedRootPath = normalizePath(rootPath).toLowerCase();

  return !normalizedRootPath ||
    normalizedEntryPath === normalizedRootPath ||
    normalizedEntryPath.startsWith(`${normalizedRootPath}/`);
}

const localResourceFiles = import.meta.glob('./files/*.json', {
  eager: true,
  import: 'default'
}) as Record<string, BibliotecaFile>;

type SharedDriveContext = {
  driveId: string;
};

const sharedDriveContexts = new Map<string, Promise<SharedDriveContext>>();

function encodeSharingUrl(sharingUrl: string): string {
  const base64 = window.btoa(unescape(encodeURIComponent(sharingUrl)));
  return 'u!' + base64
    .replace(/=/g, '')
    .replace(/\//g, '_')
    .replace(/\+/g, '-');
}

async function getSharedDriveContext(
  sharingUrl: string
): Promise<SharedDriveContext> {
  const cachedContext = sharedDriveContexts.get(sharingUrl);
  if (cachedContext) {
    return cachedContext;
  }

  const contextPromise = (async () => {
    const encodedSharingUrl = encodeSharingUrl(sharingUrl);
    const sharedItem = await graphClient!
      .api('/shares/' + encodedSharingUrl + '/driveItem')
      .header('Prefer', 'redeemSharingLink')
      .select('id,parentReference,remoteItem')
      .get();

    const remoteItem = sharedItem.remoteItem || sharedItem;
    const itemId = remoteItem.id || sharedItem.id || '';
    const driveId = remoteItem.parentReference?.driveId ||
      sharedItem.parentReference?.driveId ||
      itemId.split('!')[0];

    if (!driveId) {
      throw new Error('No se pudo determinar la unidad del recurso compartido.');
    }

    return { driveId };
  })();

  sharedDriveContexts.set(sharingUrl, contextPromise);
  return contextPromise;
}

export function getLocalResourceFile(resourcePath: string | undefined, resourceName: string): BibliotecaFile {
  const fileName = resourcePath?.replaceAll('\\', '/').split('/').pop() || `${resourceName}.json`;
  const resource = localResourceFiles[`./files/${fileName}`];

  if (!resource) {
    throw new Error(`No se ha encontrado el fichero local del recurso "${resourceName}".`);
  }

  return resource;
}

export async function getLibraryContents(
  library: BibliotecaFile,
  resourceName: string,
  resourceType: 'local' | 'shared' = 'local',
  sharedUrl?: string
): Promise<LibraryEntry[]> {
  const resourcePath = getResourceRelativePath(library, resourceName);

  return library.entries
    .filter(entry => isWithinPath(entry.path, resourcePath))
    .map(entry => ({
      id: entry.id,
      name: entry.name,
      path: entry.path,
      drivePath: joinDrivePath(library.source?.path, entry.path),
      type: entry.type === 'folder' ? 'folder' : 'file',
      size: entry.size,
      webUrl: entry.webUrl,
      mimeType: entry.mimeType,
      sharedUrl: resourceType === 'shared' ? sharedUrl : undefined
    }));
}

export async function downloadPdf(
  authProvider: AuthCodeMSALBrowserAuthenticationProvider,
  itemId: string,
  drivePath?: string,
  sharedUrl?: string
): Promise<Blob> {
  ensureClient(authProvider);

  if (sharedUrl) {
    // Los identificadores exportados por OneDrive personal incluyen el driveId
    // antes de "!", por ejemplo: <driveId>!<itemId>.
    const driveIdFromItem = itemId.includes('!')
      ? itemId.substring(0, itemId.indexOf('!'))
      : undefined;
    const driveId = driveIdFromItem || (await getSharedDriveContext(sharedUrl)).driveId;
    const item = await graphClient!
      .api('/drives/' + encodeURIComponent(driveId) + '/items/' + encodeURIComponent(itemId))
      .query({ '$select': 'id,@microsoft.graph.downloadUrl' })
      .get();
    const downloadUrl = item['@microsoft.graph.downloadUrl'];

    if (downloadUrl) {
      const response = await fetch(downloadUrl);
      if (!response.ok) {
        throw new Error(`Error descargando el fichero compartido (${response.status}).`);
      }

      return response.blob();
    }

    // Algunas respuestas de OneDrive compartido no incluyen
    // @microsoft.graph.downloadUrl. En ese caso se usa el contenido directo.
    return await graphClient!
      .api('/drives/' + encodeURIComponent(driveId) + '/items/' + encodeURIComponent(itemId) + '/content')
      .responseType(ResponseType.BLOB)
      .get();
  }

  const itemPath = drivePath
    ? '/me/drive/root:/' + encodeDrivePath(drivePath) + ':/content'
    : '/me/drive/items/' + encodeURIComponent(itemId) + '/content';

  return await graphClient!
    .api(itemPath)
    .responseType(ResponseType.BLOB)
    .get();
}

// <GetUserWeekCalendarSnippet>
export async function getUserWeekCalendar(authProvider: AuthCodeMSALBrowserAuthenticationProvider,
  timeZone: string): Promise<Event[]> {
  ensureClient(authProvider);

  // Generate startDateTime and endDateTime query params
  // to display a 7-day window
  const now = new Date();
  const startDateTime = fromZonedTime(startOfWeek(now), timeZone).toISOString();
  const endDateTime = fromZonedTime(endOfWeek(now), timeZone).toISOString();

  // GET /me/calendarview?startDateTime=''&endDateTime=''
  // &$select=subject,organizer,start,end
  // &$orderby=start/dateTime
  // &$top=50
  var response: PageCollection = await graphClient!
    .api('/me/calendarview')
    .header('Prefer', `outlook.timezone="${timeZone}"`)
    .query({ startDateTime: startDateTime, endDateTime: endDateTime })
    .select('subject,organizer,start,end')
    .orderby('start/dateTime')
    .top(25)
    .get();

  if (response["@odata.nextLink"]) {
    // Presence of the nextLink property indicates more results are available
    // Use a page iterator to get all results
    var events: Event[] = [];

    // Must include the time zone header in page
    // requests too
    var options: GraphRequestOptions = {
      headers: { 'Prefer': `outlook.timezone="${timeZone}"` }
    };

    var pageIterator = new PageIterator(graphClient!, response, (event) => {
      events.push(event);
      return true;
    }, options);

    await pageIterator.iterate();

    return events;
  } else {

    return response.value;
  }
}
// </GetUserWeekCalendarSnippet>

// <CreateEventSnippet>
export async function createEvent(authProvider: AuthCodeMSALBrowserAuthenticationProvider,
  newEvent: Event): Promise<Event> {
  ensureClient(authProvider);

  // POST /me/events
  // JSON representation of the new event is sent in the
  // request body
  return await graphClient!
    .api('/me/events')
    .post(newEvent);
}
// </CreateEventSnippet>
