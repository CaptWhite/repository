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
  type: 'folder' | 'pdf';
  size?: number;
  webUrl?: string;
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

const localResourceFiles = import.meta.glob('./files/*.json', {
  eager: true,
  import: 'default'
}) as Record<string, BibliotecaFile>;

export function getLocalResourceFile(resourcePath: string | undefined, resourceName: string): BibliotecaFile {
  const fileName = resourcePath?.replaceAll('\\', '/').split('/').pop() || `${resourceName}.json`;
  const resource = localResourceFiles[`./files/${fileName}`];

  if (!resource) {
    throw new Error(`No se ha encontrado el fichero local del recurso "${resourceName}".`);
  }

  return resource;
}

export async function getLibraryContents(library: BibliotecaFile): Promise<LibraryEntry[]> {
  return library.entries
    .filter(entry => entry.type === 'folder' ||
      entry.mimeType === 'application/pdf' ||
      entry.name.toLowerCase().endsWith('.pdf'))
    .map(entry => ({
      id: entry.id,
      name: entry.name,
      path: entry.path,
      drivePath: library.source?.path
        ? `${library.source.path}/${entry.path}`
        : undefined,
      type: entry.type === 'folder' ? 'folder' : 'pdf',
      size: entry.size,
      webUrl: entry.webUrl
    }));
}

export async function downloadPdf(
  authProvider: AuthCodeMSALBrowserAuthenticationProvider,
  itemId: string,
  drivePath?: string
): Promise<Blob> {
  ensureClient(authProvider);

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
