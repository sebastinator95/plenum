// Anfragen zum Anlegen eines Termins. Ohne Electron-Abhängigkeit, damit die Tests sie direkt laden.
import type { CalendarEvent, EventReply, NewCalendarEvent } from '@shared/types'
import { msg, t, type Msg } from '@shared/i18n'
import { mapAttendees } from '@shared/attendees'

const pad = (n: number) => String(n).padStart(2, '0')

// Zeitpunkt als UTC ohne Zeitzonenangabe, dazu timeZone "UTC"
function utc(ms: number): string {
  return new Date(ms).toISOString().replace(/\.\d{3}Z$/, '')
}

// Ganztägig zählen Kalendertage, nicht Zeitpunkte: Mitternacht des lokalen Tages, ebenfalls mit "UTC".
// So steht der Termin bei jedem Empfänger an genau diesen Tagen.
function localDay(ms: number): string {
  const d = new Date(ms)
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T00:00:00`
}

function when(ev: NewCalendarEvent, ms: number): string {
  return ev.isAllDay ? localDay(ms) : utc(ms)
}

// Microsoft Graph, POST /v1.0/me/events
export function graphEventBody(ev: NewCalendarEvent): Record<string, unknown> {
  return {
    subject: ev.subject,
    ...(ev.body ? { body: { contentType: 'text', content: ev.body } } : {}),
    start: { dateTime: when(ev, ev.start), timeZone: 'UTC' },
    end: { dateTime: when(ev, ev.end), timeZone: 'UTC' },
    isAllDay: ev.isAllDay,
    ...(ev.location ? { location: { displayName: ev.location } } : {}),
    attendees: ev.attendees.map((address) => ({ emailAddress: { address }, type: 'required' })),
    ...(ev.teamsMeeting ? { isOnlineMeeting: true, onlineMeetingProvider: 'teamsForBusiness' } : {})
  }
}

// Outlook REST v2.0, POST /api/v2.0/me/events: dieselben Felder in PascalCase
export function outlookEventBody(ev: NewCalendarEvent): Record<string, unknown> {
  return {
    Subject: ev.subject,
    ...(ev.body ? { Body: { ContentType: 'Text', Content: ev.body } } : {}),
    Start: { DateTime: when(ev, ev.start), TimeZone: 'UTC' },
    End: { DateTime: when(ev, ev.end), TimeZone: 'UTC' },
    IsAllDay: ev.isAllDay,
    ...(ev.location ? { Location: { DisplayName: ev.location } } : {}),
    Attendees: ev.attendees.map((Address) => ({ EmailAddress: { Address }, Type: 'Required' })),
    ...(ev.teamsMeeting ? { IsOnlineMeeting: true, OnlineMeetingProvider: 'TeamsForBusiness' } : {})
  }
}

// Ein Weg zum Anlegen darf nur dann zum nächsten weiterreichen, wenn sicher nichts angelegt wurde:
// kein Token oder Endpunkt (0), keine Berechtigung (401, 403), unbekannter Pfad (404, 405).
// Bei Zeitüberschreitung oder Serverfehler könnte der Termin trotzdem entstanden sein.
export function mayTryNextWriter(status: number): boolean {
  return status === 0 || status === 401 || status === 403 || status === 404 || status === 405
}

export const NO_CALENDAR_TOKEN = msg(
  'Termin nicht angelegt: Die Teams-Web-App hat für dieses Konto noch keinen Kalenderzugriff angefordert. Versuche es in ein paar Minuten erneut.'
)

// Texte für die Fehlermeldungen von firstWriter, je nachdem, was angelegt oder verschickt wird.
// unclear enthält den Platzhalter {errors}.
export interface WriteTexts {
  noToken: Msg
  failed: Msg
  unclear: Msg
}

export const EVENT_TEXTS: WriteTexts = {
  noToken: NO_CALENDAR_TOKEN,
  failed: msg('Termin nicht angelegt'),
  unclear: msg('Unklar, ob der Termin angelegt wurde ({errors}). Sieh im Kalender nach, bevor du es noch einmal versuchst.')
}

// Die Wege der Reihe nach versuchen. Fehler ohne HTTP-Status (Netz, Zeitüberschreitung) beenden die Reihe.
export async function firstWriter<T>(tries: [string, () => Promise<T>][], texts: WriteTexts = EVENT_TEXTS): Promise<{ source: string; data: T }> {
  const errors: string[] = []
  let status = 0
  for (const [name, run] of tries) {
    try {
      return { source: name, data: await run() }
    } catch (e) {
      status = typeof (e as { status?: unknown }).status === 'number' ? (e as { status: number }).status : -1
      errors.push(`${name}: ${(e as Error).message}`)
      if (!mayTryNextWriter(status)) break
    }
  }
  // status: der des letzten Versuchs, damit der Fehler als Dienstfehler (ApiError) zählt
  // Netzfehler, Zeitüberschreitung, Serverfehler: Der Schreibvorgang kann trotzdem geklappt haben
  const unclear = status === -1 || status === 408 || status >= 500
  const list = errors.join('; ')
  const message = !errors.length ? t(texts.noToken) : unclear ? t(texts.unclear, { errors: list }) : `${t(texts.failed)} (${list})`
  throw Object.assign(new Error(message), { status })
}

// Antwort auf eine Einladung: POST …/events/{id}/accept, tentativelyAccept oder decline
export const REPLY_ACTION: Record<'graph' | 'outlook', Record<EventReply, string>> = {
  graph: { accepted: 'accept', tentative: 'tentativelyAccept', declined: 'decline' },
  outlook: { accepted: 'accept', tentative: 'tentativelyaccept', declined: 'decline' }
}

export const REPLY_TEXTS: WriteTexts = {
  noToken: msg('Nicht geantwortet: Die Teams-Web-App hat für dieses Konto noch keinen Kalenderzugriff angefordert. Versuche es in ein paar Minuten erneut.'),
  failed: msg('Nicht geantwortet'),
  unclear: msg('Unklar, ob die Antwort angekommen ist ({errors}). Sieh im Kalender nach.')
}

// Zeitpunkt aus Graph oder Outlook. Mit Prefer: outlook.timezone="UTC" fehlt die Zeitzone, gemeint ist UTC.
function eventTime(v: string | undefined): number {
  if (!v) return NaN
  return Date.parse(v + (/[zZ]|[+-]\d\d:\d\d$/.test(v) ? '' : 'Z'))
}

// Termin aus Graph (camelCase) oder Outlook REST (PascalCase oder schon camelize't)
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function mapGraphEvent(e: any): CalendarEvent {
  const organizerEmail: string | undefined = e.organizer?.emailAddress?.address ?? e.Organizer?.EmailAddress?.Address
  const response: string | undefined = e.responseStatus?.response ?? e.ResponseStatus?.Response
  const isOrganizer = e.isOrganizer ?? e.IsOrganizer
  return {
    id: e.id ?? e.Id,
    subject: e.subject ?? e.Subject ?? t('(Kein Titel)'),
    start: eventTime(e.start?.dateTime ?? e.Start?.DateTime),
    end: eventTime(e.end?.dateTime ?? e.End?.DateTime),
    isAllDay: !!(e.isAllDay ?? e.IsAllDay),
    location: e.location?.displayName ?? e.Location?.DisplayName,
    organizer: e.organizer?.emailAddress?.name ?? e.Organizer?.EmailAddress?.Name,
    organizerEmail,
    joinUrl: e.onlineMeeting?.joinUrl ?? e.OnlineMeeting?.JoinUrl ?? e.onlineMeetingUrl ?? undefined,
    isOnlineMeeting: !!(e.isOnlineMeeting ?? e.IsOnlineMeeting),
    isCancelled: !!(e.isCancelled ?? e.IsCancelled),
    showAs: e.showAs ?? e.ShowAs,
    // Manche Antworten nennen nur isOrganizer, nicht die Antwort „organizer“
    myResponse: isOrganizer === true && (!response || response.toLowerCase() === 'none') ? 'organizer' : response,
    isPrivate: (e.sensitivity ?? '') === 'private',
    iCalUId: e.iCalUId ?? e.ICalUId ?? undefined,
    attendees: mapAttendees(e.attendees ?? e.Attendees, organizerEmail)
  }
}
