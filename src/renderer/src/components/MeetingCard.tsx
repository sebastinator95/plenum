import { Button, Spinner, ToggleButton } from '@fluentui/react-components'
import {
  CalendarArrowRight20Regular,
  CalendarCancel16Regular,
  Checkmark16Regular,
  Clock16Regular,
  Dismiss16Regular,
  Location16Regular,
  Person16Regular,
  QuestionCircle16Regular,
  Video20Regular
} from '@fluentui/react-icons'
import { useEffect, useState } from 'react'
import { attendeeResponse, canRespond } from '@shared/attendees'
import { t, type Msg } from '@shared/i18n'
import type { AttendeeResponse, CalendarEvent, EventReply } from '@shared/types'
import { api } from '../api'
import { ipcErrorText, meetingLink } from '../lib/calendar'
import { clock, fmt } from '../lib/format'
import { useStore } from '../store'

const ANSWER: Record<EventReply, Msg> = { accepted: 'Zugesagt', tentative: 'Mit Vorbehalt', declined: 'Abgelehnt##Termin' }

// Zusagen, Mit Vorbehalt, Ablehnen. Die Antwort geht wie in Outlook („Jetzt senden“) an den Organisator.
export function EventResponse({
  accountId,
  eventId,
  myResponse,
  onReplied
}: {
  accountId: string
  eventId: string
  myResponse?: string
  onReplied?: (reply: EventReply) => void
}): JSX.Element {
  const [current, setCurrent] = useState<AttendeeResponse>(() => attendeeResponse(myResponse))
  const [busy, setBusy] = useState<EventReply | null>(null)
  const [error, setError] = useState<string>()
  useEffect(() => setCurrent(attendeeResponse(myResponse)), [eventId, myResponse])

  const reply = async (r: EventReply) => {
    if (busy || r === current) return
    setBusy(r)
    setError(undefined)
    try {
      await api.respondToEvent(accountId, eventId, r)
      setCurrent(r)
      onReplied?.(r)
    } catch (e) {
      setError(ipcErrorText(e))
    } finally {
      setBusy(null)
    }
  }

  const button = (r: EventReply, label: Msg, icon: JSX.Element) => (
    <ToggleButton
      size="small"
      checked={current === r}
      disabled={!!busy}
      icon={busy === r ? <Spinner size="extra-tiny" /> : icon}
      aria-pressed={current === r}
      onClick={() => void reply(r)}
    >
      {t(label)}
    </ToggleButton>
  )

  return (
    <div className="ev-reply">
      <div className="ev-reply-state">{current === 'none' ? t('Noch nicht beantwortet') : t('Deine Antwort: {answer}', { answer: t(ANSWER[current]) })}</div>
      <div className="ev-reply-buttons">
        {button('accepted', 'Zusagen', <Checkmark16Regular />)}
        {button('tentative', 'Mit Vorbehalt', <QuestionCircle16Regular />)}
        {button('declined', 'Ablehnen', <Dismiss16Regular />)}
      </div>
      {error && <div className="ev-reply-error">{error}</div>}
    </div>
  )
}

// Besprechung zu einer Aktivität oder Einladungs-Mail: Zeit, Ort, Organisator, deine Antwort, Teilnehmen
// und der Weg in den Kalender. Ohne event (nicht gefunden) nur, was der Hinweis selbst weiß.
export function MeetingCard({
  accountId,
  event,
  fallback,
  loading,
  cancelled,
  me,
  title
}: {
  accountId: string
  event?: CalendarEvent
  fallback?: { subject: string; start: number; end?: number }
  loading?: boolean
  cancelled?: boolean
  // Adresse des Kontos, um den eigenen Termin (Organisator) zu erkennen
  me?: string
  // Betreff als Überschrift zeigen (in der Mail steht er schon darüber)
  title?: boolean
}): JSX.Element | null {
  const subject = event?.subject ?? fallback?.subject
  const start = event?.start ?? fallback?.start
  const end = event?.end ?? fallback?.end
  const isCancelled = cancelled || !!event?.isCancelled
  const joinUrl = event?.joinUrl || meetingLink(event?.location)
  if (start === undefined) return loading ? <Spinner size="tiny" /> : null
  const when = event?.isAllDay ? fmt(start, 'longDay') : `${fmt(start, 'longDay')} · ${clock(start)}${end ? ` – ${clock(end)}` : ''}`
  return (
    <div className="meeting-card">
      {title && subject && <div className="meeting-card-title">{subject}</div>}
      <div className="meeting-card-row">
        <Clock16Regular />
        <span>{when}</span>
      </div>
      {event?.location && (
        <div className="meeting-card-row">
          <Location16Regular />
          <span>{event.location}</span>
        </div>
      )}
      {event?.organizer && (
        <div className="meeting-card-row">
          <Person16Regular />
          <span title={event.organizerEmail}>{t('Organisiert von {name}', { name: event.organizer })}</span>
        </div>
      )}
      {isCancelled ? (
        <div className="meeting-card-row meeting-card-cancelled">
          <CalendarCancel16Regular />
          <span>{t('Die Besprechung wurde abgesagt.')}</span>
        </div>
      ) : event ? (
        canRespond(event, me) && <EventResponse accountId={accountId} eventId={event.id} myResponse={event.myResponse} />
      ) : loading ? (
        <Spinner size="tiny" style={{ justifyContent: 'flex-start' }} />
      ) : (
        <div className="meeting-card-note">{t('Der Termin steht nicht (mehr) in deinem Kalender.')}</div>
      )}
      <div className="meeting-card-actions">
        {joinUrl && !isCancelled && (
          <Button size="small" appearance="primary" icon={<Video20Regular />} onClick={() => void api.joinMeeting(accountId, joinUrl, { video: true, audio: true })}>
            {t('Teilnehmen')}
          </Button>
        )}
        <Button size="small" icon={<CalendarArrowRight20Regular />} onClick={() => useStore.getState().showInCalendar(start)}>
          {t('Im Kalender anzeigen')}
        </Button>
      </div>
    </div>
  )
}
