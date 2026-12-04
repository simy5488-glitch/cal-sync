import os
import time
import requests
from O365 import Account
from datetime import datetime
from zoneinfo import ZoneInfo

def make_request_with_retry(func, *args, max_retries=5, **kwargs):
    """Esegue chiamate API gestendo timeout ed errori temporanei (502, 503, 504)."""
    for attempt in range(max_retries):
        try:
            return func(*args, **kwargs)
        except Exception as e:
            err_str = str(e)
            if any(code in err_str for code in ["503", "504", "502", "Timeout"]) and attempt < max_retries - 1:
                wait_time = (attempt + 1) * 3
                print(f"⚠️ Errore temporaneo ({err_str[:50]}...). Riprovo tra {wait_time}s ({attempt + 1}/{max_retries})...")
                time.sleep(wait_time)
            else:
                raise e

def get_portal_token(email, password):
    """Effettua il login su StudentiPerOps e restituisce il Bearer Token."""
    login_url = f"https://studentiperops.com/api/auth/login?_t={int(time.time() * 1000)}"
    payload = {"email": email, "password": password}
    headers = {"Content-Type": "application/json", "Accept": "application/json"}

    res = requests.post(login_url, json=payload, headers=headers, timeout=15)
    if res.status_code not in (200, 201):
        raise Exception(f"Login fallito (HTTP {res.status_code}): {res.text}")

    data = res.json()
    # Cerca il token nei campi JSON più comuni
    token = (
        data.get("token")
        or data.get("access_token")
        or data.get("accessToken")
        or (data.get("data", {}).get("token") if isinstance(data.get("data"), dict) else None)
    )
    if not token:
        raise Exception(f"Token non trovato nella risposta di login. Chiavi ricevute: {list(data.keys())}")
    return token

def merge_consecutive_lessons(lessons):
    """Unisce blocchi orari consecutivi della stessa materia nello stesso giorno."""
    # Ordina per data e ora di inizio
    sorted_lessons = sorted(lessons, key=lambda x: (x.get("date", ""), x.get("startTime", "")))
    merged = []

    for lesson in sorted_lessons:
        if not merged:
            merged.append(lesson.copy())
            continue

        prev = merged[-1]
        same_day = prev.get("date") == lesson.get("date")
        same_title = prev.get("title", "").strip().lower() == lesson.get("title", "").strip().lower()
        consecutive = prev.get("endTime") == lesson.get("startTime")

        if same_day and same_title and consecutive:
            prev["endTime"] = lesson.get("endTime")
            # Aggiorna l'aula se prima era "Da definire" e ora è specificata
            if prev.get("room") == "Da definire" and lesson.get("room") != "Da definire":
                prev["room"] = lesson.get("room")
        else:
            merged.append(lesson.copy())

    return merged

def main():
    # --- 1. DOWNLOAD DATI DAL PORTALE ---
    print("Autenticazione su StudentiPerOps...")
    token = make_request_with_retry(
        get_portal_token,
        os.environ["PORTAL_EMAIL"],
        os.environ["PORTAL_PASSWORD"]
    )

    print("Scaricamento calendario lezioni...")
    cal_url = f"https://studentiperops.com/api/calendar?_t={int(time.time() * 1000)}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json"
    }
    res = make_request_with_retry(requests.get, cal_url, headers=headers, timeout=15)
    if res.status_code != 200:
        print(f"Errore download calendario: HTTP {res.status_code}")
        return

    raw_lessons = res.json()
    if isinstance(raw_lessons, dict):
        # Nel caso l'API incapsuli la lista dentro una chiave
        raw_lessons = raw_lessons.get("data") or raw_lessons.get("events") or []

    lessons = merge_consecutive_lessons(raw_lessons)
    print(f"Trovate {len(raw_lessons)} ore di lezione, accorpate in {len(lessons)} blocchi.")

    # --- 2. AUTENTICAZIONE MICROSOFT GRAPH ---
    credentials = (os.environ["CLIENT_ID"], os.environ["CLIENT_SECRET"])
    account = Account(credentials, tenant_id=os.environ["TENANT_ID"], auth_flow_type="credentials")
    if not account.authenticate(scopes=["https://graph.microsoft.com/.default"]):
        print("Errore autenticazione Microsoft")
        return

    calendar_email = os.environ["CALENDAR_EMAIL"]
    schedule = account.schedule(resource=calendar_email)

    calendars = make_request_with_retry(schedule.list_calendars)
    target_calendar = next((c for c in calendars if c.name == "Università"), None)
    if not target_calendar:
        target_calendar = schedule.get_default_calendar()

    # --- 3. PULIZIA EVENTI ESISTENTI (ANNO 2026) ---
    print("Pulizia calendario Outlook in corso...")
    s_iso, e_iso = "2026-01-01T00:00:00Z", "2026-12-31T23:59:59Z"

    while True:
        try:
            eventi = make_request_with_retry(
                target_calendar.get_events,
                limit=100,
                start_recurring=s_iso,
                end_recurring=e_iso,
                include_recurring=True
            )
            eventi_list = list(eventi)
            if not eventi_list:
                break

            print(f"Eliminazione blocco da {len(eventi_list)} eventi...")
            for ev in eventi_list:
                try:
                    make_request_with_retry(ev.delete)
                except Exception as del_err:
                    print(f"Salto eliminazione singolo evento: {del_err}")
            time.sleep(1)
        except Exception as e:
            print(f"Fine pulizia: {e}")
            break

    # --- 4. INSERIMENTO NUOVE LEZIONI ---
    print("Inserimento lezioni aggiornate...")
    tz_rome = ZoneInfo("Europe/Rome")
    tz_utc = ZoneInfo("UTC")

    for lesson in lessons:
        title = lesson.get("title", "Lezione").strip()
        date_str = lesson.get("date")       # es. "2026-10-16"
        start_str = lesson.get("startTime") # es. "10:00"
        end_str = lesson.get("endTime")     # es. "12:00"
        room = lesson.get("room", "").strip()
        prof = lesson.get("professor", "").strip()

        if not (date_str and start_str and end_str):
            continue

        # Parsing data e ora nel fuso orario italiano (gestisce ora legale/solare in automatico)
        start_dt_ita = datetime.strptime(f"{date_str} {start_str}", "%Y-%m-%d %H:%M").replace(tzinfo=tz_rome)
        end_dt_ita = datetime.strptime(f"{date_str} {end_str}", "%Y-%m-%d %H:%M").replace(tzinfo=tz_rome)

        ev = target_calendar.new_event()
        ev.subject = title
        ev.start = start_dt_ita.astimezone(tz_utc)
        ev.end = end_dt_ita.astimezone(tz_utc)
        ev.location = f"Aula {room}" if room and room.lower() != "da definire" else "Aula Università (Da definire)"
        if prof:
            ev.body = f"Docente: {prof}"
        ev.is_reminder_on = False

        try:
            make_request_with_retry(ev.save)
            print(f"Inserito: {title} | {date_str} {start_str}-{end_str} ({ev.location})")
        except Exception as save_err:
            print(f"❌ Errore salvataggio '{title}': {save_err}")

    print("\nSincronizzazione completata con successo!")

if __name__ == "__main__":
    main()
