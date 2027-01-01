import argparse
import random
import re
import time

from ATP_common_config import *

MAX_RETRIES = 4
INITIAL_BACKOFF = 0.5
MAX_BACKOFF = 8.0
RATE_LIMIT_DELAY = 0.25


def call_with_retries(request_func, *args, **kwargs):
    """Call an HTTP request with retry and exponential backoff."""
    delay = INITIAL_BACKOFF
    last_response = None

    for attempt in range(MAX_RETRIES):
        try:
            response = request_func(*args, **kwargs)
            last_response = response
        except requests.exceptions.RequestException as exc:
            logging.warning(
                "API request raised %s on retry #%d after %ss.",
                type(exc).__name__,
                attempt + 1,
                delay,
            )
            if attempt == MAX_RETRIES - 1:
                return None
            time.sleep(delay + random.uniform(0, 0.25))
            delay = min(MAX_BACKOFF, delay * 2)
            continue

        if response.status_code in (200, 201, 204):
            time.sleep(RATE_LIMIT_DELAY)
            return response
        if response.status_code not in (429, 500, 502, 503, 504):
            logging.error(
                "API call failed with %s: %s",
                response.status_code,
                getattr(response, "text", ""),
            )
            return response

        retry_delay = delay
        if response.status_code == 429:
            retry_after = response.headers.get("Retry-After")
            try:
                retry_delay = max(retry_delay, float(retry_after))
            except (TypeError, ValueError):
                pass
        logging.warning(
            "API call failed with %s, retry #%d after %.2fs.",
            response.status_code,
            attempt + 1,
            retry_delay,
        )
        if attempt == MAX_RETRIES - 1:
            return response
        time.sleep(retry_delay + random.uniform(0, 0.25))
        delay = min(MAX_BACKOFF, delay * 2)

    return last_response


def get_note_color(period):
    """Map period names to intervals.icu note colors."""
    period_name = handle_period_name(period)
    if not period_name:
        return "black"

    p_lower = period_name.lower()
    m = re.match(r"^base\s*([1-3])$", p_lower)
    if m:
        return {"1": "lightblue", "2": "blue", "3": "purple"}[m.group(1)]

    m = re.match(r"^build\s*([1-2])$", p_lower)
    if m:
        return {"1": "orange", "2": "red"}[m.group(1)]

    if p_lower.startswith("peak"):
        return "magenta"
    if p_lower.startswith("race"):
        return "yellow"
    if p_lower.startswith(("transition", "rest")):
        return "lightgreen"
    if p_lower == "base":
        return "lightblue"
    if p_lower == "build":
        return "orange"
    return "black"


def handle_period_name(period):
    """Normalize period names and abbreviations for NOTE events."""
    if period is None or pd.isna(period):
        return "Unspecified"

    period_name = re.sub(r"\s+", " ", str(period).strip())
    if not period_name:
        return "Unspecified"

    period_name = re.sub(r"\s*[-/]\s*", " ", period_name)
    p_lower = period_name.lower()
    abbreviations = {
        "trans": "Transition",
        "transition": "Transition",
        "prep": "Preparation",
        "preparation": "Preparation",
    }
    if p_lower in abbreviations:
        return abbreviations[p_lower]

    m = re.match(r"^base\s*([1-3])$", p_lower)
    if m:
        return f"Base {m.group(1)}"
    m = re.match(r"^build\s*([1-2])$", p_lower)
    if m:
        return f"Build {m.group(1)}"

    if p_lower.startswith("peak"):
        return "Peak"
    if p_lower.startswith("race"):
        return "Race"
    if p_lower.startswith("transition"):
        return "Transition"
    if p_lower.startswith("rest"):
        return "Rest"
    if p_lower == "base":
        return "Base"
    if p_lower == "build":
        return "Build"
    return period_name


def normalize_api_datetime(value):
    """Normalize intervals.icu date strings for reliable dictionary keys."""
    if value is None or pd.isna(value):
        return None
    text = str(value).strip()
    match = re.match(r"^(\d{4}-\d{2}-\d{2})(?:[T\s].*)?$", text)
    if match:
        try:
            parsed = datetime.strptime(match.group(1), "%Y-%m-%d")
            return parsed.strftime("%Y-%m-%dT00:00:00")
        except ValueError:
            return None
    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.strftime("%Y-%m-%dT00:00:00")


def parse_excel_date(value, oldest, newest):
    """Parse full dates and dd-mmm workbook dates within the ATP period."""
    if pd.isna(value):
        return None

    if isinstance(value, (datetime, pd.Timestamp)):
        parsed = pd.Timestamp(value)
        if parsed.tzinfo is not None:
            parsed = parsed.tz_convert(None)
        return parsed.normalize().to_pydatetime()

    text = str(value).strip()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass

    match = re.match(r"^(\d{1,2})[- ]([A-Za-z]+)$", text)
    if not match:
        return None
    day = int(match.group(1))
    month_text = match.group(2)
    try:
        month = datetime.strptime(month_text[:3].title(), "%b").month
    except ValueError:
        try:
            month = datetime.strptime(month_text.title(), "%B").month
        except ValueError:
            return None
    partial_month_day = (month, day)
    candidates = []
    for year in range(oldest.year, newest.year + 1):
        try:
            candidate = datetime(year, partial_month_day[0], partial_month_day[1])
        except ValueError:
            continue
        if oldest <= candidate <= newest:
            candidates.append(candidate)
    if candidates:
        return min(candidates, key=lambda candidate: abs(candidate - oldest))
    return None


def get_last_day_of_week(date):
    return date + timedelta(days=(6 - date.weekday()))


def get_period_end_date(df, start_index):
    period = handle_period_name(df.at[start_index, "period"])
    for i in range(start_index, len(df)):
        if handle_period_name(df.at[i, "period"]) != period:
            return get_last_day_of_week(df.at[i - 1, "start_date_local"])
    return get_last_day_of_week(df.at[len(df) - 1, "start_date_local"])


def safe_json(response):
    if response is None or response.status_code != 200:
        return []
    try:
        payload = response.json()
        return payload if isinstance(payload, list) else []
    except (ValueError, requests.exceptions.JSONDecodeError):
        logging.error("API returned invalid JSON.")
        return []


def delete_events(athlete_id, username, api_key, oldest_date, newest_date, category, name_prefix):
    url_get = f"{url_base}/eventsjson"
    params = {"oldest": oldest_date, "newest": newest_date, "category": category}
    response_get = call_with_retries(
        requests.get,
        url_get,
        headers=API_headers,
        params=params,
        auth=HTTPBasicAuth(username, api_key),
    )

    for event in safe_json(response_get):
        name = str(event.get("name", ""))
        if name_prefix and not name.startswith(name_prefix):
            continue
        event_id = event.get("id")
        if event_id is None:
            continue
        url_del = f"{url_base}/events/{event_id}"
        response_del = call_with_retries(
            requests.delete,
            url_del,
            headers=API_headers,
            auth=HTTPBasicAuth(username, api_key),
        )
        if response_del is not None and response_del.status_code in (200, 204):
            logging.info("Deleted %s event ID=%s", category.lower(), event_id)
        else:
            status = getattr(response_del, "status_code", "connection error")
            logging.error("Error deleting %s event ID=%s: %s", category.lower(), event_id, status)


def get_first_a_event(df, note_event_date):
    note_date = normalize_api_datetime(note_event_date)
    if note_date is None:
        return None
    note_date_dt = pd.to_datetime(note_date)

    for _, row in df.iterrows():
        event_date = pd.to_datetime(row.get("start_date_local"), errors="coerce")
        cat = str(row.get("cat", "")).strip().upper()
        race = row.get("race")
        if (
            pd.notna(event_date)
            and event_date > note_date_dt
            and cat == "A"
            and pd.notna(race)
        ):
            race_name = str(race).strip()
            if race_name:
                return race_name
    return None


def populate_race_description(description, first_a_event):
    if first_a_event:
        return f"This (part) of the plan aims for **{first_a_event}**.\n\n" + description
    return description


def create_description(period_name, start_date, end_date, first_a_event):
    description = (
        f"You are in the **{period_name}-period** "
        f"(from {start_date.strftime('%d-%m-%Y')} to {end_date.strftime('%d-%m-%Y')}).\n\n"
    )
    description = populate_race_description(description, first_a_event)
    return description + note_underline_PERIOD


def get_existing_period_notes(athlete_id, oldest_date, newest_date, username, api_key, note_name_period):
    url_get = f"{url_base}/eventsjson"
    params = {"oldest": oldest_date, "newest": newest_date, "category": "NOTE"}
    response = call_with_retries(
        requests.get,
        url_get,
        headers=API_headers,
        params=params,
        auth=HTTPBasicAuth(username, api_key),
    )
    period_notes = {}

    for note in safe_json(response):
        name = str(note.get("name", ""))
        if not name.startswith(note_name_period):
            continue
        start = normalize_api_datetime(note.get("start_date_local"))
        end = normalize_api_datetime(note.get("end_date_local"))
        if start is None or end is None:
            logging.warning("Skipping NOTE %r because it has invalid dates.", name)
            continue
        period_notes[(start, end, name)] = note
    return period_notes


def get_desired_period_notes(df):
    desired_notes = {}
    if df.empty:
        return desired_notes

    df = df.sort_values("start_date_local").reset_index(drop=True)
    previous_period = None

    for i in range(len(df)):
        start_date = df.at[i, "start_date_local"]
        period_name = handle_period_name(df.at[i, "period"])
        if i > 0:
            previous_period = handle_period_name(df.at[i - 1, "period"])

        if i == 0 or period_name != previous_period:
            end_date = get_period_end_date(df, i)
            first_a_event = get_first_a_event(
                df,
                start_date.strftime("%Y-%m-%dT00:00:00"),
            )
            description = create_description(period_name, start_date, end_date, first_a_event)
            name = f"{note_name_PERIOD} {period_name}"
            key = (
                start_date.strftime("%Y-%m-%dT00:00:00"),
                (end_date + timedelta(days=1)).strftime("%Y-%m-%dT00:00:00"),
                name,
            )
            desired_notes[key] = {
                "category": "NOTE",
                "start_date_local": key[0],
                "end_date_local": key[1],
                "name": name,
                "description": description,
                "color": get_note_color(period_name),
                "period_name": period_name,
            }
    return desired_notes


def sync_period_notes(desired_notes, existing_notes, athlete_id, username, api_key, dry_run=False):
    events_to_sync = []

    for key, desired_note in desired_notes.items():
        existing_note = existing_notes.get(key)
        if existing_note:
            unchanged = (
                existing_note.get("description", "") == desired_note["description"]
                and existing_note.get("color", "") == desired_note["color"]
            )
            if unchanged:
                logging.info("NOTE %s is unchanged; no update needed.", desired_note["name"])
                continue

        event_data = {
            "category": desired_note["category"],
            "start_date_local": desired_note["start_date_local"],
            "end_date_local": desired_note["end_date_local"],
            "name": desired_note["name"],
            "description": desired_note["description"],
            "color": desired_note["color"],
        }
        if existing_note:
            event_data["id"] = existing_note["id"]
        events_to_sync.append(event_data)

    if dry_run:
        for event in events_to_sync:
            action = "UPDATE" if "id" in event else "CREATE"
            logging.info("[DRY-RUN] %s NOTE %s (%s)", action, event["name"], event["start_date_local"])
        return True

    if events_to_sync:
        url_bulk = f"{url_base}/events/bulk"
        logging.info("Syncing %d period NOTE events in one bulk request", len(events_to_sync))
        response_bulk = call_with_retries(
            requests.post,
            url_bulk,
            headers=API_headers,
            params={"upsertOnUid": "true"},
            json=events_to_sync,
            auth=HTTPBasicAuth(username, api_key),
        )
        if response_bulk is None or response_bulk.status_code not in (200, 201, 204):
            status = getattr(response_bulk, "status_code", "connection error")
            text = getattr(response_bulk, "text", "")
            logging.error("Failed to sync period NOTE events: %s - %s", status, text)
            return False
        logging.info("Synced %d period NOTE events", len(events_to_sync))
    return True


def build_argument_parser():
    parser = argparse.ArgumentParser(description="Sync ATP period NOTE events.")
    past_group = parser.add_mutually_exclusive_group()
    past_group.add_argument(
        "--include-past",
        action="store_true",
        help="Include ATP rows in the past.",
    )
    past_group.add_argument(
        "--exclude-past",
        action="store_true",
        help="Exclude ATP rows in the past without prompting.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Show creates, updates, and deletes without changing intervals.icu.",
    )
    return parser


def main(argv=None):
    args = build_argument_parser().parse_args(argv)
    oldest_date, newest_date = read_ATP_period(ATP_file_path)
    oldest = pd.to_datetime(oldest_date)
    newest = pd.to_datetime(newest_date)
    now = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    if args.include_past:
        include_past = True
    elif args.exclude_past:
        include_past = False
    elif oldest < pd.Timestamp(now):
        if args.dry_run:
            include_past = True
        else:
            answer = input("Do you want to delete notes in the past? (yes/no): ").strip().lower()
            include_past = answer == "yes"
    else:
        include_past = True

    df = pd.read_excel(ATP_file_path, sheet_name=ATP_sheet_name, engine="openpyxl")
    df["start_date_local"] = df["start_date_local"].apply(
        lambda value: parse_excel_date(value, oldest.to_pydatetime(), newest.to_pydatetime())
    )
    df = df.dropna(subset=["start_date_local", "period"])

    df = df[(df["start_date_local"] >= oldest) & (df["start_date_local"] <= newest)]
    if not include_past:
        df = df[df["start_date_local"] >= now]

    if df.empty:
        logging.info("No desired notes remain for the selected ATP period.")
    else:
        df = df.sort_values("start_date_local").reset_index(drop=True)

    sync_oldest = oldest if include_past else max(oldest, pd.Timestamp(now))
    sync_oldest = sync_oldest.strftime("%Y-%m-%dT00:00:00")
    sync_newest = (newest + timedelta(days=7)).strftime("%Y-%m-%dT00:00:00")
    desired_notes = get_desired_period_notes(df)
    existing_notes = get_existing_period_notes(
        athlete_id,
        sync_oldest,
        sync_newest,
        username,
        api_key,
        note_name_PERIOD,
    )

    if not sync_period_notes(
        desired_notes,
        existing_notes,
        athlete_id,
        username,
        api_key,
        dry_run=args.dry_run,
    ):
        return

    for key, existing_note in existing_notes.items():
        if key not in desired_notes:
            name = existing_note.get("name", "unnamed NOTE")
            if args.dry_run:
                logging.info("[DRY-RUN] DELETE NOTE %s (%s)", name, key[0])
                continue
            url_del = f"{url_base}/events/{existing_note['id']}"
            response_del = call_with_retries(
                requests.delete,
                url_del,
                headers=API_headers,
                auth=HTTPBasicAuth(username, api_key),
            )
            if response_del is not None and response_del.status_code in (200, 204):
                logging.info("Deleted NOTE %s", name)
            else:
                status = getattr(response_del, "status_code", "connection error")
                logging.error("Failed to delete NOTE %s: %s", name, status)


if __name__ == "__main__":
    main()
