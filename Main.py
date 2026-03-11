"""
Karaoke System
==============
Reads MS Forms XLSX export, manages a round-robin queue by singer name,
and opens the song via a provided link (col I) or a YouTube search (col G).

MS Forms XLSX column layout (1-indexed):
  Col E (5)  → Singer name
  Col G (7)  → Song title
  Col I (9)  → Optional direct link (YouTube, Spotify, etc.)

Usage:
  pip install openpyxl
  python karaoke_system.py responses.xlsx

  Or just run without arguments to try the built-in demo.
"""

import sys
import webbrowser
import urllib.parse
from collections import deque, defaultdict
from pathlib import Path
import threading
import time

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency. Run:  pip install openpyxl")


# ── Column positions (1-indexed to match Excel) ───────────────────────────────
COL_NAME = 5   # E
COL_NICKNAME = 6   # F 
COL_SONG = 7   # G
COL_EXTRA = 8   # H
COL_LINK = 9   # I

# How many header rows to skip (MS Forms has 1 header row)
HEADER_ROWS = 1

# Log file
LOG_FILE = "karaoke_history.log"

# Polling interval for checking updates to the XLSX file
POLL_INTERVAL = 15 

# ── YouTube search helper ─────────────────────────────────────────────────────
def youtube_search_url(song: str) -> str:
    query = urllib.parse.quote_plus(f"{song} karaoke")
    return f"https://www.youtube.com/results?search_query={query}"


#loading log of already-played songs to avoid repeats across sessions
def load_played_log() -> set:
    """Returns a set of 'singer||song' strings that have already been played."""
    played = set()
    if Path(LOG_FILE).exists():
        with open(LOG_FILE, "r", encoding="utf-8") as f:
            for line in f:
                played.add(line.strip())
    return played

# logging played songs to a file (for record-keeping)
def log_played(singer: str, song: str):
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"{singer}||{song}\n")


# ── XLSX loader ───────────────────────────────────────────────────────────────
def load_requests(xlsx_path: str, silent: bool = False) -> list[dict]:
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"File not found: {xlsx_path}")

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    requests = []
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row_idx <= HEADER_ROWS:
            continue  # skip header

        # Guard against short rows
        name = row[COL_NAME - 1] if len(row) >= COL_NAME else None
        song = row[COL_SONG - 1] if len(row) >= COL_SONG else None
        link = row[COL_LINK - 1] if len(row) >= COL_LINK else None
        nickname = row[COL_NICKNAME - 1] if len(row) >= COL_NICKNAME else None
        extra    = row[COL_EXTRA - 1]    if len(row) >= COL_EXTRA    else None

        name = str(name).strip() if name else ""
        song = str(song).strip() if song else ""
        link = str(link).strip() if link and str(link).strip().lower() not in ("none", "") else ""
        nickname = str(nickname).strip() if nickname else ""
        extra    = str(extra).strip()    if extra and str(extra).strip().lower() not in ("none", "") else ""


        if name and song:
            requests.append({"name": name, "nickname": nickname, "song": song, "extra": extra, "link": link})

    wb.close()
    
    if not silent:
        print(f"✅  Loaded {len(requests)} request(s) from '{xlsx_path}'")
    return requests


# ── Play a song ───────────────────────────────────────────────────────────────
def play_song(entry: dict) -> None:
    singer = entry["name"]
    song   = entry["song"]
    link   = entry["link"]

    if link:
        url = link
        source = "direct link"
    else:
        url = youtube_search_url(song)
        source = "YouTube search"

    print(f"\n🎤  Now up : {singer}")
    print(f"🎵  Song   : {song}")
    print(f"🔗  URL    : {url}  ({source})")
    webbrowser.open(url)


# ── Round-robin queue ─────────────────────────────────────────────────────────
class RoundRobinQueue:
    """
    Everyone gets one turn per round before anyone gets a second turn.
    Singer order within a round follows first-submission order.
    """

    def __init__(self, requests: list[dict]):
        played = load_played_log()  # Load already-played songs to avoid repeats
        self._pending: dict[str, deque] = defaultdict(deque)
        self._singer_order: list[str] = []
        self._seen = set()

        for req in requests:
            singer = req["name"]
            key = f"{singer}||{req['song']}"
            if key in played:        # ← skip already-played entries
                continue
            if singer not in self._pending:
                self._singer_order.append(singer)
            self._pending[singer].append({
                "song": req["song"],
                "link": req["link"],
                "nickname": req["nickname"],
                "extra": req["extra"],
            })

        self._round = 1
        self._current_round: list[tuple] = []
        self._history: list[dict] = []
        self._build_round()
        self._seen.add(f"{singer}||{req['song']}")


    def _build_round(self):
        self._current_round = []
        for singer in self._singer_order:
            if self._pending[singer]:
                entry = self._pending[singer].popleft()
                self._current_round.append((singer, entry))

    def has_next(self) -> bool:
        return bool(self._current_round)

    def peek(self):
        return self._current_round[0] if self._current_round else None

    def advance(self, skip: bool = False):
        if not self._current_round:
            return None
        singer, entry = self._current_round.pop(0)
        action = "skipped" if skip else "played"
        self._history.append({"round": self._round, "singer": singer,
                               "song": entry["song"], "action": action})
        if not self._current_round:
            self._round += 1
            self._build_round()
        return singer, entry
    
    def add_requests(self, requests: list[dict]) -> int:
        added = 0
        for req in requests:
            singer = req["name"]
            key = f"{singer}||{req['song']}"
            if key in self._seen:
                continue
            self._seen.add(key)
            entry = {
                "song": req["song"],
                "link": req["link"],
                "nickname": req["nickname"],
                "extra": req["extra"],
            }

            if singer not in self._pending:
                self._singer_order.append(singer)

            # If this singer already has a slot in the current round,
            # queue the song for a future round as normal
            current_singers = {s for s, _ in self._current_round}
            if singer in current_singers:
                self._pending[singer].append(entry)
            else:
                # Singer has no slot yet this round — add them in directly
                self._current_round.append((singer, entry))

            added += 1
        return added
    

    # ── Display helpers ───────────────────────────────────────────────────────
    def show_queue(self):
        print(f"\n{'─'*56}")
        print(f"  📋  Queue  —  Round {self._round}")
        print(f"{'─'*56}")
        if not self._current_round:
            print("  (empty)")
        else:
            for i, (singer, entry) in enumerate(self._current_round, 1):
                marker = "▶" if i == 1 else " "
                link_icon = "🔗" if entry["link"] else "🔍"
                print(f"  {marker} {i:>2}. {singer:<22} {link_icon} {entry['song']}")

        future = defaultdict(list)
        for singer, songs in self._pending.items():
            for e in songs:
                future[singer].append(e["song"])
        if future:
            print(f"\n  📌  Later rounds:")
            for singer, songs in future.items():
                for song in songs:
                    print(f"      • {singer}: {song}")
        print(f"{'─'*56}")

    def show_history(self):
        if not self._history:
            print("  (no history yet)")
            return
        print(f"\n{'─'*56}")
        print("  ✅  History")
        print(f"{'─'*56}")
        for h in self._history:
            icon = "⏭" if h["action"] == "skipped" else "✅"
            print(f"  {icon} Rnd {h['round']}  {h['singer']:<22} {h['song']}")


# ── Interactive loop ──────────────────────────────────────────────────────────
HELP = "  Commands:  Enter = play next  |  s = skip  |  h = history  |  q = quit"

def run_queue(queue: RoundRobinQueue):
    print(f"\n🎤  Karaoke System ready — {len(queue._singer_order)} singer(s) in the queue")
    print(HELP)

    while queue.has_next():
        queue.show_queue()
        nxt = queue.peek()
        if nxt:
            singer, entry = nxt
            display_name = entry["nickname"] if entry["nickname"] else singer
            extra_hint   = f" · Extra Requests?:{entry['extra']}" if entry["extra"] else "No extra requests"
            link_hint = "  (has link)" if entry["link"] else "  (will search YouTube)"
            print(f"\n  ▶  Next: {display_name} — {entry['song']} {extra_hint}{link_hint}")
            print(HELP)

        cmd = input("\n  > ").strip().lower()

        if cmd == "q":
            print("\n👋  Thanks for using the Karaoke System! Goodbye.")
            break
        elif cmd == "h":
            queue.show_history()
        elif cmd == "s":
            result = queue.advance(skip=True)
            if result:
                singer, entry = result
                print(f"  ⏭  Skipped: {singer} — {entry['song']}")
        elif cmd in ("", "p"):
            result = queue.advance(skip=False)
            if result:
                singer, entry = result
                log_played(singer, entry["song"])
                play_song({"name": singer, **entry})
        else:
            print("  ❓  Unknown command. " + HELP)

    else:
        print("\n🎉  All songs have been played! Great karaoke session!")

    queue.show_history()

def watch_for_new_requests(xlsx_path: str, queue: RoundRobinQueue, last_row: list):
    """Runs in a background thread, polling the xlsx for new rows."""
    while True:
        time.sleep(POLL_INTERVAL)
        try:
            all_requests = load_requests(xlsx_path, silent=True)
            new_requests = all_requests[last_row[0]:]  # rows beyond what we've seen
            if new_requests:
                added = queue.add_requests(new_requests)
                last_row[0] = len(all_requests)
                if added:
                    print(f"\n  🆕  {added} new request(s) added to the queue! ")
        except Exception as e:
            print(f"\n  ⚠️  Could not re-read file: {e}")


# ── Entry points ──────────────────────────────────────────────────────────────
def run(xlsx_path: str):
    requests = load_requests(xlsx_path)
    if not requests:
        sys.exit("No valid requests found in the file.")

    queue = RoundRobinQueue(requests)
    last_row = [len(requests)]  # mutable container shared with thread

    watcher = threading.Thread(
        target=watch_for_new_requests,
        args=(xlsx_path, queue, last_row),
        daemon=True  # dies automatically when main program exits
    )
    watcher.start()

    run_queue(queue)


def run_demo():
    print("⚠️   Running in DEMO mode (no file provided).")
    print("    Usage: python karaoke_system.py responses.xlsx\n")

    sample = [
        {"name": "Alice",   "song": "Bohemian Rhapsody - Queen",     "link": ""},
        {"name": "Bob",     "song": "Sweet Caroline - Neil Diamond",  "link": "https://www.youtube.com/watch?v=1TOJ4vxDEIU"},
        {"name": "Charlie", "song": "Don't Stop Believin - Journey",  "link": ""},
        {"name": "Alice",   "song": "Total Eclipse of the Heart",     "link": "https://www.youtube.com/watch?v=lcOxhH8N3Bo"},
        {"name": "Bob",     "song": "Mr. Brightside - The Killers",   "link": ""},
        {"name": "Diana",   "song": "Rolling in the Deep - Adele",    "link": ""},
        {"name": "Charlie", "song": "Africa - Toto",                  "link": "https://www.youtube.com/watch?v=FTQbiNvZqaY"},
    ]
    run_queue(RoundRobinQueue(sample))


if __name__ == "__main__":
    if len(sys.argv) < 2:
        run_demo()
    else:
        run(sys.argv[1])


