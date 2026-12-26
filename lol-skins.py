"""
lol-skins.py

Lists all League of Legends skins you own, grouped by champion, as one
self-contained HTML file.

REQUIREMENTS
    - Windows with League of Legends and Riot Client installed. The script
      starts League if needed. Sign in if prompted within five minutes.
    - Python 3.8+, stdlib only (no pip installs needed)
    - A Riot developer API key (required - see USAGE).
      Get one free from https://developer.riotgames.com/ (log in, copy the
      "Development API Key" on your dashboard). It expires ~24h after being
      generated, so you'll need a fresh one each day you run this.

HOW IT WORKS
    Riot's public API does NOT expose skin ownership for any account - that
    data only exists locally, through the League Client's own local API (the
    "LCU"), while the client is open and you're logged in. This script finds
    the running client, reads its port + auth token off its own process
    command line, pulls your owned skins over that local API, and writes one
    HTML file with thumbnails embedded as base64 (so it still opens fine
    after you close the client). Play Rate/Win Rate come from Riot's
    official match-v5 API instead (see USAGE), since the
    LCU's own local match history only goes back ~200 games.

USAGE
    Save the Riot API key alone on one line in secrets.txt beside this script.
    Use --riot-api-key to override the file for one run.
    python lol-skins.py

    A temporary local page shows progress and the searchable gallery while
    match history and missing thumbnails load. Open the saved HTML for
    offline use after the script finishes. --no-open skips the local server.
    Shared metadata and artwork live in data/skin_cache/catalog.json and
    data/skin_cache/graphics. Hover shows the original thumbnail. The browser
    preloads splash art from Riot Data Dragon with CommunityDragon as a fallback.
    Click to view it.
    Account stats live in
    data/match_cache/<Riot ID>-<hash>.
    Each run saves the signed-in account's inventory. The HTML includes
    cached stats and available inventories from all accounts in this cache.
    All/Combined sums wins and games and omits the inventory panels.

    python lol-skins.py --include-base       # also list free/default skins
    python lol-skins.py --shards-only        # only champs with an available skin shard
    python lol-skins.py --out C:\\temp\\skins.html
    python lol-skins.py --no-open
    python lol-skins.py --cache-dir alternate  # stats under data/alternate

KNOWN WEAKNESSES (read before assuming this keeps working forever)
    - LCU endpoints are undocumented/unofficial. Riot can change them without
      notice on any patch. If this breaks, check the endpoint paths / field
      names in fetch_champions() and fetch_skins() first.
    - Only reads whichever account is currently logged into the client. No
      client open = no data. Not a way to check an account you're not
      signed into.
    - Disables TLS certificate validation for requests to 127.0.0.1 only
      (the LCU uses a self-signed cert) - scoped to this script's own HTTP
      calls, not a system-wide change.
    - Chroma ownership is counted per-skin but not broken into its own
      section.
    - Skin shards are read from the loot API (type "CHAMPION_SKIN_RENTAL"),
      which is just as undocumented/unofficial as the rest of the LCU - if
      shard counts look wrong, check that type string first.
    - Play Rate and Win Rate normally come from Riot's official match-v5
      API (fetch_full_match_history()), which needs a Riot API key (see
      USAGE/REQUIREMENTS) and goes back as far as Riot's backend has
      match-v5 data indexed for that account - NOT guaranteed to be every
      game ever played. Results are cached on disk per-account (by puuid,
      under --cache-dir) so repeat runs only fetch new matches - delete
      the account's cache file to force a full re-fetch. A free
      "Development API Key" is rate-limited (roughly 20 req/sec, 100
      req/2min, throttled here conservatively) and expires ~24h after
      being generated, so a first run on an account with thousands of
      games can take a long time and may need the key regenerated and the
      run repeated; the platform->continent routing map
      (PLATFORM_TO_CONTINENT) is also something Riot could change without
      notice. If the key is rejected or a request fails outright at
      runtime, this silently falls back to the local client's own
      match-history API (fetch_match_history()) instead, which only goes
      back ~200 games (a hard ceiling on what the LCU caches locally, not
      something pagination can get past) - so a surprisingly low Play
      Rate denominator usually means that fallback kicked in, not that
      your real history is actually that short. Win Rate in that fallback
      path additionally depends on a "win" field being present on the
      local player's participant entry (checked both flattened and nested
      under "stats") - if a client version drops that field, wins will
      undercount to zero without any other symptom.
"""

import argparse
import hashlib
import secrets as random_secrets
import threading
from concurrent.futures import ThreadPoolExecutor
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import base64
import json
import re
import ssl
import subprocess
import sys
import time
import webbrowser
from collections import Counter
from datetime import datetime
from pathlib import Path
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen
from urllib.error import URLError, HTTPError

DATA_DIR = Path(__file__).resolve().parent / "data"
RIOT_DEV_PORTAL_URL = "https://developer.riotgames.com/"


def find_client():
    """Return (port, token, region) parsed from the running
    LeagueClientUx.exe command line. region is the client's own
    "--region=" launch flag (e.g. "NA1") if present, else None - it's the
    most reliable source for a real platform id, used for Riot API
    continent routing.
    """
    try:
        raw = subprocess.check_output(
            [
                "powershell", "-NoProfile", "-Command",
                "$ErrorActionPreference = 'Stop'; "
                "$clients = Get-CimInstance Win32_Process -Filter "
                "\"Name='LeagueClientUx.exe' OR Name='LeagueClient.exe'\"; "
                "if ($clients) { 'running'; $clients | Where-Object Name -eq "
                "'LeagueClientUx.exe' | Select-Object -ExpandProperty CommandLine }",
            ],
            stderr=subprocess.DEVNULL,
        ).decode("utf-8", errors="ignore")
    except (subprocess.CalledProcessError, FileNotFoundError):
        sys.exit("Could not check League processes with PowerShell.")

    if not raw.strip():
        return None

    port_match = re.search(r"--app-port=(\d+)", raw)
    token_match = re.search(r"--remoting-auth-token=([\w-]+)", raw)
    if not port_match or not token_match:
        return ()  # League is starting, so don't launch a second instance.
    region_match = re.search(r"--region=(\w+)", raw)
    region = region_match.group(1) if region_match else None
    return port_match.group(1), token_match.group(1), region


class Lcu:
    """Thin client for the local League Client API."""

    def __init__(self, port, token):
        self.base_url = f"https://127.0.0.1:{port}"
        creds = base64.b64encode(f"riot:{token}".encode("ascii")).decode("ascii")
        self.headers = {"Authorization": f"Basic {creds}"}
        # LCU uses a self-signed cert; only trust it for these local calls.
        self.ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        self.ctx.check_hostname = False
        self.ctx.verify_mode = ssl.CERT_NONE

    def get_json(self, path, timeout=None):
        req = Request(self.base_url + path, headers=self.headers)
        with urlopen(req, context=self.ctx, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))

    def get_bytes(self, path):
        req = Request(self.base_url + path, headers=self.headers)
        with urlopen(req, context=self.ctx, timeout=10) as resp:
            return resp.read()


def launch_league(progress=print):
    launcher = Path(r"C:\Riot Games\Riot Client\RiotClientElectron\Riot Client.exe")
    progress("Starting League of Legends through Riot Client...")
    try:
        subprocess.Popen(
            [str(launcher), "--launch-product=league_of_legends", "--launch-patchline=live"],
            cwd=launcher.parent,
        )
    except OSError as exc:
        sys.exit(f"Could not start {launcher}: {exc}")


def connect_league(progress=print):
    client = find_client()
    if client is None:
        launch_league(progress)
    deadline = time.monotonic() + 300
    announced = False
    reading = False
    while time.monotonic() < deadline:
        if client:
            if not reading:
                progress("Reading current summoner...")
                reading = True
            port, token, region = client
            lcu = Lcu(port, token)
            try:
                summoner = lcu.get_json("/lol-summoner/v1/current-summoner", timeout=5)
                if summoner and summoner.get("summonerId"):
                    return lcu, region, summoner
            except (OSError, ValueError):
                pass  # The local API may still be starting or awaiting login.
        if not announced:
            progress("Waiting for League to load. Sign in to Riot if prompted.")
            announced = True
        time.sleep(3)
        client = find_client()
    sys.exit("League wasn't ready after five minutes. Finish sign-in or updates and try again.")


def fetch_region_locale(lcu):
    """Fallback-only region lookup, off an undocumented LCU endpoint - same
    caveats as everything else in this file. Used only when the client's
    own "--region=" launch flag (read in find_client(), a more reliable
    source) isn't available. Confirmed by hand to return a short regional
    code here (e.g. "NA") rather than a full platform id (e.g. "NA1") -
    see SHORT_REGION_TO_CONTINENT below. Returns None on any
    failure/unexpected shape so callers can fall back further.
    """
    try:
        resp = lcu.get_json("/riotclient/region-locale")
    except (URLError, HTTPError):
        return None
    return (resp or {}).get("region")


# Riot's match-v5 API routes by continent, not platform - this is Riot's
# documented platform -> continent grouping. If Riot adds/moves a platform
# this will need updating. Keyed by the full platform id (e.g. "NA1"), as
# read from the client's own "--region=" launch flag.
PLATFORM_TO_CONTINENT = {
    "NA1": "americas", "BR1": "americas", "LA1": "americas", "LA2": "americas", "OC1": "americas",
    "EUW1": "europe", "EUN1": "europe", "TR1": "europe", "RU": "europe",
    "KR": "asia", "JP1": "asia",
    "PH2": "sea", "SG2": "sea", "TH2": "sea", "TW2": "sea", "VN2": "sea",
}

# Same continent grouping, but keyed by the shorter regional code the LCU's
# /riotclient/region-locale endpoint returns instead (e.g. "NA" rather than
# "NA1") - only used as a fallback when --region= wasn't on the command line.
SHORT_REGION_TO_CONTINENT = {
    "NA": "americas", "BR": "americas", "LAN": "americas", "LAS": "americas", "OCE": "americas",
    "EUW": "europe", "EUNE": "europe", "TR": "europe", "RU": "europe",
    "KR": "asia", "JP": "asia",
    "PH": "sea", "SG": "sea", "TH": "sea", "TW": "sea", "VN": "sea",
}


class RiotApiError(Exception):
    """Raised when the Riot API key is missing/invalid, or retries are exhausted."""


class RiotApi:
    """Thin client for Riot's public match-v5 API, with basic rate-limit
    handling tuned for a personal/development API key.

    KNOWN WEAKNESSES
        - The throttle limits below are conservative guesses at a
          Development API Key's published limits (~20 req/sec, 100
          req/2min) - a production key has different (higher) limits that
          aren't plumbed in here.
        - On a 429 this sleeps for the server's Retry-After header, or 2s
          if that header's missing, and retries a bounded number of times
          before giving up - a very large account's first full sync can
          still take a long time even with that working correctly.
    """

    MAX_REQUESTS_PER_SECOND = 18
    MAX_REQUESTS_PER_2MIN = 95
    MAX_RETRIES = 5

    def __init__(self, api_key, continent):
        self.api_key = api_key
        self.continent = continent
        self._request_times = []  # rolling log of request timestamps, for throttling

    def _throttle(self):
        now = time.monotonic()
        self._request_times = [t for t in self._request_times if now - t < 120]
        while len(self._request_times) >= self.MAX_REQUESTS_PER_2MIN:
            time.sleep(0.25)
            now = time.monotonic()
            self._request_times = [t for t in self._request_times if now - t < 120]
        recent = [t for t in self._request_times if now - t < 1]
        if len(recent) >= self.MAX_REQUESTS_PER_SECOND:
            time.sleep(max(0.0, 1 - (now - recent[0])))
        self._request_times.append(time.monotonic())

    def get_json(self, path, params=None):
        query = f"?{urlencode(params)}" if params else ""
        url = f"https://{self.continent}.api.riotgames.com{path}{query}"
        # Riot's API sits behind Cloudflare, which has been confirmed (via
        # a Cloudflare "error code: 1010" block) to reject urllib's default
        # "Python-urllib/x.y" User-Agent outright as bot traffic - any
        # other value works, so set a plain descriptive one.
        req = Request(url, headers={"X-Riot-Token": self.api_key, "User-Agent": "lol-skins-script/1.0"})

        for _attempt in range(self.MAX_RETRIES):
            self._throttle()
            try:
                with urlopen(req, timeout=30) as resp:
                    return json.loads(resp.read().decode("utf-8"))
            except HTTPError as e:
                if e.code == 429:
                    try:
                        # Spec also allows an HTTP-date here, which int()
                        # can't parse - fall back to a flat 2s in that case.
                        retry_after = int(e.headers.get("Retry-After", "2"))
                    except (TypeError, ValueError):
                        retry_after = 2
                    print(f"  Riot API rate limit hit, waiting {retry_after}s...", file=sys.stderr)
                    time.sleep(retry_after)
                    continue
                if e.code in (401, 403):
                    raise RiotApiError(
                        "Riot API key rejected (expired or invalid) - generate a "
                        f"fresh one at {RIOT_DEV_PORTAL_URL} and update "
                        "secrets.txt or pass it via --riot-api-key."
                    ) from e
                if e.code == 404:
                    return None
                if e.code in (500, 502, 503, 504):
                    # Transient server-side error - worth a retry rather than
                    # aborting a long sync over one bad request.
                    print(f"  Riot API returned HTTP {e.code}, retrying...", file=sys.stderr)
                    time.sleep(2)
                    continue
                # Anything else (unexpected status code): give up on this
                # request, but as RiotApiError so callers can still fall
                # back to the local client instead of crashing outright.
                raise RiotApiError(f"Riot API request failed: HTTP {e.code} for {path}") from e
            except URLError as e:
                # Dropped connection, DNS blip, etc. - also worth a retry
                # over thousands of requests in a long first sync.
                print(f"  Riot API network error ({e.reason}), retrying...", file=sys.stderr)
                time.sleep(2)
                continue
        raise RiotApiError("Riot API retries exhausted (rate limit or network issues) - try again later.")


def fetch_riot_puuid(riot_api, game_name, tag_line):
    """Resolve a Riot ID (gameName#tagLine) to the real account-wide puuid
    Riot's public API expects.

    This is NOT the same value as the "puuid" field on the LCU's
    current-summoner response - that one is a 36-character locally-scoped
    identifier, confirmed (via a "Bad Request - Exception decrypting ..."
    400 from match-v5) to be unusable with the public API, which expects a
    much longer (~78-char) opaque string. This is the one source of truth
    for that.
    """
    resp = riot_api.get_json(f"/riot/account/v1/accounts/by-riot-id/{quote(game_name)}/{quote(tag_line)}")
    if not resp or not resp.get("puuid"):
        raise RiotApiError(
            f"Couldn't resolve a Riot API puuid for {game_name}#{tag_line} via "
            "account-v1 - double check the Riot ID is correct."
        )
    return resp["puuid"]


def _load_cache(cache_path):
    if not cache_path.exists():
        return {}
    try:
        data = json.loads(cache_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (ValueError, OSError):
        return {}


def _save_cache(cache_path, cache):
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    temp = cache_path.with_suffix(f".{random_secrets.token_hex(6)}.tmp")
    try:
        temp.write_text(json.dumps(cache), encoding="utf-8")
        temp.replace(cache_path)
    finally:
        temp.unlink(missing_ok=True)


def account_directory(root, display_name, summoner):
    name = re.sub(r"[^\w.#-]", "_", display_name)[:80]
    identity = summoner.get("puuid") or str(summoner["summonerId"])
    suffix = hashlib.sha256(identity.encode()).hexdigest()[:16]
    return Path(root) / f"{name}-{suffix}"


def update_catalog(path, skins):
    # Only these public fields may be shared between accounts.
    catalog = _load_cache(path)
    fields = ("championId", "name", "tilePath", "isBase")
    changed = False
    for skin in skins:
        key = str(skin["id"])
        previous = catalog.get(key, {})
        metadata = {field: skin.get(field, previous.get(field)) for field in fields}
        if metadata != previous:
            catalog[key] = metadata
            changed = True
        for field, value in metadata.items():
            skin.setdefault(field, value)
    if changed:
        try:
            _save_cache(path, catalog)
        except OSError as exc:
            print(f"Could not save skin catalog: {exc}", file=sys.stderr)
    return catalog


def _summarize_match(match, puuid):
    """Pull just the fields this script needs out of one full match-v5
    match payload, for the local player identified by puuid."""
    info = match.get("info") or {}
    for p in info.get("participants") or []:
        if p.get("puuid") == puuid:
            return {
                "championId": p.get("championId"),
                "win": bool(p.get("win")),
                "queueId": info.get("queueId"),
            }
    return None


def fetch_full_match_history(riot_api, puuid, cache_path, max_matches=10000, progress=None):
    """Return (games-played Counter, wins Counter, total games counted),
    each Counter keyed by championId - same shape as fetch_match_history(),
    but sourced from Riot's match-v5 API instead of the local client.

    Caches one compact record per match on disk (keyed by match id) so a
    repeat run only has to fetch matches it hasn't seen before: match ids
    come back most-recent-first, so once a whole page of ids is already in
    the cache, everything older must be too, and paging stops there.
    A fresh account (empty cache) instead pages all the way to Riot's
    actual end of history (an empty ids page) or the max_matches safety
    cap, whichever comes first - that first run can be slow (one request
    per previously-unseen match) but every run after it is fast.
    """
    cache = _load_cache(cache_path)
    page_size = 100
    start = 0
    new_matches = 0

    while start < max_matches:
        match_ids = riot_api.get_json(
            f"/lol/match/v5/matches/by-puuid/{puuid}/ids",
            params={"start": start, "count": page_size},
        )
        if not match_ids:
            break

        page_all_cached = True
        for match_id in match_ids:
            if match_id in cache:
                continue
            page_all_cached = False
            match = riot_api.get_json(f"/lol/match/v5/matches/{match_id}")
            if match is None:
                continue
            record = _summarize_match(match, puuid)
            if record is not None:
                cache[match_id] = record
                new_matches += 1
                if progress:
                    progress(new_matches)
                if new_matches % 50 == 0:
                    print(f"  ...fetched {new_matches} new match(es) so far", file=sys.stderr)
                if new_matches % 200 == 0:
                    _save_cache(cache_path, cache)  # checkpoint a long first sync

        if page_all_cached:
            break  # everything on this page (and so everything older) was already cached
        if len(match_ids) < page_size:
            break
        start += page_size

    if new_matches:
        _save_cache(cache_path, cache)
        print(f"Cached {new_matches} new match(es) ({len(cache)} total cached).")
    else:
        print(f"No new matches since last run - using {len(cache)} cached match(es).")

    champion_counts = Counter()
    champion_wins = Counter()
    for record in cache.values():
        if record.get("queueId") == 0:
            continue  # custom/practice-tool games - same reasoning as fetch_match_history()
        champ_id = record.get("championId")
        if champ_id is None:
            continue
        champion_counts[champ_id] += 1
        if record.get("win"):
            champion_wins[champ_id] += 1

    return champion_counts, champion_wins, sum(champion_counts.values())


def _find_participant(game, puuid):
    """Return the local player's participant entry from one match-history
    game, or None if it can't be identified.

    Three participant shapes have been observed in the wild for this
    endpoint, checked in order of how common they are on a current client:
      1. Modern payloads embed "puuid" directly on each participant.
      2. Older payloads instead map participantId -> puuid via a separate
         "participantIdentities" list.
      3. Some responses pre-filter "participants" down to just the local
         player (one entry) with no puuid field needed at all.
    """
    participants = game.get("participants") or []

    for p in participants:
        if p.get("puuid") == puuid:
            return p

    participant_id = None
    for identity in game.get("participantIdentities") or []:
        if (identity.get("player") or {}).get("puuid") == puuid:
            participant_id = identity.get("participantId")
            break
    if participant_id is not None:
        for p in participants:
            if p.get("participantId") == participant_id:
                return p

    if len(participants) == 1:
        return participants[0]

    return None


def fetch_match_history(lcu, puuid):
    """Return (games-played Counter, wins Counter, total games counted),
    each Counter keyed by championId.

    Pages through /lol-match-history/v1/products/lol/{puuid}/matches, which
    is undocumented/unofficial like the rest of the LCU - it only covers
    whatever history this client has synced locally, not the account's
    full career. In practice this has only ever been observed to serve
    back ~200 games before returning an empty page, no matter how many
    games are actually on the account - that looks like a hard ceiling on
    the LCU's local cache, not something pagination can get around.
    Pagination is driven off the server's own "gameIndexEnd" field rather
    than assuming a fixed page size, since the client has been seen
    silently clamping how many games it returns per request regardless of
    the requested begIndex/endIndex range. Stops when the server returns
    an empty page (real end of available history) or the max_games safety
    cap below is hit, whichever comes first.
    """
    champion_counts = Counter()
    champion_wins = Counter()
    total_games = 0
    page_size = 100
    max_games = 2000  # hard cap: so a very long history doesn't hang the script
    beg_index = 0

    while beg_index < max_games:
        end_index = beg_index + page_size - 1
        try:
            resp = lcu.get_json(
                f"/lol-match-history/v1/products/lol/{puuid}/matches"
                f"?begIndex={beg_index}&endIndex={end_index}"
            )
        except (URLError, HTTPError):
            break

        games_obj = (resp or {}).get("games") or {}
        games = games_obj.get("games") or []
        if not games:
            break

        for game in games:
            # Custom games (queueId 0, incl. the practice tool) commonly
            # have only bots as "participants" - the single-participant
            # fallback in _find_participant can't tell a bot from the
            # local player there, so skip these rather than risk
            # attributing a bot's champion/result to you. They also aren't
            # meaningful "games played" for a play-rate/win-rate stat.
            if game.get("queueId") == 0:
                continue
            participant = _find_participant(game, puuid)
            if participant is None:
                continue
            champ_id = participant.get("championId")
            if champ_id is None:
                continue
            champion_counts[champ_id] += 1
            total_games += 1
            # "win" has been seen both flattened onto the participant
            # directly and nested under a "stats" sub-object - check both.
            win = participant.get("win")
            if win is None:
                win = (participant.get("stats") or {}).get("win")
            if win:
                champion_wins[champ_id] += 1

        # Advance past whatever the server actually returned, not what we
        # asked for - the client has been seen clamping each page well
        # below the requested range (e.g. always ~20 games even when 100
        # are requested), so a short page does NOT mean history ended.
        # Only an empty page (handled above) means that.
        last_index = games_obj.get("gameIndexEnd")
        if last_index is None:
            last_index = beg_index + len(games) - 1
        next_beg_index = last_index + 1
        if next_beg_index <= beg_index:
            break  # server isn't advancing - bail instead of looping forever
        beg_index = next_beg_index

    return champion_counts, champion_wins, total_games


LOADING_PAGE = """<!doctype html>
<meta charset="utf-8"><title>Loading League skins</title>
<style>
body {background:#0b0e14;color:#e6e6e6;font:16px/1.6 Segoe UI,sans-serif;
      margin:12vh auto;padding:24px;max-width:620px}
h1 {font-size:28px;margin-bottom:20px}
div {color:#9aa0a6;padding:4px 0}
div:last-child {color:#4ad9e0}
</style>
<h1>Loading...</h1><main role="log"></main>
<script>
async function update() {
  try {
    const state = await (await fetch('state')).json();
    const log = document.querySelector('main');
    for (const message of state.steps.slice(log.childElementCount)) {
      const row = document.createElement('div');
      row.textContent = message;
      log.append(row);
    }
    if (state.ready) return setTimeout(() => location.replace('gallery'), 600);
    if (state.done) {
      document.querySelector('h1').textContent = 'Unable to load skins';
      await fetch('ack');
      return;
    }
    setTimeout(update, 300);
  } catch {
    document.querySelector('h1').textContent = 'Connection lost. Check the console.';
  }
}
update();
</script>"""


class LiveReport:
    """Serve only this run's report and progress on a private loopback URL."""
    def __init__(self):
        self.server = None
        self.refresh = threading.Event()
        self.ack = threading.Event()
        self.reset()

    def reset(self):
        self.done = False
        self.ack.clear()
        self.steps = []
        self.gallery = None
        self.status = "Loading game stats..."
        self.stats = None
        self.changes = {}
        self.refreshing = False

    def wait_for_refresh(self):
        self.done = True
        if not self.server or not self.ack.wait(30):
            return False
        while True:
            self.ack.clear()
            if self.refresh.wait(90):
                self.refresh.clear()
                return True
            if not self.ack.is_set():
                return False

    def match_progress(self, count):
        self.status = f"Loading game stats... {count} new matches fetched."

    def progress(self, message):
        print(message, flush=True)
        self.steps.append(message)

    def open(self):
        report = self
        root = "/" + random_secrets.token_urlsafe(24) + "/"

        class Handler(BaseHTTPRequestHandler):
            def do_POST(self):
                if self.path != root + "refresh" or not report.done:
                    self.send_error(409)
                    return
                report.reset()
                report.refresh.set()
                self.send_response(204)
                self.end_headers()

            def log_message(self, *args):
                pass

            def do_GET(self):
                if self.path == root:
                    body = LOADING_PAGE
                    mime = "text/html"
                elif self.path == root + "gallery" and report.gallery is not None:
                    body = report.gallery
                    mime = "text/html"
                elif re.fullmatch(root + r"images/[0-9]{1,8}", self.path):
                    offset = int(self.path.rsplit("/", 1)[1])
                    body = json.dumps(list(report.changes.items())[offset:])
                    mime = "application/json"
                elif self.path == root + "state":
                    done = report.done
                    body = json.dumps(dict(steps=report.steps, ready=report.gallery is not None,
                                           status=report.status, stats=report.stats, done=done,
                                           refreshing=report.refreshing, changed=len(report.changes)))
                    mime = "application/json"
                elif self.path == root + "ack" and report.done:
                    self.send_response(204)
                    self.end_headers()
                    report.ack.set()
                    return
                else:
                    self.send_error(404)
                    return
                data = body.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", mime + "; charset=utf-8")
                self.send_header("Content-Length", str(len(data)))
                self.send_header("Cache-Control", "no-store")
                self.send_header("Referrer-Policy", "no-referrer")
                self.end_headers()
                self.wfile.write(data)

        self.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        threading.Thread(target=self.server.serve_forever, daemon=True).start()
        if not webbrowser.open_new_tab(f"http://127.0.0.1:{self.server.server_port}{root}"):
            self.server.shutdown()
            self.server.server_close()
            self.server = None

    def close(self):
        failed = not self.done
        self.done = True
        if self.server:
            if failed:
                self.ack.wait(30)
            self.server.shutdown()
            self.server.server_close()


STATS_SCRIPT = """
const selector = document.getElementById('account');
const search = document.getElementById('search');
const table = document.getElementById('matches');
const galleries = document.querySelectorAll('.inventory');
let currentStatus = '';
let summaryStats;
let roster;
let lootAvailable;
let statsOnly = false;
let activeGallery;
accounts.forEach((account, i) => {
  selector.add(new Option(account.name, String(i)));
  const gallery = galleries[i];
  const existing = new Set(Array.from(gallery.querySelectorAll('section'), s => s.dataset.champ));
  for (const champ of account.roster || []) {
    const key = champ.name.toLowerCase();
    if (champ.owned || champ.shards || existing.has(key)) continue;
    const section = document.createElement('section');
    section.dataset.champ = key;
    section.className = 'search-only';
    section.style.display = 'none';
    section.innerHTML = '<h2></h2><div class="playrate"></div><div class="winrate"></div>';
    section.querySelector('h2').textContent = champ.name;
    gallery.append(section);
  }
});
selector.value = '0';
selector.addEventListener('change', () => {
  search.value = '';
  document.getElementById('shards-only').checked = false;
  showAccount();
});

function combineStats() {
  const result = {total: 0, games: {}, wins: {}};
  for (const {stats} of accounts) {
    if (!stats) continue;
    result.total += stats.total;
    for (const field of ['games', 'wins']) {
      for (const [key, count] of Object.entries(stats[field])) {
        result[field][key] = (result[field][key] || 0) + count;
      }
    }
  }
  return result;
}

function showAccount() {
  const combined = selector.value === 'all';
  const account = combined ? null : accounts[Number(selector.value)];
  summaryStats = combined ? combineStats() : account.stats;
  activeGallery = combined ? null : galleries[Number(selector.value)];
  statsOnly = combined || !account.roster;
  roster = statsOnly ? accounts[0].roster : account.roster;
  lootAvailable = account?.lootAvailable;
  galleries.forEach(g => g.hidden = statsOnly || g !== activeGallery);
  document.body.classList.toggle('stats-only', statsOnly);
  table.hidden = !statsOnly;
  search.placeholder = statsOnly ? 'Filter by champion name...' : 'Filter by champion or skin name...';
  const status = document.getElementById('status');
  if (combined) {
    status.textContent = currentStatus.includes('Loading') || currentStatus.includes('Updating')
      ? 'Updating match stats...' : '';
  } else {
    status.textContent = selector.value === '0' ? currentStatus :
      (statsOnly ? 'Cached stats. Sign in to this account and run the script to load its inventory.' : 'Cached account data');
  }
  const total = summaryStats?.total || 0;
  const won = Object.values(summaryStats?.wins || {}).reduce((a,b) => a+b, 0);
  const overall = total ? total.toLocaleString() + ' games · ' + won.toLocaleString() +
    ' wins · ' + (100 * won / total).toFixed(1) + '% WR' : '';
  document.getElementById('meta').textContent = statsOnly ? overall :
    [account.info, overall].filter(Boolean).join(' · ');
  table.tBodies[0].replaceChildren();
  if (total) {
    renderSummary();
  } else {
    document.querySelectorAll('#summary ul').forEach(list => {
      list.textContent = status.textContent || 'Game stats unavailable';
    });
  }
  filterSkins();
  if (statsOnly) return;
  activeGallery.querySelectorAll('section').forEach(section => {
    const name = section.dataset.champ;
    const games = summaryStats?.games[name] || 0;
    const wins = summaryStats?.wins[name] || 0;
    section.querySelector('.playrate').textContent =
      total ? 'Play Rate: ' + games + ' / ' + total + ' games' : 'Game stats unavailable';
    section.querySelector('.winrate').textContent = games ?
      'Win Rate: ' + wins + ' / ' + games + ' games (' + (100 * wins / games).toFixed(1) + '%)' : '';
  });
}
function renderSummary() {
  if (!summaryStats) return;
  const {games, wins} = summaryStats;
  const names = new Map(roster.map(c => [c.name.toLowerCase(), c]));
  for (const key of Object.keys(games)) {
    if (!names.has(key)) names.set(key, {name: key});
  }
  const players = Array.from(names.values()).map(c => {
    const key = c.name.toLowerCase();
    return {...c, games: games[key] || 0, wins: wins[key] || 0};
  }).filter(c => c.games > 0);
  const byGames = (a, b) => b.games - a.games || a.name.localeCompare(b.name);
  players.sort(byGames);
  const eligible = id => document.getElementById(id).checked ? players.filter(c => c.games >= 10) : players;
  const ranked = eligible('min-games');
  const byRate = (a, b) => b.wins / b.games - a.wins / a.games || byGames(a, b);
  function list(id, champs, describe, empty = 'None') {
    const target = document.getElementById(id);
    target.replaceChildren();
    if (!champs.length) target.textContent = empty;
    for (const champ of champs) {
      const row = document.createElement('li');
      const label = document.createElement('button');
      label.type = 'button';
      label.addEventListener('click', () => {
        const search = document.getElementById('search');
        search.value = champ.name;
        filterSkins();
        search.focus();
      });
      label.textContent = champ.name;
      const value = document.createElement('span');
      value.textContent = describe(champ);
      row.append(label, value);
      target.append(row);
    }
  }
  const gamesLabel = c => c.games + (c.games === 1 ? ' game' : ' games');
  const winRate = c => (100 * c.wins / c.games).toFixed(1) + '%';
  list('favorites', players.slice(0, 5), c => gamesLabel(c) + ' · ' + winRate(c) + ' WR');
  list('best-rates', ranked.slice().sort(byRate).slice(0, 5),
       c => winRate(c) + ' · ' + c.wins + '/' + c.games);
  if (statsOnly) {
    const body = table.tBodies[0];
    body.replaceChildren();
    for (const champ of players) {
      const row = body.insertRow();
      row.dataset.champ = champ.name.toLowerCase();
      for (const field of [champ.name, champ.games, champ.wins, winRate(champ)]) {
        row.insertCell().textContent = field;
      }
    }
    filterSkins();
    return;
  }
  list('with-shards', eligible('with-shards-min-games').filter(c => !c.owned && c.shards > 0),
       c => gamesLabel(c) + ' · ' + c.shards + (c.shards === 1 ? ' shard' : ' shards'),
       lootAvailable ? 'None' : 'Shard inventory unavailable');
  list('without-shards', eligible('without-shards-min-games').filter(c => !c.owned && c.shards === 0), gamesLabel,
       lootAvailable ? 'None' : 'Shard inventory unavailable');
}
document.querySelectorAll('#summary input[type=checkbox]').forEach(input => input.addEventListener('change', renderSummary));
function fillStats(stats, status) {
  if (currentStatus === status && JSON.stringify(accounts[0].stats) === JSON.stringify(stats)) return;
  currentStatus = status;
  accounts[0].stats = stats;
  if (selector.value === 'all' || selector.value === '0') showAccount();
}
showAccount();
const refreshButton = document.getElementById('refresh');
refreshButton.onclick = () => location.reload();
let imagesUpdated = 0;
let liveReport = false;
async function watchStats() {
  liveReport = true;
  refreshButton.disabled = true;
  try {
    const state = await (await fetch('state')).json();
    fillStats(state.stats, state.status + (state.refreshing ? ' Refreshing thumbnails...' : ''));
    if (state.changed > imagesUpdated) {
      const changes = await (await fetch('images/' + imagesUpdated)).json();
      for (const [id, data] of changes) {
        document.querySelectorAll('[data-image="' + id + '"]').forEach(img => {
          img.src = 'data:image/jpeg;base64,' + data;
        });
      }
      imagesUpdated += changes.length;
    }
    if (state.done) {
      window.dispatchEvent(new Event('thumbnails-ready'));
      await fetch('ack');
      setInterval(() => fetch('ack').catch(() => {}), 20000);
      refreshButton.title = 'Update League inventory and match history';
      refreshButton.onclick = async () => {
        refreshButton.disabled = true;
        try {
          const response = await fetch('refresh', {method: 'POST'});
          if (!response.ok) throw new Error();
          location.replace('./');
        } catch {
          document.getElementById('status').textContent = 'Refresh unavailable. Run lol-skins.py again.';
          refreshButton.disabled = false;
        }
      };
      refreshButton.disabled = false;
      return;
    }
    setTimeout(watchStats, 1000);
  } catch {
    document.getElementById('status').textContent = 'Connection lost. Open the saved report for final stats.';
  }
}
"""


def build_html(sections, accounts, init):
    account_json = json.dumps(accounts).replace("<", r"\u003c")
    return f"""<!DOCTYPE html>
<html><head><meta charset='utf-8'>
<title>League of Legends - Fav Champs &amp; Skins</title>
<style>
  body {{ font-family: -apple-system, Segoe UI, sans-serif; background:#0b0e14; color:#e6e6e6; margin:0; padding:24px; }}
  .heading {{ display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; margin-bottom:8px; }}
  .account-controls {{ display:flex; align-items:center; gap:12px; margin-left:auto; }}
  #account, #refresh {{ font:inherit; padding:8px 12px; background:#151a24; color:#e6e6e6; border:1px solid #465269; border-radius:6px; }}
  #refresh {{ color:#83dce2; cursor:pointer; }}
  #refresh:hover {{ border-color:#83dce2; }}
  #refresh:disabled {{ opacity:.6; cursor:wait; }}
  .stats-only #summary article:nth-child(n+3), .stats-only .shards-toggle {{ display:none; }}
  .stats-only #summary {{ grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr)); }}
  #matches {{ border-collapse:collapse; width:100%; font-size:14px; font-variant-numeric:tabular-nums; }}
  #matches th, #matches td {{ padding:10px 4px; border-bottom:1px solid #293343; text-align:right; }}
  #matches th {{ color:#83dce2; }}
  #matches :is(th,td):first-child {{ text-align:left; }}
  header {{ margin-bottom: 24px; }}
  header h1 {{ margin:0 0 4px 0; }}
  header .meta {{ color:#9aa0a6; font-size:14px; }}
  #summary {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; margin:18px 0 4px; }}
  #summary article {{ background:#151a24; border:1px solid #2a3342; border-radius:10px; padding:16px; }}
  #summary h3 {{ margin:0; font-size:16px; }}
  #summary small, #summary label {{ display:block; margin:5px 0 12px; color:#abb7c8; font-size:13px; line-height:18px; }}
  #summary input {{ vertical-align:middle; margin:0 5px 2px 0; accent-color:#4ad9e0; }}
  #summary ul {{ list-style:none; padding:0; margin:0; color:#abb7c8; font-size:14px; max-height:210px; overflow-y:auto; scrollbar-color:#475569 #151a24; }}
  #summary li {{ display:flex; justify-content:space-between; flex-wrap:wrap; gap:4px; padding:7px 0; border-top:1px solid #293343; color:#edf2fa; }}
  #summary li button {{ font:inherit; color:inherit; background:none; border:0; padding:0; cursor:pointer; text-align:left; }}
  #summary li button:hover, #summary li button:focus-visible {{ color:#83dce2; text-decoration:underline; text-underline-offset:3px; }}
  #summary li span:last-child {{ color:#83dce2; font-variant-numeric:tabular-nums; font-size:13px; }}
  @media(max-width:1150px) {{ #summary {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} }}
  @media(max-width:620px) {{ #summary {{ grid-template-columns:1fr; }} }}
  section {{ margin-bottom: 32px; }}
  h2 {{ border-bottom: 1px solid #2a2f3a; padding-bottom: 6px; }}
  h2 a {{ color:#e6e6e6; text-decoration:none; }}
  h2 a:hover {{ text-decoration:underline; }}
  .count {{ color:#9aa0a6; font-weight:normal; font-size:15px; }}
  .playrate {{ color:#9aa0a6; font-size:13px; margin:2px 0 0 0; }}
  .winrate {{ color:#9aa0a6; font-size:13px; margin:2px 0 0 0; }}
  .grid {{ display:flex; flex-wrap:wrap; gap:16px; margin-top:12px; }}
  .card {{ width:260px; background:#151a24; border-radius:8px; overflow:hidden; text-align:center; padding-bottom:6px; border:2px solid #4ad9e0; }}
  .card img {{ width:260px; height:153px; object-fit:cover; display:block; cursor:zoom-in; }}
  .card.shard {{ background:transparent; border:2px dashed #888; opacity:0.7; }}
  .card img:not([src]) {{ color:#9aa0a6; font-size:13px; }}
  .name {{ font-size:12px; padding:6px 4px 2px 4px; }}
  .chromas {{ font-size:10px; color:#9aa0a6; padding-bottom:4px; }}
  .shard-badge {{ font-size:10px; color:#e0b84b; padding-bottom:4px; text-transform:uppercase; letter-spacing:0.03em; }}
  #search {{ width:100%; max-width:360px; margin-top:14px; padding:8px 12px; font-size:14px; background:#151a24; border:1px solid #2a2f3a; border-radius:6px; color:#e6e6e6; box-sizing:border-box; }}
  #search:focus {{ outline:none; border-color:#4a90e2; }}
  #no-results {{ display:none; color:#9aa0a6; }}
  .shards-toggle {{ display:flex; align-items:center; gap:6px; margin-top:10px; font-size:13px; color:#9aa0a6; }}
  .shards-toggle input {{ margin:0; }}
  #hover-preview {{ position:fixed; display:none; z-index:1000; pointer-events:none; }}
  #hover-preview img {{ display:block; max-width:min(90vw, 900px); max-height:85vh; border-radius:10px; box-shadow:0 8px 32px rgba(0,0,0,0.6); border:2px solid #2a2f3a; }}
  .art-button {{ display:block; border:0; padding:0; background:none; color:inherit; cursor:zoom-in; }}
  .art-button:focus-visible {{ outline:3px solid #83dce2; outline-offset:-3px; }}
  #splash {{ background:#151a24; color:#edf2fa; border:1px solid #465269; border-radius:10px; padding:0; }}
  #splash::backdrop {{ background:#000c; }}
  #splash img {{ display:block; max-width:94vw; max-height:80vh; }}
  #splash footer {{ display:flex; align-items:center; justify-content:space-between; padding:10px 16px; gap:16px; }}
  #splash button {{ background:none; color:#83dce2; font:inherit; border:0; cursor:pointer; }}
</style>
</head><body>
<header>
  <div class='heading'>
    <h1>League of Legends - Fav Champs &amp; Skins</h1>
    <div class='account-controls'>
      <label>Username <select id='account'><option value='all'>All/Combined</option></select></label>
      <button id='refresh' type='button' title='Reload the saved report'>Refresh</button>
    </div>
  </div>
  <div id='meta' class='meta'></div>
  <div id='status' role='status' style='color:#4ad9e0;font-size:14px;margin-top:8px'></div>
  <div id='summary' role='region' aria-label='Champion summary'>
    <article><h3>Top 5 favorites</h3><small>Most games played</small><ul id='favorites'></ul></article>
    <article><h3>Top 5 win rates</h3><label><input type='checkbox' id='min-games'>10+ games only</label><ul id='best-rates'></ul></article>
    <article><h3>No skin · Shard available</h3><label><input type='checkbox' id='with-shards-min-games'>10+ games only</label><ul id='with-shards'></ul></article>
    <article><h3>No skin · No shards</h3><label><input type='checkbox' id='without-shards-min-games'>10+ games only</label><ul id='without-shards'></ul></article>
  </div>
  <input id='search' type='text' placeholder='Filter by champion or skin name...' oninput='filterSkins()'>
  <label class='shards-toggle'><input id='shards-only' type='checkbox' oninput='filterSkins()'> Only champs with an available skin shard</label>
</header>
<table id='matches' hidden>
  <thead><tr><th>Champion</th><th>Games</th><th>Wins</th><th>Win rate</th></tr></thead>
  <tbody></tbody>
</table>
<div id='no-results'>No matches.</div>
{sections}
<div id='hover-preview'><img alt=''></div>
<dialog id='splash' aria-labelledby='splash-name'>
  <a target='_blank' rel='noopener' title='Open original image'><img alt=''></a>
  <footer><span id='splash-name'></span><form method='dialog'><button>Close</button></form></footer>
</dialog>
<script>
function filterSkins() {{
  var query = document.getElementById('search').value.trim().toLowerCase();
  var shardsOnly = document.getElementById('shards-only').checked;
  var anyVisible = false;
  if (statsOnly) {{
    for (const row of table.tBodies[0].rows) {{
      row.hidden = !row.dataset.champ.includes(query);
      if (!row.hidden) anyVisible = true;
    }}
  }} else activeGallery.querySelectorAll('section').forEach(function(section) {{
    if (shardsOnly && !section.querySelector('.card.shard')) {{
      section.style.display = 'none';
      return;
    }}
    var champMatch = section.dataset.champ.indexOf(query) !== -1;
    var sectionHasCard = !!query && champMatch && section.classList.contains('search-only');
    section.querySelectorAll('.card').forEach(function(card) {{
      var show = champMatch || card.dataset.name.indexOf(query) !== -1;
      card.style.display = show ? '' : 'none';
      if (show) sectionHasCard = true;
    }});
    section.style.display = sectionHasCard ? '' : 'none';
    if (sectionHasCard) anyVisible = true;
  }});
  document.getElementById('no-results').style.display = anyVisible ? 'none' : 'block';
}}

(function() {{
  var preview = document.getElementById('hover-preview');
  var previewImg = preview.querySelector('img');
  var pad = 20;

  function position(e) {{
    var w = preview.offsetWidth, h = preview.offsetHeight;
    var x = e.clientX + pad;
    var y = e.clientY + pad;
    if (x + w > window.innerWidth) x = e.clientX - w - pad;
    if (y + h > window.innerHeight) y = e.clientY - h - pad;
    preview.style.left = Math.max(pad, x) + 'px';
    preview.style.top = Math.max(pad, y) + 'px';
  }}

  const dialog = document.getElementById('splash');
  const original = dialog.querySelector('a');
  const caption = document.getElementById('splash-name');
  const downloads = new Map();
  let pointer, selected;

  async function downloadArt(urls, priority) {{
    for (const url of urls) {{
      if (!url) continue;
      try {{
        // Reuse the browser's disk cache across report loads, including offline.
        const response = await fetch(url, {{priority, cache:'force-cache', referrerPolicy:'no-referrer',
                                           signal:AbortSignal.timeout(8000)}});
        if (!response.ok || !response.headers.get('Content-Type')?.startsWith('image/')) continue;
        const blob = await response.blob();
        const bitmap = await createImageBitmap(blob);
        bitmap.close();
        return URL.createObjectURL(blob);
      }} catch {{ /* Try the alternate source, then the embedded thumbnail. */ }}
    }}
    return null;
  }}

  function loadArt(button, priority = 'high', tile = false) {{
    const urls = tile ? [button.dataset.tile] : [button.dataset.splash, button.dataset.fallback];
    const url = urls[0];
    if (!url) return Promise.resolve(null);
    if (!downloads.has(url)) {{
      const request = downloadArt(urls, priority).then(src => {{
        if (!src) downloads.delete(url);
        return src;
      }});
      downloads.set(url, request);
    }}
    return downloads.get(url);
  }}

  async function preloadArt(tilesOnly = false) {{
    const buttons = [...document.querySelectorAll('.art-button')];
    // Shared cards across accounts use the same pending request and blob URL.
    const queue = new Map();
    for (const button of buttons) {{
      const thumb = button.querySelector('img');
      if (thumb && !thumb.src && button.dataset.tile && (tilesOnly || !liveReport)) {{
        queue.set(thumb, async () => {{
          const src = await loadArt(button, 'low', true);
          if (src) thumb.src = src;
        }});
      }}
    }}
    if (!tilesOnly) {{
      for (const button of buttons) {{
        const url = button.dataset.splash;
        if (url && !queue.has(url)) queue.set(url, () => loadArt(button, 'low'));
      }}
    }}
    const jobs = queue.values();
    async function worker() {{
      for (const job of jobs) await job();
    }}
    await Promise.all([worker(), worker(), worker()]);
  }}
  window.addEventListener('load', () => preloadArt(), {{once:true}});
  window.addEventListener('thumbnails-ready', () => preloadArt(true), {{once:true}});

  function hidePreview() {{
    pointer = null;
    preview.style.display = 'none';
  }}
  previewImg.onload = () => {{ if (pointer) position(pointer); }};
  dialog.addEventListener('click', e => {{ if (e.target === dialog) dialog.close(); }});
  document.querySelectorAll('.art-button').forEach(button => {{
    const thumb = button.querySelector('img');
    button.addEventListener('mouseenter', e => {{
      if (dialog.open || !thumb?.src) return;
      pointer = e;
      previewImg.src = thumb.src;
      preview.style.display = 'block';
      position(e);
    }});
    button.addEventListener('mousemove', e => {{
      if (!pointer) return;
      pointer = e;
      position(e);
    }});
    button.addEventListener('mouseleave', hidePreview);
    button.addEventListener('click', async () => {{
      hidePreview();
      selected = button;
      const name = button.dataset.skin;
      caption.textContent = name + ' · Loading…';
      original.hidden = true;
      dialog.showModal();
      const src = await loadArt(button);
      if (!dialog.open || selected !== button) return;
      caption.textContent = src ? name : name + ' · Full artwork unavailable';
      if (src || thumb?.src) {{
        original.querySelector('img').src = src || thumb.src;
        original.querySelector('img').alt = name;
        if (src) original.href = src;
        else original.removeAttribute('href');
        original.hidden = false;
      }}
    }});
  }});
}})();
const accounts = {account_json};
{STATS_SCRIPT}
{init}
</script>
</body></html>
"""


def load_stats(account, riot_api_key, region, summoner, lcu, champ_name_for, report):
    puuid = summoner.get("puuid", "")
    champion_play_counts = champion_win_counts = None

    if riot_api_key:
        # Prefer the client's own "--region=" launch flag (full platform
        # id, e.g. "NA1") - only fall back to the LCU's region-locale
        # endpoint (shorter codes, e.g. "NA") if that flag wasn't present.
        platform = region
        continent = PLATFORM_TO_CONTINENT.get((platform or "").upper())
        if not continent:
            platform = fetch_region_locale(lcu)
            continent = SHORT_REGION_TO_CONTINENT.get((platform or "").upper())
        if not continent:
            print(
                f"WARNING: couldn't map platform/region '{region}'/'{platform}' to a "
                "Riot API continent - falling back to the local client's match "
                "history instead.",
                file=sys.stderr,
            )
        elif not summoner.get("gameName"):
            print(
                "WARNING: no Riot ID (gameName#tagLine) on this account, needed to "
                "resolve the Riot API puuid - falling back to the local client's "
                "match history instead.",
                file=sys.stderr,
            )
        else:
            riot_api = RiotApi(riot_api_key, continent)
            try:
                # The LCU's own "puuid" field on current-summoner is NOT the
                # same puuid the public Riot API expects (confirmed: the
                # LCU one is a 36-char local identifier, the real one is a
                # ~78-char opaque string) - resolve the real one via the
                # Riot ID instead.
                riot_puuid = fetch_riot_puuid(riot_api, summoner["gameName"], summoner["tagLine"])
            except RiotApiError as e:
                print(f"WARNING: {e}", file=sys.stderr)
                print("Falling back to the local client's match history instead.", file=sys.stderr)
            else:
                print(f"Reading full match history via Riot API ({platform} -> {continent})...")
                cache_path = account / f"{riot_puuid}.json"
                legacy = account.parent / cache_path.name
                if not cache_path.exists() and legacy.is_file():
                    _save_cache(cache_path, _load_cache(legacy))
                try:
                    champion_play_counts, champion_win_counts, total_games_played = (
                        fetch_full_match_history(riot_api, riot_puuid, cache_path, progress=report.match_progress)
                    )
                except RiotApiError as e:
                    print(f"WARNING: {e}", file=sys.stderr)
                    print("Falling back to the local client's match history instead.", file=sys.stderr)

    local_history = champion_play_counts is None
    if local_history:
        if report.stats and not report.stats.get("local"):
            return None
        report.status = "Loading game stats from local League history..."
        print("Reading match history (local client only, ~200 game ceiling)...")
        champion_play_counts, champion_win_counts, total_games_played = fetch_match_history(lcu, puuid)

    if not total_games_played:
        print(
            "WARNING: no match history found - play rate/win rate won't be shown.",
            file=sys.stderr,
        )
    play_rate_by_champ = Counter()
    win_rate_by_champ = Counter()
    for champ_id, count in champion_play_counts.items():
        play_rate_by_champ[champ_name_for(champ_id).lower()] += count
    for champ_id, count in champion_win_counts.items():
        win_rate_by_champ[champ_name_for(champ_id).lower()] += count

    return dict(total=total_games_played, games=play_rate_by_champ, wins=win_rate_by_champ,
                local=local_history)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--include-base", action="store_true", help="also list free/default skins")
    parser.add_argument(
        "--shards-only", action="store_true",
        help="only show champions that have at least one available skin shard",
    )
    parser.add_argument("--out", default="lol-skins.html", help="output HTML path")
    parser.add_argument("--no-open", action="store_true", help="don't auto-open the result")
    parser.add_argument(
        "--riot-api-key", default=None,
        help="Override the Riot API key in secrets.txt for full match history.",
    )
    parser.add_argument(
        "--cache-dir", default="match_cache",
        help="stats and match history subdirectory inside data (default: match_cache)",
    )
    argv = sys.argv[1:]
    # Keep the single positional key shorthand.
    if len(argv) == 1 and not argv[0].startswith("-"):
        argv = ["--riot-api-key", argv[0]]
    args = parser.parse_args(argv)
    args.cache_dir = (DATA_DIR / args.cache_dir).resolve()
    if DATA_DIR.resolve() not in args.cache_dir.parents:
        parser.error("--cache-dir must select a subdirectory inside data")

    report = LiveReport()
    try:
        if not args.no_open:
            report.open()
        with ThreadPoolExecutor(max_workers=2) as workers:
            generate(args, parser, report, workers)
            while report.wait_for_refresh():
                generate(args, parser, report, workers)
    except BaseException:
        report.status = "Loading stopped. Check the console for details."
        report.progress(report.status)
        raise
    finally:
        report.close()


def download_thumbnail(lcu, skin, path):
    splash = f"/lol-game-data/assets/v1/champion-splashes/{skin['championId']}/{skin['id']}.jpg"
    for source in (splash, skin.get("tilePath")):
        if not source:
            continue
        try:
            image = lcu.get_bytes(source)
        except OSError:
            continue
        if not image:
            continue
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            temp = path.with_suffix(f".{random_secrets.token_hex(6)}.tmp")
            temp.write_bytes(image)
            temp.replace(path)
        except OSError as exc:
            print(f"Thumbnail cache write failed: {exc}", file=sys.stderr)
        return image
    return None


def load_thumbnails(lcu, cache, missing, report):
    try:
        for sid, skin in missing.items():
            image = download_thumbnail(lcu, skin, cache / f"{sid}.jpg")
            if image:
                report.changes[str(sid)] = base64.b64encode(image).decode("ascii")
    finally:
        report.refreshing = False


def splash_urls(skin):
    # The asset folder preserves internal names (MonkeyKing) and Jade variants.
    path = skin.get("tilePath") or ""
    match = re.search(r"/Characters/([A-Za-z0-9_]+)/", path, re.I)
    if not match:
        return "", ""
    key = match[1].replace("KhaZix", "Khazix")
    number = int(skin["id"]) % 1000
    primary = f"https://ddragon.leagueoflegends.com/cdn/img/champion/splash/{key}_{number}.jpg"
    fallback = ""
    if "_splash_tile_" in path.lower():
        asset = path.lower().removeprefix("/lol-game-data/assets/").replace("_splash_tile_", "_splash_uncentered_")
        fallback = "https://raw.communitydragon.org/latest/plugins/rcp-be-lol-game-data/global/default/" + asset
    return primary, escape(fallback)


def render_inventory(snapshot, args, cache, missing):
    owned = snapshot["owned"]
    shards = snapshot["shards"]
    by_champ = {}
    for skin in owned:
        champ_name = skin["champion"]
        if skin.get("isBase") and not args.include_base:
            continue
        by_champ.setdefault(champ_name, []).append(skin)

    by_champ_shards = {}
    for skin in shards:
        champ_name = skin["champion"]
        by_champ_shards.setdefault(champ_name, []).append(skin)

    def render_card(skin, is_shard):
        sid = int(skin["id"])
        path = cache / f"{sid}.jpg"
        try:
            image = path.read_bytes()
        except OSError:
            image = None
        if not image:
            missing[sid] = skin
        name = escape(skin["name"])
        img_tag = f"<img data-image='{sid}' alt='{name}'>"
        if image:
            b64 = base64.b64encode(image).decode("ascii")
            img_tag = f"<img data-image='{sid}' src='data:image/jpeg;base64,{b64}' alt='{name}'>"

        if is_shard:
            note = "<div class='shard-badge'>Skin Shard</div>"
            card_class = "card shard"
        else:
            owned_chromas = skin["chromaCount"]
            note = (
                f"<div class='chromas'>+{owned_chromas} chroma(s)</div>"
                if owned_chromas
                else ""
            )
            card_class = "card"

        splash, fallback = splash_urls(skin)
        tile = fallback.replace("_splash_uncentered_", "_splash_tile_") if not image else ""
        tile_attr = f" data-tile='{tile}'" if tile else ""
        return (
            f"<div class='{card_class}' data-name='{name.lower()}'>"
            f"<button class='art-button' data-skin='{name}' data-splash='{splash}' data-fallback='{fallback}' "
            f"aria-label='View splash art for {name}'{tile_attr}>{img_tag}</button>"
            f"<div class='name'>{name}</div>{note}</div>"
        )

    sections = []
    total_skins = 0
    total_shards = 0
    all_champ_names = (
        sorted(by_champ_shards) if args.shards_only
        else sorted(set(by_champ) | set(by_champ_shards))
    )
    for champ_name in all_champ_names:
        champ_skins = list({s["name"]: s for s in by_champ.get(champ_name, [])}.values())
        champ_skins.sort(key=lambda s: s["name"])
        total_skins += len(champ_skins)

        owned_names = {s["name"] for s in champ_skins}
        champ_shards = [
            s for s in {s["name"]: s for s in by_champ_shards.get(champ_name, [])}.values()
            if s["name"] not in owned_names
        ]
        champ_shards.sort(key=lambda s: s["name"])
        total_shards += len(champ_shards)

        cards = [render_card(skin, False) for skin in champ_skins]
        cards += [render_card(skin, True) for skin in champ_shards]

        count_parts = []
        if champ_skins:
            count_parts.append(f"{len(champ_skins)} owned")
        if champ_shards:
            count_parts.append(f"{len(champ_shards)} shard{'s' if len(champ_shards) != 1 else ''}")
        count_label = ", ".join(count_parts)

        wiki_url = (
            f"https://wiki.leagueoflegends.com/en-us/{quote(champ_name.replace(' ', '_'))}/Cosmetics"
        )
        sections.append(
            f"<section data-champ='{escape(champ_name.lower())}'>"
            f"<h2><a href='{wiki_url}' target='_blank' rel='noopener'>{escape(champ_name)}</a> "
            f"<span class='count'>({count_label})</span></h2>"
            f"<div class='playrate'></div><div class='winrate'></div>"
            f"<div class='grid'>{''.join(cards)}</div></section>"
        )

    info = (f"{total_skins} skins · {total_shards} shards across {len(all_champ_names)} champions"
            f" · {snapshot['generated']}")
    return "\n".join(sections), info


def generate(args, parser, report, workers):
    riot_api_key = args.riot_api_key
    if not riot_api_key:
        secrets = Path(__file__).resolve().with_name("secrets.txt")
        try:
            riot_api_key = secrets.read_text(encoding="utf-8-sig").strip()
        except (OSError, UnicodeError):
            parser.error(f"Cannot read {secrets}. Save your Riot API key there as UTF-8.")
        if not riot_api_key or any(c.isspace() for c in riot_api_key):
            parser.error(f"Save just the Riot API key from {RIOT_DEV_PORTAL_URL} in {secrets}.")

    report.progress("Finding League Client...")
    lcu, region, summoner = connect_league(report.progress)
    summoner_id = summoner["summonerId"]

    display_name = (
        f"{summoner['gameName']}#{summoner['tagLine']}"
        if summoner.get("gameName")
        else summoner.get("displayName", "Unknown")
    )

    report.progress("Reading champion list...")
    champions = lcu.get_json(f"/lol-champions/v1/inventories/{summoner_id}/champions-minimal")
    champ_lookup = {c["id"]: c["name"] for c in champions}

    def champ_name_for(champ_id):
        return champ_lookup.get(champ_id, f"Unknown ({champ_id})")

    report.progress("Reading skin inventory...")
    skins = lcu.get_json(f"/lol-champions/v1/inventories/{summoner_id}/skins-minimal")

    # skins-minimal has been observed to list the same skin more than once
    # (identical id) and/or split one champion's skins across more than one
    # championId. Collapse by id first, then group by resolved champion name
    # rather than raw id so those don't surface as duplicate cards/sections.
    skins = list({s["id"]: s for s in skins}.values())
    shared = DATA_DIR / "skin_cache"
    catalog = update_catalog(shared / "catalog.json", skins)

    # Each chroma is also listed both nested under its parent skin's
    # "chromas" array AND as its own standalone entry (sharing the parent's
    # name). Drop the standalone entries so chromas don't show up as
    # duplicate skin cards - they're already counted via owned_chromas below.
    chroma_ids = {c["id"] for s in skins for c in s.get("chromas", [])}

    owned = [
        s for s in skins
        if s.get("ownership", {}).get("owned")
        and (args.include_base or not s.get("isBase"))
        and s["id"] not in chroma_ids
    ]

    if not owned:
        print(
            "WARNING: no owned (non-base) skins found. Re-run with --include-base "
            "if you expected base skins to show up too.",
            file=sys.stderr,
        )

    report.progress("Reading loot (skin shards)...")
    loot_available = True
    try:
        loot = lcu.get_json("/lol-loot/v1/player-loot")
    except (URLError, HTTPError):
        loot = []
        loot_available = False

    skins_by_id = {s["id"]: s for s in skins}
    owned_ids = {s["id"] for s in owned}
    shard_skin_ids = set()
    for item in loot:
        item_type = (item.get("type") or "").upper()
        if "SKIN" not in item_type or ("RENTAL" not in item_type and "SHARD" not in item_type):
            continue
        if item.get("count", 0) <= 0:
            continue
        # lootId has been seen as either the bare skin id ("81003") or a
        # prefixed form ("CHAMPION_SKIN_RENTAL_81003") - pull the trailing digits.
        digits = re.search(r"(\d+)$", str(item.get("lootId", "")))
        if not digits:
            continue
        shard_id = int(digits.group(1))
        if shard_id not in skins_by_id and str(shard_id) in catalog:
            skins_by_id[shard_id] = dict(catalog[str(shard_id)], id=shard_id)
        if shard_id in skins_by_id and shard_id not in owned_ids:
            shard_skin_ids.add(shard_id)
    shards = [skins_by_id[sid] for sid in shard_skin_ids]
    # Include champions with no cards, even when the gallery is filtered.
    # League can return multiple IDs for the same champion.
    has_skin = {champ_name_for(s["championId"]) for s in owned if not s.get("isBase")}
    shard_names = {(champ_name_for(s["championId"]), s["name"]) for s in shards if not s.get("isBase")}
    shard_counts = Counter(name for name, _ in shard_names)
    roster = [
        dict(name=name, owned=name in has_skin,
             shards=shard_counts[name] if loot_available else None)
        for name in sorted(set(champ_lookup.values()))
    ]

    if not shards and loot:
        skin_like_types = sorted({
            item.get("type") for item in loot
            if item.get("type") and "SKIN" in item["type"].upper()
        })
        if skin_like_types:
            print(
                f"No shards matched. Skin-related loot types seen: {skin_like_types} "
                "- update the matching logic in main() if these don't look right.",
                file=sys.stderr,
            )

    report.progress(f"Found {len(owned)} owned skin(s) and {len(shards)} shard(s). Downloading thumbnails...")

    account = account_directory(args.cache_dir, display_name, summoner)
    summary = account / "stats.json"
    saved = _load_cache(summary)
    if saved.get("total") and isinstance(saved.get("games"), dict) and isinstance(saved.get("wins"), dict):
        report.stats = saved
        report.status = "Showing cached game stats. Updating..."
    stats_job = workers.submit(load_stats, account, riot_api_key, region, summoner, lcu, champ_name_for, report)
    cache = shared / "graphics"
    missing = {}
    def describe_skin(skin):
        return dict(id=skin["id"], name=skin["name"], championId=skin["championId"],
                    champion=champ_name_for(skin["championId"]), tilePath=skin.get("tilePath"),
                    isBase=skin.get("isBase", False),
                    chromaCount=sum(bool(c.get("ownership", {}).get("owned")) for c in skin.get("chromas", [])))

    snapshot = dict(name=display_name, roster=roster, lootAvailable=loot_available,
                    generated=datetime.now().strftime("%Y-%m-%d %H:%M"),
                    owned=[describe_skin(s) for s in skins if s.get("ownership", {}).get("owned")
                           and s["id"] not in chroma_ids],
                    shards=[describe_skin(s) for s in shards])
    try:
        _save_cache(account / "inventory.json", snapshot)
    except OSError as exc:
        print(f"Could not save inventory: {exc}", file=sys.stderr)

    accounts = []
    galleries = []

    def add_account(name, stats, inventory):
        gallery, info = ("", "")
        if inventory:
            gallery, info = render_inventory(inventory, args, cache, missing)
        accounts.append(dict(name=name, stats=stats, info=info, roster=inventory.get("roster"),
                             lootAvailable=inventory.get("lootAvailable", False)))
        galleries.append(f"<div class='inventory' hidden>{gallery}</div>")

    add_account(display_name, report.stats, snapshot)
    # A renamed Riot ID can leave multiple directories for one account.
    seen = {account.name.rsplit("-", 1)[-1]}
    for path in sorted(account.parent.glob("*/stats.json"), key=lambda p: p.stat().st_mtime, reverse=True):
        name, _, identity = path.parent.name.rpartition("-")
        if not re.fullmatch(r"[0-9a-f]{16}", identity) or identity in seen:
            continue
        stats = _load_cache(path)
        if not stats.get("total") or not all(isinstance(stats.get(k), dict) for k in ("games", "wins")):
            continue
        inventory = _load_cache(path.parent / "inventory.json")
        add_account(inventory.get("name", name), stats, inventory)
        seen.add(identity)

    content = "\n".join(galleries)
    def render(init):
        return build_html(content, accounts, init)

    report.refreshing = bool(missing)
    if report.server:
        report.gallery = render("watchStats();")
    refresh_job = workers.submit(load_thumbnails, lcu, cache, missing, report)
    try:
        fresh = stats_job.result()
    except Exception as exc:
        print(f"Could not load game stats: {exc}", file=sys.stderr)
        fresh = None
    if fresh and fresh["total"]:
        report.stats = fresh
        report.status = "Game stats from local League history." if fresh["local"] else ""
        try:
            _save_cache(summary, fresh)
        except OSError as exc:
            print(f"Could not save stats: {exc}", file=sys.stderr)
    elif report.stats:
        report.status = "Showing cached game stats. Update unavailable."
    else:
        report.status = "Game stats unavailable. Check the console."
    refresh_job.result()
    if report.changes:
        def update_image(match):
            data = report.changes.get(match[1])
            return match[0] + f" src='data:image/jpeg;base64,{data}'" if data else match[0]
        content = re.sub(r"<img data-image='(\d+)'(?= alt=)", update_image, content)
    accounts[0]["stats"] = report.stats
    init = f"fillStats(accounts[0].stats, {json.dumps(report.status)});".replace("<", r"\u003c")
    out_path = Path(args.out)
    out_path.write_text(render(init), encoding="utf-8")
    print(f"Wrote {out_path.resolve()}")


if __name__ == "__main__":
    main()
