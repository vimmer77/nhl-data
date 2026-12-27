#!/usr/bin/env python3
"""
Daily NHL data build for the Bet365 moneyline model (and future player props).

Runs on GitHub Actions (open internet). Pulls:
  - NHL web API (api-web.nhle.com): schedules, rosters, standings, box scores (skater and goalie game logs),
    right-rail (power-play goals and opportunities)
  - NHL.com event summaries (www.nhl.com/scores/htmlreports): power-play ice time per player
  (2026-12-27: these replaced api.nhle.com/stats/rest, which began refusing requests on 2026-12-17.)
  - MoneyPuck season summaries: team 5v5 xG/high-danger/PDO, goalie GSAx

Writes (in output/):
  nhl_daily_data.xlsx   README / Schedule / Goalies / Teams / Skaters tabs
  *.csv                 same tables as CSV
  meta.json             data-through date, build time, season info

Per-game logs are stored incrementally in data/<seasonId>/ so each run only fetches recent days.
"""
import datetime as dt
import html.parser
import io
import os
import json
import math
import pathlib
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parent.parent
DATA = ROOT / os.environ.get("DATA_DIR", "data")
OUT = ROOT / os.environ.get("OUT_DIR", "output")
PT = ZoneInfo("America/Los_Angeles")
UA = {"User-Agent": "Mozilla/5.0 (personal NHL research; github.com/vimmer77/nhl-data)"}
REPORTS = "https://www.nhl.com/scores/htmlreports"
WEB = "https://api-web.nhle.com/v1"
MP = "https://moneypuck.com/moneypuck/playerData/seasonSummary"

# ---- rules (kept in one place so they match the project instructions) ----
GOALIE_PRIOR_FULL_UNTIL = 10      # starts; last season's GSAx weight fades to 0 by this many starts
GOALIE_SHRINK_MIN = 600           # phantom league-average minutes added to every goalie's rate
GOALIE_QUALIFY_MIN = 540          # pooled minutes needed to be ranked among "regular workload" goalies
ROLE_MIN_GP_CURRENT = 5           # skater games before current-season usage replaces last season's
TREND_MIN_GP = 8                  # skater games this season before a hot/cold label is given
TREND_WINDOW = 10
TREND_POINT_GAP = 3               # points above/below expectation over the window
TREND_RATIO = 1.4                 # and at least this ratio (hot) / its inverse (cold)
REFRESH_DAYS = 3                  # re-read this many recent days, to pick up official stat corrections
SHOTS_UP_RATIO = 1.10             # "usage-backed" also needs shots per game up at least 10%


WARNINGS = []   # shown in meta.json; the build still finishes
ERRORS = []     # same, and the job is also marked failed


# ---------------------------------------------------------------- fetching
def fetch(url, kind="json", retries=4, allow_404=False):
    last = None
    for i in range(retries):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=90) as r:
                b = r.read()
            return json.loads(b) if kind == "json" else b.decode("utf-8")
        except urllib.error.HTTPError as e:
            if e.code == 404 and allow_404:
                return None
            last = e
        except Exception as e:  # network hiccup
            last = e
        time.sleep(2 * (i + 1))
    raise RuntimeError(f"fetch failed: {url} -> {last!r}")


def moneypuck(year, kind, cache_ok):
    """Season summary CSV. Prior seasons are cached; the current one is refreshed daily."""
    f = DATA / "moneypuck" / f"{year}_{kind}.csv"
    f.parent.mkdir(parents=True, exist_ok=True)
    if cache_ok and f.exists():
        return pd.read_csv(f)
    try:
        txt = fetch(f"{MP}/{year}/regular/{kind}.csv", kind="text", allow_404=True)
    except RuntimeError as e:
        if not f.exists():
            raise
        ERRORS.append(f"MoneyPuck {kind} not refreshed, using the last saved copy ({e})"[:300])
        return pd.read_csv(f)
    if txt is None:
        return None
    f.write_text(txt)
    return pd.read_csv(io.StringIO(txt))


# ---------------------------------------------------------------- season setup
def season_ids(today):
    start = today.year if today.month >= 7 else today.year - 1
    return start, f"{start}{start + 1}", f"{start - 1}{start}"


def standings():
    """Current teams with their records."""
    s = fetch(f"{WEB}/standings/now")
    return pd.DataFrame([{"team": t["teamAbbrev"]["default"], "w": t.get("wins"), "l": t.get("losses"),
                          "otl": t.get("otLosses")} for t in s["standings"]]).sort_values("team", ignore_index=True)


def club_schedules(teams, sid):
    games = {}
    per_team = {}
    for t in teams:
        d = fetch(f"{WEB}/club-schedule-season/{t}/{sid}", allow_404=True) or {}
        dates = []
        for g in d.get("games", []):
            if g.get("gameType") != 2:
                continue
            gd = g["gameDate"]
            dates.append(gd)
            games[g["id"]] = {"gameId": g["id"], "date": gd, "startTimeUTC": g.get("startTimeUTC"),
                              "away": g["awayTeam"]["abbrev"], "home": g["homeTeam"]["abbrev"],
                              "state": g.get("gameState")}
        per_team[t] = sorted(set(dates))
    return pd.DataFrame(games.values()), per_team


def rosters(teams):
    rows = []
    for t in teams:
        d = fetch(f"{WEB}/roster/{t}/current", allow_404=True) or {}
        for grp in ("forwards", "defensemen", "goalies"):
            for p in d.get(grp, []):
                rows.append({"playerId": p["id"], "team": t, "pos": p.get("positionCode"),
                             "name": f'{p["firstName"]["default"]} {p["lastName"]["default"]}'})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- game logs (incremental)
SK_COLS = ["playerId", "gameId", "gameDate", "skaterFullName", "teamAbbrev", "opponentTeamAbbrev", "homeRoad",
           "positionCode", "goals", "assists", "points", "shots", "ppPoints", "timeOnIce", "ppTimeOnIce"]
GL_COLS = ["playerId", "gameId", "gameDate", "goalieFullName", "teamAbbrev", "opponentTeamAbbrev",
           "gamesStarted", "shotsAgainst", "saves", "goalsAgainst", "timeOnIce"]
PP_COLS = ["gameId", "gameDate", "team", "ppGoals", "ppOpps", "ppGoalsAgainst", "timesShorthanded"]
FINAL = ("OFF", "FINAL")


def secs(mmss):
    m, x = str(mmss).split(":")
    return int(m) * 60 + int(x)


class _Rows(html.parser.HTMLParser):
    """Text of each table row's own cells (the NHL reports nest tables)."""
    def __init__(self):
        super().__init__()
        self.stack, self.rows = [], []

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.stack.append([])
        elif tag in ("td", "th") and self.stack:
            self.stack[-1].append("")

    def handle_endtag(self, tag):
        if tag == "tr" and self.stack:
            self.rows.append([" ".join(c.split()) for c in self.stack.pop()])

    def handle_data(self, data):
        if self.stack and self.stack[-1]:
            self.stack[-1][-1] += data


def parse_event_summary(text):
    """{("away"|"home", sweater number): (total TOI, PP TOI)} in seconds. Raises if the layout is not as expected."""
    p = _Rows()
    p.feed(text)
    out, side, sub = {}, -1, 0
    for r in p.rows:
        if len(r) > 7 and r[1:4] == ["G", "A", "P"]:
            side += 1
        elif r == ["TOT", "SHF", "AVG", "PP", "SH", "EV"]:
            sub += 1
        elif side in (0, 1) and len(r) == 25 and r[0].isdigit() and r[1] in ("C", "L", "R", "D") and r[9]:
            out[("away", "home")[side], int(r[0])] = (secs(r[9]), secs(r[12] or "0:00"))
    if side != 1 or sub != 2 or len(out) < 30:
        raise ValueError(f"event summary layout not recognised ({side + 1} teams, {len(out)} skaters)")
    return out


def parse_boxscore(d, names, pp_toi=None):
    """Skater and goalie rows in the same format as the stored logs. pp_toi: parse_event_summary() or None."""
    sk, gl = [], []
    for side, other, hr in (("away", "home", "R"), ("home", "away", "H")):
        team, opp = d[f"{side}Team"]["abbrev"], d[f"{other}Team"]["abbrev"]
        st = d["playerByGameStats"][f"{side}Team"]
        base = {"gameId": d["id"], "gameDate": d["gameDate"], "teamAbbrev": team, "opponentTeamAbbrev": opp}
        for p in st["forwards"] + st["defense"]:
            toi, pp = secs(p["toi"]), None
            if pp_toi is not None:
                es = pp_toi.get((side, p["sweaterNumber"]))
                if es is not None and abs(es[0] - toi) <= 60:   # same player: total ice time agrees
                    pp = es[1]
                elif toi == 0:
                    pp = 0
            sk.append({**base, "playerId": p["playerId"], "homeRoad": hr, "positionCode": p["position"],
                       "skaterFullName": names.get(p["playerId"], p["name"]["default"]),
                       "goals": p["goals"], "assists": p["assists"], "points": p["points"], "shots": p["sog"],
                       "ppPoints": None, "timeOnIce": toi, "ppTimeOnIce": pp})
        for p in st["goalies"]:
            if secs(p["toi"]) == 0:
                continue
            gl.append({**base, "playerId": p["playerId"],
                       "goalieFullName": names.get(p["playerId"], p["name"]["default"]),
                       "gamesStarted": int(bool(p["starter"])), "shotsAgainst": p["shotsAgainst"],
                       "saves": p["saves"], "goalsAgainst": p["goalsAgainst"], "timeOnIce": secs(p["toi"])})
    if len(sk) < 30 or sum(g["gamesStarted"] for g in gl) != 2:
        raise ValueError(f"box score incomplete ({len(sk)} skaters, {sum(g['gamesStarted'] for g in gl)} starters)")
    return sk, gl


def parse_powerplay(d, gid, date, away, home):
    v = next(x for x in d["teamGameStats"] if x["category"] == "powerPlay")
    (ag, ao), (hg, ho) = ([int(n) for n in v[k].split("/")] for k in ("awayValue", "homeValue"))
    return [dict(zip(PP_COLS, (gid, date, away, ag, ao, hg, ho))), dict(zip(PP_COLS, (gid, date, home, hg, ho, ag, ao)))]


def stored(sid, name, cols, today):
    """A saved per-game table, before today. Test mode starts from the real data so it needn't rebuild the season."""
    for f in (DATA / sid / name, ROOT / "data" / sid / name):
        if f.exists():
            d = pd.read_csv(f)
            return d[d["gameDate"].astype(str) < today].reset_index(drop=True)
    return pd.DataFrame(columns=cols)


def completed(games, today):
    if not len(games):
        return games
    return games[(games["date"] < today) & games["state"].isin(FINAL)].sort_values(["date", "gameId"])


def update_logs(sid, games, ros, today):
    """Add every finished game that is missing, and re-read the last few days for corrections."""
    folder = DATA / sid
    folder.mkdir(parents=True, exist_ok=True)
    sk, gl = stored(sid, "skater_games.csv", SK_COLS, today), stored(sid, "goalie_games.csv", GL_COLS, today)
    names = {**dict(zip(sk["playerId"], sk["skaterFullName"])), **dict(zip(gl["playerId"], gl["goalieFullName"])),
             **(dict(zip(ros["playerId"], ros["name"])) if len(ros) else {})}
    recent = (dt.date.fromisoformat(today) - dt.timedelta(days=REFRESH_DAYS)).isoformat()
    complete = set(sk["gameId"]) & set(gl["gameId"])
    no_pp = set(sk.loc[sk["ppTimeOnIce"].isna(), "gameId"])
    old = {(r.playerId, r.gameId): (r.ppPoints, r.ppTimeOnIce) for r in sk.itertuples()}
    new_s, new_g, failed, pp_missing = [], [], [], []
    for g in completed(games, today).itertuples():
        if g.gameId in complete and g.gameId not in no_pp and g.date < recent:
            continue
        try:
            box = fetch(f"{WEB}/gamecenter/{g.gameId}/boxscore")
            if box.get("gameState") not in FINAL:   # this feed sometimes serves an old mid-game copy
                box = fetch(f"{WEB}/gamecenter/{g.gameId}/boxscore?v=2")
            if box.get("gameState") not in FINAL:
                raise ValueError(f"box score still says {box.get('gameState')}")
            try:
                es = parse_event_summary(fetch(f"{REPORTS}/{sid}/ES{str(g.gameId)[4:]}.HTM", kind="text"))
            except Exception as e:
                es = None
                print(f"event summary {g.gameId}: {e}")
            s_rows, g_rows = parse_boxscore(box, names, es)
        except Exception as e:
            print(f"box score {g.gameId}: {e}")
            if g.gameId not in complete:
                failed.append(g.gameId)
            continue
        for r in s_rows:   # keep values already stored that this source can't give
            o = old.get((r["playerId"], r["gameId"]))
            if o is not None:
                r["ppPoints"] = o[0]
                if r["ppTimeOnIce"] is None:
                    r["ppTimeOnIce"] = o[1]
        if any(pd.isna(r["ppTimeOnIce"]) for r in s_rows):
            pp_missing.append(g.gameId)
        new_s += s_rows
        new_g += g_rows
    done = {r["gameId"] for r in new_s}
    if done:
        sk = pd.concat([d for d in (sk[~sk["gameId"].isin(done)], pd.DataFrame(new_s)[SK_COLS]) if len(d)])
        gl = pd.concat([d for d in (gl[~gl["gameId"].isin(done)], pd.DataFrame(new_g)[GL_COLS]) if len(d)])
        sk = sk.sort_values(["gameDate", "playerId"], ignore_index=True)
        gl = gl.sort_values(["gameDate", "playerId"], ignore_index=True)
    for c in ("ppPoints", "ppTimeOnIce"):
        sk[c] = pd.array(pd.to_numeric(sk[c]), dtype="Int64")
    sk.to_csv(folder / "skater_games.csv", index=False)
    gl.to_csv(folder / "goalie_games.csv", index=False)
    print(f"box scores read {len(done)}, failed {len(failed)}, without PP ice time {len(pp_missing)}")
    if failed:
        ERRORS.append(f"{len(failed)} finished game(s) missing from the logs: {failed[:10]}")
    if pp_missing:
        WARNINGS.append(f"PP ice time missing for {len(pp_missing)} game(s), each player's average used: {pp_missing[:10]}")
    # a missing PP time is estimated for this run only (never saved) from the player's other games
    pp = sk["ppTimeOnIce"].astype(float)
    sk["ppTimeOnIce"] = pp.fillna(pp.groupby(sk["playerId"]).transform("mean")).fillna(0.0)
    return sk, gl


def update_powerplay(sid, games, today):
    """Power-play goals and opportunities per team per game. The first run reads the whole season so far."""
    df = stored(sid, "team_pp_games.csv", PP_COLS, today)
    recent = (dt.date.fromisoformat(today) - dt.timedelta(days=REFRESH_DAYS)).isoformat()
    have, rows, failed = set(df["gameId"]), [], []
    for g in completed(games, today).itertuples():
        if g.gameId in have and g.date < recent:
            continue
        try:
            rows += parse_powerplay(fetch(f"{WEB}/gamecenter/{g.gameId}/right-rail"), g.gameId, g.date, g.away, g.home)
        except Exception as e:
            print(f"power play {g.gameId}: {e}")
            if g.gameId not in have:
                failed.append(g.gameId)
            if len(failed) >= 15 and not rows:
                failed.append("stopped early")
                break
    if rows:
        new = pd.DataFrame(rows)[PP_COLS]
        df = pd.concat([d for d in (df[~df["gameId"].isin(new["gameId"])], new) if len(d)])
        df = df.sort_values(["gameDate", "gameId", "team"], ignore_index=True)
    df.to_csv(DATA / sid / "team_pp_games.csv", index=False)
    print(f"power-play games read {len(rows) // 2}, failed {len(failed)}")
    if failed:
        WARNINGS.append(f"PP%/PK% missing {len(failed)} game(s): {failed[:10]}")
    return df


def pp_pct(df):
    """PP% and PK% per team from per-game rows."""
    t = df.groupby("team")[PP_COLS[3:]].sum().astype(float)
    return pd.DataFrame({"pp": 100 * t["ppGoals"] / t["ppOpps"].replace(0, np.nan),
                         "pk": 100 * (1 - t["ppGoalsAgainst"] / t["timesShorthanded"].replace(0, np.nan))}).reset_index()


def prior_file(prior_sid, name):
    return next((f for f in (DATA / prior_sid / name, ROOT / "data" / prior_sid / name) if f.exists()), None)


def prior_skater_agg(prior_sid):
    f = prior_file(prior_sid, "skater_agg.csv")
    if f:
        return pd.read_csv(f)
    logs = prior_file(prior_sid, "skater_games.csv")   # first build of a new season: add up last season's logs
    if not logs:
        raise RuntimeError(f"no {prior_sid} skater data saved")
    g = pd.read_csv(logs).sort_values("gameDate").groupby("playerId")
    df = g.agg(skaterFullName=("skaterFullName", "last"), positionCode=("positionCode", "last"),
               gamesPlayed=("gameId", "nunique"), goals=("goals", "sum"), assists=("assists", "sum"),
               points=("points", "sum"), shots=("shots", "sum"), timeOnIcePerGame=("timeOnIce", "mean"),
               ppTimeOnIcePerGame=("ppTimeOnIce", "mean")).reset_index()
    (DATA / prior_sid).mkdir(parents=True, exist_ok=True)
    df.to_csv(DATA / prior_sid / "skater_agg.csv", index=False)
    return df


def prior_team_pp(prior_sid):
    f = prior_file(prior_sid, "team_pp.csv")
    if f:
        return pd.read_csv(f)
    f = prior_file(prior_sid, "team_pp_games.csv")
    if not f:
        raise RuntimeError(f"no {prior_sid} team PP/PK data saved")
    return pp_pct(pd.read_csv(f))


# ---------------------------------------------------------------- goalies
def goalie_table(mp_cur, mp_prior, gl, ros):
    def mp_all(df):
        if df is None or not len(df):
            return pd.DataFrame(columns=["playerId", "mp_name", "mp_team", "gp", "toi_min", "gsax"])
        a = df[df["situation"] == "all"].assign(gsax=lambda x: x["xGoals"] - x["goals"])
        a = a.groupby("playerId", as_index=False).agg(mp_name=("name", "last"), mp_team=("team", "last"),
                                                      gp=("games_played", "sum"), toi_sec=("icetime", "sum"),
                                                      gsax=("gsax", "sum"))
        return a.assign(toi_min=a["toi_sec"] / 60).drop(columns="toi_sec")

    cur, pri = mp_all(mp_cur), mp_all(mp_prior)
    ids = set(cur["playerId"]) | set(pri["playerId"]) | set(ros.loc[ros["pos"] == "G", "playerId"])
    if len(gl):
        ids |= set(gl["playerId"])
    df = pd.DataFrame({"playerId": sorted(ids)})
    df = df.merge(cur.add_suffix("_cur").rename(columns={"playerId_cur": "playerId"}), on="playerId", how="left")
    df = df.merge(pri.add_suffix("_pri").rename(columns={"playerId_pri": "playerId"}), on="playerId", how="left")

    if len(gl):
        starts = gl.groupby("playerId")["gamesStarted"].sum()
        last = gl[gl["gamesStarted"] == 1].groupby("playerId")["gameDate"].max()
        lteam = gl.sort_values("gameDate").groupby("playerId")["teamAbbrev"].last()
        gname = gl.groupby("playerId")["goalieFullName"].last()
        team_starts = gl[gl["gamesStarted"] == 1].groupby("teamAbbrev").size()
    else:
        starts = last = lteam = gname = pd.Series(dtype=object)
        team_starts = pd.Series(dtype=float)
    df["starts"] = df["playerId"].map(starts).fillna(0).astype(int)
    df["last_start"] = df["playerId"].map(last)
    r = ros[ros["pos"] == "G"].set_index("playerId")
    df["team"] = df["playerId"].map(r["team"]).fillna(df["playerId"].map(lteam)).fillna(df["mp_team_cur"]).fillna(df["mp_team_pri"])
    df["name"] = df["playerId"].map(r["name"]).fillna(df["playerId"].map(gname)).fillna(df["mp_name_cur"]).fillna(df["mp_name_pri"])
    # keep goalies who are on a roster now, or started this season
    df = df[df["playerId"].isin(r.index) | (df["starts"] > 0)].copy()

    for c in ["gsax_cur", "toi_min_cur", "gsax_pri", "toi_min_pri", "gp_pri", "gp_cur"]:
        df[c] = df[c].fillna(0.0)
    df["w_prior"] = (1 - df["starts"] / GOALIE_PRIOR_FULL_UNTIL).clip(lower=0)
    num = df["gsax_cur"] + df["w_prior"] * df["gsax_pri"]
    den = df["toi_min_cur"] + df["w_prior"] * df["toi_min_pri"]
    df["pooled_min"] = den
    df["gsax60"] = num / ((den + GOALIE_SHRINK_MIN) / 60)
    df["team_start_share"] = np.where(df["team"].map(team_starts).fillna(0) > 0,
                                      df["starts"] / df["team"].map(team_starts).replace(0, np.nan), np.nan)

    q = df[df["pooled_min"] >= GOALIE_QUALIFY_MIN].sort_values("gsax60", ascending=False).copy()
    n = len(q)
    q["rank"] = np.arange(1, n + 1)
    top3, mid3 = math.ceil(n / 3), math.ceil(2 * n / 3)
    q["tier"] = np.select([q["rank"] <= 5, q["rank"] <= top3, q["rank"] <= mid3],
                          ["Elite", "Above-average", "Average"], "Replacement-level")
    avg_cut = q.loc[q["rank"] == mid3, "gsax60"].min() if n else 0
    df = df.merge(q[["playerId", "rank", "tier"]], on="playerId", how="left")
    nodata = (df["toi_min_cur"] + df["toi_min_pri"]) == 0
    small = df["tier"].isna()
    df.loc[small & (df["gsax60"] >= avg_cut) & ~nodata, "tier"] = "Average (small sample)"
    df.loc[small & (df["gsax60"] < avg_cut) & ~nodata, "tier"] = "Replacement-level (small sample)"
    df.loc[small & nodata, "tier"] = "Replacement-level (no NHL data)"

    out = pd.DataFrame({
        "Goalie": df["name"], "Team": df["team"], "Tier": df["tier"], "Rank": df["rank"],
        "GSAx/60 (blended)": df["gsax60"].round(3),
        "Starts this season": df["starts"], "GSAx this season": df["gsax_cur"].round(1),
        "GP last season": df["gp_pri"].astype(int), "GSAx last season": df["gsax_pri"].round(1),
        "Last-season weight": df["w_prior"].round(2),
        "Team start share": (df["team_start_share"] * 100).round(0),
        "Last start": df["last_start"], "playerId": df["playerId"],
    })
    order = {"Elite": 0, "Above-average": 1, "Average": 2, "Average (small sample)": 3,
             "Replacement-level": 4, "Replacement-level (small sample)": 5, "Replacement-level (no NHL data)": 6}
    out["_o"] = out["Tier"].map(order)
    return out.sort_values(["Team", "_o", "Starts this season"], ascending=[True, True, False]).drop(columns="_o")


# ---------------------------------------------------------------- teams
def team_game_rows(sk):
    if not len(sk):
        return pd.DataFrame(columns=["team", "gameId", "gameDate", "gf", "sf", "ga", "sa"])
    t = sk.groupby(["teamAbbrev", "gameId", "gameDate", "opponentTeamAbbrev"], as_index=False)[["goals", "shots"]].sum()
    t = t.rename(columns={"teamAbbrev": "team", "goals": "gf", "shots": "sf"})
    opp = t[["team", "gameId", "gf", "sf"]].rename(columns={"team": "opponentTeamAbbrev", "gf": "ga", "sf": "sa"})
    return t.merge(opp, on=["opponentTeamAbbrev", "gameId"], how="left")


def mp_team5(df):
    if df is None or not len(df):
        return pd.DataFrame(columns=["team", "xgf", "hdcf", "pdo", "gp5", "xgf60", "xga60"])
    a = df[df["situation"] == "5on5"]
    xf, xa = a["flurryScoreVenueAdjustedxGoalsFor"], a["flurryScoreVenueAdjustedxGoalsAgainst"]
    hf, ha = a["highDangerShotsFor"], a["highDangerShotsAgainst"]
    sh = a["goalsFor"] / a["shotsOnGoalFor"]
    sv = 1 - a["goalsAgainst"] / a["shotsOnGoalAgainst"]
    ice = a["iceTime"].where(a["iceTime"] > 0)  # seconds of 5v5 ice time
    return pd.DataFrame({"team": a["team"], "xgf": 100 * xf / (xf + xa), "hdcf": 100 * hf / (hf + ha),
                         "pdo": sh + sv, "gp5": a["games_played"],
                         "xgf60": 3600 * xf / ice, "xga60": 3600 * xa / ice})


def team_table(teams, ts_cur, ts_pri, mp_cur, mp_pri, sk, gl):
    df = pd.DataFrame({"team": teams})
    df = df.merge(ts_cur, on="team", how="left").merge(
        ts_pri[["team", "pp", "pk"]].rename(columns={"pp": "pp_pri", "pk": "pk_pri"}), on="team", how="left")
    c5, p5 = mp_team5(mp_cur), mp_team5(mp_pri)
    df = df.merge(c5.drop(columns="gp5"), on="team", how="left")
    df = df.merge(p5.drop(columns="gp5").add_suffix("_pri").rename(columns={"team_pri": "team"}), on="team", how="left")

    tg = team_game_rows(sk)
    last10 = tg.sort_values("gameDate").groupby("team").tail(10).groupby("team")[["gf", "ga", "sf", "sa"]].sum()
    df["l10_gf"] = df["team"].map(last10["gf"]) if len(last10) else np.nan
    df["l10_ga"] = df["team"].map(last10["ga"]) if len(last10) else np.nan
    df["l10_sog"] = df["team"].map(100 * last10["sf"] / (last10["sf"] + last10["sa"])) if len(last10) else np.nan
    if len(gl):
        st = gl[gl["gamesStarted"] == 1].sort_values("gameDate", ascending=False)
        recent = st.groupby("teamAbbrev")["goalieFullName"].apply(lambda s: " / ".join(s.head(5)))
        df["recent_starters"] = df["team"].map(recent)
    else:
        df["recent_starters"] = ""
    gp_logs = tg.groupby("team")["gameId"].nunique() if len(tg) else pd.Series(dtype=float)
    df["gp"] = df["team"].map(gp_logs).fillna(0).astype(int)  # from game logs, so it matches "data through"
    rec = df.apply(lambda r: f'{int(r.w)}-{int(r.l)}-{int(r.otl)}' if r.gp > 0 and pd.notna(r.w) else "", axis=1)
    return pd.DataFrame({
        "Team": df["team"], "GP": df["gp"], "Record (W-L-OTL)": rec,
        "PP% this season": df["pp"].round(1), "PK% this season": df["pk"].round(1),
        "PP% last season": df["pp_pri"].round(1), "PK% last season": df["pk_pri"].round(1),
        "5v5 xGF% this season": df["xgf"].round(1), "5v5 HDCF% this season": df["hdcf"].round(1),
        "5v5 PDO this season": df["pdo"].round(3),
        "5v5 xGF% last season": df["xgf_pri"].round(1), "5v5 HDCF% last season": df["hdcf_pri"].round(1),
        "5v5 PDO last season": df["pdo_pri"].round(3),
        "Last 10: GF": df["l10_gf"], "Last 10: GA": df["l10_ga"], "Last 10: shot share %": df["l10_sog"].round(1),
        "Recent starting goalies (newest first)": df["recent_starters"],
        # added 2026-10-09 for the betting model's offense-vs-defense matchups (score- and venue-adjusted, per 60 min of 5v5)
        "5v5 xGF/60 this season": df["xgf60"].round(3), "5v5 xGA/60 this season": df["xga60"].round(3),
        "5v5 xGF/60 last season": df["xgf60_pri"].round(3), "5v5 xGA/60 last season": df["xga60_pri"].round(3),
    })


# ---------------------------------------------------------------- schedule / rest
def schedule_table(games, per_team, gl, gp_by_team, today, days=3):
    if not len(games):
        return pd.DataFrame()
    want = [(today + dt.timedelta(days=i)).isoformat() for i in range(days)]
    g = games[games["date"].isin(want)].sort_values(["date", "startTimeUTC"])
    last_starter = {}
    if len(gl):
        st = gl[gl["gamesStarted"] == 1].sort_values("gameDate")
        last_starter = st.groupby("teamAbbrev")["goalieFullName"].last().to_dict()

    def rest(team, date):
        ds = [d for d in per_team.get(team, []) if d < date]
        if not ds:
            return "Season opener", "No", "No"
        d0 = dt.date.fromisoformat(date)
        prev = dt.date.fromisoformat(ds[-1])
        r = (d0 - prev).days - 1
        in3 = sum(1 for d in ds if (d0 - dt.date.fromisoformat(d)).days <= 3)
        return r, "Yes" if r == 0 else "No", "Yes" if in3 >= 2 else "No"

    rows = []
    for x in g.itertuples():
        start = pd.Timestamp(x.startTimeUTC)
        ar, ab, a3 = rest(x.away, x.date)
        hr, hb, h3 = rest(x.home, x.date)
        rows.append({"Date": x.date, "Start (ET)": start.tz_convert("America/New_York").strftime("%-I:%M %p"),
                     "Start (PT)": start.tz_convert(PT).strftime("%-I:%M %p"), "Away": x.away, "Home": x.home,
                     "Away rest days": ar, "Away back-to-back": ab, "Away 3-in-4": a3,
                     "Home rest days": hr, "Home back-to-back": hb, "Home 3-in-4": h3,
                     "Away GP": gp_by_team.get(x.away, 0), "Home GP": gp_by_team.get(x.home, 0),
                     "Away last starting goalie": last_starter.get(x.away, ""),
                     "Home last starting goalie": last_starter.get(x.home, "")})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------- skaters
def skater_table(sk, prior, ros):
    ros_s = ros[ros["pos"] != "G"].copy()
    if len(sk):
        sk = sk.sort_values("gameDate")
        tg = sk.groupby("teamAbbrev")["gameId"].unique()
        team_last10 = {t: set(pd.Series(ids).tail(10)) for t, ids in tg.items()}
        cur = sk.groupby("playerId").agg(gp=("gameId", "nunique"), g=("goals", "sum"), a=("assists", "sum"),
                                         p=("points", "sum"), s=("shots", "sum"), toi=("timeOnIce", "sum"),
                                         pptoi=("ppTimeOnIce", "sum"), name=("skaterFullName", "last"),
                                         pos=("positionCode", "last"), team=("teamAbbrev", "last"))
        recent = sk[[gid in team_last10.get(t, ()) for t, gid in zip(sk["teamAbbrev"], sk["gameId"])]]
        recent_players = recent[["playerId", "teamAbbrev"]].drop_duplicates()
        l10gp = recent.groupby("playerId")["gameId"].nunique()
    else:
        cur = pd.DataFrame(columns=["gp", "g", "a", "p", "s", "toi", "pptoi", "name", "pos", "team"])
        recent_players = pd.DataFrame(columns=["playerId", "teamAbbrev"])
        l10gp = pd.Series(dtype=float)

    base = ros_s[["playerId", "team", "pos", "name"]]
    extra = recent_players.rename(columns={"teamAbbrev": "team"})
    extra = extra[~extra["playerId"].isin(base["playerId"])]
    if len(extra):
        extra = extra.assign(pos=extra["playerId"].map(cur["pos"]), name=extra["playerId"].map(cur["name"]))
    df = pd.concat([base, extra]).drop_duplicates("playerId").reset_index(drop=True)
    df = df.join(cur.drop(columns=["name", "pos", "team"]), on="playerId")
    pr = prior.set_index("playerId")
    df["p_gp"] = df["playerId"].map(pr["gamesPlayed"]).fillna(0)
    df["p_toi_pg"] = df["playerId"].map(pr["timeOnIcePerGame"]).fillna(0) / 60
    df["p_pp_pg"] = df["playerId"].map(pr["ppTimeOnIcePerGame"]).fillna(0) / 60
    for c in ["gp", "g", "a", "p", "s", "toi", "pptoi"]:
        df[c] = df[c].fillna(0)
    df["toi_pg"] = np.where(df["gp"] > 0, df["toi"] / 60 / df["gp"].replace(0, np.nan), np.nan)
    df["pp_pg"] = np.where(df["gp"] > 0, df["pptoi"] / 60 / df["gp"].replace(0, np.nan), np.nan)

    # last-N window per player
    win = {}
    if len(sk):
        for pid, grp in sk.groupby("playerId"):
            w = grp.tail(TREND_WINDOW)
            win[pid] = dict(n=len(w), g=w["goals"].sum(), a=w["assists"].sum(), p=w["points"].sum(),
                            s=w["shots"].sum(), toi=w["timeOnIce"].sum() / 60, pp=w["ppTimeOnIce"].sum() / 60)
    W = pd.DataFrame.from_dict(win, orient="index")
    for c in ["n", "g", "a", "p", "s", "toi", "pp"]:
        df[f"w_{c}"] = df["playerId"].map(W[c]) if len(W) else np.nan
    df["l10_team_gp"] = df["playerId"].map(l10gp).fillna(0)

    # usage basis for roles: recent games if enough, else this season, else last season
    use_recent = df["w_n"].fillna(0) >= 3
    use_cur = (df["gp"] >= ROLE_MIN_GP_CURRENT) & ~use_recent
    df["basis_toi"] = np.select([use_recent, use_cur], [df["w_toi"] / df["w_n"], df["toi_pg"]], df["p_toi_pg"])
    df["basis_pp"] = np.select([use_recent, use_cur], [df["w_pp"] / df["w_n"], df["pp_pg"]], df["p_pp_pg"])
    df["basis_src"] = np.select([use_recent, use_cur], ["last games", "this season"], "last season")
    df.loc[(df["basis_src"] == "last season") & (df["p_gp"] == 0), "basis_src"] = "no NHL data"

    df["Role"] = "Depth F"
    df["PP1"] = ""
    for t, grp in df.groupby("team"):
        d = grp[grp["pos"] == "D"].sort_values("basis_toi", ascending=False)
        for i, idx in enumerate(d.index):
            df.loc[idx, "Role"] = "Top-pair D" if i < 2 else ("Top-4 D" if i < 4 else "Depth D")
        f = grp[grp["pos"] != "D"].sort_values("basis_toi", ascending=False)
        for i, idx in enumerate(f.index):
            df.loc[idx, "Role"] = "Top-6 F" if i < 6 else "Depth F"
        c = f[f["pos"] == "C"]
        if len(c):
            df.loc[c.index[0], "Role"] = "Top-line C"
        pp = grp[grp["basis_pp"] >= 1.0].sort_values("basis_pp", ascending=False).head(5)
        df.loc[pp.index, "PP1"] = "Yes"
    df.loc[df["basis_src"] == "no NHL data", "Role"] = "Depth (no NHL data)"

    # hot / cold
    labels, detail = [], []
    for r in df.itertuples():
        if r.gp < TREND_MIN_GP or not r.w_n or r.w_n < TREND_WINDOW / 2:
            labels.append("Not enough games"); detail.append(""); continue
        wprior = max(0.0, 1 - (r.gp - r.w_n) / 30)
        p_toi_total = r.p_toi_pg * r.p_gp
        pri = pr.loc[r.playerId] if r.playerId in pr.index else None
        p_pts = pri["points"] if pri is not None else 0
        p_g = pri["goals"] if pri is not None else 0
        p_s = pri["shots"] if pri is not None else 0
        b_toi = (r.toi / 60 - r.w_toi) + wprior * p_toi_total
        b_pts = (r.p - r.w_p) + wprior * p_pts
        b_g = (r.g - r.w_g) + wprior * p_g
        b_s = (r.s - r.w_s) + wprior * p_s
        b_gp = (r.gp - r.w_n) + wprior * r.p_gp
        b_pp_total = (r.pptoi / 60 - r.w_pp) + wprior * r.p_pp_pg * r.p_gp
        if b_toi < 300 or b_gp < 5:
            labels.append("Not enough baseline"); detail.append(""); continue
        exp_p = b_pts / b_toi * r.w_toi
        shots_ratio = (r.w_s / r.w_toi) / (b_s / b_toi) if b_s > 0 else np.nan
        sh_pct = b_g / b_s if b_s > 0 else 0.1
        goal_luck = r.w_g - sh_pct * r.w_s
        toi_d = r.w_toi / r.w_n - b_toi / b_gp
        pp_d = r.w_pp / r.w_n - b_pp_total / b_gp
        shots_pg_ratio = (r.w_s / r.w_n) / (b_s / b_gp) if b_s > 0 else np.nan
        info = (f"{int(r.w_p)} pts vs {exp_p:.1f} expected in last {int(r.w_n)}; TOI {toi_d:+.1f} min/gm; "
                f"PP {pp_d:+.1f} min/gm; shots/gm x{shots_pg_ratio:.2f}; shots per TOI x{shots_ratio:.2f}; "
                f"goals vs shooting% {goal_luck:+.1f}")
        hot = (r.w_p - exp_p >= TREND_POINT_GAP) and (r.w_p >= TREND_RATIO * exp_p)
        cold = (exp_p - r.w_p >= TREND_POINT_GAP) and (r.w_p <= exp_p / TREND_RATIO)
        if hot:
            # Props definition: more ice time / PP time AND more shots per game.
            lab = ("Hot – usage-backed" if ((toi_d >= 1.5 or pp_d >= 1.0) and shots_pg_ratio >= SHOTS_UP_RATIO)
                   else "Hot – shooting luck" if goal_luck >= 2 else "Hot – mixed")
        elif cold:
            lab = ("Cold – usage down" if (toi_d <= -1.5 or pp_d <= -1.0)
                   else "Cold – shots steady" if shots_ratio >= 0.8 else "Cold – shots down")
        else:
            lab = "Neutral"
        labels.append(lab); detail.append(info)
    df["Trend"], df["Trend detail"] = labels, detail

    ro = {"Top-line C": 0, "Top-pair D": 1, "Top-6 F": 2, "Top-4 D": 3, "Depth F": 4, "Depth D": 5}
    df["_o"] = df["Role"].map(ro).fillna(9)
    out = pd.DataFrame({
        "Player": df["name"], "Team": df["team"], "Pos": df["pos"], "Role": df["Role"], "PP1": df["PP1"],
        "Role based on": df["basis_src"], "Usage TOI/GP": df["basis_toi"].round(1), "Usage PP TOI/GP": df["basis_pp"].round(1),
        "GP": df["gp"].astype(int), "G": df["g"].astype(int), "A": df["a"].astype(int), "P": df["p"].astype(int),
        "SOG": df["s"].astype(int), "TOI/GP": df["toi_pg"].round(1), "PP TOI/GP": df["pp_pg"].round(1),
        "Last 10 GP": df["w_n"].fillna(0).astype(int), "Last 10 G": df["w_g"].fillna(0).astype(int),
        "Last 10 P": df["w_p"].fillna(0).astype(int), "Last 10 SOG": df["w_s"].fillna(0).astype(int),
        "Trend": df["Trend"], "Trend detail": df["Trend detail"],
        "GP last season": df["p_gp"].astype(int), "TOI/GP last season": df["p_toi_pg"].round(1),
        "playerId": df["playerId"], "_o": df["_o"], "_t": df["basis_toi"],
    })
    return out.sort_values(["Team", "_o", "_t"], ascending=[True, True, False]).drop(columns=["_o", "_t"])


# ---------------------------------------------------------------- output
README_NOTES = [
    ("What this is", "Daily data for the NHL Bet365 moneyline project. Attach this file with your screenshots."),
    ("Goalies tab", "Tier comes from blended GSAx per 60 (MoneyPuck). Last season's GSAx fades out over a goalie's first "
                    f"{GOALIE_PRIOR_FULL_UNTIL} starts, and every rate is pulled toward average by {GOALIE_SHRINK_MIN} "
                    "minutes of league-average play so a few hot games can't make someone Elite. Ranked goalies "
                    f"(at least {GOALIE_QUALIFY_MIN} weighted minutes): top 5 Elite, rest of top third Above-average, "
                    "middle third Average, bottom third Replacement-level. Others are marked small sample."),
    ("Teams tab", "5v5 xGF% is MoneyPuck's score- and venue-adjusted expected-goals share; xGF/60 and xGA/60 are the "
                  "same expected goals for and against per 60 minutes of 5v5 play. Context only: these numbers never move "
                  "the market-anchored probability; the informational Option B2 estimate uses the per-60 rates for matchups."),
    ("Schedule tab", "Today and the next two days. Rest days: 0 = second night of a back-to-back. "
                     "'Last starting goalie' helps judge who the market expects in net."),
    ("Skaters tab", "Role comes from ice time (recent games when available): top-line C, top-pair D, top-6 F, "
                    "top-4 D, depth. PP1 = top 5 on the team by power-play time. Trend compares the last 10 games "
                    "with the player's baseline; labels explain whether a streak is backed by more ice time and shots "
                    "or by shooting luck. Trends are context only for the moneyline model."),
    ("Sources", "NHL web API and NHL.com event summaries (api-web.nhle.com, www.nhl.com); MoneyPuck season summaries "
                "(moneypuck.com/data.htm)."),
]


def write_outputs(meta, sheets):
    OUT.mkdir(exist_ok=True)
    for name, df in sheets.items():
        df.to_csv(OUT / f"{name.lower()}.csv", index=False)
    (OUT / "meta.json").write_text(json.dumps(meta, indent=1))
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    path = OUT / "nhl_daily_data.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        info = [("Data through", meta["data_through"]), ("Built (Pacific)", meta["built_pt"]),
                ("Season", meta["season"]), ("Regular-season games played so far", meta["games_played"]),
                ("Next scheduled game date", meta.get("next_game_date") or "")] + [("", "")] + README_NOTES
        pd.DataFrame(info, columns=["Item", "Value"]).to_excel(xw, sheet_name="README", index=False)
        for name, df in sheets.items():
            df.drop(columns=[c for c in df.columns if c == "playerId"]).to_excel(xw, sheet_name=name, index=False)
        head = PatternFill("solid", fgColor="1F3864")
        for ws in xw.book.worksheets:
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = head
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws.freeze_panes = "A2" if ws.title == "README" else "C2"
            if ws.title != "README":
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(ws.columns, 1):
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[get_column_letter(i)].width = min(max(8, width + 2), 60 if ws.title != "README" else 110)
            if ws.title == "README":
                for row in ws.iter_rows(min_row=2):
                    for c in row:
                        c.alignment = Alignment(wrap_text=True, vertical="top")


def main():
    now_pt = dt.datetime.now(PT)
    if os.environ.get("BUILD_DATE"):  # test mode: pretend it's this date (logs only up to the day before)
        now_pt = dt.datetime.combine(dt.date.fromisoformat(os.environ["BUILD_DATE"]), dt.time(7, 0), PT)
    today = now_pt.date()
    start_year, sid, prior_sid = season_ids(today)
    print(f"build {now_pt:%Y-%m-%d %H:%M} PT, season {sid}, prior {prior_sid}")

    table = standings()
    teams = list(table["team"])
    games, per_team = club_schedules(teams, sid)
    ros = rosters(teams)
    sk, gl = update_logs(sid, games, ros, today.isoformat())
    prior = prior_skater_agg(prior_sid)
    ts_cur = table.merge(pp_pct(update_powerplay(sid, games, today.isoformat())), on="team", how="left")
    ts_pri = prior_team_pp(prior_sid)
    mp_cur_t = moneypuck(start_year, "teams", cache_ok=False)
    mp_pri_t = moneypuck(start_year - 1, "teams", cache_ok=True)
    mp_cur_g = moneypuck(start_year, "goalies", cache_ok=False)
    mp_pri_g = moneypuck(start_year - 1, "goalies", cache_ok=True)
    print(f"teams {len(teams)}, sched games {len(games)}, roster rows {len(ros)}, skater-game rows {len(sk)}, "
          f"goalie-game rows {len(gl)}, prior skaters {len(prior)}, MoneyPuck current {'yes' if mp_cur_t is not None else 'not yet'}")

    goalies = goalie_table(mp_cur_g, mp_pri_g, gl, ros)
    team_tab = team_table(teams, ts_cur, ts_pri, mp_cur_t, mp_pri_t, sk, gl)
    gp_by_team = dict(zip(team_tab["Team"], team_tab["GP"]))
    sched = schedule_table(games, per_team, gl, gp_by_team, today)
    skaters = skater_table(sk, prior, ros)

    played = int(sk["gameId"].nunique()) if len(sk) else 0
    through = str(pd.to_datetime(sk["gameDate"]).max().date()) if len(sk) else "No regular-season games yet"
    future = games[games["date"] >= today.isoformat()]["date"] if len(games) else pd.Series(dtype=str)
    meta = {"data_through": through, "built_pt": f"{now_pt:%Y-%m-%d %H:%M}", "season": sid,
            "games_played": played, "next_game_date": future.min() if len(future) else None,
            "moneypuck_current_season": mp_cur_t is not None,
            "status": "incomplete" if ERRORS else "ok", "problems": ERRORS + WARNINGS}
    write_outputs(meta, {"Schedule": sched, "Goalies": goalies, "Teams": team_tab, "Skaters": skaters})
    import subprocess
    subprocess.run([sys.executable, str(pathlib.Path(__file__).with_name("render_page.py")), str(OUT)], check=True)
    print(json.dumps(meta))
    print(f"rows: schedule {len(sched)}, goalies {len(goalies)}, teams {len(team_tab)}, skaters {len(skaters)}")
    for m in ERRORS + WARNINGS:
        print("PROBLEM:", m)
    if ERRORS:   # everything that could be updated has been written; mark the job failed so it gets noticed
        sys.exit(1)


if __name__ == "__main__":
    main()
