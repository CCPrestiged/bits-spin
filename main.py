"""
Real Humans Realm
=================

One file. FastAPI + SQLAlchemy + openpyxl. Nothing else, because it has to be
pasted into a web editor by hand.

Two worlds behind one door
--------------------------
* /            the realm: the two portals, and a third card for the world that is not
               built yet. Everything else hangs off here
* /wheel       the three wheels below
* /quests      the Palace of Quests: seven rooms and the golden XP pass
* /quests/{r}  one room, with its numbers, its quests, filters and the hand-in dialog
* /quests/pass the pass, drawn as one long golden spine of forty medallions

The palace is in testing: every page carries a notice saying so, and the admin has a
button that empties everything the palace made. The admin can also walk the whole site
as an ordinary player (POST /admin/view), which closes every admin route until they
switch back.

Three wheels
------------
* Wheel I  Initiation  300 BITS, wager x1 .. x1,000      (10 spins and Sovereign)
* Wheel II Tempest     3,000 BITS, wager x1 .. x100       (30 spins and Administrator)
* Wheel III Cataclysm  30,000 BITS, wager x1 .. x10       (150 spins and Silver)

Wheel II opens after 50 finished spins on Wheel I, Wheel III after 200 finished
spins on Wheel II, and the far end of Wheel III's bar sits at 1,000. A spin counts
when it was collected; a spin left before the wheel stopped is a forfeit.

Rules this file implements
--------------------------
* spending BITS      = J - P * 1,000,000     (per row of the BITS Bank sheet)
* a spin costs       = the wheel's price * wager
* wager in multiples = two keys per wheel: enough finished spins on that wheel
                       (10 / 30 / 150) and a rank (Sovereign / Administrator /
                       Silver). Until both, the wager is forced to 1 and they pay
                       the price for whatever they win
* BITS prizes scale  = a wager of 30 landing on 1,500 BITS owes 45,000
* items scale too    = a wager of 10 on a fragment is ten fragments, which is
                       three Boosters and one over. A slice may carry a cap that
                       one spin cannot pass: fragments 20, x10 BITS 5, x20 BITS 3,
                       Legacy x3/x5 3. The cap is per spin; a player can hold any
                       number of anything
* free spins         = a flat number, never multiplied and never capped: two on
                       Wheel I, twenty on Wheel II. Each one is worth the wager it
                       was won at and belongs to the wheel that paid it, so the
                       wager rides along inside them. Landing on it again with a
                       free spin hands over a full new batch
* fragments          = 3 of the same fragment make one Booster, automatically.
                       Fragments are kept forever; boosters are owed to the
                       player and cleared by Mark applied.
* the three bars     = finished spins, all of them, on the wheel the bar belongs
                       to. Nothing clears a bar; Mark applied only clears the deltas
                       and the prize obligations. The last bar counts Wheel III
                       spins and says nothing about what is behind it.
* jackpot            = every paid Wheel III spin drops everything it cost into
                       one pot, so a x10 feeds it 300,000. The pot is paid out the
                       moment somebody lands on the jackpot and starts again from
                       zero; the wager does not multiply the payout, only the
                       feeding.
* my stats           = every player has the card the admin opens from a row of the players
                       table: every spin with its result, fragments, what is owed, the biggest
                       win. Both doors call player_stats(), so they cannot disagree, and the
                       player's door takes no uid, so it only ever answers for itself
* quests             = seven rooms, matched from the battle's name, and seven tiers matched
                       from the hierarchical title in the bank. Six quests plus a monument a
                       tier: points in one battle, points in total, days or battles with
                       points, runs of them, and a Fibonacci ladder. Nothing looks at a rating
                       or a win rate, so nothing can be sandbagged. A player enters a battle
                       id, Lichess is asked for the score, and claiming recomputes the lot
* the XP pass        = 200 levels in two laps of a hundred, fed only by quest XP, paid by
                       hand. A whole Booster every fourth level, a checkpoint every twenty-
                       fifth, the whole shelf at the hundredth and the shelf and a spare at the
                       two hundredth. A lap is worth about what that tier has earned in total,
                       the second lap one rung up the shelf (70M and 183M at a Heavenly
                       Guardian). The money is counted when the level is claimed, so a
                       promotion in sight is worth waiting for
* reload before the spin settles = the wager is gone, the sweep keeps it
* admin              = the Lichess account in BS_ADMIN_LICHESS (CC_Prestiged)

Run:  uvicorn main:app --host 0.0.0.0 --port $PORT
"""
from __future__ import annotations

import base64
import csv
import datetime as dt
import hashlib
import hmac
import io
import json
import os
import re
import secrets
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid

import openpyxl
from fastapi import Depends, FastAPI, File, Form, Request, UploadFile
from fastapi.responses import (FileResponse, JSONResponse, PlainTextResponse,
                               RedirectResponse, Response)
from sqlalchemy import (BigInteger, Boolean, Column, DateTime, ForeignKey, Integer, String,
                        Text, and_, create_engine, func, inspect, select, text)
from sqlalchemy.orm import declarative_base, sessionmaker

# --------------------------------------------------------------------------- config
def env(name, default=None):
    v = os.environ.get(name)
    return v if v not in (None, "") else default


SECRET_KEY = env("BS_SECRET_KEY", "")


def normalize_db_url(url: str) -> str:
    """Hosting dashboards hand out postgres:// or postgresql://; SQLAlchemy wants a driver."""
    for prefix in ("postgres://", "postgresql://"):
        if url.startswith(prefix):
            return "postgresql+psycopg2://" + url[len(prefix):]
    return url


DB_URL = normalize_db_url(env("BS_DB_URL", "sqlite:///./bits_spin.db"))
BASE_URL = env("BS_BASE_URL", "http://127.0.0.1:8000")

ADMIN_RAW = env("BS_ADMIN_LICHESS", "CC_Prestiged")


def name_key(value) -> str:
    """One canonical form for a Lichess name: no case, no spaces, no leading @.
    Everything that compares names against BS_ADMIN_LICHESS goes through this, so
    "CC_Prestiged", "cc_prestiged" and "  @CC_Prestiged " are the same account."""
    return str(value or "").strip().lstrip("@").lower()


ADMIN_LICHESS = name_key(ADMIN_RAW)
ADMIN_KEY = env("BS_ADMIN_KEY", "")          # optional break-glass, off unless set

# Password logins are off unless you ask for them: anyone could register the name of a
# player who already has BITS. Lichess OAuth is the way in. BS_ALLOW_LOCAL=1 turns the
# password form back on, which is useful for testing on your own machine.
ALLOW_LOCAL = env("BS_ALLOW_LOCAL", "0") == "1"
BITS_HELP = env("BS_BITS_HELP",
                "https://sites.google.com/view/real-humans-codex/knowledge/bits-info-simple")
# Lichess has retired app registration (/account/oauth/app is gone) and expects public
# clients only. Their own error message for a missing client_id is "client_id required
# (choose any)", so this string is simply an identifier, not a registered application,
# and there is no secret anywhere. PKCE does the work instead.
#
#   browser  -> https://lichess.org/oauth        the consent page, with the S256 challenge
#   server   -> https://lichess.org/api/token    code -> token, once. Never /oauth.
LICHESS_AUTHORIZE = "https://lichess.org/oauth"
LICHESS_TOKEN = "https://lichess.org/api/token"
LICHESS_CLIENT_ID = env("BS_LICHESS_CLIENT_ID", "real-humans-spins")
LICHESS_REDIRECT = env("BS_LICHESS_REDIRECT", BASE_URL.rstrip("/") + "/auth/callback")

BANK_FILE = env("BS_BANK_FILE", "")
BANK_URL = env("BS_BANK_URL", "")
BANK_SHEET = env("BS_BANK_SHEET", "BITS Bank")
COL_PLAYER, COL_TOTAL, COL_SAC, COL_RANK, COL_PRESTIGE = "B", "J", "P", "K", "O"
COL_TITLE = "L"                               # column L: the hierarchical title
SAC_UNIT = 1_000_000                          # P is "BITS sacrificed, in millions"

SPIN_COST = 300                               # Wheel I, kept as a name for the price
SPIN_TTL = int(env("BS_SPIN_TTL_SECONDS", "30"))
# The wheel must actually turn before the result is revealed. Anything closed before this
# many seconds is a forfeit, which is the whole point of the timer.
REVEAL_AFTER = float(env("BS_REVEAL_SECONDS", "3.6"))
ACTIVE_SECONDS = int(env("BS_ACTIVE_SECONDS", "150"))   # a page that pinged this recently is "open"
PING_EVERY = int(env("BS_PING_SECONDS", "45"))          # how often the page says it is still there
# How many free spins a "More Spins" slice hands over. It is a flat number: the wager is not
# multiplied into it, because every free spin is granted at the wager the slice was won on, so
# the wager is already inside what those spins are worth. There is no cap either; a slice pays
# this many, every time, whatever rolled it.
FREE_SPIN_AWARD = 2                    # Wheel I's "2 More Spins"
FREE_SPIN_AWARD_II = 20                # Wheel II's "20 More Spins"
MAX_WAGER = int(env("BS_MAX_WAGER", "1000000"))         # hard ceiling on any wager
# A wager needs two things: enough finished spins on the wheel itself, and a rank. The ranks
# climb the Legacy ladder top to bottom, so Silver on Wheel III sits above Administrator on
# Wheel II. Until both are true the wager is one.
WAGER_MIN_RANK = {1: env("BS_WAGER_MIN_RANK", "Sovereign"),
                  2: env("BS_WAGER_MIN_RANK_II", "Administrator"),
                  3: env("BS_WAGER_MIN_RANK_III", "Silver")}
WAGER_AFTER = {1: 10, 2: 30, 3: 150}         # finished spins before a multiple opens

# The first mark on each bar is the wager opening; the end of the bar is the next wheel.
UNLOCK_SPINS = {2: 50, 3: 200}
UNLOCK_FROM = {2: 1, 3: 2}
# The far end of Wheel III's bar, counted in Wheel III spins. Whatever is behind it is not
# written down anywhere.
SECRET_TARGET = 1_000

# --------------------------------------------------------------------------- the wheels
# Every slice carries its chance in basis points, so 1/100 of a percent is the smallest
# step the code can express and the weights add up to exactly 10000 every time.

def _s(label, lines, emoji, code, kind, weight, color, ink="#2b2b2b", amount=0,
       key="", scales=False, note="", cap=0, img=""):
    """One slice. `cap` is the most a single spin can hand over after the wager has been
    multiplied in (0 means the wager is the only limit); `img` replaces the emoji with a
    picture of its own."""
    return {"label": label, "lines": lines, "emoji": emoji, "code": code, "kind": kind,
            "weight": weight, "color": color, "ink": ink, "amount": amount, "key": key,
            "scales": scales, "note": note, "cap": int(cap), "img": img}


# --- Wheel I: the original wheel, 16 equal slices. Green and growing.
WHEEL_1 = [
    _s("50 BITS", ["50", "BITS"], "\U0001F7E2", "1f7e2", "bits", 625, "#bfe8c8", amount=50,
       scales=True),
    _s("75 BITS", ["75", "BITS"], "\U0001F331", "1f331", "bits", 625, "#a6e0b2", amount=75,
       scales=True),
    _s("100 BITS", ["100", "BITS"], "\U0001F4A7", "1f4a7", "bits", 625, "#bfe8c8", amount=100,
       scales=True),
    _s("150 BITS", ["150", "BITS"], "\U0001F539", "1f539", "bits", 625, "#a6e0b2", amount=150,
       scales=True),
    _s("200 BITS", ["200", "BITS"], "\u26A1", "26a1", "bits", 625, "#bfe8c8", amount=200,
       scales=True),
    _s("250 BITS", ["250", "BITS"], "\U0001F49C", "1f49c", "bits", 625, "#a6e0b2", amount=250,
       scales=True),
    _s("300 BITS", ["300", "BITS"], "\U0001F3AF", "1f3af", "bits", 625, "#bfe8c8", amount=300,
       scales=True),
    _s("350 BITS", ["350", "BITS"], "\U0001F36D", "1f36d", "bits", 625, "#a6e0b2", amount=350,
       scales=True),
    _s("400 BITS", ["400", "BITS"], "\U0001F4BC", "1f4bc", "bits", 625, "#bfe8c8", amount=400,
       scales=True),
    _s("450 BITS", ["450", "BITS"], "\U0001F4B0", "1f4b0", "bits", 625, "#a6e0b2", amount=450,
       scales=True),
    _s("500 BITS", ["500", "BITS"], "\U0001F3C6", "1f3c6", "bits", 625, "#bfe8c8", amount=500,
       scales=True),
    _s("1000 BITS", ["1000", "BITS"], "\U0001F451", "1f451", "bits", 625, "#f2e3a0", amount=1000,
       scales=True),
    _s("Static Logo", ["Static", "Logo"], "\U0001F5BC\uFE0F", "1f5bc", "item", 625, "#cdbce8",
       amount=1, key="static_logo", scales=True),
    _s("Moving Logo", ["Moving", "Logo"], "\U0001F39E\uFE0F", "1f39e", "item", 625, "#f3cf9b",
       amount=1, key="moving_logo", scales=True),
    _s("Custom Prefix", ["Custom", "Prefix"], "\U0001F9EC", "1f9ec", "item", 625, "#b8d8f2",
       amount=1, key="custom_prefix", scales=True),
    _s("2 More Spins", ["2 more", "spins"], "\U0001F504", "1f504", "free", 625, "#a8dfe8",
       amount=FREE_SPIN_AWARD),
]

# --- Wheel II: grey and purple, the wind between the hills. 13 slices.
WHEEL_2 = [
    _s("Bust - 100 BITS", ["BUST", "100 BITS"], "\U0001F480", "1f480", "bits", 4500, "#5f6376",
       ink="#ffe9d6", amount=100, scales=True),
    _s("600 BITS", ["600", "BITS"], "\U0001FA99", "1fa99", "bits", 1500, "#9298ad", amount=600,
       scales=True),
    _s("1,500 BITS", ["1,500", "BITS"], "\U0001F4B0", "1f4b0", "bits", 1500, "#a9a3c9",
       amount=1500, scales=True),
    _s("3,000 BITS", ["3,000", "BITS"], "\U0001F4B5", "1f4b5", "bits", 1000, "#bcb4e0",
       amount=3000, scales=True),
    _s("6,000 BITS", ["6,000", "BITS"], "\U0001F48E", "1f48e", "bits", 600, "#8b83b8",
       ink="#ffe9d6", amount=6000, scales=True),
    _s("15,000 BITS", ["15,000", "BITS"], "\U0001F4A0", "1f4a0", "bits", 400, "#cfc7f0",
       amount=15000, scales=True),
    _s("60,000 BITS", ["60,000", "BITS"], "\U0001F3C6", "1f3c6", "bits", 45, "#6f659a",
       ink="#ffe9d6", amount=60000, scales=True),
    _s("150,000 BITS", ["150,000", "BITS"], "\U0001F451", "1f451", "bits", 5, "#e2dcf7",
       amount=150000, scales=True),
    _s("20 More Spins", ["20 more", "spins"], "\U0001F504", "1f504", "free", 50, "#b6c1d6",
       amount=FREE_SPIN_AWARD_II),
    _s("Fragment of x2 BITS Booster", ["Fragment", "of x2 BITS"], "\u26A1", "26a1", "item", 220, "#9589c2",
       amount=1, key="frag_x2", cap=20),
    _s("Fragment of x3 BITS Booster", ["Fragment", "of x3 BITS"], "\U0001F525", "1f525", "item", 100, "#a79ad6",
       amount=1, key="frag_x3", cap=20),
    _s("Fragment of x5 BITS Booster", ["Fragment", "of x5 BITS"], "\U0001F680", "1f680", "item", 60, "#b9aee6",
       amount=1, key="frag_x5", cap=20),
    _s("Fragment of x10 BITS Booster", ["Fragment", "of x10 BITS"], "\U0001F31F", "1f31f", "item", 20, "#cdc4f2",
       amount=1, key="frag_x10", cap=20),
]

# --- Wheel III: fire, and no wagering. 18 slices.
WHEEL_3 = [
    _s("Bust - 0 BITS", ["BUST", "0 BITS"], "\U0001F480", "1f480", "bits", 6000, "#33100f",
       ink="#f0cfc4", amount=0),
    _s("1,500 BITS", ["1,500", "BITS"], "\U0001F4B0", "1f4b0", "bits", 1000, "#7d2a17",
       ink="#ffe9d6", amount=1500),
    _s("6,000 BITS", ["6,000", "BITS"], "\U0001F48E", "1f48e", "bits", 800, "#9c3719",
       ink="#ffe9d6", amount=6000),
    _s("15,000 BITS", ["15,000", "BITS"], "\U0001F4A0", "1f4a0", "bits", 700, "#bd4a1d",
       ink="#fff0dc", amount=15000),
    _s("30,000 BITS", ["30,000", "BITS"], "\U0001F3C6", "1f3c6", "bits", 500, "#d96820",
       ink="#2a1200", amount=30000),
    _s("90,000 BITS", ["90,000", "BITS"], "\U0001F451", "1f451", "bits", 400, "#ec8f2c",
       ink="#2a1200", amount=90000),
    _s("300,000 BITS", ["300,000", "BITS"], "\U0001F409", "1f409", "bits", 200, "#f2b03c",
       ink="#2a1200", amount=300000),
    _s("3,000,000 BITS", ["3,000,000", "BITS"], "\U0001F30C", "1f30c", "bits", 20, "#ffe6a6",
       ink="#2a1200", amount=3000000),
    _s("Progressive Legacy Jackpot", ["JACKPOT", "the whole pot"], "\U0001F3B0", "1f3b0",
       "jackpot", 5, "#5d1130", ink="#ffd98a", amount=0, img="/jackpot.png"),
    _s("1 Legacy Token", ["1", "Token"], "\U0001FA99", "1fa99", "item", 110, "#8a4a1b",
       ink="#ffe9d6", amount=1, key="legacy_token"),
    _s("3 Legacy Tokens", ["3", "Tokens"], "\U0001F45B", "1f45b", "item", 50, "#a25c21",
       ink="#fff0dc", amount=3, key="legacy_token"),
    _s("5 Legacy Tokens", ["5", "Tokens"], "\U0001FA8E", "1fa8e", "item", 15, "#b97026",
       ink="#2a1200", amount=5, key="legacy_token"),
    _s("x3 BITS Booster", ["x3", "BITS"], "\u26A1", "26a1", "item", 60, "#6b1b2c",
       ink="#ffe1d2", amount=1, key="bits_x3"),
    _s("x5 BITS Booster", ["x5", "BITS"], "\U0001F525", "1f525", "item", 30, "#822338",
       ink="#ffe1d2", amount=1, key="bits_x5"),
    _s("x10 BITS Booster", ["x10", "BITS"], "\U0001F680", "1f680", "item", 20, "#9a2a44",
       ink="#ffe1d2", amount=1, key="bits_x10", cap=5),
    _s("x20 BITS Booster", ["x20", "BITS"], "\u2604\uFE0F", "2604", "item", 10, "#b23250",
       ink="#ffe9d6", amount=1, key="bits_x20", cap=3),
    _s("x3 Legacy Booster", ["x3", "LEGACY"], "\U0001F6E1\uFE0F", "1f6e1", "item", 60, "#3a2a4e",
       ink="#e3d8f4", amount=1, key="legacy_x3", cap=3),
    _s("x5 Legacy Booster", ["x5", "LEGACY"], "\U0001F52E", "1f52e", "item", 20, "#4b3764",
       ink="#eee6fa", amount=1, key="legacy_x5", cap=3),
]

WHEELS = {
    1: {"id": 1, "numeral": "I", "name": "Initiation", "cost": SPIN_COST,
        "max_wager": min(1000, MAX_WAGER),
        "wager": True, "slices": WHEEL_1,
        "tag": "Green, calm, and cheap. Every spin is 300 BITS times your wager.",
        "mood": "It grows. Nothing here is in a hurry."},
    2: {"id": 2, "numeral": "II", "name": "Tempest", "cost": 3000,
        "max_wager": min(100, MAX_WAGER),
        "wager": True, "slices": WHEEL_2,
        "tag": "Wind and grey rain. 3,000 BITS a spin, wagers up to x100.",
        "mood": "The wind takes as much as it gives, and it takes more often."},
    3: {"id": 3, "numeral": "III", "name": "Cataclysm", "cost": 30_000,
        "max_wager": min(10, MAX_WAGER),
        "wager": True, "slices": WHEEL_3,
        "tag": "Ash and ember. 30,000 BITS a spin, wagers up to x10.",
        "mood": "Nothing about this wheel is steady."},
}

# A wager multiplies what a wheel hands over, not only the money: a x10 on a fragment is
# ten fragments, which is three Boosters and a fragment towards the next one. Fragments are
# rare enough that a big wager should feel like it bought something.
#
# Free spins are the one exception, and it is not an oversight: the count is flat, but every
# free spin keeps the wager it was won at, so the wager is already inside their value.
# Multiplying the count as well would apply it twice. A x10 landing on Wheel I's slice leaves
# with two spins at x10, not twenty at x10.
for _wheel in (WHEEL_1, WHEEL_2, WHEEL_3):
    for _slice in _wheel:
        if _slice["kind"] == "item":
            _slice["scales"] = True

WHEEL = WHEEL_1                    # the old name for Wheel I, still used in a few places

# Every item a slice can hand over. The keys are also the CSV column names.
ITEMS = {
    "static_logo": {"name": "Static Logo", "column": "static_logos",
                    "emoji": "\U0001F5BC\uFE0F", "code": "1f5bc"},
    "moving_logo": {"name": "Moving Logo", "column": "moving_logos",
                    "emoji": "\U0001F39E\uFE0F", "code": "1f39e"},
    "custom_prefix": {"name": "Custom Prefix", "column": "custom_prefixes",
                      "emoji": "\U0001F9EC", "code": "1f9ec"},
    "bits_x2": {"name": "x2 BITS Booster", "column": "bits_x2_booster", "emoji": "\u26A1",
                "code": "26a1"},
    "bits_x3": {"name": "x3 BITS Booster", "column": "bits_x3_booster", "emoji": "\U0001F525",
                "code": "1f525"},
    "bits_x5": {"name": "x5 BITS Booster", "column": "bits_x5_booster", "emoji": "\U0001F680",
                "code": "1f680"},
    "bits_x10": {"name": "x10 BITS Booster", "column": "bits_x10_booster",
                 "emoji": "\U0001F31F", "code": "1f31f"},
    "bits_x20": {"name": "x20 BITS Booster", "column": "bits_x20_booster",
                 "emoji": "\u2604\uFE0F", "code": "2604"},
    "legacy_x2": {"name": "x2 Legacy Booster", "column": "legacy_x2_booster",
                  "emoji": "\U0001F531", "code": "1f531"},
    "legacy_x3": {"name": "x3 Legacy Booster", "column": "legacy_x3_booster",
                  "emoji": "\U0001F6E1\uFE0F", "code": "1f6e1"},
    "legacy_x5": {"name": "x5 Legacy Booster", "column": "legacy_x5_booster",
                  "emoji": "\U0001F52E", "code": "1f52e"},
    "legacy_x10": {"name": "x10 Legacy Booster", "column": "legacy_x10_booster",
                   "emoji": "\U0001F451", "code": "1f451"},
    "legacy_token": {"name": "Legacy Token", "column": "legacy_tokens", "emoji": "\U0001FA99",
                     "code": "1fa99"},
}
# Columns H .. R of the export, in order.
PRIZE_KEYS = ["static_logo", "moving_logo", "custom_prefix",
              "bits_x2", "bits_x3", "bits_x5", "bits_x10", "bits_x20",
              "legacy_x2", "legacy_x3", "legacy_x5", "legacy_x10", "legacy_token"]
# H, I, J stay the three things the sheet has always had; K to R are the boosters.
SHEET_PRIZE_COLUMNS = ["static_logo", "moving_logo", "custom_prefix"]

# A fragment turns into the booster of the same name, three at a time.
FRAGMENTS = {
    "frag_x2": "bits_x2",
    "frag_x3": "bits_x3",
    "frag_x5": "bits_x5",
    "frag_x10": "bits_x10",
    "frag_x20": "bits_x20",
}
FRAGMENT_ORDER = ["frag_x2", "frag_x3", "frag_x5", "frag_x10", "frag_x20"]
FRAGMENTS_PER_BOOSTER = 3

# Logo prizes can be sold back for BITS on Wheel I. The awards come off the obligations list
# first, so the admin is never told to hand over a logo that has already been paid for.
EXCHANGE = {"static_logo": 50, "moving_logo": 100, "custom_prefix": 150}
EXCHANGE_ORDER = ["static_logo", "moving_logo", "custom_prefix"]

# --------------------------------------------------------------------------- the ladders
# Taken from the Legacy Bank sheet of the BITS Bank workbook, top to bottom.
LEGACY_LADDER = ["Organiser", "Herald", "Sentinel", "Enforcer", "Sovereign", "Configurator",
                 "Administrator", "Bronze", "Silver", "Gold", "Platinum", "Osmium",
                 "Titanium", "Obsidian", "Diamond", "Founder"]
TITLE_LADDER = ["Aspirant", "Outer Member", "Inner Member", "Core Member", "Steward",
                "Manager", "Leader", "Elder", "Patriarch", "Ancestor",
                "Immortal Disciple", "Heavenly Guardian", "Celestial Strategist",
                "Eternal Sage", "Void Wanderer", "Star Forger", "Apex Deity",
                "Primordial Origin", "Netherfounder"]


def norm(text) -> str:
    return "".join(ch for ch in str(text or "").lower() if "a" <= ch <= "z")


def _ladder_index(name, ladder) -> int:
    """The sheet is hand typed: match exactly, else the longest ladder name inside."""
    key = norm(name)
    if not key:
        return -1
    exact = {norm(step): i for i, step in enumerate(ladder)}
    if key in exact:
        return exact[key]
    hits = [(len(norm(s)), i) for i, s in enumerate(ladder) if norm(s) and norm(s) in key]
    return max(hits)[1] if hits else -1


def rank_index(name) -> int:
    return _ladder_index(name, LEGACY_LADDER)


def title_index(name) -> int:
    return _ladder_index(name, TITLE_LADDER)


def rank_of(name) -> str:
    i = rank_index(name)
    return LEGACY_LADDER[i] if i >= 0 else ""


def rank_ordinal(rank_name, title_name="") -> int:
    """Where this player sits on the two ladders, as one sortable number.

    Rank first, then the hierarchical title, so two Bronzes are ordered by title
    rather than by the alphabet. Somebody the sheet does not recognise sorts at the
    very bottom, which is where a blank rank belongs.
    """
    r, t = rank_index(rank_name), title_index(title_name)
    return (r + 1) * 100 + (t + 1)


def wager_from(wheel=1) -> str:
    """The rung a wheel asks for before it will take a multiple."""
    return WAGER_MIN_RANK.get(int(wheel), WAGER_MIN_RANK[1])


def can_wager_multiple(rank_name, wheel=1) -> bool:
    """The rank half of the gate only; `wager_open` is the one the site asks."""
    return rank_index(rank_name) >= rank_index(wager_from(wheel))


def wager_open(db, user, wheel, counts=None) -> bool:
    """Both halves of the gate: enough finished spins on this wheel, and the rank for it."""
    wheel = int(wheel)
    counts = counts if counts is not None else wheel_counts(db, user.id)
    if int(counts.get(wheel, 0)) < int(WAGER_AFTER.get(wheel, 0)):
        return False
    return can_wager_multiple(user.bank_rank, wheel)


def utcnow():
    return dt.datetime.now(dt.timezone.utc)

# --------------------------------------------------------------------------- database
Base = declarative_base()


class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True)
    lichess_id = Column(String(64), unique=True, index=True)
    display = Column(String(64))
    password_hash = Column(String(255))
    approved = Column(Boolean, default=False)   # vestigial: nobody is gated on this now
    is_admin = Column(Boolean, default=False)
    created_at = Column(DateTime(timezone=True), default=utcnow)
    bank_bits = Column(BigInteger, default=0)        # J - P*1e6 at the last sync
    bank_rank = Column(String(64), default="")
    bank_total = Column(BigInteger, default=0)
    prestige = Column(Integer, default=0)
    bank_synced_at = Column(DateTime(timezone=True))
    applied_through = Column(Integer, default=0)
    last_seen = Column(DateTime(timezone=True))     # last time this player had the page open
    test_unlocked = Column(Boolean, default=False)  # admin switch: every wheel open at once


class Ledger(Base):
    __tablename__ = "ledger"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    spin_id = Column(String(36), index=True)
    delta = Column(BigInteger)
    reason = Column(String(24))
    created_at = Column(DateTime(timezone=True), default=utcnow)


class Spin(Base):
    __tablename__ = "spins"
    id = Column(String(36), primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    wheel = Column(Integer, default=1)               # 1, 2 or 3
    wager = Column(Integer)
    capped = Column(Boolean, default=False)          # wager forced down to 1
    cost = Column(BigInteger)
    status = Column(String(12), default="pending")   # pending | revealed | settled | forfeited
    commit = Column(String(64))
    seed = Column(String(64))
    index_landed = Column(Integer)
    label = Column(String(48))
    kind = Column(String(8))                         # bits | item | free | jackpot
    payout = Column(BigInteger, default=0)           # BITS paid
    prize_qty = Column(BigInteger, default=0)        # how many logos / spins, etc.
    note = Column(String(48), default="")            # "2/3" on a fragment, "+1 booster" etc.
    created_at = Column(DateTime(timezone=True), default=utcnow)
    expires_at = Column(DateTime(timezone=True))
    settled_at = Column(DateTime(timezone=True))


class FreeSpin(Base):
    """Free spins are a credit, not a prize to hand out: `remaining` spins at `wager`,
    queued in the order they were won, and they stay put until they are used.

    They belong to the wheel that paid them out, so a Wheel II free spin can only be
    spent on Wheel II at the wager it was won at."""
    __tablename__ = "free_spins"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    wheel = Column(Integer, default=1)
    wager = Column(Integer)
    remaining = Column(Integer, default=0)
    created_at = Column(DateTime(timezone=True), default=utcnow)


class Fragment(Base):
    """Fragment counts never reset. Three of a kind quietly become a Booster."""
    __tablename__ = "fragments"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    key = Column(String(24))
    count = Column(Integer, default=0)
    source = Column(String(12), default="")     # "quest" marks what the reset may take back
    created_at = Column(DateTime(timezone=True), default=utcnow)


class Award(Base):
    """Every item a player has won and has not been handed yet. This is the only
    source of the prize obligations list, so one table answers for all three wheels."""
    __tablename__ = "awards"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    spin_id = Column(String(36), index=True)
    key = Column(String(24))
    qty = Column(BigInteger, default=0)
    note = Column(String(48), default="")
    created_at = Column(DateTime(timezone=True), default=utcnow)


class Meta(Base):
    __tablename__ = "meta"
    k = Column(String(48), primary_key=True)
    v = Column(Text)


engine = create_engine(DB_URL, future=True,
                       **({"connect_args": {"check_same_thread": False}}
                          if DB_URL.startswith("sqlite") else {}))
SessionLocal = sessionmaker(bind=engine, expire_on_commit=False, future=True)
Base.metadata.create_all(engine)


def touch(db, user, force=False):
    """Remember that this player has the page open.

    Written at most once every 20 seconds per player, so a busy page does not turn into a
    busy database.
    """
    if not user:
        return
    now = utcnow()
    last = _aware(user.last_seen) if user.last_seen else None
    if not force and last and (now - last).total_seconds() < 20:
        return
    user.last_seen = now
    db.commit()


def is_active(user, now=None):
    if not user or not user.last_seen:
        return False
    now = now or utcnow()
    return (now - _aware(user.last_seen)).total_seconds() <= ACTIVE_SECONDS


def seen_iso(user):
    return _aware(user.last_seen).isoformat() if user and user.last_seen else ""


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


def delta_for(db, user_id, after_id=0) -> int:
    q = select(func.coalesce(func.sum(Ledger.delta), 0)).where(
        Ledger.user_id == user_id, Ledger.id > after_id)
    return int(db.execute(q).scalar() or 0)


def available_bits(db, user) -> int:
    return int(user.bank_bits or 0) + delta_for(db, user.id, user.applied_through or 0)


def meta_get(db, key, default=""):
    row = db.get(Meta, key)
    return row.v if row else default


def meta_set(db, key, value):
    db.merge(Meta(k=key, v=value))


# --------------------------------------------------------------------------- free spins
def free_grants(db, user_id, wheel=None):
    """Oldest grant first. `wheel` limits it to the wheel that is about to be spun."""
    q = select(FreeSpin).where(FreeSpin.user_id == user_id, FreeSpin.remaining > 0)
    if wheel is not None:
        q = q.where(FreeSpin.wheel == int(wheel))
    return db.execute(q.order_by(FreeSpin.created_at, FreeSpin.id)).scalars().all()


def free_state(db, user, wheel=None):
    grants = free_grants(db, user.id, wheel)
    if not grants:
        return None
    head = grants[0]
    return {"count": head.remaining, "wager": head.wager, "wheel": int(head.wheel or 1),
            "total": sum(g.remaining for g in grants),
            "queue": [{"wager": g.wager, "count": g.remaining} for g in grants]}


def free_state_all(db, user):
    """One entry per wheel, so a page can show the pile that belongs to the wheel it is on
    without a round trip every time somebody switches tabs."""
    out = {}
    for w in (1, 2, 3):
        state = free_state(db, user, w)
        if state:
            out[str(w)] = state
    return out


def grant_free_spins(db, user_id, wheel, wager, count=None):
    # A grant with no count is a slice's own award, which depends on the wheel: two on Wheel I,
    # twenty on Wheel II. Nothing here multiplies it or caps it.
    if count is None:
        count = FREE_SPIN_AWARD if int(wheel or 1) == 1 else FREE_SPIN_AWARD_II
    row = db.execute(select(FreeSpin)
                     .where(FreeSpin.user_id == user_id, FreeSpin.wheel == int(wheel),
                            FreeSpin.wager == wager)
                     .order_by(FreeSpin.created_at)).scalars().first()
    if row:
        row.remaining += count
    else:
        db.add(FreeSpin(user_id=user_id, wheel=int(wheel), wager=wager, remaining=count))


# ------------------------------------------------------------------ selling logos back
def assets_of(db, user_id) -> dict:
    """What the site is still holding for a player: the logo awards not yet handed over.

    Once the admin has applied a batch the site no longer tracks the logos themselves, so the
    exchange only ever works on the list it can see. That is the same list the admin reads on
    the prize obligations table, which is why the two can never disagree.
    """
    owed = award_totals(db, user_id=user_id, since=prizes_since(db)).get(user_id, {})
    return {k: int(owed.get(k, 0)) for k in EXCHANGE}


def exchange_list(db, user) -> list:
    held = assets_of(db, user.id)
    return [{"key": k, "name": ITEMS[k]["name"], "emoji": ITEMS[k]["emoji"],
             "rate": EXCHANGE[k], "held": held.get(k, 0)} for k in EXCHANGE_ORDER]


def convert_assets(db, user, key, qty):
    """Sell logos back for BITS, at the posted rate, in one go.

    The BITS go on the ledger, which is where every delta comes from, so the exchange shows
    up in the admin's Deltas file exactly like a payout does. There is no way back: the logos
    are gone from the obligations list and the BITS are the player's.
    """
    key = str(key or "")
    if key not in EXCHANGE:
        raise Refused("That is not something that can be exchanged.")
    try:
        qty = int(qty)
    except (TypeError, ValueError):
        raise Refused("Type a whole number of them.")
    held = assets_of(db, user.id).get(key, 0)
    if qty < 1:
        raise Refused("Exchange at least one.")
    if qty > held:
        raise Refused("You have %s of those." % f"{held:,}")
    since = prizes_since(db)
    rows = db.execute(select(Award).where(Award.user_id == user.id, Award.key == key,
                                          Award.qty > 0)
                      .order_by(Award.created_at, Award.id)).scalars().all()
    left = qty
    for row in rows:
        if left <= 0:
            break
        if since is not None and row.created_at and _aware(row.created_at) <= since:
            continue                       # that one has already been handed over
        take = min(left, int(row.qty))
        row.qty = int(row.qty) - take
        left -= take
    if left:
        raise Refused("Those logos are no longer on your list.")
    bits = qty * EXCHANGE[key]
    db.add(Ledger(user_id=user.id, delta=bits, reason="exchange"))
    db.commit()
    return bits


# --------------------------------------------------------------------------- the jackpot
def jackpot_value(db) -> int:
    try:
        return int(meta_get(db, "jackpot", "0") or 0)
    except ValueError:
        return 0


def jackpot_add(db, amount):
    if amount:
        meta_set(db, "jackpot", str(jackpot_value(db) + int(amount)))


def jackpot_take(db) -> int:
    value = jackpot_value(db)
    meta_set(db, "jackpot", "0")
    return value


# --------------------------------------------------------------------------- fragments
def world_items(db, user_id, quests=False) -> list:
    """The Boosters and tokens one world has handed over.

    A prize the palace paid has no spin behind it; a prize a wheel paid has one. That is the
    whole of the split, and it is exact: every hand-over goes through `give_award`.
    """
    q = (select(Award.key, func.coalesce(func.sum(Award.qty), 0))
         .where(Award.user_id == user_id))
    q = q.where(Award.spin_id.is_(None) if quests else Award.spin_id.isnot(None))
    held = {k: int(v or 0) for k, v in db.execute(q.group_by(Award.key)).all()}
    return [{"key": k, "name": item_name(k), "emoji": item_emoji(k), "qty": v}
            for k, v in sorted(held.items(),
                               key=lambda kv: PRIZE_KEYS.index(kv[0])
                               if kv[0] in PRIZE_KEYS else 99)
            if v]


def world_fragments(db, user_id, quests=False) -> list:
    """Loose fragments, by the world that opened that kind.

    A fragment row remembers where the first one of its kind came from (`Fragment.source`), so
    three parts of the same Booster can never be counted in both worlds at once.
    """
    rows = db.execute(select(Fragment).where(Fragment.user_id == user_id)).scalars().all()
    out = []
    for row in rows:
        many = int(row.count or 0)
        if not many or ((row.source or "") == "quest") != bool(quests):
            continue
        out.append({"key": row.key, "name": item_name(row.key), "emoji": item_emoji(row.key),
                    "qty": many, "parts": many % FRAGMENTS_PER_BOOSTER,
                    "boosters": many // FRAGMENTS_PER_BOOSTER})
    return out


def fragments_of(db, user_id) -> dict:
    rows = db.execute(select(Fragment).where(Fragment.user_id == user_id)).scalars().all()
    return {r.key: int(r.count or 0) for r in rows if (r.count or 0) > 0}


def give_fragment(db, user_id, key, count=1, spin_id=None, source=""):
    """Add fragments and hand over a Booster for every three of them.

    Returns (boosters_made, fragments_left_over).
    """
    row = db.execute(select(Fragment).where(Fragment.user_id == user_id,
                                            Fragment.key == key)).scalars().first()
    if not row:
        row = Fragment(user_id=user_id, key=key, count=0, source=source)
        db.add(row)
        db.flush()
    row.count = int(row.count or 0) + int(count)
    made = 0
    while row.count >= FRAGMENTS_PER_BOOSTER:
        row.count -= FRAGMENTS_PER_BOOSTER
        made += 1
    if made:
        give_award(db, user_id, FRAGMENTS[key], made, spin_id=spin_id, note="3 fragments")
    return made, row.count


def give_award(db, user_id, key, qty, spin_id=None, note=""):
    if not qty:
        return None
    award = Award(user_id=user_id, spin_id=spin_id, key=key, qty=int(qty), note=note)
    db.add(award)
    return award


# --------------------------------------------------------------------------- the wheels
def slices(wheel) -> list:
    return WHEELS[int(wheel)]["slices"]


def wheel_cost(wheel) -> int:
    return int(WHEELS[int(wheel)]["cost"])


def wheel_max_wager(wheel) -> int:
    return max(1, int(WHEELS[int(wheel)]["max_wager"]))


def bp_total(wheel) -> int:
    return sum(int(s["weight"]) for s in slices(wheel))


def commit_of(seed: str) -> str:
    return hashlib.sha256(seed.encode("ascii")).hexdigest()


def pick_index(wheel, seed: str) -> int:
    """Where this seed stops.

    The weights are basis points, so the total is always 10000 and a seed is sliced
    against that. A 256-bit seed mapped onto ten thousand outcomes leaves no meaningful
    bias; the outcome depends only on the seed, so anybody can check it afterwards.
    """
    total = bp_total(wheel)
    n = int(seed, 16) % total
    run = 0
    for i, slice_ in enumerate(slices(wheel)):
        run += int(slice_["weight"])
        if n < run:
            return i
    return len(slices(wheel)) - 1


def average_return(wheel) -> dict:
    """What a spin hands back in BITS on average, over a great many spins.

    Items and free spins are left out, because they are not BITS.
    """
    total = sum(int(s["weight"]) for s in slices(wheel)) or 1
    bits = 0.0
    for s in slices(wheel):
        if s["kind"] == "bits":
            bits += int(s["amount"]) * int(s["weight"])
    per = bits / total
    return {"per_spin": per, "cost": wheel_cost(wheel),
            "pct": (per / wheel_cost(wheel) * 100.0) if wheel_cost(wheel) else 0.0}


# --------------------------------------------------------------------------- unlock
def wheel_counts(db, user_id) -> dict:
    """Finished spins per wheel. A forfeit does not count, and neither does a spin that
    is still turning."""
    rows = db.execute(select(Spin.wheel, func.count(Spin.id))
                      .where(Spin.user_id == user_id, Spin.status == "settled")
                      .group_by(Spin.wheel)).all()
    out = {1: 0, 2: 0, 3: 0}
    for wheel, count in rows:
        out[int(wheel or 1)] = out.get(int(wheel or 1), 0) + int(count or 0)
    return out


def unlocked_wheels(db, user, counts=None) -> set:
    counts = counts if counts is not None else wheel_counts(db, user.id)
    have = {1}
    if counts.get(1, 0) >= UNLOCK_SPINS[2]:
        have.add(2)
    if counts.get(2, 0) >= UNLOCK_SPINS[3]:
        have.add(3)
    if user is not None and user.test_unlocked:
        return {1, 2, 3}
    return have


def progress_for(db, user, wheel, counts=None, have=None):
    """The glowing bar under the wheel: what it counts, how far along it is, and its marks.

    It counts every finished spin of its own wheel, all of them, forever. Two things never
    clear it: leaving a spin before it stops (that one never finishes), and Mark applied,
    which only clears the deltas and the prize obligations. A bar therefore also says
    whether the wheel it points at has opened, and that never goes back either.

    `marks` are the two things waiting on the bar: the wager opening part way along, and
    whatever sits at the end. They are drawn proportionally, so the tick sits at
    WAGER_AFTER / need of the way across.
    """
    counts = counts if counts is not None else wheel_counts(db, user.id)
    have = have if have is not None else unlocked_wheels(db, user, counts)
    wheel = int(wheel)
    if wheel == 1:
        need, target, secret, opens, is_open = (UNLOCK_SPINS[2], "Wheel II", False,
                                                "Wheel II", 2 in have)
    elif wheel == 2:
        need, target, secret, opens, is_open = (UNLOCK_SPINS[3], "Wheel III", False,
                                                "Wheel III", 3 in have)
    else:
        need, target, secret, opens, is_open = (SECRET_TARGET, "???", True, "", False)
    marks = [{"at": WAGER_AFTER[wheel], "kind": "wager",
              "label": "a wager from " + WAGER_MIN_RANK[wheel]},
             {"at": need, "kind": "secret" if secret else "wheel",
              "label": "???" if secret else opens}]
    return {"have": counts.get(wheel, 0), "need": need, "unit": "spins",
            "target": target, "secret": secret, "open": is_open, "opens": opens,
            "marks": marks}


# --------------------------------------------------------------------------- the spin
class Refused(Exception):
    def __init__(self, message):
        super().__init__(message)
        self.message = message


def _aware(value):
    if value is None:
        return None
    return value if value.tzinfo else value.replace(tzinfo=dt.timezone.utc)


def sweep(db, now=None) -> int:
    now = now or utcnow()
    n = 0
    live = select(Spin).where(Spin.status.in_(("pending", "revealed")))
    for s in db.execute(live).scalars().all():
        if _aware(s.expires_at) and _aware(s.expires_at) <= now:
            s.status = "forfeited"
            s.settled_at = now
            n += 1
    if n:
        db.commit()
    return n


def start_spin(db, user, wager, free=False, wheel=1):
    sweep(db)
    wheel = int(wheel or 1)
    if wheel not in WHEELS:
        raise Refused("There is no such wheel.")
    spec = WHEELS[wheel]
    if wheel not in unlocked_wheels(db, user):
        need = UNLOCK_FROM.get(wheel)
        if need:
            have = wheel_counts(db, user.id).get(need, 0)
            raise Refused("Wheel %s is locked. %s of %s spins on Wheel %s so far."
                          % (spec["numeral"], f"{have:,}", f"{UNLOCK_SPINS[wheel]:,}",
                             WHEELS[need]["numeral"]))
        raise Refused("That wheel is locked.")

    capped = False
    if free:
        grants = free_grants(db, user.id, wheel)
        if not grants:
            raise Refused("You have no free spins on this wheel.")
        grant = grants[0]
        wager, cost = grant.wager, 0     # the wager it was won at, and it costs nothing
        grant.remaining -= 1
        if grant.remaining <= 0:
            db.delete(grant)
        balance = available_bits(db, user)
    else:
        try:
            wager = int(wager)
        except (TypeError, ValueError):
            raise Refused("Pick a whole number wager.")
        if not spec["wager"]:
            wager = 1
        else:
            if not wager_open(db, user, wheel):
                # not enough finished spins here, or the wrong rank: one price, no multiple
                capped = int(wager) > 1
                wager = 1
            max_wager = wheel_max_wager(wheel)
            if wager < 1 or wager > max_wager:
                raise Refused("The wager on Wheel %s runs from 1 to %s."
                              % (spec["numeral"], f"{max_wager:,}"))

        cost = wheel_cost(wheel) * max(1, wager)
        balance = available_bits(db, user)
        if cost > balance:
            if balance <= 0:
                raise Refused("You have no BITS yet, so there is nothing to spin with. "
                              "How BITS work: " + BITS_HELP)
            raise Refused("That costs %s BITS; you have %s." % (f"{cost:,}", f"{balance:,}"))

    seed = secrets.token_hex(32)
    spin = Spin(id=str(uuid.uuid4()), user_id=user.id, wheel=wheel, wager=max(1, wager),
                capped=capped, cost=cost, status="pending", commit=commit_of(seed), seed=seed,
                created_at=utcnow(), expires_at=utcnow() + dt.timedelta(seconds=SPIN_TTL))
    db.add(spin)
    if cost:
        db.add(Ledger(user_id=user.id, spin_id=spin.id, delta=-cost, reason="spin"))
        if wheel == 3:
            # a Cataclysm spin drops everything it cost into the shared pot, so a x10 feeds
            # it ten times over. What a wager does not do is multiply the payout: whoever
            # lands on the jackpot takes the pot as it stands.
            jackpot_add(db, cost)
    db.commit()
    return spin, cost, balance - cost


def reveal_spin(db, user, spin_id, now=None):
    """Work out where the wheel stops, without paying anything out yet.

    Only allowed once the wheel has had time to turn: a page that is closed before this
    never sees a result, and the spin is swept away as a forfeit."""
    now = now or utcnow()
    sweep(db, now)
    spin = db.get(Spin, spin_id)
    if not spin or spin.user_id != user.id:
        raise Refused("That spin does not exist.")
    if spin.status == "settled":
        return spin
    if spin.status in ("forfeited",):
        raise Refused("That spin expired before it was finished, so the wager is gone.")
    if spin.status != "revealed":
        ready = _aware(spin.created_at) + dt.timedelta(seconds=REVEAL_AFTER)
        if now < ready:
            raise Refused("The wheel is still turning.")
        wheel = int(spin.wheel or 1)
        index = pick_index(wheel, spin.seed)
        slice_ = slices(wheel)[index]
        spin.index_landed, spin.label, spin.kind = index, slice_["label"], slice_["kind"]
        if slice_["kind"] == "bits":
            spin.payout = int(slice_["amount"]) * int(spin.wager)
        elif slice_["kind"] in ("free", "jackpot"):
            spin.payout, spin.prize_qty = 0, 0      # settled at claim
        else:
            # money scales with the wager, and so does a thing, up to the slice's cap. The cap
            # is per spin only: a player keeps whatever the caps let through over many spins.
            spin.payout = 0
            qty = (int(slice_["amount"]) * int(spin.wager) if slice_["scales"]
                   else int(slice_["amount"]))
            cap = int(slice_.get("cap") or 0)
            spin.prize_qty = min(qty, cap) if cap else qty
        spin.status = "revealed"
        db.commit()
    return spin


def claim_spin(db, user, spin_id, now=None):
    """Hand over the prize. Only a spin that was revealed, and is still alive, pays."""
    now = now or utcnow()
    sweep(db, now)
    spin = db.get(Spin, spin_id)
    if not spin or spin.user_id != user.id:
        raise Refused("That spin does not exist.")
    if spin.status == "settled":
        return spin, False
    if spin.status == "forfeited":
        raise Refused("That spin expired before it was collected, so nothing was paid.")
    if spin.status != "revealed":
        raise Refused("The wheel has not stopped yet.")
    wheel = int(spin.wheel or 1)

    if spin.kind == "jackpot":
        spin.payout = jackpot_take(db)      # the pot as it stands at this moment
        if spin.payout:
            db.add(Ledger(user_id=user.id, spin_id=spin.id, delta=spin.payout,
                          reason="jackpot"))
    elif spin.payout:
        db.add(Ledger(user_id=user.id, spin_id=spin.id, delta=spin.payout, reason="payout"))

    if spin.kind == "free":
        count = _free_award(wheel, spin)
        grant_free_spins(db, user.id, wheel, spin.wager, count)
        spin.prize_qty = count                   # what the claim actually handed over
    elif spin.kind in ("item", "prize"):
        slice_ = _slice_landed(spin)
        key = (slice_ or {}).get("key") or _key_for_label(spin.label)
        qty = int(spin.prize_qty or 0)
        if key in FRAGMENTS:
            made, left = give_fragment(db, user.id, key, qty, spin_id=spin.id)
            spin.note = ("+%d booster" % made) if made else ("%d/%d" % (
                left, FRAGMENTS_PER_BOOSTER))
        elif key:
            give_award(db, user.id, key, qty, spin_id=spin.id)

    spin.status = "settled"
    spin.settled_at = now
    db.commit()
    return spin, True


def _slice_landed(spin):
    try:
        wheel = int(spin.wheel or 1)
        if spin.index_landed is not None and 0 <= spin.index_landed < len(slices(wheel)):
            return slices(wheel)[spin.index_landed]
    except (KeyError, TypeError, ValueError):
        pass
    return None


def _free_award(wheel, spin):
    """How many free spins a "More Spins" slice hands over: a flat number, whatever the wager.

    Every free spin is granted at the wager the slice was won on, so the wager is already
    inside what the player gets; multiplying the count as well would count it twice. Nothing
    caps it either, so a x1,000 on Wheel I is still two spins (at x1,000) and a x100 on Wheel
    II is still twenty (at x100).
    """
    slice_ = _slice_landed(spin)
    if not slice_:
        # A row from before slices were numbered only kept its label; find it by that.
        for candidate in slices(int(wheel or 1)):
            if candidate["kind"] == "free" and candidate["label"] == spin.label:
                slice_ = candidate
                break
    if slice_ and slice_["kind"] == "free":
        return int(slice_["amount"])
    return FREE_SPIN_AWARD if int(wheel or 1) == 1 else FREE_SPIN_AWARD_II


def _key_for_label(label):
    """Old rows only stored the label. This is how they find their item again."""
    for key, item in ITEMS.items():
        if item["name"] == label:
            return key
    for slice_ in WHEEL_1:
        if slice_["label"] == label and slice_["key"]:
            return slice_["key"]
    return ""

# --------------------------------------------------------------------------- upgrades
# The columns this version needs that the first version did not have. `kind` says how the
# column is spelled, because SQLite and PostgreSQL do not agree on all of it: a boolean
# default is FALSE on PostgreSQL and 0 on SQLite, and "BOOLEAN DEFAULT 0" is rejected
# outright by PostgreSQL. That one line is what stopped the first deploy.
COLUMN_ADDITIONS = [
    ("users", "last_seen", "stamp"),
    ("users", "test_unlocked", "bool"),
    ("spins", "wheel", "wheel_number"),
    ("spins", "note", "short_text"),
    ("free_spins", "wheel", "wheel_number"),
    ("fragments", "source", "short_text"),
    ("quest_battles", "rank", "number"),
    ("quest_battles", "teams", "number"),
    ("quest_battles", "division", "number"),
    ("quest_battles", "moved", "number"),
    ("quest_scores", "place", "number"),
    ("quest_scores", "arena", "number"),
]


def column_ddl(table, column, kind, dialect="sqlite") -> str:
    stamp = "TIMESTAMP" if dialect == "sqlite" else "TIMESTAMP WITH TIME ZONE"
    types = {"stamp": stamp,
             "bool": "BOOLEAN DEFAULT FALSE" if dialect == "sqlite" else "BOOLEAN DEFAULT FALSE",
             "wheel_number": "INTEGER DEFAULT 1",
             "short_text": "VARCHAR(48) DEFAULT ''",
             "number": "INTEGER DEFAULT 0"}
    return "ALTER TABLE %s ADD COLUMN %s %s" % (table, column, types[kind])


def ensure_columns(strict=False):
    """Add the columns this version needs to a database that was created before them.

    A site like this is deployed once and then kept, so the tables are patched in place
    rather than dropped and rebuilt. Each column is tried on its own: one failure must not
    stop the rest, which is exactly what happened on the first PostgreSQL deploy.
    """
    dialect = engine.dialect.name
    problems = []
    try:
        # SQLAlchemy hangs one inspector off the engine and remembers what it has read, so a
        # second call in the same process would work from a stale picture. Start clean.
        inspector = inspect(engine)
        try:
            inspector.clear_cache()
        except Exception:                                        # noqa: BLE001
            pass
        have = {t: {c["name"] for c in inspector.get_columns(t)}
                for t in {row[0] for row in COLUMN_ADDITIONS}}
    except Exception as exc:                                     # noqa: BLE001
        if strict:
            raise RuntimeError("could not read the table layout: %s" % exc) from exc
        return
    for table, column, kind in COLUMN_ADDITIONS:
        if column in have.get(table, set()):
            continue
        try:
            with engine.begin() as conn:
                conn.execute(text(column_ddl(table, column, kind, dialect)))
        except Exception as exc:                                 # noqa: BLE001
            problems.append("%s.%s: %s" % (table, column, exc))
    missing = [w for w in COLUMN_ADDITIONS
               if w[1] not in {c["name"] for c in inspect(engine).get_columns(w[0])}]
    if missing:
        message = "the database is missing columns: %s%s" % (
            ", ".join("%s.%s" % (t, c) for t, c, _ in missing),
            (" (" + "; ".join(problems) + ")") if problems else "")
        print("MIGRATION FAILED:", message)
        if strict:
            raise RuntimeError(message)
        return False
    return True


def backfill_awards(db):
    """Items won before the awards table existed are still owed. Give each old prize
    row an award of its own, once."""
    try:
        rows = db.execute(select(Spin).where(Spin.prize_qty > 0,
                                            Spin.status == "settled",
                                            Spin.kind == "prize")).scalars().all()
    except Exception:                                            # noqa: BLE001
        return 0
    if not rows:
        return 0
    known = {sid for (sid,) in db.execute(select(Award.spin_id)).all() if sid}
    made = 0
    for spin in rows:
        if spin.id in known:
            continue
        key = _key_for_label(spin.label)
        if not key:
            continue
        db.add(Award(user_id=spin.user_id, spin_id=spin.id, key=key,
                     qty=int(spin.prize_qty or 0), note="before awards",
                     created_at=spin.settled_at or spin.created_at))
        made += 1
    if made:
        db.commit()
    return made


# --------------------------------------------------------------------------- bank
class BankError(Exception):
    pass


def col_index(letter: str) -> int:
    n = 0
    for ch in letter.strip().upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _download(url: str) -> bytes:
    if any(h in url for h in ("1drv.ms", "onedrive.live.com", "sharepoint.com")):
        url += ("&" if "?" in url else "?") + "download=1"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (Real Humans BITS)"})
    with urllib.request.urlopen(req, timeout=45) as r:
        blob = r.read()
    if not blob[:2] == b"PK":
        raise BankError("The link returned a web page, not the workbook. Upload the file instead.")
    return blob


def fetch_bank() -> tuple[bytes, str]:
    if BANK_FILE and os.path.exists(BANK_FILE):
        with open(BANK_FILE, "rb") as fh:
            return fh.read(), "file:" + BANK_FILE
    if BANK_URL:
        return _download(BANK_URL), "url:" + BANK_URL
    raise BankError("No bank configured. Set BS_BANK_FILE or BS_BANK_URL, or upload the file.")


def parse_bank(blob: bytes) -> list[dict]:
    wb = openpyxl.load_workbook(io.BytesIO(blob), data_only=True, read_only=True)
    if BANK_SHEET not in wb.sheetnames:
        raise BankError("No sheet called %r in that workbook." % BANK_SHEET)
    ws = wb[BANK_SHEET]
    i_player, i_total = col_index(COL_PLAYER), col_index(COL_TOTAL)
    i_sac, i_rank, i_p = col_index(COL_SAC), col_index(COL_RANK), col_index(COL_PRESTIGE)
    i_title = col_index(COL_TITLE)
    rows = []
    for raw in ws.iter_rows(values_only=True):
        name = raw[i_player] if len(raw) > i_player else None
        if not isinstance(name, str) or not name.strip().startswith("@"):
            continue
        display = name.strip().lstrip("@")
        if not display or display.lower() == "username":
            continue
        total = raw[i_total] if len(raw) > i_total else 0
        sac = raw[i_sac] if len(raw) > i_sac else 0
        try:
            total = int(round(float(total or 0)))
        except (TypeError, ValueError):
            total = 0
        try:
            sac = int(round(float(sac or 0)))
        except (TypeError, ValueError):
            sac = 0
        prestige = int(raw[i_p] or 0) if len(raw) > i_p and isinstance(raw[i_p], (int, float)) else 0
        if not sac and prestige > 0:
            # column P is a formula (SUMPRODUCT of i*(i+1)); if the file was saved without
            # cached values, rebuild it from the prestige level instead of reading zero.
            sac = prestige * (prestige + 1) * (prestige + 2) // 3
        rows.append({
            "id": name_key(display),
            "display": display,
            "bits": total - sac * SAC_UNIT,          # J - P*1,000,000
            "total": total,
            "sacrificed": sac,
            "rank": str(raw[i_rank] if len(raw) > i_rank else "").strip(),
            "title": str(raw[i_title] if len(raw) > i_title else "").strip(),
            "prestige": prestige,
        })
    wb.close()
    return rows


def sync_bank(db, blob=None, origin=None) -> dict:
    if blob is None:
        blob, origin = fetch_bank()
    rows = parse_bank(blob)
    by_id = {r["id"]: r for r in rows}
    touched = 0
    for user in db.query(User).all():
        row = by_id.get(name_key(user.lichess_id))
        if not row:
            continue
        user.bank_bits, user.bank_rank = row["bits"], row["rank"]
        user.bank_total, user.prestige = row["total"], row["prestige"]
        user.bank_synced_at = utcnow()
        user.approved = True          # being in the bank is the proof of membership
        touched += 1
    meta_set(db, "bank_origin", origin or "")
    meta_set(db, "bank_synced_at", utcnow().isoformat())
    meta_set(db, "bank_rows", json.dumps(rows, separators=(",", ":")))
    db.commit()
    return {"rows": len(rows), "users_updated": touched, "origin": origin}


def bank_rows_list(db) -> list:
    blob = meta_get(db, "bank_rows", "")
    return json.loads(blob) if blob else []


def bank_row(db, lichess_id):
    lid = name_key(lichess_id)
    for row in bank_rows_list(db):
        if row["id"] == lid:
            return row
    return None


def apply_bank_to_user(db, user):
    row = bank_row(db, user.lichess_id)
    if not row:
        return False
    user.bank_bits, user.bank_rank = row["bits"], row["rank"]
    user.bank_total, user.prestige = row["total"], row["prestige"]
    user.approved = True
    user.bank_synced_at = utcnow()
    db.commit()
    return True


# --------------------------------------------------------------------------- auth
COOKIE, ADMIN_COOKIE = "bs_session", "bs_admin"
PBKDF2_ROUNDS = 200_000
_DEV_KEY = secrets.token_bytes(32)


def _b64(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).rstrip(b"=").decode()


def _unb64(txt: str) -> bytes:
    return base64.urlsafe_b64decode(txt + "=" * (-len(txt) % 4))


def signing_key() -> bytes:
    return SECRET_KEY.encode() if SECRET_KEY else _DEV_KEY


def sign(payload: dict) -> str:
    body = _b64(json.dumps(payload, separators=(",", ":")).encode())
    return body + "." + _b64(hmac.new(signing_key(), body.encode(), hashlib.sha256).digest())


def unsign(token: str):
    if not token or "." not in token:
        return None
    body, mac = token.rsplit(".", 1)
    if not hmac.compare_digest(mac, _b64(hmac.new(signing_key(), body.encode(),
                                                       hashlib.sha256).digest())):
        return None
    try:
        return json.loads(_unb64(body))
    except Exception:                                     # noqa: BLE001
        return None


def hash_password(password: str) -> str:
    salt = os.urandom(16)
    return "pbkdf2$%d$%s$%s" % (PBKDF2_ROUNDS, _b64(salt),
                                _b64(hashlib.pbkdf2_hmac("sha256", password.encode(), salt,
                                                         PBKDF2_ROUNDS)))


def check_password(password: str, stored: str) -> bool:
    try:
        _, rounds, salt, digest = stored.split("$")
        return hmac.compare_digest(_b64(hashlib.pbkdf2_hmac("sha256", password.encode(),
                                                            _unb64(salt), int(rounds))), digest)
    except Exception:                                     # noqa: BLE001
        return False


def pkce():
    verifier = _b64(secrets.token_bytes(48))
    return verifier, _b64(hashlib.sha256(verifier.encode()).digest())


class LichessError(Exception):
    pass


def lichess_url(state, challenge):
    return LICHESS_AUTHORIZE + "?" + urllib.parse.urlencode({
        "response_type": "code", "client_id": LICHESS_CLIENT_ID,
        "redirect_uri": LICHESS_REDIRECT, "scope": "preference:read",
        "state": state, "code_challenge": challenge, "code_challenge_method": "S256"})


def lichess_token(code, verifier):
    """Swap the one-time code for a token at /api/token. PKCE, no secret."""
    data = {"grant_type": "authorization_code", "code": code,
            "code_verifier": verifier, "redirect_uri": LICHESS_REDIRECT,
            "client_id": LICHESS_CLIENT_ID}
    req = urllib.request.Request(
        LICHESS_TOKEN, data=urllib.parse.urlencode(data).encode(),
        headers={"Content-Type": "application/x-www-form-urlencoded",
                 "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=25) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            body = json.loads(exc.read())
            detail = body.get("error_description") or body.get("error") or ""
        except Exception:                                  # noqa: BLE001
            detail = ""
        raise LichessError(detail or "Lichess answered %s" % exc.code) from None
    except Exception as exc:                               # noqa: BLE001
        raise LichessError("could not reach lichess.org (%s)" % exc) from None


def lichess_account(token):
    req = urllib.request.Request("https://lichess.org/api/account",
                                 headers={"Authorization": "Bearer " + token})
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.loads(r.read())

# --------------------------------------------------------------------------- styles
# Three moods, one sheet. body[data-w] swaps the accent, the glow and the wash behind
# the whole page, so Wheel I reads green, Wheel II grey and violet, Wheel III fire.
CSS = """
:root{--bg:#0b0d12;--panel:#141821;--line:#242b39;--ink:#e9edf6;--muted:#93a0b8;
--gold:#f2c14e;--good:#4ade80;--bad:#f87171;--acc:#6cc48a;--acc2:#2f7a52;
--glow:rgba(108,196,138,.45);--wash:#16261c;--wash2:#0b0d12}
body[data-w="0"]{--acc:#f2c14e;--acc2:#b98f2e;--glow:rgba(242,193,78,.4);--wash:#1a2130;
--wash2:#0b0d12}
body[data-w="2"]{--acc:#a99cd8;--acc2:#5c5478;--glow:rgba(169,156,216,.45);
--wash:#1d1a2b;--wash2:#0e0d15}
body[data-w="3"]{--acc:#f0904a;--acc2:#9c3618;--glow:rgba(240,144,74,.5);
--wash:#2b1410;--wash2:#0f0908}
*{box-sizing:border-box}
/* the hidden attribute has to beat .pot{display:grid} and .bigbtn{display:inline-flex} */
[hidden]{display:none!important}
body{margin:0;color:var(--ink);transition:background .4s ease;
background:radial-gradient(1100px 560px at 50% -8%,var(--wash),var(--wash2) 62%) fixed;
font:16px/1.55 -apple-system,BlinkMacSystemFont,'Segoe UI',Inter,sans-serif}
a{color:var(--acc)}
.wrap{max-width:1240px;margin:0 auto;padding:26px 20px 70px}
header.top{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:18px}
.brand{font-family:Georgia,'Times New Roman',serif;font-size:1.32rem}
.brand b{color:var(--acc)}
a.brand{color:var(--ink);text-decoration:none;border-radius:8px;padding:2px 4px;margin-left:-4px}
a.brand:hover b{text-decoration:underline}
a.brand:hover{background:rgba(255,255,255,.04)}
a.brand.mk{margin-left:0}
.spacer{flex:1}
.card{background:linear-gradient(180deg,rgba(255,255,255,.045),rgba(255,255,255,.015));
border:1px solid var(--line);border-radius:18px;padding:22px}
.lab{color:var(--muted);font-size:.76rem;text-transform:uppercase;letter-spacing:.14em}
.pill{display:inline-block;padding:4px 10px;border-radius:999px;border:1px solid var(--line);
font-size:.78rem;color:var(--muted)}
.pill.ok{border-color:rgba(74,222,128,.5);color:#9ae6b4}
.pill.no{border-color:rgba(248,113,113,.5);color:#fca5a5}
.pill.acc{border-color:var(--acc);color:var(--acc)}
button,.btn{cursor:pointer;font:inherit;border-radius:12px;border:1px solid var(--line);
background:#1b2130;color:var(--ink);padding:10px 16px;transition:.15s;text-decoration:none;
display:inline-block}
button:hover:not(:disabled){border-color:var(--acc2);transform:translateY(-1px)}
button:disabled{opacity:.45;cursor:not-allowed}
.primary{background:linear-gradient(180deg,var(--acc),var(--acc2));color:#07130c;font-weight:700;
border:0}
body[data-w="2"] .primary{color:#100e1a}
body[data-w="3"] .primary{color:#1a0a04}
input{font:inherit;background:#0e131c;border:1px solid var(--line);color:var(--ink);
border-radius:10px;padding:10px 12px;width:100%}
canvas{display:block;margin:0 auto;width:100%;height:auto;max-width:600px}
table{width:100%;border-collapse:collapse;font-size:.9rem}
th,td{text-align:left;padding:8px 10px;border-bottom:1px solid var(--line)}
th{color:var(--muted);font-weight:600;font-size:.74rem;text-transform:uppercase;
letter-spacing:.1em}
.mono{font-variant-numeric:tabular-nums}
.d-pos{color:#4ade80}.d-neg{color:#f87171}
.hint{color:var(--muted);font-size:.86rem}
.err{color:#fca5a5;background:rgba(248,113,113,.08);border:1px solid rgba(248,113,113,.35);
padding:10px 14px;border-radius:12px;margin:12px 0}
/* ---- the player-view bar: only there while the admin is walking round as a player */
.viewbar{position:fixed;left:14px;bottom:14px;z-index:95;display:flex;gap:12px;
align-items:center;flex-wrap:wrap;max-width:calc(100% - 28px);
background:#1b2130;border:1px solid var(--gold);border-radius:14px;padding:10px 14px;
box-shadow:0 16px 40px -20px #000}
.viewbar b{color:var(--gold);font-size:.78rem;letter-spacing:.12em;text-transform:uppercase}
.viewbar span{color:var(--muted);font-size:.84rem}
.viewbar form{margin:0}
.viewbar button{padding:6px 12px;font-size:.82rem}
footer{margin-top:32px;color:var(--muted);font-size:.8rem;text-align:center}

/* ---- the three tabs */
.tabs{display:flex;gap:10px;flex-wrap:wrap;margin:0 0 14px}
.tab{display:flex;flex-direction:column;gap:2px;align-items:flex-start;padding:10px 16px;
border-radius:14px;border:1px solid var(--line);background:rgba(255,255,255,.02);
color:var(--muted);min-width:150px;line-height:1.2}
.tab b{font-size:.98rem;color:var(--ink);letter-spacing:.01em}
.tab span{font-size:.74rem}
.tab.on{border-color:var(--acc);background:linear-gradient(180deg,rgba(255,255,255,.07),
rgba(255,255,255,.02));box-shadow:0 0 0 1px var(--acc) inset,0 6px 22px -12px var(--glow)}
.tab.on b{color:var(--acc)}
.tab.locked{cursor:not-allowed;opacity:.55}
.tab.locked b::after{content:' \\1F512';font-size:.8em}
.tab:disabled{transform:none}

/* ---- the glowing progress bar */
.progcard{border:1px solid var(--line);border-radius:16px;padding:14px 18px;margin:0 0 16px;
background:linear-gradient(180deg,rgba(255,255,255,.04),rgba(255,255,255,.01));
position:relative;box-shadow:0 0 24px -18px var(--glow)}
.proghead{display:flex;justify-content:space-between;align-items:baseline;gap:12px;
flex-wrap:wrap;margin-bottom:9px}
.proghead b{font-variant-numeric:tabular-nums;letter-spacing:.02em}
.pbar{height:15px;border-radius:999px;background:rgba(255,255,255,.07);position:relative;
overflow:hidden;box-shadow:inset 0 1px 3px rgba(0,0,0,.55)}
#progTicks{position:absolute;inset:0;display:block;pointer-events:none}
.pbar .mk{position:absolute;top:4px;width:7px;height:7px;margin-left:-3.5px;border-radius:1px;
transform:rotate(45deg);background:rgba(9,13,19,.92);
box-shadow:0 0 0 1.5px rgba(255,255,255,.34);transition:background .3s,box-shadow .3s}
/* a diamond has to read on green as well as on gold, so it goes white with a dark ring */
.pbar .mk.on{background:#ffffff;
box-shadow:0 0 0 1.5px rgba(12,16,24,.85),0 0 10px rgba(255,236,190,.95),0 0 22px rgba(255,208,138,.5)}
@keyframes mkpop{0%{box-shadow:0 0 0 0 rgba(255,208,138,.9)}
70%{box-shadow:0 0 0 13px rgba(255,208,138,0)}
100%{box-shadow:0 0 0 0 rgba(255,208,138,0)}}
.pbar .mk.ping{animation:mkpop 1.2s ease-out 2}
@media(prefers-reduced-motion:reduce){.pbar .mk.ping{animation:none}}
.progmarks{display:flex;gap:8px;flex-wrap:wrap;margin-top:10px}
.progmarks span{font-size:.76rem;color:var(--muted);border:1px solid var(--line);
border-radius:999px;padding:2px 9px;white-space:nowrap;
transition:color .3s,border-color .3s,background .3s}
.progmarks span.on{color:#ffe1a6;border-color:rgba(255,208,138,.55);
background:rgba(255,208,138,.10)}
.pbar>i{display:block;height:100%;border-radius:999px;width:0;
background:linear-gradient(90deg,var(--acc2),var(--acc));
box-shadow:0 0 10px var(--glow),0 0 26px var(--glow);transition:width .8s cubic-bezier(.2,.8,.2,1)}
.pbar>i::after{content:'';position:absolute;inset:0;border-radius:999px;
background:linear-gradient(90deg,transparent,rgba(255,255,255,.5),transparent);
animation:sheen 2.8s linear infinite}
@keyframes sheen{0%{transform:translateX(-100%)}100%{transform:translateX(100%)}}
@media(prefers-reduced-motion:reduce){.pbar>i::after{animation:none}}

/* ---- the stage: the controls on the left, the wheel takes the rest of the room */
.stage{display:grid;grid-template-columns:320px minmax(0,1fr);gap:20px;align-items:start}
@media(max-width:860px){.stage{grid-template-columns:1fr}}
.wheelcard{text-align:center;width:100%;max-width:660px;margin:0 auto}
.balance{font-family:Georgia,serif;font-size:2.3rem;line-height:1.05;margin:6px 0 2px}
.wagrow{display:flex;gap:7px;flex-wrap:wrap;margin:10px 0 6px}
.wagrow button{padding:7px 12px;font-weight:600;font-size:.86rem}
.wagrow button.on{border-color:var(--acc);background:rgba(255,255,255,.09);color:var(--acc)}
.btnrow{display:flex;gap:10px;flex-wrap:wrap;align-items:stretch;margin-top:12px}
.bigbtn{display:inline-flex;flex-direction:column;align-items:center;justify-content:center;
gap:2px;padding:11px 22px;border-radius:14px;min-width:150px}
.bigbtn b{font-size:1.2rem;letter-spacing:.05em;line-height:1.15}
.bigbtn span{font-size:.78rem;font-weight:600;opacity:.88}
.bigbtn.free{background:linear-gradient(180deg,#7ee0a8,#38a967);color:#06220f;border:0}
.result{min-height:54px;display:flex;align-items:center;justify-content:center;
font-family:Georgia,serif;font-size:1.4rem;color:var(--acc);text-align:center;margin-top:6px}

/* ---- selling logos back */
.conv{margin-top:18px}
.crow{display:flex;flex-wrap:wrap;gap:8px 10px;align-items:center;padding:11px 0;
border-top:1px solid var(--line)}
.crow:first-of-type{border-top:0}
.crow .ci{font-style:normal;font-size:1.15rem;width:24px;text-align:center}
.crow .cn{flex:1 1 130px;min-width:110px}
.crow .cn b{display:block;font-size:.92rem;font-weight:600}
.crow .cn small{display:block;color:var(--muted);font-size:.76rem;margin-top:2px}
.crow .ch{color:var(--muted);font-size:.82rem;white-space:nowrap}
.crow .ch b{color:var(--ink);font-variant-numeric:tabular-nums}
.crow input{width:86px;padding:7px 9px;border-radius:9px}
.crow button{padding:7px 11px;font-size:.82rem;font-weight:600}
@media(max-width:520px){.crow .cn{flex-basis:100%}}

/* ---- the chances: under the wheel, folded away until it is asked for */
.oddsbox{margin-top:18px}
.oddsbox summary{display:flex;align-items:baseline;gap:12px;cursor:pointer;list-style:none;
padding:2px 0}
.oddsbox summary::-webkit-details-marker{display:none}
.oddsbox summary .lab{margin:0}
.oddsbox summary .more{margin-left:auto;color:var(--acc);font-size:.84rem;white-space:nowrap}
.oddsbox summary .more::after{content:'▾';display:inline-block;margin-left:6px;
transition:.2s}
.oddsbox[open] summary .more::after{transform:rotate(180deg)}
.oddsbox ol{list-style:none;margin:14px 0 0;padding:0;
display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:0 26px}
.oddsbox li{display:grid;grid-template-columns:26px minmax(0,1fr) auto;gap:8px;align-items:center;
padding:5px 0;border-bottom:1px solid rgba(255,255,255,.05);font-size:.88rem}
.oddsbox li em{font-style:normal;width:24px;text-align:center;font-size:1rem;
display:inline-flex;align-items:center;justify-content:center}
.oddsbox li em img{width:20px;height:20px;border-radius:50%}
.oddsbox li b{font-weight:600;font-variant-numeric:tabular-nums;color:var(--ink)}
.oddsbox li .pct{color:var(--muted);font-variant-numeric:tabular-nums;
font-size:.82rem}
.oddsbox li .tag.cap{color:#ffd08a;border-color:rgba(255,208,138,.45)}
.oddsbox li .tag{font-size:.66rem;color:var(--muted);border:1px solid var(--line);
border-radius:999px;padding:1px 6px;margin-left:6px;white-space:nowrap}
.oddsbox li.special b{color:var(--acc)}

/* ---- the jackpot */
.pot{display:grid;grid-template-columns:104px minmax(0,1fr);gap:14px;align-items:center;
border:1px solid rgba(240,144,74,.35);border-radius:16px;padding:14px;
background:radial-gradient(120% 120% at 20% 0%,rgba(240,144,74,.14),rgba(0,0,0,0) 60%)}
.pot .big{font-family:Georgia,serif;font-size:1.72rem;line-height:1.05;
color:#ffd08a;font-variant-numeric:tabular-nums;text-shadow:0 0 18px rgba(240,144,74,.45)}
.pot small{color:var(--muted);display:block;font-size:.78rem;margin-top:3px}
.potimg{width:104px;height:104px;border-radius:50%;
box-shadow:0 0 22px -6px rgba(255,208,138,.55)}

/* ---- explainer */
details.how{margin-top:14px}
details.how summary{cursor:pointer;color:var(--acc);font-size:.9rem;list-style:none}
details.how summary::-webkit-details-marker{display:none}
details.how summary::before{content:'\\25B8  ';display:inline-block;transition:.2s}
details.how[open] summary::before{transform:rotate(90deg)}
details.how div.hint{margin-top:8px;line-height:1.6}
details.how h4{margin:12px 0 4px;font-size:.86rem;letter-spacing:.02em}
details.how section+section h4{margin-top:16px}
.how .w{color:#8cc9f0;font-weight:600}
.how .m{color:#ffd08a;font-weight:600}
.how .l{color:#8ce0b0;font-weight:600}
.how .b{color:#c9b8f5;font-weight:600}
.how .j{color:#f5a262;font-weight:600}
.how .p{color:#9ae6b4;font-weight:600}
details.how p{margin:0 0 6px;color:var(--muted);font-size:.85rem;line-height:1.6}

/* ---- spin log */
.wtag{display:inline-block;min-width:24px;text-align:center;font-size:.72rem;
border:1px solid var(--line);border-radius:6px;padding:0 4px;color:var(--muted);margin-right:6px}
.wtag.w1{border-color:rgba(108,196,138,.5);color:#9fe0b4}
.wtag.w2{border-color:rgba(169,156,216,.5);color:#c9c0ef}
.wtag.w3{border-color:rgba(240,144,74,.5);color:#f7b98a}
"""

# --------------------------------------------------------------------------- the page
def esc(v):
    return (str(v or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def json_for_script(value) -> str:
    """JSON that is safe to drop inside a <script> block."""
    return json.dumps(value, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")


def page(body, title="Real Humans Realm", wheel=1, banner=""):
    for name, url in ART_URLS.items():
        body = body.replace("/art/%s.webp" % name, url)
        body = body.replace("__CUT_%s__" % name, art_local(name))
    if ART_BASE:
        body = body.replace("/art/", "%s/art/" % ART_BASE)
    return ("<!doctype html><html lang=en><head><meta charset=utf-8>"
            "<meta name=viewport content='width=device-width,initial-scale=1'>"
            "<title>%s</title><style>%s</style></head><body data-w=\"%d\">"
            "<div class=wrap>%s</div>%s</body></html>"
            % (esc(title), CSS, int(wheel or 1), body, banner))


def nicetime(raw):
    try:
        return _aware(dt.datetime.fromisoformat(raw)).strftime("%d %b %Y, %H:%M UTC")
    except (TypeError, ValueError):
        return ""


def ago(raw):
    """'4m ago', '3h ago', for the last spin column."""
    if not raw:
        return ""
    try:
        when = _aware(dt.datetime.fromisoformat(raw))
    except (TypeError, ValueError):
        return ""
    secs = (utcnow() - when).total_seconds()
    if secs < 60:
        return "just now"
    if secs < 3600:
        return "%dm ago" % int(secs // 60)
    if secs < 86400:
        return "%dh ago" % int(secs // 3600)
    return "%dd ago" % int(secs // 86400)


def wheel_badge(wheel) -> str:
    w = int(wheel or 1)
    return '<span class="wtag w%d">%s</span>' % (w, WHEELS.get(w, WHEELS[1])["numeral"])


WHEEL_JS = r"""
/* ------------------------------------------------------------------ the three wheels
   Everything the page needs arrives in DATA: the slices, their chances, what each one
   hands over, and how far along the bar is. Nothing here decides a result; the server
   picks the slice from a seed it committed to before the spin was paid for. */
const DATA = __DATA__;
const CODES = __CODES__;
const SHEET_URL = '/emoji-sheet.png';

const W = {};
DATA.wheels.forEach(w => { W[w.id] = w; });
let active = DATA.active || 1;
const wagered = {1: 1, 2: 1, 3: 1};
const SEEN = {};            // which marks have already been reached in this visit

/* The wheel is drawn inside a 600 x 600 square and CSS scales it by width alone
   (height:auto, and the canvas is square in its own pixels), so it stays a circle at any
   column width. Pinning a height in pixels is what used to squash it into an oval. */
const SIZE = 600, DPR = Math.min(2, window.devicePixelRatio || 1);
const cv = document.getElementById('wheel'), ctx = cv.getContext('2d');
cv.width = SIZE * DPR; cv.height = SIZE * DPR;
cv.style.width = ''; cv.style.height = '';
ctx.scale(DPR, DPR);
const C = SIZE / 2, R = C - 24, HUB = R * 0.19;

let angle = -Math.PI / 2, spinning = false, spinId = null, spinWheel = 1;

/* Emoji: use the device's own colour emoji first. If there is none, fall back to the
   sheet that ships with the site, so nobody is ever shown an empty box. */
const sheet = new Image();
let sheetReady = false, useSheet = {};
sheet.onload = () => { sheetReady = true; drawWheel(); };
sheet.src = SHEET_URL;

/* A slice may carry its own picture instead of an emoji. Loaded once, drawn as a coin. */
const PICS = {};
function iconOf(url) {
  if (!PICS[url]) {
    const im = new Image();
    im.onload = () => drawWheel();
    im.src = url;
    PICS[url] = im;
  }
  return PICS[url];
}
function iconReady(url) {
  const im = iconOf(url);
  return !!(im.complete && im.naturalWidth);
}

function emojiIsColour(ch) {
  try {
    const c = document.createElement('canvas');
    c.width = c.height = 32;
    const x = c.getContext('2d');
    x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillStyle = '#000';
    x.font = '26px "Apple Color Emoji","Segoe UI Emoji","Noto Color Emoji",' +
             '"Twemoji Mozilla","EmojiOne Color",sans-serif';
    x.fillText(ch, 16, 17);
    const d = x.getImageData(0, 0, 32, 32).data;
    let ink = 0, chroma = 0;
    for (let i = 0; i < d.length; i += 4) {
      if (d[i + 3] > 60) {
        ink++;
        chroma += Math.max(d[i], d[i + 1], d[i + 2]) - Math.min(d[i], d[i + 1], d[i + 2]);
      }
    }
    return ink > 40 && chroma / Math.max(1, ink) > 10;
  } catch (e) { return false; }
}

function pickSheet() {
  useSheet = {};
  [1, 2, 3].forEach(n => {
    W[n].slices.forEach(s => {
      if (!(s.emoji in useSheet)) useSheet[s.emoji] = !emojiIsColour(s.emoji);
    });
  });
}

/* ---- where the label goes: text spans a band, the emoji sits out at the rim ---- */
function fitLines(lines, maxLen, maxH) {
  let fs = Math.min(19, R * 0.062);
  for (; fs >= 7.5; fs -= 0.4) {
    ctx.font = '700 ' + fs.toFixed(1) + 'px Helvetica,Arial,sans-serif';
    let widest = 0;
    for (let i = 0; i < lines.length; i++) {
      widest = Math.max(widest, ctx.measureText(lines[i]).width);
    }
    if (widest <= maxLen && lines.length * fs * 1.13 <= maxH) return fs;
  }
  return 7.5;
}

function drawWheel() {
  const spec = W[active], S = spec.slices, SEG = S.length;
  const STEP = 2 * Math.PI / SEG;
  ctx.clearRect(0, 0, SIZE, SIZE);

  ctx.save();
  ctx.shadowColor = 'rgba(0,0,0,.55)'; ctx.shadowBlur = 26; ctx.shadowOffsetY = 8;
  ctx.beginPath(); ctx.arc(C, C, R, 0, 2 * Math.PI);
  ctx.fillStyle = '#10131a'; ctx.fill();
  ctx.restore();

  for (let i = 0; i < SEG; i++) {
    const a0 = angle + i * STEP;
    ctx.beginPath(); ctx.moveTo(C, C); ctx.arc(C, C, R, a0, a0 + STEP); ctx.closePath();
    ctx.fillStyle = S[i].color; ctx.fill();
  }
  ctx.strokeStyle = 'rgba(255,255,255,.30)'; ctx.lineWidth = 1.4;
  for (let i = 0; i < SEG; i++) {
    const a = angle + i * STEP;
    ctx.beginPath(); ctx.moveTo(C, C);
    ctx.lineTo(C + Math.cos(a) * R, C + Math.sin(a) * R); ctx.stroke();
  }

  const emojiS = R * 0.082, gap = R * 0.020;
  const outer = R * 0.955, textOuter = outer - emojiS - gap, textInner = R * 0.40;
  const maxLen = textOuter - textInner;
  const maxH = 2 * textInner * Math.sin(STEP / 2) * 0.84;

  for (let i = 0; i < SEG; i++) {
    const mid = angle + (i + 0.5) * STEP;
    ctx.save(); ctx.translate(C, C); ctx.rotate(mid);
    const lines = S[i].lines && S[i].lines.length ? S[i].lines : [S[i].label];
    const fs = fitLines(lines, maxLen, maxH);
    ctx.fillStyle = S[i].ink || '#222';
    ctx.font = '700 ' + fs.toFixed(1) + 'px Helvetica,Arial,sans-serif';
    ctx.textAlign = 'right'; ctx.textBaseline = 'middle';
    const lh = fs * 1.13;
    const top = -lh * (lines.length - 1) / 2;
    for (let k = 0; k < lines.length; k++) {
      ctx.fillText(lines[k], textOuter, top + k * lh);
    }

    const ex = outer - emojiS / 2;
    const idx = CODES.indexOf(S[i].tile || S[i].code);
    if (S[i].img && iconReady(S[i].img)) {
      /* the pot's coin, drawn a little larger than an emoji would be */
      const big = emojiS * 1.35;
      ctx.save();
      ctx.beginPath(); ctx.arc(ex, 0, big / 2, 0, 2 * Math.PI); ctx.clip();
      ctx.drawImage(iconOf(S[i].img), ex - big / 2, -big / 2, big, big);
      ctx.restore();
    } else if (useSheet[S[i].emoji] && sheetReady && idx >= 0) {
      ctx.drawImage(sheet, idx * 72, 0, 72, 72, ex - emojiS / 2, -emojiS / 2, emojiS, emojiS);
    } else {
      ctx.font = (emojiS * 0.96).toFixed(1) + 'px "Apple Color Emoji","Segoe UI Emoji",' +
                 '"Noto Color Emoji",sans-serif';
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      ctx.fillText(S[i].emoji, ex, emojiS * 0.05);
    }
    ctx.restore();
  }

  ctx.beginPath(); ctx.arc(C, C, HUB, 0, 2 * Math.PI);
  ctx.fillStyle = '#0e1118'; ctx.fill();
  ctx.lineWidth = 2; ctx.strokeStyle = 'rgba(255,255,255,.18)'; ctx.stroke();
  ctx.fillStyle = spinning ? 'rgba(255,255,255,.35)' : getComputedStyle(document.body).getPropertyValue('--acc');
  ctx.font = '700 ' + Math.round(HUB * 0.42) + 'px Helvetica,Arial,sans-serif';
  ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  ctx.fillText(spinning ? '\u2026' : spec.numeral, C, C + 1);

  const tipX = C + R * 0.955, baseX = C + R * 1.085, hh = R * 0.088;
  ctx.beginPath();
  ctx.moveTo(tipX, C); ctx.lineTo(baseX, C - hh); ctx.lineTo(baseX, C + hh);
  ctx.closePath();
  ctx.fillStyle = '#ffffff'; ctx.fill();
  ctx.lineWidth = 2; ctx.strokeStyle = 'rgba(120,128,148,.9)'; ctx.stroke();
}

/* ------------------------------------------------------------------ the panels */
function money(n) { return Number(n || 0).toLocaleString(); }

function renderTabs() {
  const box = document.getElementById('tabs');
  box.innerHTML = DATA.wheels.map(w => {
    const cls = 'tab' + (w.id === active ? ' on' : '') + (w.unlocked ? '' : ' locked');
    let sub = w.unlocked ? ('\u2713 ' + (w.id === 3 ? '30,000 a spin' : money(w.cost) + ' a spin'))
      : (w.progress.have >= w.progress.need ? 'open' :
         money(w.progress.have) + ' / ' + money(w.progress.need));
    if (w.free && w.free.count) sub += ' \u00b7 ' + w.free.count + ' free';
    return '<button type=button class="' + cls + '" data-w="' + w.id + '"' +
      (w.unlocked || w.id === active ? '' : ' aria-disabled=true') + '>' +
      '<b>' + w.numeral + ' \u00b7 ' + w.name + '</b><span>' + sub + '</span></button>';
  }).join('');
  box.querySelectorAll('button').forEach(b => {
    b.onclick = () => chooseWheel(Number(b.dataset.w));
  });
}

function renderProgress() {
  const p = W[active].progress;
  const open = !!p.open;
  const pct = open ? 100 : Math.max(0, Math.min(100, p.need ? (p.have / p.need) * 100 : 0));
  const lab = document.getElementById('progLab');
  const val = document.getElementById('progVal');
  const note = document.getElementById('progNote');
  if (p.secret) {
    lab.textContent = 'The end of this bar is not written down anywhere';
    val.textContent = money(p.have) + ' / ' + money(p.need) + ' spins on Wheel III';
    note.textContent = p.have >= p.need
      ? 'Somebody has reached the end. That is all that is known.'
      : 'Nobody who has reached it has said what waits there. A title, and something else.';
  } else if (open) {
    lab.textContent = p.opens + ' is open';
    val.textContent = money(p.have) + ' / ' + money(p.need) + ' spins';
    note.textContent = 'You are through. The bar keeps counting every spin you finish here; ' +
      'nothing takes it back.';
  } else {
    lab.textContent = 'Progress to ' + p.opens;
    val.textContent = money(p.have) + ' / ' + money(p.need) + ' spins';
    note.textContent = 'Every spin you finish on this wheel counts. A spin you leave before ' +
      'the wheel stops does not.';
  }
  const bar = document.getElementById('progBar');
  bar.style.width = pct.toFixed(2) + '%';
  bar.parentNode.setAttribute('aria-valuenow', Math.round(pct));

  /* The marks are the two things waiting on this bar, placed where they fall on the way to
     the end. Only the one part way along gets a diamond: the far one is the end of the bar.
     The fill is two colours with a hard edge at that diamond, so the cool stretch is the road
     to a wager and the gold stretch is the road to whatever comes next. */
  const marks = p.marks || [];
  const midway = marks.filter(m => m.at < p.need);
  document.getElementById('progTicks').innerHTML = midway.map(m => {
    const on = p.have >= m.at, key = active + ':' + m.at;
    /* A mark that was already lit when the page opened is not news: only the crossing made
       while somebody is watching gets the ring. */
    const fresh = on && SEEN[key] === false;
    if (on) SEEN[key] = true;
    else if (SEEN[key] === undefined) SEEN[key] = false;
    return '<span class="mk' + (on ? ' on' : '') + (fresh ? ' ping' : '') +
      '" style="left:' + (p.need ? Math.min(100, m.at / p.need * 100) : 0).toFixed(3) +
      '%"></span>';
  }).join('');
  if (midway.length && pct > 0 && p.need) {
    const edge = Math.min(100, (midway[0].at / p.need * 100) / pct * 100);
    bar.style.background = 'linear-gradient(90deg,var(--acc2) 0%,var(--acc) ' +
      edge.toFixed(1) + '%,#ffe9b8 ' + edge.toFixed(1) + '%,#f0a93b 100%)';
  } else {
    bar.style.background = '';
  }
  document.getElementById('progMarks').innerHTML = marks.map(m =>
    '<span' + (p.have >= m.at ? ' class=on' : '') + '>' +
    (p.have >= m.at ? '\u2713 ' : '') + money(m.at) + ' spins \u00b7 ' + m.label +
    '</span>').join('');
}

document.getElementById('oddsBox').addEventListener('toggle', function () {
  this.querySelector('.more').textContent = this.open ? 'hide' : 'show';
});

function renderOdds() {
  const w = W[active];
  document.getElementById('oddsTitle').textContent = 'Chances on Wheel ' + w.numeral;
  document.getElementById('oddsList').innerHTML = w.slices.map(s => {
    let tag = s.kind === 'free' ? '<span class=tag>that wheel</span>'
      : s.kind === 'jackpot' ? '<span class=tag>the whole pot</span>'
      : s.note ? '<span class=tag>' + s.note + '</span>' : '';
    if (s.cap) tag += '<span class="tag cap">cap ' + money(s.cap) + ' a spin</span>';
    else if (s.kind === 'item') tag += '<span class=tag>no cap</span>';
    const tip = s.kind === 'jackpot'
      ? 'Every paid spin on Wheel III drops its 30,000 BITS into one pot. Whoever lands here ' +
        'takes the whole pot, and it starts again from zero.'
      : s.kind === 'item' && s.label.toLowerCase().indexOf('fragment') >= 0
      ? 'Three fragments of the same kind become one Booster of that kind. Fragments are ' +
        'yours for good; the Booster is handed to you by the admin.'
      : s.label;
    const ico = s.img ? '<img src="' + s.img + '" alt="">' : s.emoji;
    return '<li class="' + (s.kind !== 'bits' ? 'special' : '') + '" title="' + tip + '">' +
      '<em>' + ico + '</em><b>' + s.label + tag + '</b><span class=pct>' +
      s.pct.toFixed(2) + '%</span></li>';
  }).join('');
}

function renderConv() {
  const card = document.getElementById('convCard');
  if (!card) return;
  card.hidden = active !== 1;               // logos only exist on Wheel I
  if (active !== 1) return;
  const list = DATA.exchange || [];
  document.getElementById('convRows').innerHTML = list.map(function (x) {
    const can = x.held > 0;
    const top = Math.max(1, x.held);
    return '<div class=crow data-k="' + x.key + '">' +
      '<em class=ci>' + x.emoji + '</em>' +
      '<div class=cn><b>' + x.name + '</b><small>' + money(x.rate) +
        ' BITS each</small></div>' +
      '<div class=ch>you have <b>' + money(x.held) + '</b></div>' +
      '<input class=cq type=number min=1 step=1 max=' + top + ' value=' + top +
        (can ? '' : ' disabled') + '>' +
      '<button class=call' + (can ? '' : ' disabled') + '>All</button>' +
      '<button class="cgo primary"' + (can ? '' : ' disabled') + '>Convert</button>' +
      '</div>';
  }).join('');
  document.querySelectorAll('#convRows .crow').forEach(function (row) {
    const key = row.dataset.k;
    const held = (list.filter(x => x.key === key)[0] || {}).held || 0;
    const input = row.querySelector('.cq');
    row.querySelector('.call').onclick = () => doConvert(key, held);
    row.querySelector('.cgo').onclick = () => doConvert(key, parseInt(input.value || '0', 10));
  });
}

async function doConvert(key, qty) {
  if (!(qty > 0)) { show('Type how many you want to exchange.', true); return; }
  const r = await fetch('/api/exchange', {method: 'POST',
    headers: {'Content-Type': 'application/json'}, body: JSON.stringify({key: key, qty: qty})});
  const d = await r.json();
  if (!r.ok) { show(d.detail || 'That exchange was refused.', true); return; }
  DATA.exchange = d.exchange;
  document.getElementById('balance').textContent = money(d.available);
  const hint = document.getElementById('deltaHint');
  if (hint) hint.innerHTML = d.line;        // the server sends the sentence with its <b>
  renderConv();
  show('+' + money(d.bits) + ' BITS for ' + money(qty) + ' \u00d7 ' + d.name + '.', false);
}

function renderHud() {
  const w = W[active];
  document.getElementById('wtag').textContent = 'Wheel ' + w.numeral + ' \u00b7 ' + w.name;
  document.getElementById('wtag').className = 'pill acc';
  document.getElementById('wtagline').textContent = w.tag;
  document.getElementById('moodline').textContent = w.mood;

  const wagBox = document.getElementById('wagBox');
  if (!w.multi) {
    wagBox.innerHTML = '<div class="hint">A multiple is not open here yet. It takes ' +
      money(w.wagerAfter) + ' finished spins on this wheel and <b>' + w.wagerRank +
      '</b> or above. Until both, the wager is one and a spin is ' + money(w.cost) +
      ' BITS.</div>';
  } else {
    const steps = w.id === 1 ? [1, 2, 5, 10, 25, 50, 100, 250, 500, 1000]
                             : [1, 2, 3, 5, 10, 20, 25, 50, 100];
    wagBox.innerHTML = '<div class="lab">Wager \u00b7 up to x' + money(w.maxWager) +
      '</div><div class=wagrow>' +
      steps.filter(s => s <= w.maxWager).map(s =>
        '<button type=button data-w2="' + s + '"' +
        (wagered[w.id] === s ? ' class=on' : '') + '>x' + money(s) + '</button>').join('') +
      '</div><input id=wager type=number min=1 step=1 max=' + w.maxWager +
      ' value=' + wagered[w.id] + ' style="max-width:150px">';
    wagBox.querySelectorAll('button[data-w2]').forEach(b => {
      b.onclick = () => { setWager(w.id, Number(b.dataset.w2)); };
    });
    document.getElementById('wager').oninput = e => {
      let v = parseInt(e.target.value || '1', 10);
      if (!(v > 0)) v = 1;
      wagered[w.id] = Math.min(w.maxWager, v);
      setCost();
    };
  }
  setCost();
  renderFree();
  document.getElementById('go').textContent = '';
  document.getElementById('go').innerHTML = '<b>SPIN</b><span id=costbtn>' +
    money(w.cost * wagered[w.id]) + ' BITS</span>';
}

function setWager(wid, wager) {
  wagered[wid] = Math.max(1, Math.min(W[wid].maxWager, wager));
  renderHud();
}

function setCost() {
  const w = W[active], n = w.cost * (w.wager ? wagered[w.id] : 1);
  const btn = document.getElementById('costbtn');
  if (btn) btn.textContent = money(n) + ' BITS';
  document.getElementById('costline').innerHTML = w.wager
    ? ('This spin: <b>' + money(n) + '</b> BITS (\u00d7' + money(wagered[w.id]) + ')')
    : ('This spin: <b>' + money(n) + '</b> BITS');
}

function renderFree() {
  const w = W[active], btn = document.getElementById('gofree'),
    label = document.getElementById('freebtn'), hint = document.getElementById('freehint');
  const fs = w.free;
  if (!fs || !fs.count) {
    btn.hidden = true; hint.hidden = true; return;
  }
  btn.hidden = false; btn.disabled = spinning;
  hint.hidden = false;
  let txt = '\u00d7' + fs.count + ' left at wager \u00d7' + money(fs.wager);
  const rest = (fs.queue || []).slice(1);
  if (rest.length) txt += ' \u00b7 then ' + rest.map(q =>
    '\u00d7' + q.count + ' at \u00d7' + money(q.wager)).join(', ');
  label.textContent = txt;
}

function renderHow() {
  document.querySelectorAll('#howBox section[data-ow]').forEach(function (el) {
    el.hidden = el.dataset.ow.split(',').indexOf(String(active)) < 0;
  });
}

function renderPot() {
  const box = document.getElementById('potCard');
  if (active !== 3) { box.hidden = true; return; }
  box.hidden = false;
  document.getElementById('potVal').textContent = money(DATA.jackpot) + ' BITS';
}

function busy(on) {
  spinning = on;
  document.getElementById('go').disabled = on;
  document.getElementById('gofree').disabled = on;
  document.querySelectorAll('.wagrow button').forEach(b => { b.disabled = on; });
  const inp = document.getElementById('wager');
  if (inp) inp.disabled = on;
  drawWheel();
}

function show(msg, bad) {
  const el = document.getElementById('err');
  el.textContent = msg || '';
  el.style.display = msg ? 'block' : 'none';
  el.style.color = bad === false ? '#9ae6b4' : '#fca5a5';
  el.style.background = bad === false ? 'rgba(74,222,128,.08)' : 'rgba(248,113,113,.08)';
  el.style.borderColor = bad === false ? 'rgba(74,222,128,.35)' : 'rgba(248,113,113,.35)';
}

function chooseWheel(id) {
  if (spinning) return;
  const w = W[id];
  if (!w.unlocked) {
    show('Wheel ' + w.numeral + ' is locked. ' + money(w.progress.have) + ' of ' +
      money(w.progress.need) + ' spins on Wheel ' +
      (id === 2 ? 'I' : 'II') + ' so far.', true);
    return;
  }
  show('');
  active = id;
  document.body.setAttribute('data-w', String(id));
  renderTabs(); renderProgress(); renderHud(); renderOdds(); renderPot(); renderHow(); renderConv();
  drawWheel();
}

/* ------------------------------------------------------------------ spinning */
function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }
const VMAX = 0.0125, RAMP = 480, GUARD = 16000;

async function askReveal() {
  let last = 'The spin was refused.';
  for (let i = 0; i < 8; i++) {
    const r = await fetch('/api/spin/' + spinId + '/reveal', {method: 'POST'});
    const d = await r.json();
    if (r.ok) return d;
    last = d.detail || last;
    if (!/still turning/i.test(last)) throw new Error(last);
    await sleep(300);
  }
  throw new Error(last);
}

async function collect() {
  let last = 'The spin could not be collected.';
  for (let i = 0; i < 4; i++) {
    const r = await fetch('/api/spin/' + spinId + '/claim', {method: 'POST'});
    const d = await r.json();
    if (r.ok) return d;
    last = d.detail || last;
    await sleep(400);
  }
  throw new Error(last);
}

function refresh() {
  return fetch('/api/me', {cache: 'no-store'}).then(r => r.ok ? r.json() : null)
    .then(d => {
      if (!d) return null;
      DATA.wheels.forEach(w => {
        const fresh = d.wheels.filter(x => x.id === w.id)[0];
        if (!fresh) return;
        w.unlocked = fresh.unlocked; w.progress = fresh.progress; w.free = fresh.free;
      });
      DATA.jackpot = d.jackpot;
      renderTabs(); renderProgress(); renderHud(); renderOdds(); renderPot(); renderHow(); renderConv();
      return d;
    });
}

async function spin(useFree) {
  if (spinning) return;
  show('');
  document.getElementById('result').textContent = '';
  const spec = W[active];
  const body = useFree ? {free: true, wheel: active}
                       : {wheel: active, wager: spec.wager ? wagered[active] : 1};
  const res = await fetch('/api/spin', {
    method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(body)
  });
  const j = await res.json();
  if (!res.ok) { show(j.detail || 'Refused', true); return; }
  if (j.capped) {
    show('A wager on Wheel ' + W[spinWheel].numeral + ' opens after ' +
      money(W[spinWheel].wagerAfter) + ' finished spins and ' + W[spinWheel].wagerRank +
      ' or above, so this spin was fixed at one and cost ' + money(j.cost) + ' BITS.', false);
  }
  spinId = j.spin_id; spinWheel = active;
  document.getElementById('balance').textContent = money(j.balance);
  document.getElementById('commit').textContent =
    'committed before you paid: ' + j.commit.slice(0, 16) + '\u2026';
  busy(true);

  const revealMs = Number(j.reveal_after || DATA.reveal) * 1000;
  let last = performance.now(), t0 = last, speed = 0, armed = false, got = null, bad = null;
  await new Promise(done => (function frame(now) {
    const dt = Math.min(50, now - last); last = now;
    const t = now - t0;
    speed = t < RAMP ? VMAX * (t / RAMP) * (t / RAMP) : VMAX;
    angle += speed * dt;
    drawWheel();
    if (!armed && t >= revealMs) {
      armed = true;
      askReveal().then(d => { got = d; }).catch(e => { bad = e; });
    }
    if (bad || got || t > GUARD) return done();
    requestAnimationFrame(frame);
  })(last));

  if (bad) { busy(false); show(bad.message, true); loadLog(); return; }
  if (!got) {
    busy(false);
    show('The server stopped answering. Nothing was collected. Check Your spins.', true);
    loadLog(); return;
  }

  const d = got;
  const TAU = 2 * Math.PI, SEG = W[spinWheel].slices.length, STEP = TAU / SEG;
  const wrap = a => a - TAU * Math.floor(a / TAU);
  const target = -(d.index + 0.5) * STEP;
  const from = angle;
  const delta = wrap(target - from) + TAU;
  const T = 3 * delta / Math.max(speed, VMAX * 0.7);
  const startedAt = performance.now();
  await new Promise(done => (function ease(now) {
    const p = Math.min(1, (now - startedAt) / T);
    angle = from + delta * (1 - Math.pow(1 - p, 3));
    drawWheel();
    p < 1 ? requestAnimationFrame(ease) : done();
  })(startedAt));
  angle = wrap(from + delta);
  drawWheel();

  let paid;
  try {
    paid = await collect();
  } catch (e) {
    busy(false);
    document.getElementById('result').textContent = '\u{1F621} Lost: the wheel was not collected';
    show(e.message || 'The spin was not collected.', true);
    document.getElementById('commit').textContent = '';
    loadLog(); refresh();
    return;
  }

  const slice = W[spinWheel].slices[paid.index];
  const em = slice ? slice.emoji : '';
  let line;
  if (paid.kind === 'jackpot') {
    line = em + ' JACKPOT  \u2192  +' + money(paid.paid) + ' BITS';
  } else if (paid.kind === 'free') {
    line = em + ' ' + paid.label + '  \u2192  +' + money(paid.prize_qty) + ' free spins';
  } else if (paid.kind === 'item') {
    line = em + ' ' + paid.label + ' \u00d7 ' + money(paid.prize_qty);
    if (paid.note) line += '  (' + paid.note + ')';
  } else {
    line = em + ' ' + paid.label + '  \u2192  +' + money(paid.paid) + ' BITS';
  }
  document.getElementById('result').textContent = line;
  document.getElementById('balance').textContent = money(paid.balance);
  document.getElementById('commit').textContent =
    'wager \u00d7' + money(paid.wager) + ' \u00b7 seed ' + paid.seed.slice(0, 12) +
    '\u2026 \u00b7 sha256 ' + paid.commit.slice(0, 12) + '\u2026';
  busy(false);
  await refresh();
  loadLog();
}

async function loadLog() {
  const rows = await (await fetch('/api/spins')).json();
  document.querySelector('#log tbody').innerHTML = rows.map(s => {
    const slice = (W[s.wheel] || W[1]).slices[s.index];
    let what;
    if (s.status === 'settled') {
      if (s.kind === 'jackpot') what = s.label + '  +' + money(s.payout);
      else if (s.kind === 'item') what = s.label + ' \u00d7 ' + money(s.prize_qty) +
        (s.note ? ' (' + s.note + ')' : '');
      else if (s.kind === 'free') what = s.label + '  +' + money(s.prize_qty) + ' free';
      else what = s.label + '  +' + money(s.payout);
      if (slice) what = slice.emoji + ' ' + what;
    } else if (s.status === 'forfeited') {
      what = '\u{1F621} left before it stopped';
    } else {
      what = 'still turning\u2026';
    }
    return '<tr><td class=mono>' + new Date(s.created_at).toLocaleString() + '</td>' +
      '<td>' + s.badge + '</td>' +
      '<td class=mono>x' + money(s.wager) + (s.free ? ' free' : '') + '</td>' +
      '<td>' + what + '</td>' +
      '<td class=mono>' + (s.cost ? '-' + money(s.cost) : 'free') + '</td></tr>';
  }).join('') || '<tr><td colspan=5 class=hint>No spins yet.</td></tr>';
}

/* ------------------------------------------------------------------ wiring */
pickSheet();
document.getElementById('go').onclick = () => spin(false);
document.getElementById('gofree').onclick = () => spin(true);
cv.onclick = () => spin(false);
cv.style.cursor = 'pointer';
renderTabs(); renderProgress(); renderHud(); renderOdds(); renderPot(); renderHow(); renderConv();
drawWheel();
loadLog();

/* Tell the admin page this window is still open. Only while the tab is visible, so a
   forgotten tab does not look like somebody sitting in front of it. */
const PING_MS = Number(DATA.ping) * 1000;
function ping() {
  if (document.visibilityState === 'hidden') return;
  fetch('/api/ping', {cache: 'no-store'}).catch(() => {});
}
ping();
setInterval(ping, PING_MS);
document.addEventListener('visibilitychange', ping);
setInterval(() => {                                   /* the pot moves while you watch */
  if (spinning || active !== 3) return;
  fetch('/api/me', {cache: 'no-store'}).then(r => r.ok ? r.json() : null).then(d => {
    if (!d) return;
    DATA.jackpot = d.jackpot;
    document.getElementById('potVal').textContent = money(d.jackpot) + ' BITS';
  }).catch(() => {});
}, 20000);
"""

# --------------------------------------------------------------------------- player page
def delta_line(delta: int) -> str:
    """The sentence under the balance: where that number comes from, change coloured."""
    if delta == 0:
        return ("The BITS above is your BITS Bank figure, unchanged: you have not spun since "
                "the admin last updated.")
    word, cls = ("plus", "d-pos") if delta > 0 else ("minus", "d-neg")
    return ('The BITS above is your BITS Bank figure <b class="%s">%s %s</b>: everything you '
            'have done here since the admin last updated.' % (cls, word, f"{abs(delta):,}"))


PIGGY = '<img class=potimg src="/jackpot.png" alt="">'

HOW = """
<details class=how id=howBox><summary>How this wheel works</summary>
<div class=hint>

<section data-ow="1,2,3" hidden>
<h4>Equal slices, unequal chances</h4>
<p>Every slice is drawn the same size, because that is what a wheel looks like. The list above
holds the real chance of each slice, and those numbers have nothing to do with how wide a slice
is. What is in front of you decides the price and the prizes; nothing is carried over from one
wheel to another.</p>
</section>

<section data-ow="1,2,3" hidden>
<h4>Two marks on the bar</h4>
<p>The <span class=p>bar</span> counts the spins you have finished on its own wheel. The first
small mark is where a <span class=l>wager</span> opens; the end of the bar is where the next
wheel opens. The bar turns from the wheel's own colour to <span class=m>gold</span> as it passes
that first mark, so the cool stretch is the road to a wager and the gold one is the road to what
comes next. A mark that has been reached stays lit. <span class=w>Wheel II</span> opens at <span class=m>50</span> finished spins on
Wheel I and <span class=w>Wheel III</span> at <span class=m>200</span> on Wheel II. It is always
spins, never BITS, and a spin counts only once it has been collected: close the page while the
wheel is still turning and that spin is gone, <span class=p>uncounted</span>.</p>
<p>You can always step back down to a lower wheel. The bar belongs to the wheel it sits under and
does not move when you switch tabs.</p>
</section>

<section data-ow="1" hidden>
<h4>Wagering here</h4>
<p>A spin is <span class=m>300 BITS</span>. A multiple opens after <span class=m>10</span>
finished spins on this wheel, and then only for <span class=l>Sovereign</span> and above. From
there the wager runs up to <span class=m>x1,000</span> and multiplies the BITS a slice pays
and the <span class=l>logo prizes</span>. Below ten spins, or below Sovereign, the wager stays at
one.</p>
</section>

<section data-ow="1" hidden>
<h4>Free spins</h4>
<p><span class=l>2 More Spins</span> pays <span class=m>two</span>, whatever the wager rolled it: two
at x1, two at x1,000. Each of those spins is worth the wager the slice was won at and belongs to
this wheel, so a big wager rides along inside them rather than multiplying the count. There is no
cap on how many you can hold, and landing here again with a free spin hands over another two.</p>
</section>

<section data-ow="2" hidden>
<h4>Wagering here</h4>
<p>A spin is <span class=m>3,000 BITS</span>. A multiple opens after <span class=m>30</span>
finished spins on this wheel, and then only for <span class=l>Administrator</span> and above, up
to <span class=m>x100</span>. The wager multiplies the BITS, the <span class=l>logo prizes</span>
and the <span class=b>fragments</span>, up to the cap printed beside each slice.</p>
</section>

<section data-ow="2" hidden>
<h4>Free spins</h4>
<p><span class=l>20 More Spins</span> pays <span class=m>twenty</span>, whatever the wager rolled it:
a x1 and a x100 both leave with twenty, and each of those is worth the wager it was won at. The
wager is already inside them, so it does not multiply the count, and nothing caps how many of them
you can hold.</p>
</section>

<section data-ow="2" hidden>
<h4>Fragments</h4>
<p>Four slices here pay a <span class=b>fragment</span>: x2, x3, x5 and x10. No single spin can
hand over more than <span class=m>20</span> of them, whatever the wager. Three fragments of the
same kind quietly become one <span class=b>Booster</span> of that kind, which the admin hands over
with the rest of what you have won. Fragments are <span class=m>yours for good</span> and are
never taken back, so stopping at two wastes nothing.</p>
</section>

<section data-ow="3" hidden>
<h4>Wagering here</h4>
<p>A spin is <span class=m>30,000 BITS</span>. A multiple opens after <span class=m>150</span>
finished spins on this wheel, and then only for <span class=l>Silver</span> and above, up to
<span class=m>x10</span>. The wager multiplies the BITS and the things a slice hands over, up to
the cap printed beside that slice: the x10 BITS Booster stops at five a spin, the x20 at three,
and both Legacy Boosters at three, while the Legacy Tokens and the x3 and x5 BITS Boosters have
no cap at all. The <span class=j>jackpot</span> is the one exception: a big wager fills the pot
faster, but whoever lands on it takes the pot as it stands.</p>
</section>

<section data-ow="3" hidden>
<h4>Boosters and tokens</h4>
<p>This wheel skips the fragments and pays <span class=b>finished Boosters</span>. The x3 and x5
BITS Boosters and the <span class=b>Legacy Tokens</span> have no cap at all, so a x10 hands over
ten. The rest stop early: the <span class=m>x10</span> BITS Booster at five a spin, the
<span class=m>x20</span> at three, and both Legacy Boosters at three. The cap is printed beside
each slice above, and it only limits one spin: you can hold any number of them.</p>
</section>

<section data-ow="3" hidden>
<h4>The Progressive Legacy Jackpot</h4>
<p>Every paid spin here drops its whole price into one <span class=j>pot</span> that every
player shares: <span class=m>30,000</span> at x1, <span class=m>300,000</span> at x10. Whoever
lands on the <span class=j>jackpot</span> slice is paid the whole pot as it stands, whatever wager
rolled it, and the pot then starts again from zero. So a big wager feeds the pot faster without
multiplying the payout: this is the one prize on the wheel that a wager does not enlarge. Free
spins do not feed it, and a spin left before the wheel stops leaves its share in the pot.</p>
</section>

<section data-ow="1,2,3" hidden>
<h4>What the bar counts</h4>
<p><span class=p>Finished spins</span>, not BITS, and all of them: the bar counts every spin you
finish on its wheel, from the first one onwards. Nothing ever takes those back, not a wager and
not the admin updating the bank, so a bar never goes backwards.</p>
</section>

<section data-ow="1,2,3" hidden>
<h4>Checking a spin</h4>
<p>Before you pay, the server commits to a secret <span class=m>seed</span> and shows you its
<span class=m>SHA-256</span>. When the wheel stops it shows the seed. The slice is the seed read
as a number, taken modulo <span class=m>10,000</span>, and looked up in the weights. Anybody can
recompute it afterwards.</p>
</section>

</div></details>
"""


def index_page(user, payload, delta, admin=False, banner=""):
    js = (WHEEL_JS
          .replace("__DATA__", json_for_script(payload))
          .replace("__CODES__", json_for_script(EMOJI_CODES)))
    # The stats card is for everyone, the admin link is not. Both sit on the right, the same
    # way round on every page.
    nav = ('<button class="btn" id=mystats type=button>My stats</button>'
           + ('<a class=btn href="/admin">Admin</a>' if admin else ""))
    rank = user.bank_rank or ""
    multi = payload["multi"]
    rank_pill = ('<span class="pill ok">%s \u00b7 multiples unlocked</span>' % esc(rank)
                 if multi else '<span class="pill no">%s \u00b7 wager fixed at one</span>'
                 % esc(rank or "no rank"))
    zero = ""
    if payload["available"] <= 0:
        zero = ('<div class=err><b>You have no BITS yet.</b> Everything is visible, but a spin '
                'costs BITS, so the buttons will refuse until the bank has a figure for you. '
                '<a href="%s" target=_blank rel=noopener>How BITS work</a>. If your Lichess name '
                'is not in the BITS Bank yet, say so in the team chat and it gets added.</div>'
                % esc(BITS_HELP))
    return page(title="Real Humans Realm \u00b7 Mystery BITS", body="""
<header class=top><a class=brand href="/" title="Back to the realm">Real Humans</a> &middot; <a class="brand mk" href="/wheel" title="Mystery BITS"><b>Mystery BITS</b></a>
<div class=spacer></div><span class=pill>@%s</span>%s%s
<a class=btn href="/logout">Log out</a></header>
%s
<div class=tabs id=tabs></div>
<div class=progcard>
  <div class=proghead><span class=hint id=progLab></span><b id=progVal></b></div>
  <div class=pbar role=progressbar aria-valuemin=0 aria-valuemax=100 aria-valuenow=0>
    <i id=progBar></i><span id=progTicks aria-hidden=true></span></div>
  <div class=hint id=progNote style="margin-top:8px"></div>
  <div class=progmarks id=progMarks></div>
</div>
<div class=stage>
  <div class=card>
    <div class=hint id=wtagline style="min-height:2.6em"></div>
    <div class=lab style="margin-top:6px">Your BITS</div>
    <div class=balance id=balance>%s</div>
    <div class=hint id=deltaHint>%s</div>
    <hr style="border:0;border-top:1px solid var(--line);margin:16px 0">
    <div id=wagBox></div>
    <div class=hint id=costline style="margin-top:8px"></div>
    <div class=btnrow>
      <button id=go class="bigbtn primary"><b>SPIN</b><span id=costbtn></span></button>
      <button id=gofree class="bigbtn free" hidden><b>FREE SPIN</b><span id=freebtn></span></button>
    </div>
    <div class=hint id=freehint hidden style="margin-top:8px">A free spin costs nothing, keeps
    the wager it was won at, and only exists on the wheel that gave it to you.</div>
    <div id=result class=result></div>
    <div id=err class=err style="display:none"></div>
    <div class=hint id=commit style="word-break:break-all"></div>
    <p class=hint>If you reload or close the page before the wheel stops, the spin is lost:
    the price and anything it landed on. The server enforces that, not this page.</p>
  </div>
  <div class="card wheelcard">
    <div style="margin-bottom:6px"><span class=pill id=wtag></span></div>
    <canvas id=wheel></canvas>
    <div class=hint id=moodline style="margin-top:10px;font-style:italic"></div>
    <div class=pot id=potCard hidden style="margin-top:14px;text-align:left">
      %s
      <div>
        <div class=lab>Progressive Legacy Jackpot</div>
        <div class=big id=potVal>0 BITS</div>
        <small>Every paid spin drops its whole price into one pot shared by everyone:
        30,000 at x1, 300,000 at x10. Whoever lands on the jackpot takes the pot as it
        stands.</small>
      </div>
    </div>
  </div>
</div>
<div class="card conv" id=convCard hidden>
  <div class=lab>Exchange logos for BITS</div>
  <p class=hint style="margin:6px 0 12px">Logos you have won and have not been handed yet can
  be turned into BITS here, at the rate beside each one. The exchange is final: those logos
  leave your prize list and the BITS join your balance straight away.</p>
  <div id=convRows></div>
</div>
<details class="card oddsbox" id=oddsBox open>
  <summary><span class=lab id=oddsTitle></span><span class=more>hide</span></summary>
  <ol id=oddsList></ol>
</details>
<div class="card" style="margin-top:18px">%s</div>
<div class=card style="margin-top:20px"><div class=lab>Your spins</div>
  <table id=log><thead><tr><th>When</th><th>Wheel</th><th>Wager</th><th>Landed</th>
  <th>Cost</th></tr></thead><tbody></tbody></table>
  <p class=hint style="margin-bottom:0">The last 200 spins on all three wheels.
  <b>My stats</b>, top right, has the whole card: every spin and its result, the fragments you
  are holding, what is still owed to you, and your biggest win.</p></div>
<footer>Real Humans \u00b7 Mystery BITS \u00b7 emoji artwork from Twemoji (CC-BY 4.0) \u00b7
  <a href="%s" target=_blank rel=noopener>BITS guide</a></footer>
<script>%s</script>%s%s
""" % (esc(user.display or user.lichess_id), rank_pill, nav, zero,
       f"{payload['available']:,}", delta_line(delta), PIGGY, HOW, esc(BITS_HELP), js,
       STATS_MODAL, MY_STATS_JS)).replace("</body>", banner + "</body>")


def login_page(message="", notice="", wheel=1):
    local_card = """
  <div class=card><div class=lab>Or a local account</div>
    <p class=hint>Use this only if the Lichess button will not work for you. Your name is
    checked against the bank before you can spin, and a local account can never be admin.</p>
    <form method=post action="/auth/local" style="display:grid;gap:10px">
      <input name=username placeholder="Lichess username, no @" required>
      <input name=password type=password placeholder="Password, 8 characters or more"
        required minlength=8>
      <div style="display:flex;gap:8px">
        <button class=primary name=mode value=login>Log in</button>
        <button name=mode value=register>Register</button></div>
    </form></div>""" if ALLOW_LOCAL else """
  <div class=card><div class=lab>Three wheels</div>
    <p class=hint>Wheel I costs 300 BITS a spin. Wheel II costs 3,000 and opens after 100
    finished spins on Wheel I. Wheel III costs 30,000, has no wager, and opens after 1,000
    finished spins on Wheel II.</p>
    <p class=hint>Your BITS come from the Real Humans BITS Bank. The figure a player sees is
    what the bank said last time the admin updated it, plus or minus everything they have
    done since.</p></div>"""
    top = ('<div class=err>%s</div>' % esc(message)) if message else ""
    low = ('<div class=hint>%s</div>' % esc(notice)) if notice else ""
    return page("""
<header class=top><div class=brand>Real Humans \u00b7 <b>Realm</b></div></header>
%s
<div class=stage>
  <div class=card><div class=lab>Sign in</div>
    <h2 style="font-family:Georgia,serif;margin:8px 0 6px">Log in with Lichess</h2>
    <p class=hint>One click. This site never sees your Lichess password; Lichess only tells it
    your name.</p>
    <p><a class=btn href="/auth/lichess">Continue with Lichess \u2192</a></p>%s</div>
  <div class=card></div>
  %s
</div>
<footer>Spending BITS are tentative until the admin updates the BITS Bank.</footer>
""" % (top, low, local_card), wheel=wheel)


def state_of(db, user):
    delta = delta_for(db, user.id, user.applied_through or 0)
    return {"bank": int(user.bank_bits or 0), "delta": delta,
            "available": int(user.bank_bits or 0) + delta,
            "multiple": can_wager_multiple(user.bank_rank, 1),
            "rank": user.bank_rank or "", "rank_name": rank_of(user.bank_rank),
            "free": free_state_all(db, user), "jackpot": jackpot_value(db)}

# --------------------------------------------------------------------------- admin
def emoji_of(label):
    for wheel in (WHEEL_1, WHEEL_2, WHEEL_3):
        for slice_ in wheel:
            if slice_["label"] == label:
                return slice_["emoji"]
    return ""


FRAG_NAMES = {"frag_x2": "x2 Fragment", "frag_x3": "x3 Fragment", "frag_x5": "x5 Fragment",
              "frag_x10": "x10 Fragment", "frag_x20": "x20 Fragment"}


def item_name(key):
    return (ITEMS.get(key) or {}).get("name") or FRAG_NAMES.get(key) or key


def item_emoji(key):
    """One emoji per thing, everywhere: a fragment wears the mark of the booster it builds."""
    if key in FRAGMENTS:
        return (ITEMS.get(FRAGMENTS[key]) or {}).get("emoji", "")
    return (ITEMS.get(key) or {}).get("emoji", "")


def last_spin_of(db):
    """The newest spin of every player, in one round trip."""
    latest = (select(Spin.user_id, func.max(Spin.created_at).label("when_"))
              .group_by(Spin.user_id).subquery())
    q = (select(Spin).join(latest, and_(Spin.user_id == latest.c.user_id,
                                        Spin.created_at == latest.c.when_)))
    return {s.user_id: s for s in db.execute(q).scalars()}


def admin_rows(db):
    bank = {row["id"]: row for row in bank_rows_list(db)}
    left = dict(db.execute(select(Spin.user_id, func.count(Spin.id))
                           .where(Spin.status == "forfeited")
                           .group_by(Spin.user_id)).all())
    newest = last_spin_of(db)
    now = utcnow()
    out = []
    for u in db.query(User).order_by(User.id).all():
        delta = delta_for(db, u.id, u.applied_through or 0)
        cnt, staked = db.execute(select(func.count(Spin.id), func.coalesce(func.sum(Spin.cost), 0))
                                 .where(Spin.user_id == u.id)).one()
        counts = wheel_counts(db, u.id)
        have = unlocked_wheels(db, u, counts)
        spin = newest.get(u.id)
        row = bank.get(name_key(u.lichess_id)) or {}
        out.append({"id": u.id, "display": u.display or u.lichess_id, "rank": u.bank_rank or "",
                    "title": row.get("title", "") or "",
                    "rank_ord": rank_ordinal(u.bank_rank, row.get("title", "")),
                    "bank": int(u.bank_bits or 0), "delta": delta,
                    "available": int(u.bank_bits or 0) + delta, "spins": int(cnt or 0),
                    "staked": int(staked or 0),
                    "counts": counts, "wheels": sorted(have),
                    "in_bank": bool(row), "forfeits": int(left.get(u.id, 0)),
                    "last_wheel": int(spin.wheel or 1) if spin else 0,
                    "last_label": (spin.label or "") if spin else "",
                    "last_emoji": emoji_of(spin.label) if spin else "",
                    "last_status": (spin.status or "") if spin else "",
                    "last_at": _aware(spin.created_at).isoformat() if spin and spin.created_at else "",
                    "last_seen": seen_iso(u), "active": is_active(u, now)})
    return out


def prizes_since(db):
    """Prizes are an obligation only until they have been handed out. 'Mark applied'
    stamps the moment, and that stamp is what empties the list. Fragments are never on
    that list, so pressing the button cannot take one away."""
    raw = meta_get(db, "prizes_applied_at", "")
    try:
        return _aware(dt.datetime.fromisoformat(raw)) if raw else None
    except ValueError:
        return None


def award_totals(db, user_id=None, since=None) -> dict:
    """key -> count, summed over awards that are still owed."""
    q = select(Award.user_id, Award.key, func.sum(Award.qty)).where(Award.qty > 0)
    if user_id is not None:
        q = q.where(Award.user_id == user_id)
    if since is not None:
        q = q.where(Award.created_at > since)
    q = q.group_by(Award.user_id, Award.key)
    out = {}
    for uid, key, qty in db.execute(q):
        out.setdefault(uid, {})[key] = out.setdefault(uid, {}).get(key, 0) + int(qty or 0)
    return out


def prize_rows(db):
    """Everything the admin still has to hand out, per player and per item."""
    since = prizes_since(db)
    totals = award_totals(db, since=since)
    if not totals:
        return []
    names = {u.id: (u.display or u.lichess_id) for u in db.query(User).all()}
    out = []
    for uid, items in totals.items():
        for key, qty in items.items():
            if qty <= 0:
                continue
            out.append({"display": names.get(uid, "?"), "key": key, "name": item_name(key),
                        "emoji": item_emoji(key), "qty": qty})
    out.sort(key=lambda r: (name_key(r["display"]), PRIZE_KEYS.index(r["key"])
                            if r["key"] in PRIZE_KEYS else 99))
    return out


VIEW_COOKIE = "bs_view"


def view_as_player(request) -> bool:
    """The admin is walking round the site as an ordinary player."""
    return (request.cookies.get(VIEW_COOKIE) or "") == "player"


def real_admin(request, db):
    """The admin, whatever the cookie says. Only the toggle itself uses this."""
    user = current_user(request, db)
    if is_admin(user):
        return user
    if ADMIN_KEY and hmac.compare_digest(request.headers.get("x-admin-key", ""), ADMIN_KEY):
        return user
    return None


def admin_guard(request, db):
    """Admin rights for now. While the admin is in player view there are none, which is
    the whole point: every page has to behave exactly as it does for a player."""
    if view_as_player(request):
        return None
    return real_admin(request, db)


def view_banner(request) -> str:
    if not view_as_player(request):
        return ""
    return ('<div class=viewbar><b>Player view</b><span>Everything here is what a player '
            'sees.</span><form method=post action="/admin/view">'
            '<input type=hidden name=next value="%s">'
            '<button class=primary type=submit>Back to admin</button></form></div>'
            % esc(request.url.path))


def safe_next(raw, fallback="/") -> str:
    """Only ever bounce back inside this site."""
    raw = str(raw or "").strip()
    if not raw.startswith("/") or raw.startswith("//"):
        return fallback
    return raw


PLAYER_COLS = [("Player", "text"), ("Rank", "num"), ("Bank", "num"), ("Delta", "num"),
               ("Available", "num"), ("Spins", "num"), ("Last Spin", "time"),
               ("Account", "num")]

PRIZE_COLS = [("Player", "text"), ("Prize", "text"), ("Owed", "num")]

SORT_JS = r"""
/* ---- sorting, for any table with data-col / data-type headings. First click puts the
   biggest number on top; the second click turns it round; a third starts again. */
function makeSortable(tbl, storageKey) {
  if (!tbl) return;
  var body = tbl.tBodies[0];
  var order = {col: -1, asc: false};
  function value(tr, col, type) {
    var cell = tr.cells[col];
    var raw = cell ? cell.getAttribute('data-v') : '';
    if (raw === null) raw = '';
    return (type === 'num') ? Number(raw || 0) : String(raw);
  }
  function apply(th, asc) {
    var col = Number(th.getAttribute('data-col'));
    var type = th.getAttribute('data-type') || 'text';
    var rows = Array.prototype.slice.call(body.rows).filter(function(r){ return !r.dataset.fixed; });
    rows.sort(function(a, b) {
      var x = value(a, col, type), y = value(b, col, type);
      var cmp = (type === 'num') ? (x - y)
        : String(x).localeCompare(String(y), 'en', {numeric: true, sensitivity: 'base'});
      if (cmp === 0) return 0;
      return asc ? cmp : -cmp;
    });
    rows.forEach(function(r) { body.appendChild(r); });
    tbl.querySelectorAll('th.sortable').forEach(function(o) {
      var on = (o === th);
      o.classList.toggle('on', on);
      var arrow = o.querySelector('.arrow');
      if (arrow) arrow.textContent = on ? (asc ? '\u25B2' : '\u25BC') : '\u21C5';
    });
    order = {col: col, asc: asc};
    try { localStorage.setItem(storageKey, JSON.stringify(order)); } catch (e) {}
  }
  tbl.querySelectorAll('th.sortable').forEach(function(th) {
    th.addEventListener('click', function() {
      var col = Number(th.getAttribute('data-col'));
      apply(th, (order.col === col) ? !order.asc : false);
    });
  });
  try {
    var saved = JSON.parse(localStorage.getItem(storageKey) || 'null');
    if (saved && saved.col >= 0) {
      var th = tbl.querySelector('th.sortable[data-col="' + saved.col + '"]');
      if (th) apply(th, !!saved.asc);
    }
  } catch (e) {}
}
"""


def admin_page(rows, prizes, meta):
    def row_html(r):
        last = ""
        if r.get("last_at"):
            what = (r["last_emoji"] + " " + r["last_label"]).strip() or r["last_status"]
            last = ('<span class=lastspin>%s%s<span class=ago title="%s">%s</span></span>'
                    % (wheel_badge(r["last_wheel"]), esc(what), esc(nicetime(r["last_at"])),
                       esc(ago(r["last_at"]))))
        else:
            last = '<span class=hint>never</span>'
        seat = "".join(
            '<span class="wtab%s" title="Wheel %s">%s</span>'
            % ("" if w in r["wheels"] else " off", WHEELS[w]["numeral"], WHEELS[w]["numeral"])
            for w in (1, 2, 3)) if r["wheels"] else ""
        return (
            "<tr class=prow data-uid=\"%d\" title=\"Click for this player's spins and assets\">"
            "<td data-v=\"%s\"><span class=who><span class=\"dot%s\" title=\"%s\"></span>@%s"
            "</span>%s%s</td>"
            "<td data-v=\"%d\" title=\"%s\">%s</td>"
            "<td class=mono data-v=\"%d\">%s</td>"
            "<td class=mono data-v=\"%d\">%s</td>"
            "<td class=mono data-v=\"%d\">%s</td>"
            "<td class=mono data-v=\"%d\">%s</td>"
            "<td data-v=\"%s\">%s</td>"
            "<td data-v=\"%d\">%s</td></tr>"
            % (r["id"],
               esc(str(r["display"]).lower()),
               " live" if r.get("active") else "",
               "on the page now" if r.get("active") else "not on the page",
               esc(r["display"]),
               (' <span class="pill no">\U0001F621 %d</span>' % r["forfeits"]) if r["forfeits"] else "",
               seat,
               r["rank_ord"], esc((r["rank"] or "") + (" \u00b7 " + r["title"] if r["title"] else "")),
               esc(r["rank"] or "-"),
               r["bank"], f"{r['bank']:,}",
               r["delta"], f"{r['delta']:+,}",
               r["available"], f"{r['available']:,}",
               r["spins"], r["spins"],
               esc(r.get("last_at") or ""), last,
               1 if r["in_bank"] else 0,
               '<span class="pill ok">in bank</span>' if r["in_bank"] else
               '<span class="pill no">not in bank</span>'))

    body = "".join(row_html(r) for r in rows)
    prize_body = "".join(
        "<tr><td data-v=\"%s\">@%s</td><td data-v=\"%s\">%s %s</td>"
        "<td class=mono data-v=\"%d\">%s</td></tr>"
        % (esc(str(p["display"]).lower()), esc(p["display"]),
           esc(p["name"].lower()), p["emoji"], esc(p["name"]), p["qty"], f"{p['qty']:,}")
        for p in prizes)
    if not prize_body:
        prize_body = ('<tr data-fixed=1><td colspan=3 class=hint style="padding:14px 6px">'
                      'Nothing owed right now.</td></tr>')
    player_head = "".join(
        '<th class=sortable data-col="%d" data-type="%s"><button type=button>%s'
        '<span class=arrow>\u21C5</span></button></th>' % (i, kind, esc(label))
        for i, (label, kind) in enumerate(PLAYER_COLS))
    prize_head = "".join(
        '<th class=sortable data-col="%d" data-type="%s"><button type=button>%s'
        '<span class=arrow>\u21C5</span></button></th>' % (i, kind, esc(label))
        for i, (label, kind) in enumerate(PRIZE_COLS))
    cleared = nicetime(meta.get("prizes_since") or "")
    cleared_note = ("Cleared " + cleared + "." if cleared else
                    "Nothing cleared yet, so this is everything ever won.")
    unlock_btn = ("Every wheel is open for you." if meta.get("me_unlocked")
                  else '<form method=post action="/admin/unlock" style="display:inline">'
                       '<button>Unlock all wheels for me</button></form>')
    return page("""
<header class=top><div class=brand>Real Humans \u00b7 <b>admin</b></div>
<div class=spacer></div><span class=pill>%s players in the bank</span>
<span class=pill>read %s</span><button class="btn" id=mystats type=button>My stats</button>
<a class=btn href="/">Realm</a><a class=btn href="/quests">Palace</a>
<form method=post action="/admin/view" style="display:inline">
  <input type=hidden name=next value="/">
  <button class="btn" type=submit>View as player</button></form></header>
<div class=card style="margin-bottom:18px">
  <div class=lab>Since your last update</div>
  <p class=hint>Everything you have to do is in one file: <b>Deltas + prizes</b>. Type each
  delta into column H of the sheet (that moves J, and J - P x 1e6 is the spending figure),
  hand out the prizes in the three logo columns and the eight asset columns after them, then
  <b>Sync bank</b> and <b>Mark applied</b>. Nothing is written for you. Mark applied sets both
  lists back to zero, the Deltas file and the prize obligations below. It clears nothing
  else: not a fragment, not a spin record, not a progress bar. Someone marked <i>not in
  bank</i> has no BITS, so they cannot spin yet.</p>
  <form method=post action="/admin/sync" style="display:inline"><button class=primary>Sync bank</button></form>
  <form method=post action="/admin/apply" style="display:inline"
    onsubmit="return confirm('Deltas typed into the sheet and prizes handed out? This clears both lists, the deltas and the prizes. Fragments and the progress bars are left alone.')">
    <button>Mark applied</button></form>
  <a class=btn href="/admin/deltas.csv">Deltas + prizes</a>
  <a class=btn href="/admin/spins.csv">Every spin</a>
  <a class=btn href="/admin/prizes.csv">Prizes only</a>
  <form method=post action="/admin/upload" enctype=multipart/form-data style="margin-top:14px">
    <div class=lab>Or upload the workbook</div>
    <input type=file name=file accept=.xlsx style="margin:8px 0"><button>Upload and sync</button></form>
  <hr style="border:0;border-top:1px solid var(--line);margin:16px 0">
  <div class=lab>Jackpot and testing</div>
  <p class=hint style="margin:6px 0 10px">Wheel III pot: <b>%s BITS</b>. Every paid Wheel III
  spin adds 30,000 to it, whatever the wager was, and the winner takes all of it. Resetting it
  hands nothing to anybody. Unlocking every wheel is for your own account, so you can try
  Wheel II and III without grinding the spins first. It does not open their wagers: those still
  wait for the spins and the rank.</p>
  <form method=post action="/admin/jackpot" style="display:inline"
    onsubmit="return confirm('Set the Wheel III pot back to zero?')"><button>Reset jackpot</button></form>
  %s
</div>
%s
<div class="card" style="margin-bottom:18px"><div class=lab>Prize obligations</div>
  <p class=hint>The three logo prizes and every booster and token won on any wheel, owed since
  the last <b>Mark applied</b>. Fragments are not here on purpose: they are the player's for
  good, and you can see them by clicking the player below. <i>%s</i></p>
  <table id=prizeTbl><thead><tr>%s</tr></thead><tbody>%s</tbody></table></div>
<div class=card><div class=lab>Players</div>
  <p class=hint>Click a heading to sort: the first click puts the biggest number on top, the
  second turns it round. Rank sorts by where the rank sits on the ladder, not by the alphabet.
  A green dot means that player has the page open right now; grey means they do not.
  <span id=liveNote class=hint></span></p>
  <table id=playersTbl><thead><tr>%s</tr></thead><tbody>%s</tbody></table></div>
<footer>Admin is the Lichess account @CC_Prestiged.</footer>
<script>%s</script>
""" % (meta["bank_players"], esc(meta["bank_synced_at"] or "never"), f"{meta['jackpot']:,}",
       unlock_btn, meta["quests"], cleared_note, prize_head, prize_body, player_head, body,
       SORT_JS)
             + STATS_MODAL + ADMIN_PLAYER_JS, wheel=0)   # the admin keeps the old gold accent

# The stats card. One modal, built by one endpoint, shown on both pages: the admin opens it
# from a row of the players table, the player opens it from their own header. Anything the
# admin can see about a player, the player can see about themselves.
STATS_MODAL = """
<style>
.prow{cursor:pointer}
.prow:hover td{background:rgba(255,255,255,.04)}
.wtab{display:inline-block;min-width:18px;text-align:center;font-size:.66rem;
border:1px solid rgba(255,255,255,.22);border-radius:5px;padding:0 3px;margin-left:5px;
color:var(--muted);line-height:1.5}
.wtab.off{opacity:.32}
#pmodal{position:fixed;inset:0;z-index:60;display:none;padding:28px 16px;overflow:auto;
  background:rgba(6,8,13,.86);backdrop-filter:blur(4px)}
#pmodal.on{display:block}
.pm-card{max-width:1000px;margin:0 auto;background:var(--panel);border:1px solid var(--line);
  border-radius:18px;padding:22px}
.pm-head{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:4px}
.pm-name{font-family:Georgia,serif;font-size:1.35rem}
.pm-x{margin-left:auto;padding:6px 13px;border-radius:10px}
.pm-tabs{display:flex;gap:4px;margin:14px 0 0;border-bottom:1px solid var(--line)}
.pm-tabs button{background:none;border:0;border-bottom:2px solid transparent;color:var(--muted);
  font:inherit;font-size:.86rem;letter-spacing:.06em;text-transform:uppercase;
  padding:9px 16px;cursor:pointer;border-radius:8px 8px 0 0}
.pm-tabs button:hover{color:var(--ink);background:rgba(255,255,255,.03)}
.pm-tabs button.on{color:var(--acc);border-bottom-color:var(--acc);background:rgba(255,255,255,.03)}
.pane{display:none;padding-top:4px}
.pane.on{display:block}
.pm-sum{display:grid;grid-template-columns:repeat(auto-fit,minmax(112px,1fr));gap:10px;margin:16px 0}
.pm-sum div{border:1px solid var(--line);border-radius:12px;padding:10px 12px}
.pm-sum span{display:block;font-size:.66rem;letter-spacing:.1em;text-transform:uppercase;
  color:var(--muted)}
.pm-sum b{font-size:1.05rem;font-variant-numeric:tabular-nums}
.pm-sec{margin:18px 0 6px}
.pm-two{display:grid;grid-template-columns:1fr 1fr;gap:18px}
@media(max-width:760px){.pm-two{grid-template-columns:1fr}}
.frag{display:grid;grid-template-columns:24px minmax(0,1fr) auto;gap:8px;align-items:center;
  padding:6px 0;border-bottom:1px solid rgba(255,255,255,.05);font-size:.88rem}
.pips{display:inline-flex;gap:4px;margin-left:8px;vertical-align:middle}
.pips i{width:9px;height:9px;border-radius:50%;background:rgba(255,255,255,.14);
  display:inline-block}
.pips i.on{background:var(--acc);box-shadow:0 0 7px var(--glow)}
.pm-table{max-height:46vh;overflow:auto;border-top:1px solid var(--line)}
.pm-table th{position:sticky;top:0;background:var(--panel);z-index:1}
.pm-bad{color:#fca5a5}
.pm-wheels{display:flex;gap:8px;flex-wrap:wrap;margin-top:6px}
.pm-wheels div{border:1px solid var(--line);border-radius:12px;padding:8px 12px;font-size:.84rem}
.pm-wheels b{color:var(--acc)}
.pm-wheels .off{opacity:.55}
.pm-fold{margin:14px 0 0;border:1px solid var(--line);border-radius:12px;overflow:hidden}
.pm-fold>summary{cursor:pointer;padding:10px 14px;font-size:.72rem;letter-spacing:.14em;
  text-transform:uppercase;color:var(--muted);list-style:none;background:rgba(255,255,255,.02)}
.pm-fold>summary::-webkit-details-marker{display:none}
.pm-fold>summary:hover{color:var(--ink)}
.pm-fold[open]>summary{border-bottom:1px solid var(--line);color:var(--acc)}
.pm-fold>summary:before{content:'\\25B8';display:inline-block;width:14px;color:var(--acc)}
.pm-fold[open]>summary:before{content:'\\25BE'}
.pm-foldbody{padding:10px 14px 12px}
.pm-line{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:10px;align-items:baseline;
  padding:6px 0;border-bottom:1px solid rgba(255,255,255,.05);font-size:.88rem}
.pm-line:last-child{border-bottom:0}
.pm-line b{font-variant-numeric:tabular-nums}
.pm-line i{font-style:normal;color:var(--muted);font-size:.74rem}
.pm-rooms{margin-top:6px;border-top:1px solid var(--line)}
.pm-room{display:grid;grid-template-columns:minmax(0,1fr) repeat(4,auto);gap:10px;
  align-items:baseline;padding:8px 0;border-bottom:1px solid rgba(255,255,255,.06);
  font-size:.87rem}
.pm-room .rn{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pm-room b{font-variant-numeric:tabular-nums;color:var(--ink)}
.pm-room i{font-style:normal;color:var(--muted);font-size:.7rem;letter-spacing:.08em;
  text-transform:uppercase;display:block}
</style>
<div id=pmodal role=dialog aria-modal=true aria-label="Player">
  <div class=pm-card>
    <div class=pm-head>
      <span class=pm-name id=pmName>&mdash;</span>
      <span class=pill id=pmRank></span>
      <span class=pill id=pmTitle></span>
      <button class=pm-x id=pmClose type=button>Close &times;</button>
    </div>
    <div class=pm-tabs id=pmTabs>
      <button type=button data-tab=overall class=on>Overall</button>
      <button type=button data-tab=spins>Spins</button>
      <button type=button data-tab=quests>Quests</button>
    </div>

    <section class="pane on" data-pane=overall>
      <div class=pm-sum id=pmSum></div>
      <div class=pm-two>
        <div>
          <div class="lab pm-sec">From the wheels</div>
          <div id=pmWorldSpins></div>
        </div>
        <div>
          <div class="lab pm-sec">From the palace</div>
          <div id=pmWorldQuests></div>
        </div>
      </div>
      <p class=hint style="margin:10px 0 0">Overall adds those two columns and nothing else. Three
      fragments of a kind make the Booster on their own, in whichever world opened that kind.</p>
      <div class=pm-two>
        <div>
          <div class="lab pm-sec">Owed to you</div>
          <div id=pmOwed></div>
        </div>
        <div>
          <div class="lab pm-sec">Won in total</div>
          <div id=pmEver class=hint></div>
        </div>
      </div>
    </section>

    <section class=pane data-pane=spins>
      <div class="lab pm-sec">Wheels</div>
      <div class=pm-wheels id=pmWheels></div>
      <div class=pm-sum id=pmSpinSum></div>
      <div class="lab pm-sec">What the wheels have handed over</div>
      <div id=pmSpinAssets></div>
      <div class=pm-table>
        <table>
          <thead><tr><th>When</th><th>Wheel</th><th>Wager</th><th>Landed</th><th>Status</th>
            <th>Cost</th><th>Paid / owed</th></tr></thead>
          <tbody id=pmBody></tbody>
        </table>
      </div>
    </section>

    <section class=pane data-pane=quests>
      <div class=pm-sum id=pmQuestSum></div>

      <details class=pm-fold open>
        <summary>Where the BITS came from</summary>
        <div class=pm-foldbody id=pmSources></div>
      </details>

      <details class=pm-fold>
        <summary>Boosters, fragments and tokens</summary>
        <div class=pm-foldbody id=pmAssets></div>
      </details>

      <details class=pm-fold open>
        <summary>The seven rooms</summary>
        <div class=pm-rooms id=pmRooms></div>
      </details>

      <details class=pm-fold>
        <summary>The pass, level by level</summary>
        <div class=pm-foldbody id=pmPass></div>
      </details>
    </section>
  </div>
</div>
<script>
(function(){
  var pm = document.getElementById('pmodal');
  function esc(v){
    return String(v == null ? '' : v).replace(/[&<>"]/g, function(c){
      return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];
    });
  }
  function money(n){ return Number(n || 0).toLocaleString(); }
  function badge(w){
    return '<span class="wtag w' + w + '">' + ['', 'I', 'II', 'III'][w || 1] + '</span>';
  }
  function list(box, pairs, empty){
    if (!pairs.length) { box.innerHTML = '<div class=hint>' + empty + '</div>'; return; }
    box.innerHTML = pairs.map(function(p){
      return '<div class=frag><span>' + p[0] + '</span><b>' + esc(p[1]) + '</b>' +
        '<span class=mono>' + money(p[2]) + '</span></div>';
    }).join('');
  }
  function boxes(box, pairs){
    box.innerHTML = pairs.map(function(p){
      return '<div><span>' + p[0] + '</span><b>' + p[1] + '</b></div>';
    }).join('');
  }
  function lines(box, rows, empty){
    if (!rows || !rows.length) { box.innerHTML = '<div class=hint>' + (empty || 'Nothing yet.') +
      '</div>'; return; }
    box.innerHTML = rows.map(function(r){
      return '<div class=pm-line><span>' + r[0] + (r[2] ? ' ' + r[2] : '') + '</span>' +
        '<b>' + r[1] + '</b></div>';
    }).join('');
  }
  /* one world's shelf: its BITS, then every Booster and token, then its loose fragments */
  function worldRows(w){
    var rows = [['BITS paid', money(w.bits), '']];
    (w.items || []).forEach(function(a){
      rows.push(['<span class=mono>' + a.emoji + '</span> ' + esc(a.name), money(a.qty),
                 'in hand']);
    });
    (w.fragments || []).forEach(function(f){
      var pips = '';
      for (var i = 0; i < 3; i++) pips += '<i class="' + (i < f.parts ? 'on' : '') + '"></i>';
      rows.push(['<span class=mono>' + f.emoji + '</span> ' + esc(f.name), money(f.qty) + ' / 3',
                 '<span class=pips>' + pips + '</span>']);
    });
    return rows;
  }
  function tab(name){
    document.querySelectorAll('#pmTabs button').forEach(function(b){
      b.classList.toggle('on', b.getAttribute('data-tab') === name);
    });
    document.querySelectorAll('#pmodal .pane').forEach(function(p){
      p.classList.toggle('on', p.getAttribute('data-pane') === name);
    });
  }
  document.querySelectorAll('#pmTabs button').forEach(function(b){
    b.addEventListener('click', function(){ tab(b.getAttribute('data-tab')); });
  });

  async function open(url, which){
    var r = await fetch(url, {cache: 'no-store'});
    if (!r.ok) { alert('Could not load those stats.'); return; }
    var d = await r.json(), s = d.summary, q = d.quests || {};
    document.getElementById('pmName').textContent = '@' + d.display;
    document.getElementById('pmRank').textContent = d.rank || 'no rank';
    document.getElementById('pmTitle').textContent = d.title || 'no title';

    /* ---- overall: the two worlds, added up and nothing more ---- */
    var w = d.worlds || {}, ws = w.spins || {}, wq = w.quests || {};
    boxes(document.getElementById('pmSum'), [
      ['BITS, both worlds', money((ws.bits || 0) + (wq.bits || 0))],
      ['From the wheels', money(ws.bits)],
      ['From the palace', money(wq.bits)],
      ['Boosters &amp; tokens', money((ws.item_qty || 0) + (wq.item_qty || 0))],
      ['Fragments', money((ws.frag_qty || 0) + (wq.frag_qty || 0))],
      ['Spins', money(s.spins)],
      ['Quests claimed', money(q.claimed)],
      ['Pass level', money(q.level) + ' / ' + money(q.pass_levels)],
      ['In the bank', money(d.bank)],
      ['Available now', money(d.delta)]
    ]);
    lines(document.getElementById('pmWorldSpins'), worldRows(ws), 'Nothing from the wheels yet.');
    lines(document.getElementById('pmWorldQuests'), worldRows(wq), 'Nothing from the palace yet.');

    list(document.getElementById('pmOwed'),
         d.owed.map(function(o){ return [o.emoji, o.name, o.qty]; }),
         'Nothing owed right now.');
    document.getElementById('pmEver').innerHTML = d.ever.length
      ? d.ever.map(function(o){ return o.emoji + ' ' + esc(o.name) + ' \u00d7 ' + money(o.qty); })
          .join(' \u00b7 ')
      : 'Nothing ever won.';

    /* ---- spins ---- */
    document.getElementById('pmWheels').innerHTML = d.progress.map(function(p){
      var open = p.unlocked;
      return '<div class="' + (open ? '' : 'off') + '">' + p.numeral + ' \u00b7 ' + p.name +
        '<br><b>' + (open ? 'open' : 'locked') + '</b> \u00b7 ' +
        money(p.have) + ' / ' + money(p.need) + ' ' + p.unit + '</div>';
    }).join('');
    boxes(document.getElementById('pmSpinSum'), [
      ['Collected', money(s.collected)], ['Left early', money(s.forfeited)],
      ['Staked', money(s.staked)], ['Paid back', money(s.won)],
      ['Net', money(s.won - s.staked)], ['Biggest win', money(s.best)]
    ]);
    lines(document.getElementById('pmSpinAssets'), worldRows(ws),
          'Nothing from the wheels yet.');
    document.getElementById('pmBody').innerHTML = d.spins.map(function(x){
      var wtag = badge(x.wheel);
      var what;
      if (x.status === 'settled') {
        what = x.emoji + ' ' + esc(x.label);
        if (x.kind === 'item') what += ' &times; ' + money(x.prize_qty) + (x.note ? ' (' + esc(x.note) + ')' : '');
        if (x.kind === 'free') what += ' &rarr; ' + money(x.prize_qty) + ' free';
      } else if (x.status === 'forfeited') {
        what = '\U0001F621 left';
      } else {
        what = 'still turning';
      }
      var paid = x.status === 'settled'
        ? (x.kind === 'item' || x.kind === 'free' ? money(x.prize_qty) + ' prize'
           : '+' + money(x.payout))
        : '&mdash;';
      return '<tr><td class=mono>' + new Date(x.when).toLocaleString() + '</td>' +
        '<td>' + wtag + '</td><td class=mono>x' + money(x.wager) + (x.free ? ' free' : '') + '</td>' +
        '<td>' + what + '</td>' +
        '<td' + (x.status === 'forfeited' ? ' class=pm-bad' : '') + '>' + esc(x.status) + '</td>' +
        '<td class=mono>' + (x.cost ? '-' + money(x.cost) : 'free') + '</td>' +
        '<td class=mono>' + paid + '</td></tr>';
    }).join('') || '<tr><td colspan=7 class=hint>No spins yet.</td></tr>';

    /* ---- quests: what was earned, from where, and what is in hand ---- */
    boxes(document.getElementById('pmQuestSum'), [
      ['Tier', money(q.tier) + ' \u00b7 ' + esc(q.tier_name || '')],
      ['XP', money(q.xp) + ' / ' + money(q.pass_total)],
      ['Pass level', money(q.level) + ' / ' + money(q.pass_levels)],
      ['Quests claimed', money(q.claimed)],
      ['BITS from quests', money(q.bits_quests)],
      ['BITS from the pass', money(q.bits_pass)],
      ['Ready to claim', money(q.open)],
      ['Boosters &amp; tokens', money(wq.item_qty || 0)],
      ['Fragments', money(wq.frag_qty || 0)]
    ]);
    lines(document.getElementById('pmSources'), [
      ['Quests handed in', money(q.bits_quests) + ' BITS', money(q.claimed) + ' claimed'],
      ['XP Pass', money(q.bits_pass) + ' BITS', money(q.pass_done) + ' of ' +
        money(q.pass_levels) + ' levels'],
      ['Everything', money(q.bits_all) + ' BITS', 'at your tier today']
    ]);
    var assets = (wq.items || []).map(function(a){
      return ['<span class=mono>' + a.emoji + '</span> ' + esc(a.name), money(a.qty) + ' in hand',
              ''];
    }).concat((wq.fragments || []).map(function(f){
      var pips = '';
      for (var i = 0; i < 3; i++) pips += '<i class="' + (i < f.parts ? 'on' : '') + '"></i>';
      return ['<span class=mono>' + f.emoji + '</span> ' + esc(f.name),
              money(f.qty) + ' \u00b7 ' + money(f.boosters) + ' Booster' +
              (f.boosters === 1 ? '' : 's'),
              '<span class=pips>' + pips + '</span>'];
    }));
    lines(document.getElementById('pmAssets'), assets,
          'Nothing from the palace yet. Three fragments of a kind make a Booster.');
    document.getElementById('pmRooms').innerHTML = (q.rooms || []).map(function(r){
      return '<div class=pm-room><span class=rn>' + esc(r.name) + '</span>' +
        '<span><b>' + money(r.points) + '</b><i>points</i></span>' +
        '<span><b>' + money(r.count) + '</b><i>' + r.unit_plural + '</i></span>' +
        '<span><b>' + money(r.claimed) + ' / ' + money(r.available) + '</b><i>claimed</i></span>' +
        '<span><b>' + money(r.open) + '</b><i>ready</i></span></div>';
    }).join('') || '<div class=hint>No rooms.</div>';
    var nx = q.next || {};
    lines(document.getElementById('pmPass'), [
      ['Levels taken', money(q.pass_done) + ' / ' + money(q.pass_levels),
       money(q.bits_pass) + ' BITS so far'],
      ['Next level', money(nx.level) + ' \u00b7 ' + money(nx.xp) + ' XP',
       nx.open ? 'open now' : money(Math.max(0, nx.xp - q.xp)) + ' XP to go'],
      ['It pays', money(nx.bits) + ' BITS at tier ' + money(q.tier),
       (nx.items || []).map(function(i){ return i.emoji + ' ' + esc(i.name); }).join(' \u00b7 ')]
    ]);

    pm.classList.add('on');
    tab(which || 'overall');
  }
  document.getElementById('pmClose').addEventListener('click', function(){ pm.classList.remove('on'); });
  pm.addEventListener('click', function(e){ if (e.target === pm) pm.classList.remove('on'); });
  document.addEventListener('keydown', function(e){ if (e.key === 'Escape') pm.classList.remove('on'); });
  window.rhStats = { open: open };
})();
</script>
"""


# What only the admin page does with that modal: a row opens it, the two tables keep their
# sort, and the online dots are refreshed in place. Kept apart so the player page cannot
# inherit a single admin route or a table that is not on it.
ADMIN_PLAYER_JS = """
<script>
(function(){
  function mine(){
    var b = document.getElementById('mystats');
    if (b) b.addEventListener('click', function(){ window.rhStats.open('/me/stats.json'); });
  }
  mine();
  document.querySelectorAll('tr.prow').forEach(function(tr){
    tr.addEventListener('click', function(){ window.rhStats.open('/admin/player/' + tr.dataset.uid + '.json'); });
  });
  makeSortable(document.getElementById('playersTbl'), 'bs_admin_sort');
  makeSortable(document.getElementById('prizeTbl'), 'bs_prize_sort');

  /* ---- who is on the page: a green dot that pulses, updated in place so the order holds */
  (function(){
    var note = document.getElementById('liveNote');
    function tick(){
      fetch('/admin/live.json', {cache: 'no-store'}).then(function(r){
        return r.ok ? r.json() : null;
      }).then(function(d){
        if (!d) return;
        var count = 0;
        document.querySelectorAll('tr.prow').forEach(function(tr){
          var info = d.players[tr.getAttribute('data-uid')] || {};
          var dot = tr.querySelector('.dot');
          if (!dot) return;
          var live = !!info.active;
          if (live) count++;
          dot.classList.toggle('live', live);
          dot.title = live ? 'on the page now' :
            (info.seen_ago ? ('last seen ' + info.seen_ago) : 'has not opened the page yet');
        });
        if (note) note.textContent = count
          ? ('\u00b7 ' + count + ' on the page right now \u00b7 updated ' + new Date().toLocaleTimeString())
          : ('\u00b7 nobody has the page open \u00b7 updated ' + new Date().toLocaleTimeString());
      }).catch(function(){});
    }
    setInterval(tick, 15000);
    tick();
  })();
})();
</script>
"""

# What the player page adds to that modal: one button, and its own address. It never sees
# /admin/player/, so this page cannot be asked for somebody else's card.
MY_STATS_JS = """
<script>
(function(){
  var b = document.getElementById('mystats');
  if (b) b.addEventListener('click', function(){ window.rhStats.open('/me/stats.json'); });
})();
</script>
"""


# ===================================================================================== quests
# Seven rooms, seven tiers, six quests a tier and one monument per room.
#
# The unit of a quest is points, the score Lichess shows for a battle. Nothing here looks at an
# opponent, a rating or a win rate: a quest asks what you scored, on how many days, and how
# often in a row, so nobody can sandbag or farm a weak field to finish one. That is also why
# the thresholds are multiples of each room's own pace (what a regular member actually scores
# there) rather than one number for all seven rooms.
QUEST_ROOMS = [
    {"key": "ultra", "name": "Ultrabullet Tower", "unit": "day", "pace": 25, "ceiling": 250,
     "match": ("ultra",),
     "blurb": "Fifteen minutes of reflexes. The tower pays points faster than anywhere else."},
    {"key": "rl", "name": "Rapid League Atrium", "unit": "battle", "pace": 15, "ceiling": 90,
     "match": ("rapid league",),
     "blurb": "The numbered league editions, one hall at a time."},
    {"key": "bundes", "name": "Bundesliga Bastion", "unit": "battle", "pace": 12, "ceiling": 80,
     "match": ("bundesliga", "lichess liga"),
     "blurb": "League fixtures, one match day at a time."},
    {"key": "lmao", "name": "LMAO Pavilion", "unit": "day", "pace": 12, "ceiling": 300,
     "match": ("lmao",),
     "blurb": "Day and night, every day. The oldest habit in the team."},
    {"key": "gp", "name": "Gates of GP", "unit": "day", "pace": 10, "ceiling": 200,
     "match": ("gp chess", "grand prix"),
     "blurb": "Grand Prix days and nights, behind the old gates."},
    {"key": "rapid8", "name": "Realm of Rapid 8+0", "unit": "day", "pace": 12, "ceiling": 200,
     "match": ("rapid 8+0", "8+0"),
     "blurb": "Eight and zero, the long grind."},
    {"key": "frcc", "name": "FRC Fortress", "unit": "battle", "pace": 12, "ceiling": 70,
     "match": ("frcc",),
     "blurb": "The club nights, held in the fortress."},
]
QUEST_ROOM_KEYS = [r["key"] for r in QUEST_ROOMS]
QUEST_ROOM = {r["key"]: r for r in QUEST_ROOMS}
QUEST_TEAM = env("BS_TEAM_ID", "real-humans")
LICHESS_API = "https://lichess.org/api"

# From the hierarchical title in the BITS Bank (column L). Patriarch and Ancestor sit between
# Elder and Immortal Disciple on the ladder, so they ride with Elder; anything the sheet does
# not recognise is tier 1, which never unlocks anything above the bottom.
QUEST_TIERS = [
    {"t": 1, "name": "Aspirant", "long": "Aspirant, Outer and Inner Member", "from": 0, "to": 2},
    {"t": 2, "name": "Core Member", "long": "Core Member and Steward", "from": 3, "to": 4},
    {"t": 3, "name": "Manager", "long": "Manager and Grand Manager", "from": 5, "to": 5},
    {"t": 4, "name": "Leader", "long": "Leader", "from": 6, "to": 6},
    {"t": 5, "name": "Elder", "long": "Elder, Patriarch and Ancestor", "from": 7, "to": 9},
    {"t": 6, "name": "Immortal Disciple", "long": "Immortal Disciple", "from": 10, "to": 10},
    {"t": 7, "name": "Heavenly Guardian", "long": "Heavenly Guardian and above",
     "from": 11, "to": 99},
]
QUEST_TIER_NAME = {b["t"]: b["name"] for b in QUEST_TIERS}

# --------------------------------------------------------------------------------- the clock
# Every quest runs on a clock, and the seven cards of a tier are the seven clocks, shortest on
# the left. The boundaries are UTC, which is the only midnight a team spread across Europe can
# agree on. The three-day clock counts from a fixed Monday so that two players are never inside
# different three-day blocks, and the seasons turn on the first of March, June, September and
# December rather than at the equinox: a calendar month is something a player can look up.
PERIODS = [
    {"key": "daily", "name": "Daily", "xp": 25, "base": 80},
    {"key": "tridaily", "name": "Three days", "xp": 50, "base": 210},
    {"key": "weekly", "name": "Weekly", "xp": 100, "base": 560},
    {"key": "monthly", "name": "Monthly", "xp": 180, "base": 1450},
    {"key": "seasonal", "name": "Seasonal", "xp": 320, "base": 3600},
    {"key": "yearly", "name": "Yearly", "xp": 600, "base": 18500},
    {"key": "perm", "name": "Permanent", "xp": 1000, "base": 45000},
]
PERIOD = {p["key"]: p for p in PERIODS}
PERIOD_INDEX = {p["key"]: i for i, p in enumerate(PERIODS)}
# How many days a window holds. Permanent is not a window: it is everything that ever happened.
WINDOW_DAYS = {"daily": 1, "tridaily": 3, "weekly": 7, "monthly": 30,
               "seasonal": 91, "yearly": 365, "perm": 0}
TRIDAY_EPOCH = dt.date(2024, 1, 1)      # a Monday, so the three-day blocks never drift
SEASON_MONTHS = (3, 6, 9, 12)


def _midnight(day) -> dt.datetime:
    return dt.datetime(day.year, day.month, day.day, tzinfo=dt.timezone.utc)


def _add_months(day, months):
    month = day.month - 1 + months
    year = day.year + month // 12
    return dt.date(year, month % 12 + 1, 1)


def _season_start(day) -> dt.date:
    """The 1st of March, June, September or December that opened the season we are in."""
    back = (day.month - SEASON_MONTHS[0]) // 3
    return _add_months(dt.date(day.year, SEASON_MONTHS[0], 1), 3 * back)


def period_window(period, now=None) -> dict:
    """Where we are in one period: when it opened, when it turns over, and a name for it.

    The name is the ISO date it opened, which is what the site seeds a quest's numbers from and
    what a claim is filed under, so a claim from last week can never answer this week's quest.
    """
    if period == "perm":
        return {"period": period, "start": None, "end": None, "id": "perm"}
    day = _aware(now or utcnow()).date()
    if period == "daily":
        start = _midnight(day)
        end = start + dt.timedelta(days=1)
    elif period == "tridaily":
        start = _midnight(day) - dt.timedelta(days=(day - TRIDAY_EPOCH).days % 3)
        end = start + dt.timedelta(days=3)
    elif period == "weekly":
        start = _midnight(day) - dt.timedelta(days=day.weekday())      # Monday
        end = start + dt.timedelta(days=7)
    elif period == "monthly":
        start = _midnight(day.replace(day=1))
        end = _midnight(_add_months(day.replace(day=1), 1))
    elif period == "seasonal":
        start = _midnight(_season_start(day))
        end = _midnight(_add_months(start.date(), 3))
    else:                                                              # yearly
        start = _midnight(day.replace(month=1, day=1))
        end = _midnight(day.replace(year=day.year + 1, month=1, day=1))
    return {"period": period, "start": start, "end": end, "id": start.date().isoformat()}


def window_left(period, now=None) -> int:
    """Seconds until the window turns over. None for a permanent quest, which never does."""
    win = period_window(period, now)
    if win["end"] is None:
        return None
    return max(0, int((win["end"] - _aware(now or utcnow())).total_seconds()))


def _unit_word(n, daily) -> str:
    if int(n) == 1:
        return "day" if daily else "battle"
    return "days" if daily else "battles"


def _sessions(room_key, period) -> int:
    """How many nights or battles a window can hold.

    A point room runs every day, so a week is seven sessions. A league room plays one fixture a
    week, so a month is four and a season is thirteen - which is why the league's ladder starts
    at the weekly clock instead of the daily one.
    """
    days = WINDOW_DAYS.get(period) or 0
    if not days:
        return 0
    if QUEST_ROOM[room_key]["unit"] == "day":
        return days
    return max(1, int(round(days / 7.0)))


def period_of(room_key, key) -> str:
    """Which clock a quest runs on.

    A room that plays every day has one of each of the seven. A room that plays one fixture a
    week cannot: a daily quest there would be a quest nobody could finish on six days out of
    seven. Those rooms start at the weekly clock, where a week is exactly one fixture, and two
    pairs share a clock because that is how many ways there are to be good at a league night.
    """
    if QUEST_ROOM[room_key]["unit"] == "day":
        return {"peak": "daily", "haul": "tridaily", "count": "weekly", "row": "monthly",
                "seq": "seasonal", "mega": "yearly", "total": "perm"}[key]
    return {"peak": "weekly", "haul": "monthly", "row": "monthly", "count": "seasonal",
            "top": "seasonal", "promo": "seasonal", "carry": "seasonal", "podium": "seasonal",
            "seq": "seasonal", "mega": "yearly", "total": "perm"}[key]


ARCH = [
    {"key": "peak", "pay": 1.0, "xp": 120, "kind": "peak", "name": "Biggest night",
     "line": "score %s points in one battle"},
    {"key": "total", "pay": 1.0, "xp": 150, "kind": "total", "name": "The long haul",
     "line": "score %s points here, all of it counting"},
    {"key": "count", "pay": 1.0, "xp": 180, "kind": "count", "name": "Showing up",
     "line": "score points on %s %s"},
    {"key": "haul", "pay": 1.3, "xp": 250, "kind": "haul", "name": "Unbroken",
     "line": "score %s points %s"},
    {"key": "row", "pay": 1.4, "xp": 300, "kind": "row", "name": "Back to back",
     "line": "%s %s in a row with at least %s points"},
    {"key": "seq", "pay": 2.5, "xp": 600, "kind": "seq", "name": "The climb",
     "line": "score %s points on %s %s in a row"},
]

# A league hands out places rather than points, so its six are its own. The first four are the
# same at every tier; the sixth is the tier's special (see LEAGUE_SPECIAL below).
L_TOP = {"key": "top", "pay": 1.1, "xp": 180, "kind": "top", "name": "First of the team",
         "line": "#1 player in the team battle %s times",
         "line_one": "#1 player in the team battle once"}
L_COUNT = {"key": "count", "pay": 1.0, "xp": 200, "kind": "count", "name": "Turning out",
           "line": "score points in %s %s"}
L_ROW = {"key": "row", "pay": 1.4, "xp": 260, "kind": "row", "name": "Every edition",
         "line": "%s %s in a row with at least %s points"}
L_PROMO = {"key": "promo", "pay": 1.5, "xp": 320, "kind": "promo", "name": "Up",
           "line": "be promoted %s editions in a row",
           "line_one": "be promoted in one edition"}
L_CARRY = {"key": "carry", "pay": 1.6, "xp": 320, "kind": "carry", "name": "Carried down",
           "line": "be #1 in the whole arena %s times on a night the team went down",
           "line_one": "be #1 in the whole arena once, on a night the team went down"}
L_PODIUM = {"key": "podium", "pay": 1.7, "xp": 320, "kind": "podium", "name": "The stage",
            "line": "finish in the top three of the arena %s times"}

# The sixth slot, tier by tier. Promotion is a thing a lower-tier player can do: 1, 2, 3, 4 in a
# row, and no further, because once the team is up among the elite nobody rises four times
# running. The middle tiers take the one hard night that carries a losing team. The top tier
# asks for the arena podium instead, which is the thing a Guardian can still chase.
LEAGUE_SPECIAL = {1: L_PROMO, 2: L_PROMO, 3: L_PROMO, 4: L_PROMO,
                  5: L_CARRY, 6: L_CARRY, 7: L_PODIUM}
# The place thresholds are counts of battles, so they do not lean on the room's pace.
PROMO = [1, 2, 3, 4, 0, 0, 0]        # only the four tiers where rising twice is possible
TOP = [1, 2, 3, 4, 5, 6, 7]          # #1 in the team, out of the season's fixtures
CARRY = [0, 0, 0, 0, 1, 2, 0]        # the middle tiers only, as asked
PODIUM = [0, 0, 0, 0, 0, 0, 3]       # top three of the whole arena
ARCHS_FOR = {room: ARCH for room in QUEST_ROOM_KEYS}
ARCHS_FOR["rl"] = "league"
ARCHS_FOR["bundes"] = "league"

# A run whose scores climb a sequence everyone has heard of. Each room climbs its own, and each
# tier starts further along it, so no two tiers ever ask for the same list and the top of the
# room stays within what the room actually produces.
SEQUENCES = {
    "prime": {"name": "the prime numbers", "wiki": "Prime_number",
              "steps": [2, 3, 5, 7, 11, 13, 17, 19, 23]},
    "tri": {"name": "the triangle numbers", "wiki": "Triangular_number",
            "steps": [1, 3, 6, 10, 15, 21, 28, 36, 45]},
    "square": {"name": "the square numbers", "wiki": "Square_number",
               "steps": [1, 4, 9, 16, 25, 36, 49]},
    "fib": {"name": "the Fibonacci numbers", "wiki": "Fibonacci_sequence",
            "steps": [1, 2, 3, 5, 8, 13, 21, 34, 55]},
    # obscure enough to want the link: the lucky numbers are the ones left after sieving the
    # naturals the way the primes are sieved out of them
    "lucky": {"name": "the lucky numbers", "wiki": "Lucky_number",
              "steps": [1, 3, 7, 9, 13, 15, 21, 25, 31]},
}
# room -> (sequence, where each tier starts in it, how many steps that tier climbs)
ROOM_SEQ = {
    "ultra": ("prime", [0, 0, 1, 1, 2, 2, 3], [3, 4, 4, 5, 5, 6, 6]),
    "lmao": ("tri", [1, 1, 2, 2, 3, 2, 3], [3, 4, 4, 5, 5, 6, 6]),
    "gp": ("square", [0, 0, 0, 1, 1, 2, 0], [2, 3, 4, 4, 5, 5, 7]),
    "rapid8": ("fib", [0, 0, 1, 1, 2, 1, 2], [3, 4, 4, 5, 5, 6, 6]),
    "frcc": ("lucky", [0, 0, 1, 1, 2, 2, 3], [2, 3, 3, 4, 4, 5, 5]),
}
# The monument lost its run of nights: what it asks for is a pile of points built on a
# fixed number of turnouts, and the word "exactly" is there to say the count is the ask.
MEGA_LINE = "score %s+ points on exactly %s %s"



QUEST_NAMES = {
    "ultra": {
        "peak": ["Quick Hands", "Sparks Fly", "Lightning Hour", "A Tower Night",
                 "Storm in a Blink", "Tenth-Second Thunder", "The Tower of Storms"],
        "total": ["Blink Count", "Sparks Banked", "The Fast Ledger", "Stored Lightning",
                  "A Storm Collected", "The Thunder Archive", "All the Lightning There Is"],
        "count": ["First Sprint", "Repeated Sparks", "The Quick Habit", "Tower Regular",
                  "Every Bell Struck", "The Unmissing Hour", "Keeper of Every Hour"],
        "haul": ["Two Fast Nights", "Back Again, Fast", "Unbroken Speed", "The Blink Streak",
                   "Sparks Without Pause", "The Relentless Clock", "The Clock That Never Sleeps"],
        "row": ["Fast Twice", "Speed Held", "The Pace Line", "Quick and Steady",
                "The Tower's Tempo", "Thunder on Schedule", "The Law of the Tower"],
        "seq": ["First Rungs", "Climbing Fast", "The Steep Steps", "Stairs of Sparks",
                "The Ascent", "The Lightning Stair", "The Tower Stairway"],
        "mega": ["Tower Stones", "The Tower's Foot", "Halfway Up", "The Storm Gallery",
                 "The Storm Chamber", "The Tower in Full", "The Tower Above the Sky"],
    },
    "rl": {
        "promo": ["A Step Up", "Up the Marble Stair", "Two Floors Higher", "The Atrium Rises",
                  "The Long Ascent", "The Unbroken Climb", "The Atrium Above the Atrium"],
        "top": ["Best of the Team", "Leading the Line", "The First Name Read Out",
                "The Atrium's Champion", "Always at the Top", "The Marble Champion",
                "The Name on the Dome"],
        "carry": ["A Lone Light", "Down, But First", "The Hall Remembers", "The Night We Fell",
                  "The Last Banner", "A Fall and a Crown", "The Voice in the Empty Hall"],
        "peak": ["League Debut", "Hall Night", "The Marble Round", "A Famous Evening",
                 "The Atrium Roars", "A Night in the Annals", "The Atrium Immortal"],
        "total": ["First Points", "Season's Ledger", "The Edition Tally", "Chandelier Numbers",
                  "The Hall's Memory", "The Long Season", "Every Edition Ever"],
        "mega": ["The Atrium Stone", "Hall Foundations", "The League Monument",
                 "The Great Atrium", "The Atrium Remembered", "The Atrium in Glory",
                 "The Atrium Eternal"],
        "count": ["Turning Out", "At the Table", "The Regular", "Marble Habit", "Every Edition", "The Long Ledger", "The Atrium Diary"],
        "row": ["Two Good Halls", "Held Across Halls", "The Marble Streak", "Three in the Hall", "The Unbroken Season", "Hall After Hall", "The Atrium Run"],
        "podium": ["On the Steps", "The Low Step", "Third of the Hall", "The Marble Podium", "The Second Step", "The Top Step", "The Atrium Stage"],
    },
    "bundes": {
        "promo": ["Off the Wall", "Over the Rampart", "The Gate Opens", "Out of the Bastion",
                  "The Bastion Moves Up", "The March Upward", "The Bastion on the Hill"],
        "top": ["First on the Rampart", "First Over the Wall", "The Watch Commander",
                "The Bastion's First Blade", "The Bulwark's Best", "The Name in the Stone",
                "The Bastion's Champion"],
        "carry": ["The Last Blade", "Held Alone", "Down, Still First",
                  "The Wall Breaks, You Do Not", "The Lone Standard", "A Fall and a Name",
                  "The Bastion's Own Legend"],
        "peak": ["First Fixture", "Match Day Fire", "The Wall Holds", "A Bastion Night",
                 "The Ramparts Shake", "A Siege Survived", "The Bastion Unbroken"],
        "total": ["Points on the Wall", "The Fixture Ledger", "Season's Store",
                  "The Armoury Fills", "The Long Campaign", "The Whole Season",
                  "Every Fixture Ever"],
        "mega": ["The Bastion's First Stone", "Gate Foundations", "The Bastion Rises",
                 "The Great Bastion", "The Bastion's Name", "The Bastion in Legend",
                 "The Bastion of Ages"],
        "count": ["On the Wall", "Watch Duty", "The Garrison", "Every Fixture", "Watching Every Stone", "Stone After Stone", "The Bastion Ledger"],
        "row": ["Two Watches", "The Wall Holds Twice", "The Fixture Streak", "Three on the Wall", "The Unbroken Watch", "Wall After Wall", "The Bastion Run"],
        "podium": ["The Outer Gate", "The Stone Step", "Third of the Field", "The Bastion Podium", "The Second Gate", "The High Gate", "The Bastion Stage"],
    },
    "lmao": {
        "peak": ["Warm-up Laugh", "First Big Laugh", "The Room Laughs", "A Night of Laughter",
                 "Roar of the Pavilion", "Thunderous Laugh", "The Pavilion Shakes"],
        "total": ["Chuckle Count", "Night's Haul", "The Long Joke", "A Hundred Laughs",
                  "The Pavilion Ledger", "The Endless Night", "The Thousand Laughs"],
        "count": ["Show Up, Laugh", "Nightly Habit", "The Regulars", "Lantern Keeper",
                  "Every Night Told", "The Never-Empty Hall", "The Ceaseless Pavilion"],
        "haul": ["Two Nights Out", "Stitched Nights", "Unbroken Laugh", "The Night Shift",
                   "Laugh Without Pause", "The Long Vigil", "The Eternal Evening"],
        "row": ["Steady Laughs", "Back-to-Back Nights", "The Rhythm", "Nightly Quota",
                "The Standing Ovation", "The Roaring Week", "The Pavilion's Law"],
        "seq": ["The Small Climb", "Laughing Ladder", "The Giggling Steps", "Stairs of Mirth",
                "The Climbing Joke", "The Grand Ascent", "The Stairway of Bells"],
        "mega": ["The Pavilion Monument", "Monument of Nights", "The Lantern Monument",
                 "The Great Pavilion", "The Pavilion Eternal", "The Laughing Colossus",
                 "The Pavilion Beyond Night"],
    },
    "gp": {
        "peak": ["Through the Gate", "A Grand Evening", "The Gate Stands Open", "A Grand Night",
                 "The Gates Blaze", "The Grandest Evening", "The Gates of Glory"],
        "total": ["Few Points, Given", "Road Tally", "The Long Road", "A Caravan of Points",
                  "The Grand Road", "The Whole Highway", "Every Mile Ever Walked"],
        "count": ["First Crossing", "Back at the Gate", "The Regular Traveller",
                  "The Gate's Habit", "Always Passing Through", "The Gatekeeper's Friend",
                  "The One Who Never Stops"],
        "haul": ["Two Gates", "Through Again", "Unbroken Road", "The Long Journey",
                   "No Gate Missed", "The Endless Road", "The Road Without End"],
        "row": ["Two Good Gates", "Steady Passage", "The Even Road", "The Grand Rhythm",
                "The Caravan's Pace", "The Grand Procession", "The Law of the Road"],
        "seq": ["First Steps In", "Climbing the Gate", "Steps of Stone", "The Grand Stair",
                "Up the Arch", "The High Arch", "The Stairway of Gates"],
        "mega": ["Gate Post", "The Threshold", "The Grand Gate", "The Gates Remember",
                 "The Gates of Legend", "The Gates in Glory", "The Gates of Eternity"],
    },
    "rapid8": {
        "peak": ["A Slow First", "One Good Session", "The Long Sitting", "A Deep Evening",
                 "The Realm Notices", "A Session Remembered", "The Realm in Full"],
        "total": ["First Harvest", "Patient Points", "The Long Tally", "Deep Roots",
                  "The Realm's Store", "Seasons of Points", "All the Realm's Harvest"],
        "count": ["First Evening", "Back in the Realm", "The Quiet Habit", "A Settled Seat",
                  "The Patient Regular", "The Realm's Own", "The Ever-Patient"],
        "haul": ["Two Evenings", "Still Here", "Unbroken Calm", "A Season Held",
                   "No Evening Lost", "The Endless Season", "The Season Without End"],
        "row": ["Two Steady Nights", "The Pace Kept", "The Slow Rhythm", "The Long Beat",
                "The Realm's Pulse", "The Deep Drum", "The Law of the Realm"],
        "seq": ["Small Steps", "The Slow Climb", "Steps of Root", "The Long Stair",
                "Climbing Slowly", "The Deep Ascent", "The Stairway of the Realm"],
        "mega": ["A Realm Seed", "The First Field", "The Realm Grows", "The Great Realm",
                 "The Realm Enduring", "The Realm in Legend", "The Realm Everlasting"],
    },
    "frcc": {
        "peak": ["Club Night", "First Fire", "The Hearth Burns", "A Fortress Evening",
                 "The Watchfires Blaze", "A Night to Remember", "The Fortress Aflame"],
        "total": ["Club Points", "The Night's Take", "The Hearth Ledger", "A Store of Fire",
                  "The Long Winter", "Every Fire Ever Lit", "All the Fire of the Fortress"],
        "count": ["First Visit", "Back at the Club", "The Club Habit", "A Seat by the Fire",
                  "Always on a Club Night", "The Keeper of the Hearth",
                  "The One Who Tends the Fire"],
        "haul": ["Two Club Nights", "Again, and Again", "Unbroken Fire", "The Long Watch",
                   "No Night Cold", "The Fire That Never Dies", "The Eternal Hearth"],
        "row": ["Two Warm Nights", "Steady Fire", "The Club Rhythm", "The Forge Beat",
                "The Anvil's Pulse", "The Hammering", "The Law of the Fortress"],
        "seq": ["First Climb", "Up the Wall", "The Keep Steps", "The Keep Stairs",
                "The High Wall", "The Tower Top", "The Stairway of Fire"],
        "mega": ["The Hearth Stone", "The Gatepost", "The Fortress Rises", "The Great Fortress",
                 "The Fortress Remembered", "The Fortress in Legend", "The Fortress of Ages"],
    },
}

# The official hierarchical colours out of the Legacy Bank sheet, lifted where the sheet's
# fill is too dark to read on a black page. No glyphs: the lotus and the bolt are painted into
# the card frames already, so a second one next to the tier name would only say it twice.
TIER_STYLE = {
    1: {"ink": "#FDFF9F"},          # Aspirant
    2: {"ink": "#D3E1FF"},          # Core Member
    3: {"ink": "#FFCDDC"},          # Manager
    4: {"ink": "#FF5353"},          # Leader
    5: {"ink": "#9CCB74"},          # Elder (#385723 lifted)
    6: {"ink": "#F3C7E0"},          # Immortal Disciple
    7: {"ink": "#22D3EE"},          # Heavenly Guardian
}

# Threshold multipliers, one per tier. Everything is read as a multiple of the room's pace,
# except the counts of days and battles, which are counts.
#
# The biggest night is the exception. A room's pace is what a regular member scores there, but
# what one battle *can* give depends on the clock and on how long the arena runs: a twelve-hour
# rapid 8+0 arena hands out far more than a hundred-minute league fixture. So the peak climbs
# from one pace at tier 1 to most of that room's ceiling at tier 7, which is a whole day at the
# board rather than a good evening.
PEAK_TOP = 0.7                      # the share of a room's ceiling a tier 7 night has to reach
# How high the bar sits in a back-to-back run, as a multiple of the room's pace.
ROW_K = [0.35, 0.45, 0.6, 0.75, 0.95, 1.2, 1.5]
# One pass of everything, for the record: a tier 1 card is about one Wheel I spin (300) and a
# tier 7 permanent card is a dozen Wheel III spins (30,000 each).


def quest_tier(title_index_value) -> int:
    i = int(title_index_value if title_index_value is not None else -1)
    if i < 0:
        return 1
    for band in QUEST_TIERS:
        if band["from"] <= i <= band["to"]:
            return band["t"]
    return 7


def quest_room_of(name) -> str:
    """Which room a battle belongs to, from its name. Empty when nothing matches."""
    low = str(name or "").lower()
    for room in QUEST_ROOMS:
        for needle in room["match"]:
            if needle in low:
                return room["key"]
    return ""


# The leagues say who goes up in the description of every battle, one link per band of teams:
#
#   Rapid League 2:  [Team 1-3 up to League 1]  [Team 8 down to League 3A]
#   Rapid League 3A: [Team 1 up to League 2]    [Team 2&5 to League 3A]  ...
#   Bundesliga 2:    [Team 1-3 up to 1. BL]     [Team 10 down to Liga 3C]
#
# So the second league sends three teams up and the third sends only the winner, which is the
# asymmetry worth knowing before writing a quest about it. Reading it from the card means the
# site is right even in a season where the organisers change their mind.
_RULE_RE = re.compile(r"\[Team\s+([0-9][0-9&,\-]*)\s+(?:(up|down)\s+)?to\s+([^\]]+)\]")
_DIVISION_RE = re.compile(r"(?:rapid league|lic|bundesliga|liga)\D{0,4}(\d{1,2})", re.I)


def _first_int(text) -> int:
    hit = re.search(r"(\d+)", str(text or ""))
    return int(hit.group(1)) if hit else 0


def league_division(name) -> int:
    """Which division a league battle is in. 1 is the top. 0 means it is not a league battle."""
    low = str(name or "").lower()
    if "rapid league" not in low and "bundesliga" not in low and "liga" not in low:
        return 0
    hit = re.search(r"(?:rapid league|bundesliga|liga)\s*(\d{1,2})", low)
    return int(hit.group(1)) if hit else 1          # plain "Lichess Bundesliga" is the top flight


def _expand_ranks(text) -> set:
    """"1-3" is three places, "2&5" is two, "8" is one."""
    out = set()
    for part in re.split(r"[&,]", str(text or "")):
        part = part.strip()
        if "-" in part:
            a, _, b = part.partition("-")
            if a.strip().isdigit() and b.strip().isdigit():
                out |= set(range(int(a), int(b) + 1))
        elif part.isdigit():
            out.add(int(part))
    return out


def league_places(description, division=1) -> tuple:
    """(the ranks that go up, the ranks that go down), from the battle's own description."""
    up, down = set(), set()
    for ranks, arrow, dest in _RULE_RE.findall(str(description or "")):
        want = _expand_ranks(ranks)
        if not want:
            continue
        if arrow == "up":
            up |= want
        elif arrow == "down":
            down |= want
        else:                                        # a plain "to": the number decides
            there = _first_int(dest)
            if there and division and there < division:
                up |= want
            elif there and division and there > division:
                down |= want
    return up, down


# What a battle from before the descriptions were read is judged by. One place up in the
# top two flights, one in every flight below them.
def league_places_guess(division) -> tuple:
    if division <= 1:
        return set(), {8, 9, 10}
    if division == 2:
        return {1, 2, 3}, {8, 9, 10}
    return {1}, {8, 9, 10}


def league_move(description, division, rank) -> int:
    """1 if our team went up that night, -1 if it went down, 0 if it stayed."""
    up, down = league_places(description, division)
    if not up and not down:
        up, down = league_places_guess(division)
    if rank in up:
        return 1
    if rank in down:
        return -1
    return 0


def _qround(value) -> int:
    """A number a player can hold in their head: 40, not 41. Small numbers stay exact."""
    value = float(value)
    if value >= 5000:
        return int(round(value / 500.0)) * 500
    if value >= 1000:
        return int(round(value / 100.0)) * 100
    if value >= 200:
        return int(round(value / 10.0)) * 10
    if value >= 20:
        return int(value / 5.0 + 0.5) * 5
    return max(1, int(value + 0.5))


def _qscale(points, pace) -> int:
    return _qround(points * pace)


def peak_need(room_key, tier) -> int:
    """One pace at tier 1, most of the room's ceiling at tier 7, evenly climbing in between."""
    room = QUEST_ROOM[room_key]
    pace = max(1, int(room["pace"]))
    top = max(pace, int(room.get("ceiling") or pace) * PEAK_TOP)
    return _qround(pace * (top / float(pace)) ** ((tier - 1) / 6.0))


# What one tier multiplies a quest's money by. The palace pays for effort and for patience:
# a daily is pocket change and a permanent is a monument, and the tier decides the scale of both.
QUEST_TIER_MULT = [1, 1.6, 2.6, 4.2, 6.8, 11, 18]

# Fragments and bottles only come off the long quests. A daily that paid a fragment would pay
# three hundred and sixty-five a year, which is not a reward, it is a printing press.
PERIOD_ITEMS = {
    "monthly": {3: {"frag_x2": 1}, 4: {"frag_x2": 2}, 5: {"frag_x3": 1},
                6: {"frag_x3": 2}, 7: {"frag_x5": 1}},
    "seasonal": {3: {"frag_x2": 2}, 4: {"frag_x3": 1}, 5: {"frag_x3": 2},
                 6: {"frag_x5": 1}, 7: {"frag_x5": 2}},
    "yearly": {3: {"frag_x3": 1}, 4: {"frag_x5": 1}, 5: {"frag_x5": 2},
               6: {"bits_x2": 1, "frag_x10": 1}, 7: {"bits_x3": 1, "frag_x10": 2}},
    "perm": {3: {"bits_x3": 1}, 4: {"bits_x5": 1},
             5: {"bits_x10": 1, "frag_x20": 2}, 6: {"bits_x10": 1, "legacy_x5": 1,
                                                    "frag_x20": 2},
             7: {"bits_x10": 2, "legacy_x10": 1, "frag_x20": 3}},
}

# How much of a window's sessions each shape asks for, tier by tier. A count is a count of
# turnouts; a streak is the same count without a gap in it.
COUNT_SHARE = [0.15, 0.28, 0.4, 0.55, 0.7, 0.85, 0.95]
# A short haul is half a big night per session the window holds: three sessions in a three-day
# window, four or five fixtures in a month of league. Half, because a night is what a player
# reaches for once and a haul is what they do because they turned up every time.
HAUL_SHARE = 0.5
ROW_DAY = [2, 2, 3, 3, 4, 4, 5]           # in a row, out of thirty days
ROW_BATTLE = [2, 2, 2, 3, 3, 3, 3]        # in a row, out of four or five fixtures
# A year holds 365 days or 52 fixtures. The top tier asks for a little over half of them, which
# is what a year of turning up actually looks like.
# The permanent card is priced off the year in front of it, because the year is the biggest
# window that still has a shape: two and a half of them is a career in the room.
PERM_OF_YEARLY = 2.5
MEGA_DAY = [24, 40, 60, 90, 120, 160, 200]
MEGA_BATTLE = [6, 9, 13, 17, 22, 26, 30]
# A single big night is smaller when the window is only a day: the ceiling of a room is what a
# whole day at the board can give, not what one evening can.
HAUL_WHEN = {"tridaily": "in three days", "weekly": "this week", "monthly": "this month",
             "seasonal": "this season", "yearly": "this year"}
PEAK_SHARE = {"daily": 0.55, "tridaily": 0.62, "weekly": 0.8, "monthly": 0.9,
              "seasonal": 1.0, "yearly": 1.0, "perm": 1.0}


def _rand(seed) -> float:
    h = hashlib.blake2s(str(seed).encode("utf-8"), digest_size=8).digest()
    return int.from_bytes(h, "big") / float(1 << 64)


def _pick(seed, n) -> int:
    return int(_rand(seed) * n) % max(1, n)


def _step_for(v) -> int:
    """The grid a number sits on: the same one _qround uses, so a refresh moves a number
    without taking it off the round numbers a player can hold in their head."""
    v = float(v)
    if v >= 5000:
        return 500
    if v >= 1000:
        return 100
    if v >= 200:
        return 10
    if v >= 20:
        return 5
    return 1


def _stretch_factor(seed) -> float:
    """How much this window stretches a whole ladder: a fifth either way."""
    return 0.80 + 0.40 * _rand(seed)


def _stretch(base_of, tier, f) -> int:
    """One number of a ladder after the ladder has been stretched by `f`.

    The seven numbers of a shape move together rather than each on its own, which is what
    keeps a refresh honest: tier 4 can never come out harder than tier 5 because of a lucky
    hash, and two tiers can never print the same ask - if the stretch closes the gap, the
    higher tier is pushed a step further up.
    """
    prev, value = 0, 0
    for tt in range(1, tier + 1):
        value = _qround(base_of(tt) * f)
        if value <= prev:
            value = prev + _step_for(prev)
        prev = value
    return value


def _bit_step(x) -> int:
    if x < 1000:
        return 10
    if x < 10000:
        return 50
    if x < 100000:
        return 500
    return 5000


def quest_purse(tier, period) -> int:
    """What one quest pays: the period's own money times what the tier is worth."""
    x = PERIOD[period]["base"] * QUEST_TIER_MULT[tier - 1]
    return _round_to(x, _bit_step(x))


def _climb(room_key, tier, shift):
    """One tier's ladder, moved along its sequence by `shift`.

    A step along the sequence is the climb's own small variance. It is refused when it would
    print the list the tier above or below is printing, because two identical cards in one
    room read like a mistake rather than a refresh.
    """
    kind, at, sizes = ROOM_SEQ[room_key]
    seq = SEQUENCES[kind]["steps"]
    length = sizes[tier - 1]
    start = at[tier - 1] + shift
    if start + length > len(seq):
        return None
    steps = seq[start:start + length]
    for other in (tier - 1, tier + 1):
        if 1 <= other <= len(sizes):
            o = at[other - 1]
            if seq[o:o + sizes[other - 1]] == steps:
                return None
    return steps


def _short_left(ms) -> str:
    """The card's own little countdown, in the same shape the page keeps ticking."""
    s = int(max(0, ms) // 1000)
    d, s = divmod(s, 86400)
    h, s = divmod(s, 3600)
    m, s = divmod(s, 60)
    if d:
        return "%dd %02dh" % (d, h)
    if h:
        return "%dh %02dm" % (h, m)
    return "%dm %02ds" % (m, s)


def _qeffort(spec) -> int:
    """How much scoring a quest is worth, in points, so two quests can be compared.

    A day or a battle with points is worth about five or six points, so a count of ten
    nights is fifty points of work; a row of four nights at twelve points is forty-eight.
    This is only used for the sort, and it says nothing a player has to read.
    """
    kind = spec["kind"]
    session = 5 if spec["plural"] == "days" else 6
    if kind in ("peak", "total"):
        return int(spec["need"])
    if kind == "count":
        return int(spec["need"] * session)
    if kind == "haul":
        return int(spec["need"])
    if kind == "row":
        return int(spec["need"] * spec["k"])
    if kind == "seq":
        return int(sum(spec["steps"]))
    if kind in ("promo", "top", "carry", "podium"):
        return int(spec["need"] * session)
    return int(spec["need_total"] * 2)


def _mega_count(room_key, daily, tier) -> int:
    return (MEGA_DAY if daily else MEGA_BATTLE)[tier - 1]


def _mega_total(room_key, daily, tier) -> int:
    """The points a year of the room asks for, before the refresh stretches it."""
    pace = QUEST_ROOM[room_key]["pace"]
    return _qscale(_mega_count(room_key, daily, tier) * pace * (1.4 if daily else 2.0), 1)


def quest_specs(room_key, tier, now=None) -> list:
    """The seven quests of one room at one tier: one clock each, shortest on the left.

    The two ends are fixed by the palace's own rules. The permanent quest is the room itself -
    every point ever scored in it - so it never changes and never expires. The yearly one is
    the monument: a year's worth of points on a stated number of turnouts. Everything between
    runs on the clock that suits what it asks for.

    Every threshold is read off a ladder that the window stretches as a whole (see _stretch),
    so the ask is the same for every player until the window turns over, and then it is
    slightly different for all of them.
    """
    room = QUEST_ROOM[room_key]
    pace, daily = room["pace"], room["unit"] == "day"
    unit = "day" if daily else "battle"
    plural = "days" if daily else "battles"
    t = tier - 1
    mine = QUEST_NAMES[room_key]
    if ARCHS_FOR[room_key] == "league":
        shapes = [ARCH[0], ARCH[1], L_TOP, L_COUNT, L_ROW, LEAGUE_SPECIAL[tier]]
    else:
        shapes = list(ARCHS_FOR[room_key])
    out = []
    for arch in shapes + [None]:                       # None is the monument
        key = "mega" if arch is None else arch["key"]
        period = period_of(room_key, key)
        win = period_window(period, now)
        # The seed names the room, the shape and the window, and not the tier: one refresh
        # moves a whole ladder the same way.
        f = _stretch_factor("%s|%s|%s" % (room_key, key, win["id"]))
        spec = {"key": "%s.t%d.%s@%s" % (room_key, tier, key, win["id"]),
                "room": room_key, "tier": tier, "arch": key,
                "period": period, "period_name": PERIOD[period]["name"],
                "window": {"id": win["id"], "start": win["start"], "end": win["end"]},
                "name": mine[key][t],
                "kind": "mega" if arch is None else arch["kind"],
                "xp": PERIOD[period]["xp"], "bits": quest_purse(tier, period),
                "unit": unit, "plural": plural,
                "items": dict(PERIOD_ITEMS.get(period, {}).get(tier, {}))}
        room_sessions = _sessions(room_key, period)
        if key == "mega":
            spec["need_count"] = min(_sessions(room_key, "yearly"),
                                     _mega_count(room_key, daily, tier))
            spec["need_total"] = _stretch(
                lambda tt: _mega_total(room_key, daily, tt), tier, f)
            spec["line"] = MEGA_LINE % ("{:,}".format(spec["need_total"]),
                                        spec["need_count"],
                                        _unit_word(spec["need_count"], daily))
        elif key == "peak":
            share = PEAK_SHARE[period]
            spec["need"] = _stretch(
                lambda tt: _qround(peak_need(room_key, tt) * share), tier, f)
            spec["line"] = arch["line"] % "{:,}".format(spec["need"])
        elif key == "total":
            # The permanent card is the room itself, so it has to read bigger than the year in
            # front of it: two and a half years of turning up, pinned, never stretched.
            year = _mega_total(room_key, daily, tier)
            spec["need"] = _qscale(year * PERM_OF_YEARLY, 1)
            spec["line"] = arch["line"] % "{:,}".format(spec["need"])
        elif key == "haul":
            # a window's worth of points rather than a run of nights: on a short clock the run
            # has no room to be long, and one number that moves says more than two that cannot
            spec["need"] = _stretch(
                lambda tt: _qscale(room_sessions * peak_need(room_key, tt) * HAUL_SHARE, 1),
                tier, f)
            spec["line"] = arch["line"] % ("{:,}".format(spec["need"]), HAUL_WHEN[period])
        elif key == "count":
            # a count of turnouts is small enough that the refresh leaves it alone
            need = max(1, min(room_sessions, int(round(room_sessions * COUNT_SHARE[t]))))
            spec["need"] = need
            spec["line"] = arch["line"] % (need, _unit_word(need, daily))
        elif key in ("promo", "top", "carry", "podium"):
            # a count of places, which is a statement about the league rather than a threshold
            spec["need"] = {"promo": PROMO, "top": TOP, "carry": CARRY,
                            "podium": PODIUM}[key][t]
            spec["line"] = (arch["line_one"] if spec["need"] == 1 and arch.get("line_one")
                            else arch["line"] % spec["need"])
        elif key == "row":
            base_n = (ROW_DAY if daily else ROW_BATTLE)[t]
            spec["need"] = max(2, min(room_sessions, base_n))
            spec["k"] = _stretch(lambda tt: _qscale(ROW_K[tt - 1], pace), tier, f)
            spec["line"] = arch["line"] % (spec["need"], _unit_word(spec["need"], daily),
                                           "{:,}".format(spec["k"]))
        else:                                              # the climb
            kind = ROOM_SEQ[room_key][0]
            seq = SEQUENCES[kind]
            length = ROOM_SEQ[room_key][2][t]
            spec["need"] = length
            # one step along the sequence, unless that would print a neighbour's card
            spec["steps"] = (_climb(room_key, tier, _pick("%s|%s" % (kind, win["id"]), 2))
                             or _climb(room_key, tier, 0))
            spec["line"] = arch["line"] % (
                ", ".join(str(x) for x in spec["steps"]), length, _unit_word(length, daily))
            spec["wiki"] = {"label": seq["name"],
                            "url": "https://en.wikipedia.org/wiki/" + seq["wiki"]}
        spec["effort"] = _qeffort(spec)
        out.append(spec)
    # Left to right is short clock to long clock, which is also easy to hard. A league room has
    # three cards on the same clock, so within a clock the money decides.
    out.sort(key=lambda q: (PERIOD_INDEX[q["period"]], q["bits"]))
    for col, spec in enumerate(out):
        spec["col"] = col
    return out


def spec_wiki(key):
    """The little Wikipedia link under a sequence quest's line, if it has one."""
    spec = quest_spec(key) or {}
    return spec.get("wiki")


def _why_not(key) -> str:
    """A claim that fails should say the useful thing: replaced, or never existed."""
    body = str(key or "").partition("@")[0]
    parts = body.split(".")
    if (len(parts) == 3 and parts[0] in QUEST_ROOM and parts[1].startswith("t")
            and parts[1][1:].isdigit()):
        return "That quest has turned over. Take the new one."
    return "There is no quest with that name."


def quest_spec(key, now=None):
    """Find a quest by its key, without trusting the caller for anything else.

    A key carries its window (``ultra.t6.peak@2026-12-09``), so a quest from a window that has
    since turned over is simply not found: it cannot be claimed late, and its numbers cannot be
    read out of date.
    """
    body, _, win = str(key or "").partition("@")
    parts = body.split(".")
    if len(parts) != 3 or not win:
        return None
    room, tpart, _ = parts
    if room not in QUEST_ROOM or not tpart.startswith("t") or not tpart[1:].isdigit():
        return None
    tier = int(tpart[1:])
    if not 1 <= tier <= len(QUEST_TIERS):
        return None
    for spec in quest_specs(room, tier, now):
        if spec["key"] == key:
            return spec
    return None


def quest_events(rows, unit) -> list:
    """Fold battles into what a quest counts, oldest first.

    rows are (when, points). A calendar day sums every battle of that day, which is why LMAO
    Day and Night are one night out rather than two. A battle room keeps each battle apart,
    because a week means nothing in a league that plays on Sundays.
    """
    if unit == "day":
        totals = {}
        for when, points in rows:
            day = when.date()
            totals[day] = totals.get(day, 0) + int(points or 0)
        return [(dt.datetime(day.year, day.month, day.day), pts) for day, pts in sorted(totals.items())]
    return sorted((when, int(points or 0)) for when, points in rows)


def quest_have(events, min_points=1, gap=1) -> int:
    """The longest stretch of events, no more than `gap` days apart, each clearing the bar."""
    best = cur = 0
    prev = None
    for day, points in events:
        if points >= min_points and (prev is None or (day.date() - prev.date()).days <= gap):
            cur = cur + 1 if prev is not None else 1
        elif points >= min_points:
            cur = 1
        else:
            cur = 0
        best = max(best, cur)
        prev = day
    return best


def quest_climb(events, steps, gap=1) -> int:
    """The longest run that climbs a schedule, one step per event."""
    best = 0
    for start in range(len(events)):
        prev, got = None, 0
        for i in range(start, len(events)):
            if got >= len(steps):
                break
            day, points = events[i]
            if prev is not None and (day.date() - prev.date()).days > gap:
                break
            if points < steps[got]:
                break
            got += 1
            prev = day
        best = max(best, got)
    return best


def league_rows(db, user_id, room, since=None) -> list:
    """One row per league battle: where the team finished, whether it moved, and where we were."""
    rows = db.execute(
        select(QuestScore.at, QuestScore.points, QuestScore.place, QuestScore.arena,
               QuestBattle.rank, QuestBattle.moved, QuestBattle.division)
        .join(QuestBattle, QuestBattle.id == QuestScore.battle_id)
        .where(QuestScore.user_id == user_id, QuestScore.room == room)
        .order_by(QuestScore.at)).all()
    out = []
    for when, points, place, arena, rank, moved, division in rows:
        if when is None:
            continue
        if since is not None and _aware(when) < since:
            continue
        out.append({"at": _aware(when), "points": int(points or 0),
                    "place": int(place or 0), "arena": int(arena or 0),
                    "rank": int(rank or 0), "moved": int(moved or 0),
                    "division": int(division or 0)})
    return out


def league_run(battles) -> int:
    """The longest stretch of editions where the team went up, one after another."""
    best = cur = 0
    for b in battles:
        cur = cur + 1 if b["moved"] > 0 else 0
        best = max(best, cur)
    return best


def quest_stats(rows, room_key, league=None) -> dict:
    """Everything one room's quests can ask about, from a player's rows."""
    room = QUEST_ROOM[room_key]
    gap = 1 if room["unit"] == "day" else 8
    events = quest_events(rows, room["unit"])
    out = {"points": sum(int(p or 0) for _, p in rows),
           "best": max([int(p or 0) for _, p in rows] or [0]),
           "battles": len(rows),
           "count": sum(1 for _, p in events if p > 0),
           "longest": quest_have(events, 1, gap),
           "events": events, "gap": gap}
    if league is not None:
        out["promo"] = league_run(league)
        out["top"] = sum(1 for b in league if b["place"] == 1)
        out["carry"] = sum(1 for b in league if b["arena"] == 1 and b["moved"] < 0)
        out["podium"] = sum(1 for b in league if 1 <= b["arena"] <= 3)
        out["up"] = sum(1 for b in league if b["moved"] > 0)
        out["down"] = sum(1 for b in league if b["moved"] < 0)
        out["divisions"] = sorted({b["division"] for b in league if b["division"]})
    return out


def room_stats(db, user_id, room_key, since=None) -> dict:
    """The one call the pages make: the plain rows, plus the league places where they exist.

    `since` cuts the rows off at the start of a window, which is how a weekly quest is measured
    over a week and a permanent one over everything. Filtering happens here rather than in the
    query because a player has hundreds of rows, not millions.
    """
    rows = quest_rows(db, user_id, room_key, since)
    league = (league_rows(db, user_id, room_key, since)
              if room_key in LEAGUE_ROOMS else None)
    return quest_stats(rows, room_key, league)


def quest_run(stats, k) -> int:
    """Longest run of events at or above k, remembered: every tier asks for the same few."""
    cache = stats.setdefault("_runs", {})
    if k not in cache:
        cache[k] = quest_have(stats["events"], k, stats["gap"])
    return cache[k]


def quest_ladder(stats, steps) -> int:
    cache = stats.setdefault("_ladders", {})
    key = tuple(steps)
    if key not in cache:
        cache[key] = quest_climb(stats["events"], steps, stats["gap"])
    return cache[key]


LEAGUE_ROOMS = ("rl", "bundes")
LEAGUE_KINDS = ("promo", "top", "carry", "podium")


def mega_met(stats, spec) -> bool:
    """The monument: a pile of points built on a stated number of turnouts."""
    return stats["points"] >= spec["need_total"] and stats["count"] >= spec["need_count"]


def quest_done(stats, spec) -> bool:
    if spec["kind"] == "mega":
        return mega_met(stats, spec)
    if spec["kind"] in LEAGUE_KINDS:
        return int(stats.get(spec["kind"], 0)) >= int(spec["need"])
    if spec["kind"] == "peak":
        return stats["best"] >= spec["need"]
    if spec["kind"] == "total":
        return stats["points"] >= spec["need"]
    if spec["kind"] == "count":
        return stats["count"] >= spec["need"]
    if spec["kind"] == "haul":
        return stats["points"] >= spec["need"]
    if spec["kind"] == "row":
        return quest_run(stats, spec["k"]) >= spec["need"]
    return quest_ladder(stats, spec["steps"]) >= spec["need"]


def _pct(have, need) -> int:
    need = int(need or 0)
    return 100 if need <= 0 else int(min(100, 100.0 * int(have or 0) / need))


WINDOW_WORD = {"daily": "today", "tridaily": "in these three days", "weekly": "this week",
               "monthly": "this month", "seasonal": "this season", "yearly": "this year",
               "perm": "ever"}


def _clocked(spec, note) -> str:
    """The little line under the bar says what it is counting, so 40 of 90 never reads as
    "out of everything I have ever done"."""
    word = WINDOW_WORD.get(spec.get("period"), "")
    return "%s \u00b7 %s" % (note, word) if word else note


def quest_progress(stats, spec) -> dict:
    """What the page needs: how far, out of how much, and a line of context."""
    if spec["kind"] == "mega":
        pct = int(min(100, min(100.0 * stats["points"] / max(1, spec["need_total"]),
                               100.0 * stats["count"] / max(1, spec["need_count"]))))
        note = "%s / %s points · %s / %s %s" % (
            "{:,}".format(stats["points"]), "{:,}".format(spec["need_total"]),
            stats["count"], spec["need_count"], spec["plural"])
        return {"have": pct, "need": 100, "pct": pct, "note": _clocked(spec, note),
                "done": mega_met(stats, spec)}
    kind = spec["kind"]
    if kind == "promo":
        return {"have": int(stats.get("promo", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("promo", 0), spec["need"]),
                "note": _clocked(spec, "longest run of promotions so far: %s"
                                 % int(stats.get("promo", 0))),
                "done": int(stats.get("promo", 0)) >= int(spec["need"])}
    if kind == "top":
        return {"have": int(stats.get("top", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("top", 0), spec["need"]),
                "note": _clocked(spec, "times you were #1 in the team: %s"
                                 % int(stats.get("top", 0))),
                "done": int(stats.get("top", 0)) >= int(spec["need"])}
    if kind == "podium":
        return {"have": int(stats.get("podium", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("podium", 0), spec["need"]),
                "note": _clocked(spec, "times you made the arena podium: %s"
                                 % int(stats.get("podium", 0))),
                "done": int(stats.get("podium", 0)) >= int(spec["need"])}
    if kind == "carry":
        return {"have": int(stats.get("carry", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("carry", 0), spec["need"]),
                "note": _clocked(spec, "first in the arena on a night we went down: %s"
                                 % int(stats.get("carry", 0))),
                "done": int(stats.get("carry", 0)) >= int(spec["need"])}
    if kind == "peak":
        have, note = stats["best"], "your best battle so far"
    elif kind == "total":
        have, note = stats["points"], "everything you have scored here"
    elif kind == "count":
        have, note = stats["count"], "%s with points so far" % spec["plural"]
    elif kind == "haul":
        have, note = stats["points"], "points so far"
    elif kind == "row":
        have = quest_run(stats, spec["k"])
        note = "longest run at %s points or more: %s" % (spec["k"], have)
    else:
        have = quest_ladder(stats, spec["steps"])
        note = "longest climb so far: %s of %s" % (have, spec["need"])
    need = int(spec["need"])
    pct = 100 if need <= 0 else int(min(100, 100.0 * have / need))
    return {"have": int(have), "need": need, "pct": pct, "note": _clocked(spec, note),
            "done": have >= need}


# --------------------------------------------------------------------------------- the XP pass
# Increments grow, so the first levels are a couple of quests and the last ones are months. The
# good prizes sit at the expensive end, which is the point of the curve.
# Two hundred levels: two laps of a hundred. The first lap is the pass as it was; the second is
# the same curve again at three times the XP price, with a better consumable on every fourth
# level and a bigger bundle at the end of it.
PASS_LEVELS = 200
PASS_LAP = 100                      # where the first lap ends and the second one starts


def _round_to(x, step) -> int:
    return int(round(x / float(step))) * step


def pass_need(level) -> int:
    """The XP one level costs. The same power curve as before, rounded to readable numbers."""
    x = 100 + 12 * (level - 1) ** 1.35
    return _round_to(x, 25 if x < 500 else (50 if x < 2000 else 100))


# What the whole pass is worth at each tier. The rule the palace states is that a member's
# pass is worth about what that member has earned in total: the bottom of tier 2 sits near
# 125K in the bank, an Elder near two million, an Immortal Disciple around eight, and a
# Heavenly Guardian at seventy (P5). Nothing else about the pass changes with the tier: the
# same levels, the same XP, the same number of prizes.
PASS_TIER_TOTAL = [50_000, 200_000, 600_000, 1_200_000, 2_000_000, 8_000_000, 70_000_000]
PASS_TIER_MULT = [1, 2, 4, 9, 18, 40, 80]          # kept for the old admin cards


def _pass_shape(level) -> float:
    """The curve inside one pass: the first levels are pocket money, the last are months."""
    return 30.0 + 1.2 * (level - 1) ** 1.5


_PASS_SHAPE = [_pass_shape(i) for i in range(1, PASS_LAP + 1)]
_PASS_SHAPE_SUM = sum(_PASS_SHAPE)


def _pass_step(total) -> int:
    return 10 if total < 200_000 else (100 if total < 2_000_000
                                       else (1_000 if total < 20_000_000 else 10_000))


# How much higher the second lap climbs above the level that ended the first one. A hundredth
# level hands the whole shelf over; the money must not fall on the level after it, so the second
# lap opens at the hundredth level's own figure and ends twenty per cent above it.
LAP2_LIFT = 0.2


def _pass_ladder() -> dict:
    """The BITS each level pays at each tier, rounded, with the rounding pushed into the top
    level so a whole lap adds up to exactly the tier's figure."""
    out = {}
    for tier in range(1, 8):
        total = PASS_TIER_TOTAL[tier - 1]
        step = _pass_step(total)
        rows = [_round_to(total * share / _PASS_SHAPE_SUM, step) for share in _PASS_SHAPE]
        rows[-1] += total - sum(rows)
        # Rounding to the step can drop a row below the one before it, and a later level never
        # pays less than an earlier one: lift it back, then take the difference off the top of
        # the ladder, working down and never pushing a row under its own predecessor.
        for i in range(1, len(rows)):
            rows[i] = max(rows[i], rows[i - 1])
        excess = sum(rows) - total
        i = len(rows) - 1
        while excess > 0 and i > 0:
            take = min(excess, rows[i] - rows[i - 1])
            rows[i] -= take
            excess -= take
            i -= 1
        top, span = rows[-1], PASS_LEVELS - PASS_LAP
        for i in range(span):
            rows.append(_round_to(top * (1 + LAP2_LIFT * (i + 1) / float(span)), step))
        out[tier] = rows
    return out


PASS_BITS = _pass_ladder()
# What the second lap is worth at each tier, worked out from the ladder rather than declared, so
# the page and the payout can never drift apart.
PASS_TIER_TOTAL_2 = [sum(rows[PASS_LAP:]) for rows in PASS_BITS.values()]


def pass_bits(level, tier=1) -> int:
    level = max(1, min(PASS_LEVELS, int(level)))
    return PASS_BITS[max(1, min(7, int(tier)))][level - 1]


def pass_total(tier=1) -> int:
    return sum(PASS_BITS[max(1, min(7, int(tier)))])


# Every fourth level hands over a whole Booster, or a fistful of fragments of the biggest one.
# Every twenty-fifth is a pack: two or three whole Boosters and a pile of x20 fragments. The
# hundredth is the whole shelf, and the two hundredth is the whole shelf again with the two best
# bottles doubled.
FINAL_BUNDLE = {"bits_x2": 1, "bits_x3": 1, "bits_x5": 1, "bits_x10": 1,
                "legacy_x2": 1, "legacy_x3": 1, "legacy_x5": 1, "legacy_x10": 1}
FINAL_BUNDLE_2 = {"bits_x2": 1, "bits_x3": 1, "bits_x5": 1, "bits_x10": 2,
                  "legacy_x2": 1, "legacy_x3": 1, "legacy_x5": 1, "legacy_x10": 2}
PASS_PACKS = {25: {"bits_x2": 1, "bits_x3": 1, "frag_x20": 2},
              50: {"bits_x5": 1, "bits_x3": 1, "legacy_x3": 1, "frag_x20": 3},
              75: {"bits_x10": 1, "bits_x5": 1, "legacy_x5": 1, "frag_x20": 4},
              PASS_LAP: dict(FINAL_BUNDLE, frag_x20=5),
              # the second lap's checkpoints, each a step up on the one a hundred levels before
              125: {"bits_x3": 1, "bits_x5": 1, "frag_x20": 3},
              150: {"bits_x10": 1, "bits_x5": 1, "legacy_x5": 1, "frag_x20": 4},
              175: {"bits_x10": 1, "legacy_x10": 1, "frag_x20": 5},
              PASS_LEVELS: dict(FINAL_BUNDLE_2, frag_x20=8)}

# The rotation the every-fourth levels walk through: a whole Booster each time, with a stack of
# x20 fragments thrown in often enough to be a small surprise.
PASS_SMALL = ["bits_x2", "frag_x20", "bits_x2", "bits_x3", "legacy_x2", "frag_x20",
              "bits_x3", "bits_x5", "legacy_x3", "frag_x20", "bits_x5", "bits_x10",
              "legacy_x5", "frag_x20", "bits_x10", "legacy_x10"]
# The second lap walks the same rotation one rung up the shelf: a spare x2 becomes an x3, an x5
# becomes an x10, and the two that are already at the top are handed over in pairs instead.
_NEXT_RUNG = {"bits_x2": "bits_x3", "bits_x3": "bits_x5", "bits_x5": "bits_x10",
              "bits_x10": "bits_x10", "legacy_x2": "legacy_x3", "legacy_x3": "legacy_x5",
              "legacy_x5": "legacy_x10", "legacy_x10": "legacy_x10", "frag_x20": "frag_x20"}
PASS_SMALL_2 = [_NEXT_RUNG[k] for k in PASS_SMALL]


def _pass_small(level) -> dict:
    lap2 = level > PASS_LAP
    rot = PASS_SMALL_2 if lap2 else PASS_SMALL
    key = rot[(level // 4 - 1) % len(rot)]
    qty = 1 if level <= 40 else (2 if level <= 80 else 3)
    if lap2:
        qty += 1                               # and one more of it than the first lap gave
    if key == "frag_x20":
        qty = min(2 + (1 if lap2 else 0), qty)  # x20 fragments are worth more than a spare x2
    return {key: qty}


def _pass_rows() -> list:
    out, at = [], 0
    for level in range(1, PASS_LEVELS + 1):
        at += pass_need(level)
        items, note = {}, ""
        if level in PASS_PACKS:
            items = dict(PASS_PACKS[level])
            note = ("the last bundle" if level == PASS_LEVELS
                    else ("a bundle" if level == PASS_LAP else "a pack"))
        elif level % 4 == 0:
            items, note = _pass_small(level), "a fragment"
        out.append({"level": level, "need": pass_need(level), "at": at,
                    "bits": pass_bits(level, 1), "items": items, "note": note})
    return out


PASS_ROWS = _pass_rows()
PASS_TOTAL = PASS_ROWS[-1]["at"]


def pass_table() -> list:
    """The pass at tier 1. quest_board() lifts the BITS to the player's own tier."""
    return [dict(row, items=dict(row["items"])) for row in PASS_ROWS]


def pass_level(xp) -> int:
    level = 0
    for row in PASS_ROWS:
        if int(xp or 0) >= row["at"]:
            level = row["level"]
        else:
            break
    return level


# --------------------------------------------------------------------------------- the tables
class QuestBattle(Base):
    """One Lichess team battle, as the site has it from the API."""
    __tablename__ = "quest_battles"
    id = Column(String(8), primary_key=True)          # the Lichess tournament id
    room = Column(String(16), index=True)
    name = Column(String(120))
    at = Column(DateTime(timezone=True))
    day = Column(String(10), index=True)              # YYYY-MM-DD, UTC
    players = Column(Integer, default=0)              # how many of ours were in it
    total = Column(Integer, default=0)                # what they scored between them
    rank = Column(Integer, default=0)                 # where our team finished
    teams = Column(Integer, default=0)                # how many teams were in the battle
    division = Column(Integer, default=0)             # which league it is; 0 is not a league
    moved = Column(Integer, default=0)                # 1 up, -1 down, 0 stayed
    added_by = Column(Integer, default=0)
    created_at = Column(DateTime(timezone=True), default=utcnow)


class QuestScore(Base):
    """One player's score in one battle. The rows a quest is measured from."""
    __tablename__ = "quest_scores"
    id = Column(Integer, primary_key=True)
    battle_id = Column(String(8), index=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    room = Column(String(16), index=True)
    day = Column(String(10))
    at = Column(DateTime(timezone=True))
    points = Column(Integer, default=0)
    place = Column(Integer, default=0)                # where we finished inside the team
    arena = Column(Integer, default=0)                # 1-3 if we were on the whole arena podium


class QuestClaim(Base):
    __tablename__ = "quest_claims"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, index=True)
    key = Column(String(48), index=True)
    bits = Column(BigInteger, default=0)
    xp = Column(Integer, default=0)
    at = Column(DateTime(timezone=True), default=utcnow)


class XpEvent(Base):
    __tablename__ = "xp_events"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, index=True)
    amount = Column(Integer, default=0)
    reason = Column(String(16))
    ref = Column(String(48))
    at = Column(DateTime(timezone=True), default=utcnow)


class PassClaim(Base):
    __tablename__ = "pass_claims"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, index=True)
    level = Column(Integer)
    at = Column(DateTime(timezone=True), default=utcnow)


# The battle counter's queue. A press of the button rebuilds this from the player's own Lichess
# history, so a battle already on the books never enters it and two presses can never record the
# same battle twice.
class CounterItem(Base):
    __tablename__ = "counter_queue"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    battle_id = Column(String(8), index=True)
    name = Column(String(120), default="")
    at = Column(DateTime(timezone=True))
    state = Column(String(10), default="pending")     # pending / done / skipped
    note = Column(String(200), default="")
    added_at = Column(DateTime(timezone=True), default=utcnow)


# A second account is only counted once the admin has said it is the same person. Until then it is
# a row here and nothing else: the counter reads approved handles and ignores the rest.
class AltRequest(Base):
    __tablename__ = "alt_requests"
    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey("users.id"), index=True)
    handle = Column(String(64))
    state = Column(String(10), default="pending")     # pending / approved / denied
    note = Column(String(240), default="")
    asked_at = Column(DateTime(timezone=True), default=utcnow)
    decided_at = Column(DateTime(timezone=True))
    decided_by = Column(Integer, default=0)


# --------------------------------------------------------------------------------- reading
def quest_tier_of(db, user) -> int:
    """The tier from the bank's hierarchical title, not from anything the site stores."""
    row = bank_row(db, user.lichess_id) or {}
    return quest_tier(title_index(row.get("title", "")))


def quest_rows(db, user_id, room, since=None) -> list:
    """A player's scores in one room, oldest first. `since` is the window's opening bell."""
    rows = db.execute(select(QuestScore.at, QuestScore.points)
                      .where(QuestScore.user_id == user_id, QuestScore.room == room)
                      .order_by(QuestScore.at)).all()
    out = []
    for when, points in rows:
        if when is None:
            continue
        when = _aware(when)
        if since is not None and when < since:
            continue
        out.append((when, int(points or 0)))
    return out


def xp_total(db, user_id) -> int:
    q = select(func.coalesce(func.sum(XpEvent.amount), 0)).where(XpEvent.user_id == user_id)
    return int(db.execute(q).scalar() or 0)


def claims_of(db, user_id) -> dict:
    rows = db.execute(select(QuestClaim).where(QuestClaim.user_id == user_id)).scalars().all()
    return {r.key: _aware(r.at).isoformat() if r.at else "" for r in rows}


def pass_taken(db, user_id) -> set:
    rows = db.execute(select(PassClaim.level).where(PassClaim.user_id == user_id)).all()
    return {int(r[0]) for r in rows if r[0] is not None}


def _item_list(mapping) -> list:
    return [{"key": k, "name": item_name(k), "emoji": item_emoji(k), "qty": int(q)}
            for k, q in mapping.items() if q]


def quest_board(db, user, now=None) -> dict:
    """Everything the quests page draws, for one player."""
    now = _aware(now or utcnow())
    tier = quest_tier_of(db, user)
    claimed = claims_of(db, user.id)
    rooms = []
    for room in QUEST_ROOMS:
        ever = room_stats(db, user.id, room["key"])          # the headline numbers
        by_window = {}

        def stats_for(period, _room=room["key"], _cache=by_window):
            """One pass over the rows per clock, not one per card: a tier's seven cards share
            at most five clocks."""
            if period not in _cache:
                _cache[period] = room_stats(db, user.id, _room,
                                            period_window(period, now)["start"])
            return _cache[period]

        quests = []
        for t in range(1, tier + 1):
            for spec in quest_specs(room["key"], t, now):
                prog = quest_progress(stats_for(spec["period"]), spec)
                ends = spec["window"]["end"]
                quests.append({"key": spec["key"], "name": spec["name"], "line": spec["line"],
                               "arch": spec["arch"],
                               "tier": t, "tier_name": QUEST_TIER_NAME[t],
                               "col": spec.get("col") or 0,
                               "kind": spec["kind"], "bits": spec["bits"], "xp": spec["xp"],
                               "effort": spec.get("effort") or 0,
                               "period": spec["period"],
                               "period_name": spec["period_name"],
                               "ends": int(ends.timestamp() * 1000) if ends else 0,
                               "now": int(now.timestamp() * 1000),
                               "wiki": spec.get("wiki"),
                               "items": _item_list(spec.get("items") or {}),
                               "progress": prog, "claimed": spec["key"] in claimed})
        rooms.append({"key": room["key"], "name": room["name"], "unit": room["unit"],
                      "unit_plural": "days" if room["unit"] == "day" else "battles",
                      "blurb": room["blurb"], "pace": room["pace"],
                      "stats": {"points": ever["points"], "count": ever["count"],
                                "best": ever["best"], "longest": ever["longest"],
                                "battles": ever["battles"]},
                      "quests": quests})
    xp = xp_total(db, user.id)
    taken = pass_taken(db, user.id)
    table = pass_table()
    level = pass_level(xp)
    bits_earned = int(db.execute(select(func.coalesce(func.sum(QuestClaim.bits), 0))
                                 .where(QuestClaim.user_id == user.id)).scalar() or 0)
    owed = {key: int(qty or 0) for key, qty in
            db.execute(select(Award.key, func.sum(Award.qty))
                       .where(Award.user_id == user.id, Award.spin_id.is_(None))
                       .group_by(Award.key)).all()}
    mine = fragments_of(db, user.id)
    opened = [row for row in table if row["level"] <= level and row["level"] not in taken]
    nxt = next((row for row in table if row["level"] == level + 1), None)
    return {
        "tier": tier, "tier_name": QUEST_TIER_NAME[tier],
        "tier_long": QUEST_TIERS[tier - 1]["long"],
        "next_tier": ({"t": tier + 1, "name": QUEST_TIERS[tier]["name"],
                       "long": QUEST_TIERS[tier]["long"]} if tier < len(QUEST_TIERS) else None),
        "xp": xp, "level": level,
        "level_at": table[level - 1]["at"] if level else 0,
        "next": ({"level": nxt["level"], "at": nxt["at"], "need": nxt["need"]}
                 if nxt else None),
        "pass": [dict(row, bits=pass_bits(row["level"], tier), claimed=row["level"] in taken,
                      open=row["level"] <= level and row["level"] not in taken,
                      items=_item_list(row["items"])) for row in table],
        "mult": PASS_TIER_MULT[tier - 1],
        "mult_next": PASS_TIER_MULT[tier] if tier < len(PASS_TIER_MULT) else None,
        "pass_levels": PASS_LEVELS,
        "pass_total": PASS_TOTAL,
        "tiers": {str(t): TIER_STYLE[t]["ink"] for t in TIER_STYLE},
        "pass_open": len(opened),
        "rooms": rooms,
        "now": int(now.timestamp() * 1000),
        "claimed": len(claimed),
        "bits_earned": bits_earned,
        "stats": {"done": len(claimed), "xp": xp, "pass_done": len(taken),
                  "bits": bits_earned, "fragments": mine, "owed": owed},
    }


# --------------------------------------------------------------------------------- paying
def _pay(db, user_id, bits, items, ref) -> list:
    """BITS on the ledger, items as awards. Same two places the wheel pays into."""
    got = []
    if bits:
        db.add(Ledger(user_id=user_id, spin_id=None, delta=int(bits), reason="quest"))
        got.append({"name": "BITS", "qty": int(bits)})
    for key, qty in (items or {}).items():
        if key in FRAGMENTS:
            made, left = give_fragment(db, user_id, key, int(qty), source="quest")
            got.append({"name": item_name(key), "qty": int(qty)})
            if made:
                got.append({"name": item_name(FRAGMENTS[key]), "qty": made})
        else:
            give_award(db, user_id, key, int(qty), note=ref)
            got.append({"name": item_name(key), "qty": int(qty)})
    return got


def quest_claim(db, user, key, now=None) -> dict:
    """Claim one quest. Everything is recomputed here; the page is only a view."""
    spec = quest_spec(key, now)
    if not spec:
        raise Refused(_why_not(key))
    if spec["tier"] > quest_tier_of(db, user):
        raise Refused("That quest is above your tier.")
    mine = db.execute(select(QuestClaim).where(QuestClaim.user_id == user.id,
                                               QuestClaim.key == spec["key"])).scalars().first()
    if mine:
        raise Refused("Already claimed.")
    stats = room_stats(db, user.id, spec["room"], spec["window"]["start"])
    if not quest_done(stats, spec):
        raise Refused("Not there yet.")
    got = _pay(db, user.id, spec["bits"], spec.get("items") or {}, spec["key"])
    db.add(QuestClaim(user_id=user.id, key=spec["key"], bits=int(spec["bits"]),
                      xp=int(spec["xp"])))
    db.add(XpEvent(user_id=user.id, amount=int(spec["xp"]), reason="quest", ref=spec["key"]))
    db.commit()
    return {"name": spec["name"], "bits": int(spec["bits"]), "xp": int(spec["xp"]),
            "items": got}


def pass_claim(db, user, level=None, everything=False, now=None) -> list:
    """Claim one pass level, or every level the XP already opened."""
    xp = xp_total(db, user.id)
    opened = pass_level(xp)
    taken = pass_taken(db, user.id)
    table = pass_table()
    want = [row for row in table if row["level"] <= opened and row["level"] not in taken]
    if not everything:
        try:
            level = int(level or 0)
        except (TypeError, ValueError):
            level = 0
        if level not in [row["level"] for row in want]:
            raise Refused("That level is not open." if level > opened else "Already claimed.")
        want = [row for row in want if row["level"] == level]
    if not want:
        raise Refused("Nothing to claim on the pass yet.")
    tier = quest_tier_of(db, user)
    got = []
    for row in want:
        bits = pass_bits(row["level"], tier)             # the tier you hold when you claim
        items = _pay(db, user.id, bits, row["items"], "pass%03d" % row["level"])
        db.add(PassClaim(user_id=user.id, level=row["level"]))
        got.append({"level": row["level"], "bits": bits,
                    "items": _item_list(row["items"]), "paid": items})
    db.commit()
    return got


# --------------------------------------------------------------------------------- the API
def lichess_json(path, timeout=25):
    req = urllib.request.Request(LICHESS_API + path,
                                 headers={"User-Agent": "Real Humans quests (site)"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def lichess_text(path, timeout=60):
    """The same call, for the endpoints that answer with one JSON object per line."""
    req = urllib.request.Request(LICHESS_API + path,
                                 headers={"User-Agent": "Real Humans quests (site)"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read().decode("utf-8", "replace")


def fetch_battle(tid, get=None, pause=0.0) -> dict:
    """One battle from Lichess: its name, its card, where our team finished, and every score."""
    get = get or lichess_json
    tid = str(tid or "").strip()
    if len(tid) != 8 or not tid.isalnum():
        raise Refused("A Lichess tournament id is eight letters and digits.")
    meta = get("/tournament/" + tid)
    name = str(meta.get("fullName") or meta.get("name") or "").replace("Team Battle", "").strip()
    start = meta.get("startsAt")
    when = utcnow()
    if isinstance(start, (int, float)):
        when = dt.datetime.fromtimestamp(float(start) / 1000, dt.timezone.utc)
    elif isinstance(start, str) and start:              # Lichess sends either shape
        try:
            when = _aware(dt.datetime.fromisoformat(start.replace("Z", "+00:00")))
        except ValueError:
            pass
    if pause:
        time.sleep(pause)                     # Lichess asks for about a request a second
    teams = get("/tournament/%s/teams" % tid)
    every = teams.get("teams") or []
    ours = None
    for team in every:
        if str(team.get("id") or "") == QUEST_TEAM:
            ours = team
            break
    if ours is None or not (ours.get("players") or []):
        raise Refused("Real Humans were not in that battle.")
    # Lichess nests the account: {"user": {"name": ..., "id": ...}, "score": n}. The list comes
    # back in score order, so a player's place in the team is simply where they sit in it.
    scored = []
    for p in ours.get("players") or []:
        who = p.get("user") or {}
        scored.append((str(who.get("id") or who.get("name") or p.get("name") or ""),
                       int(p.get("score") or 0)))
    scored.sort(key=lambda pair: -pair[1])
    podium = {name_key(p.get("name")): int(p.get("rank") or 0)
              for p in (meta.get("podium") or [])}
    roster = [{"id": who, "score": score, "place": i + 1, "arena": podium.get(name_key(who), 0)}
              for i, (who, score) in enumerate(scored)]
    rank = int(ours.get("rank") or 0)
    division = league_division(name)
    return {"id": tid, "name": name, "at": when, "day": when.date().isoformat(),
            "room": quest_room_of(name), "roster": roster, "players": len(roster),
            "total": sum(score for _, score in scored), "rank": rank, "teams": len(every),
            "division": division,
            "moved": league_move(meta.get("description"), division, rank) if division else 0}


def import_battle(db, tid, room=None, by=0, get=None, pause=0.0, also=None) -> dict:
    """Store one battle and every score in it. Safe to run twice: the second run refreshes."""
    data = fetch_battle(tid, get=get, pause=pause)
    return _store_battle(db, data, room or data["room"], by=by, also=also)


def _store_battle(db, data, room_key, by=0, also=None) -> dict:
    """One fetched battle into the tables, every score with it, plus any vouched-for alt.

    `also` is {handle: user_id} for accounts the admin has approved as somebody's second
    account. They are not rows in `users`, so the roster slot is credited to the owner by hand.
    """
    if room_key not in QUEST_ROOM:
        raise Refused("%r is not one of the seven rooms, so I cannot place it."
                      % (data["name"] or data["id"]))
    battle = db.get(QuestBattle, data["id"])
    if not battle:
        battle = QuestBattle(id=data["id"], added_by=int(by or 0))
        db.add(battle)
    battle.room, battle.name, battle.at, battle.day = (room_key, data["name"], data["at"],
                                                       data["day"])
    battle.players, battle.total = data["players"], data["total"]
    battle.rank, battle.teams = data["rank"], data["teams"]
    battle.division, battle.moved = data["division"], data["moved"]
    users = {name_key(u.lichess_id): u.id for u in db.query(User).all()}
    matched, added = 0, 0

    def score_row(uid, who):
        nonlocal added
        row = db.execute(select(QuestScore).where(QuestScore.battle_id == data["id"],
                                                  QuestScore.user_id == uid)).scalars().first()
        if row:
            row.points, row.room, row.day, row.at = (who["score"], room_key, data["day"],
                                                     data["at"])
            row.place, row.arena = who["place"], who["arena"]
        else:
            db.add(QuestScore(battle_id=data["id"], user_id=uid, room=room_key,
                              day=data["day"], at=data["at"], points=who["score"],
                              place=who["place"], arena=who["arena"]))
            added += 1

    for who in data["roster"]:
        uid = users.get(name_key(who["id"]))
        if not uid:
            continue
        matched += 1
        score_row(uid, who)
    # a second account the admin has vouched for, credited to the person who owns it
    for handle, uid in (also or {}).items():
        hits = [w for w in data["roster"] if name_key(w["id"]) == name_key(handle)]
        if not hits:
            continue
        best = max(hits, key=lambda w: (w["score"], -w["place"]))
        matched += 1
        score_row(uid, best)
    db.commit()
    return {"id": data["id"], "name": data["name"], "room": room_key, "day": data["day"],
            "players": data["players"], "total": data["total"], "matched": matched,
            "new": added, "rank": data["rank"], "teams": data["teams"],
            "division": data["division"], "moved": data["moved"]}


# ------------------------------------------------------------------------- the battle counter
# One press, one player, their own history: the site asks Lichess which tournaments that account
# played, keeps the ones that were Real Humans team battles, and files a score for each. Two
# Lichess calls per battle, so a press looks at a handful of them and the page asks for another
# press if there is more. The queue is rebuilt from the feed every time, which is what stops a
# second sync from adding old battles: anything already scored never enters it.
COUNTER_BUDGET = 8            # battles one press will look at
COUNTER_MAX = 400             # the queue is capped, newest first, so a press stays quick


def alt_handles(db, user) -> list:
    """The account on the player's file, then every second account the admin has vouched for."""
    out = [name_key(user.lichess_id)] if user.lichess_id else []
    rows = db.execute(select(AltRequest.handle)
                      .where(AltRequest.user_id == user.id,
                             AltRequest.state == "approved").order_by(AltRequest.handle)).scalars()
    for handle in rows:
        key = name_key(handle)
        if key and key not in out:
            out.append(key)
    return out


def alt_map(db, user) -> dict:
    """Only the second accounts: the main one is already a row in `users`."""
    main = name_key(user.lichess_id)
    return {h: user.id for h in alt_handles(db, user) if h != main}


def alt_requests(db, user_id=None) -> list:
    q = select(AltRequest).order_by(AltRequest.asked_at.desc())
    if user_id is not None:
        q = q.where(AltRequest.user_id == user_id)
    return db.execute(q).scalars().all()


def counter_ask_alt(db, user, handle) -> dict:
    """A player asks for a second account to be counted. The admin decides, not the player."""
    handle = str(handle or "").strip().lstrip("@")
    if not re.match(r"^[A-Za-z0-9_-]{2,30}$", handle):
        raise Refused("That is not a Lichess username.")
    key = name_key(handle)
    if key == name_key(user.lichess_id):
        raise Refused("That is the account already on your file.")
    owner = db.execute(select(User).where(func.lower(User.lichess_id) == key)).scalars().first()
    if owner and owner.id != user.id:
        raise Refused("That account is another member's. Only the admin can merge two members.")
    row = db.execute(select(AltRequest).where(AltRequest.user_id == user.id,
                                              func.lower(AltRequest.handle) == key)
                     ).scalars().first()
    if row and row.state == "approved":
        raise Refused("The admin has already counted that one for you.")
    if row and row.state == "pending":
        raise Refused("That request is already with the admin.")
    if row:
        row.state, row.note, row.asked_at, row.decided_at = "pending", "", utcnow(), None
    else:
        db.add(AltRequest(user_id=user.id, handle=handle))
    db.commit()
    return {"handle": handle, "state": "pending"}


def counter_decide(db, admin, rid, action, note="") -> dict:
    """Approve, deny, or take back an approval."""
    row = db.get(AltRequest, int(rid or 0))
    if not row:
        raise Refused("There is no such request.")
    if action == "approve":
        if row.state == "approved":
            raise Refused("That one is already counted.")
        row.state = "approved"
    elif action == "deny":
        if row.state == "denied":
            raise Refused("That one is already denied.")
        row.state = "denied"
    elif action == "revoke":
        if row.state != "approved":
            raise Refused("That one is not approved, so there is nothing to take back.")
        row.state = "denied"
    else:
        raise Refused("Approve, deny or revoke.")
    row.note = str(note or "")[:240]
    row.decided_at = utcnow()
    row.decided_by = int(getattr(admin, "id", 0) or 0)
    db.commit()
    return {"id": row.id, "handle": row.handle, "state": row.state}


def _feed_when(value):
    if isinstance(value, (int, float)):
        return dt.datetime.fromtimestamp(float(value) / 1000, dt.timezone.utc)
    if isinstance(value, str) and value:
        try:
            return _aware(dt.datetime.fromisoformat(value.replace("Z", "+00:00")))
        except ValueError:
            return None
    return None


def _ours(teams) -> bool:
    """Was Real Humans one of the teams in this team battle, according to the feed line?"""
    if isinstance(teams, dict):
        teams = list(teams)
    for team in teams or []:
        bits = ([str(team.get("id") or ""), str(team.get("name") or "")]
                if isinstance(team, dict) else [str(team)])
        for bit in bits:
            # "real-humans", "Real Humans" and "REAL_HUMANS" are one team
            low = name_key(bit).replace(" ", "-").replace("_", "-")
            if low == QUEST_TEAM or QUEST_TEAM in low or "real-humans" in low:
                return True
    return False


def _feed_battles(text) -> list:
    """The Real Humans team battles in a tournament history, newest first.

    The feed is one JSON object per line: `{"tournament": {...}, "score": n, "rank": n}`. Only
    the team battles we were in are kept — everything else on the account's record is somebody
    else's arena and has no room to be filed in.
    """
    out, seen = [], set()
    for line in str(text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            data = json.loads(line)
        except ValueError:
            continue
        if not isinstance(data, dict):
            continue
        tour = data.get("tournament") if isinstance(data.get("tournament"), dict) else {}
        team = tour.get("teamBattle") or data.get("teamBattle") or {}
        if not isinstance(team, dict) or not _ours(team.get("teams")):
            continue
        tid = str(tour.get("id") or data.get("id") or "")
        if len(tid) != 8 or not tid.isalnum() or tid in seen:
            continue
        seen.add(tid)
        when = _feed_when(tour.get("startsAt"))
        out.append({"id": tid,
                    "name": str(tour.get("fullName") or tour.get("name") or "")[:120],
                    "at": when})
    out.sort(key=lambda row: (row["at"] is not None, row["at"]), reverse=True)
    return out


def counter_queue(db, user) -> list:
    return db.execute(select(CounterItem)
                      .where(CounterItem.user_id == user.id, CounterItem.state == "pending")
                      .order_by(CounterItem.at.desc())).scalars().all()


def counter_refresh(db, user, feed=None, now=None) -> dict:
    """Rebuild the queue from every account that counts as this player.

    Every handle is walked, not just the one on the file: a second account the admin has approved
    brings its own history with it, and a battle only that account played still belongs to the
    person who owns it. Old battles never come back into the queue once they are on the books.
    """
    handles = alt_handles(db, user)
    if not handles:
        raise Refused("There is no Lichess account on your file to count.")
    found, seen = [], set()
    for i, handle in enumerate(handles):
        if isinstance(feed, dict):
            text = feed.get(handle, feed.get("*", ""))
        elif isinstance(feed, str):
            text = feed if i == 0 else ""
        else:
            text = lichess_text("/user/%s/tournament/played" % urllib.parse.quote(handle))
        for row in _feed_battles(text):
            if row["id"] in seen:
                continue
            seen.add(row["id"])
            found.append(row)
    found.sort(key=lambda row: (row["at"] is not None, row["at"]), reverse=True)
    have = {tid for tid, in db.execute(select(QuestScore.battle_id)
                                       .where(QuestScore.user_id == user.id)).all()}
    known = [row for row in found if row["id"] in have]
    queue = [row for row in found if row["id"] not in have][:COUNTER_MAX]
    db.query(CounterItem).filter(CounterItem.user_id == user.id).delete()
    for row in queue:
        db.add(CounterItem(user_id=user.id, battle_id=row["id"], name=row["name"],
                           at=row["at"], state="pending"))
    db.commit()
    return {"found": len(found), "known": len(known), "queued": len(queue),
            "more": max(0, len(found) - len(known) - len(queue))}


def counter_summary(db, user, board, now=None) -> dict:
    """What the page shows after a press: every room's totals, and everything now claimable."""
    now = _aware(now or utcnow())
    season = period_window("seasonal", now)["start"]
    rooms, ready = [], []
    for room in board["rooms"]:
        key = room["key"]
        this_season = room_stats(db, user.id, key, since=season)
        here = [q for q in room["quests"] if q["progress"]["done"] and not q["claimed"]]
        ready += [{"key": q["key"], "name": q["name"], "tier": q["tier"], "bits": q["bits"],
                   "xp": q["xp"], "room": key, "room_name": room["name"]} for q in here]
        rooms.append({"key": key, "name": room["name"], "tier": board["tier"],
                      "battles": room["stats"]["battles"], "points": room["stats"]["points"],
                      "best": room["stats"]["best"], "season": this_season["points"],
                      "ready": len(here), "periods": len(room["quests"])})
    return {"rooms": rooms, "ready": ready, "xp": board["xp"], "level": board["level"],
            "level_at": board["level_at"], "next": board.get("next"),
            "open": board["pass_open"], "tier": board["tier"], "tier_name": board["tier_name"],
            "season": {"start": int(season.timestamp() * 1000),
                       "points": sum(r["season"] for r in rooms)}}


def counter_sync(db, user, fresh=False, budget=None, feed=None, chase=None, now=None) -> dict:
    """Count a batch of the player's battles. Call it again while `left` is not zero."""
    now = _aware(now or utcnow())
    budget = max(1, min(int(budget or COUNTER_BUDGET), COUNTER_MAX))
    refreshed = None
    queue = counter_queue(db, user)
    if fresh or not queue:
        refreshed = counter_refresh(db, user, feed=feed, now=now)
        queue = counter_queue(db, user)
    total = (refreshed or {}).get("queued", 0)
    handles = set(alt_handles(db, user))
    done, skipped = [], []
    for row in queue[:budget]:
        try:
            data = fetch_battle(row.battle_id, get=chase)
        except Refused as exc:
            row.state, row.note = "skipped", str(exc.message)[:200]
            skipped.append({"id": row.battle_id, "name": row.name, "why": exc.message})
            continue
        except Exception:                                     # noqa: BLE001
            row.state, row.note = "skipped", "Lichess did not answer"
            skipped.append({"id": row.battle_id, "name": row.name,
                            "why": "Lichess did not answer"})
            continue
        room_key = data["room"]
        if room_key not in QUEST_ROOM:
            row.state, row.note = "skipped", "no room matches that name"
            skipped.append({"id": row.battle_id, "name": row.name,
                            "why": "%s is not a palace room" % (data["name"] or row.battle_id)})
            continue
        _store_battle(db, data, room_key, by=user.id, also=alt_map(db, user))
        row.state, row.note = "done", room_key
        mine = [w["score"] for w in data["roster"] if name_key(w["id"]) in handles]
        done.append({"id": row.battle_id, "name": data["name"], "room": room_key,
                     "day": data["day"], "points": max(mine) if mine else 0})
    db.commit()
    board = quest_board(db, user, now=now)
    left = len(counter_queue(db, user))
    return {"refreshed": refreshed, "done": done, "skipped": skipped, "left": left,
            "total": total, "summary": counter_summary(db, user, board, now=now),
            "alts": [{"handle": r.handle, "state": r.state, "note": r.note or "",
                      "at": int(_aware(r.asked_at).timestamp() * 1000) if r.asked_at else 0}
                     for r in alt_requests(db, user.id)]}


MAX_SUBMIT = 8


def quest_submit(db, user, ids, room=None, key=None) -> dict:
    """A player hands in the battles that should count for the quest they clicked.

    Lichess is asked for the score, so the site never takes a number on trust. A battle
    that belongs to another room is still recorded (it is real work) but it is reported as
    belonging somewhere else, and it cannot finish this quest.
    """
    spec = None
    if key:
        spec = quest_spec(key)
        if not spec:
            raise Refused("There is no quest with that name.")
        if spec["tier"] > quest_tier_of(db, user):
            raise Refused("That quest is above your tier.")
        room = spec["room"]
    if room and room not in QUEST_ROOM:
        raise Refused("There is no room called that.")
    ids = split_ids(ids)[:MAX_SUBMIT]
    if not ids:
        raise Refused("Paste a battle id first.")
    results = []
    for tid in ids:
        try:
            got = import_battle(db, tid, by=user.id, pause=0.35)
            mine = db.execute(select(QuestScore).where(QuestScore.battle_id == got["id"],
                                                       QuestScore.user_id == user.id)
                              ).scalars().first()
            if not mine:
                results.append({"ok": False, "note": "%s: @%s was not in the Real Humans team."
                                % (got["name"] or tid, user.lichess_id)})
            elif room and got["room"] != room:
                results.append({"ok": False, "note": "%s was filed under the %s, not here."
                                % (got["name"] or tid, QUEST_ROOM[got["room"]]["name"])})
            else:
                results.append({"ok": True, "note": "%s \u00b7 you scored %s"
                                % (got["name"] or tid, "{:,}".format(int(mine.points or 0)))})
        except Refused as exc:
            results.append({"ok": False, "note": "%s: %s" % (tid, exc.message)})
        except Exception as exc:                              # noqa: BLE001
            results.append({"ok": False, "note": "%s: Lichess did not answer (%s)."
                            % (tid, exc.__class__.__name__)})
    board = quest_board(db, user)
    room_now = [r for r in board["rooms"] if r["key"] == (room or "")][0] if room else None
    ready = (sum(1 for q in room_now["quests"] if q["progress"]["done"] and not q["claimed"])
             if room_now else 0)
    said = {"results": results, "board": board, "ready": ready}
    if spec:
        stats = room_stats(db, user.id, spec["room"])
        prog = quest_progress(stats, spec)
        said["quest"] = {"key": spec["key"], "pct": prog["pct"], "done": prog["done"],
                         "note": prog["note"]}
    return said


def quest_reset(db) -> dict:
    """Wipe everything the palace has produced, so testing starts from nothing.

    BITS paid by quests leave the ledger, items they handed over leave the list, and the
    battles go back to being just battles. Wheel spins are not touched.
    """
    counts = {"battles": db.query(QuestBattle).delete(),
              "queue": db.query(CounterItem).delete(),
              "alts": db.query(AltRequest).delete(),
              "scores": db.query(QuestScore).delete(),
              "claims": db.query(QuestClaim).delete(),
              "xp": db.query(XpEvent).delete(),
              "pass": db.query(PassClaim).delete(),
              "bits": db.query(Ledger).filter(Ledger.reason == "quest").delete(),
              "awards": db.query(Award).filter(Award.spin_id.is_(None)).delete(),
              "fragments": db.query(Fragment).filter(Fragment.source == "quest").delete()}
    meta_set(db, "quest_report", "")
    db.commit()
    return counts


def quest_admin_card(db) -> str:
    """The admin's window on quests: import a battle, see what came in, who is climbing."""
    try:
        report = json.loads(meta_get(db, "quest_report", "") or "{}")
    except ValueError:
        report = {}
    battles = db.execute(select(QuestBattle).order_by(QuestBattle.at.desc())
                         .limit(10)).scalars().all()
    names = {u.id: (u.display or u.lichess_id) for u in db.query(User).all()}
    xp_rows = db.execute(select(XpEvent.user_id, func.sum(XpEvent.amount))
                         .group_by(XpEvent.user_id)
                         .order_by(func.sum(XpEvent.amount).desc()).limit(8)).all()
    claims = db.execute(select(QuestClaim).order_by(QuestClaim.at.desc())
                        .limit(10)).scalars().all()
    counts = {u.id: 0 for u in db.query(User).all()}
    for uid, in db.execute(select(QuestClaim.user_id)).all():
        counts[uid] = counts.get(uid, 0) + 1

    def when(value):
        return _aware(value).strftime("%d %b %H:%M") if value else ""

    room_opts = "".join('<option value="%s">%s</option>' % (r["key"], esc(r["name"]))
                        for r in QUEST_ROOMS)
    battle_rows = "".join(
        "<tr><td class=mono>%s</td><td>%s</td><td>%s</td><td class=mono>%d</td>"
        "<td class=mono>%d</td></tr>"
        % (when(b.at), esc(QUEST_ROOM.get(b.room, {}).get("name", b.room or "")),
           esc(b.name or b.id), int(b.players or 0), int(b.total or 0))
        for b in battles) or "<tr><td colspan=5 class=hint>Nothing imported yet.</td></tr>"
    xp_html = "".join(
        "<tr><td>@%s</td><td class=mono>%s</td><td class=mono>%d</td><td class=mono>%d</td></tr>"
        % (esc(names.get(uid, "?")), "{:,}".format(int(xp or 0)), pass_level(int(xp or 0)),
           counts.get(uid, 0))
        for uid, xp in xp_rows) or "<tr><td colspan=4 class=hint>No XP yet.</td></tr>"
    claim_rows = "".join(
        "<tr><td class=mono>%s</td><td>@%s</td><td>%s</td><td class=mono>%s</td>"
        "<td class=mono>%d</td></tr>"
        % (when(c.at), esc(names.get(c.user_id, "?")), esc((quest_spec(c.key) or {}).get("name", c.key)),
           "{:,}".format(int(c.bits or 0)), int(c.xp or 0))
        for c in claims) or "<tr><td colspan=5 class=hint>Nobody has claimed a quest yet.</td></tr>"
    said = ""
    if report.get("results"):
        rows = report["results"]
        good = sum(1 for r in rows if r.get("ok"))
        said = ('<p class=hint><b>Last import:</b> %d of %d battles in. %s</p>'
                % (good, len(rows), " ".join(
                    esc("%s%s" % ("" if r.get("ok") else "\u2717 ", r.get("note", "")))
                    for r in rows[:6])))
    alt_rows = []
    for row in alt_requests(db):
        buttons = ""
        if row.state == "pending":
            buttons = ("""<form method=post action="/admin/counter/alt" style="display:inline">
  <input type=hidden name=id value="%d"><input type=hidden name=action value=approve>
  <button class=primary>Count it</button></form>
<form method=post action="/admin/counter/alt" style="display:inline">
  <input type=hidden name=id value="%d"><input type=hidden name=action value=deny>
  <button>Deny</button></form>""" % (row.id, row.id))
        elif row.state == "approved":
            buttons = ("""<form method=post action="/admin/counter/alt" style="display:inline">
  <input type=hidden name=id value="%d"><input type=hidden name=action value=revoke>
  <button>Take it back</button></form>""" % row.id)
        alt_rows.append("<tr><td>@%s</td><td>@%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
                        % (esc(names.get(row.user_id, "?")), esc(row.handle), esc(row.state),
                           when(row.asked_at), buttons))
    alts_html = ("".join(alt_rows) or
                 "<tr><td colspan=5 class=hint>Nobody has asked for a second account.</td></tr>")
    said_alts = meta_get(db, "counter_said", "") or ""
    alts_all = ('<p class=hint style="margin:4px 0 0">%s</p>' % esc(said_alts)) if said_alts else ""
    return """
<div class="card" style="margin-bottom:18px"><div class=lab>Quests</div>
  <p class=hint style="margin:6px 0 0">Paste the ids of battles Real Humans played. The site asks
  Lichess for the team's scores and files them under the room that matches the battle's name:
  every quest is then measured from those rows, so nothing needs typing twice. One battle counts
  once however many times it is imported. Players hand in their own battles by clicking the
  quest they are chasing inside a room.</p>
  %s
  <form method=post action="/admin/quests/import" style="margin-top:12px">
    <div class=lab>Battle ids</div>
    <textarea name=ids rows=3 placeholder="QCtdnS63, 4eDwGqF2"
      style="width:100%%;margin:6px 0;font:inherit;background:#0e131c;color:var(--ink);
      border:1px solid var(--line);border-radius:10px;padding:8px"></textarea>
    <div style="display:flex;gap:10px;flex-wrap:wrap;align-items:center">
      <select name=room style="font:inherit;background:#0e131c;color:var(--ink);
        border:1px solid var(--line);border-radius:10px;padding:7px">
        <option value="">Room from the battle's name</option>%s
      </select>
      <button class=primary>Import</button>
      <a class=btn href="/quests">Palace</a>
      <a class=btn href="/quests/pass">XP Pass</a>
    </div>
  </form>
  <form method=post action="/admin/quests/reset" style="margin-top:12px"
    onsubmit="return confirm('Wipe every quest, claim, quest XP, quest BITS and quest item?')">
    <button>Reset all quests (testing)</button>
    <span class=hint>Empties the battles, the claims and the pass. Wheel spins are untouched.</span>
  </form>
  <div class=lab style="margin-top:18px">Second accounts</div>
  <table style="margin-top:6px"><thead><tr><th>Player</th><th>Second account</th><th>State</th>
  <th>Asked</th><th></th></tr></thead><tbody>%s</tbody></table>%s
  <div class=lab style="margin-top:14px">XP, top eight</div>
  <table><thead><tr><th>Player</th><th>XP</th><th>Level</th><th>Claims</th></tr></thead>
  <tbody>%s</tbody></table>
  <div class=lab style="margin-top:18px">Battles on record</div>
  <table><thead><tr><th>When</th><th>Room</th><th>Battle</th><th>Ours</th><th>Points</th></tr>
  </thead><tbody>%s</tbody></table>
  <div class=lab style="margin-top:18px">Last claims</div>
  <table><thead><tr><th>When</th><th>Player</th><th>Quest</th><th>BITS</th><th>XP</th></tr>
  </thead><tbody>%s</tbody></table>
</div>
""" % (said, room_opts, alts_html, alts_all, xp_html, battle_rows, claim_rows)


# ------------------------------------------------------------------------------------- artwork
# Eleven pictures, all hosted: the seven rooms and the four doors, as they were uploaded. A room
# hero is 1200 CSS px wide and a laptop asks for 2400 device px, so the rooms carry a second
# candidate - our own 2400 px cut of the same painting - and the browser takes it on a dense
# screen. The card sheet is the only picture still kept here, because it is small and nobody else
# has it. A picture that is added to static/art/ but never pushed to the repo 404s on the live
# site, which is how the two palace doors broke; anything new goes on file.garden instead.
ART_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static", "art")
ART_BASE = env("BS_ART_BASE", "").rstrip("/")
ART_URLS = {
    "room-ultra": "https://file.garden/aXyAIaNEvBOU0EBr/Ultrabullet%20Tower.png",
    "room-rl": "https://file.garden/aXyAIaNEvBOU0EBr/Rapid%20League%20Atrium.png",
    "room-bundes": "https://file.garden/aXyAIaNEvBOU0EBr/Bundesliga%20Bastion.png",
    "room-lmao": "https://file.garden/aXyAIaNEvBOU0EBr/LMAO%20Pavilion.png",
    "room-gp": "https://file.garden/aXyAIaNEvBOU0EBr/Gates%20of%20GP.png",
    "room-rapid8": "https://file.garden/aXyAIaNEvBOU0EBr/Realm%20of%20Rapid%208%2B0.png",
    "room-frcc": "https://file.garden/aXyAIaNEvBOU0EBr/FRC%20Fortress.png",
    "portal-palace": "https://file.garden/aXyAIaNEvBOU0EBr/Palace%20of%20Quests.png",
    "portal-wheel": "https://file.garden/aXyAIaNEvBOU0EBr/Mystery%20BITS%20Wheel.png",
    "portal-pass": "https://file.garden/aXyAIaNEvBOU0EBr/XP%20Pass.png",
    "portal-counter": "https://file.garden/aXyAIaNEvBOU0EBr/Battle%20Counter.png",
}
ART_WIDE = 2400          # the width of our own cut of a room, in the sprite folder


def art_url(name):
    """Where that picture is: the host if it is hosted, our own folder if it is not."""
    return ART_URLS.get(name) or ("%s/art/%s.webp" % (ART_BASE, name))


def art_local(name):
    return "%s/art/%s.webp" % (ART_BASE, name)


def hero_img(key):
    """The room's picture, with a 2400 px candidate for a screen of two device pixels to one."""
    name = "room-" + key
    src = art_url(name)
    if ART_BASE or os.path.isfile(os.path.join(ART_DIR, name + ".webp")):
        # __CUT_ is stood in for our own file after the hosted one has been swapped in, so the
        # two candidates cannot end up being the same URL
        return ('<img src="%s" srcset="%s 1672w, __CUT_%s__ %dw" '
                'sizes="(min-width:1280px) 1200px, calc(100vw - 40px)" alt="" decoding=async>'
                % (src, src, name, ART_WIDE))
    return '<img src="%s" alt="" decoding=async>' % src


# ===================================================================== the realm
# One door in, then the two worlds. Everything below is presentation: the numbers all come
# from quest_board(), so the realm, the palace, a room and the pass can never disagree.

ROOM_ACCENT = {
    "ultra": ("#63d6ef", "#1d6a7d"),
    "rl": ("#8fb8ea", "#2f5a86"),
    "bundes": ("#e8a76b", "#8a4a1f"),
    "lmao": ("#bda2f2", "#54407e"),
    "gp": ("#e9cb6d", "#8a6a1d"),
    "rapid8": ("#7fd6a8", "#2f7a52"),
    "frcc": ("#e893ab", "#7d3350"),
}


def fmt(n) -> str:
    return "{:,}".format(int(n or 0))


def accent_of(room_key) -> str:
    one, two = ROOM_ACCENT.get(room_key, ("#e6b768", "#8a5f22"))
    return "style=\"--acc:%s;--acc2:%s\"" % (one, two)


TESTBAR = """<div class=testbar><div class=ttag>Testing</div><div class=tbody>
<b>Nothing here is real yet.</b>
<p>Quests are still being built. Do not claim anything you want to keep: every claim, every
BITS and every point of XP is wiped the day the palace opens for real.</p></div></div>"""


def top_bar(mark, user, pills="", links="", href="/"):
    """The corner of every page: the plain name goes to the realm, the coloured name goes to
    whatever the page below belongs to — a wheel, the palace, the pass."""
    label = ""
    if mark:
        label = (' &middot; <a class="brand mk" href="%s" title="%s"><b>%s</b></a>'
                 % (esc(href), esc(mark), esc(mark)))
    return ('<header class=top><a class=brand href="/" title="Back to the realm">Real Humans</a>'
            '%s<div class=spacer></div><span class=pill>@%s</span>%s%s</header>'
            % (label, esc(user.display or user.lichess_id), pills, links))


def realm_page(user, payload, admin=False, banner="") -> str:
    links = (('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    pills = ('<span class="pill acc">Tier %d &middot; %s</span>'
             % (payload["tier"], esc(payload["tier_name"])))
    body = (REALM_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("Realm", user, pills, links, href="/"))
            .replace("__NAME__", esc(user.display or user.lichess_id))
            .replace("__TIERLINE__", esc(payload["tier_long"]))
            .replace("__READY__", str(payload.get("ready") or 0))
            .replace("__LEVEL__", str(payload.get("level") or 0)))
    return page(body, title="Real Humans Realm", wheel=4, banner=banner)


REALM_PAGE = """<style>__CSS__</style>
__TOP__
<section class=realmhead>
  <div class=lab>Real Humans</div>
  <h1>The Realm</h1>
  <p class=rhint>Two doors are open. More will be cut into the wall when they are ready.</p>
</section>

<div class=portals>
  <a class="portal" href="/wheel">
    <img src="/art/portal-wheel.webp" alt="The Mystery BITS Wheel">
    <div class=ptxt><span class=plab>World I</span>
      <h2>Mystery BITS Wheel</h2>
      <p>Three wheels of rising stakes, a progressive jackpot that belongs to nobody until
      somebody lands on it, and fragments that turn into Boosters.</p>
      <span class=pgo>Enter &rarr;</span></div>
  </a>
  <a class="portal" href="/quests">
    <img src="/art/portal-palace.webp" alt="The Palace of Quests">
    <div class=ptxt><span class=plab>World II &middot; in testing</span>
      <h2>Palace of Quests</h2>
      <p>Seven rooms, seven tiers and a long golden pass. Play the battles you already play,
      hand in the ids, and take what the rooms have piled up for you.</p>
      <span class=pgo>Enter &rarr;</span></div>
  </a>
  <div class="portal soon">
    <div class=soonart><span>?</span></div>
    <div class=ptxt><span class=plab>World III</span>
      <h2>Not built yet</h2>
      <p>When it is, it will stand here with its own door.</p></div>
  </div>
</div>

<div class="card realmfoot">
  <div class=lab>Where you stand</div>
  <p>@__NAME__ &middot; __TIERLINE__ &middot; pass level __LEVEL__.
  __READY__ quests are ready to claim right now.</p>
</div>
<footer>Real Humans Realm &middot; two doors, more to come</footer>
"""


def reset_form() -> str:
    """Only while the palace is being tested: take everything it has made back out."""
    return ("""<form class=resetform method=post action="/admin/quests/reset"
  onsubmit="return confirm('Wipe every quest, claim, quest XP, quest BITS and quest item?')">
  <button type=submit>Reset all quests (admin, testing)</button>
  <span class=hint>Empties the battles, the claims, the pass and the quest BITS. Wheel
  spins are untouched.</span></form>""")


def palace_page(user, board, admin=False, banner="") -> str:
    links = ('<button class="btn" id=mystats type=button>My stats</button>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    pills = ('<span class="pill acc">Tier %d &middot; %s</span>'
             % (board["tier"], esc(board["tier_name"])))
    ready = sum(1 for r in board["rooms"] for q in r["quests"]
                if not q["claimed"] and q["progress"]["done"])
    cards = []
    for room in board["rooms"]:
        mine = sum(1 for q in room["quests"] if not q["claimed"] and q["progress"]["done"])
        cards.append("""
  <a class=roomcard href="/quests/%s" %s>
    %s<img src="/art/room-%s.webp" alt="" loading=lazy>
    <div class=rbody><span class=rlabel>%s points &middot; best %s</span>
      <h3>%s</h3><p>%s</p>
      <span class=rgo>%s</span></div>
  </a>""" % (room["key"], accent_of(room["key"]),
             '<i class=rdot title="quests ready to claim"></i>' if mine else "",
             room["key"],
             fmt(room["stats"]["points"]), fmt(room["stats"]["best"]), esc(room["name"]),
             esc(room["blurb"]),
             ("%d ready to claim" % mine) if mine else ("Enter" if room["stats"]["battles"]
                                                        else "No battles yet")))
    body = (PALACE_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("Palace of Quests", user, pills, links, href="/quests"))
            .replace("__TEST__", TESTBAR)
            .replace("__TIER__", str(board["tier"]))
            .replace("__TIERLINE__", esc(board["tier_long"]))
            .replace("__LEVEL__", str(board["level"]))
            .replace("__XP__", fmt(board["xp"]))
            .replace("__READY__", str(ready))
            .replace("__ROOMS__", "".join(cards))
            .replace("__PASSOPEN__", ("%d open levels" % board["pass_open"])
                     if board["pass_open"] else "nothing open yet")
            .replace("__PASSTOTAL__", fmt(pass_total(board["tier"])))
            .replace("__PASSDOT__", '<i class=rdot title="levels ready to claim"></i>'
                     if board["pass_open"] else "")
            .replace("__CNTDOT__", '<i class=rdot title="quests ready to claim"></i>'
                     if ready else "")
            .replace("__COUNTLINE__",
                     "%s battles on the books \u00b7 %s points"
                     % (fmt(sum(r["stats"]["battles"] for r in board["rooms"])),
                        fmt(sum(r["stats"]["points"] for r in board["rooms"]))))
            .replace("__RESET__", (reset_form() if admin else ""))
            .replace("__ARTPASS__", art_url("portal-pass"))
            .replace("__ARTCNT__", art_url("portal-counter")))
    return page(body + STATS_MODAL + MY_STATS_JS, title="Real Humans Realm · Palace of Quests",
                wheel=4, banner=banner)


PALACE_PAGE = """<style>__CSS__</style>
__TOP__
__TEST__
__RESET__
<div class=lobbyhead>
  <div>
    <div class=lab>Palace of Quests</div>
    <h1>Seven rooms, one pass</h1>
    <p class=rhint>Every room counts the same thing: the points Lichess gives you in a battle,
    on how many days you turned up, and how long your runs are. Nothing here looks at a rating.
    You are tier __TIER__ (__TIERLINE__), so you see tier __TIER__ and every tier under it.</p>
  </div>
  <div class=lobbystats>
    <div><b>__LEVEL__</b><span>pass level</span></div>
    <div><b>__XP__</b><span>XP</span></div>
    <div><b>__READY__</b><span>ready to claim</span></div>
  </div>
</div>

<div class=bigportals>
  <a class="bigportal" href="/quests/pass" style="--pacc:#f2c14e">
    __PASSDOT__<img src="__ARTPASS__" alt="" loading=lazy>
    <div class=btxt><span class=blab>__PASSOPEN__ &middot; __PASSTOTAL__ at your tier</span>
      <h3>The golden pass</h3>
      <p>Two hundred levels in two laps, claimed by hand, fed only by quest XP. A whole Booster
      every fourth level, a pack every twenty-fifth, the whole shelf at the hundredth and a bigger
      one at the two hundredth.</p>
      <span class=bgo>Climb it &rarr;</span></div>
  </a>
  <a class="bigportal" href="/quests/counter" style="--pacc:#8fd3e8">
    __CNTDOT__<img src="__ARTCNT__" alt="" loading=lazy>
    <div class=btxt><span class=blab>__COUNTLINE__</span>
      <h3>The counting room</h3>
      <p>One button and your own Lichess record is walked for Real Humans team battles. Every score
      is filed in its room, every clock reads from its own opening bell, and the seven rooms below
      update themselves.</p>
      <span class=bgo>Count my battles &rarr;</span></div>
  </a>
</div>

<div class=rooms>__ROOMS__</div>

<details class="card how" style="margin-top:22px"><summary>How the quests work</summary>
<p><b>Seven rooms.</b> A battle is filed under the room its name matches: LMAO, GP Chess,
rapid 8+0, anything with ULTRAbullet or Ultra League in it, Rapid League, Bundesliga, FRCC. The
name comes from Lichess, not from you.</p>
<p><b>Seven tiers.</b> Your tier is the hierarchical title in the BITS Bank: Aspirant to Inner
Member is tier 1, Core Member and Steward 2, Manager and Grand Manager 3, Leader 4, Elder,
Patriarch and Ancestor 5, Immortal Disciple 6, Heavenly Guardian and above 7. Each tier has its
own colour, taken from the bank, so a wall of cards tells you what is big and what is small at a
glance. The lotus is tier 6 and the bolt is tier 7.</p>
<p><b>Handing in a battle.</b> Click the quest you are chasing, paste the ids of the battles
that should count, and the site asks Lichess for your score itself. A battle only counts once
however many times it is handed in.</p>
<p><b>Or let the counting room do it.</b> The <a href="/quests/counter">counting room</a> has one
button: it walks your own Lichess record, keeps the Real Humans team battles, and files every score
in its room. All seven rooms update at once, nothing is counted twice, and a second account can be
added if the admin agrees to it.</p>
<p><b>Seven clocks.</b> The seven cards of a tier run from a day to never: daily (midnight
UTC), three days, weekly (Monday), monthly (the 1st), seasonal (the 1st of March, June,
September and December), yearly (1 January) and permanent. When a window turns over its quest
comes back with a slightly different number &mdash; a threshold moves about a fifth either
way, and it is the same number for everyone until then. The permanent card is the room's own
total, so it never moves and never expires. A league room plays one fixture a week, so its
ladder starts at the weekly clock rather than the daily one.</p>
<p><b>XP, and only XP, feeds the pass.</b> A daily pays 25 and a permanent a thousand, at
every tier, so an Inner Member walks the pass as fast as an Elder does. Tier buys bigger
prizes, not faster XP.</p>
</details>
<footer>Real Humans &middot; Palace of Quests &middot; points are the score Lichess shows</footer>
"""


# --------------------------------------------------------------------------- the room page
COUNTER_CSS = """
.cnthead{text-align:center;margin:26px 0 20px}
.cnthead h1{font-family:Georgia,serif;font-weight:400;font-size:clamp(2rem,4.6vw,2.9rem);
  margin:6px 0 10px}
.cnt-main{padding:22px;border-color:rgba(230,183,104,.35)}
.cnt-who{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px 20px;
  margin-bottom:18px}
.cnt-who b{display:block;font-family:Georgia,serif;font-size:1.16rem;margin-top:3px}
.cnt-go{display:flex;gap:14px;align-items:center;flex-wrap:wrap}
.cnt-go .btn{padding:13px 22px;font-size:1rem}
.btn[disabled]{opacity:.5;cursor:default}
.cnt-bar{position:relative;height:7px;border-radius:5px;background:rgba(255,255,255,.08);
  overflow:hidden;margin:16px 0 10px}
.cnt-bar i{display:block;height:100%;width:0;border-radius:5px;
  background:linear-gradient(90deg,#8a5f22,#e6b768,#f7e8b6);transition:width .35s ease}
.cnt-log{list-style:none;margin:12px 0 0;padding:0;max-height:220px;overflow:auto;
  font-size:.86rem;line-height:1.6;border-top:1px solid var(--line);
  border-bottom:1px solid var(--line)}
.cnt-log:empty{display:none}
.cnt-log li{padding:4px 2px;border-bottom:1px dotted rgba(255,255,255,.06);
  font-variant-numeric:tabular-nums}
.cnt-log li.ok{color:#9ae6b4}
.cnt-log li.no{color:#fca5a5}
.cnt-log li.said{color:var(--muted)}
.cnt-stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:12px;
  margin:16px 0}
.cnt-stats div{border:1px solid var(--line);border-radius:14px;padding:14px 16px;
  background:#12100c}
.cnt-stats b{display:block;font-family:Georgia,serif;font-size:1.5rem;
  font-variant-numeric:tabular-nums}
.cnt-stats span{color:var(--muted);font-size:.78rem}
.cnt-open{display:grid;gap:10px}
.cnt-q{display:grid;grid-template-columns:10px minmax(0,1fr) 96px;
  gap:12px;align-items:center;border:1px solid var(--line);border-radius:12px;
  padding:10px 12px;background:#12100c}
.cnt-q .dot{width:10px;height:10px;border-radius:50%}
.cnt-q .qm{display:block;color:var(--muted);font-size:.76rem;margin-top:2px}
.cnt-q .cntclaim{margin:0;text-align:right}
.cnt-table{font-size:.88rem}
.cnt-table th{font-size:.7rem;letter-spacing:.12em;text-transform:uppercase;color:var(--muted);
  text-align:right;font-weight:400}
.cnt-table th:first-child,.cnt-table td:first-child{text-align:left}
.cnt-table td{text-align:right;font-variant-numeric:tabular-nums;padding:7px 4px;
  border-top:1px solid rgba(255,255,255,.06)}
.cnt-table td.hot{color:#f7dc8a}
.cnt-table td.dim{color:var(--muted)}
.cnt-alt{display:grid;gap:12px}
.cnt-alt .row{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.cnt-alt input{font:inherit;background:#0e131c;color:var(--ink);border:1px solid var(--line);
  border-radius:10px;padding:10px 12px;min-width:210px}
.cnt-alt ul{list-style:none;margin:10px 0 0;padding:0;display:grid;gap:6px;font-size:.88rem}
.cnt-alt li{display:flex;gap:10px;align-items:baseline;flex-wrap:wrap}
.cnt-alt .tag{font-size:.66rem;letter-spacing:.1em;text-transform:uppercase;padding:2px 7px;
  border-radius:6px;border:1px solid var(--line);color:var(--muted)}
.cnt-alt .tag.ok{color:#9ae6b4;border-color:rgba(154,230,180,.4)}
.cnt-alt .tag.wait{color:#f7dc8a;border-color:rgba(247,220,138,.4)}
.cnt-alt .tag.no{color:#fca5a5;border-color:rgba(252,165,165,.4)}
@media (max-width:620px){.cnt-q{grid-template-columns:10px minmax(0,1fr)}
  .cnt-q .cntclaim{grid-column:2;text-align:left}}
"""


def _counter_open_html(summary) -> str:
    rows = []
    for q in summary["ready"]:
        rows.append("""<div class=cnt-q>
  <span class=dot style="background:%s"></span>
  <div><b>%s</b><span class=qm>%s &middot; tier %d &middot; %s BITS &middot; %d XP</span></div>
  <form method=post action=/api/quests/claim class=cntclaim data-key="%s">
    <button class=primary>Claim</button></form>
</div>""" % (TIER_STYLE[q["tier"]]["ink"], esc(q["name"]), esc(q["room_name"]), q["tier"],
             fmt(q["bits"]), q["xp"], esc(q["key"])))
    return "".join(rows) or ('<p class=hint>Nothing yet. Count some battles, or play one tonight '
                             'and count it tomorrow.</p>')


def _counter_rooms_html(summary) -> str:
    rows = []
    for room in summary["rooms"]:
        rows.append("<tr><td>%s</td><td>%d</td><td>%s</td><td>%s</td><td>%s</td>"
                    "<td class=%s>%d</td></tr>"
                    % (esc(room["name"]), room["tier"], fmt(room["battles"]),
                       fmt(room["points"]), fmt(room["season"]),
                       "hot" if room["ready"] else "dim", room["ready"]))
    return ("<table class=cnt-table><thead><tr><th>Room</th><th>Tier</th><th>Battles</th>"
            "<th>Points, ever</th><th>This season</th><th>Ready</th></tr></thead>"
            "<tbody>%s</tbody></table>" % "".join(rows))


def _counter_alts_html(alts) -> str:
    if not alts:
        return '<p class=hint>No second accounts on file.</p>'
    tag = {"approved": ("ok", "counted"), "pending": ("wait", "with the admin"),
           "denied": ("no", "not counted")}
    out = []
    for row in alts:
        cls, word = tag.get(row["state"], ("", row["state"]))
        out.append('<li><span class="tag %s">%s</span> <b>@%s</b>'
                   % (cls, word, esc(row["handle"])))
        out.append("<span class=hint>%s</span></li>" % esc(row.get("note") or ""))
    return "<ul>%s</ul>" % "".join(out)


def _counter_payload(db, user, board=None, now=None) -> dict:
    """Everything the counting room shows, and everything a press hands back to it."""
    board = board or quest_board(db, user, now=now)
    summary = counter_summary(db, user, board, now=now)
    alts = [{"handle": r.handle, "state": r.state, "note": r.note or "",
             "at": int(_aware(r.asked_at).timestamp() * 1000) if r.asked_at else 0}
            for r in alt_requests(db, user.id)]
    return {"summary": summary, "alts": alts, "handle": user.lichess_id,
            "queued": len(counter_queue(db, user)),
            "inks": {str(t): TIER_STYLE[t]["ink"] for t in TIER_STYLE}}


def counter_page(db, user, board, admin=False, banner="") -> str:
    """One room, one button: count this player's own battles and file them in every room."""
    links = ('<button class="btn" id=mystats type=button>My stats</button>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/quests">Palace</a>'
             + '<a class=btn href="/logout">Log out</a>')
    payload = _counter_payload(db, user, board=board)
    summary = payload["summary"]
    booked = sum(r["battles"] for r in summary["rooms"])
    ever = sum(r["points"] for r in summary["rooms"])
    counted = [a["handle"] for a in payload["alts"] if a["state"] == "approved"]
    body = (COUNTER_PAGE
            .replace("__CSS__", PALACE_CSS + COUNTER_CSS)
            .replace("__TOP__", top_bar("Palace of Quests", user, "", links, href="/quests"))
            .replace("__TEST__", TESTBAR)
            .replace("__HANDLE__", esc(user.lichess_id or "no account on file"))
            .replace("__ALTS__", esc(", ".join("@" + h for h in counted) if counted else "none"))
            .replace("__BATTLES__", fmt(booked))
            .replace("__SEASON__", fmt(summary["season"]["points"]))
            .replace("__EVER__", fmt(ever))
            .replace("__READY__", str(len(summary["ready"])))
            .replace("__LEVEL__", str(board["level"]))
            .replace("__OPEN__", _counter_open_html(summary))
            .replace("__ROOMS__", _counter_rooms_html(summary))
            .replace("__ALTLIST__", _counter_alts_html(payload["alts"]))
            .replace("__DATA__", json_for_script(payload))
            .replace("__JS__", COUNTER_JS))
    return page(body + STATS_MODAL + MY_STATS_JS, title="Real Humans Realm · The counting room",
                wheel=4, banner=banner)


COUNTER_PAGE = """<style>__CSS__</style>
__TOP__
__TEST__
<section class=cnthead>
  <div class=lab>Palace of Quests</div>
  <h1>The counting room</h1>
  <p class=rhint>Press once and the site walks your own Lichess record, keeps the Real Humans team
  battles it finds there, and files every score in its room. Nothing is counted twice, and a point
  only answers the clock it was scored inside &mdash; the permanent card is the one that keeps
  everything.</p>
</section>

<div class="card cnt-main">
  <div class=cnt-who>
    <div><span class=lab>Counting for</span><b>@__HANDLE__</b></div>
    <div><span class=lab>Second accounts</span><b>__ALTS__</b></div>
    <div><span class=lab>Battles on the books</span><b id=cntBooked>__BATTLES__</b></div>
  </div>
  <div class=cnt-go>
    <button class="btn primary" id=cntGo type=button>Count my battles</button>
    <span class=hint id=cntSay>Lichess has not been asked anything yet.</span>
  </div>
  <div class=cnt-bar><i id=cntBar></i></div>
  <ol class=cnt-log id=cntLog></ol>
</div>

<div class=cnt-stats>
  <div><b id=cntSeason>__SEASON__</b><span>points this season</span></div>
  <div><b id=cntEver>__EVER__</b><span>points, ever</span></div>
  <div><b id=cntReady>__READY__</b><span>quests ready to claim</span></div>
  <div><b id=cntLevel>__LEVEL__</b><span>pass level</span></div>
</div>

<div class="card" style="margin-bottom:16px">
  <div class=lab>What counting has opened</div>
  <div class=cnt-open id=cntOpen>__OPEN__</div>
  <p class=hint style="margin:12px 0 0">A claim is final. Everything else here is a live reading of
  the rooms, so a battle counted now shows up in all seven at once.</p>
</div>

<div class="card" style="margin-bottom:16px">
  <div class=lab>Your seven rooms</div>
  <div id=cntRooms>__ROOMS__</div>
</div>

<div class="card cnt-alt">
  <div class=lab>Second accounts</div>
  <p class=hint style="margin:6px 0 0">Only the account on your file is counted. If you play
  battles on another account, name it here and the admin will say whether it counts as you. Until
  they do, nothing from it is read.</p>
  <form id=cntAltForm class=row>
    <input id=cntAltIn name=handle placeholder="second account, no @" autocomplete=off>
    <button class=primary>Ask the admin</button>
  </form>
  <div id=cntAltList>__ALTLIST__</div>
</div>

<details class="card how" style="margin-top:16px"><summary>How the counter works</summary>
<p><b>One button, your own account only.</b> The site asks Lichess which tournaments the account
on your file played, keeps the ones that were Real Humans team battles, and reads the score you
made in each. There is no box to type somebody else's name into.</p>
<p><b>Counting twice adds nothing.</b> Every press rebuilds the queue from your record and drops
anything already filed, so an old battle can never be counted again. A battle already on the books
is not even asked about.</p>
<p><b>Every clock keeps its own ledger.</b> A weekly card only sees points scored this week, a
seasonal only this season, and so on: the counting room files each battle with its date, and each
card reads from its own opening bell. The permanent card reads everything, which is why it only
ever grows.</p>
<p><b>Second accounts go through the admin.</b> You ask, they decide. An approved handle is read
alongside your own and credited to you; a battle where both accounts played counts once, with the
better score.</p>
<p><b>One press is a handful of battles</b>, because Lichess is asked about each one twice. If
there is more, the page keeps going by itself until the queue is empty.</p>
</details>

<footer>Real Humans &middot; Palace of Quests &middot; the counting room</footer>
<div class=qtoast off id=qtoast></div>
<script>var CNT = __DATA__;</script>
<script>__JS__</script>
"""


COUNTER_JS = r"""
function money(n){ return Number(n || 0).toLocaleString(); }
function esc(v){
  return String(v == null ? '' : v).replace(/[&<>"]/g, function(c){
    return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];
  });
}
function $(id){ return document.getElementById(id); }

function toast(text, bad){
  var t = $('qtoast');
  if (!t) return;
  t.textContent = text;
  t.style.borderColor = bad ? 'var(--bad)' : 'var(--acc)';
  t.className = 'qtoast';
  clearTimeout(window.__ct);
  window.__ct = setTimeout(function(){ t.className = 'qtoast off'; }, 4200);
}

function log(text, kind){
  var el = $('cntLog'), li = document.createElement('li');
  li.textContent = text;
  if (kind) li.className = kind;
  el.appendChild(li);
  el.scrollTop = el.scrollHeight;
}

function say(text, bad){
  var el = $('cntSay');
  el.textContent = text;
  el.style.color = bad ? 'var(--bad)' : '';
}

function bar(pct){ $('cntBar').style.width = Math.max(0, Math.min(100, pct)) + '%'; }

function ink(tier){ return (CNT.inks && CNT.inks[String(tier)]) || '#e6b768'; }

function renderOpen(list){
  var host = $('cntOpen');
  if (!list || !list.length){
    host.innerHTML = '<p class=hint>Nothing yet. Count some battles, or play one tonight and ' +
                     'count it tomorrow.</p>';
    return;
  }
  host.innerHTML = list.map(function(q){
    return '<div class=cnt-q><span class=dot style="background:' + ink(q.tier) + '"></span>' +
      '<div><b>' + esc(q.name) + '</b><span class=qm>' + esc(q.room_name) + ' \u00b7 tier ' +
      q.tier + ' \u00b7 ' + money(q.bits) + ' BITS \u00b7 ' + q.xp + ' XP</span></div>' +
      '<form method=post action=/api/quests/claim class=cntclaim data-key="' + esc(q.key) +
      '"><button class=primary>Claim</button></form></div>';
  }).join('');
}

function renderRooms(rooms){
  var head = '<table class=cnt-table><thead><tr><th>Room</th><th>Tier</th><th>Battles</th>' +
    '<th>Points, ever</th><th>This season</th><th>Ready</th></tr></thead><tbody>';
  $('cntRooms').innerHTML = head + (rooms || []).map(function(r){
    return '<tr><td>' + esc(r.name) + '</td><td>' + r.tier + '</td><td>' + money(r.battles) +
      '</td><td>' + money(r.points) + '</td><td>' + money(r.season) + '</td><td class="' +
      (r.ready ? 'hot' : 'dim') + '">' + r.ready + '</td></tr>';
  }).join('') + '</tbody></table>';
}

function renderAlts(list){
  var host = $('cntAltList');
  if (!list || !list.length){
    host.innerHTML = '<p class=hint>No second accounts on file.</p>';
    return;
  }
  var tag = {approved: ['ok', 'counted'], pending: ['wait', 'with the admin'],
             denied: ['no', 'not counted']};
  host.innerHTML = '<ul>' + list.map(function(r){
    var t = tag[r.state] || ['', r.state];
    return '<li><span class="tag ' + t[0] + '">' + t[1] + '</span> <b>@' + esc(r.handle) +
      '</b> <span class=hint>' + esc(r.note || '') + '</span></li>';
  }).join('') + '</ul>';
}

function render(payload){
  var s = payload.summary;
  $('cntSeason').textContent = money(s.season.points);
  $('cntEver').textContent = money(s.rooms.reduce(function(a, r){ return a + r.points; }, 0));
  $('cntReady').textContent = s.ready.length;
  $('cntLevel').textContent = s.level;
  $('cntBooked').textContent = s.rooms.reduce(function(a, r){ return a + r.battles; }, 0);
  renderOpen(s.ready);
  renderRooms(s.rooms);
  if (payload.alts) renderAlts(payload.alts);
}

async function post(url, body){
  var r = await fetch(url, {method: 'POST', headers: {'Content-Type': 'application/json'},
                            body: JSON.stringify(body || {})});
  var d = await r.json().catch(function(){ return {}; });
  if (!r.ok) throw new Error(d.detail || 'That did not work.');
  return d;
}

var BUSY = false;
async function count(){
  if (BUSY) return;
  BUSY = true;
  var btn = $('cntGo');
  btn.disabled = true;
  $('cntLog').innerHTML = '';
  bar(0);
  say('Asking Lichess about your record\u2026');
  var fresh = true, total = 0, seen = 0, last = null;
  try {
    while (true){
      var d = await post('/api/counter/sync', {fresh: fresh});
      fresh = false;
      last = d;
      if (d.refreshed){
        total = Math.max(total, d.total || 0);
        log('Lichess has ' + money(d.refreshed.found) + ' Real Humans team battles on your ' +
            'record \u00b7 ' + money(d.refreshed.known) + ' already on the books \u00b7 ' +
            money(d.refreshed.queued) + ' to file.', 'said');
      }
      (d.done || []).forEach(function(x){
        log('+ ' + (x.name || x.id) + ' \u00b7 ' + money(x.points) + ' points', 'ok');
      });
      (d.skipped || []).forEach(function(x){
        log('\u2013 ' + (x.name || x.id) + ' \u00b7 ' + x.why, 'no');
      });
      seen += (d.done || []).length + (d.skipped || []).length;
      if (total) bar(seen * 100 / total);
      render(d);
      if (!d.left) break;
      say('Counting\u2026 ' + money(d.left) + ' battles left in the queue.');
    }
    bar(100);
    if (!total && last && last.refreshed && last.refreshed.known){
      say('Everything on your record is already counted \u00b7 ' +
          money(last.refreshed.known) + ' battles.');
    } else if (!seen){
      say('Nothing new: Lichess has no Real Humans team battle left to file on that account.');
    } else {
      say('Done \u00b7 ' + money(seen) + ' battles looked at, ' +
          (last ? last.summary.ready.length : 0) + ' quests ready to claim.');
    }
  } catch (e) {
    say(e.message, true);
  }
  btn.disabled = false;
  BUSY = false;
}

/* a claim from this page: re-read the summary so the seven rooms stay honest */
document.addEventListener('submit', async function(ev){
  var form = ev.target.closest('.cntclaim');
  if (!form) return;
  ev.preventDefault();
  try {
    var d = await post('/api/quests/claim', {key: form.getAttribute('data-key')});
    // one quest, so `won` is the claim itself: a name, its BITS, its XP and whatever it handed
    // over. Reading it as a list threw before the page could redraw, which is what put a red
    // error over a claim that had in fact been paid.
    var won = d.won || {};
    toast('Claimed ' + (won.name || 'the quest') + ' \u00b7 +' + money(won.bits) + ' BITS \u00b7 +' +
          money(won.xp) + ' XP');
    var fresh = await (await fetch('/api/counter.json')).json();
    render(fresh);
  } catch (e) { toast(e.message, true); }
});

$('cntAltForm').addEventListener('submit', async function(ev){
  ev.preventDefault();
  var box = $('cntAltIn');
  try {
    await post('/api/counter/alt', {handle: box.value});
    box.value = '';
    toast('Sent to the admin');
    var fresh = await (await fetch('/api/counter.json')).json();
    renderAlts(fresh.alts);
  } catch (e) { toast(e.message, true); }
});

$('cntGo').addEventListener('click', count);
render(CNT);
"""


def _card_caption(q) -> str:
    """What is written under a card: which clock it runs on, and how long is left on it.

    The frame itself stays a painting. The caption is drawn by the stylesheet out of the card's
    own attributes, which is also what lets the page keep it ticking.
    """
    name = q.get("period_name") or ""
    ends = int(q.get("ends") or 0)
    if not ends:
        return name
    return "%s \u00b7 %s" % (name, _short_left(ends - int(q.get("now") or 0)))


def _quest_card(q) -> str:
    """One card: a painted frame from the sheet, used exactly as it is painted.

    Nothing is written on the frame. The plainest frame is the shortest clock and the last is
    the permanent one, so the row reads easy to hard left to right; what a quest asks for is in
    the overlay that opens when you press it, and which clock it runs on is in the line under
    it.
    """
    prog = q["progress"]
    tier = int(q["tier"])
    cap = _card_caption(q)
    mini = ('<button class="qmini" type=button data-claim="%s">Claim</button>' % q["key"]
            if prog["done"] and not q["claimed"] else "")
    return ("""<article class="qcard%(done)s" data-key="%(key)s" data-tier="%(tier)d"
  data-col="%(col)d" data-bits="%(bits)d" data-xp="%(xp)d" data-effort="%(effort)d"
  data-pct="%(pct)d" data-done="%(isdone)d" data-claimed="%(isclaimed)d"
  data-period="%(period)s" data-ends="%(ends)d" data-cap="%(cap)s"
  style="--col:%(col)d;--row:%(row)d;--ink:%(ink)s"
  tabindex="0" role="button" aria-label="%(name)s, %(cap)s" title="%(name)s">
  %(mini)s
  <div class=flip><div class="face front"></div><div class="face back"></div></div>
</article>""" % {"done": " done" if q["claimed"] else "", "key": q["key"], "tier": tier,
                 "col": int(q.get("col") or 0), "row": tier - 1, "mini": mini,
                 "ink": TIER_STYLE[tier]["ink"], "cap": esc(cap),
                 "period": esc(q.get("period_name") or ""), "ends": int(q.get("ends") or 0),
                 "bits": q["bits"], "xp": q["xp"], "effort": q.get("effort") or 0,
                 "pct": prog["pct"], "isdone": 1 if prog["done"] else 0,
                 "isclaimed": 1 if q["claimed"] else 0, "name": esc(q["name"])})


def _tier_rows(room) -> str:
    out = []
    for t in sorted({q["tier"] for q in room["quests"]}):
        qs = [q for q in room["quests"] if q["tier"] == t]
        style = TIER_STYLE[t]
        out.append("""<section class=tierrow data-tier="%d" style="--ink:%s">
  <h3 class=tierhead><span class=tiername>Tier %d &middot; %s</span><span class=tierrule></span></h3>
  <div class=cardgrid>%s</div>
</section>""" % (t, style["ink"], t, esc(QUEST_TIER_NAME[t]),
                 "".join(_quest_card(q) for q in qs)))
    return "".join(out)


def room_page(user, board, room_key, admin=False, banner="") -> str:
    room = [r for r in board["rooms"] if r["key"] == room_key][0]
    links = ('<button class="btn" id=mystats type=button>My stats</button>'
             + '<a class=btn href="/quests/counter">Counter</a>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    quests = room["quests"]
    tiers = sorted({q["tier"] for q in quests})
    tier_opts = '<option value="0">Every tier I can see</option>' + "".join(
        '<option value="%d">Tier %d &middot; %s</option>' % (t, t, esc(QUEST_TIER_NAME[t]))
        for t in tiers)
    data = {"room": room_key, "name": room["name"], "tier": board["tier"],
            "plural": room["unit_plural"], "isAdmin": bool(admin),
            "now": board["now"],
            "quests": [{"key": q["key"], "name": q["name"], "line": q["line"],
                        "bits": q["bits"], "xp": q["xp"], "tier": q["tier"],
                        "kind": q["kind"], "items": q["items"],
                        "period": q["period"], "period_name": q["period_name"],
                        "ends": q["ends"],
                        "wiki": q.get("wiki"),
                        "note": q["progress"].get("note") or "",
                        "pct": q["progress"]["pct"], "have": q["progress"]["have"],
                        "need": q["progress"]["need"],
                        "done": q["progress"]["done"], "claimed": q["claimed"]}
                       for q in quests]}
    stats = room["stats"]
    body = (ROOM_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__ACCENT__", accent_of(room_key))
            .replace("__TOP__", top_bar("Palace of Quests", user, "", links, href="/quests"))
            .replace("__TEST__", TESTBAR)
            .replace("__HERO__", hero_img(room_key))
            .replace("__NAME__", esc(room["name"]))
            .replace("__BLURB__", esc(room["blurb"]))
            .replace("__RULE__", league_note(room_key))
            .replace("__POINTS__", fmt(stats["points"]))
            .replace("__COUNT__", fmt(stats["count"]))
            .replace("__PLURAL__", esc(room["unit_plural"]))
            .replace("__BEST__", fmt(stats["best"]))
            .replace("__RUN__", fmt(stats["longest"]))
            .replace("__BATTLES__", fmt(stats["battles"]))
            .replace("__TierOpts__", tier_opts)
            .replace("__ROWS__", _tier_rows(room))
            .replace("__DATA__", json_for_script(data))
            .replace("__JS__", ROOM_JS))
    return page(body + STATS_MODAL + MY_STATS_JS, title="Real Humans Realm · %s" % room["name"],
                wheel=4, banner=banner)


LEAGUE_NOTE = {
    "rl": ("Places matter here. The league says who goes up in the description of every "
           "edition: the top three of the second flight, only the winner of the third and "
           "below, and nobody from the first. The site reads that card, so a night counts "
           "as a promotion only when the card says it was one."),
    "bundes": ("Places matter here. The Bundesliga says who goes up in the description of "
               "every fixture: the top three of the 2. BL, only the winner of the Liga 3 "
               "flights, and nobody from the 1. BL. The site reads that card rather than "
               "assuming it, so the promotion quests follow the organisers."),
}


def league_note(room_key) -> str:
    text = LEAGUE_NOTE.get(room_key)
    return ('<p class=lrule>%s</p>' % esc(text)) if text else ""


ROOM_PAGE = """<style>__CSS__</style>
__TOP__
__TEST__
<div class=roomhero __ACCENT__>
  __HERO__
  <div class=rbody><span class=rlabel>Room</span><h1>__NAME__</h1>
    <p class=rhint>__BLURB__</p>__RULE__</div>
</div>
<div class=qstats>
  <div><span>points, ever</span><b>__POINTS__</b></div>
  <div><span>__PLURAL__ with points, ever</span><b>__COUNT__</b></div>
  <div><span>best battle, ever</span><b>__BEST__</b></div>
  <div><span>longest run, ever</span><b>__RUN__</b></div>
  <div><span>battles on record</span><b>__BATTLES__</b></div>
</div>
<p class=qclocknote>Those five are the room's whole history. Every card below counts from the
start of its own clock, so a daily is today and the permanent card is everything.</p>

<div class=toolbar>
  <label>Tier <select id=fTier>__TierOpts__</select></label>
  <label>Sort <select id=fSort>
    <option value="col">Difficulty</option>
    <option value="bits">Reward</option>
    <option value="xp">XP</option>
    <option value="pct">Closest to done</option>
  </select></label>
  <label class=chk><input type=checkbox id=fReady> only what I can claim</label>
  <label class=chk><input type=checkbox id=fHide> hide claimed</label>
  <span class=hint id=fcount></span>
</div>

<div id=qrows>__ROWS__</div>

<div class=qmask id=mask aria-hidden=true>
  <div class=qdlg role=dialog aria-modal=true id=dlg>
    <div class=qd-head><span class=qchip id=dlgChip></span>
      <div class=spacer></div><span class=qd-clock id=dlgClock></span>
      <button class="btn qd-x" type=button id=dlgX>&times;</button></div>
    <h2 id=dlgName></h2>
    <div class=qreqwrap>
      <span class=qreqcap>what it takes</span>
      <p class=qreq id=dlgLine></p>
      <div id=dlgWiki></div>
    </div>
    <div class=qbar><i id=dlgBar></i></div>
    <div class=qnote id=dlgNote></div>
    <div class=qd-pay id=dlgPay></div>
    <div id=dlgForm>
      <div class=lab>Battles that count for this quest</div>
      <p class=hint style="margin:6px 0 8px">Paste the ids, or the whole links, of battles you
      played for Real Humans. The site asks Lichess what you scored; nothing is taken on trust.
      A battle only counts once, so handing one in twice costs nothing.</p>
      <textarea id=dlgIds rows=3 placeholder="lichess.org/tournament/4eDwGqF2" autocomplete=off
        spellcheck=false></textarea>
      <div class=qd-row><button class="primary" type=button id=dlgCheck>Check with Lichess</button>
        <span class=hint id=dlgBusy></span></div>
      <div class=qres id=dlgRes></div>
    </div>
    <div class=qd-claim id=dlgClaimBox hidden>
      <button class="primary" type=button id=dlgClaim>Claim</button></div>
  </div>
</div>

<footer>Real Humans &middot; __NAME__ &middot; points are the score Lichess shows</footer>
<div class=qtoast off id=qtoast></div>
<script>var ROOM = __DATA__;</script>
<script>__JS__</script>
"""


ROOM_JS = r"""
var Q = {};
ROOM.quests.forEach(function(q){ Q[q.key] = q; });
var OPEN = null;

function esc(v){ return String(v == null ? '' : v).replace(/[&<>"]/g, function(c){
  return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }
function money(n){ return Number(n || 0).toLocaleString(); }
function $(id){ return document.getElementById(id); }

/* ---- filtering: rows fall away whole, cards sort inside their row ------------------- */
function listing(){
  var tier = Number($('fTier').value || 0);
  var ready = $('fReady').checked, hide = $('fHide').checked;
  var shown = 0, all = 0;
  document.querySelectorAll('.tierrow').forEach(function(row){
    var rowTier = Number(row.getAttribute('data-tier'));
    var grid = row.querySelector('.cardgrid');
    var cards = Array.prototype.slice.call(row.querySelectorAll('.qcard'));
    var keep = cards.filter(function(c){
      all++;
      var done = c.getAttribute('data-done') === '1';
      var claimed = c.getAttribute('data-claimed') === '1';
      if (tier && rowTier !== tier) return false;
      if (ready && !(done && !claimed)) return false;
      if (hide && claimed) return false;
      return true;
    });
    var by = $('fSort').value;
    var num = function(c, a){ return Number(c.getAttribute(a) || 0); };
    keep.sort(function(a, b){
      if (by === 'pct') return num(b, 'data-pct') - num(a, 'data-pct');
      return num(a, 'data-' + by) - num(b, 'data-' + by);
    });
    keep.forEach(function(c){ grid.appendChild(c); c.style.display = ''; });
    cards.forEach(function(c){ if (keep.indexOf(c) < 0) c.style.display = 'none'; });
    row.style.display = (tier && rowTier !== tier) ? 'none' : '';
    shown += keep.length;
  });
  $('fcount').textContent = shown + ' of ' + all + ' shown';
}

/* ---- the overlay -------------------------------------------------------------------- */
var ONES = ['no', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine',
            'Ten', 'Eleven', 'Twelve'];
function countWord(n){ return ONES[n] || money(n); }
function payLine(q){
  var parts = ['<b>' + money(q.bits) + ' BITS</b>', '<b>' + money(q.xp) + ' XP</b>'];
  (q.items || []).forEach(function(i){
    parts.push('<span class=item>' + countWord(i.qty) + ' ' + i.emoji + ' ' +
      esc(i.name) + (i.qty > 1 ? 's' : '') + '</span>');
  });
  return '<span class=paylab>Reward:</span>' +
    parts.join('<span class=sep>\u00b7</span>');
}

function openQuest(key){
  var q = Q[key];
  if (!q) return;
  OPEN = key;
  var card = document.querySelector('.qcard[data-key="' + key + '"]');
  if (card) $('dlg').style.setProperty('--ink', card.style.getPropertyValue('--ink'));
  $('dlgChip').textContent = 'Tier ' + q.tier + ' \u00b7 ' + q.period_name;
  $('dlgName').textContent = q.name;
  $('dlgLine').textContent = q.line;
  $('dlgWiki').innerHTML = q.wiki
    ? '&mdash; <a class=qwiki href="' + esc(q.wiki.url) + '" target=_blank rel=noopener>' +
      esc(q.wiki.label) + '</a>'
    : '';
  $('dlgPay').innerHTML = payLine(q);
  tickClock();
  $('dlgRes').innerHTML = '';
  $('dlgBusy').textContent = '';
  paintDialog();
  $('mask').className = 'qmask on';
  $('mask').setAttribute('aria-hidden', 'false');
  setTimeout(function(){ var el = $('dlgIds'); if (el && !q.claimed) el.focus(); }, 60);
}

function closeQuest(){
  OPEN = null;
  document.querySelectorAll('.qcard.flipped').forEach(function(c){ c.classList.remove('flipped'); });
  $('mask').className = 'qmask';
  $('mask').setAttribute('aria-hidden', 'true');

}

function paintDialog(){
  var q = OPEN && Q[OPEN];
  if (!q) return;
  $('dlgBar').style.width = q.pct + '%';
  $('dlgNote').textContent = q.note || '';
  var form = $('dlgForm'), box = $('dlgClaimBox');
  if (q.claimed) {
    form.hidden = true; box.hidden = true;
    $('dlgNote').textContent = 'Claimed. ' + (q.note || '');
    return;
  }
  form.hidden = false;
  box.hidden = !q.done;
  $('dlgClaim').textContent = 'Claim ' + money(q.bits) + ' BITS and ' + money(q.xp) + ' XP';
}

/* ---- the clocks ---------------------------------------------------------------------
   Every card carries the epoch its window closes on, and the page was rendered on the server,
   so the count ticks against the server's idea of now rather than the laptop's. */
var SKEW = Date.now() - Number(ROOM.now || Date.now());
function leftMs(ends){ return Number(ends) - (Date.now() - SKEW); }
function pad2(n){ return (n < 10 ? '0' : '') + n; }

function shortLeft(ms){
  if (ms <= 0) return 'now';
  var s = Math.floor(ms / 1000), d = Math.floor(s / 86400), h = Math.floor(s % 86400 / 3600),
      m = Math.floor(s % 3600 / 60), sec = s % 60;
  if (d) return d + 'd ' + pad2(h) + 'h';
  if (h) return h + 'h ' + pad2(m) + 'm';
  return m + 'm ' + pad2(sec) + 's';
}

function pad3(n){ n = String(n); while (n.length < 3) n = '0' + n; return n; }

/* days:hours:minutes:seconds, and the days never lose a digit: 003:11:12:03 */
function clockLeft(ms){
  if (ms <= 0) return '000:00:00:00';
  var s = Math.floor(ms / 1000), d = Math.floor(s / 86400), h = Math.floor(s % 86400 / 3600),
      m = Math.floor(s % 3600 / 60), sec = s % 60;
  return pad3(d) + ':' + pad2(h) + ':' + pad2(m) + ':' + pad2(sec);
}

var RELOADED = false;
function tickCaptions(){
  var stale = false;
  document.querySelectorAll('.qcard[data-ends]').forEach(function(c){
    var ends = Number(c.getAttribute('data-ends'));
    if (!ends) return;
    var left = leftMs(ends);
    if (left <= 0) stale = true;
    var text = c.getAttribute('data-period') + ' \u00b7 ' + shortLeft(left);
    if (c.getAttribute('data-cap') !== text) c.setAttribute('data-cap', text);
  });
  // midnight passes with the page open: the cards on it are last window's, so ask for this
  // window's rather than leaving a wall of quests that can no longer be claimed
  if (stale && !RELOADED) { RELOADED = true; setTimeout(function(){ location.reload(); }, 2500); }
}

function tickClock(){
  var q = OPEN && Q[OPEN];
  var el = $('dlgClock');
  if (!q || !el) return;
  el.textContent = q.ends ? 'New quest in ' + clockLeft(leftMs(q.ends)) : 'Nothing replaces it';
}

/* ---- talking to the server --------------------------------------------------------- */
function toast(text, bad){
  var t = $('qtoast');
  t.textContent = text;
  t.style.borderColor = bad ? 'var(--bad)' : 'var(--acc)';
  t.className = 'qtoast';
  clearTimeout(window.__qt);
  window.__qt = setTimeout(function(){ t.className = 'qtoast off'; }, 4600);
}

async function post(url, body){
  var r = await fetch(url, {method: 'POST', headers: {'Content-Type': 'application/json'},
                            body: JSON.stringify(body || {})});
  var d = await r.json().catch(function(){ return {}; });
  if (!r.ok) throw new Error(d.detail || 'That did not work.');
  return d;
}

function absorb(board){
  var room = (board.rooms || []).filter(function(r){ return r.key === ROOM.room; })[0];
  if (!room) return;
  room.quests.forEach(function(q){
    var mine = Q[q.key];
    if (!mine) return;
    mine.pct = q.progress.pct; mine.done = q.progress.done;
    mine.claimed = q.claimed; mine.note = q.progress.note || '';
    var card = document.querySelector('.qcard[data-key="' + q.key + '"]');
    if (!card) return;
    card.setAttribute('data-pct', q.progress.pct);
    card.setAttribute('data-done', q.progress.done ? '1' : '0');
    card.setAttribute('data-claimed', q.claimed ? '1' : '0');
    card.classList.toggle('done', !!q.claimed);
    var mini = card.querySelector('.qmini');
    if (q.claimed || !q.progress.done) {
      if (mini) mini.remove();
    } else if (!mini) {
      var b = document.createElement('button');
      b.className = 'qmini'; b.type = 'button'; b.setAttribute('data-claim', q.key);
      b.textContent = 'Claim'; card.insertBefore(b, card.firstChild);
    }
  });
  wire();
  if (OPEN) paintDialog();
}

async function checkIds(){
  var ids = $('dlgIds').value.trim();
  if (!ids) { $('dlgRes').innerHTML = '<div class=hint>Paste a battle id first.</div>'; return; }
  $('dlgBusy').textContent = 'asking Lichess…';
  $('dlgCheck').disabled = true;
  try {
    var d = await post('/api/quests/submit', {ids: ids, room: ROOM.room, key: OPEN});
    $('dlgRes').innerHTML = d.results.map(function(r){
      return '<div class="' + (r.ok ? 'rok' : 'rbad') + '">' + (r.ok ? '\u2713 ' : '\u00d7 ') +
        esc(r.note) + '</div>';
    }).join('') + (d.ready ? '<div class=hint>' + d.ready + ' quest' +
        (d.ready === 1 ? '' : 's') + ' in this room ' + (d.ready === 1 ? 'is' : 'are') +
        ' ready to claim.</div>' : '');
    $('dlgIds').value = '';
    if (d.quest) { var q = Q[d.quest.key]; if (q) { q.pct = d.quest.pct; q.done = d.quest.done;
      q.note = d.quest.note || ''; } }
    if (d.board) absorb(d.board);
  } catch (e) {
    $('dlgRes').innerHTML = '<div class=rbad>' + esc(e.message) + '</div>';
  } finally {
    $('dlgBusy').textContent = '';
    $('dlgCheck').disabled = false;
    listing();
  }
}

async function claimQuest(key){
  try {
    var d = await post('/api/quests/claim', {key: key});
    toast('Claimed ' + d.won.name + ' \u00b7 +' + money(d.won.bits) + ' BITS \u00b7 +' +
          money(d.won.xp) + ' XP');
    if (d.board) absorb(d.board);
  } catch (e) { toast(e.message, true); }
}

/* ---- wiring ------------------------------------------------------------------------ */
function wire(){
  document.querySelectorAll('[data-claim]').forEach(function(b){
    if (b._wired) return;
    b._wired = true;
    b.addEventListener('click', function(ev){
      ev.stopPropagation(); claimQuest(b.getAttribute('data-claim'));
    });
  });
  document.querySelectorAll('.qcard').forEach(function(c){
    if (c._wired) return;
    c._wired = true;
    c.addEventListener('click', function(ev){
      if (ev.target.closest('[data-claim]')) return;
      var key = c.getAttribute('data-key');
      var q = Q[key];
      if (q && q.claimed) return;
      c.classList.add('flipped');
      setTimeout(function(){ openQuest(key); }, 200);
    });
  });
}

$('fTier').onchange = listing;
$('fSort').onchange = listing;
$('fReady').onchange = listing;
$('fHide').onchange = listing;
$('dlgX').onclick = closeQuest;
$('dlgCheck').onclick = checkIds;
$('dlgClaim').onclick = function(){ if (OPEN) claimQuest(OPEN); };
$('mask').onclick = function(ev){ if (ev.target === $('mask')) closeQuest(); };
document.addEventListener('keydown', function(ev){
  if (ev.key === 'Escape') { closeQuest(); return; }
  var on = document.activeElement;
  if (on && on.classList && on.classList.contains('qcard') && (ev.key === 'Enter' || ev.key === ' ')) {
    ev.preventDefault();
    var key = on.getAttribute('data-key');
    if (Q[key] && !Q[key].claimed) openQuest(key);
  }
});
wire();
listing();
tickCaptions();
setInterval(function(){ tickCaptions(); tickClock(); }, 1000);
"""


# --------------------------------------------------------------------------- the pass
def tier_pick(chosen) -> str:
    """The admin's ladder picker. A plain GET, so the address keeps the tier it is showing."""
    opts = "".join('<option value="%d"%s>Tier %d &middot; %s</option>'
                   % (t, " selected" if t == chosen else "", t,
                      esc(QUEST_TIER_NAME[t])) for t in range(1, 8))
    return ("""<form class=tierpick method=get action="/quests/pass">
  <label>Tier <select name=tier onchange="this.form.submit()">%s</select></label>
  <noscript><button class=btn type=submit>Show</button></noscript>
</form>""" % opts)


def pass_page(user, board, admin=False, banner="", view_tier=None) -> str:
    """The pass. An admin can look at it priced at any tier, which is how the ladder is checked."""
    links = ('<button class="btn" id=mystats type=button>My stats</button>'
             + '<a class=btn href="/quests/counter">Counter</a>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    tier = board["tier"]
    if admin and view_tier in range(1, 8):
        tier = int(view_tier)
    rows, nxt = [], None
    for row in board["pass"]:
        if not row["claimed"] and nxt is None:
            nxt = row["level"]
    for row in board["pass"]:
        level = row["level"]
        state = "taken" if row["claimed"] else ("open" if row["open"] else "locked")
        if level == nxt:
            state += " next"
        if level in (PASS_LAP, PASS_LEVELS):
            state += " final"
        elif level in PASS_PACKS:
            state += " pack"
        elif level % 4 == 0:
            state += " small"
        if level == PASS_LAP + 1:
            rows.append('<div class=lapline><b>Lap two</b><span>the second hundred \u00b7 every '
                        'level from here costs more XP and hands over more</span></div>')
        items = "".join('<span class=pi><i>%s</i>&times;%d</span>' % (i["emoji"], i["qty"])
                        for i in row["items"])
        kind = "plain"
        tag = ""
        if level == PASS_LEVELS:
            kind = "final"
            tag = '<span class="ptag gold">the whole shelf, and then some</span>'
        elif level == PASS_LAP:
            kind = "final"
            tag = '<span class="ptag gold">the whole shelf</span>'
        elif level in PASS_PACKS:
            kind = "pack"
            tag = '<span class="ptag cyan">checkpoint</span>'
        elif level % 4 == 0:
            kind = "small"
        if row["claimed"]:
            act = '<span class=pnote>taken</span>'
        elif row["open"]:
            act = '<button class="btn primary" type=button data-level="%d">Claim</button>' % level
        elif level == nxt:
            act = '<span class=pnote>%s XP to go</span>' % fmt(max(0, row["at"] - board["xp"]))
        else:
            act = '<span class=pnote>%s XP</span>' % fmt(row["at"])
        bits = pass_bits(level, tier)
        rows.append("""<div class="plevel %(state)s" data-level="%(level)d" data-kind="%(kind)s">
  <div class=pdot><span>%(level)d</span></div>
  <div class=pcard><div class=pline><b>%(bits)s BITS</b>%(items)s%(tag)s</div>
    <div class=pat>opens at %(at)s XP</div></div>
  <div class=pact>%(act)s</div>
</div>""" % {"state": state, "level": level, "bits": fmt(bits), "items": items,
             "kind": kind, "tag": tag, "at": fmt(row["at"]), "act": act})
    pct_from = board["level_at"] or 0
    pct_to = board["next"]["at"] if board["next"] else (board["level_at"] or 0)
    pct = (100 if not board["next"] else
           max(0, min(100, 100.0 * (board["xp"] - pct_from) / max(1, pct_to - pct_from))))
    mine_total = pass_total(tier)
    lap2 = PASS_TIER_TOTAL_2[tier - 1]
    if tier < 7:
        above = pass_total(tier + 1)
        mult = ('<b>Both laps at tier %d are worth about %s BITS</b> &mdash; %s of it in the '
                'second hundred. At tier %d the two laps are about %s. The money is counted when '
                'you claim, so if a promotion is within reach it is worth leaving these levels '
                'sitting here until it lands.'
                % (tier, fmt(mine_total), fmt(lap2), tier + 1, fmt(above)))
    else:
        mult = ('<b>Both laps at tier 7 are worth about %s BITS</b> &mdash; %s of it in the '
                'second hundred. That is the top of the ladder, so nothing is waiting above this '
                'one.' % (fmt(mine_total), fmt(lap2)))
    body = (PASS_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("Palace of Quests", user, "", links, href="/quests"))
            .replace("__TEST__", TESTBAR)
            .replace("__LEVEL__", str(board["level"]))
            .replace("__LEVELS__", str(PASS_LEVELS))
            .replace("__XP__", fmt(board["xp"]))
            .replace("__TOTAL__", fmt(PASS_TOTAL))
            .replace("__MULT__", mult)
            .replace("__TIERPICK__", tier_pick(tier) if admin else "")
            .replace("__VIEWING__", ("Viewing tier %d as admin" % tier) if admin else "")
            .replace("__NEXT__", ("Level %d at %s XP &middot; %s to go"
                                  % (board["next"]["level"], fmt(board["next"]["at"]),
                                     fmt(max(0, board["next"]["at"] - board["xp"])))
                                  if board["next"] else "Every level is open."))
            .replace("__PCT__", "%.1f" % pct)
            .replace("__OPENNUM__", str(board["pass_open"]))
            .replace("__ROWS__", "".join(rows))
            .replace("__DATA__", json_for_script({"pass": board["pass"], "xp": board["xp"],
                                                  "level": board["level"]}))
            .replace("__JS__", PASS_JS))
    return page(body + STATS_MODAL + MY_STATS_JS, title="Real Humans Realm · XP Pass", wheel=4,
                banner=banner)


PASS_PAGE = """<style>__CSS__</style>
__TOP__
__TEST__
<div class=passhead>
  <div class=lab>XP pass</div>
  <h1>The golden pass</h1>
  <p class="rhint centre">__LEVELS__ levels in two laps of a hundred, fed only by quest XP,
  claimed by hand, and nothing expires. Every fourth level hands over a whole Booster, every
  twenty-fifth is a checkpoint pack, the hundredth is the whole shelf at once and the two
  hundredth is the shelf and a spare of each of the two best bottles. The second lap is the same
  curve at a steeper price: it pays about what the hundredth level paid, on every level, and ends
  a fifth above it. Hover any level to see exactly what it holds.</p>
  <div class=passsum>
    <div><b id=pLevel>__LEVEL__</b><span>level</span></div>
    <div><b id=pXp>__XP__</b><span>XP of __TOTAL__</span></div>
    <div><b id=pOpen role=button>__OPENNUM__</b><span id=pOpenLab>ready to claim</span></div>
  </div>
  __TIERPICK__
  <div class=pbar><i id=pFill style="width:__PCT__%"></i></div>
  <div class="hint centre" id=pNext>__NEXT__</div>
</div>
<div class=passmult>__MULT__</div>

<div class=pass id=passList>__ROWS__</div>
<div class=passend>That is the last of it: two laps of a hundred, a bundle at the end of each,
  and nothing beyond the two hundredth level.</div>
<footer>Real Humans &middot; XP Pass &middot; __TOTAL__ XP from level 1 to __LEVELS__ &middot;
  two laps of a hundred</footer>
<div class=qtoast off id=qtoast></div>
<div class=ptip id=ptip aria-hidden=true></div>
<script>var PASS = __DATA__;</script>
<script>__JS__</script>
"""


PASS_JS = r"""
function money(n){ return Number(n || 0).toLocaleString(); }
function $(id){ return document.getElementById(id); }
function esc(v){
  return String(v == null ? '' : v).replace(/[&<>"]/g, function(c){
    return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c];
  });
}

function toast(text, bad){
  var t = $('qtoast'); t.textContent = text;
  t.style.borderColor = bad ? 'var(--bad)' : 'var(--acc)';
  t.className = 'qtoast';
  clearTimeout(window.__qt);
  window.__qt = setTimeout(function(){ t.className = 'qtoast off'; }, 4600);
}

async function post(url, body){
  var r = await fetch(url, {method: 'POST', headers: {'Content-Type': 'application/json'},
                            body: JSON.stringify(body || {})});
  var d = await r.json().catch(function(){ return {}; });
  if (!r.ok) throw new Error(d.detail || 'That did not work.');
  return d;
}

function absorb(board){
  var next = null;
  board.pass.forEach(function(r){ if (!r.claimed && next === null) next = r.level; });
  board.pass.forEach(function(r){
    var node = document.querySelector('.plevel[data-level="' + r.level + '"]');
    if (!node) return;
    node.classList.remove('taken', 'open', 'locked', 'next');
    node.classList.add(r.claimed ? 'taken' : (r.open ? 'open' : 'locked'));
    if (r.level === next) node.classList.add('next');
    var act = node.querySelector('.pact');
    if (r.claimed) act.innerHTML = '<span class=pnote>taken</span>';
    else if (r.open) act.innerHTML = '<button class="btn primary" type=button data-level="' +
      r.level + '">Claim</button>';
    else act.innerHTML = '<span class=pnote>' + money(r.at) + ' XP</span>';
  });
  $('pOpen').textContent = board.pass_open;
  $('pLevel').textContent = board.level;
  wire();
}

async function claim(body){
  try {
    var d = await post('/api/quests/pass', body);
    var bits = d.claimed.reduce(function(a, c){ return a + c.bits; }, 0);
    toast('Pass: +' + money(bits) + ' BITS from ' + d.claimed.length + ' level' +
          (d.claimed.length === 1 ? '' : 's'));
    absorb(d.board);
  } catch (e) { toast(e.message, true); }
}

function wire(){
  document.querySelectorAll('.pact [data-level]').forEach(function(b){
    b.onclick = function(){ claim({level: Number(b.getAttribute('data-level'))}); };
  });
}

/* ---- hovering a level says exactly what is in it ------------------------------------ */
var TIP = $('ptip'), TIPROW = null;
function rowOf(level){
  for (var i = 0; i < PASS.pass.length; i++) if (PASS.pass[i].level === level) return PASS.pass[i];
  return null;
}
function tipHTML(r){
  var h = '<span class=tl>Level ' + r.level + ' of ' + PASS.pass.length + '</span>' +
          '<span class=tv>' + money(r.bits) + ' BITS</span>';
  var items = r.items || [], frags = false;
  items.forEach(function(i){
    if (String(i.key || '').indexOf('frag_') === 0) frags = true;
    h += '<div class=ti><span>' + i.emoji + ' ' + esc(i.name) + '</span>' +
         '<span>&times;' + i.qty + '</span></div>';
  });
  if (!items.length) h += '<div class=ti><span>nothing but BITS</span><span></span></div>';
  if (r.claimed) h += '<div class="st no">already taken</div>';
  else if (r.open) h += '<div class="st ok">open now \u2014 ready to claim</div>';
  else h += '<div class="st no">locked \u00b7 opens at ' + money(r.at) + ' XP \u00b7 ' +
            money(Math.max(0, r.at - PASS.xp)) + ' to go</div>';
  if (frags) h += '<div class="st violet">three fragments of the same kind make the Booster</div>';
  return h;
}
function placeTip(ev){
  var pad = 14, w = TIP.offsetWidth, h = TIP.offsetHeight;
  var x = ev.clientX + pad, y = ev.clientY + pad;
  if (x + w > window.innerWidth - 10) x = ev.clientX - w - pad;
  if (y + h > window.innerHeight - 10) y = ev.clientY - h - pad;
  TIP.style.left = Math.max(8, x) + 'px';
  TIP.style.top = Math.max(8, y) + 'px';
}
document.querySelectorAll('.plevel').forEach(function(node){
  node.addEventListener('mouseenter', function(){
    var r = rowOf(Number(node.getAttribute('data-level')));
    if (!r) return;
    TIPROW = r;
    TIP.innerHTML = tipHTML(r);
    TIP.className = 'ptip on';
  });
  node.addEventListener('mousemove', placeTip);
  node.addEventListener('mouseleave', function(){ TIPROW = null; TIP.className = 'ptip'; });
});
$('pOpen').onclick = function(){
  if (Number($('pOpen').textContent) > 0) claim({all: true});
};
wire();
"""


PALACE_CSS = """/* ---- the realm and the palace: warm stone, not the wheels' green ---------------- */
body[data-w="4"]{--acc:#e6b768;--acc2:#8a5f22;--glow:rgba(230,183,104,.4);
  --wash:#241c12;--wash2:#0b0906}

.realmhead{text-align:center;margin:26px 0 26px}
.realmhead h1{font-family:Georgia,serif;font-weight:400;font-size:clamp(2.1rem,5vw,3.4rem);
  margin:6px 0 10px;letter-spacing:.01em}
.rhint{color:var(--muted);font-size:.95rem;max-width:72ch;margin:0}
.rhint.centre,.centre{text-align:center;margin-left:auto;margin-right:auto}
.realmhead .rhint{margin:0 auto}

.portals{display:grid;grid-template-columns:repeat(auto-fit,minmax(270px,1fr));gap:18px;
  align-items:stretch}
.portal{display:flex;flex-direction:column;border:1px solid var(--line);border-radius:20px;
  overflow:hidden;text-decoration:none;color:var(--ink);background:#12100c;
  transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}
.portal:hover{transform:translateY(-3px);border-color:var(--acc);
  box-shadow:0 22px 60px -30px var(--acc)}
.portal img{display:block;width:100%;height:auto;aspect-ratio:1/1;object-fit:cover}
.portal .ptxt{padding:16px 18px 18px}
.portal h2{font-family:Georgia,serif;font-weight:400;font-size:1.4rem;margin:4px 0 6px}
.portal p{color:var(--muted);font-size:.9rem;margin:0 0 12px}
.plab{font-size:.68rem;letter-spacing:.16em;text-transform:uppercase;color:var(--acc)}
.pgo{font-size:.86rem;color:var(--acc)}
.portal.soon{border-style:dashed;align-items:stretch}
.soonart{aspect-ratio:1/1;display:flex;align-items:center;justify-content:center;
  background:repeating-linear-gradient(135deg,rgba(255,255,255,.03) 0 12px,
  rgba(255,255,255,.01) 12px 24px);color:#4a4238;font-family:Georgia,serif;font-size:3rem}
.realmfoot{margin-top:22px}
.realmfoot p{margin:6px 0 0;color:var(--muted)}

/* ---- the testing notice -------------------------------------------------------- */
.testbar{display:flex;gap:16px;align-items:flex-start;border:2px dashed #f2b14e;
  border-radius:16px;padding:14px 18px;margin:0 0 20px;
  background:repeating-linear-gradient(135deg,rgba(242,177,78,.12) 0 16px,
  rgba(242,177,78,.04) 16px 32px)}
.testbar .ttag{flex:none;border-radius:8px;background:#f2b14e;color:#20160a;font-weight:800;
  font-size:.78rem;letter-spacing:.14em;text-transform:uppercase;padding:5px 9px;margin-top:4px}
.testbar b{display:block;font-family:Georgia,serif;font-size:clamp(1.4rem,3vw,1.9rem);
  line-height:1.22;color:#ffd79a;margin-bottom:4px}
.testbar p{margin:0;color:#f0ddc2;font-size:.98rem;max-width:78ch}

/* ---- the lobby ----------------------------------------------------------------- */
.lobbyhead{display:flex;gap:24px;justify-content:space-between;align-items:flex-end;
  flex-wrap:wrap;margin:0 0 20px}
.lobbyhead h1{font-family:Georgia,serif;font-weight:400;font-size:clamp(1.8rem,3.6vw,2.6rem);
  margin:6px 0 8px}
.lobbystats{display:flex;gap:10px;flex-wrap:wrap}
.lobbystats div{border:1px solid var(--line);border-radius:12px;padding:8px 14px;min-width:88px}
.lobbystats b{display:block;font-variant-numeric:tabular-nums;font-size:1.15rem}
.lobbystats span{color:var(--muted);font-size:.64rem;letter-spacing:.12em;text-transform:uppercase}

.rooms{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:16px}
.roomcard{position:relative;display:flex;flex-direction:column;border:1px solid var(--line);
  border-radius:18px;overflow:hidden;text-decoration:none;color:var(--ink);background:#12100c;
  transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}
.roomcard:hover{transform:translateY(-3px);border-color:var(--acc);
  box-shadow:0 20px 50px -30px var(--acc)}
.roomcard img{display:block;width:100%;height:auto;aspect-ratio:16/9;object-fit:cover}
.rbody{padding:14px 16px 16px}
.roomcard h3{font-family:Georgia,serif;font-weight:400;font-size:1.2rem;
  margin:4px 0 6px;color:var(--acc)}
.roomcard p{color:var(--muted);font-size:.86rem;margin:0 0 10px}
.rlabel{font-size:.66rem;letter-spacing:.12em;text-transform:uppercase;color:var(--muted)}
/* a room with something waiting says so from the corner */
.rdot{position:absolute;top:11px;right:11px;width:12px;height:12px;border-radius:50%;
  background:#ff3b30;box-shadow:0 0 0 2px rgba(10,9,7,.75);z-index:2;
  animation:rdot 1.8s ease-out infinite}
@keyframes rdot{0%{box-shadow:0 0 0 2px rgba(10,9,7,.75),0 0 0 0 rgba(255,59,48,.55)}
  70%{box-shadow:0 0 0 2px rgba(10,9,7,.75),0 0 0 9px rgba(255,59,48,0)}
  100%{box-shadow:0 0 0 2px rgba(10,9,7,.75),0 0 0 0 rgba(255,59,48,0)}}
@media (prefers-reduced-motion: reduce){.rdot{animation:none}}
.rgo{font-size:.84rem;color:var(--acc)}

/* The two doors above the rooms: the same shape as a room card, a size up, each in its own
   colour so the palace reads as two great houses and seven halls. */
.bigportals{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:18px;
  margin:20px 0 26px}
.bigportal{position:relative;display:flex;flex-direction:column;border:1px solid var(--line);
  border-radius:20px;overflow:hidden;text-decoration:none;color:var(--ink);background:#12100c;
  transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}
.bigportal:hover{transform:translateY(-3px);border-color:var(--pacc);
  box-shadow:0 24px 60px -30px var(--pacc)}
.bigportal img{display:block;width:100%;height:auto;aspect-ratio:16/9;object-fit:cover}
.bigportal .btxt{padding:16px 20px 20px}
.bigportal h3{font-family:Georgia,serif;font-weight:400;font-size:1.52rem;margin:6px 0 8px;
  color:var(--pacc)}
.bigportal p{color:var(--muted);font-size:.93rem;line-height:1.55;margin:0 0 12px}
.bigportal .blab{font-size:.68rem;letter-spacing:.14em;text-transform:uppercase;
  color:var(--muted)}
.bigportal .bgo{font-size:.9rem;color:var(--pacc)}

.resetform{margin:0}
.resetform button{border-color:rgba(248,113,113,.45);color:#fca5a5;padding:7px 12px;
  font-size:.82rem}

/* ---- a room ------------------------------------------------------------------- */
.roomhero{margin:0 0 16px;border:1px solid var(--line);border-radius:18px;overflow:hidden;
  background:#0d0b08}
.roomhero img{display:block;width:100%;height:auto;max-height:300px;object-fit:cover}
.roomhero .rbody{padding:16px 20px 18px}
.roomhero h1{font-family:Georgia,serif;font-weight:400;font-size:clamp(1.7rem,3.4vw,2.4rem);
  margin:4px 0 8px;color:var(--acc)}
.lrule{margin:10px 0 0;padding:10px 12px;border-left:2px solid var(--acc);
  background:rgba(230,183,104,.05);color:var(--muted);font-size:.85rem;border-radius:0 8px 8px 0}

.qstats{display:grid;grid-template-columns:repeat(auto-fit,minmax(112px,1fr));gap:8px;
  margin:0 0 18px}
.qstats div{border:1px solid var(--line);border-radius:11px;padding:8px 12px}
.qstats span{display:block;color:var(--muted);font-size:.62rem;letter-spacing:.1em;
  text-transform:uppercase}
.qstats b{font-variant-numeric:tabular-nums}
.qclocknote{margin:10px 2px 0;color:var(--muted);font-size:.78rem;line-height:1.5}

.toolbar{display:flex;gap:14px;flex-wrap:wrap;align-items:center;margin:0 0 8px;
  padding:12px 14px;border:1px solid var(--line);border-radius:14px;background:rgba(255,255,255,.02)}
.toolbar label{display:flex;gap:8px;align-items:center;color:var(--muted);font-size:.8rem;
  letter-spacing:.06em;text-transform:uppercase}
.toolbar select{font:inherit;font-size:.86rem;text-transform:none;letter-spacing:0;
  background:#0e131c;color:var(--ink);border:1px solid var(--line);border-radius:10px;
  padding:7px 10px}
.toolbar label.chk{text-transform:none;letter-spacing:0;font-size:.86rem;cursor:pointer}
.toolbar input[type=checkbox]{accent-color:var(--acc);width:16px;height:16px}

/* one row per tier, each in that tier's colour */
.tierhead{display:flex;align-items:center;gap:12px;margin:26px 0 10px;
  font-family:inherit;font-weight:400;color:var(--ink);font-size:.76rem;letter-spacing:.16em;
  text-transform:uppercase}
.tiername{white-space:nowrap}
.tierrule{flex:1;height:1px;opacity:.4;
  background:linear-gradient(90deg,var(--ink),transparent)}
/* seven to a row, so a tier reads across in one line: plain on the left, grand on the right */
.cardgrid{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:12px;
  padding-bottom:20px}
@media(max-width:760px){.cardgrid{grid-template-columns:repeat(4,minmax(0,1fr));
  column-gap:10px;row-gap:32px}}

/* ---- a quest card: one of the forty-nine painted frames, used exactly as it is painted ---- */
.qcard{position:relative;aspect-ratio:1/1;cursor:pointer;perspective:900px;
  transition:transform .16s ease,filter .16s ease}
.qcard:hover,.qcard:focus-visible{transform:translateY(-3px);outline:none;
  filter:drop-shadow(0 12px 18px rgba(0,0,0,.6)) brightness(1.07)}
.qcard.done{opacity:.35;filter:grayscale(.6)}
.qcard.done:hover{filter:grayscale(.32) brightness(1.05)}
.qcard .flip{position:absolute;inset:0;transform-style:preserve-3d;
  transition:transform .5s cubic-bezier(.3,.8,.3,1)}
.qcard.flipped .flip{transform:rotateY(180deg)}
.face{position:absolute;inset:0;border-radius:12px;
  backface-visibility:hidden;-webkit-backface-visibility:hidden;
  background-image:url(/art/quest-cards.webp);background-size:700% 700%;
  background-repeat:no-repeat;
  background-position:calc(var(--col) * 100% / 6) calc(var(--row) * 100% / 6)}
.face.back{transform:rotateY(180deg)}
.face.back:after{content:'';position:absolute;inset:6%;border-radius:10px;
  border:1px solid var(--ink);opacity:.5;
  background:radial-gradient(ellipse at 50% 50%,rgba(0,0,0,.55),rgba(0,0,0,.12) 70%)}
/* the clock under the frame: which window the card runs on, and what is left of it. The frame
   itself stays a painting; this is drawn out of the card's own attribute so the page can keep
   it ticking without rebuilding anything */
.qcard:after{content:attr(data-cap);position:absolute;left:-4px;right:-4px;top:100%;
  margin-top:7px;text-align:center;pointer-events:none;white-space:nowrap;
  font-size:.55rem;letter-spacing:.13em;text-transform:uppercase;
  color:var(--ink);opacity:.62;font-variant-numeric:tabular-nums}
.qcard.done:after{opacity:.32}
.qmini{position:absolute;top:10px;right:10px;z-index:3;padding:3px 9px;font-size:.7rem;
  font-weight:700;border-radius:8px;border:0;color:#241a05;letter-spacing:.04em;
  background:linear-gradient(180deg,#ffe9a8,#d8b25a);box-shadow:0 4px 12px -6px #000}
.qmini:hover{transform:none;filter:brightness(1.08)}

/* ---- the hand-in overlay -------------------------------------------------------- */
.qmask{position:fixed;inset:0;z-index:80;display:none;align-items:center;justify-content:center;
  padding:18px;background:rgba(5,4,3,.76)}
.qmask.on{display:flex}
.qdlg{width:min(660px,100%);max-height:88vh;overflow:auto;background:#12100c;
  background:color-mix(in srgb,var(--ink,#7a6a3a) 9%,#0c0a07);
  border:2px solid var(--ink,var(--acc2));border-radius:18px;padding:20px 22px 22px;
  box-shadow:0 40px 90px -40px #000, 0 0 70px -34px var(--ink,transparent),
    0 0 0 1px rgba(255,255,255,.04) inset;
  animation:pop .22s ease-out}
@keyframes pop{from{transform:scale(.94);opacity:0}to{transform:scale(1);opacity:1}}
.qdlg h2{font-family:Georgia,serif;font-weight:400;font-size:1.42rem;margin:8px 0 4px;
  color:var(--ink);
  color:var(--ink,var(--ink))}
.qd-head{display:flex;align-items:center;gap:10px}
.qd-x{padding:2px 10px;font-size:1.05rem;line-height:1.3}
.qchip{font-size:.6rem;letter-spacing:.1em;text-transform:uppercase;color:var(--ink);
  border:1px solid var(--ink);border-radius:6px;padding:1px 6px;font-weight:400;opacity:.85}
.qreqwrap{margin:10px 0 4px;padding:14px 16px 15px;border-radius:14px;
  border:1px solid var(--ink,var(--acc));background:linear-gradient(180deg,
  rgba(255,255,255,.07),rgba(255,255,255,.02));box-shadow:0 0 26px -14px var(--ink,var(--acc))}
.qreqcap{display:block;font-size:.6rem;letter-spacing:.2em;text-transform:uppercase;
  color:var(--ink);opacity:.8;margin-bottom:4px}
.qreq{margin:0;font-family:Georgia,'Times New Roman',serif;font-weight:700;
  font-size:clamp(1.45rem,3.4vw,2.15rem);line-height:1.14;letter-spacing:.005em;
  color:var(--ink,var(--acc))}
.qline{color:var(--muted);font-size:.9rem;margin:3px 0 0}
.qbar{height:6px;border-radius:99px;background:rgba(255,255,255,.08);overflow:hidden;
  margin:12px 0 6px}
.qbar i{display:block;height:100%;border-radius:99px;box-shadow:0 0 12px var(--ink);
  background:linear-gradient(90deg,var(--acc2),var(--ink,var(--acc)));transition:width .45s ease}
.qnote{color:var(--muted);font-size:.78rem;font-variant-numeric:tabular-nums}
.qd-pay{margin:12px 0 16px;padding:12px 14px;border:1px solid #8a6a1f;border-radius:12px;
  font-size:.95rem;color:#f6d98a;letter-spacing:.01em;
  background:linear-gradient(180deg,rgba(255,206,84,.13),rgba(255,206,84,.04));
  box-shadow:0 0 30px -20px #ffce54 inset}
.qd-pay .paylab{font-size:.62rem;letter-spacing:.18em;text-transform:uppercase;
  color:#c9a45c;margin-right:8px}
.qd-pay b{font-variant-numeric:tabular-nums;color:#ffe6a6;font-weight:700}
.qd-pay .item{color:#f6d98a}
.qd-pay .sep{color:#8a6a1f;padding:0 7px}
.qwiki{display:inline-block;margin-top:8px;color:var(--ink);opacity:.9;font-size:.84rem;
  text-decoration:none;border-bottom:1px dotted var(--ink)}
.qwiki:hover{opacity:1}
.qd-clock{font-size:.7rem;letter-spacing:.04em;color:var(--ink);opacity:.82;
  font-variant-numeric:tabular-nums;margin-right:12px;white-space:nowrap}
.qd-row{display:flex;gap:10px;align-items:center;margin-top:8px;flex-wrap:wrap}
textarea{width:100%;font:inherit;font-size:.9rem;background:#0b0a07;color:var(--ink);
  border:1px solid var(--line);border-radius:10px;padding:9px 11px;resize:vertical}
.qres{margin-top:10px;font-size:.86rem}
.qres div{padding:4px 0;border-bottom:1px solid rgba(255,255,255,.06)}
.qres .rok{color:#9ae6b4}
.qres .rbad{color:#fca5a5}
.qd-claim{margin-top:14px}

.qtoast{position:fixed;left:50%;bottom:26px;transform:translateX(-50%);z-index:90;
  background:#171309;border:1px solid var(--acc);border-radius:12px;padding:10px 16px;
  color:var(--ink);font-size:.9rem;box-shadow:0 12px 40px -12px var(--glow)}
.qtoast.off{display:none}

/* ---- the golden pass ----------------------------------------------------------- */
.passhead{text-align:center;margin:0 0 16px}
.passhead h1{font-family:Georgia,serif;font-weight:400;font-size:clamp(1.9rem,4vw,2.8rem);
  margin:6px 0 8px;color:#f7dc8a}
.passsum{display:flex;justify-content:center;gap:34px;margin:16px 0 12px;flex-wrap:wrap}
.passsum div{display:flex;flex-direction:column;align-items:center;gap:2px}
.passsum b{font-family:Georgia,serif;font-size:1.85rem;color:#f7dc8a;
  font-variant-numeric:tabular-nums;line-height:1.1}
.passsum span{color:var(--muted);font-size:.62rem;letter-spacing:.14em;text-transform:uppercase}
#pOpen{cursor:pointer}
#pOpen:hover{color:#fff3c4}
.pbar{max-width:520px;margin:0 auto;height:12px;border-radius:99px;
  background:rgba(255,255,255,.07);overflow:hidden;box-shadow:inset 0 1px 3px rgba(0,0,0,.6)}
.pbar i{display:block;height:100%;border-radius:99px;
  background:linear-gradient(90deg,#8a6620,#f7dc8a);transition:width .5s ease}
#pNext{margin-top:10px}
.tierpick{display:flex;justify-content:center;gap:10px;margin:10px 0 4px}
.tierpick label{display:flex;gap:8px;align-items:center;color:var(--muted);font-size:.74rem;
  letter-spacing:.12em;text-transform:uppercase}
.tierpick select{font:inherit;font-size:.86rem;text-transform:none;letter-spacing:0;
  background:#100e08;color:var(--ink);border:1px solid rgba(247,220,138,.4);border-radius:10px;
  padding:6px 10px}
.passmult{max-width:660px;margin:0 auto 26px;text-align:center;padding:12px 16px;
  border:1px dashed rgba(247,220,138,.45);border-radius:14px;color:#e8d9b4;font-size:.9rem;
  background:rgba(247,220,138,.05)}
.passmult b{color:#f7dc8a}

.pass{position:relative;max-width:680px;margin:0 auto 10px;padding:0}
.pass:before{content:'';position:absolute;left:34px;top:6px;bottom:6px;width:6px;
  border-radius:4px;background:linear-gradient(180deg,#6b4e10,#f7dc8a 8%,#c9a43c 55%,
  #f7e8b6 92%,#6b4e10);box-shadow:0 0 20px rgba(247,220,138,.28)}
.plevel{position:relative;display:grid;grid-template-columns:74px minmax(0,1fr) 132px;
  gap:14px;align-items:center;margin:0 0 10px}
.pdot{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;
  justify-content:center;justify-self:center;font-size:.76rem;font-weight:700;
  font-variant-numeric:tabular-nums;background:#0d0b07;border:3px solid #a98a3e;color:#c9b98a;
  transition:transform .2s ease}
.pcard{border:1px solid #3a3222;border-radius:13px;padding:10px 14px;
  background:linear-gradient(180deg,#1a1710,#12100b);min-width:0}
.pline{display:flex;justify-content:space-between;align-items:baseline;gap:10px;flex-wrap:wrap}
.pline b{font-variant-numeric:tabular-nums;color:#f7dc8a}
.pat{color:var(--muted);font-size:.72rem;margin-top:2px;font-variant-numeric:tabular-nums}
.pi{display:inline-flex;gap:3px;align-items:baseline;font-size:.74rem;color:#cbbf9a;
  margin-left:6px;padding:1px 6px;border-radius:99px;border:1px solid rgba(255,255,255,.09)}
.pi i{font-style:normal;font-size:.86rem}
.ptag{font-size:.58rem;letter-spacing:.1em;text-transform:uppercase;border-radius:5px;
  padding:1px 6px;border:1px solid currentColor;margin-left:6px}
.ptag.violet{color:#c3a9f7}
.ptag.cyan{color:#67e8f9}
.ptag.gold{color:#f7dc8a}
.pact{text-align:right;min-width:0}
.pact .btn,.pact button{padding:6px 12px;font-size:.8rem;white-space:nowrap}
.pnote{color:var(--muted);font-size:.76rem;font-variant-numeric:tabular-nums}

/* milestones: a whole Booster every fourth level, a checkpoint every twenty-fifth */
.plevel.small .pdot{width:44px;height:44px;border-color:#c3a9f7;color:#f0e6ff;background:#171226;
  box-shadow:0 0 14px rgba(195,169,247,.4)}
.plevel.small .pdot span{font-size:1rem}
.plevel.pack{margin-top:20px}
.plevel.pack .pdot{width:56px;height:56px;border-width:3px;border-color:#67e8f9;color:#eafeff;
  background:radial-gradient(circle at 50% 32%,#14616f,#08222a 72%);
  box-shadow:0 0 26px rgba(103,232,249,.6),inset 0 0 14px rgba(103,232,249,.35)}
.plevel.pack .pdot span{font-size:1.16rem}
.plevel.pack .pcard{border-color:rgba(103,232,249,.55);
  background:linear-gradient(180deg,rgba(103,232,249,.13),rgba(8,34,42,.6))}
.plevel.pack .pline b{color:#a8f0ff}
.plevel.final{margin-top:22px}
.plevel.final .pdot{width:66px;height:66px;border-color:#ffe9a8;color:#2a1e06;
  background:linear-gradient(160deg,#fff6d2,#f7dc8a 45%,#a8801f 92%);
  box-shadow:0 0 34px rgba(247,220,138,.75)}
.plevel.final .pdot span{font-size:1.24rem}
.plevel.final .pcard{border-color:rgba(247,220,138,.8);
  background:linear-gradient(180deg,rgba(247,220,138,.17),rgba(60,42,10,.55));
  box-shadow:0 18px 44px -32px #f7dc8a}

/* the level under the mouse */
.ptip{position:fixed;left:0;top:0;z-index:120;width:max-content;max-width:330px;
  padding:10px 12px;border-radius:12px;border:1px solid var(--acc);background:#0d0b07;
  color:var(--ink);font-size:.82rem;box-shadow:0 18px 44px -18px #000;pointer-events:none;
  opacity:0;transform:translateY(4px);transition:opacity .12s ease,transform .12s ease}
.ptip.on{opacity:1;transform:none}
.ptip .tl{display:block;font-size:.64rem;letter-spacing:.13em;text-transform:uppercase;
  color:var(--muted);margin-bottom:3px}
.ptip .tv{display:block;font-family:Georgia,serif;font-size:1.05rem;color:#f7dc8a}
.ptip .ti{display:flex;gap:14px;justify-content:space-between;padding:3px 0;
  border-bottom:1px solid rgba(255,255,255,.07)}
.ptip .ti:last-of-type{border-bottom:0}
.ptip .st{margin-top:7px;font-size:.77rem;line-height:1.35}
.ptip .ok{color:#9ae6b4}
.ptip .no{color:#fca5a5}
.ptip .violet{color:#c3a9f7}

/* claimed and future */
.plevel.taken{opacity:.45}
.plevel.taken .pdot{background:#2a2620;border-color:#4a4335;color:#8a8272}
.plevel.locked .pdot{border-color:#4a4335;color:#6b6350}
.plevel.locked .pcard{background:#100e0a;border-color:#2b2418}
.plevel.locked .pline b{color:#8a7d5f}
.plevel.open .pdot{background:#f7dc8a;border-color:#f7dc8a;color:#2a1e06;
  box-shadow:0 0 16px rgba(247,220,138,.55)}
.plevel.open .pcard{border-color:rgba(247,220,138,.6);
  background:linear-gradient(180deg,rgba(247,220,138,.10),rgba(247,220,138,.02))}

/* the level the player is working towards: light, dark, light */
.plevel.next .pdot{animation:dotflicker 2.8s ease-in-out infinite}
.plevel.next .pcard{animation:cardflicker 2.8s ease-in-out infinite}
@keyframes dotflicker{
  0%,100%{background:#f9e7a8;border-color:#f9e7a8;color:#2a1e06;
    box-shadow:0 0 26px rgba(249,231,168,.85)}
  50%{background:#241d0d;border-color:#5a4a22;color:#7a6a3a;box-shadow:none}
}
@keyframes cardflicker{
  0%,100%{border-color:#f9e7a8;
    background:linear-gradient(180deg,rgba(249,231,168,.18),rgba(249,231,168,.04));
    box-shadow:0 0 26px -6px rgba(249,231,168,.5)}
  50%{border-color:#3a3222;background:#0f0d09;box-shadow:none}
}
@media (prefers-reduced-motion: reduce){
  .plevel.next .pdot,.plevel.next .pcard{animation:none}
}
.lapline{position:relative;display:flex;flex-wrap:wrap;gap:4px 12px;align-items:baseline;
  justify-content:center;margin:26px 0 10px;padding:10px 12px;border-top:1px solid #3a3222;
  border-bottom:1px solid #3a3222;text-align:center}
.lapline b{font-size:.68rem;letter-spacing:.22em;text-transform:uppercase;color:#f7dc8a;
  font-weight:600}
.lapline span{font-size:.78rem;color:var(--muted)}
.passend{max-width:620px;margin:26px auto 34px;text-align:center;color:var(--muted);
  font-size:.86rem;border-top:1px dashed #3a3222;padding-top:18px}
"""


# --------------------------------------------------------------------------- app
app = FastAPI(docs_url=None, redoc_url=None, title="Real Humans · Mystery BITS")


def current_user(request, db):
    blob = unsign(request.cookies.get(COOKIE))
    if not blob:
        return None
    try:
        uid = int(blob.get("uid") or 0)
    except (TypeError, ValueError):
        return None
    return db.get(User, uid) if uid else None


def is_admin(user):
    if not user:
        return False
    if user.is_admin:                       # only ever set by a bank sync or by you, in the DB
        return True
    return not user.password_hash and name_key(user.lichess_id) == ADMIN_LICHESS


def login_cookie(resp, user):
    resp.set_cookie(COOKIE, sign({"uid": user.id}), httponly=True, samesite="lax",
                    max_age=60 * 60 * 24 * 30, secure=BASE_URL.startswith("https"))
    return resp


def ensure_admin_flag(db, user):
    """Called on every successful login. The admin is never left waiting for approval:
    before the first bank upload there is nobody else to approve them."""
    if user.password_hash or name_key(user.lichess_id) != ADMIN_LICHESS:
        return
    changed = False
    if not user.is_admin:
        user.is_admin, changed = True, True
    if not user.approved:
        user.approved, changed = True, True
    if changed:
        db.commit()


@app.on_event("startup")
def _startup():
    Base.metadata.create_all(engine)
    # If a column cannot be added there is no point serving: every page that reads a player
    # would answer 500. Failing here puts the reason in the deploy log instead.
    ensure_columns(strict=True)
    db = SessionLocal()
    try:
        backfill_awards(db)
    finally:
        db.close()
    print("ready: three wheels, migration ok")


def player_payload(db, user):
    """Everything the player page needs, in one object. The page switches wheels from this
    and never has to fetch a wheel it has not seen yet."""
    counts = wheel_counts(db, user.id)
    have = unlocked_wheels(db, user, counts)
    state = state_of(db, user)
    rank = user.bank_rank
    wheels = []
    for w in (1, 2, 3):
        spec = WHEELS[w]
        avg = average_return(w)
        wheels.append({
            "id": w, "numeral": spec["numeral"], "name": spec["name"], "tag": spec["tag"],
            "mood": spec["mood"], "cost": spec["cost"], "maxWager": wheel_max_wager(w),
            "wager": bool(spec["wager"]), "unlocked": w in have,
            "multi": wager_open(db, user, w, counts=counts), "wagerFrom": wager_from(w),
            "wagerAfter": WAGER_AFTER[w], "wagerRank": WAGER_MIN_RANK[w],
            "progress": progress_for(db, user, w, counts=counts, have=have),
            "average": {"per": round(avg["per_spin"], 2), "cost": avg["cost"],
                        "pct": round(avg["pct"], 1)},
            "slices": [{"label": s["label"], "lines": s["lines"], "emoji": s["emoji"],
                        "code": s["code"], "kind": s["kind"], "amount": int(s["amount"]),
                        "color": s["color"], "ink": s["ink"], "note": s["note"],
                        "cap": int(s.get("cap") or 0), "img": s.get("img", ""),
                        "pct": round(int(s["weight"]) / 100.0, 2)} for s in spec["slices"]],
            "free": free_state(db, user, w),
        })
    return {"wheels": wheels, "active": 1,
            "multi": any(wager_open(db, user, w, counts=counts) for w in (1, 2, 3)),
            "available": state["available"], "bank": state["bank"], "delta": state["delta"],
            "exchange": exchange_list(db, user),
            "display": user.display or user.lichess_id, "jackpot": jackpot_value(db),
            "ping": PING_EVERY, "reveal": REVEAL_AFTER, "ttl": SPIN_TTL,
            "is_admin": is_admin(user)}


@app.get("/jackpot.png")
def jackpot_png():
    """The pot's own icon, cut to a coin."""
    blob = base64.b64decode(JACKPOT_ICON.split(",", 1)[1])
    return Response(blob, media_type="image/png",
                    headers={"Cache-Control": "public, max-age=31536000"})


@app.get("/art/{name}.webp")
def art(name: str):
    """One of the nine pictures, off the disk. Immutable, so the browser keeps it for a year."""
    if not name.replace("-", "").isalnum():
        return Response("no such picture", status_code=404)
    path = os.path.join(ART_DIR, "%s.webp" % name)
    if not os.path.isfile(path):
        return Response("no such picture", status_code=404)
    return FileResponse(path, media_type="image/webp",
                        headers={"Cache-Control": "public, max-age=31536000"})


@app.get("/emoji-sheet.png")
def emoji_sheet():
    blob = base64.b64decode(EMOJI_SHEET.split(",", 1)[1])
    return Response(blob, media_type="image/png",
                    headers={"Cache-Control": "public, max-age=31536000"})


@app.get("/healthz")
def healthz():
    return {"ok": True, "wheels": len(WHEELS)}


@app.get("/", response_class=Response)
def home(request: Request, db=Depends(get_db)):
    """The realm: two doors, and a third wall waiting for its picture."""
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(), media_type="text/html")
    touch(db, user, force=True)
    board = quest_board(db, user)
    ready = sum(1 for r in board["rooms"] for q in r["quests"]
                if not q["claimed"] and q["progress"]["done"])
    payload = {"tier": board["tier"], "tier_name": board["tier_name"],
               "tier_long": board["tier_long"], "level": board["level"], "ready": ready}
    admin = is_admin(user) and not view_as_player(request)
    return Response(realm_page(user, payload, admin=admin, banner=view_banner(request)),
                    media_type="text/html")


@app.get("/wheel", response_class=Response)
def wheel_home(request: Request, db=Depends(get_db)):
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(), media_type="text/html")
    touch(db, user, force=True)
    payload = player_payload(db, user)
    admin = is_admin(user) and not view_as_player(request)
    payload["is_admin"] = admin
    return Response(index_page(user, payload, payload["delta"], admin=admin,
                               banner=view_banner(request)), media_type="text/html")


# --- auth
@app.get("/auth/lichess")
def auth_lichess():
    verifier, challenge = pkce()
    state = secrets.token_urlsafe(16)
    resp = RedirectResponse(lichess_url(state, challenge))
    resp.set_cookie("bs_oauth", sign({"state": state, "verifier": verifier}),
                    httponly=True, samesite="lax", max_age=600)
    return resp


@app.get("/auth/callback")
def auth_callback(request: Request, code: str = "", state: str = "", db=Depends(get_db)):
    blob = unsign(request.cookies.get("bs_oauth"))
    if not blob or blob.get("state") != state:
        return Response(login_page("That login link expired. Try again."), media_type="text/html",
                        status_code=400)
    try:
        acc = lichess_account(lichess_token(code, blob["verifier"])["access_token"])
    except LichessError as exc:
        return Response(login_page("Lichess did not finish the login: %s." % exc),
                        media_type="text/html", status_code=502)
    except Exception as exc:                              # noqa: BLE001
        return Response(login_page("Lichess did not finish the login (%s)." % exc),
                        media_type="text/html", status_code=502)
    lid = (acc.get("id") or "").lower()
    user = db.execute(select(User).where(User.lichess_id == lid)).scalar_one_or_none()
    if not user:
        user = User(lichess_id=lid, display=acc.get("username") or lid)
        db.add(user)
        db.commit()
    apply_bank_to_user(db, user)
    ensure_admin_flag(db, user)
    return login_cookie(RedirectResponse("/", status_code=303), user)


@app.post("/auth/local")
def auth_local(username: str = Form(...), password: str = Form(...), mode: str = Form("login"),
               db=Depends(get_db)):
    if not ALLOW_LOCAL:
        return Response(login_page("Use the Lichess button. Local accounts are turned off."),
                        media_type="text/html", status_code=403)
    lid = username.strip().lstrip("@").lower()
    if name_key(lid) == ADMIN_LICHESS:
        return Response(login_page("The admin account must be signed in with Lichess."),
                        media_type="text/html", status_code=403)
    if not lid or " " in lid:
        return Response(login_page("Use your Lichess username, without spaces."),
                        media_type="text/html", status_code=400)
    user = db.execute(select(User).where(User.lichess_id == lid)).scalar_one_or_none()
    if mode == "register":
        if user and user.password_hash:
            return Response(login_page("That name already has an account. Log in instead."),
                            media_type="text/html", status_code=400)
        if not user:
            user = User(lichess_id=lid, display=username.strip().lstrip("@"))
            db.add(user)
        user.password_hash = hash_password(password)
        db.commit()
        apply_bank_to_user(db, user)
        ensure_admin_flag(db, user)
    else:
        if not user or not user.password_hash or not check_password(password, user.password_hash):
            return Response(login_page("Wrong name or password."), media_type="text/html",
                            status_code=401)
    return login_cookie(RedirectResponse("/", status_code=303), user)


@app.get("/logout")
def logout():
    resp = RedirectResponse("/", status_code=303)
    resp.delete_cookie(COOKIE)
    return resp


# --- player api
@app.get("/api/me")
def api_me(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    touch(db, user)
    return player_payload(db, user)


@app.get("/api/ping")
def api_ping(request: Request, db=Depends(get_db)):
    """The open page says hello, so the admin can see who is actually there."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"ok": False}, status_code=401)
    touch(db, user, force=True)
    return {"ok": True, "now": utcnow().isoformat(), "active_seconds": ACTIVE_SECONDS}


@app.post("/api/spin")
async def api_spin(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    touch(db, user)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    use_free = bool(body.get("free"))
    try:
        spin, cost, balance = start_spin(db, user, body.get("wager"), free=use_free,
                                         wheel=body.get("wheel") or 1)
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    return {"spin_id": spin.id, "cost": cost, "balance": balance, "commit": spin.commit,
            "wager": spin.wager, "wheel": int(spin.wheel or 1), "capped": spin.capped,
            "ttl": SPIN_TTL, "free": use_free,
            "free_spins": free_state_all(db, user),
            "reveal_after": REVEAL_AFTER, "expires_at": spin.expires_at.isoformat()}


@app.post("/api/exchange")
async def api_exchange(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    touch(db, user)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        bits = convert_assets(db, user, body.get("key"), body.get("qty"))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    state = state_of(db, user)
    return {"bits": bits, "available": state["available"], "delta": state["delta"],
            "line": delta_line(state["delta"]),
            "name": ITEMS[str(body.get("key"))]["name"],
            "exchange": exchange_list(db, user)}


@app.post("/api/spin/{spin_id}/reveal")
def api_reveal(spin_id: str, request: Request, db=Depends(get_db)):
    """Where it stopped. Nothing is paid yet."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    try:
        spin = reveal_spin(db, user, spin_id)
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    payload = {"index": spin.index_landed, "label": spin.label, "kind": spin.kind,
               "payout": spin.payout, "prize_qty": spin.prize_qty, "wager": spin.wager,
               "wheel": int(spin.wheel or 1), "seed": spin.seed, "commit": spin.commit,
               "check": {"sha256_seed": commit_of(spin.seed) == spin.commit,
                         "index_from_seed": pick_index(int(spin.wheel or 1), spin.seed)}}
    if spin.kind == "jackpot":
        payload["pot"] = jackpot_value(db)
    return payload


@app.post("/api/spin/{spin_id}/claim")
def api_claim(spin_id: str, request: Request, db=Depends(get_db)):
    """Collect it. If the page was closed before this call, the spin is a forfeit."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    try:
        spin, fresh = claim_spin(db, user, spin_id)
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    return {"paid": spin.payout, "prize_qty": spin.prize_qty, "label": spin.label,
            "kind": spin.kind, "index": spin.index_landed, "wager": spin.wager,
            "wheel": int(spin.wheel or 1), "note": spin.note or "",
            "balance": state_of(db, user)["available"], "replayed": not fresh,
            "free": spin.cost == 0, "free_spins": free_state_all(db, user),
            "seed": spin.seed, "commit": spin.commit, "status": spin.status,
            "jackpot": jackpot_value(db)}


@app.get("/api/spins")
def api_spins(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "not signed in"}, status_code=401)
    sweep(db)
    rows = db.execute(select(Spin).where(Spin.user_id == user.id)
                      .order_by(Spin.created_at.desc()).limit(200)).scalars().all()
    return [{"id": s.id, "created_at": s.created_at.isoformat(), "wager": s.wager,
             "wheel": int(s.wheel or 1), "badge": wheel_badge(s.wheel),
             "cost": s.cost, "status": s.status, "label": s.label or "",
             "kind": s.kind or "", "payout": s.payout or 0, "index": s.index_landed,
             "prize_qty": s.prize_qty or 0, "note": s.note or "",
             "free": s.cost == 0} for s in rows]


# --- admin
@app.get("/admin", response_class=Response)
def admin_home(request: Request, db=Depends(get_db)):
    who = admin_guard(request, db)
    if not who:
        user = current_user(request, db)
        if user:
            message = ("You are signed in as @%s, but this page belongs to @%s. If that is the "
                       "wrong name, fix BS_ADMIN_LICHESS in your host's environment settings."
                       % (user.lichess_id, ADMIN_RAW.strip().lstrip("@")))
        else:
            message = "Admin is the Lichess account @%s. Log in with it." % ADMIN_RAW.strip().lstrip("@")
        return Response(login_page(message), media_type="text/html", status_code=403)
    since = prizes_since(db)
    meta = {"bank_synced_at": meta_get(db, "bank_synced_at", ""),
            "bank_players": len(bank_rows_list(db)),
            "prizes_since": since.isoformat() if since else "",
            "jackpot": jackpot_value(db),
            "me_unlocked": bool(who and who.test_unlocked),
            "quests": quest_admin_card(db)}
    return Response(admin_page(admin_rows(db), prize_rows(db), meta), media_type="text/html")


@app.post("/admin/sync")
def admin_sync(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    try:
        sync_bank(db)
    except BankError as exc:
        return Response('<p style="font-family:sans-serif">%s</p><p><a href="/admin">back</a></p>'
                        % esc(exc), media_type="text/html", status_code=400)
    return RedirectResponse("/admin", status_code=303)


@app.post("/admin/upload")
async def admin_upload(request: Request, file: UploadFile = File(...), db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    blob = await file.read()
    try:
        parse_bank(blob)                                   # fail loudly before storing
    except BankError as exc:
        return Response(esc(str(exc)), media_type="text/html", status_code=400)
    sync_bank(db, blob=blob, origin="upload")
    return RedirectResponse("/admin", status_code=303)


@app.post("/admin/apply")
def admin_apply(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    now = utcnow()
    for u in db.query(User).all():
        last = db.execute(select(func.max(Ledger.id)).where(Ledger.user_id == u.id)).scalar()
        u.applied_through = int(last or 0)   # the deltas, and nothing else on the user
    meta_set(db, "prizes_applied_at", now.isoformat())      # prize list starts empty again
    db.commit()
    return RedirectResponse("/admin", status_code=303)


@app.post("/admin/unlock")
def admin_unlock(request: Request, db=Depends(get_db)):
    """Testing switch: give the admin account every wheel at once."""
    who = admin_guard(request, db)
    if not who:
        return Response("forbidden", status_code=403)
    who.test_unlocked = not bool(who.test_unlocked)
    db.commit()
    return RedirectResponse("/admin", status_code=303)


@app.post("/admin/jackpot")
def admin_jackpot(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    meta_set(db, "jackpot", "0")
    db.commit()
    return RedirectResponse("/admin", status_code=303)


@app.get("/admin/live.json")
def admin_live(request: Request, db=Depends(get_db)):
    """Who has the page open right now, for the dots on the admin table."""
    if not admin_guard(request, db):
        return JSONResponse({"detail": "forbidden"}, status_code=403)
    now = utcnow()
    out = {}
    for u in db.query(User).all():
        out[str(u.id)] = {"active": is_active(u, now), "seen": seen_iso(u),
                          "seen_ago": ago(seen_iso(u)) if u.last_seen else ""}
    return {"now": now.isoformat(), "active_seconds": ACTIVE_SECONDS, "players": out}


def quest_card(db, user) -> dict:
    """The quests half of the card: the tier, the pass, the seven rooms, and what is in hand.

    Everything here is read off `quest_board`, the same call the palace and the rooms are drawn
    from, so the card can never say "21 ready" over a room with nothing to claim. Counting done
    quests against all-time points instead of each card's own window is exactly the bug that
    used to make it say that.
    """
    tier = quest_tier_of(db, user)
    claimed = claims_of(db, user.id)
    board = quest_board(db, user)
    rooms = []
    ready = 0
    for room in board["rooms"]:
        stats = room["stats"]
        mine = [k for k in claimed if k.startswith(room["key"] + ".")]
        open_ = sum(1 for q in room["quests"] if q["progress"]["done"] and not q["claimed"])
        ready += open_
        rooms.append({"key": room["key"], "name": room["name"],
                      "unit": room["unit"],
                      "unit_plural": room["unit_plural"],
                      "points": stats["points"], "count": stats["count"],
                      "best": stats["best"], "longest": stats["longest"],
                      "battles": stats["battles"], "claimed": len(mine),
                      "available": tier * 7, "open": open_})
    xp = xp_total(db, user.id)
    level = pass_level(xp)
    taken = pass_taken(db, user.id)
    bits_quests = int(db.execute(select(func.coalesce(func.sum(QuestClaim.bits), 0))
                                 .where(QuestClaim.user_id == user.id)).scalar() or 0)
    bits_pass = sum(pass_bits(lv, tier) for lv in taken)
    frag = fragments_of(db, user.id)
    fragments = []
    for key in FRAGMENT_ORDER:
        many = int(frag.get(key, 0))
        if many:
            fragments.append({"key": key, "name": item_name(key), "emoji": item_emoji(key),
                              "qty": many, "parts": many % FRAGMENTS_PER_BOOSTER,
                              "boosters": many // FRAGMENTS_PER_BOOSTER})
    held = {k: int(q or 0) for k, q in db.execute(
        select(Award.key, func.sum(Award.qty)).where(Award.user_id == user.id)
        .group_by(Award.key)).all()}
    assets = [{"key": k, "name": item_name(k), "emoji": item_emoji(k), "qty": v}
              for k, v in sorted(held.items(), key=lambda kv: (SHEET_ORDER(kv[0]), kv[0]))
              if v]
    table = pass_table()
    nxt = next((row for row in table if row["level"] == level + 1), None)
    nxt_level = min(PASS_LEVELS, level + 1)
    return {"tier": tier, "tier_name": QUEST_TIER_NAME[tier],
            "tier_long": QUEST_TIERS[tier - 1]["long"],
            "xp": xp, "level": level, "claimed": len(claimed), "open": ready,
            "pass_done": len(taken), "pass_levels": PASS_LEVELS,
            "pass_total": PASS_TOTAL, "pass_total_tier": pass_total(tier),
            "bits": bits_quests, "bits_quests": bits_quests, "bits_pass": bits_pass,
            "bits_all": bits_quests + bits_pass,
            "fragments": fragments, "assets": assets,
            "frag_qty": sum(f["qty"] for f in fragments),
            "next": {"level": nxt_level, "open": nxt_level <= level,
                     "xp": pass_need(nxt_level), "bits": pass_bits(nxt_level, tier),
                     "items": _item_list(nxt["items"]) if nxt else []},
            "rooms": rooms}


def SHEET_ORDER(key) -> int:
    """Boosters and tokens in the order the hand-over sheet lists them, fragments after."""
    order = PRIZE_KEYS + FRAGMENT_ORDER
    return order.index(key) if key in order else len(order)


def player_stats(db, user) -> dict:
    """One player's card: every spin, what was won and what is still owed, the fragments, the
    three bars. The admin opens it for any player, a player opens it for themselves, and both
    read this function, so the two views can never show different numbers."""
    uid = user.id
    spins = db.execute(select(Spin).where(Spin.user_id == uid)
                       .order_by(Spin.created_at.desc()).limit(600)).scalars().all()
    total = db.execute(select(func.count(Spin.id)).where(Spin.user_id == uid)).scalar()
    collected, staked, won = db.execute(
        select(func.count(Spin.id), func.coalesce(func.sum(Spin.cost), 0),
               func.coalesce(func.sum(Spin.payout), 0))
        .where(Spin.user_id == uid, Spin.status == "settled")).one()
    forfeited = db.execute(select(func.count(Spin.id))
                           .where(Spin.user_id == uid, Spin.status == "forfeited")).scalar()
    best = db.execute(select(func.coalesce(func.max(Spin.payout), 0))
                      .where(Spin.user_id == uid, Spin.status == "settled")).scalar()

    counts = wheel_counts(db, uid)
    have = unlocked_wheels(db, user, counts)
    progress = []
    for w in (1, 2, 3):
        p = progress_for(db, user, w, counts)
        progress.append({"id": w, "numeral": WHEELS[w]["numeral"], "name": WHEELS[w]["name"],
                         "unlocked": w in have, "have": p["have"], "need": p["need"],
                         "unit": p["unit"]})

    frags = fragments_of(db, uid)
    quests = quest_card(db, user)
    # What each world has paid, kept apart. Overall adds the two together and shows nothing of
    # its own: every BITS, every Booster, every fragment belongs to one world or the other.
    led = {reason: int(total or 0) for reason, total in db.execute(
        select(Ledger.reason, func.coalesce(func.sum(Ledger.delta), 0))
        .where(Ledger.user_id == uid).group_by(Ledger.reason)).all()}
    worlds = {}
    for name, palace in (("spins", False), ("quests", True)):
        items = world_items(db, uid, quests=palace)
        loose = world_fragments(db, uid, quests=palace)
        worlds[name] = {
            "bits": (quests["bits_quests"] + quests["bits_pass"]) if palace
                    else led.get("payout", 0) + led.get("jackpot", 0),
            "items": items, "fragments": loose,
            "item_qty": sum(i["qty"] for i in items),
            "frag_qty": sum(f["qty"] for f in loose),
            "boosters": sum(f["boosters"] for f in loose),
        }
    since = prizes_since(db)
    owed = award_totals(db, user_id=uid, since=since).get(uid, {})
    ever = award_totals(db, user_id=uid).get(uid, {})
    row = bank_row(db, user.lichess_id) or {}

    def pack(mapping):
        return [{"key": k, "name": item_name(k), "emoji": item_emoji(k), "qty": int(q)}
                for k, q in sorted(mapping.items(),
                                   key=lambda kv: PRIZE_KEYS.index(kv[0])
                                   if kv[0] in PRIZE_KEYS else 99) if q]

    return {
        "display": user.display or user.lichess_id,
        "lichess_id": user.lichess_id,
        "rank": user.bank_rank or "",
        "title": row.get("title", "") or "",
        "in_bank": bank_row(db, user.lichess_id) is not None,
        "bank": int(user.bank_bits or 0),
        "delta": delta_for(db, uid, user.applied_through or 0),
        "free": free_state_all(db, user),
        "test_unlocked": bool(user.test_unlocked),
        "progress": progress,
        "counts": {str(k): v for k, v in counts.items()},
        "fragments": [{"key": k, "name": "%s fragment" % item_name(FRAGMENTS[k]),
                       "emoji": item_emoji(FRAGMENTS[k]), "count": int(frags.get(k, 0))}
                      for k in FRAGMENT_ORDER if frags.get(k, 0)],
        "owed": pack(owed),
        "ever": pack(ever),
        "quests": quests,
        "worlds": worlds,
        "summary": {"spins": int(total or 0), "collected": int(collected or 0),
                    "staked": int(staked or 0), "won": int(won or 0),
                    "forfeited": int(forfeited or 0), "best": int(best or 0)},
        "spins": [{"when": x.created_at.isoformat(), "wager": x.wager, "cost": x.cost,
                   "wheel": int(x.wheel or 1), "label": x.label or "",
                   "emoji": emoji_of(x.label), "kind": x.kind or "",
                   "payout": x.payout or 0, "prize_qty": x.prize_qty or 0,
                   "note": x.note or "", "free": x.cost == 0, "status": x.status}
                  for x in spins],
    }



@app.get("/admin/player/{uid}.json")
def admin_player_json(uid: int, request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return JSONResponse({"detail": "forbidden"}, status_code=403)
    user = db.get(User, uid)
    if not user:
        return JSONResponse({"detail": "no such player"}, status_code=404)
    return player_stats(db, user)


@app.get("/me/stats.json")
def my_stats_json(request: Request, db=Depends(get_db)):
    """The same card, for whoever is signed in. There is no uid in the address on purpose:
    a player can only ever ask for their own."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    return player_stats(db, user)


@app.get("/admin/deltas.csv")
def admin_deltas(request: Request, db=Depends(get_db)):
    """One line per player: the delta to type into their sheet, and everything owed.

    A to G are the figures the sheet needs. H to R are the items: three logos, then the
    seven boosters, then Legacy Tokens. Fragments are not here, on purpose: they are the
    player's own and Mark applied must not touch them."""
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    since = prizes_since(db)
    totals = award_totals(db, since=since)
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["username", "rank", "spending_before", "delta_to_type_into_H",
                "spending_after", "spins", "staked"] +
               [ITEMS[k]["column"] for k in PRIZE_KEYS])
    for r in admin_rows(db):
        mine = totals.get(r["id"], {})
        counts = [int(mine.get(k, 0)) for k in PRIZE_KEYS]
        if r["delta"] == 0 and r["spins"] == 0 and not any(counts):
            continue
        w.writerow(["@" + str(r["display"]).lstrip("@"), r["rank"], r["bank"], r["delta"],
                    r["available"], r["spins"], r["staked"]] + counts)
    return PlainTextResponse(buf.getvalue(), media_type="text/csv",
                             headers={"Content-Disposition": 'attachment; filename="rh-deltas.csv"'})


@app.get("/admin/spins.csv")
def admin_spins(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["when", "username", "wheel", "wager", "capped", "cost", "free_spin", "status",
                "landed", "kind", "bits_paid", "prize_owed", "note", "seed", "commit"])
    q = select(Spin, User).join(User, Spin.user_id == User.id).order_by(Spin.created_at)
    for spin, user in db.execute(q).all():
        w.writerow([spin.created_at.isoformat(), "@" + (user.lichess_id or ""),
                    WHEELS.get(int(spin.wheel or 1), WHEELS[1])["numeral"], spin.wager,
                    "yes" if spin.capped else "", spin.cost,
                    "yes" if spin.cost == 0 else "", spin.status, spin.label or "",
                    spin.kind or "", spin.payout or 0, spin.prize_qty or 0, spin.note or "",
                    spin.seed or "", spin.commit or ""])
    return PlainTextResponse(buf.getvalue(), media_type="text/csv",
                             headers={"Content-Disposition": 'attachment; filename="rh-spins.csv"'})


@app.get("/admin/prizes.csv")
def admin_prizes(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["username", "prize", "owed"])
    for p in prize_rows(db):
        w.writerow(["@" + str(p["display"]).lstrip("@"), p["name"], p["qty"]])
    return PlainTextResponse(buf.getvalue(), media_type="text/csv",
                             headers={"Content-Disposition": 'attachment; filename="rh-prizes.csv"'})


# --------------------------------------------------------------------------- emoji fallback
# Tiles in this order, one per emoji the three wheels use, 72 px each. Twemoji artwork,
# CC-BY 4.0. Only used when a browser has no colour emoji font of its own.
EMOJI_CODES = ["1f7e2", "1f331", "1f4a7", "1f539", "26a1", "1f49c", "1f3af", "1f36d",
               "1f4bc", "1f4b0", "1f3c6", "1f451", "1f5bc", "1f39e", "1f9ec", "1f504",
               "1f480", "1fa99", "1f4b5", "1f48e", "1f4a0", "1f525", "1f680", "1f31f",
               "1f409", "1f30c", "1f3b0", "1f45b", "1fa8e", "2604", "1f6e1", "1f52e"]

EMOJI_SHEET = "data:image/png;base64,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"


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))

# The pot's own icon: the piggy bank, cut to a coin so it reads on any slice colour.
JACKPOT_ICON = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAKAAAACgCAMAAAC8EZcfAAADAFBMVEWdYKCiWOCaJN2iYGHcYu7ZoKPcouReJN+UIaRlVpsaIJzWJfQXmenboGIPY9tsU2NeH1weYKOqjqTs0t6VKWGqle0fLl1iXdqfIBbPZGDbYiPamykoICQpF9LTYp783yZc4Ppam+OziijWIArt0K5QNpwlR2glFQ2kVy1lDQab7flvVAwiz/mpiGnv5lR0aRlnDQL//wBpkKEiAxbKMJn3pwL/5XL///8sibOoXQDMK17/AAAhCRRVEgCoqlb/fwAKAFj//6qTHgKqUwCfZxi0HwDFigAZTDM9RT0A//9/f39yjD2aMACriRzZqD3/qlXaww3T02zi5YgAAAADAQP5yXmxVgWSRgeNOAUtBXDNZwUQAy9tKAYsBU+rSQN0NgjSdgktBwrshwj+2IP90nlOFwcwBY0sBjDylwvJWQITBE5VJQhMBY/1pg2zZgnru3KUVgtMBnHoeQQYBGxPBq4xFU9OF25LOCjThQ38/ParOAN1RQs1FAowFi9rGQXzqCxKB1H5thBMCgUsKCuLKAVLF1C1k1gxFW9xaFT1ti9OF48DAQBSFqxrBrDtlys0BqrNeC58YzvMpm9QI0yOSC75xy7Shi4PFlBuBtByN5JQJoyRVy1NFy8AAAEwFo/944sCAQEXFRGwaC0BAAFsJ4/naAP72E+QZjPtqE/xt1D7xhH1xk5RBc1rKE+tiVQAAAELFm1MBy5nB5FtFpBuGMtuNm2wdjBtJ6+MR06LV4+ydg/OmVH9+HBQJy5vJ82QBe5vOC1xN1AJJ29wKDBsJ25zRiysWC3LSAL81y8EAwIvJXCLNc6NZ5FxBfK8oW9OJW+LGQfSly9tGLCKZ0sHN48IVrBvNquvF/BRJ6tqFnGNRXCzeEuymm3uWPtTF81KRTxzWDOLNiyKOKv4yoj9+JD9+tEHJ4tVNRBwVk6ZZhLOiVA1F66xBfj9+62JV0zOd0z1h/n2l/n95U745/gKSJIISbCYh2TVlgoyJ7Q1MzFpGTKNOE7y1vn8528Fds9QRU9tODkLAAABAHRSTlP//////////////////v/////////////+////9P////////////8h//H/+v///wYVAf+g/woDAf8R/wFuoAwCDgNwcJsDYQr/AgIdrVm8A6eUuwD+/v7//v/+//7///7+/v/8/v/////+//7////+/v///////////////v3////+//////7/////MP////////79///+////////jf/8r/z/df/////////////+V////////////////v////////////////7G//////////////////////////////////7////+////////////////////////////////lJbFjQAAPslJREFUeNrNvQd8U1e66Lu1t7osS+4N2/QhIW3amTlzytx7zrn3vXtff8h7b21tVaxeLMmyLNxt7Bg7bgE3bMeA425MAIPpvYYSei8JvYUOIaGE+y3JEJJAwmTmnHtX+BnbQPTX17+11/qMTfnF69f/z+9HPvvgk48/mvvpKMXzNerTuR99/MkHU/4GC/ul//Dvfx387ZOP536qUHzx4Ycfvp+W8XylvQ/f+EKh+HTux58E/9o//McDTpnyf/xf/zZZkX2gJyMtbSpaac9Wevqzb2T0HMhWfPrRJ//xEvyHD/71/97+pFealjbnO7CXrKlz0tLen5GtmPvxB/+RgB98/Km7MA3J6UWY9NB6OeSH8z79ZYy/APCTufM+fD996otkwd9mfobWzAwgf5L+wveDkFMR49xP/n0B330XhPeRIvv974tOenLmVzNgTQ+tnqSO1n2rpkovfzXzpPQFSsSYrfjog383wPf+DHhIeM/o0CtLpZdnfD79m3nfRRiFVretgKZX5ujnfTP98xkzTn428leDjEiMH/z7AP49IP5W8WHGd8JbkD6QNrPnkl7xvaXPmWztspK58SWhr6dnz5jx2YKMEcapUzM+VPxFiK8J+N6UKb/6N92CjBdUe+Lp5YH+irFjk34AmKvroKjcN0a+KjFSWgT51WfPxfiXIb6uBH/1T+zVtKkjqs2YObO3XlFWVJZUXHhi7OTv8dmTenVa+sYIYLxmbDEVFOTnM8Ai058jfvQ3BvxHd13aM+nxIlccsFCjFkilJ9a/76xZQMUjAuMVNxtfspdOSkukjNRle4iP0t05rysYUfbnz8U4NS1b8fHfEPCDudl9z/BmYpz9lQHX2KSVk90rDcNvOy0L3HrE1z1wxRpPJWXUka4CqnULQnojfmVNoFBHPRPvvKczTj5DfD/79fT8GoB/+FjxYUh86SC92ftxvFGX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"

# --------------------------------------------------------------------------- quest routes
@app.get("/quests", response_class=Response)
def quests_home(request: Request, db=Depends(get_db)):
    """The palace: the seven rooms and the pass."""
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(wheel=4), media_type="text/html")
    touch(db, user, force=True)
    board = quest_board(db, user)
    admin = is_admin(user) and not view_as_player(request)
    return Response(palace_page(user, board, admin=admin, banner=view_banner(request)),
                    media_type="text/html")


@app.get("/quests/pass", response_class=Response)
def quests_pass(request: Request, db=Depends(get_db)):
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(wheel=4), media_type="text/html")
    touch(db, user, force=True)
    board = quest_board(db, user)
    admin = is_admin(user) and not view_as_player(request)
    view = None
    if admin:
        try:
            view = int(request.query_params.get("tier") or 0)
        except (TypeError, ValueError):
            view = None
    return Response(pass_page(user, board, admin=admin, banner=view_banner(request),
                              view_tier=view), media_type="text/html")


@app.get("/quests/counter", response_class=Response)
def quests_counter(request: Request, db=Depends(get_db)):
    """The counting room: the player's own record, filed into all seven rooms at once."""
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(wheel=4), media_type="text/html")
    touch(db, user, force=True)
    board = quest_board(db, user)
    admin = is_admin(user) and not view_as_player(request)
    return Response(counter_page(db, user, board, admin=admin, banner=view_banner(request)),
                    media_type="text/html")


@app.get("/api/counter.json")
def api_counter(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    return _counter_payload(db, user)


@app.post("/api/counter/sync")
async def api_counter_sync(request: Request, db=Depends(get_db)):
    """One batch of the player's own battles. Call it again while `left` is not zero."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        return counter_sync(db, user, fresh=bool(body.get("fresh")),
                            budget=body.get("budget"))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)


@app.post("/api/counter/alt")
async def api_counter_alt(request: Request, db=Depends(get_db)):
    """Ask the admin to count a second account."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        return counter_ask_alt(db, user, body.get("handle"))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)


@app.post("/admin/counter/alt")
def admin_counter_alt(request: Request, id: int = Form(0), action: str = Form(""),
                      note: str = Form(""), db=Depends(get_db)):
    """Approve, deny, or take back an approval for a second account."""
    who = admin_guard(request, db)
    if not who:
        return Response("forbidden", status_code=403)
    try:
        counter_decide(db, who, id, action, note)
    except Refused as exc:
        meta_set(db, "counter_said", exc.message)
        db.commit()
    return RedirectResponse("/admin#quests", status_code=303)


@app.get("/quests/{room}", response_class=Response)
def quests_room(room: str, request: Request, db=Depends(get_db)):
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(wheel=4), media_type="text/html")
    if room not in QUEST_ROOM:
        return RedirectResponse("/quests", status_code=303)
    touch(db, user, force=True)
    board = quest_board(db, user)
    admin = is_admin(user) and not view_as_player(request)
    return Response(room_page(user, board, room, admin=admin, banner=view_banner(request)),
                    media_type="text/html")


@app.post("/admin/view")
def admin_view(request: Request, next: str = Form("/"), db=Depends(get_db)):
    """The switch that lets the admin see the site exactly as a player does."""
    if not real_admin(request, db):
        return Response("forbidden", status_code=403)
    resp = RedirectResponse(safe_next(next), status_code=303)
    if view_as_player(request):
        resp.delete_cookie(VIEW_COOKIE)
    else:
        resp.set_cookie(VIEW_COOKIE, "player", httponly=True, samesite="lax",
                        max_age=43200)
    return resp


@app.get("/api/quests.json")
def api_quests(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    return quest_board(db, user)


@app.post("/api/quests/claim")
async def api_quest_claim(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        won = quest_claim(db, user, body.get("key"))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    return {"won": won, "board": quest_board(db, user)}


@app.post("/api/quests/pass")
async def api_quest_pass(request: Request, db=Depends(get_db)):
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        claimed = pass_claim(db, user, level=body.get("level"),
                             everything=bool(body.get("all")))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)
    return {"claimed": claimed, "board": quest_board(db, user)}


@app.post("/api/quests/submit")
async def api_quest_submit(request: Request, db=Depends(get_db)):
    """A player hands in the battles that count for the quest they clicked."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    if not isinstance(body, dict):
        body = {}
    try:
        return quest_submit(db, user, body.get("ids"), room=body.get("room"),
                            key=body.get("key"))
    except Refused as exc:
        return JSONResponse({"detail": exc.message}, status_code=400)


MAX_SUBMIT = 8


def split_ids(raw) -> list:
    """Battle ids out of whatever someone pasted: spaces, commas, or whole links."""
    out = []
    for piece in str(raw or "").replace(",", " ").replace("\n", " ").split():
        for bit in piece.split("/"):
            bit = bit.strip()
            if len(bit) == 8 and bit.isalnum():
                if bit not in out:
                    out.append(bit)
                break
    return out

@app.post("/admin/quests/import")
def admin_quests_import(request: Request, ids: str = Form(""), room: str = Form(""),
                        db=Depends(get_db)):
    """Paste a pile of battle ids: one request each to Lichess, every score filed at once."""
    who = admin_guard(request, db)
    if not who:
        return Response("forbidden", status_code=403)
    wanted = split_ids(ids)
    results = []
    for tid in wanted[:24]:
        try:
            got = import_battle(db, tid, room=(room or None), by=who.id, pause=0.35)
            results.append({"ok": True, "note": "%s \u00b7 %s \u00b7 %d of ours \u00b7 %s points"
                            % (got["name"] or tid, QUEST_ROOM[got["room"]]["name"],
                               got["players"], "{:,}".format(got["total"]))})
        except Refused as exc:
            results.append({"ok": False, "note": "%s: %s" % (tid, exc.message)})
        except Exception as exc:                          # noqa: BLE001
            results.append({"ok": False, "note": "%s: %s" % (tid, exc.__class__.__name__)})
    if not results:
        results = [{"ok": False, "note": "No battle ids in that box."}]
    meta_set(db, "quest_report", json.dumps({"at": utcnow().isoformat(), "results": results}))
    db.commit()
    return RedirectResponse("/admin", status_code=303)


@app.post("/admin/quests/reset")
def admin_quests_reset(request: Request, db=Depends(get_db)):
    if not admin_guard(request, db):
        return Response("forbidden", status_code=403)
    quest_reset(db)
    return RedirectResponse("/admin", status_code=303)

