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
* the XP pass        = 100 levels fed only by quest XP, paid by hand. A whole Booster every
                       fourth level, a checkpoint pack every twenty-fifth, the whole shelf at
                       the hundredth, and a whole pass is worth about what that tier has
                       earned in total (70M at a Heavenly Guardian). The money is counted when
                       the level is claimed, so a promotion in sight is worth waiting for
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
from fastapi.responses import JSONResponse, PlainTextResponse, RedirectResponse, Response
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
<header class=top><a class=brand href="/" title="Back to the realm">Real Humans \u00b7 <b>Mystery BITS</b></a>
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
    if key in FRAG_NAMES:
        return "\U0001F9E9"                     # a jigsaw piece, for a fragment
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
.pm-rooms{margin-top:6px;border-top:1px solid var(--line)}
.pm-room{display:grid;grid-template-columns:minmax(0,1fr) repeat(3,auto);gap:10px;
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
          <div class="lab pm-sec">Fragments, kept for good</div>
          <div id=pmFrags></div>
          <div class="hint" style="margin-top:6px">Three of the same kind make the Booster
            on their own, from a wheel or from a quest.</div>
        </div>
        <div>
          <div class="lab pm-sec">Owed to you</div>
          <div id=pmOwed></div>
          <div class="lab pm-sec">Won in total</div>
          <div id=pmEver class=hint></div>
        </div>
      </div>
    </section>

    <section class=pane data-pane=spins>
      <div class="lab pm-sec">Wheels</div>
      <div class=pm-wheels id=pmWheels></div>
      <div class=pm-sum id=pmSpinSum></div>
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
      <div class="lab pm-sec">The seven rooms</div>
      <div class=pm-rooms id=pmRooms></div>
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

    /* ---- overall: the two worlds added up ---- */
    boxes(document.getElementById('pmSum'), [
      ['In the bank', money(d.bank)], ['Available', money(d.delta)],
      ['Pass level', money(q.level) + ' / ' + money(q.pass_levels)],
      ['Quest BITS', money(q.bits)],
      ['Spins', money(s.spins)], ['Net from spins', money(s.won - s.staked)],
      ['Biggest win', money(s.best)], ['Quests claimed', money(q.claimed)]
    ]);

    document.getElementById('pmFrags').innerHTML = d.fragments.length
      ? d.fragments.map(function(f){
          var pips = '';
          for (var i = 0; i < 3; i++) pips += '<i class="' + (i < f.count ? 'on' : '') + '"></i>';
          return '<div class=frag><span>' + f.emoji + '</span><b>' + esc(f.name) +
            '</b><span class=mono>' + f.count + ' / 3<span class=pips>' + pips + '</span></span></div>';
        }).join('')
      : '<div class=hint>No fragments yet.</div>';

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
      ['Staked', money(s.staked)], ['Paid back', money(s.won)]
    ]);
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

    /* ---- quests ---- */
    boxes(document.getElementById('pmQuestSum'), [
      ['Tier', money(q.tier) + ' \u00b7 ' + esc(q.tier_name || '')],
      ['XP', money(q.xp)], ['Pass claims', money(q.pass_done) + ' / ' + money(q.pass_levels)],
      ['Quests claimed', money(q.claimed)]
    ]);
    document.getElementById('pmRooms').innerHTML = (q.rooms || []).map(function(r){
      return '<div class=pm-room><span class=rn>' + esc(r.name) + '</span>' +
        '<span><b>' + money(r.points) + '</b><i>points</i></span>' +
        '<span><b>' + money(r.count) + '</b><i>' + r.unit_plural + '</i></span>' +
        '<span><b>' + money(r.claimed) + '</b><i>claimed</i></span></div>';
    }).join('') || '<div class=hint>No rooms.</div>';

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
    {"key": "ultra", "name": "Ultrabullet Tower", "unit": "day", "pace": 25,
     "match": ("ultra",),
     "blurb": "Fifteen minutes of reflexes. The tower pays points faster than anywhere else."},
    {"key": "rl", "name": "Rapid League Atrium", "unit": "battle", "pace": 15,
     "match": ("rapid league",),
     "blurb": "The numbered league editions, one hall at a time."},
    {"key": "bundes", "name": "Bundesliga Bastion", "unit": "battle", "pace": 12,
     "match": ("bundesliga", "lichess liga"),
     "blurb": "League fixtures, one match day at a time."},
    {"key": "lmao", "name": "LMAO Pavilion", "unit": "day", "pace": 12,
     "match": ("lmao",),
     "blurb": "Day and night, every day. The oldest habit in the team."},
    {"key": "gp", "name": "Gates of GP", "unit": "day", "pace": 10,
     "match": ("gp chess", "grand prix"),
     "blurb": "Grand Prix days and nights, behind the old gates."},
    {"key": "rapid8", "name": "Realm of Rapid 8+0", "unit": "day", "pace": 12,
     "match": ("rapid 8+0", "8+0"),
     "blurb": "Eight and zero, the long grind."},
    {"key": "frcc", "name": "FRC Fortress", "unit": "battle", "pace": 12,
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

ARCH = [
    {"key": "peak", "pay": 1.0, "xp": 120, "kind": "peak", "name": "Biggest night",
     "line": "score %s points in one battle"},
    {"key": "total", "pay": 1.0, "xp": 150, "kind": "total", "name": "The long haul",
     "line": "score %s points in this room, all of it counting"},
    {"key": "count", "pay": 1.0, "xp": 180, "kind": "count", "name": "Showing up",
     "line": "score points on %s %s"},
    {"key": "streak", "pay": 1.3, "xp": 250, "kind": "streak", "name": "Unbroken",
     "line": "%s %s in a row with points"},
    {"key": "row", "pay": 1.4, "xp": 300, "kind": "row", "name": "Back to back",
     "line": "%s %s in a row with at least %s points"},
    {"key": "fib", "pay": 2.2, "xp": 600, "kind": "fib", "name": "The ladder",
     "line": "a run of %s %s that climbs 1, 1, 2, 3, 5, 8, 13…"},
]
# The two league rooms ask different questions, because a league hands out places rather than
# points: whether the team went up, whether it won the night outright, whether you were the best
# of the team, and whether you were the best of the whole arena on a night the team went down.
# The place thresholds are counts of battles, so they do not depend on the room's pace.
PROMO = [1, 1, 1, 2, 2, 3, 3]
CROWN = [1, 2, 2, 3, 4, 6, 8]
TOP = [2, 3, 5, 7, 10, 14, 18]
CARRY = [1, 1, 1, 2, 2, 3, 3]

LEAGUE_ARCH = [
    {"key": "promo", "pay": 1.3, "xp": 250, "kind": "promo", "name": "Up",
     "line": "be promoted %s editions in a row",
     "line_one": "be promoted in one edition"},
    {"key": "crown", "pay": 1.2, "xp": 200, "kind": "crown", "name": "The crown",
     "line": "win the night outright %s times",
     "line_one": "win the night outright once"},
    {"key": "top", "pay": 1.0, "xp": 180, "kind": "top", "name": "Top of the team",
     "line": "finish top of the team %s times",
     "line_one": "finish top of the team once"},
    {"key": "carry", "pay": 1.5, "xp": 300, "kind": "carry", "name": "Carried down",
     "line": "be first in the whole arena %s times on a battle we went down",
     "line_one": "be first in the whole arena once, on a battle we went down"},
]
ARCHS_FOR = {room: ARCH for room in QUEST_ROOM_KEYS}
ARCHS_FOR["rl"] = LEAGUE_ARCH + ARCH[:2]
ARCHS_FOR["bundes"] = LEAGUE_ARCH + ARCH[:2]

MEGA = {"pay": 8.0, "xp": 2000}
MEGA_LINE = "score %s points here, on %s %s, with %s %s in a row"



QUEST_NAMES = {
    "ultra": {
        "peak": ["Quick Hands", "Sparks Fly", "Lightning Hour", "A Tower Night",
                 "Storm in a Blink", "Tenth-Second Thunder", "The Tower of Storms"],
        "total": ["Blink Count", "Sparks Banked", "The Fast Ledger", "Stored Lightning",
                  "A Storm Collected", "The Thunder Archive", "All the Lightning There Is"],
        "count": ["First Sprint", "Repeated Sparks", "The Quick Habit", "Tower Regular",
                  "Every Bell Struck", "The Unmissing Hour", "Keeper of Every Hour"],
        "streak": ["Two Fast Nights", "Back Again, Fast", "Unbroken Speed", "The Blink Streak",
                   "Sparks Without Pause", "The Relentless Clock", "The Clock That Never Sleeps"],
        "row": ["Fast Twice", "Speed Held", "The Pace Line", "Quick and Steady",
                "The Tower's Tempo", "Thunder on Schedule", "The Law of the Tower"],
        "fib": ["First Rungs", "Climbing Fast", "The Steep Steps", "Stairs of Sparks",
                "The Ascent", "The Lightning Stair", "The Tower Stairway"],
        "mega": ["Tower Stones", "The Tower's Foot", "Halfway Up", "The Storm Gallery",
                 "The Storm Chamber", "The Tower in Full", "The Tower Above the Sky"],
    },
    "rl": {
        "promo": ["A Step Up", "Up the Marble Stair", "Two Floors Higher", "The Atrium Rises",
                  "The Long Ascent", "The Unbroken Climb", "The Atrium Above the Atrium"],
        "crown": ["First Win", "The Hall Cheers", "A Winning Edition", "The Atrium's Night",
                  "The Laurel on the Marble", "A Season of Laurels", "The Atrium Undisputed"],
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
    },
    "bundes": {
        "promo": ["Off the Wall", "Over the Rampart", "The Gate Opens", "Out of the Bastion",
                  "The Bastion Moves Up", "The March Upward", "The Bastion on the Hill"],
        "crown": ["The Gate Holds", "A Fixture Won", "The Bastion's Day", "The Standard Raised",
                  "The Siege Lifted", "A Season Defended", "The Bastion Unbeaten"],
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
    },
    "lmao": {
        "peak": ["Warm-up Laugh", "First Big Laugh", "The Room Laughs", "A Night of Laughter",
                 "Roar of the Pavilion", "Thunderous Laugh", "The Pavilion Shakes"],
        "total": ["Chuckle Count", "Night's Haul", "The Long Joke", "A Hundred Laughs",
                  "The Pavilion Ledger", "The Endless Night", "The Thousand Laughs"],
        "count": ["Show Up, Laugh", "Nightly Habit", "The Regulars", "Lantern Keeper",
                  "Every Night Told", "The Never-Empty Hall", "The Ceaseless Pavilion"],
        "streak": ["Two Nights Out", "Stitched Nights", "Unbroken Laugh", "The Night Shift",
                   "Laugh Without Pause", "The Long Vigil", "The Eternal Evening"],
        "row": ["Steady Laughs", "Back-to-Back Nights", "The Rhythm", "Nightly Quota",
                "The Standing Ovation", "The Roaring Week", "The Pavilion's Law"],
        "fib": ["The Small Climb", "Laughing Ladder", "The Giggling Steps", "Stairs of Mirth",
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
        "streak": ["Two Gates", "Through Again", "Unbroken Road", "The Long Journey",
                   "No Gate Missed", "The Endless Road", "The Road Without End"],
        "row": ["Two Good Gates", "Steady Passage", "The Even Road", "The Grand Rhythm",
                "The Caravan's Pace", "The Grand Procession", "The Law of the Road"],
        "fib": ["First Steps In", "Climbing the Gate", "Steps of Stone", "The Grand Stair",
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
        "streak": ["Two Evenings", "Still Here", "Unbroken Calm", "A Season Held",
                   "No Evening Lost", "The Endless Season", "The Season Without End"],
        "row": ["Two Steady Nights", "The Pace Kept", "The Slow Rhythm", "The Long Beat",
                "The Realm's Pulse", "The Deep Drum", "The Law of the Realm"],
        "fib": ["Small Steps", "The Slow Climb", "Steps of Root", "The Long Stair",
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
        "streak": ["Two Club Nights", "Again, and Again", "Unbroken Fire", "The Long Watch",
                   "No Night Cold", "The Fire That Never Dies", "The Eternal Hearth"],
        "row": ["Two Warm Nights", "Steady Fire", "The Club Rhythm", "The Forge Beat",
                "The Anvil's Pulse", "The Hammering", "The Law of the Fortress"],
        "fib": ["First Climb", "Up the Wall", "The Keep Steps", "The Keep Stairs",
                "The High Wall", "The Tower Top", "The Stairway of Fire"],
        "mega": ["The Hearth Stone", "The Gatepost", "The Fortress Rises", "The Great Fortress",
                 "The Fortress Remembered", "The Fortress in Legend", "The Fortress of Ages"],
    },
}

# The official hierarchical colours out of the Legacy Bank sheet, lifted where the sheet's
# fill is too dark to read on a black page. Tier 6 is the lotus (Immortal Disciple 🪷) and
# tier 7 is the thunderbolt (Heavenly Guardian ⚡), which is how the sheet tells them apart:
# both are near-black navy behind the glyph.
TIER_STYLE = {
    1: {"ink": "#FDFF9F", "glyph": ""},          # Aspirant
    2: {"ink": "#D3E1FF", "glyph": ""},          # Core Member
    3: {"ink": "#FFCDDC", "glyph": ""},          # Manager
    4: {"ink": "#FF5353", "glyph": ""},          # Leader
    5: {"ink": "#9CCB74", "glyph": ""},          # Elder (#385723 lifted)
    6: {"ink": "#F3C7E0", "glyph": "&#10048;"},  # Immortal Disciple: lotus petals
    7: {"ink": "#22D3EE", "glyph": "&#9889;"},   # Heavenly Guardian: cyan lightning
}

# Threshold multipliers, one per tier. Everything is read as a multiple of the room's pace,
# except the counts of days and battles, which are counts.
PEAK = [0.6, 0.9, 1.2, 1.6, 2.1, 2.7, 3.4]
TOTAL = [8, 14, 22, 34, 50, 72, 100]
COUNT_DAY = [3, 5, 8, 12, 17, 24, 32]
COUNT_BATTLE = [2, 3, 5, 7, 10, 14, 18]
STREAK_DAY = [2, 3, 4, 5, 7, 9, 11]
STREAK_BATTLE = [2, 2, 3, 3, 4, 5, 6]
ROW_N = [2, 3, 3, 4, 4, 5, 5]
ROW_K = [0.35, 0.45, 0.6, 0.75, 0.95, 1.2, 1.5]
FIB_LEN_DAY = [4, 5, 6, 7, 8, 9, 10]
FIB_LEN_BATTLE = [3, 4, 4, 5, 6, 7, 8]
MEGA_TOTAL = [16, 36, 65, 105, 160, 240, 340]
MEGA_COUNT_DAY = [8, 13, 20, 29, 41, 56, 74]
MEGA_COUNT_BATTLE = [4, 7, 10, 15, 21, 29, 38]
MEGA_STREAK_DAY = [3, 4, 5, 6, 8, 10, 12]
MEGA_STREAK_BATTLE = [2, 2, 3, 3, 4, 5, 6]

# One purse per tier, times how big the quest is. This is the wheel's scale: a Wheel I spin
# costs 300 and pays 50-1000, a Wheel III spin costs 30,000. A tier 1 quest is about one Wheel I
# spin; a tier 7 monument is a dozen Wheel III spins.
TIER_BITS = [300, 700, 1600, 3600, 8000, 17000, 36000]
FIB = [1, 1, 2, 3, 5, 8, 13, 21, 34, 55]
ARCH_ITEMS = {3: {"frag_x2": 1}, 4: {"frag_x2": 2}, 5: {"frag_x3": 2},
              6: {"frag_x5": 2}, 7: {"frag_x5": 3}}
# The biggest shapes and the monuments hand over something at every tier from three up. Only
# consumables: fragments, Boosters and the odd Legacy piece. No logos, no prefixes.
ARCH_ITEMS_BIG = {5: {"frag_x3": 1}, 6: {"frag_x5": 1}, 7: {"frag_x5": 2}}
MEGA_ITEMS = {1: {}, 2: {}, 3: {"frag_x2": 1}, 4: {"bits_x2": 1, "frag_x2": 2},
              5: {"bits_x2": 2, "frag_x5": 1}, 6: {"bits_x3": 1, "frag_x5": 2},
              7: {"bits_x5": 1, "legacy_x3": 1, "frag_x10": 2}}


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


def _qscale(points, pace) -> int:
    value = points * pace
    if value >= 1000:
        return int(round(value / 100.0)) * 100
    if value >= 100:
        return int(round(value / 10.0)) * 10
    return int(round(value))


def quest_purse(tier, pay) -> int:
    bits = TIER_BITS[tier - 1] * pay
    if bits >= 1000:
        return int(round(bits / 100.0)) * 100
    return int(round(bits / 10.0)) * 10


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
    if kind in ("count", "streak"):
        return int(spec["need"] * session)
    if kind == "row":
        return int(spec["need"] * spec["k"])
    if kind == "fib":
        return int(sum(spec["steps"]))
    if kind in LEAGUE_KINDS:
        return int(spec["need"] * session)
    return int(spec["need_total"] * 2)


def quest_specs(room_key, tier) -> list:
    """The seven quests of one room at one tier: the six, then the monument."""
    room = QUEST_ROOM[room_key]
    pace, daily = room["pace"], room["unit"] == "day"
    unit = "day" if daily else "battle"
    t = tier - 1
    mine = QUEST_NAMES[room_key]
    out = []
    for arch in ARCHS_FOR[room_key]:
        spec = {"key": "%s.t%d.%s" % (room_key, tier, arch["key"]), "room": room_key,
                "tier": tier, "arch": arch["key"],
                "name": mine[arch["key"]][t],
                "kind": arch["kind"], "xp": arch["xp"], "unit": unit,
                "plural": "days" if daily else "battles",
                "bits": quest_purse(tier, arch["pay"])}
        if arch["key"] == "peak":
            spec["need"] = _qscale(PEAK[t], pace)
            spec["line"] = arch["line"] % "{:,}".format(spec["need"])
        elif arch["key"] == "total":
            spec["need"] = _qscale(TOTAL[t], pace)
            spec["line"] = arch["line"] % "{:,}".format(spec["need"])
        elif arch["key"] == "count":
            spec["need"] = (COUNT_DAY if daily else COUNT_BATTLE)[t]
            spec["line"] = arch["line"] % (spec["need"], "days" if daily else "battles")
        elif arch["key"] == "streak":
            spec["need"] = (STREAK_DAY if daily else STREAK_BATTLE)[t]
            spec["line"] = arch["line"] % (spec["need"], "days" if daily else "battles")
        elif arch["key"] in ("promo", "crown", "top", "carry"):
            spec["need"] = {"promo": PROMO, "crown": CROWN, "top": TOP,
                            "carry": CARRY}[arch["key"]][t]
            spec["line"] = (arch["line_one"] if spec["need"] == 1
                            else arch["line"] % spec["need"])
        elif arch["key"] == "row":
            spec["need"] = ROW_N[t]
            spec["k"] = _qscale(ROW_K[t], pace)
            spec["line"] = arch["line"] % (spec["need"], "days" if daily else "battles",
                                           "{:,}".format(spec["k"]))
        else:
            length = (FIB_LEN_DAY if daily else FIB_LEN_BATTLE)[t]
            step = max(1.0, pace / 12.0)
            spec["need"] = length
            spec["steps"] = [max(1, int(round(FIB[i] * step))) for i in range(length)]
            spec["line"] = arch["line"] % (length, "days" if daily else "battles")
        if tier >= 3 and arch["key"] in ("fib", "row", "promo", "crown"):
            spec["items"] = dict(ARCH_ITEMS[tier])
        elif tier >= 5 and arch["key"] in ("peak", "total", "carry"):
            spec["items"] = dict(ARCH_ITEMS_BIG[tier])
        spec["effort"] = _qeffort(spec)
        out.append(spec)
    mega = {"key": "%s.t%d.mega" % (room_key, tier), "room": room_key, "tier": tier,
            "arch": "mega", "name": mine["mega"][t],
            "kind": "mega", "xp": MEGA["xp"], "unit": unit,
            "plural": "days" if daily else "battles",
            "bits": quest_purse(tier, MEGA["pay"]),
            "need_total": _qscale(MEGA_TOTAL[t], pace),
            "need_count": (MEGA_COUNT_DAY if daily else MEGA_COUNT_BATTLE)[t],
            "need_streak": (MEGA_STREAK_DAY if daily else MEGA_STREAK_BATTLE)[t],
            "items": dict(MEGA_ITEMS[tier])}
    mega["line"] = MEGA_LINE % ("{:,}".format(mega["need_total"]), mega["need_count"],
                                "days" if daily else "battles",
                                mega["need_streak"], "days" if daily else "battles")
    mega["effort"] = _qeffort(mega)
    out.append(mega)
    return out


def quest_spec(key):
    """Find a quest by its key, without trusting the caller for anything else."""
    parts = str(key or "").split(".")
    if len(parts) != 3:
        return None
    room, tpart, _ = parts
    if room not in QUEST_ROOM or not tpart.startswith("t") or not tpart[1:].isdigit():
        return None
    tier = int(tpart[1:])
    if not 1 <= tier <= len(QUEST_TIERS):
        return None
    for spec in quest_specs(room, tier):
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


def league_rows(db, user_id, room) -> list:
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
        out["crown"] = sum(1 for b in league if b["rank"] == 1)
        out["top"] = sum(1 for b in league if b["place"] == 1)
        out["carry"] = sum(1 for b in league if b["arena"] == 1 and b["moved"] < 0)
        out["up"] = sum(1 for b in league if b["moved"] > 0)
        out["down"] = sum(1 for b in league if b["moved"] < 0)
        out["divisions"] = sorted({b["division"] for b in league if b["division"]})
    return out


def room_stats(db, user_id, room_key) -> dict:
    """The one call the pages make: the plain rows, plus the league places where they exist."""
    rows = quest_rows(db, user_id, room_key)
    league = league_rows(db, user_id, room_key) if room_key in LEAGUE_ROOMS else None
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
LEAGUE_KINDS = ("promo", "crown", "top", "carry")


def mega_met(stats, spec) -> bool:
    return (stats["points"] >= spec["need_total"]
            and stats["count"] >= spec["need_count"]
            and stats["longest"] >= spec["need_streak"])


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
    if spec["kind"] == "streak":
        return stats["longest"] >= spec["need"]
    if spec["kind"] == "row":
        return quest_run(stats, spec["k"]) >= spec["need"]
    return quest_ladder(stats, spec["steps"]) >= spec["need"]


def _pct(have, need) -> int:
    need = int(need or 0)
    return 100 if need <= 0 else int(min(100, 100.0 * int(have or 0) / need))


def quest_progress(stats, spec) -> dict:
    """What the page needs: how far, out of how much, and a line of context."""
    if spec["kind"] == "mega":
        pct = int(min(100, min(100.0 * stats["points"] / max(1, spec["need_total"]),
                               100.0 * stats["count"] / max(1, spec["need_count"]),
                               100.0 * stats["longest"] / max(1, spec["need_streak"]))))
        note = "%s / %s points · %s / %s %s · best run %s / %s %s" % (
            "{:,}".format(stats["points"]), "{:,}".format(spec["need_total"]),
            stats["count"], spec["need_count"], spec["plural"],
            stats["longest"], spec["need_streak"], spec["plural"])
        return {"have": pct, "need": 100, "pct": pct, "note": note,
                "done": mega_met(stats, spec)}
    kind = spec["kind"]
    if kind == "promo":
        return {"have": int(stats.get("promo", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("promo", 0), spec["need"]),
                "note": "longest run of promotions so far: %s" % int(stats.get("promo", 0)),
                "done": int(stats.get("promo", 0)) >= int(spec["need"])}
    if kind == "crown":
        return {"have": int(stats.get("crown", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("crown", 0), spec["need"]),
                "note": "battles we won outright: %s" % int(stats.get("crown", 0)),
                "done": int(stats.get("crown", 0)) >= int(spec["need"])}
    if kind == "top":
        return {"have": int(stats.get("top", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("top", 0), spec["need"]),
                "note": "times you finished top of the team: %s" % int(stats.get("top", 0)),
                "done": int(stats.get("top", 0)) >= int(spec["need"])}
    if kind == "carry":
        return {"have": int(stats.get("carry", 0)), "need": int(spec["need"]),
                "pct": _pct(stats.get("carry", 0), spec["need"]),
                "note": "first in the arena on a night we went down: %s"
                        % int(stats.get("carry", 0)),
                "done": int(stats.get("carry", 0)) >= int(spec["need"])}
    if kind == "peak":
        have, note = stats["best"], "your best battle so far"
    elif kind == "total":
        have, note = stats["points"], "everything you have scored here"
    elif kind == "count":
        have, note = stats["count"], "%s with points so far" % spec["plural"]
    elif kind == "streak":
        have, note = stats["longest"], "your longest run so far"
    elif kind == "row":
        have = quest_run(stats, spec["k"])
        note = "longest run at %s points or more: %s" % (spec["k"], have)
    else:
        have = quest_ladder(stats, spec["steps"])
        note = "longest climb so far: %s of %s" % (have, spec["need"])
    need = int(spec["need"])
    pct = 100 if need <= 0 else int(min(100, 100.0 * have / need))
    return {"have": int(have), "need": need, "pct": pct, "note": note, "done": have >= need}


# --------------------------------------------------------------------------------- the XP pass
# Increments grow, so the first levels are a couple of quests and the last ones are months. The
# good prizes sit at the expensive end, which is the point of the curve.
PASS_LEVELS = 100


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


_PASS_SHAPE = [_pass_shape(i) for i in range(1, PASS_LEVELS + 1)]
_PASS_SHAPE_SUM = sum(_PASS_SHAPE)


def _pass_step(total) -> int:
    return 10 if total < 200_000 else (100 if total < 2_000_000
                                       else (1_000 if total < 20_000_000 else 10_000))


def _pass_ladder() -> dict:
    """The BITS each level pays at each tier, rounded, with the rounding pushed into the top
    level so a whole pass adds up to exactly the tier's figure."""
    out = {}
    for tier in range(1, 8):
        total = PASS_TIER_TOTAL[tier - 1]
        step = _pass_step(total)
        rows = [_round_to(total * share / _PASS_SHAPE_SUM, step) for share in _PASS_SHAPE]
        rows[-1] += total - sum(rows)
        out[tier] = rows
    return out


PASS_BITS = _pass_ladder()


def pass_bits(level, tier=1) -> int:
    level = max(1, min(PASS_LEVELS, int(level)))
    return PASS_BITS[max(1, min(7, int(tier)))][level - 1]


def pass_total(tier=1) -> int:
    return sum(PASS_BITS[max(1, min(7, int(tier)))])


# Every fourth level hands over a whole Booster, or a fistful of fragments of the biggest one.
# Every twenty-fifth is a pack: two or three whole Boosters and a pile of x20 fragments. The
# hundredth is the whole shelf.
FINAL_BUNDLE = {"bits_x2": 1, "bits_x3": 1, "bits_x5": 1, "bits_x10": 1,
                "legacy_x2": 1, "legacy_x3": 1, "legacy_x5": 1, "legacy_x10": 1}
PASS_PACKS = {25: {"bits_x2": 1, "bits_x3": 1, "frag_x20": 2},
              50: {"bits_x5": 1, "bits_x3": 1, "legacy_x3": 1, "frag_x20": 3},
              75: {"bits_x10": 1, "bits_x5": 1, "legacy_x5": 1, "frag_x20": 4},
              PASS_LEVELS: dict(FINAL_BUNDLE, frag_x20=5)}

# The rotation the every-fourth levels walk through: a whole Booster each time, with a stack of
# x20 fragments thrown in often enough to be a small surprise.
PASS_SMALL = ["bits_x2", "frag_x20", "bits_x2", "bits_x3", "legacy_x2", "frag_x20",
              "bits_x3", "bits_x5", "legacy_x3", "frag_x20", "bits_x5", "bits_x10",
              "legacy_x5", "frag_x20", "bits_x10", "legacy_x10"]


def _pass_small(level) -> dict:
    key = PASS_SMALL[(level // 4 - 1) % len(PASS_SMALL)]
    qty = 1 if level <= 40 else (2 if level <= 80 else 3)
    if key == "frag_x20":
        qty = min(2, qty)                      # x20 fragments are worth more than a spare x2
    return {key: qty}


def _pass_rows() -> list:
    out, at = [], 0
    for level in range(1, PASS_LEVELS + 1):
        at += pass_need(level)
        items, note = {}, ""
        if level in PASS_PACKS:
            items = dict(PASS_PACKS[level])
            note = "the last bundle" if level == PASS_LEVELS else "a pack"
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


# --------------------------------------------------------------------------------- reading
def quest_tier_of(db, user) -> int:
    """The tier from the bank's hierarchical title, not from anything the site stores."""
    row = bank_row(db, user.lichess_id) or {}
    return quest_tier(title_index(row.get("title", "")))


def quest_rows(db, user_id, room) -> list:
    rows = db.execute(select(QuestScore.at, QuestScore.points)
                      .where(QuestScore.user_id == user_id, QuestScore.room == room)
                      .order_by(QuestScore.at)).all()
    out = []
    for when, points in rows:
        if when is None:
            continue
        out.append((_aware(when), int(points or 0)))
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


def quest_board(db, user) -> dict:
    """Everything the quests page draws, for one player."""
    tier = quest_tier_of(db, user)
    claimed = claims_of(db, user.id)
    rooms = []
    for room in QUEST_ROOMS:
        stats = room_stats(db, user.id, room["key"])
        quests = []
        for t in range(1, tier + 1):
            for spec in quest_specs(room["key"], t):
                prog = quest_progress(stats, spec)
                quests.append({"key": spec["key"], "name": spec["name"], "line": spec["line"],
                               "tier": t, "tier_name": QUEST_TIER_NAME[t],
                               "kind": spec["kind"], "bits": spec["bits"], "xp": spec["xp"],
                               "effort": spec.get("effort") or 0,
                               "items": _item_list(spec.get("items") or {}),
                               "progress": prog, "claimed": spec["key"] in claimed})
        rooms.append({"key": room["key"], "name": room["name"], "unit": room["unit"],
                      "unit_plural": "days" if room["unit"] == "day" else "battles",
                      "blurb": room["blurb"], "pace": room["pace"],
                      "stats": {"points": stats["points"], "count": stats["count"],
                                "best": stats["best"], "longest": stats["longest"],
                                "battles": stats["battles"]},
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
    spec = quest_spec(key)
    if not spec:
        raise Refused("There is no quest with that name.")
    if spec["tier"] > quest_tier_of(db, user):
        raise Refused("That quest is above your tier.")
    mine = db.execute(select(QuestClaim).where(QuestClaim.user_id == user.id,
                                               QuestClaim.key == spec["key"])).scalars().first()
    if mine:
        raise Refused("Already claimed.")
    stats = room_stats(db, user.id, spec["room"])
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


def import_battle(db, tid, room=None, by=0, get=None, pause=0.0) -> dict:
    """Store one battle and every score in it. Safe to run twice: the second run refreshes."""
    data = fetch_battle(tid, get=get, pause=pause)
    room_key = room or data["room"]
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
    for who in data["roster"]:
        uid = users.get(name_key(who["id"]))
        if not uid:
            continue
        matched += 1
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
    db.commit()
    return {"id": data["id"], "name": data["name"], "room": room_key, "day": data["day"],
            "players": data["players"], "total": data["total"], "matched": matched,
            "new": added, "rank": data["rank"], "teams": data["teams"],
            "division": data["division"], "moved": data["moved"]}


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
  <div class=lab style="margin-top:18px">XP, top eight</div>
  <table><thead><tr><th>Player</th><th>XP</th><th>Level</th><th>Claims</th></tr></thead>
  <tbody>%s</tbody></table>
  <div class=lab style="margin-top:18px">Battles on record</div>
  <table><thead><tr><th>When</th><th>Room</th><th>Battle</th><th>Ours</th><th>Points</th></tr>
  </thead><tbody>%s</tbody></table>
  <div class=lab style="margin-top:18px">Last claims</div>
  <table><thead><tr><th>When</th><th>Player</th><th>Quest</th><th>BITS</th><th>XP</th></tr>
  </thead><tbody>%s</tbody></table>
</div>
""" % (said, room_opts, xp_html, battle_rows, claim_rows)


# ------------------------------------------------------------------- the artwork
# Nine pictures, cut down and encoded once. Served from /art/<name>.webp with a
# year of cache, so the pages carry no base64 of their own.
ART = {
    'portal-wheel': 'UklGRjSWAABXRUJQVlA4ICiWAADw+gGdASq4AacBPpE4lkeloyIjsHcNYLASCWYtgGmBl35UtD6uec6K3kHv64I9X//R2k/GeUz7p30v/F6yv6z6iX9X8u316ebbzpvTp/kfUH/s3+164j0N/OW9Yr+8+eR6gH//9ufnD4gfM3+Z4T/kf2T+//wHo/Zh+3jUj+efqbJL+nvI/576hf5j/Y/OO/Q73rhf+L6B3vx+H8yr8rzr8QLhHqAX9R/3Pq4f7nlI+x/YO/pH+V68fpeOFIDJyRQxjf6mBMp/sbIaK/zgq1brBtO7EfOOA+sQgY9jDo5lQoYP0WMv6L/W6uIz66ltp2MtsG15ViIJEu7bW60h4dc70G+hG8iHQ368D1wq7o9BYMoo+VjD7h2AVAaO6AxTEkQYbKieoif7NXGngYzrW8Bf1m4GZb2KPVsnklHuwp2W04jnVXW9F2cMiLdVmPtP7+iOBZ53xuCsr0zlFZlDWaw+S0veQJpjuiWa+Na4F8os92kkTtilXcFpFHY1xAlx45r9yqsk2OdswYgSGtd/NclTMovBA8HfX+yGf5mWkR78BLhUnkQxrYz+ouptuOEuQSR60gp5WVNpyp+E3SbOUzw9Y9oxBDBBpb9gPFdMgKsrxuQuHstvIW2/cazzDuMxOCfQGHyj2mt3kh3MwlCQ4u5zsc3sUxkuwm1AxHmAHAXmvVgZVAZUCQsLyQZuMOITd9PnAcmVpgUMTOpGlxjUUYmQj0/8IE/42Gb+q7OhRAljOASDBIn6LZ78reBG5QS5zt1y/k/yo3rq/tegjS8l4IH0kGa7C1WpYhBADlfgjqt/X/bb/jh/kocDsuGOksenWdSGAfHStQjwAjQG+iT1M9w7RKGfIKqrgvyJi8N46kP1ISZ5QnlTenIYxSs9Jn1AWt6olR3o+BUS9bu1lr2V3QaM2uD2R5hWHZSLshYokpSeuJRJlruB4Rx6Z7vpzcpXPLjwcCKVlDaZ5aPWYPW91hwNgUKOa8fE7/3IeTYA8kxIIeZ5ZJ3fDmB2PFV//nl9CgmKzsExZJLqpjyPJ2JPswF80/RSEJIpIqBysHOZNVb1j2wcU9TF21vscdepy3a82SjKFExBPIzWucM7uCqYIX3g23umQLOgUtGTZ+Ch7r5UPDwud1al7R2lW99ZCb91At9v7AIdnrWn5lgZm7xwRaw+V9gdhH2SFxkoSktPovtCfFtHjoHxvJAHl6s/o616hwK5nYafxmuJDmOw22ezZu+kJsLJm5XL8ld8H2f2cuZdHauJ7iQQAO173A/HPm/GwtdaYf/LDQvhO5SiOykg/wUe84is7PFb9sXkfQw6mZvXtjeP4YTV2q8ASVmGkQySlq5/ii48+6G2Op0mJwsNUIRuy80E1bY0ymq7vv3itvLZh3Qki/ZmLtzkFSHg632O5GZpCGFfPN9N5uWFaDM3rcHtceKtMsvd8meypIyk0aFGJJ9WvTJlHV9VC06QbtJsUrsYYsZ5oJ31iPYbL53+wcWpIFLxsdc3wqS1F9vS6Psu2xGGNjhy79GhkEJGWMRD6mHtnTtakXChXIzl8eEIfNFW4oGb4MuUz79HJX+1a957a7/PnnwD+V79mVm25T/2UmzYSJZQHM7tVDl6QcmRLWWXwdByhrpRx9nEW1Yfc31OiAZISTw9qJRJYu6JDUUaO75K7OX/6DThNqLr8uK7i+ulbB+UhYvAbP9HhF1t1wRsvRvKzVi2nc07qEn6bwtxo38GoE39iHSEhv693M+hrRKtKlFuhdCunZbr7lFCVygJ+bk62uaXI/t/WU471ijV758oeR7It5NUz8tRtZiaVQbp268tqDRm4YA2WXLjKhbUDd+x7hStCyKVjebfuA/ZdabyUDDGjGy2DclaWExNfnN3yB/BcSdgRImjH4vnZqVvBefU4RwWg4Hic43u83Q/RL17d0yVScwclQFWBQm+jaXCuii7bfU9CVGXVHkqdSRXmAcWkUD92xDwdw1AfbWvJk0bv/AtJNq9XCinQ0frdIzIxqCTTfjaWeBBlGl9wppON0YPCHRtQP2gpBUSjZhoUDSilHWGFSYurB9NZcvCPjAyn5+5cPLi/yc+4F3hU7nBrystoJt2h4UJtABFJJFYk8k5SMKgbZ/LHu2uo9lYS+2Ke88MJT43Wj2jfqozWb+BiWsEJ8tEEiuR7N8b6It9luFcAq3UyQtkx0imEsvbgGs/ygEGwOQ9drEUgtQ/9muNeW9W2LB9yqtIWBdkWJqhu7I+ED/jueOj2bQBuesJY9eGFH+clR5u84CIH8buX10Fpfdscx06QiPLqb/J+qHE3SaoiRv+zxyjTMfF4Ah0TeEwjMAW0L+COwF0Qq0LeNYMXkMAs7QQ5tIuc1E3S4sF8F72XcwI6EFCwyxySGYyTCgi5EvpvAAG9BtqI1G9cbj+tWwhHgyfUBwXqJbHcJQFv7qP15XsDX49TMNkI+5yYxU74MrtT/h+YTEn4749tf+jmbC//2Ke4IKjzi3X2qIOgUrWswh+3Ciu/1NPR3jcp8ieTXLFwM0kbip1tCLKyiWhst3/c4JBjp12VGz3HyyRWRsbuZvma7KnktuHwh9NxDqGGaww/2F0y24hG1tO9e9z5o+e49ufQCBDLSovjT3MECwJ8G8fFPQ9xNt1vsYSepYi50ULSgH/+txY/v/RTHJf6KtGfaY0hmCSB3Rlkz8oV/fTT6w42kXm8OCQUnQDdHhrCfFpbSXBTbX6EDZT3W46Dn9ylDPRK1N9efkmUwX9DbO36lM0BnZpx5tCPhQmM0HSEKhhd0/I7TEPiyfNcUAhPqvAoAoi9yKAMvRkUtp/L5pVct0nMga20n/cNRF67/TebfHQ6NXvG7i836FDsHsQl4GAO+IZARXY/Q2PuWVod2eUCqOQTXeGyWhpiYFOQkTrtB8FimJSOvvPIzzP+SOfRSrit4eb1fvhlnXEBOip/G0XnIQnvk//9yg6P//fa3PvCJZJabYlEytY8pMsI1GNoa4FF0pWWzlyhea5TRBN2pMII+EizD7jSgppJ7wxGp9ITEL8yMcRWXF2CNcKL2he0aQioz4pjtP9n/wPHrnLuZCkQEncw4CTGLbf6EM7J7fyS4DGXk5iWJ16F0YaJlJ46H8m+6nJz2/BzBqkPn59Ru9Ba2g75n5/HKEOXddMuS8JEQH4ahLViiGVnCfTnad8TG/OLXsmvzI9zauFTvvalE0V5/pyZYjERawMY+kZPvV8WPmqCeqYC16fw/bMcLBoM8nyTcQp6qGBXpZ9tEpixeRtXAfgRXpdLbOU3DTil2tWRNekM0c+Oph1rkP/kjEBy96ypbLz0yMhjJDG+KSpwDyNNopiy26dW2ib03AlQaEg5GusPCNrB3NNzScWZrJuVMY3pM53cgJZI4kMEVValuDLDqZlaehL2prgX5JvUy7j3VAc8otspCJPND4agd/oK9P5aG8SQqIDmqQgpdRrKD0Sv4rGvgq13XLgK9jhcE7/ED95Vf/sEIUp8MuA8wmANqSNQEszWuS69DQEkiy1+mTiUA1MS2ZcCIhzkqsNw7Trqn0MjDzr7PbRr/0MYA1plQhlA9o47BJKL1Pooj29ZWVEU/NuSeG1QW6zcSZ4MY/20BcwrCWo7GIjYR1n+/VUvUxNpGd8vZbsOXsW0PLIcUfJZgun0Ba/lKuUTeDPYnfJZcr45GruGRD2Yj3Bh6MgkrDscR8BydOwl8nfzI+iMfl20iy6IcW3ZeJWKXlnsfbWpHZ9pIb3XRwjugZ6oFUjDjCmUeeq7gHXhIPiTRamz2VJoBppqwXpK4z08DaayHw74h0E+FIOc/4lLPDY5o++U6g9CzdjNJoLfT+BmwFZXRTgpjwnD7+7/5uN6QHujnNr0TmAdaFTj/KhDnUWlPbFwIXqYpV2pd9ptAH7jGRx/Q56wPMhrCKw7b+AEuLkpbYy/7V285vA+EUNaJdsgIQ8Y5aBvtuxUl8WK995CvQgpsMhKBEJg7zjWiSRWGVBdqqUX3Ity7GrfP6mUmjfJT+3+9j2Nhg+DlnVBsQefxobRp3co7ZuDU09thoW/WUdG2sXzGH1/VE8mQ9EmGVQLW7IWwoNon6edScgG3CR8nBNk5y4kzULWuUJWT4iqpn7Eoft5F1TgfEaVksDvVQb5mkeTGp7WwlvdROkjgOwEC/naujP5KZcJodCmxESZPiMf3O4nOs1sxe2bXs6qsAYLwfOrX1Ys0WTK04rEvQapBq4pbDWlC37KW6otcObJ6VsKo8kEk+wpMTQqsc6of6x2b6lQO8Z4OjTPmTQlj6+FPF1qH8ne1h7u7jZNhNuPze61dibjBq6iEj4thFoE9uZgwf425QYQgpsabZpHkhnPVuSdOm6ViPvxDkOqGTyhAnqo8uoeAt8bUIPL6LkvHPTbjCewr5hgfq9CEoj6ObIuGGvc8LifqW1YPdmk6BblGoXzjk7x6m5hIXlqf3ubRlid+ukoGqXFlQY2z0048WJsizrVN5Fi5BBJKH3LIa1HDfH3yo1jLdn2CyX+tznj3hfvp/NYYZSfy40z3xb/RNP2LFqJydB/0oXk2o+tRe0uul/yw9s/S8DF1EOubdU4vGcSO14aLWpw+BvSOIO4QnUX4BvLy7cwkwfJKb4l9UpKk7dwitVltSLjXnybMZbn/QgEog+184ejrmq2o483mxU+gITHICNeARN/3yfxZNnw71j9sbKqKnfMKkM5NNmrWASzFi+ST94vvZkdxBHw4u4laRZrZ9cV3yYSEG0Kfj1jTQmaY/uqIZmactbW4Grw5HdqDQrk5j5n47hg7f5dGw5kn4K4MD6Jy/pfTM0PLJjHX3ZEj4GKwr2ynQ18QZxqg94dJo+ulHcgBWBRO5BPOsXVpV3w5vNHcdII3yIRqnQyJAQXednW248Rzv+bLsZRmrQjVM9kAhDXxF4GuDDEVYFQ7kkuC/boVOIbpetM0gWCzAXhRgSQ10Kmmpc/aqoHW202pNRc7eFd/0byzYY2KT/XkQ2yQVfoiC1q1zKaux1QZz+Kkb6CTEYf+OIkwQlnRRf4KwoC0QOi1Hsu6eap9OcNJMsdBE2ob1rRIIqn5h9x7YaDjjJc6Sl7NsVbMx8cRT0G7P7wHK+gn231zRa/A8WqmxHH+6aI7jxF9vkhrsXfQGMGfpfb9B+u6TKWaxM/7ITYnGbG+R3vSf56prSvFg4XjqzM68mu2kgkJtlQwJIngUne6LbtcN8aiMJlBVefEWKHM2gpaUHM+Ln961v0WxkuHtqoEWbj7Yw7ZlklcdYNacYVO+LrUN8nNszxKgppg9iSmUn6pQUWyJi/BTfnqfuWRW8KkHZeHu1/UGd3znkJiFUtm5/bXFJ7lYsm4FEzhW5guCr6s7XZiJFwgXVzqupx29YRO+G1EKP29CiIsGBwh2XyYHtfnIe6JaDYic5kfHGttlUAAD+/gmuAOu2Xp/YF1WU16Xk79PWG3/9DsdimvR5eIpAtK162PEDjuCNooilDxfMTYNlrrkRvrud0TpwOhLwEVCaBRZ2E++1OrGgfRS2DBp3nsFCTatvK9dw+/yjB7m5Cd8yWtrhAk48GwC+zU3EZqz1ek1Fxd9CXfXu5E50TrYHhR44hMzXmm+qrxd245YXlmuDmOcBEuOocCQjh5yk7fFTn3Siop0rzYD7PrfJiFZqeeU3pReDSeTIfoESCHWGw9yb4Ujb7kUeNYOsB/GQMKnzxIrGs1yyub8HVYCVer1gT71RhY7naJUoxjXP7Ah2/WwepjQBQcztQhMKI3e97dcXDShDYkF0gQF16TKSzbSMldmNdKWzLYy5lDawkDyYW6ZMG5Z6ub7Hgz4ia99TRA2wWLWsZ0SpVG1yVEZNxou0QZ1YKw5weKjiwiC8mkCRx2Jkf4jJik1yPHeIQJ851fjkRan4moHfqlXdAGa69cFIjuq7pryy6ss52fC1Y9+nAFNsfPbg/WlsEYxzLcmEf5jPedyP/b36v2TODX6AGP8aTIAIxPyPY8+wdBemRVwOWhIp+2y1Io4WgLyc7HJ+VHoGyZoFqON7devcuDEGPQOR1cLa/JeZf9Zlz3dtldmToME+4EzjSW+fQwCtnZjqQQwpRCk6/lspB9zsum+srWRgl3dgS7KU7pt7fPTehxetbprTTBe+8hv8wcxQ91PuFNvHWgyYVTKhYQeuqHgW+pKRHnNe/GsLdZnCjP/0cheMeoZI5mbDj/CVkezGrGxmEjG4zEqWwu8YInNpNXMGhxC9QmcjlWjsxJrvVDdg7kV5hc7dmAGLAwlJpf+AQza8bMsNcOSTHlp46AImmhFXslAWwnBKg0B2buU0FqLPkDnYSxDknbD6h3MQECrXDNY+vX802V20CTExhKJjcqzy3GE72SlzuKsZUbY379cKo0T2ddQwjw8w3RAaNHBSx+6b4GbM1jbe389Gf91fTlIlp2SSHFk81RUc++3mdWD3yShvJrwhwTYMf17xEIRt7IpHk82Xxb+I779q8oVVs0GDeFhZ0hESbKoi8ZDr/i5TexlVkCxobArCc1ysz1zzuTQQmMryS89vQtXHGH+657DV5gADBVWLM+5kLv3zJWzcOkisXB9pZdotdWEFuVFKlVUqrGurC/R26JSMYgLnetXsl85f7aNTIEWAUqKN5F5jvhB+Noywpjiro989M4JHCkRXjyYuX98esR2757lZW55X/8E/xEWggLLhSHj7yGB0ZvmMz2nQAQIYWb6psz9orvFLtg+EnAgy/Evvjj77QmEERA08U+Z3PVcvVluJGxEF9OwCX5Tj7lWQsfQUtSRxAGGZZbOC3TcvFWAUwNgEsjZJ31ld2Tb2OtM8ifvsLnLZ43k5yDyOFmgwCI5t9eXyglxqRqJ0zr7cqiIoDRHyMzG/I0UmmMQRITtVxO6nfCsgL2Plcw++bVGrvkU+HaKglh+inVJ3RYbozjKHHcbK0VOhn1r99sEnIhYYRYOEagH+epnA3PfSNl0wvDohkUD965nQbSGFjUpVE9hGHwwilva0EYpwYpIjOtXmtu3oiUMh3G+Q5uI2OpqDCPw2HyTv4QVhWieyMGU6vQCOnwiIyBFD+2PACUFusO1weOQjeyjTHJ28zreb4r+Bi7h1jaVpjHN2Bo1/2BNsXl8wDZElqeewefzIMFsc5v8wTqnyqMOQNfcQsFC70nPM1feXZUUJiDBYLoYf7WLJnyjvpBHZexYJsHZvK28JGbjpzAHq/XVgvXTZ6jLo0cyr9soJb9I/CLWoXP2qa60YokpJl8sg4mLY8A7IFiW5+7ZrY2weOMRiEJa3hb3N9/7w1TQyFebF7ssVoa7r9+zMd31cei66MpIQScqbCW71iR/2yMTWlZrk3vCUP53S8T1pl5SYevQSHyE/dKNsOwzNrtLRWn0j7mCMFsrTBWZnLiK8ZFQdmZI+S+u+DI0QDUQGonrkrOkjYoJ0M5la9JSgzKIW4UudC/eF4nt98FQ24jGHRmOD1dFgVrL5Lnhb9jzG1m+27Lq+xv6zILrtxobMZdhnoID7gKwgcmmu3+WrxiImr1BZ20uAgnQRjQP/7cIBZ53gu/XiJPCYpT5Y4QaKlS67jkEFcGZ0iPRsWJC0SbEMbtXjuOGRShUwvbkTGwLEoLD3vvRxai21hLQkKzJyDQXZvKPozjaFOUDuVXfDvfVHnMPv8BFCSeSt+TEgDeLRFesT59CpFlYO1jlHHLw/g3K8mOE34vNF6+DD9Miil21LQECFRH3PVXottekZoIyve7CqF7M/cj05TJPQFDIi8Um7hQ8I4hBJAmuSptgA1qr4JPFCSpmMc2+EaVz4doS5bxvckPTaq1Y+8ZgqHclcU1h1OGS46lcNGHPy4is5VDg/vx7JarW+tZX2UYHLhTMWynjBsW5IM21OAOrvJjhnQBc2/XdFDOidySUMGG6wKFPOIe/g9A6XsOF8joPZ9hVpZaU8USANG316YLRxpB2dG0WfP59AjUNnj7vNQnf8mFRRIJDif71M5rl73KE8C9v6p+PTfAWxrYtZy7sZ7olmvC77EyHLBMCSRXqiYhwMBBr42f9bKd75SHhnBxHId00aUL6FmKMbZXUO6IJgcLu9+gArKsxLVt6lMggByIUHSBlsn8cu+YH9bVKJ2MCo6T7k9ua/QfUqK1pJMseeGG1YYupZkmwt5X3tZSvnNYkZpV9Gr1sB7pLVjp+VLnBwLl0sod+b7h68XedKhAGviUuKHYl1J7J9FymgCR2aCOfV5Z7qRIghxpVCZSDY/EUmbztxSu/3aWwP6ir5AkbHdA7FYrDdnjvln9/COwBVW3hZ8cyPJMR+2+zQLxQ93YLKC8AUjoGk3Fn3NU4gzxmWUThY8VmIz8tA4zqGr6otlbpnsJNFLrBrNfIRytIJXsIIDiUAMc4Kc4pV7u2jSEZW5LmMh95IBZjAj8G/USUkJ85Sr9wZdjuh0DkRA1grSeTfq4F+Hj+9Ko/CbB32SKx6Ss0OJLGuEVQzZRLOQeg/RAsvve4mL8v5oO5QZBnBrmmCKvnr7/He9RvwUXVx4PVlqRWnXb0rZEwwRcTCPr6pQ0A7YPjf4UWLFvncK/8y5Fn+0Xi9gorwZuzu7TxbT0WRUOjVZ7iuGwewJBeJIa6sGn6sGgyXZDLHjvIVdHzbtEzc8c35S2WhXQm/rJxMImU9nN1cEUH4a/olx2CAb+9BCrtYojn+ws341u7K3HT5napYslS07lss/Q/Yt1oZkMMscbwkuHSzvC5WG2QB6Xq5UHxv2lgLrpk29kaRw1LQgcN/7YmQf6B4yFVFUBaU3/4CCeoKgj8vGHHYEZofrBFTHXDNbhhV0+/OhFmvcw64BQXr/xCiNosRy+sZBP6ptS9NiDOa4DztqMNvTeTaRL+CCpeRD1oajnRt218NHR/YD1kndvuCObjvWAq4WfUcJnjjemV9qHMkHt5AKKjmDFlMszHqluraUUDsfyIG/NTOJUOfKKiR4YqTDVp6bxk2Kp7eDZ6Up9Jak6idmUqgnnwDXqc3zE0BcUjxsC4ysu1bEdEm7IOkllFYqU2uWTMQxzUs81gqQX9kPmLH0IneuugaE5NF892yli398gUjhDSvpHKuWoFKDqj8LHAX5X3A8zt22yOPlOn8nt3cnIqaK3L7XZbPoLWoj6WV8ce934O131sJYBD5y+Hz0eygeHqoKAPeJewfXNBq1jEJHT19ZM76SlD6rjnntDuPgGhKcSYWmE3gwikBoFb+iyxoNUT8nu/HiSbPZAj1elbncMx1PVqJA2uxgKwd184+V9dxslpTzi/zhHTFHt7sMuwFHLy7APwF/AFpKv7/uLXfj5GtxI9m0ZKnX7jrNWoNsEuTCdoVBaPk3MaP3nwJQHjgudguBhcJijXweugk6T0rdNOy5HHjUdFyQWE/150+y+C3rQ/JWsCojkndclMORAezEK2J22I6F+SFYlgRNQQ1uNAeMPGVIxjqs5FVWQ53xZ29TcXwKHjQ/GIcpUO7TXM85O9umMwQHWoISNu6yFn5P2+GSM0+k36oKjA2WKERglzy2KfIeDTXEM51NN+ejJDyx54O/7iAbJeMKXNMOKbiP5hy0aG8HL2CdcDJoPZX8S7lKVBumvilXSqnPyB+VJJqpZTdcb1OzSCqsOtEqF7QBUgz/E5VnqQcd0aG3lJPvd4zikJs4yKoftSUO5SSsfT7fL8nxIbuJyOCzI4MEoCa01Kt3eEoG6HvtsgLb+8sPT75IFLjWytWeoLZc2bH7+7qpAmUxRtoEJJsm+peKlnueGUh4qR3umAMPECbJmho+H9Ox8p10WRkpXPs5k24Mr6/H5iOxhIvEKFhEtkAi+/W3Xstw3jjCyphh0ZzeO4Qw3jlP/0mlS/6JDlArhyrhDvKHPIJxQ1oCSQLzki1bhXxRM3iqvnxB4RA9sfqwJFyZ2lANR3bbzbPCTSDPwvqGz4KEm92gwGhnCcTUyiaoU4RcKDLWZe3Du7UgebTaWnK5Dy7zt+xpAriNn4kRw7NgLRgLwpGDOt173sjVuj0U2Uw15ysTineZ7R/bMY8BegkE8g8iGBzSJgXObEsq9LujFfmC7SJJLS2Z2Dig/io3e1MBBOPnl/Oi684a7UUIk/8AYjGTuI1KYPlOcl5rfxZshNIt0lsMLGByITn6qgX4L8wLRVse/Qvo8EGTzv/+vRZSDpzfHBDDHv/PMrjh56qL5S/2MWFFZ85lotiNg4x2Zp0yPSPc3uoSkT37KZwE9I82D0oSxVJClgV7BMG3L7ucl1HMZgoLpYUwnqdCbhT3EpIDAiLMJhOVzi9GSZtW11aG8cRx5uCB5No3SHbLwk3IO5fzrjv6P1qAffYab5dPzc3zKQsL/bse4yoCWTUNkEo0XGzDvun150iJHOpJicB89m8vcK7FdjU7QwNpAHpyw0UfeBgH8/li6D+wTrQA07qSxWeLe+DMvi7K1cJUFsXGudbyey6FNfAmLr6RGcE6JReJWYEMczMDOOd4xQJiqWS/pC1ABDSYxvGcd8pv3ZwWL3qLLomMrv81kBY2v1Y81vhHhEdx50bdwNGnqaOgekIS8HO3XBVFOHFqVM5wIW7ACmYJlMg96m0jWgMwkXhj5q+wsm/L5iHNocQbU7Rj9SfrnaceJ22n4jJZefdZbRuo6UKYNjM9ev/g5Y1+2d1n/bFQ626ArhudWesW2idY666J0/uQtSnrEkymxHL75aTlNHnojk37Qb0M0Bf//HW4Jw2UVogdaZiw7gJxqbaHkKZAcWPjN16EKKbsNAce3jiXrpJkPyBEntFiMP4BNKfO3fMbkRKxqE0TbUn+DjvGZJ3oKhASSzL59p4Q/TIUCE9+lksAkUPJU6CztjPrvpWWbW0nEan8R0hDNuevbO8VvkzT9mdqpOLdf93aIFO8bXzrGaV7bNfB1/wq9HM79tMkM7asmKy57KIe81Qh7dWPc/YhiTdnhjYaygz9s1MZDkwtvGQn2TIC97PUbLzCcz19KHJVhAWiEdxLbPsz9C/37bJ0tOrIdP+gzntfzUYI/a1002Mqy4u2o27o2cl54t7jNcMMiI0taUpFIC0BMYPfvZJRRgObLFdTwDIb2BcP/8aHB702gflaRLxxKz7uvY8xqETa928lwylqb6i4Y0c6z6hVyDpJ9D7CRX1zgkAMlYBvLZTHbzEMoJprKgoKGP5SAHxac9eO5tCLfa9/FavhDGu+1eb2iQSGkzKJCF9YN76XEAGQmA4iMnpmf6LtWSNUrR9iJp1JeM9F07uutakVmo+ateFrJHv4lSx4nnQ4J0qXP8WN6xpI2fEAkA673gBtTUKUcVAZbugNpuaSz3lKXZ7KVkIzu3zq9vwhEI7VeBi3qsFYU1BgWDBmlXtvNmKSrrBZx4JLw485leuJJUqMc3jTPi3NfgquM/RpyPxdm1rPXkXA5M6ZcI+4Q/sPJKT5zHC+tRdDx9A9TtgmzPoBdA8XObcBeRDY1qBsDkJn7cbvvGhPLsMzfy1EIq34HYPu0LvRXq2oWkUovaz/lAVFNPELb+mdI6K/YQNA36oIhziR0EBh08ckgpC8LPbJXTYCDkZm2KovReDUeWEtygNS3IBXK+A05DNK5z2voFqRn442PysIYbcPZ+GaBMxyWC8EQ15rJHHpfCskooTbQQRpXtS+kAT+3dkMjV71BC7HTGFcGLCH2r9MacWvDx8gsbMvdoHZ1snQFECj2lz9gkAqF++JTcJjzWtuZ7ncnVZ80mR1DYXd/oWHP+j7/DepqwhxPvQJ2JaVx1U23rHCLePmhGNtgd+ESv4wzGZvCepD+vZB9H+DnpAxMTOksTSrRR4Y/p8aG7EYrbJ2fZlhLcOXKsn0UBmDq1WwY1YSXSq6FS8aIDf97vrKCSusDSDdQHOnmqapx2CFW+uQNcgXFk6YquGpAY4l3Vs1dq748uYkqcybU8vzOmzsT844VJeksZLEeOnp9+k1A/BTgOkXFlL79Z6EHSt+8rh1l0uLXr7PRDCBZSAQSHaurFzdN4TCXzF0k3icYVWMOMOEaOPdQYELtdgGuqGcR1JlWDMEUyeOJ971aoaGRX1Dglufjf7fNr0SPuXi7O8rfIecH0FYSU/MTCKuMPdr/09eUTDvRVgef/ENPYTeREHwKzjr//Ofu+PRY/FdlisF2lMxCfjjl3r3yEZ0tkMCShATWlTxVVZOuj1LPkpDlafgTzbv0YmGfh/a61yTVIsh94HD3IS2y8gOI2nB6OkRZzHpXQaiUfZ0HTsaZuEch7yQTxI6LVxqQau7t8BzPCiFllolwnij4oOSx3P1MWCI6un+3NGnymATI5ftDzmd4eGNViLtDH8BN9zPaXaJz6Z8AdF6eU4cwKT09LuwKMlJAYL1Xpdm/pyg/Vo0a/7RCD9aIrGGioG5FTHSO/5GROQXso6hamqH22SVuK8y8fjEZuTDBNqew7gYfJN+ycUcZzxrh1PUFayyssTJhk8kTzxCuc93Qj89vLS4MLbfEn+vK7X3enmcEEEgVeHpSX2YsQAf8VQQHEsqmOFCsikEYobdvwOE5wc62jQ6g/mo9TxfZYfysd139zJO+0WCqUhSBcYz8XNhVQzeNqcroNlgPH41jGiHOd/V2Pz+hTcXGGX7f6z2oFZ75QN4mQE7gNAq4rAn3JENfYwqx1LxeQD87GmMMuLLTczEs/5BVVz+Fecb8U/KF7zPyviNOzTSQyX6yxyPRDFPRCpIKLtr8zUNeTImGSQ7ay5nWmD0hYOkL1PveALdZpqOSTcFpm9ezjBhUMm84xLBMOzCsKzqlMlwj/Xvi3iwr5od3yIa8gywxz23nCqZKMRaWn+Y0Faw7cSQpMz06lCgLl9nk99GXBvE/iMA49Ed4Xb5YzmbXtW2JIp521e8nT8g3B6iDuAepoU+rOTICsOmukFZtPCwhlpKzdinB6Xf8m1c2Ii10rbUF1kxVEtlOPf2xNsSD7J0bRPBe63V1+a/Ktt5xU12NCdfrs7ajOu3jsYecPMpEWOsyLsEsf3GbZjkqgDCLSEfSgQABCokUugvg2zXOQoOrZDH7EFb+jggT5HTK5Gtq/yHFP7s5q9nsNGWJtovkkWrcgCz7RMfrbJ8HrRzRHGF+oryRr0n0FCz7OCCqtZeOb//iAcjijhEwmSwphPaj+/Ysp67Xm2ow4+NXk9HTH8NGaP8hxw/oIYKAIsc7uRdgYyNa0UfZx5GJzQBdkQJ0ThvThpwALG3Fbw1mHFe3iUcDuaW2dfBgQQSGR+zv9DkimwKBrEbFoZ3M02oplgd7Z+qcim61L0QquHBb5JUu2ajb9URD8qjZ8I9DS7jvcfSqLgDGKAK+je+SI4qHmP0GlCgWSu/uQGQ5xPTqSZerdGxbrJPEVMv2mFAn/tAbpVVL8Ouz4zFJfLVtUk8BGVIfnvV8aZTSNAlWzIRVnBo2JgFwH0R+zd4P3NWLzTIO4i1ajiI4mxT45kcch91Es6uO4OsayBe8qW97lrqeNbEhrt9A9yt6gECBXJ72lKZHvhpCpkHOXM3NsnyU48VlpvMqGm43Yfk69hetGDp++OnsWsxSlATI8jToq16vs4GMgz6hZweRJD10SIJRdERyU+/oJ2phKWE+reTvwNtDedkENXw+/TLos90RfWvEFchbQiZBIkjBBhh6NQaAUdcgtdif56+SIZ23v6l2YYGBtb078LaJNgFQvfP/ggbtSGDlUWxSBQZ2LkG7CwZx30yJaN8VdnGLYDUER/KdTJwogzZx/+VfbSj2XNs6B8Pj6zaJ33QPLrZIYlzxI3GG6j+cjnzQPMHXmqED8jwnd24yeZZ3l/5CrgarunnY6qqbyRnybE43rglxCKyW9Jgs5sp5BWpEAlTSCwZk/Y1KlHiozYOym2rNZ5ww35dJT7QZtGkpAu9Dc+fLXd3l3j8PDPmOifVYhv4LhIUXb0e6t0CAP4ocRzxxmLgBOpz0xoXT8geoWng/M1e+LbYUfnuLlQi2f6Xk0mP7GtB64ZHiaL9DfElyO46AnsvfvvJll8PcuXugOiJCKMJ3KxVan7inIMgumT6kiRaj4NOtFglEaHvqoGBpVi/mCJ7U/PzieGtFdUgAAeF7nBFXvL3IVhcDTgO1hJrMzjEihGEarpu9YroN8ORZJ1XTAm6uLR1T0IDADXHzNpw4Lnvx5UP3KusCjbAbLgOSBr5ZDwDTGPzP+NKvpqcvt3DcsxFER+yjky0Em+UWsz5uirdlIzSYqbwclLMgtg3HgnXws4veU40huVOkb+v2jVt2koWtZlJd3X+xu+B41+M8h8dAS4RfeXug219cxzBEcmbuAF2SzaVWQbJ616/X5WOdrfYPPQhd4On8JXi1/DldtB37dcMRy0NKUSeNvrumxlRAGFaNEAHp5EMrlsF4ciP6eEFhDp1ph8KUIqjA+vVBNOx5uu9viwZf8SQcYHQpNW1E7F5gw20VpFFGF8DnubIkzfXGIUtLCYrqcH1wZCpDSI/cjC187W2piYPLAUOBuDXKJfApBGkYtjOMZBRWiBHvSb8t025g49TKrSQRnuepH6Mk7bzATAI8CSPYGKEND0fhLD9d+cWITxI1K23/pnSdDuzMl0s2XhzSfr1F8YrGivjphBuMjCgrdKM7jTULYFOvrLL6yPTr6m7XEc/dSMAhtLp6VMW+v3X+NBWMPAUjmNKp+r6Vitfliuq7sNNW5ABKMBYqOAyzCpEBpolzYL0oYx1CJcznIZDX/JF7NHVVPCXa/t/FHNTjRjgkMixcq2XYA0fhvDIVl3cY8kemo6X37zpliQspedmWwSWjN0kuM0eLL8vUa4UfqAO5IT5uOpB1Nps4Rd+PLcnn7p8K4i6hodQMb8cMMzdQYHztknzvr/UqIAzHh6vHD3rRW2lOHUbh7UbBeFZW4mb/6zDNwTpC02I8RoRFyGuqiPvxFfJizWC3p7XRFBxiP3gHDHgEDm3IyFqnVWoehV346h0J2iwWZDJSvhaq2w3LB102TNjgWbSRHzEV3h0TpV3r54mtOVFZZ09OI3zh6QDbu+IWRwOQqkJh7c9ACW7TapSGcNMHa/2LWJ6uqTaZt01ELEeuRn8qE1o8855E9RAYrJjDdH5rGsqyA/JLp/ZW1DcZ8Banh66reLWBuuZMWtneLK3qrc1BM9y0x10yHrkwYGQaUSmS6GL4scwH9P85EB93gXveBN5iTtVEwiW09lO4K2U5ZoUkeyvxDQ6TrENPLUgncsWwiHd38PSFj8kJp+/EU8zBxbsTlktd3xRVCy1DG8vj/Jb5hfVUKZrDxTpq5UVjOfPOZdh9teKksx78TtVphQSOPCPzZLg4Z3ANkaP7s61twkr+tX8GX5IMQBybw+NZUIy+Jd8Kx3Dt5xgCZ5KTJpG4mqXENpofg11TMd5ncQAIfute/4T5MVdlaxNe5EA6seuKQKKQ0G7O/pUNfSmhky5WzP8QKlrtFMBLsKa7R3+GsQdxtcbrwVN3xQzIL7uNDGDuXuA3GsDX96Ccf1ni2AKJeyO6O7V97rX0UnRslrmskDrvpipmezaxz2b02B3vepJMk066Jf2Bw5AqPU+zpV3oBY6/rZ3xeMwU651SF40NPAmdNZlHRVmTI34a5rPBnPNqSyg+pMXTST1vZQz2RnqaFSRzMGx9Lhsriy7J9SuyvwS59vKVMN/QDY7gvxUk3uFaU1BtfUyBaVa2nGWi0yL15mUuYFltE2kdBw9ZdXGJZL3SlCZj4h1Z5c2+cfAKDIpQDlWAa0kuggKapd+vmgA+KQOt8Xs01gIcTmjuwds9gmQNpcF6fCfiV8JWrNUYKlebg4ihQDTn8r6OseH4+tRI8///7fkjVHLsLaqZWwYdUrAKWd2JLHfOuIpnLoH5gOjOHOph5juFJGB/vqh5LToja72oW+Fi/FcDMxJk/V9J3QCHqUzNUPmZhHPBvmMFUksJkmGT+H2lglal2ONb9uYHJwDzM08zhOdMl9dS7qvTGgwLZZulbdd50RFCMQfHOmnciVuasuJxHbF2uDtqzDad7Qf3Ed1otmX6l292gR3XJk7PVsDYz0oGmv2b1z+nFONi+Q2d1EaQLytwofrH83IG8rxbK6GuQW9ZmbXPvcTtcgAMeQKkL8qpbCaKmQ80MBtPYDFjEc1LK6CsmzjvOXNT0LB1WWVaLcOLa2TF15h7lk2vdua+XmF2rPocEMlOmWk+r6joK3W6dtt1ZmNcEVkko5rNIYrxTatPfZ2idGU9mUI+RLWrwqz4xDYfcNr7y8aSIeus/SVq9dCuYdM2Fhppbf2WXOYQ85Rh6uUR5O2WCcVnLLjliyes8R1XyjyY9vlJdLagiXFeXRSTV5FasIRbSH4VHgmIBJLhW9qkPYKUjX7is3IBzv7HNT4iNHm2gFpcaVqsYMuOymsPah/XyVX+VMmioBLqqye/rcAZiJRUXtU4c0nWjGsOKrQooASuZIkDPAxuxcIek72WNJtQZGatBkv8s4woHpUJchH5e+zGROLjkxAnJF8IjSOvGHH9dv470n1XqxxtvbbvuTOX+s4dnCn8nZYhyCZ5ACwo1fqZPdUJCiA3RmSx8gSPfB6Q/8i4O8qxaE44bw6efTL3CPmRtbaPPn6QucRreI9yz9qUeaURZKlNlXquUMwPpFdRgzJ0FbNkH6B3qE/d5YOxhftfaGyE4izt0NwkdfFyKM7AHs4WfMSqKzuVlBlg9tg7A5T3JaeISYsbgcbkNNlZqQUz0P4G/Lzs6UKjBxjcBg1VujPBP8JlGUoh9EIdg1oAs/dyxV0vm5TkxOoGWbtojLKiMbTpHXj3OJ7IHo+meq2xCNq3B09WZ61It7VWNi0GBySdMUvK2ix7RNPUBzBzX8ioxo5hQGvYXwn6+U585iw7RQF/AGCdE63/hA4pXscDAwCwk5P91tTQNIWlITjU6FA4XmtDWkrC/aBryGA48rvd/cFqqELcWruJRhkZ9zVJ0QE3wsaAyyrqnqef6KexxUlFuxw4S5yx5Xvq/7tdpSstrJJlp2tp/NaO0OAc/uW63RGqyYduM9AmnmpbLU21+qMOB6Gw7gD5PbeYXmfWh1fQegVfp9iN9EMa7Pywiuk2PmvnJ5QCrYJa86B1EiIMPfCTxvHDePKlna68zUQZrtOM4JwMgRcm5BdPdeHNDKvLIRFHjrXctZq91VbPACqFYz32e++aA8/zjGiJKx/yuPNQgvFexmakZQKdibxfClGpw4L3kw8ZPNmvdLsf0OZH72gqPq2Q9+Us5uYoCvRVipSjS7sdu3vtT85Dded2KHfzO2zykhP3zXv/pGsFuSmy7QUjRVBvne1cBHxmF7QLc9c7UF3efSFY3BL694Kl3Ntb+cX4j4s4ZnN5tYe5p/iLIQWYECL9y64f+O5chxmWEdoq02qy3+XoKyTDVF85EK4fE3q2mNpNeI4tc1pgRDHZsF18jZ5Rg2s54lDirCjoz8i/AEMndiZtWubCfR6mwRTMV99WfUaWuZ5EE+uhdAIZb1iBTtw7Rkp4KOr+dYvZz29GEAKt1hlgUKrhcK7Tbu6vWt16Z0EoBAnH8cSqtdHNNTSXFuxYlQiuHKPj0HsGJTgoP81zE7B8vAGRB1iVRL2LWHadmea/uhQfDhilmE+2EqoAzX9az/jPL6q23hZLOW8ngb7rh94BR/zFKp4b4AXrPVuydhZkmq4SkbTnZhDQORYb0wGQzNF1kFIB8o2VRolVRwa/4+PuaZTdNNEa9HzxN34Y7ej+u2gngrzmT5lK5v5WyeQSWrgaoOKZOe1u/NfPUG4+lCKMS/FvuEz8Xd8atbynW8LRPHF0c8sbzfroL5P+Agn8kzu/49ZC54AVozTb0nKH9Ynsegf2GSgmLXxoOv6QZNK4Yik3JPcTfMHAwknCb909QfUmdbfYRD9jG7jOs4KQwYb/DSRQcYze/qycxcxgszqFHUySrToljXQuEolPC1W0SrZo9rzbzVeSORdrYlZ6NUnvl1OSnGgpEJWhkshpNWPPpqfiNgYj5NqFS8dy2Qc0sqGdk5X/zF5WhwsIkmQqUqHGL9o10Y2deq5YbyfnPDa1v5HeVnfOqKOBb8YzTDdHAmr68dJroaI6b3PdLD750tGG7q0NpZ99/U7hWFaKthJVF5AmBns8zBlCpxPdJUTCNqdSIU2N3/R98gJXfTugMeHj3MFinp6JQtkMQZ+8Kt/iEq/R/28EJxz3SIKHq8YNI6DjQq1rFdMslDj2voxD8DKIaW7SGBkL36liQFCgyg3RtWhBo71P21iqQgIJOOB6qx2b3kdH638OUHxxE4c3BKWJM2eN2dMToM6EgSQYC2oXLkUT0XOK82Va/FOfjw1ZZwbUa9emFaVqWZdXcCQUt9piTCLjn+q+JWs+8w1w4sJmZkDFZIdO4f1GxVPsNC1oNED0Jj9PHAc1aZa2ah6Ojanhy8c5i0qsVn9vhbh5GfqFsxDFVOx4ha5915T/an1pdmO4/6QuIqQX61vnZtE9JzcscPBqvdT1WiRKxj9tFDbWQrqU1ajvI7H5iMPAue77+NcQGoAgvRC1fE9KETafjgmSKkSm6IXjPUHk6AEI1yqpyOn2SjfW5+S2SvJYY0OQABNek0ELp8TsUdFlaPbMXYor1juQYu94zR9c5F6cTJHDzhZDHJ/d463UzMiMM9p/nMUml41yQWUY0Gt8SBP1DNPZTLiwL1mXy5sBNha9tSsveERNSEDJEuTGXmnkc10upstw8OvaVjezRq1ci+h3Pbp6HCbCBHQyNE0ahA+FDlE7rb1d7xG/wG5rowF0y8Y6mAvKNDP+CdYbV+XWoVSDZhRf6rBwXa4banrb2s/Ml02HDR6TXjnGeTPRBDQzY76h6WPmORN5BGRWCtewQSbIBlf4dc6FC4KhTon9bncWYcak9RVz1xC2PC6Xu8XJAEuevGxCajdYEpd6bhiQ6V6y2U23Zskq0rpq3t4CtZvGD0rmaTbl2O1pILNDvQz3GRdRdBxYNZ4zsjiNcf0ksw4gUEOtHd6HKERFvVw4lEK+hk+6S71vNJ99df1orL2q8YNOMM9Xjjy68vDy24PpqNNnisXf+OoWSix85HwI4IXH4hMjeBwzj3OZJOYacy3oUEJu7ecOPcNvklkBGtDoXUkl338WWHQAWqCNa8qvCxDZ5p9lwArOMtQhzRWlUtwtfnR1nknfnPReOUTl8rghA9dLz0zi6/nZpyCREQAh0yJ05D2mgZkMbLYjWHtHkvvCYpBDnQuHTLRmrEWiAezZNe+VowwsUsA9UnBRyrKPCyn4wdo6FNTKaqXbUhcIWzcBCS8B4FzRz28EjQ+CzdkV2Nv0s/X/fuF+WihZrQm9EqSdsQBOg0pFQAIb1asKL++5zmLmmz0rCIIMxxprj7NjuVOAw7/WHhQkyy3A2HCYDw8+lP37UzBM5Zvyl81yZdsxULeKYJCWDkKGQ+mUCpNLBcjsysAZt07qOtk8cTYf1/ws5fEzW/ZYnPotM7FEH461lwTns3L6yeQebsLYvd1XjTm6pcZvX+nSHVJDLhnzVdcVLXRLkUfrhiGAjdiXzI3M3lYAtpnkZZE0hGq9lsG6fiiZ/7IoNo7C1SxUcEDb4c8vDE+ye+Drq/BX75i+phHGYk4+CHnaR62Sdy9JqtmH+3hYyf3uQcXy+ZwoQsAifIzRDc+vHS4+JUFyqYYKPOVvGWt6iHlb/OUx1JVW5Cm1Z1MLhrgoS4fw7CTS8q7H0KuQPK7MbTaPtA44larmFDlM8KADl+MxDTakztfuPdreH2MWQ16HoVLnaqeIUCh7J057vAu8RDrFSMmIiNAmtJmU3X7hr46GtQiL253a//mZQjW168ecThhwORzbjavywjqGoGU35RBk05yeOgjO1GP98zzVE+LaOmN3hPlx605wjY0YDli+MZ9kTtMfEFliw3O4VWSlzr5hM48OJUh0yEnSjh/FY9FepcY26cfBnHmwbxdSOH017s8Ij3/7pkSAqAWCnhocPC5GOgXiPRch4+nwRvOhms9V6WegEQV514tOZNllpaMAbSu9g7MP7XaEFKVfBAIS4nRl4Ef/fu/zr9Q6AU3MVxAiNvfE8Sx92yFso4euejSMFS2MYiT1NaeuOYZgSpi6KttWA/Q5ZmvfEzH5fDt8lUrqEDc45Py/2kWlTuF2Z1J7OHnRuPns52VeJI5xC42+dr4PwhaPvlLKvL1feuyJgJem2eW+8xHZYwTQlabN1gEUEldL8OzlMnwbCS0NlDbupH0lWy0FOVACvmZljkT/xTLgxeNnv7rX7gBcGThgS8/jzoqShON0wdQs8oE0Xq/Ngzg1RyVsfn6et4eN2slO672TY64wAtGXTGaLpageMw/lucwq/NqFXP9kYwgnZ6o4DXPbBuL/3c88Sl1hwDE3NG0xdbwq6GmWYg1UkO5sk4bc4omEgtf5vK3fgdlJ6+CSEpOYFOfdjB6bWB46KrpgZRSCe9BAWxTfZ/itUpgdGYBjgemIUPEveUGdOOmAWoT3tzR18Xw3YIGIRXOU7FJbwshCgj5GD5Cx91/PZRpVKy4bFOmpOtK46JnG1rGzm4syxMxiOE1MONramMTf9cWlKYThqj6N1Lfi+d04aLCmmZba2kYPJn7kV9RseiMh/FRDVjHPXYfq7NeGe2vE30EXSg+V5lkpdRJ+yH17aAgAW67eRgFjz0XSHLYask/FqFj6lLYbn4yaVtySthQmHBAEBAQrRS6IGsVkHiv5TOss2A9l7gk7A4iVxFG6cK2uU9f92FWTksK8B803tyCduvr2kRqATHRov1P7Tdd4tNve/QO3mbcVpJrezg9mWI0ytlVu8wxxlK3zf76xunaiJ5+FMFPQPyBGsrWniUX0PhPg/LlKmMVAVh8zgu4UaQpGmJjXSn1Dm177sol1ae566PJwMtTb9xGs5M1MFfxP2NZQxOiA/kyh3v2nfM5fvS88pysxvZUJHEUT+5Z1SLHQDP0GUnOLJtmU+Y/YSo+jLQeeEck3NYz8ldhbV2CySwDznBnMGQ0SJEtwiV7aw93S2YlUX6wcQaQU/y6NiUkzeNZr6qL4abKxrW56Y7wqcG8UWziuWrvhoYvqwMlfBy+Gw5QX/yfdoVSjTqs0WG+L6rAOx3igNj/ySJ+7AMCmv9FTf91Ebmuc+q0LPoTxYEYugy1PL5G17Kk1xtdeukI6ak1kpCRhm91OsCG+++Q/qooo5oyxyvfMHlwqrA+Ej9198Ia4jrt+FWYMk+RB98CLIzgZxyZdTYj5j7e0L3JWzFrB6MxI4FKILSOeBZjDLCiRIhahsSJtdl2/mZI70je/ocz6C2lFUsvcsoWK5lei0V7abwWmSzEldXFKj3Fws4rWfEcNjbXtLZQJ06TjaE6SKhtsLD7xXSeqVqvtRDjrMXHBDpeacsfXR5S3Qvy/3Rm6FQV8WmXTKNSqQkEobW2aUK9qNaqfAq9kbR/ry7P1abV9ENj7g+TESp8cPGImYOASTkjbW5pfRzoe0Glay0mVWJudKTGTEud9A79zDpQGL90JVYhyDosnjhRQZXRX6yPP4evrvgw3sk/Zn1JEr+6xzODSurb36y2XZ1ILNGmX//aH0qy8KEXFVDK8dpGhKgrh6rIhabyJKWpr5s1rS8f5k9ZVO9FqChcDKurfWZxXHf4VJWIRWsxUDFiSou++XQQozruSeu6n1DoYosbmTbv5DUDJrGKsLLRm66m15+yaNSZFVYGLMBRrfHSlxHc4tXAnbNq0cEi3LuwXyfVPGUEwyP/vjWpuZx77BtUwHicsh2Htss1jWVcMiO3Mt5mQDKcSDaJsdhQN84yTkw/4I9nqXejR1JnVo9yd35UjdHNJTIIa5wDdCnftGdfgZaDqaHdxOnfyzdw86qAqPZmUU0rUywtO3BUnxgKko7Xgry/vJAkv2bx7+RgzE0ha54oKRUT0x0GMP1UfrmiChfFbD+nqR0sR0+oWUnr8kkYrafkCcnAfH9z9kLRhQN4Ctz3OOm1N0S5FNIGHAgbQgAe3lUlytuhQxvmFhCPPtfsKDyuSlaJhNpI35pC8jvUeRjiQZCqWzCwZEBlG/dExjMItFf/LYJyZ7VY9zreEv5B7mDg3uDBSXsyMfM1CO7X3/+UJu2nwfE+XTWK32GfrUwqgRpqc0C1PH4K6VH0KP2uFo7m7uyPO3iHvIKeXfYcOGC969VYqzctQzo5dFPHB095aOhfbVL7jO3J7nG7OFeB1OD9ADfdSSRg7U87BrqkZTgoa8OhCY7IezIX2M3VA2VlH+W1MQjG3NqHnb1x6E4HbO6DiAOI7k4DdRw51pnN6FUqtOkfBtKbPyFLjqTxMn/aZsF8rbUpec/+dOCekHhK23llEugk5SqwbinWbastAJ7zs21Q4C4cFdG1cpgGLvynetgYqUo7Ipb/tgpSex4XBSpDRQXBZ+Er+6Bfc4zRjcbQ9UPajkLZnHFoqpja00lC8PLnsf+OXiNTPxqND2K9ge8db0QZmNnNhQ9VZhQnjPngt90IOkzTDKDgAcIpVmKku/3WKMPzx6PpUuCdWU28wc5puH6m1ndVTBc/6FTGb11tRUdlTPQRTWnaDvdvQuJhRysBqEiP1MyHjgO3KTIDzbpaj7ooIFbBERhahbJLn73krDUi1OLTXgxJo/xzzhZU0F9hrjG63Vf76q/sOO2esr9kflUUmtWjArdcxI+WS7JYJXChxgG8ZduXXKDlopnA1yVHl2r4uD3GXQdgLn3s/c0NPHctnt+9iHdsDCnYZsWgqFZyQxIg8r7SIDKEkDcwmDSKCWZLM0AE/lvJVXyoH9wcyJXWP/5j20Q7yvtjVQfgTm2NnA/ITBydlm6h4nxOs9Q0TUmjFBzpXnuMkqra2ECokTgmBpTrETtldl11Le1y5OCv+q9KfFuZEaaG6CiwX2hGqZO8N7yjb8L6F+U668IW8tRFNM35xnLSod3r4VkbGuOIQBWE0uk7rMkH0yvwd1v/M4xj61dr80oL+wGtysleKdWFWh1l+kryhi5jzhs4aHNhgdBS385Camd6/Sdt0aQ7kc8r6FvH7LH7/ch67KQskqn8R3LKTWrVSXeU+ddVTla5f0eM+34VfoegSGWlqxn1+uYy+2wzimsSJACiUA4Wjlwfgap2gCHvM1XqoQG988Kg0lZ1BpFU/N6gFJ1Nz2G4l10UsvcnFxlhg7moJnK952w50PypYihk32Bpwl83vWr/OGuu6JB934G5o/q39XveK4N4onU6OGR/rzJ18hZhGHFeThbrsn74mHa7JOx8zcUGtAGbYtfXfhPMf4r6XD+CERSVzaH8c5UoDcATgD1Ucr+janUhO1kH6Cs1AZ7ZS8Zrw8BhHl5VJg2bp8mJK9qWK5ImP3Q3OIyqejL9tNdWY9moyWcy8vUF2Q+0wjwAgdIa88ejNQ6iShNMEJlHVwfhjDfdbYiPP+c3NCdaDCZp4Uog4CTxVdyZjLr5GNxeH0R8YYa/9x7US/PDyU/CT76vpSchgYFUMBg1yRnt5QdgNR29S5Vmj6alqoDsjJeOX7OUucPxn3XDrtYMI77VLfMwBOuQBPm07cg1SrtEW5LzlXKchDDQfTsqvD0vsiETUAzwhEXSwxPC7sSgTN1o2q1RhlPS6YMVrBx1ZFZasrJD/32POk57f10vJpLERDH6uQwInADdWuZTXxQdmiK4+dLjsUQwB/I8s2nLf/T/1AUzDqa6hjT0amTrCIGj8G38kkdK63n1w/eAsOPSD232vKLe8EyUmih0LS4emp/IB3zWH3Y+DkUJ9eG7e4Gbc1YFInCF4yITziUSZDSV/6waBvi1zsAFJMRDUNLu/AYRLR49YIyoOR27wbWszDyJOgt8ruPakChtbG4xwdJNxfJknZVdn0iSXgsUHKjT6LtjvuFR1/HFpJ6AXetBduO9fYNnyyIthKN+l+FxNFNtwKVoYgnHZFGFCyvRsmHDVm0B3DomhUNhUFfbjcKhpm2EptoTtY7235WjYb6FejllQz72L5pVYrjyT2bKfrL08jYOTbAkpVk4tHsENk3F3LwS+LZUhinBCTWE2mvpMu4cdtzCUNoafAZ4JadmI+pWnxgRqdJg3imHgWINhmM/rNWPl5ev3UeSiJotVMk1LhA1H8idVGpd79Rkuo6Fd8BTuUoafHkVPdD4mrSkuQbfeqk9acAmAsai7FuI6Oz2BHeIFuq9ey+RYGSClXMeIO48BD5WkAlPkqeF1Kw5VD3nljWTgvRpbACmwL09rLaEkQqix9w2vuG+v2xW6NxcL9q2QdSG+eYlFLATbOwOGlDiB7SiydWUL8KTGFfKPnZzD/R1DJMC8dIlMDTiDElm5QJCCqYeeW1REzzLGWTw08Ci3a10RWrGXP7txKbL5jWQX0mQOIb8yJtEWS0DaHhvHxxVS7n5S0ioySH7QQlnowHOD9yBiHOz9JfU05yUywBXDIwMiLXP4QAk/+l+kI47eihDvkxMxmyX2P/z6r50SWNWL6+lPQeOtlYQImoaM7qn0rgODrYN4jbtSFVe4WIH1Z4CFzpiVyrUl0M1+llKG+JpTH/mVOrMjub1K2otZxL+PO05KLY7NBR5K5bGOrckjqwdWI7x8+5XvgCPV1pkuq9yDvkDJM0zxsraNaIZkydLE/ydqgY+Y0lNLSqK5pHBBpoq2runz/vDQ9p51SI1k9MxWt5Dcq/wqmDoBsYuiuHskpAoVwxBYM6ztQ8F2kvdLHXmLixiqgGsCP77btDpR1XtEit+RwmCvPe/rrheRq6VVSmzajFnyphHsrBygS7STWLT85NRSvTVG3Pk5w/veOx9CVXPqAT7kX6VDE5dlo9eZg6KDqEsyRBopFYbIAYuiK+doWHLD181dMwG4622DX8WhyBchzJLLjF+LVzMqFmOqJbX+0zKnjWRs8u2uJ9LeiA937086cRFIdbZDre95w5Io2EdjISCgmyXDPfQU2L+iZ28fmmPvOwu0/UlvRfDGn7Q+1xK7GI+GS3izkh0iwzblXcE7NRwlAze6nbBdIwoYFMw1IkFvi7fTqhUnlvXlMMLgAycuaCbR1IndlpakUYEnqGZs1yL8+F80VOFGBbUrJqWyRdssk7DjNjoH35fl/oEAi7qZYYo5B/hRlpNvxTbHFyuQi37iO+r3plwlKwfqFylmaBiwagumkauy4BbrsGDcEx3ccO5n9SG2Fol+NHPdFU95lVeKKvfmCHMGQv+NY1opgAXi0US/HYsuxE5jBwqiNScHmyYnpXu8814HVh4rY7sG4xu3lSPjY0ZecCQ0cGWKEFTA01sRwX3uOd28jL7FOOrFGWi1Dz0EKfcM1pSwWz6ZYYOxny0yg65rhn58ekVcm0d5ZJ//nfQOQ8GeoeqKV9BKq1x1i7m0zbKXhjvPHpX/X3qgwn8WFFawRgir9Peq2rm4m6o86EjuccpxphDI9vbX+sjjU2YCT+q+Vf8t25Ge3wYaOzFxOMo9yprUQ94l7oJ6MtHzPFDkgUonIuGFfKD5+/PJCgwJ/5JdV6twqSZV1B9GHw7OUTWS1KSjeZX/x8Wq33Bz3c+vXxvblEzKOJecLkTeC/WsqKCYpg2ZAdCSSxa5eRmVb+7zlei3PysxJdwWSVkxi8HHMB42l7sO16V8d1O7n1wo9qdGqdenTrWfz84eJWdqMiyqF2LQNYV9kT6GsQVC//l1j/7Bt0LWJdIRHcKBobeCYQZeylRAnftYQpnLEcM+fW1n6kxmurRQtCNLAnnIt1r7yz7VSB9hU0UXHs1qfyIemdcbge5VcBiyfiljHhWft5pWK4I8WhNbUAse7cqXr3gXPN4jeVlg5pYcHZHwKlzEhbnClAh4BrlQer+KLQAkfdq3wC9+3EM1EDmIDAmW9Y99OtD8zFA7On084qpmjXOgqocy4EiG1XwGODJjqO4foliFDM+YoH18TY18/pB6yR3UTWYrEJ1hXGSyb3l8yUoF9nYVUiauXqlliS0+G0BXpFbjFDroLsw00fRgmzlFxJsgI9/iMNvcw+fxVEvnXA2n36XizWLuf1tewSK/BWDrFJG/riU5KrU0ZD6Pbv93RjafWtnkPZ702nyQOqJSf+7FEJnlB58YhpWBSvG9ewaxh5PfqcFwZGV+HGlJWWiHDb+gQsmuYW8pHP6PvIikjuv9YrzgKLcYBFq4IkHsM5k6x0VsofXVn682PI6+mwBdh4b+DR35lWGIqrxnpFC+u/TAyP88BLspNI+8bJkUTQZOiA4kT22/nL6FPLlC9cPnFk6IAW1W7bR99MYPpdC8y5QNmnC49gsbs/e9Zz14JCcBXw8LWVBFlBCw0RaWg/mVUGbhp0nYp4MgaHcbGIKq9ijZE8VgIi6dEUv+HPeRQv87PuEApDH8rZqU9VzlJFMw10ib8OVyxBz95uzXfCrnPQaiLSLxnFm6n5weRuS5rx+EL5Y8ZdgX9HAzsb7321knxR1sXs8FRvYWzYsvMgTTzhSlen3oByJy9fhUkC5PFqmowTMWax8y+HM2mWdPn3pJtuu6VC1gKV9/E1ZsWB2D5Y1FL03/NQieR2Vc2lB8rukN/FpZzrvTFI1rB6dUpPAjesXMxROJUf94pKjXnil1t6maK/PnhVLaYDxTQdhB+HYVtKX9Fwb1Q9rlKzEXfhJpO73nei2o3Y+jJlp5uO+dGGE+s4zYnHbCsvfT94LCqvsXYegttciU0wd4SYp9pHN7zzwOlEKPm7n0aJsLQLbcl3Z06g995vqnbxlhxe8eTqDyOKuoR3mhYSNkXTwUx7XSpdEahIfLi1KsxVkAz26Cvzl/dyFXzN/ibmZWbCJfgueS29+ufTS79/TTmi4NydVruyXonR6K3hYXCBfQuAhw9RWVelSDK3nIJgbvLgz8DMp+CRBmuwOUTbEMlrPOX0341kygt9ORxLHpoaSw62JxKyguCKDOU6OmMLv6iC572/Nh14HDElF+M/4cYhhcfrdvQNGk7ELK3OrVSJB4bU8Ez8JJDEzvB1WdhLGCATRsocIPAAyNjjZInChzsID56Y8o80RQg3tUguY3+dgwjLGIckeLiyACwJzNp7sqtJq0eGKEF+3hmlVzSHywfJBXY5xvk7+SuEtWUq0NOJBBkDFWivI8/9xRbOIHvJA6lJsOubu1IhpvW+kfX7Lf1X4CAwBnh3rS6omFeTU0OH3FEi+pZcYBRMw6AtparmWGjcwtltX5iNgfChBtOFZhpp8JbwOswJs5hWMU+erQn46Ov/a8uLUWPJGlyDgin7C99G8pMnpPycoMtCc8dZiJoksda6r1I7ohlm6mjO2iASOzRRewqPtG/ELHh6q1zIyCXjCAeBeWj/D0czu/flYoW9aG/+HYXqOZaSzbQdMBz+3V3Kr7qVkOkSqKc67GqONj6tb2z/Mat7D5fMh6TyA5lqZKThj26/N7mwhCe/rIY+LBMzgzB9G5LeCXO1ykRRLkxn+reoQSjsWTl99p9xr78xbHstNMZUkFPe4lGXeQXDc9nD/sIVrSWh307VeaE2nY26Z3bCy/XTXEua8s6eie5Slk0jW6JF67JQo9xBblUuOkJIwWc+N78POrTfPUXvKv3ry0ikM7AscHtzSNzmrfB3gK7v8hcwTUZDhFn3ur3LE48ZMolf6L2j/Mu6eUmHY5Cf3HDq1QdF3xY94nx4h8QVmozMrZqa0eyxnFFsNjNMR7ES1s5BxXyIVX0EudAf1LI5P+g7Cgv6OAt8RBgeYaNRorMm7IHTzYtccQanSTW0X1yJgPz74XLT5udQ0Dd9O60eFF0qnfK21CX+36WdTBqjLrfbW9OGzp6V/FgSncgsIz4wkXtFWNUSrwSKcbe/Kz5nWseFi8ddgtxUraUXgJ52uCtnDHrOLF7s6njsZzron2Et5Nd31idn26vBXJGTJ6Di+VPPeoWrOYK7NpTEZ9GmpjNaqKLD5bY4eYOq2oLVmL6u6CwUsoGu4sMEE4Wj14jBbKbSpvZI8ny3xN/dx0KqQDhz2RDtwGx7RgBjR7hXBvx4Tfy/sv8BjrrrLp3EO4N6HXt0yQkINFboHg3FFHowrnIxM1EFarm1GRcM6YswyNwzIupama9conJqtzdmMjg2lWWkE039wg5ud6DLtTjFue02I6WKHd+h9Htyinsam8qEHl1lmjNxPefmjGrqcCYFO+amRXJjyGWg6bydq4WkIjIaU8PyzTURj0VBwVkiTEoI3REACJ4AdvebDHe0BU0u1AVc8xAm4FVlIO0w21AU0/5dHdOTB9LJSyy1zLSYs60Yg7Hhgad+Y3+HI9/SJTqkbbuMNOGOSgbm0nJ+qSkyVKEPb/HFI2/ssJthAKApH2xEB8QBLepBKqJGCgvSbZrno8omJ++JmwzOIzg8ZHWPQtkvKCMt3QK5IR/Hjzf1cfc+S0mVCcQobPh196t45xA2MUBRhpswrdl4zI51ofOAiMzd24VjtEGvjXF03dc21T8hLKtY42wKeFxKEOI2enJoEF3ZOve4NUcOMDj50/E+HXoAO3ARBuTC+DiWhWP8g/EEcRoqAuH7mWDwWQ5KRhGlb8B28oRnH/HfbSwC5/nDyfgUFBKxV7ycv0zvILnF7qvZ8w86XtD/9bv6mMBwW90RObRM1h0bxaXpljjw5P84Pk/ePwBjo/1scQ4dLhRv8WZWp2BUz3Dd2PZTg4BzkGGcjujPNPnDc3SJ63B91S2dlD2IRx7Zu98skpMj6NRjnzPyOPSf25j7lmevTRTmd9bLCBUKWkP0pYjJ6ROj/eGQ/kzSsLKoCZyMghH4S6HfCMSnREFwnVCpDLvIQLnqZnpg9QmCZ/TYWyVLB1ZCSQS7YQFSCMoIfXm5o5kGyZSFVlNhIB7tvBTr7KJkhybp5/Pe/15Ugr4p1OHsHSY2Vwz0W5pvb2x08B3zuG5aN4t84adeAoT5q3sKg2NZIq4eDeOV/AwgUUb+B92KZbOW/51sGWCXxk0AZHtZ04Zf23B8dqCB8v+R6gktulWtfBhuUTpbHi+1wq10k3uf5R8AFm7j3GOCWZR+esKa5a+gH1YXTJWCgE6GNFD8ZuVXjYjs1sCdUxjq2UdBLD8+511DC+c+8aFeSFLvLKqTQ9074ATpBueKi11CkvBl5OUtbzs4AZytloIDnzzIATXPrJDbmNZeEPkdTVT4N2mJ9Lj6M8qHyMZkQciMdd5EHBPTknGggaprUpmOqlPHaKHKXq3kIqTpWBFFmxLdb3TItacH5MmDIHzVC8JxblYq25J/62g6NWXfT9KAAYA0Jf9ouDRkqt1Y83iOuIxIpDz/XV354kC+E22gzZMUGGiK9BrVz5XqWViej9Uf5sKY7GW3SR9kwS6q6lr2FQMU/90TLmx338z3lOuABXSgiscaLvl372Sk3U4g3BgsN/rPTmlBqk1MrurI7ABxpQTznpwK7QREfz0TAEn2CIVHnPa+bG8HdFd2dfoiJ+C8bEdqVi4SEyntLaenoEBK+vfYIh9Oomfx2pDn6a720xTwBBUJ2qvCVaOXf0SfFeaaGNUKxxMmQ7ovVpfq627s0hnFMNB8iv89WH7w8ta0avrMxAup2opPyCuceiDsXBq0LDLEa9eANaUypoqJTyOUBJ7dsEa3dQKOxaLpaUQsqdJBjnh736oRCD4y+/xxeaAs72ClFkMO5wHfG2GYrTmgQ2tofyGTGIIWKbItrzbBqsNoErAr/UzxZhzoIKAMSjGsF5gBf7g8k2Z5AXWLoRJTig2yXR11161uwnrVNeExctraW6EKL5ogv9449njwdx/GuNuCbqzE2se2isHQTE38kflItGvTPN/UYIv7g/lP0FNVvb/AaRNxbPFWjEHpErGJzjJu1ChNqzvpWSIdDzrRreZu8fyuIQSiv3H5CWCfWbJdjxG2H5YAOpcJ4CsSx+hOTvCRy3Z/CLf9S9gTc/CxjOB8RRPRrWi1nx6O8AEfdCV8ag6Mbs+utc3844tgIZzQLlQ7xo/Uy67mLmQvKiL6tFrU86FfFMpZGSYDydikwvAb6q6cIxK8K4Z0EfSS0+QFwgJBdpQq3pJRc+Q2tgOafgramIdBbRIFP4LecKeWs5OF0I8nOEmVcSawijozsDzSoyTuOrMBi2FcMDvyBYKtdEFvjj0J8l0VeQT0al56VyOxb5P8xbKo2b4XjzycXnNaFiTgwnWuVEQliQzG9ei5UKTAp5MiDwBmAa+MBuliYCbf60x+bA+j6aPWbMnRX9am78ncW3R/ZW6Uu3qlb33F54lFz52et+7S6b5K9RVxBa3rdxkNLaMGE7x+W5UH5/wc6lNpCJSGTpnA87fQUTRrf4ss5orWhp1DRSYHkdsmaJsioPkytj3dmiDrXHFvGIJi+NfWrG9NMPB9Fdvu1flXsWYsFiFryfcqiwTLKzL4TGYRUvTQvL1V1d9t/JLc+iexFpO29pSUs2AfDzWNF877Ni2fqkZziQfd2yY9p1hmbUvGGJt8cKoZLdL477nLyzjj29s4IDRaA1XRFARh42SLeVY+uhXhkfHYpAHh9m7/EjmE9vXIz/mtBTYVFjP7H8nnKRleIlFDK/DTNZ2j1wrhksukAC7kf8rbcR5nypzGtzO/DkD4OCUd9IAgoHs6eb5x3iU6uz1r9YVSJmuowCCxJU3pDDekFY6ToLoJlfZMfjKJ8pdMsR3VgQ8qpsPK8x6LFX70dcUgtH1OOf88oeI8jzvlU/CaYrf/uyUI7Elvvx3A8O5LyA8ZLXjRZ/Ux6khTS/raRsUwp4+WchRDlRkhu/4N2w8UJe8ioeNlcAkBvudgwkieURRqHc6Fur9Uc6hs9t1Jl19F9w43AZVN7QkglIm4vKM1HoL24XEcwoaKQ+sCNSTD2SMKml/FNoUxzdE1phAAv2f1XYw8RBf73ib/qWZqbHRDk2UFBsYOB4euhRrkiZq+pvDSajsH/+txnsvp8inPoAljqCMg9DeVzOHWmIpUBI4mLfXae+BSUOmTHYxUheqsHmxURslaWjtO/DetdXYRkH7D+JxTLWU0czWL2DiQ6Gqyg1G0Tnp92i4E0TzMrehBlpJgfkkeGovpSLPhd0dQcODqYcMWwQKdnRLvOezUsPWaVUTPFCWCKr0gnZhbrxH9Ym8tPNYaZLFEyoxKowRcBXWjKZ9MXQpRSMEJP8EoTNZsKUyhKEJhxO98bx2eTPk2ofac9SBvIhlfUxEJ7IJU9wohr/lL0Kf33wuVxtcjWZcAsngaBBndR9vZAV46pV/+m8IN9KZ/w1vt+8wPCU5k0ltbamHXr4wmX44vm2JreBfEJLU2evab7sxa3Z1Shrh2m/+dHdp2Fy4Ep1r6X7zC+MnvF1kh4QFsW0AGm+I4vLOjYiijT2g6M0nRsRJuNtf80O+FIgcg0Sv1+wzK9O4UhCHSpQAlLVSewIMYV4uvCxMw6Euq/0Em5NM9gFfoAP1k8Tx81+1I2b87Ep2pVQnlLT+EzuC4csoCAhR1jy1JzfMlb2BlOORr6dMJz1GXT8h0Q2uskEBFYIUOsZ6tp4Q0PRj8tE8lODPjIzRBSHBaTEs8YHeieRsFdX0dHjZzFFPSPRQ0c9WgZDotLSaEr2iElI17VimU9Q2pXBpt0MVYEK6ZwSY3Xmcxh51Y1gFemYlHfkYV4wWFDQQXhTBtCBgbjjV2ZyMUtI38kXZVN9oUtqCTo6h5GJ68XdjEa7CSIoNeiyxtQt1uqMVgU41Rt57RO1YYK+UCZM8+S9E+uiyrI5/nlzH/AK4Ee5GUduM4Z2dscQZ7Zl568GzYm2mlMG7Drf7wMncgcP5ngx0QXcO0MEPLyW7IH81rvEWnJx6zUPpqHIsVNWfwTdMKwNpHxoEdwrdiCjfgpIt3+uXC+KvBbrqPeQ0nbsz19mFxxh9qqM912AxIKARhkjcqsJTKdRh7CfMPYbXF+chKB7PJDwlTyTrvs31UYvWOut6D2tXqfbifnzqZmBSL8l+X2+DV9prkjjfUebdxE0muP2E6OWoNpPZClgeHzzXJBr3kpdBypvWbsnMn/Yc+pEWYnLR/8OGt+H/qesPnu0q7xJhck0uaMiYURZ/s9K9Zm2+w4iFBxecE+jOPSZC4MsHTBriI3ffh+dNiedhE+32TefkC1gNpx3td5Z4co526MR9nFmWKw6DdZBGKmaaLMlqkt7gfWr/kD4uv4eT6IZz/bxDuE2g/Mke9Gx76Rb3o8KqnE5azuuiYx+5dy8PZnYeSlMHNniiuW43ZjVgxsdJeVECZRwWvnCMHRvC8EZAmQTWtIlMt9+omzzdohHavjiDP+mEfdr37kd0mUiTkF/8t3ORbZ5lqF4TgpmnjWd4ohGrwShMtyvj8J2IrrO356FCiuQbaZytIsgoU/t3DPE+SlSMWav+4yH9AvRtTjX3ys8Ma+dwh8VwnGzsTz6vHaYZPA230NaHFkr8x31UzTAErDmUog2ualVgGMANX6seddom3y2lzQr3RYW4VJ/NIG6Gq6N493F80UnmgnZPDCik1/rOwKxZSYUYEmtxQ92ulDL2deyha0oKF1Y4KO9ZYUGkNedGkRFDGEabdpbaVrUcngrs+C0ich0rAwUcshHaoCr2S2z/7+aSNtlzf17fedQppaKxDLKiyLrfYJFhZ479HHLj6b5bLlliP9t/H2taIq5n2NWsHoZO+Vwxpm+TgiyeBXhQ3mYhzUQc+2WYozISZAAJDnMVvDNIvTk1i2niexeOu3pKk5v4h8IVAbGQFSrY2ggmYhVKj/QFodAq6juijV8lnBy/Lc+M8KWhDsaveiK9YJNHZ5THKZahk6zOcytCmaIPj8MuNvHtW5LN2xDutpdlheX4kO19jCw5je74TtC9ucqlZcVhynyZn7PfDvqqJezEcQR2EpVti7XhXUF/zwvBnguxjIICAHrlIJGc61EvGn5sCTjt8yNujbmo7RwzjAslPxPHt8d64NDOVcG3p4EzYcEDoi8oZ9hEfpZLo5AOv6PepRWqz5eVJB2M+pn7SmHLgraH1DDJnqePqrn9fsTuAC3SIC7j374+7sDpvOI9bETMutf9YP39WeJ5PAZseiUygYVwGVDrlZbchxV0bssxn8ig9hSO/O5xfNDjSYguC2S8D8GGvhZhKSOZ+Ms+TsubkBiImRTC5nsrvLcs7384/c8PoYv95Zvj6ecGKcrmPgG+hUXKkwDEEtw9CGMPZH0jiX5FDI2gXCpZVw9kto516p/zFFc+RXLSPmzoIhpl5X+wRl79VDolf+uX23nbsmqZswuwwdcGpheuX915zT5Yz+7egaU+pNfLDRne5xnVqtwWLvRNDJ3a0oHEqreplQDfnp4yveXrBt+xw/p7sKi5pUl6JZYr6WpWMRGvRmEVRXp0Z2+fLTaFplYxVAtW4e7i/y///rkrlxqjBC+JJABSlX+6ulIkjD8nAl1SjqGzKNgBRQK0T+Md6GtJ2ZscR30966+RJ9tOCnIU93euCXnITEVCR7WAv0ZSA60+DDEng0xA8y1cpz3caAh7SVslYTR86UefZgRmqgfd7HOvWbmzDWdQQsEXjGob6jHCuKqr/yQV2b9428aHoRaBkltousVp69HhSht96tprPvZRVPTkuRGapG8PHKez/lyy4qlaEeIFnypURaNJJ9Qaf599V1e+lichR4i1t3pDShEN0rDMVfn+VlZbVOOz64gq2Wxfg6/dO1IIcHJ1Vi0JQwc4xV91eI5wd7ppkWah/35Ucs5iXpPcZ0vLIMW6XZ0lwdICOy///pZOwC/A6vgz//oOaln60uMl8HpPt3XKLtNAlf0kyPKswqy//M2fO4ExHBr/OzD+R8neeSjC0eqBcxvi62zu9oEUDmKDC0LhjC3A+xJeQWg5xFBVKgI6O+athoNhR6eFLkHjSxsVQyT74I5vDgA+ycyJGKi34JKv7L3ot05HfCI2XpWBD6Xyj2vJFTTu9zeS3bYse+mDkFwOhseylShomJsUglEUgNAOsKgrvFQTw5Fhsdag6JYuMlSIYsD8tkhnnu63M0TbvnNEPflJ78/jISM7+BpzbTW08uI+bzZYFhlkG8IZNmGJauHuv5+v2ViC8/bip4eEEq5rHE8jYyWIVD6lBq2zZTza8d5gvPxRDSeMh6lzB56u5LWtq4yrv3ZrBUlHGfjDi5ZMalOtX+y9CowSsElLO3LPOIm0JCr/pC5JA/CAGASmGBNVXIKMH4GLt4jR+oibGSLukLH3r900ixAnTR6G+nUN34wNqMyHQVOK5j50ipbf9fMuEGeCv7CMSA+0/rGpH+8EFf5vYmBdrNlmIvp271x1+S1mwwQoc5Jy5o7ADLUnofG3/m4Tf2nLhQgxyq8ziGLqkA+ZJTGtHg3TdXX9XODM6BG/8XVa89b5tXRR+6qKw+OrK3OFZtF8zsn92qhfla990nydQ0QCFq6MH9l9bALnE45EoVVXsRkIzPegFnb+CFKRZRiy9V82rxLvybbScxixoQh/xmK/7CWT5fNqyAx0LPpmc4fvXk7HjPGqZxTpOlASOcp4J6M0c0VHwaMF/maHZp6s8CVoGh96KYA0Ih0gRdasZW2BXcJJSgp9PtrBnl3V77vxTOGDkjkSqiz5KKQpKGJjdFhvYKfbcPPOBxGngZF7zBbuyFsTY/IXZ0Ol6ZRY08lDcEA6YfVKjEgQxA0hw3CxDEIUJAOpEjZ8ahuHQa4cPGRLZlSjgKvtsyg/3kzROi7lShLRC0937N/fURTm71VWqmNBzKB42AMHgsSa88d/FEjMXFvbljFbl0HEVrKRf5YctqxHWHWbscMaDageIcwbpgkGpgNQ6PRPox7KNhKfbdPqJFP4xNdzOhu3njGCbkOFMLmQg7oIlwKOT/+yL3IP44+WPnMZOQuCXe8InOpv6Pd0irzlWshj9mWJHCk3xzSqrmhdq2zidzcrGldQ0sdW0nWXnsJABDUZBCb/JOVIMPZ46ULea7RoGSepVsS9PhQBuBMFuai7viJoNt+dlviGFG7FSRbq+/CKsSRuVGiL3+sD2nLuXl+aXID9oo8i1K/N9+4kpBnQEdLJQmm6sq85YQ4q2clKzMhuN8StDKfUDP1smKhHacjGPuBLXLkCq8bzNPa6Vry4NTh4tfJjwwAHmxqPJurwkFjPdoV+xDxNOhBFlVcvbAvA9RRl57Ek0vUPy53NjOqlm8wtZlhFGFz3etxfLfI985SXIvuRofbc0ILIpdFAH2giUta2VnxC1kKpQF9qp1fr3dOYOeLurYKTLeX1ChbzdWnnpPkDMzX8619HuBEEFjlbGvDdj/DPzQBEOlyqSbac1eGT74A2E/5E00t9M4I+WtyEjOddFQUkSHzM+pcKQdSpsa7Mxm8iQzyQz2w00PLw+qKYhIX0/2jWDm4LVkOASE4hNgy4WIxXQZ63MRjtRwUDUILMvQ6il3CC6j4C9ML643050jYJI+7yHvZbvf0GZpt8a4lULpsRYisrsgFBEK2F5dh0MOgJm8r6ILKOg9cr1C42rx+Ru0fMCSlBubm+l8ICsAuDYz0Lw4/Dq5O8ooBuuPeMpv/ulW/KqC9V3xF+UcmqL3zMd99DJGM+KwH3cGOS5kf+Mk2ZeRmwW1/RBE93tz+C+vqYqVj0lPLVeoc6YAgRXEi4g6zD/Xou+XCnZW9hto76EYpMC2UE+BCnuFeC12QnxPuhXlBcZBmYqhbe/qCyGZRKEeovUX62D2FUPS/H9xqP9N1fXw745wuZL7VvP8OqGQoBu8A/qJxyxYZyHVIgQka4wh6tf89rC8VOFmpJuMU42c1d1ErSrIw/uqJTSm4vkBErRJ6C0d+MAhmxR5aDCHMB2rseSWrsOMtzB0vWQIx5hKHjNUQ6iK+bVtKPEuMKEJXtbTOLREvFHs0YXLE783+EZaOrlxliw2c3kOfU6U4QBj+hzlqXx74x+Q9MBdJY/QTGNh35cuShVoWEUn5Dm/zSc1OBkZ38+InfqNWCzfzaj1PljFnw428q4waOcHrJT2nLsyZYbBUv4udQ5Gvp8mbRY1tPJC/sMVJWm+Y8dydQR14QccnXhKoA5ZaHQE8vVq8Zo7EBFnZREoBDWZARcMrodYxq4ftsXgHpqtuIBlAg3+2T1H2RBF9X3BjwtKLB4ULgxUTYqKIHl1UYRPwwdTUJVBirph10SJQ9baztehBHLYQ/x42PKkTa0mzu8vYaFTksvw4K7DZ3ybkCe2GOjdLHLCuY4WeWVCIFyxYq+x6kP0qWemUtZkg8r/B7YCEMdBJwIyuRe9+7akd56gVQdEcEvTHnPQxiubI8uak9GFoZeWUFJNLZ1xkkyA4U4F7BlnwQTGPPCh+og6B3Jj0lH7GIqqWVMR7BHjR5fDU8UFh9O/PCutuCEefyguU5H6mjP/03hD1UaQkBSG1XzQi+QoWavqfYB8U3f9Gug/BdDG99lyzw8x8bmCZ//fdtX9klcQCScfiKBA5tucQUk4usVPioIv+1XgPLBmkQt9d6wNJSQIwG9zipwDpSF03l9Ci06ypBqSeZB/iWWA07lThxLhfjZ6aQJuUs3ab7VciNSPpNWY6d+DI8Hm8lPpmridfRhRK9JvIa8lzgYpQ5V1EFy2vK5JxlIl7edmjQik+dfvWep9MZ4+5jFAwn6XY56CkoDotcdSx5joekv5fB3/NnqAVDM+xe5GglwgYruK86kcrPhA+cZTGVjzTQ9wxEk1lRVF5FWWPy0HduQSIABr/0HQvrjNmuj91q1RkRvrt8d8DFBkCT8I7psnEwd6+blepyJs2atFyzh4iPB/LFKn6NZp4Lg6GVmIJjQ3dlRKc0M81/q6bffYvnVlaanhhi5nOeY6m0EI2NXo/1HE37ZB13/zohSR+T/gTzFyb87YLnVh/Ip7PJtLIjN+feP4LagcmYymhAnJiHcGZM9cHWDnh3JV4zeN8aqKhZj6t7+BbGJ9MfsnpPIfpnuJDo8ewA4o6bw7inWJr/nrvjfaJj8Z8f2N3XmApJlykn1St0/cOhRGGzfMGZXmNAQFVsmR310oXDAsdscNuN1zZ3APmjqcGRDO7oZdsZklQVDh30/osnPppImdwZdRjDWT4//T0bD84rUq8YAQgFtGmauPQ73dOW2kOmF6DMz6MdbSSTzVUVjvHdRRZ146Bz7+H6vWRGliAG2ovcDEmUQMGIPlUwFd4wEPaMurNphFjFSuJPYpfOxo+WI9U7pCsu88vuFJ2jIDxV8b+vCwQqJc1Ir4npDmr74eLfBlsdwQh2hBhYcBC8L2VnRgDjd6m6mMcowPPIQ6yp9Bmbw04z063n1N+H8xpMzA9FneEmSxMO3RuIWA3sWfHlnyLogo4pkHF9Vd87sCf2UJS9LhLhZQh87GsPiDXBRWNBeH+XvnXQxvonvyITSrYN1/CrgIy/+idiyAOC/nNlT4sPYzU1J7bOfdW/jf14/ejXPdMJ9mLb18rVV6D7j/qnYkSejHjlNzwIjjhV3cwnA8lu0Hy+8bQnkulT3OdJ/4boYIz9dXB4f3VdVOgLcs8wLRHTtaYL1jV+R2OeENH2kFG+vgVaZ1C64ByvEYP1gWJ+YLmu83mEhkTTslpM1fYVFnpElaCXKbuwrJlWZRocWCwW3jcIpwrNMENHlOr6gZHkcotdzJPURIwvSSl534Z5/AKnhcLZ636Rc/qGzOuwblUaJKxJ0N3KxvK6cr7Iry1JD7yiXmqkUprKwJI88CH/QwsuO6CK+30WPqnerP9aRlPz9bJMW9pzeur6K+XErA/LhsSKlQv1WHd+iUQrp8VcGwZPm4AOUKPsd4XWBZ8IJaRwy8G2uN3C3ByJqDgbAkdUPkTu7qL+m2LKyXo/2BTBMKDNr+xIXA0oABP6rYXHeoIQiplKkGeQV+kFVhoof3liVlpYSEVG5WSi0yoAdKsN46nd9Eds9JeZaOMRtWGEP3FyxuRSAuHI1rLMAoFed1PgBXpoH3pLBqCb3m4gN+pJx82DqvCzdgr3UMFb92CdsyYQb4HJWy1/0OmCFsL+EvgesXKP+7nVx5ZzTBfQpRkW3GAzyN3fg4csqqC49lmjQUroTrROifQAtnBdYKIhp8LPG3RwLpqJMJk49lJoF3F6/G0ubFo5OyXlj4yApg2+RJ+vZ55exBQ+3J7aFK9cxPzH8wtOLrjWPEvxa0maySx9zH5zXaDmur2dH49+u9TivPeNxppo3zapUH0mB0PXf/fOXvf3NyU5nIQ4EFG16zRmqktMkTq3qunPVGBsA8lZ9gLqVtxF25uLFE4warEXAvZxzSxnqiOjAPSXchacsVaTffRTsCLvg0mznP9EwfQGUUtwKJG0lfZ8E+WJBCaquBASrt5ljBUpZqCX1Sixiqxbd+nbUU8pozEdDSlwzB2Rn5ys62GmlrmUzorAZeQdCLURzM7zbZtv7g86+awif3L5vrCZ+aACDksMaZKWW8YEr/64u7zhwmzAdkt2oF1aadb03V3C9wy77w9F/0jVT4M7Yp/x2G1xJPMzDZjO9KPJhxElMcGrL0CLes7GQb/OuRzphOC53fXDvajJEahtBbaXh0ntQCW3enINfMnvAx8vz4HB+F6gYNEouv/VX7ATYj2L1YIpPgBVDpIS4RcYYgIfaSxlq8cKbhfmtBYABN54C1+jo0fH6O1VR0BkOv2k34GVJijT/S2B1hqBOtc7L7HNNovBnf0h0RbZRoY4p6mbC5+omSdUhx0Y+MfivLHfQSthwe+6iWUSqu+wcCftw2nOkTMSiD8lfkkaVYcoJaLWwDVIF7sBSP7DerUvdbt5/hpsfcYtzQb3PJQrZx6tvzHX/Ckr50IvyRIHTZZuz5VMfO+F8Oup+tGSPu47IVm3ipz64C6tuILud6euamCuwmoLCB+qIZqtAUs9w4ZCqZgH5SIRvFlYaPjbCK9YZN9T1EeTlmk+CX6zetDd3Z6a1dMJY3joI60BdaQwRvVUVapXtLa/Kx1CoM9A/rmMCteTE3KkBtl/VdCt6Q3zc3HQNLfJj79tBRMLYH5r3eVXqN6EuFE2WswKxOJJqUhvK4NylU3QNtT22MM4zYxVb+dar0tI6whzF+WCeYv3F77DEu+nd9Mmxt0S2nUqnRBKrIKWv+ycKijVMBg850hm5WMbxR3JFfQKougWHIaUIeMbxgJRNlmSzKpme7Nb3gMLNdBz3oBVA2kcRahTogOQQ4kCjlXecNl2k9fy/pw5QcQr843eyN+VVr0acWr/EvrmAa2Ok6GnG1HXVdS1les4Oo2aZ5ToN+VZn91Gx7xB8Jfa+gPf+NDXvw8AnuIAFUl1xw4YwiWnwfeAMwc8mYIiQo+xtX0Z2NsIkqVKwLu4idmB9Q3J3G412H0naEu1pD/IW684LdGqcYX06FWdqmMKT+KMmb3QDCpGaA+fmReUAm7FINy0gDK6PEOc4e4Ah6u6ggdCzH6/7EbvFLViGVgD/GSakHIJyuih/HbrReBdLd1FIazu5A0wRLKzdx71+9NSa9RiNrEdBxBpaDwcLKdIUyQ6taKOdnuPfEi+Dnx8SbFWYFiCR/1An5M0rXDq8NfLppDa+HBtDaVjZI0rLsf4IwCwzXwPRqH9db3UySRZYdrYrTcLfT7ULsgsAT8mW9SeT2FWfdPVHG67uoCUKgzLzY1QFCjhI4Pm2poqZ6oYIUgR2QQmNgv1lATWKzdJYjHNmXPRymLt2Rn+bYjrDemj/3xtlBjSOXrE3Fq6wdkd6/b2TjDSfSU2en1qiMcO42A9/s+4tD/vOEtgUNSyaox1GZ8njtJqbitdvqN941NWilpcZDlfyfD27dPuwX4pG3RP11ON9GIUADUV9f7BQyj3vpC3u9ouX3AJYbcelbLUBQDD5PBgrrDxWJGW7BAQ5IL+BfUlYWyYcWuYbTKRTsJSlLC/+BkJLPZgi/rmjZKoJodE+nionqw4LEIE0ovaxv6CQqGOFo7GxU/zSxktFNA52e3dxguQCvKzyGkgeeYHi698yWwfGvHgLkkVaX/GcY72tntEmMqTJRJurqPcTS2S+xL/UNnNma6eoCHuPuGEv3yMQcaYwAJhJ60bLE1wD49fpHnNLX7sZfjzA1zvWQ/i3jPakZgEb5nqNOoG57396vLNJDgHM7n7pvcDFz/Q6qpDhbqrYJIw0gVBNthAZraWeW9yHE+mYs6n4j1YC8i/OEXK2gA8/MG+X0dGT1CRfp4m+kpw8IfJom2A0fS2NlA7FaqTHOwOgu+AlCOeuOTFcTKMj6zZ13HlGDgIQeUiE3dJ4pWH2MKk9B3qyRRVEEq57x9cDlWcsk/M5ouQ+Zyg5SIjI6Q3Z0wvr+Ny4rilsVaGzOg0MIu1y+ZYOtppH7MhyzGCLUKDK/MJ26KNfcshatvXW4xTWJJnAfpPdr8e/KcBKwGz+RZZZPi8a9iJXFkCUT6A2xbsa4xxnymAT88KFzXwY8apu3Bh5JmXxATDySeLEHbqFm6G3hQ3/WKr3YQq93/Rz8Tpv+xV0kWVhCRedWoszITwaMPFvdEJyvfnrM2c3YvUmN2LBQtiOdjC7NfodZQIsO/8RQ+m2NK5178iuSXUiGAGhW9HrTFZpBkwTBWwNtUvmT3/vhkcNuBmWDWeT5cf1EcT8pDVpysNqcNl1EeRT3dDyCBa2j3bE5GsQjJwULunaAD8vJaIweWf1/N+uxcGg0K47NVOjB1+AsXHVMfm+JZOE+BHeXcNMu75jL0aSCvWzyzDrf/CxYFV9WbUUXk9UOzVqv5bJwq0DNuiG9ficcDTOKEGN+vBy/I2WSN+mQKfT5MDxmjo2M6fbPLDFcpib/HBZt2B+hLqTcAstqW8BBHe5oK3GzM4nnJc+qX+yDpzG4fBg4od3mLPptPsWJF1WpQM57iO7dFquaj1YoyJVPXkfqSiXELyB4J1Va6Nd3lw0SmzoGvXj+8dGQNAVvrz9RkeZmdhYeIOOFgmrRaQMMoMojEJpO0944/st43yBZFgF+Z/E2jJxdQuq9rHoV746QcZ3YL6WMnsU4K6W8PphT3ojemPefwDdq3rsYoLrTVN6tUe0GEAbMfcnSWM9605wfU9k3VttEhVwj4byW9zSqbjNzwbY7+sbWUSRkk4s4f8ZqIp/+VINCHcUVh0imjKcE3a9NMiLo+L/23pwtS4Xo9LSHVy7hOYMinvsB7DvZgNgc/WNlcop5sMoZLHHB06r+K5x9RJi2Y9/R22dXYE9xrXooYhZ3VMEgEP2EQNWlibBpIaE7ImIekEDs85RGZ234HH1l/DmjCzhzmGyi1EnXuLsCX9aO3FW91vUP7XTV9jKwy6VU8TOqz79fmY1z5hHvVm06Fhfi9/j1ioulTqft/4XuecA3ar/RGGNxN2wVgu8D1PZ/XLQwpEp09ETqCmS1aXGZx5VjUz0ya7Iek+GtPk+ctcVqG7bnPyzA1UgbL7U9aSj4iu1ucyllieUxcjyhFt0MZP7/g0hlknob9D5BTdtKbGppgXXTJZwYQ/l13cnE22qxMAGX/Ky6Gx6TPPxVbfjMiKxpJQcNQVTrsA4P49CzrZu24sSNdLC77Jzr5obrDy8K/3tOcoDlB8+RErbHBfN2G8CgZv0I+FaE+5l+Yhqxzrxatk4YWZIvCRr8AJkre6der5FL+k7GjlOA8AoicIIXAPJ2mD+Q5upEPP+Q9l3YaGPTBJqHN/fbaVJL61OughgpTeIR2QlmZ/IXCIJLImf7S0Y9/xirefisOnJuOzIUqQ45fSb9uddreyvGMaYTp3Eo5qWYHACmRqzjGn+uINmRkrE35DmAEFYQpBKYIeMkjP5z6ylTmZFS30JpsjiRraw3qRpHIe3LVQzFgBbI5hYTeSI2ZYvOJNRQsAiDCblHqg456RPghlSzGwYIT/aHIxTCd1VW/A9XUU1AY9D933IN4B+Hg9QMi3JGsdfmHQs8uaRYrM+zJVr59MSwf47p/hleWxQep6EA/lA5V27NqgaishjyjU0TL1JlLBlqBWwDPYcDoLF8zKXGV6MdTjnq+crhSVL2tt80FBdr+cs6/m2ogmrPBe5W55OGThavP4nWAh/kBpO4CIVr+Sv5u2HmBX0WysYSeMRl+J+NXym3SmreZHGLbSWSSiWK1xaRatoY+K1fRwSVPgKRHRUX8sLNb+Lw8FXPFboyWGZC+pxEDNSj7IpuE42mUno8cY2rPmhLjQmzGJk4qYt8reccYMHCPgB0E2xLR42NvzG3EkbaxnkeDSAxFl9QPgbyun0KqaJrHX5w8epsW6sxsIRXMdcMwOC0rg35aWuOYLLEeygzpi4E3L/bevb/pbmrPi/3iqXquGfRZmwLdMqVYG6FurcZpRiHc8r5bcGqFuoUjg9Zl2IZA6fK8kuN0R7ssgg9v92Kd6f3+/CC1pA3rRcO73wVlFyWGvj8XmB8JnsVS+Fxa2eFcX7p8uTEvL5zp7gODn+rFJQhFczCAIo1XpeElm6X02AAAKQU+KhLDpnEfo/ERIbj6PpcQTL/Dd89Judefaiiq4KPS4p85jeuU+c9CZdf0uwSujLJiPIidZu1kwLuQ93wqdLYF1G0ZfAASstl4Veh0+OYMDxbCkOR+Ic++k9y1XcJd0qr8kBB2Z9D2d4A7Bbz7zVv+J//LKtkHPToPS4to05R5dvfoAE7Vw91jT9ZZHwzdz0sJUzjzF1LBS5hZhCd8GyhYMuyA3OD1Xql1Zo7/lCA9CKtZjfKG/oixILBAg4waNCjMj8QpSx1b4I7Q7WZlmVJ3jaIat+DdUjsNuil03IAXB2gkAytw8ngDaxo6cgu5J0h9OXRiB78tpeH1S3jOIuOBuVLsO6GZCzbvBGJNu07Wl9QNtPnuJfejlhfC4HftZSgHJdi2TRhBXk/cfDNtk5j6VY6/RqS6jpQjDpJqYUEk9p+wXcFc0aJ2bpwCDbiiagH+0u5f/zo9bTLQ5d+/ihaeVy2ispqu1z+s95pldio+IjKp+G4S/tluF0232i9f/1LAE7CFmrZSx4gUGTF8F9t2HWDlGO3bX3NL2uVJbVAlJ+xVUalJN9jUbclDvzq1xFdBcrCw5vnV+o7KAeaWCuIZiwMArkqxiXq1QFF+L033AUWnIyEX2wTiWC+1lQCq11eVvmVz+woMjlvOcd4z1akYY0rCwzNBp6pzmXwFNXmCVjWCZKhRSf100wSrIkEzaeOC9W+k90TV9PGl+PRa76aO/h1WEQzDSr+kd9KdR0itwIiBiJczoUTcRUtyO5hNM4uA3BaCptl6wQz6EBuS9KNsqhrfb5HlgS0t+eMeqMAccp3P667JxM8XBbdDmHaad6HIiC6xewkXhnT191xB3CQoR4OUPmHZD7xUNZJgbQS9J8vu9k6pGi7j5WTUEd7aYbGehw0b+ccx1cWi30GP1fTuX+r4DkT6dB5VdDdV6fakJ/m8UErBJkLRS2z1CcrI12ON43SEk7eNaJsXAAGW5ODsbtl/GpvSzmWRClXEbUNH0NcVDWRZ0CGveRX8CjBHIwf8ssXbMHBolGWdF3nD0Dy/vDNID8g8ni+owtcDXg+PyjXFyNZBq+CY/7puEWPNKZfF93s5JVWWOlXxB/wAkJe9v7SLyJ/IPuvEVHjYHLIOvEj0Ln0Ozx3wAmj4kqS53i5fF8UUf3WxMYDA1ZacdoNDDT1beQM6VmKiJnnXGzDLmDlUfW0z/1l8zB40VYU1JJImlmQapNJ7XFZsuSKIuFy7CPdS2jv8PhZ8DCOqvlfahd+Yn5BL1iu0KWFY7duTspikrIh9kiOn7ypoYoHx+8nE+q1xu7Fdulo03+R+nRnCOhzyD1bVhJml0oECBM5IW8pjJhq1ixpzWN1aBRyP8Oq18Z1eUFImw04JrODIrV7kL3ER+ZD59XDPR0stkazwSAziid2YYnG3eHoCPbcg2cG6QZCE7vvKZfPILYmjYVh9bstoFBrhsn6qgYmXu75N8kMgOv5d+EDnBro2yFSMiLUbt9lZhByPu6fanT2bP6LXH1KsOOfFcJg+exd9X3ya6+GMq5OvFPjsyC7IcEzO8qGxKh4555mcv//Lsdj+QTvSSrTg4FY8TKbXRr9M9pM5Mqk6RFWAtLqcH1DirOPSmyQ410/riHdsXbJhD6AcVSFCWPRSbxZrIxrtOBGxXgFGVlkh54bUFGZk4sKwfJzG+R+O/LTBpTfuPfUC+xTwhres0GLATdFCNhiiwFqib+so1j+metH46LsstCEhGqAEMwgtfPZwvZyJwNJq5ocm0vrV7sSKggMPvSGlHYitg+F2mat5L7xuvtar4GSX4YV+bLeLG38lrVmhe2X26FOPoFdfVDYMbrH1y9lK4OPL4551eABcZOTV+XzQnsvmQd9J7oeuJb7bL9JrXx8+nElZGRAD+2ZsFnhw1gI3i+vzGg9KZN3ZY92xrwupDTajNwT6Dby739HTUgpiHKNy86Mh2Qpf7NZ0lVppvjIYezjT6kUi6niHrbDCmrhYBfl6WVXn/8RD5PPuQajVKMempTVa367nI0EBzzqMpe7boMWXD5kzEBjFNHohoimgQhTkbNx8QvKeKhRIAACz68PbI1KCQw8WLzF8Bea6+PQgtBk1gMPHf+L7jRtudBy7oozBiAXTg3ns43adhSGX5dGQQ1iSeCBv3p16/9cw900q+9LE5UWqaDRt3b21I9C9V1+UeTLW4khLzTYqFxXwlcWa4iKm20n2RxCfdF+Ao1pmyduRAf4FfxaODiaXJs6TiaamhwNXlf/3rTEO427UgjsRdilgRbqH2HO3WwPuobAryXpW703VMwUeSNV45g3ZgQQJTujkwMyxe5rofHWdxn8Pea0cmhrGJ7/D1sdX0Qt0Ryb6JLE5p+jLO9B3RZ+3FTK0Asre7VQVa8JDn5H1xEi9ki5r9Twhe0oygi/xGBQ44wCXvECvx4PQ8habJptmxkwIsabZeXinQ0qb56qSzzuxxgrr7lIDP30Kt+xRxsaRt4qRNBTf1Nr3H0H3aihsBD+W5j2F/wJH56TicYVPS1jaX4cnXWlp4x4srhyWNUsXY+Z9N96NUyzg9PNZuZV3Fk6bwQTliF5OBp4olEanbWCBbLD0yN2BQCP61M2ae2f8Dqdb+BCzuBfECGpFoehbOZ+OyWtHdnUzvSgHtDpM0yqP8UmwUKxY7mS/mEncDpDoY/m4DiuMhIMJsp3irRxn+J/EDrdXB5LedfMEwx3oa0Nmn2TwD5yjczVScWTYpEpU7QlHMZ6sPtmCCkIVGJgG6k3jqNbpyXc7M86Vtehn1AS7V61Ag56oTa3+Ja7HSH7a9eKLht9mwGZILwylOyf2CWHill9PljOAtjZL83iGf8+bFDDz7Gbtv0WqXD/V5bWVu/at2jPzthpuir8z1h3/MOKONABqhG8i6IlcuyvYGviC6BbTFDoCFsDd3viecXL64N9Me/AbAxpwlFyZC7TVNBPo7/QYsJzPdC5IAyy2Arkpnlmgk8MAmPLxHpdgkCYQxToaiIWo9UF/RIV6VZPilIWx/VSoTBsarTD6ZZtoQm8wdzifNckVpd1K1GPiNQ+gUVQ5JJUC4dmba+x69aCJXeIRJvcN4bfyQ1Q0Ap+j9g6F+lCW2LnPSbBPKp2RHAx3Z3B9XPFpJiFT2r5jOeab/DT+gBRW6PFwBuhiRLm+xFqzOezbr6waNiNNGvI+elpaL0fe1i+O0o98gRgA3bNgOh0XvYORBCcjQ22qsW6YjguT7N0rueb+1ZVYy22n+RCp4oBGIrJs4le0Zx4NvHWL1Ahpr/oDqKY0Ovp35joWJB7ajhwiG0LkNB1wX40vecLM7P6EJ0wgM2c5M1PxvzIujTovh0xFHK3We/Tg2ls4bMuwtxJ+t5+QdugR6c5UImkkRSEeU3ZqDsnwhv8I0bH9T+bn0TuExkrruhVBmLZ+jPhmoElHWzkjoNRJonJJmXP+w2HSeT9D1gmEMwk9XhCJ+AWA5f4BEsZ+fZeZjtm4DTkTbP+118+/6htumNxoyRzfq7O2p/qFQ1c6bRjN4G/hZuPOtzBp1d6OM7KIcbm9VsIZpDatQIgGBoIM8Nk/C3wBlqRofgfc8A+dPURak+AUZDy3c0YY/IaMiCFwqPM5rlhdXQT6i1LjcJljFSnzKvmY7jmvgvBe73hPGoIl6oabj3p+5k9lzQq/IKKkSXFVgSt4Z7oqi2sWMcioZHoIP1641IWouB1IQGubleN3KGR1/G+MhAQsCZFqdVwE2X23oEXVgwoGUEvMa99L9aqhuUam7FvMCMfCQDHyyZdM0xl1LGEFRK+SFjg3SodVc5uG2umAzfxsM0HjI+9dVxl05rnWL/bOKGbmnAxousQGA93COdjJc+Q740aw3QYoktu97AOGlbRTntxrPs3SlhK1dJkW0bk52C7e016BGg0+B5kHoAXbojGlBrrqe9Ahq5edCPVngVNlqkXmjc7dVEHRFJY4/FZhkXqZikTtNvGoV0Sg4rPZ9z+4lCyw9T/SmjVD7jHfqJAecQv3LLeZK3xAJ+jKYBpjuWI+F7mShQOIUaYQXK03jOwvW6+6+e7bwUozKOGbaz1IEZBtIPZIVFeXSJ5L4vjWQ5Iufrv+UVSdw7PHYucb0UOqqgeH9UpCfkfij89t3MVNqqOmh6TC/Yzx4SnQU195sXJZ/N/oIGaAhb0RSNZoYydydAfI6v9xUl87FSb5X4P7NxSrk+6x8mcDKtsTl68dXiteP4OyAMfb3Zpko5IDdNre7kNn0v/OPfZB5e/YwjCjyO1tclvr86Yzls4qFPiX1yMQnFK7kQwgSI4wOHhWNWtqMcSYpJDnQSuuhDE7h6setlXUU5XA1hCzuZGxLgdYpb2PnF1+C2VI/ROBrzPQhFAaR9/17NIZ1Rbehsz5TdWGx019e+80Sr6oCByod3CLloIHnAo6z+RYmgjNKbieGRD9aBNNXYJwS0+Izp8zzTi8kDi6ng+ZvdpIC75FFlWqnut4ryhvdNGF9YfL8dsAEufUFyeA55+P9TYwP9dpfqYUpBCv7vW07WQiJolBAN1P49xxVrku7aucaxieZG2nJ0kM/jwVQ9E0CKQeOCYOVSlgpSpQNknOVGdFOdeeeK41qP3RjMXKEXou/TlWf7jFpO3iUpKkG0duWGxN6Ja0YL9by1Aj9Ul6kj9cPAaVLpAyomRnxrXcjVrvdaKHGSNaVZfbCpp9WpDgs03S9ScgBreY7mfh2CPDFFC/A14IuH19CuZjv+xMapxI3Sl/IqaJ5t3JVMDF4gbmg7gIW7nM/i2rZJ1I7dQ+DjK4Y+ozOFA3zrqRZuOURR1jBvxckCnvJ802/1s8OHYotQtfSn82fIbf8r4nNHbSocBvtRkNSQRoaMJ1AWWQufvqJQV0pNS3XjGig6uie4uqwseEWVGX6vipW5pSY8sH9/eNgJSB409rF+m41G5mQp2U+bSfe5RQLpGk4IsXyRq4PIlZ5uvepG1si57Yc9x9LUasfNPGntxCdDZmMlGUxRIG/yh/EsmQ165FysUCX/M53s5wXwcg6p9COKzfjvIHxr+5LMuT+iK9vzt/Jplr2Juaoov/T/AvANeWZ+6Qk5CrNQ1Rlcyw6IR9Zbk/XjL8qaVi/67xE4+wEBxJqbWdLanrSqQJIQOlx05Ekj/Cq3/NV2WNUs8d4VK7g040K6muIXonHCJ+ud8BMD64uQ5xMfvntkb0/DrIBuOu1FkX7dU7StGl7xPK1h9/OchWUjHPKHoLI7Z8MRDj+OIyggP9ZHe3tLc0CK1xa3fy+n04I/Ox0kSquNyoZ8zldQ4mI4yOoy/AfjN2wsEZcf9KM9GdmAxNPgY3EWKp/PNHZck+OF4HUv2bVgTjjFfKZ0co/BXACbj6xc9KikyEE/h2W1u1TGnsh/aiHxu68vh8qq8XeZi/Q+wF82c3/LuVJkV/0Vod2SCaLl562wpIDQQOs6FDExgN4jKNuu5VDvFT06NC4GKXphoyz4/lwddVSc99mSt6KIdnYpPZRr47S+VUbNz2DcULiM0CZs+GlaOI+eaYHNkHwWldzn+R4+p4v006uY9+JeMt6hvUn1sSmndGlT+iaYSRYxP+OPFCbHZGjXPk+JUcsD8oKoqGS+tZD4vxhUKCo5cKw0nr32+ntR4xyGLMIZUFPYlC+aBypASgZuNMWo4mA4BzEFKI+aTeJXydKy6QDh+BJia8kmBv28HvrWgPxYp7nAXMQaKoAg90C0YnSPtby1sorA7jISebAqvZ/M5RnqAymWb3pS3/pegbGz1zt3HEH5Ex74r+w8qcBZly899TIZ8UyIpXXOUPEPZxeMCO0zD0l4BHU6R6tPZZxh/ibbqe5PYMxGyQn4wARc4HopOAJHZpP8kvlBAeUSv4rGV1OXelI079MpcPCtBYKJq9pCSbzfliaxm+GDRx3PbdfKjfLI4pk4Dx/al3whQpdFKK6ucn2tdrOEJ8Xt9prNrvmJ/WdM5nVJz5h+YbC3FZJxnKIWyhOiBLZJDxr6C2gY8U+nav0y1nbd4yCKyhmjYUJvqgNzqW8lHpjgAMypGOt/fkTLVu/4dMTUFx+Vte50weuZ2BSuolpJ4MkgX050Dc6r2ahW002znsrJytJAmjvBBJrh9ZiV/1m6eM5dwNNyDVj7ljh1QceKAji9itGaRXq7OXmpzUiaRv5IYDt/jhYw0l2K6bcTT3fHbz5pg+T7pd96aRU03cJ83DMZcGSgBjI9akjPKuwdguPdFXTwoeJgfOe1bzLUB/x7poglWyZFiuy74BQtHRublnuKdF0Cai+QNbTPYw1hSxsKanfE/P1/G6HWNAA46EkC8A2y/KEIg0kXeCdw6w/PI7tfEl1iYccs2X21Ex+apIahwzfsHjgwsKP5BPofIUpSYKUuDK3fZADrpf3lP/76z19j+SmxxYVlvZkSqaGCH6mo4VxG082ph8CJVBm9xHSKRwX4QHjZEwt1Z0t6SXmhTx4ZLS3dW7aVyAIUiOudPPN+XXt648j6/DCpw+eK2Fm8gPY3tys7YjLaKcLPkHDmxLrA9SxrynvgZ3yEjHdYAFBUE8lBBoxwGM4WdopfSOOrk6izCkFqrslmW5FP05qHcUsBpiBj/p/M6qtBWKPa2P4q7AJeO51PDgIQxS9jQO3F1hdqg3S+XMaEJ9fbue+vL+VTQW/xLpk945gEUakr75A8imD/3QNV4+TC8ptwvSeoBo4sB17PxfD+SoYetWq5+/pjcojpl3O902TEeF/yHFBwTTdTGn9AhD4Ycv0auHVw0Y5tTY/GUuPYTtcFN1m33l38HneUWGR7h+k1Tdn+0tMDPdxOlV9ktOyo8LdjOzoIyPIzQ7o+K+4JDrGoODWRis5cyOO6TKcsEfzxrQrfA3n2C/XGrL+XBwDs6ssKoUB1sNFDXeLpOP+HYQ+plKonifp/7mOicJOxMFwoS7Xr3rQkmQfMwFe46xrVuyFwVAZvfzGw/B9dkQ2sk3H9k2caRh/Fo7HyibHIRujg/FS43TLRPed5LEUu4qABvznq/PoNtJBEW3wCS04J2/gRnOhnRAPuHilcFYkPjH9ldxs2vNWu17tD/k3Y244tKepGSxfdI7AcJIRZRnQxzMlhGjQhQbVwqY0+0B3d4KfNexAhp6rq+fAf0NB5TSq4QrBR5UcRxro6dFuuVBPLC8x60y9vvCg0l3izfXYu0fFcuDUIWBvWAhaNBBtS2rPLWYlInvhvGxcOt0CYu6TlPq06MJYoMmtH1fSsdjt6TBTWq/mqMPZ+sWV1VRNA6XQ1hpJGjIPflBsqCEgpk91PlZVYivQmcNlxyTBjzC5VOUbYJfNEWe9kVyqkfNngfrRsG6Pa/aFSzl/xZwkSgSEJ3GIcUxl9r6rglrqT6tQsNyrFgBIHdaRZdUETBmc33wdxmjoX7IoxHwzaGgDQKWAbCpYTRHVVXebyRC/U6XL04O+RqVeUwN84ZogQs+w+ZKYPLJ7z/o1E69VItXuX8Muf3123DyI0eM3TOgmdyPkfbhBjPEDZ0xC0lo1rhw36Uz6brrnVec13rXKTJOoGilcMqAYehFM6Rj83Rwe5M3NKTsK9bgXOOcxpYG1IXpuoEXsyS7YVHQg+CuO3tccjILhymJ0o/zFbCZ7r9elA7zKScIkOG/xJsX0iST2d9qBIJVV9BSNNJxh+UqDogv+mzCABadFV01IAjpSqbAp03o8goZXKnGSCFPX+Tcorh2UtE5vCWUwbF/RVV3C4bumWq2GIuT3rKKTeawRSXQp3aEuDpjizxMIDnnOwVrViTxuNX5q/QSqZuOsrlgnFhnW+sEcs4i7jZbBBIbO/POCmgNYARelBZ1YEg9kMvhk3Zq3XFLsPAU5iSM3J0ptkUsyfZzx+AkQogrHenFJZKbYYPFegvSt90ra9CzOJAEA5Fac0adDcnMhA4B5gDoUAMLlkgyz1J2/GJISjcAcHRguazhnCLqXlmyYWnxIIETfXii2DOIIx89dpMKYVHD+TWTzqQ98XhJ4U6Mku3wAGCNLLGwBrW27V/jYyoMYvjrt0VYpNE4G+bv+cOQD/SpCtaZPXihSF84CT4WVUvkIMWTbCEMpvutr2MhsgUahgJnnH6fROcYkyLtfHzi4bJjxybJHuFERUZCkAkLDkYnk5VdEX5L8Of5GQ6KLLQUpNMomxSKGHM5dMhSWH+O8fnMPWGqPMnAI8QBex+Nl7Y/hw3QV7IKPWSGp9pEwkAM0u7nOy5QOKivIhrhMbgHEzRIdXt1Rb4gvv1btDL6g1B93KVqXPLPPcZNZvicAtQzbCGJcWxFsW5WiQihcibHld1kqgFq2cN2voRgDaykw8mxpowAa7+Cox3JUdIo0FH3rah+m+15VaWiPt1Fkk0Hmn3Rfa53NS6HsBwsoi0aAFhtAxe12v7msHZbRJ7Tnz+ZXM8PdilRO3Yh2zViJ7PWZI5fflIgJ1HDU7t6BvsLWYwGLNjKw5OcIIDOEBHJDzU0oI5A9Q7NhKPPLT4HJdlS8AwrWqUD1iliTlpVgF0XbWIMjmtjn8l9fAlIZfLMfitaR7VHzk8I+mJx8pFpzlkIrdBp2j1UU77s88yta1j8uezOqgEAh22hoefuyRKfUiHuGk/RwRSKGPqHoGCi4M0DoT43XHApmPcnIhdkpq34f8FHe3GcQo1ZTVwc8tRBrZu+m66pL1tFj76xdBoa8YAsjSFmeNmbssMbfhyrONIJFkUjU6YsCSA4uxzbfWwV24khckqvPkTC24iudV/Gi+bZAwPcgyMONGjSFOY1aO2EOLsjEgl93LXOPgUnyl/76nM0ohQdO8/ApOX7Fa8RSc49jxOsh+/7onEcWWgwZNGbYTEPcxknymIAWISMqouCvJXx3daUmihasEtx5/bmTQAG5//8QpayN85aagZCheih0MEoAnctY4cPgbvBEETVG/CPtSZSCwS8gPxQfE912Ph6FgmB49oUpXLqqAcDiyruUJ2hZB7LI7HlGj7u5mZpO5TCWlXkZgNgTJdAAA',
    'portal-palace': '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',
    'room-ultra': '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',
    'room-rl': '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',
    'room-bundes': 'UklGRlh8AABXRUJQVlA4IEx8AADQ9QGdASpsAlwBPslUoUwnpKMqrxV8wVAZCWVh2Xf3fYYVdX6Y7epByca+MhTDWyLFHETbNzCMN9jOp7eYHMA9AKef4wfsX1AYoKrDMfLv17/5mv71///0R4jNuqXrsfw/pzLwdkLtcvNPeo0fsm9qnx29Yva/+wf5HoHedfVMh4dwKCOuB1sMgXy08L/8V/6vYI/qv+45i37J/5v3p+Bj+x/8RCaLYPpt1f+2+wcKsVl3Reqs13KbcpJXM4kGcL9E7yoNyT3J2PmSPNt0WlHQcjlD68p3QKgjSf5e9Psrhg7fDwK0BaTm06h6+hJnAju69j1Rdl9CROdrELLDsAT3dhFmKZeNPyyoFgvvUk9dR5A4VDqL8QM9glx2V12Gek9UTZjHjczerw65Wp1cO0PDRjZQB1D5b9mg6Sybo83MHjO+HrjO3OvWAdSesFYN+CNk1hakpzv/jPXP9VUqL3AZgHCaC/e47r0Hnb83xT0sf+gUQY2T5sBcGNgKo6RsDfHzRUHulZGHUcVHa5SEgDricJKxZ1ybi+wtu5Ky73me738YxiUXclxJEEF02MeHRrm3NxZXD5BTjcgjnyF9w1viBhMRFQUxSJEadRw/o28xpZN3nEGx6JEtU9cNwy5+uiTbj1H7GNCC8FGfN2qA2Fr8hW0jJrEgwQwTp96bLXC1v+yXL4zAHC9+cXZvzHOQIt6+UX0hvgfMwcv2tbqQcCCRLsnsA15QD/7kUKbop1xIji1E4aI83Wnsx8N2CFOjCMDS1GmfFnTcU2a0s5u7esEZAfDAaSsjbMUfQBWPyKDRLSX0zaVKxH4Z0p1oqVoxC1ZLPE/dvnAzolhDm2wsdH1RCzq8cOOHsEwrT33RCJrRnHyQs2gGMJptLC0qRzuxkP9w6V5redkRx8B47e9BE+F40SwRtRoUzfKxejozLuzJxFfYSIfkPswfyhsQcrsmtyKMHDmOXB9+GmHY29qqDxW5yHB7FY9YuExLh1sCDFRKoL/BkFGb9IAA0tDVXoInh3WY3A4TmpgXQyJL9ulVJkTIi85E2y+8EUDRfemEhSj6b0UhSlBbaysB+io760+d9EHTaXqnaOggfW8cBZw0IMsIoDWxdVPJZf+xwcUYfvmgTienmwFk6eBK5dO5ACqDwbNxg8iL5wE4iTp99uHz4ilzPSrOD8AcoxD/hjvwTpDiu7qMLOvSvUs+w2bBjjMbBLbwIYI8jRjPDq8AeFsX2U+nggZAsDC1/ouGOL+kZr6NyrKyKS2DWlM2MwWaCROSA9bDcFyJW7wCvSrvYmYWLtO+6MxwBjDF8qrUHbRm15iIZ+M4BPb8hxEC39dey6+x/uBNT51GoePti2SOXs5AhhLKbHnid3tTT45DfnOAjXxRJ1cegowj7bGXKWCtx3HVHh3egkutMF6Qchv3qmgX5PKbmV42gpjNscJTaW0lr43uqHBK62/yr1fjMYTzyl4zriPa4Vv4kJpQojsqJ22l0fRAoD4eBga7c9KACW7BO6RfyS/+OVbs6+A5giCBz8FQYuCFjZwW5nusemkVUpMDTJdQV6BZcXAdPFkBPnCoFwhHH9l7k9imsj0rDTyGvUZl3FyRt2f5ezt8fIMoSGKbpOYR0QQ2EMe98YAx+8GSqEADBeDxszLGkbzDoiBh1xmz8jnev36myT5glPLieQH29UMTDI75mAq1QG7Y8L8b4JO2v5Elxx+lhRMbBnCI/BRrfqtRPioffLx7h4CZiZchzx0FjBI23vPBsyZ6g+xTukZQtySQ036TxeExguSsXY6ISQBA+Kcpw86IvNhlA5ZK3GB5rRPG2mgTzsGhMU1LSzE8SChp8p5HRfIhad9gJlUJ3MAnc5x8fdq2NkB1jMnNAaIrqWMFoN2wNoKwg3YZ2BUXeIBKRNnS74RcQ70wkWgL8dT1wyoekWiR2k1Yc9bks7foK6QjnVkXc+1bhApbvwHXTIn9dlTraQeB8t9TOKXeogED/DsfjuUj5KQDQiK/npN9JP4Ir09gXtOeWZ5TkXeaAI16cwP+cxzg3tEGhrYEQhxZBfdbrTY/BSQ3dMNOhzjcM39ZIcJu82xoxlzSlxdkgEkroJ+MfXSbtyISuA7RZK91Cv6zMAtQ6HCLFCmw9ZrZ2cMUBCEPtTHYaSSa0qV37T31018AgvjbjwiK7Imwh5EHd8NkF0uiWtyg1D+UIQqtFpU6BcuWreM6NoXjIL783HekuTWlydm1fzWivsEATmZ7jkVsKkXl6AN89cTC9A653ydtA9JWmzrsrrBUh/IkdjqodiUkJ2MKwHFQ7LlLDeMLPvsfTSLUvKT0O3P4d23WgolVpfyLcU+MiP106IREoW3FgNAybwPwVeosbYxD5FQKjRUrkHldJh5tWE0+JTaSQJUtemPiMmJBJpWIuRtq7giDUunfkkxBZUC2JMl1gKjX4/Eum856xaXl8fA8T5JeygHcAdPXehfFeM7Au7QmcBv5Tklcc28dRGIxn0ER0l1eZ+MBEIIMXaSM45GgB7Bw6511OOtr2shWnv8uYObUDR5edT1V3H8J/dpoeCrU3ydjvoZwnltGZktbrJD3hHNaBqeSnxveT6GugAjONx093dn4jp4ck/8pMeWT0PLI3UtEI3moIjuHXNRtZ8oyh7P3VrbFrTaHFl3QjB/xdr6CWqXMdthcrRF/OpWrHMyoHQaqJgFt82al8z66acJT+UE3zLceJaMg4Fn3UUhfmR1KvLagl/+1Neu5uLwx9bYU2qjNmnrPKVJJWCqme0zV2omqhnsbnBLRfZTmPigEcZZZbQ/M0jS+eR/bxMxOzKFCaSHh2mj/3FquJv4p1JiYLQ51/hq98PaQNojhv+9yjJO6KXY57JkzEbWcGN7oglHIr/g5W6Vjva6tTTZ4Sq7jeUEocC60bj6xYrEYobdsloIStpkdhZ6HPouNUQkfOh+u9Y3OWIeKKsyQtiLGq3R6/koqhGAE6yra+DL2T8JEh8ueZdAXZ3aUD2YQYy6TTZMeklYGwitZ1Cm3/Baz8EdHLaHLBB7nWHi4f5SxfURCttdSjCtu9jVuCcgTGj5fmFhhHOxn6GW2Q1Z7B9LUFrj1aD34w2IHNACUP1rZXDSY9U6XmgpvOUAW/5hIZKGrhW5Begkz5MiWFCmNfwNz4EZE+q/IropsbU+ft2rdC8RRkeWREiszlP8LH6ZLYjFuTr53fCaSIi2al+rVAnH6Wux/ZhtG2HRpDU+zz0USJGVfu0IMTxplrnoI1prKxzr163bPZJicBxkx0o9HHsoRFuez9nGqKpIft2TmndRm4D3g914jaz/2x+Gc6Y6s9NGwlkaUd0bCRjlmuaY0Bi5G3xFZUkqYbQIRkUV5NHiZ4pEN4jy3utPml1jSVy1MI1WbTGayh0kE82EGK2bjGn2S7NEmvDPc2japD2hr+6Id4q4Oj/KAveVQEpGOxwfnSle+NboH8mIKTFX8DscT4HSo+rA/VMR+HCwUgf31NiZ0hP4yBzW46OjI4JCJt8lAAXt8OfYr3TK5wBk6FP545RlVAGFwV2hCQsnz5WPKNRl4Np23SD58L+l63NenmaFYT57Y2UclXeUf23g/Yn7aI6gYf3rrlPKrtdow8h7eEwBmYG3yIHe2Htr5XhelDUMCaVEDe8cIYkzu7r7NswaLllPy4AwIQEt0kWTDtgP47vi5xNcwViVRFFPJs2vv1vKYB3qJ6koUIyhONGBnFzCnd+soTEkJy+EWV/V9NtXaouknakVgi5N4A09+56DP7gnwif6/QoMVhLUcAvU8CLbfvbROJBh11A+wRpHJ2hNAR0TKHfDw4xBvz0JJsNyF4E0znuZTTPnzHlxTrEEsG8I3aEG9nbJ/F1uTrkvUsfw8DeHZU+kz+SHbjRR4C1eY4S1vxkUoyQq6fDZCH1iJTIc55yExZ9X8tK4l+rVzN3b+hKihdgl+BihYa78vFQ0I5kNr/lN3Y/RDjCzVp5MLnwOc5b1H7jvqt5YwnEX7bAyUO4xWigPLo138gxfjRsbBGSdtazKQ/9CXHDfqJjVLxLIfBjWZCp3h/poowxEALfmzYX8hvxVdedP1jQpUSdUhsqfY46Ddw+uI2W70Jxzb6uzfdFr0uwZYSt1hRnjFY1yxptcoecBDtaoX7FuE9oUOHZLGlHC05FVSENMGAWc/Y/sVRB/1fB7J7yu9yEawcatMSx8ilPQ+cldyVX87g9Nw7ZJDRmECvCXI/lujQ2NOhMJQeNF571N8bXG+29CyvsuOn3iykfqX97k69TYr4Jcx9i2TPvsYDcA3xQMhJs6VyzPnY80/R86u6xsTTmxJVRk4HXXrWWcXIPhSppQ/Rc3qRykxFgwAOMqdoFHx0s52N1Yd4S1cmdU7DePy7yOjMt9WbcKzIw+QC8EvZg5wh4Oi6kWZTJeiuLq5oxI9Lp+Xy58zNulrK/SRDw+1ftZaQd/1Q1YFE0kXAAprWwWS7L5Ne4eaGy+R2g+8C6uRqCEubWih47NC+VBFNvATnpwLhClezKxblnypq2RMG3UQAec8rrBJwj02eBSaxWNIZBGp3id9pOU2q92PdWbte788kVFmhYfBxpXg8s1pPGwqak4V/cGThJ6SGyaM0AsEBdjQ+xbXZXWDSo1nu0aE7h+kpGK5CopF749Fvl2dqI7/9FXlD6qLMTtXU3/tV3KbtMfkGYQ3dsTwrmBdk2nrkv4QkKLLnzQ/VlJLxdW5tfzBlc8jtbRibFEvEnxkUDZoh9IYDgxmt7y/HY8ttMrcfGG+pCbsY9mvWtW+EQrz6Rb9r6tKdj/GvuZPxx2h+p2OzKV8QLnX2k8Xq2Sv3wgamSc2cAUmWLxoAxL5o7ng/KLecFE+q5C7/d60ONmKEB8H0+j2uc3VCsVPgUPRDDM6hnnktk5Ls15KTZ/S3DCuYWe16Cb+zIejeURlc3fhWexIUewjLb/3DpT1M70LlmJdDdpAdxXla3jheghXcva7jX3NQf3lrs7myn4S9ChasOHYnwQHzzH5V1JB4oadyqooL+sRDMBySldytiG9BAO8/21RY4V4BbBMS3lDyNEnu9iaKDABOKN4Ln0dEp+9WaN29EiIzzSg3JXVx9A2kCdzDEme8d1MIZCp969DrjEXpMOmeBN93wSfMncd8opCuNh5JTOfzT/3gH9w5J81wSsNEkNPDrEMpxF43I/i03SoQ4ILEmOsi7G0Alq6MoepStaF13tV/KYfoo78gfHI6c/ikRuD3CXccxnpfd2u/HlWGWzIOmK8Ka3nOHhhufwPPBrTPtIIyTHp09st6wUbtE2EzW6B+a2JpC3u3GFtGqLM+ZIT+iZhIOqa94TTSUIieFMnnesPhi4wBtnM5wzZ6nWkmGo/LVTP6AAA/eqTAvPHLjMG3mt6iAWC3DluY6VoyfAc6LKpB7vj89FN5m2dejVsG3Ah+Wu+8F1XF7wlJmS/OOHKw0Rj/CxzqrIKsZ0/69K1/ICbU5s45BsW2yuKQGvhoaEH5TaxLV+32VkLNfZKN8YWB8ynHxJDG8iAyQP+XDH1l4nvK3MpTKoHfPwA7xWkDi4QfAvWWFFSnZcJckhwLKKX97eTkg1qlfE/J9BBsQlm1CInDuTYs7f+I81pD9cWIBI66MGFgGZzt8/7tWiKvkx2G33Z4+0n5dIZkIVf+7qyde1p5Uq6HyesVnWhwUpHAg/+lbdm09RsoNuFncvhDkGZePbAaKpkJUlmh9jli2ulKW5wfLCs0r7ARNDw9N6g/ONiXsKP7scVcp2MuNWt6dIRQNls5RwjzJFbIdR9siKE5XtD8pZYnE6NAte6R5o2otcwa8k0C/DFnRnSn+yhSK8AGkVpNuCh9aQvKghfF/Ym0sARnjX8Bp/m6fiQn/EPao1XlUDYxawLfy/fVeKWe36SUBKmgpVO7uDOg3YqaZaNd8pn8dBs0VJRKsQEqJDtqpsXMzIAoBVlHKpAtWoB1s7Tnjur9SHu0sFP/piiePQxRxCJojeQII9lQ9G40JYqbveuFokIeFbEbqicn+D2GJxYpe9NHN0XrHMs9rcCZUlMHnhQS2ZwLdbC7KXEGiQRGii5g+YYEpl+G0jdTVonH3spG6RldbTbqYMAjt6lW2gDP8+SkbGO93/62AwIgsEhdCp0NfYYidceP+Pghv+8xH8Y99HY8Kcv3Ndob96mqEM2W4VGY5wf/CSdkBkEUIRxMX2WULNXAxP17ICv6WHmativPHgImJRDgtQPs8CYsf5/JKjxRi3uH6JIczpGgRqz8+yodIHjtKm+8UB+a6QkOQ7oYN0wNGDd+ATFVxbXOI/Tx7YD7igjwR/zU3fEPrN41zsyP/C/MxHA/ZBqmlJ5dG2A8UvUz+eN+hcSmObsiTCVcxTj/Hr3K7ZKCqgka570mX2iqOQcyF1bUIFbSi0gHt85RHaHyP5jrZogJNkWSWXWWcurJ6/g0XIv6cx0dYYQgX/r2Dfbxagdl7lPv4hgkFv2iMPP+0RJuyAceT3cJB/gAhcVVvZV6kQsUyrk57Qd2+bCqnmp+ojIYs/vAe2bxDIC/MoPqwV56d0Pjdm9JmePjtd4NKZELg0obJ0E/XkIpaCselrbHGr5r8ukvggoz4AmkIC5Wb2bfZ5NgCzy7z/utSPEVMdAOISvDkEtIEtfoNR7CyCaBGN+R9mbM05MKTPt05oDWr9dQ6c4hYor+aVNMSyPCsXeH2UyHbQZEdE88s0AfzKTs9KaVqOOYDOqjPew6y4KiLShBMQzcTwBCweAJD++3Be6Sd6a2mKBKzD4NI94Ub0Y13w4wb9OG2bO6CYCQbEO5223DVDldRlRrfUDX12NYFpl1yWdgFsdh0+oXth0kCbbviqp173he5kraD6ws2eJ8NwW5nbV+Z2uOXRa4oTUyLT9MR6Z9UYYduJJ6+d/dG4l7E1Jh4BnlI+04wT+2BL1/++g3MQXta1z1vACM3qvsh8oGYfhWBljZGP3MSH4E1+Ah1d4SShjsJGz9TunG1IwQYHN3ZU0jKXQFtJjrDU0mkBDUlgIqACHguueVgDzwbSnaj3m5P5nDz8WBGyPFL/r9+crYnNtv9anWj391zX+bNPWvg/p04ffzBoGflRqRhHURBaGx3wtAZWKMzlF73N6VkVbZpNXVdtdnQorzR7lTF1Pb6aEVfcFw7MtvpNImIWsE71KYexKvffcyrGG+GSiTce28ggEeAECqFcaM47/7baNljdv2+Yv+BeSmfuNje3dtWRRl6H2QCqI3QQ1cYsqoAJ4t5B0IO7kGhYr823poCGngW1PPSA8btZmnqbxi06b9iHBspHfbtPHzvbl9eP49eaVwqyvyGZGZ9TfPaNPFULeoPPisBwgwNTV62ho+VkUDYXvPid8V4knEQ1I1fZT4mRapqOO1fT+Hnn/WtAZegFh7+cWf5u1DlppcSGUc2mwpIA6NuHbBhO9lMQhAE5usHdow94v1Atc+0aYIOq1vsi/UMV5cPGeURBOPugDR1LQchW1ODKdaWsGRycDKnlmJDiKtq40kqxVgQTkANE85J+XOX5E3PBlrJWBzjOigwEZQGnzxwRXmfwaOrR/CLDExORZMEKYF6U7072vUzFw3IRNer7jp4X4bTF3MZwnfdqKcSnaYe7D8u6f0sz6Hj6J4jO7lmvxtllX22dXG0587QmxM28s31ga8PwVlZTzi5i6j7r7UoFQrYmYLRL1YLOOfpLHCMmZ1Wl5AiLc+t6HAntcU0F3cErPZ4EbncBluah0bxeW1+/j+kSZLEZVwV4KVBQSoCoYUIW7BXoSrDYSgdniTzvtlHemoVgCUOCuUlf0mXjMxmZKuzNTznpwpAvxKorzJOB4qLUaKN8fBUwBjbtaIe2wxRnvp7PlAYHPse57j/zxU9yq9bdcp0yptBv276Sg7pZmJxyKy5DwxVqQ89DM5YeNaJRXrTA4523N0HLI4A8F+KOE2HpeqfBnpxslWYaUCTT5j76E2APKZhbjr7sGbWTeZr3r7FnyNmQAIghnuDS0MeI/NPmw5w77I4F2L93dADEQ067z4emj4qrLaF5TiIMuEw48DUQaXPHLwTkXOObQyGqV9M+W9STNJonC6MIrWPUuMwA3HYI8H8LkaToCIo/Cok+zFaYltLxW07IzSJ6ljE7Id6ZAxji80zBY/SOYxoQOGDBxYgqwHeQ6Ntz4aL/I5Ju9WdmxkipWFDIGRhGPs55OpualiWWyhkd/4DzRlnAM/54wdCYpln6mbUESezPtxXmk8J3jvv9YCFVNIXn39DLoo4SVT2aNMXM9HvYBvCvMDJv5RWRu1tdh9eijGABzgQgVwKLdY1x2OEW/qYDVHxYrhCjnYs+BY/WOBFoeogBrWH61oPm4nmqDdExwVId0Lxld3dAGUMpUSsPfD2N8Ga/cSUZiR9RWakwt141DrakglueaVrcSJ1tH6kGbiqZt1vuxMmbpTyse91TqeXxlabW6gJDtK/LJtnwLQ722BMBfN4VH76KOH+DNJcudPPXdlfXayjnkMAfVXb7tqbDTQreD23Nt4V+BfPS1ZGzd6cSXNKEHbzt6e7qE+FETXd9IySDsgcDAB1UPgz+MbX8WFe70JrPVZ2l20tK2b3MzeEbPLZXGagWagqQowkQCaUH5GTfG+M64GhUAx4Fs6/cIk58rEKe3+CKdlaqYMmFKKRCYCbc27OEf07G3dwwgWB2f3pB90k6zeuAAHZDdxL6a9MPs8jVTYsv0sUvOmEptqIExVdDtYwXHRST3uAIG3gjpIyOq/A1v1+Znw3RQihmDvq0xxEoJA5Fc7vYTeyRa6XRbTeNieeQQcL3APV0fnx782mv3Pu7uUgjI7Z3pNGe1NdWufJTVIzZ/1zI9w7q9oHKiD4FZiJj6E0hcIDIcGxq3vhGYoi+peHA57SBRyCWW5nLI1RkyQ0K/+7RZmjC8FPTxCs/SXRgVNBpCg/VfIwDx2JGRgx6W5vxwk6D8Aa7EP+s66dvAqTilhJfMwTEDGXyUWRP2TfMdwcbtXQss3Ym6+6yjY7BaMYfvmMucXU+L9p6MmYjHNjNwqLmoCX3TT3B6b7n1O1nXW4qb6Wrr3ZZAz1b1YJFlJcUdQ5u8Rsh1wcorBV+WnyG6bK8WX/bmKKyo1S1Cmzjai0Gkr+aSCp6oc2VBsQvgOER3r1+gNoJCWLi3lIAiBcxs7Qf4zJT/B7UZ0GEAiH65UJs4ROGMDL3WoaBmCr8v50s56Hum2+G14FixRMmnutVYzkqtAj79bM30N9iBfQadCvVG1j8KQZGN8O5fRRj7FeTCyK+54g2NuQgHclfNpu6aA4vdxEYp1Zs4PolapVF+wk27GLQpj8XwEzbdTyDJIKPxLpF8fgE3NwbuMjYh0jEENL+mlqI9Q/MpWpJuTZxgoEA7fp8jWwcwc7+Mcsa7JFRGkcB4kui+aqoMljb8gzN6qxa99+XPRYYKUv2wdifOA1nfu73mDnUpylRSdXGhdn5dh7N0GjQ2sDyJfXBEmi4QdqnIShT1qMEMhLGLJPDKiuScAQ57hUdxDtyiVij6/bbolQBRUJ13BhxNW9tT/ok3ceaLOy4HypKWdYyKqb8xlV+zMlDqR8L7TltZdRbdM7VpfGnOkkiL8zeUtzWSTmS/tAbXMCcxNBGv5XrF7lfJ/ipF4T1E/vv153kv5xeZ34JjmcAsTp8f0QUoe+XV9xXhjQeMD6RHwig+QSeJ7S8WV1wEVJPV5KGBAPMNAZqJdjtcNG4hC3yemGKWUPVhwcCDDgrnkqAF57m3zou01QbaZtsG4s2HpTBYdjvd3TKLLwaj+2CBSTvuNnfbO9gYHQmKwqBwFtVHFi3ydxR09SeOQPZyEDCr5tsM4mNxqvJZKGJS3S8PysuIFKYBW2lefF623MMg4s3BysSMwd1NXkrpaHwTqtIacgqKilY+ocQCnlSfVOuTNgMgdvB1/tzLEc9Zsu0DwwqEy4roPidSm151RXaFuwnI2xyv9RL14KPknoFyk26MAly+4r0MIuCfU6sET6s26ZAvQBIB7kft6EygveV3BeM4kg9AhJ/syMct5WUCSmwxdWxOYfCq0qkPeRSUXb5u/re7H0eGhMxh63Ftc0wUjlz7OC/iS0H2xfL8pFpi3cXgi8GW39Cx7RQ5S/QoT8E2CEaTJHMf2pUVkO0soBlQ8mfVG8WQ3avW1teHdoLCu7oN1Y1rvU50hImAT8riEQK2zdYQ3TEVIe7RwYYPAfLqXR4yG+UPNdnQ7FCihG0Tqm+MmZRr6A/6E6ASbbskRHZwxPK+fxaZmZRcNDaMmhmUkJTkE4NV+cIrc6MrRSycQwVUEDz/67y4l5TDueN4My6sjXuApSbJpKFPvuWsi/bXpF89Fv9CwbKLy4trrbS3OW1tMEZjk6LLG0l0bCYwhVoUWW07sbeB2zK4D3n5IYSYyQsnPpZCg3HUpitHRHYVkivq72S4QUeqoeO7rRsAr6Ud72bj1oxQLKBLiA5GDjoElMxPCFPzHQ1AdY9m0GuAyq5XWrr1yTAbeSv82FzU3t0BGU+FvaZWd65yGlxLZW9HcvX4EIS7XglJR8jr7XaX9go6M9ebn/o1Q7U82f+XKq6slO3blFZELy8selcPFOZB/NUpVfzHfHLaEj5UOMlOF0jmj4InwGxqahMsPsrafFV2L67TgpsJrjg7E0Irt4ltvtwNcYuSIr2ZmMECGsQ0T8WezUt8+s0tkhqOdn3gVd1hz6U6P8vhw7HZozz0wa7cKUz3fqYv7LrtQqzRc3coWYN5Q1Xf/MGSkVISFXrHcWKKLrdfdNaSqGnLWd2hd6TFMJsSIA34bGHuFB+5bRPtqn4Ge2bYStjXBy+ZdEWc4s4BYQoWzxdgtev8ZfMeTp/GN9Es3kI6xtRqgxgIciSiLLLmxjsFH66ShNVhe+quLlQQt0lrnnHsypmXdPRUIYcGJYy9r6hoqtj9jahC7DPi8Xt3JHvcV3dJ9C48OOuMkzQUXTO3oF0UrG4QV2qRGBHBnSMEhNMRSI9iKe/RJS6dO5RAh7AEQR1ui5R1mZA1d/ZuqtHP3kPO1MLJHoYRsnuonZEkYejt68OmdhWdVtJuUN3yDuc9wqZyTYWumCTTClBXqmgcvH7vR+Z5TSPXXvGoH3YV/foF0wPz+WzmrwXQ4uBdrwI7mieBGYe5tzmYUooJKmL5lRO4OyUYm/O/sJoI8aq4Z2UYXgiiN9Eogzu3vypcnItc6lzAFjKlGoWmIH7PUJqaUIsmkIe48LLw7/+FAWEYcB2Nz461koIuDGNT5zmgKDvLXwUDbPrY3PTRyW3rQNBSP4A+UmBQ/vBUAIpiNaNkNMePQtjl8awIqSMHMBf+L0JSgz/dK+uT9PZwEQ6PfAHfjwmGGc0mZOWp/ZqRAg/CIwUcUV3AFxpBNKbDJb/a2gJl9y4DaDAGlDn008imnczXBCH+ywKZJPXr+xhaYI2x8m/uRwUVPMC60KlEbGlwkhBrmF2KLIJC6z1zNHQNfinF20aut4V1HozqPcczmTJeEBZ5ky7WPqT7I3LU8iPO78gnvpTdjPEb4cVdcueHfbFJhuEpzZbOzSkN7sK58cgdDjq4jEOYcuUqn6jqNqg00hzMIo0FfSIPhDsnFrrNlikbf0Q1Pn0TYJECOVVk7Tz9zj4qnaMHljsVDU//EdH6qEW3HZZLNaAnl/dL4SW/PmoIwLM2rDgL3NdYDSOjvkdScNByUWqHPG49VGrdLNNu30YTbAtTGRuKVmTTthI2QBlDnHZl11JradKoBpVJaxnjtIjJRryp5jose1fnv6uj2HZXpmQ4oYViuHLz9WFIeefJDSP/gniBGfjttXNujyllCeM5Lw6UxOw+LXOQs+250//hQgz0Aa4NPW8+4Sqs6lNvqOS4m7EkeV3GawIroTr5WDYHB3f49aaHAbZ719Qb6kkdKxjab0en+ct5m+Q+oblwSaPIF7By6Cy3QuVt5EwQZcUuBbzcRo9zY16UuMv25KdbO4TYg7esVCfDB6EyBjUKZuw9c5HWVl2tQvjxOY/AEG2g3+RJXUkT9qhZlBc4fS4wl8sYRcZpYrFnys/ckQySdn/lleXv5okVLMSFt4Qd5YeXKnqwRWs+cVRHNRxFwgtY8ZGa+RV2knjtsD+L+ex8LxUqa+sCqA0BmtAyyUFYRhRvE4eg/g8tewfMMMKqMHUXQkBPzxyOEelqTpO0J/t1cT3fV2US2vUME6F5dtRJRhszIEjZEsaPWiQ79dXT6J9o02fwQv9WxZz9Gl/TKHuvIEuaXiqGNZA0ou7D5r8dCiKjNVmMAvENy9eb7uIDs22e0kwsXQNd+yIh3uc1ZVwyfnHG7mVnY1Lru/X3zSEYJQrfs1VkLvDpqwcjhLjyxyb6YT9bjh+b38Bx3K/dFCnnWzZ8kDeOx6fEv6hkH9EEC/YixwCAPnWE5M9plipN0jrRsrg0XUnLBNiu83NzATjt0VzFZuGAyqyYeUy2UYL7ChqXBmfUqdIgoQeI4DCztzhTh9By+AKguj4kGvF0lPvFBmJ2OfPy7X7P7zuAYD8Xtn/TjRy87rNrPGFDgsmPzSJ4UYYEZhFJD9RshT+Kd/w2Wt3TaJuBDS9mTyHMMIw9ImetMiXYQOHDDanUdh34y27z8RNDjxGt0m2Dig4nw5i58s/FnVe0q+dPglFchYHGH+HUjGjmSLXGyuNcVemZBMQKOpTEZZ0bqg48vPTROhvUBai/D5L+Htjv3plohWNwVKP+CYu+20qWU7H/CQ3clDf6S014pBBBQcMhO2arsNBtBAMUzYvv3bUpDVWMZCZwZxhG3pcYJh7j7QFXL3zmIRg78qcr5KXl7gsEYGnCd7mv2e7pK3Nnbm5fBywnYMgBuCCR9imjuk4yUkkREksom0GQQGpAgKLi7+F3/m+PjVJJMDHuTQ6HNrLNLYlrRvDu27dszKZLMMqffZR7P0eswFQzL2SvI96tcEcK/iuk7T1oiELfBvz3b4zc1AKZR6CQcjEb3pGPvkWPwBSQn4IykktnOJOIjX4GZRVKT3D6Mw8/wAspoyivPle6l8MTR3N7tJk1XQwFrreYglKTYbffXaeFksalDkOyq2FPK6vZRrwKv5YpKzRXR7C+qLZaJFki64RYci2+2QE89lgAncZpvVopNmyJ/le8zNua8kw3TQY89hoXPvLmaDRWReO0u0q2m6oZvWFfNyVFViY/O8wdtYFmZH7ZlH91PV4oKX4PxNz1QghnF9E29WrMGdAwdkDyvzA/MNJrRTYNBokFhCnedr1OYhqO6s9cVbvtRwmiPHRnc12/eBN1JVvTYZ7FgkS8R326kJWJ2NSdyAjZN7R6lqZBAH898zpi+26wKpWK070McJyUdX2E7Qsp/TNn2yVTtOrtVLSwlYnj7Gf3Qw1+FMd2ogyzvKST1ueTfGrTn34dzsT/oDdh/Aypp3gx/NEXC+gO4Hi19WLon6xKgC5jf3qQJnoRL0o6SSLBiHuQ3IM0/mX4QeIvRUFconwOZdkhU262RJFIE/1sdY5fp3RyjJKWZfC37UwS49sNmyveCRxpf8nJHAi5QPZBB9aGQB5AmZLY2XGUO7jPsaaInHoRZW86+wGBNHPwA+29PgW7fjh86yOV6tWbCsnMNtU+9vYNNEJ4F4+KhnBVM6YFX44yZCipSJ60esXP6/zoaZ9IWeeyFd3UYyjX5wxf/x8KVJ2Oqd8S18S0n+5CQtw66h4tGyCodEOYWF2109emfNAgoqoeRKce8n3tV4INZNkK0NrsVNnT2CeFTjxD8sa7m9Q5bt/lUAeDC/H7aUj9pRy17h136NAFKlCwqvxowveH4yztffu4mugrj/S0VXKDZ+9zSZ8wNNUslDu0uNEyFNJIlhoZokl85j7CJn7z0MWQ3phXtN2f5nvgHL+ATsmfpsV89heL4gnq7n+k0z7sm4yhVWVYZ26FdpipqbAV0NrnRS4eRH2rYVNlxgvjfjbGBCdRY8PVjIGUMgBt99FfANPU+uSNirYxleeRf+3Gf+huZChq7PSviapaw0QvGJrRAXyEAOR4sW3PAAUmWKv2rmaxFslc1ucqeu0HmubxBQTeRugMi0T0GHjE7hKrwvNvGj/EYorOl/AnzhFlMTuQ8RmixhCRV+mNuIUmnBv7UYdFostxHNbioJweUQq46mgFYcI/LX1tSQJPKJRrQVSpQYd40E0hShK9dIbk0m4pqccsd6rZIoETqgWgs4XFyYsDSRxRUROCmJ5tnQWQzvajsWAkyxOBSaTm531cE/hvCBmJkDpG7H6FBSNwS+h0JOAYGtq39hHf5yh+NqGxkZLHkgQgQ+f88i2bdYeP+UDsHqAB1Pw9BMsi2IpF0/inx1S6Pd4DOSoo7bXKMw4MvUib3StaDulp6GUNALrcN3DR5H2J4yOu4Z3Z9FIHsZJyi72sZaOm/9SAt05YfWmnguYx8XtI3oieO70irRvVjyAx2N+fZoFfphf9hOL8K43eYN5GbseXJU5uANQCN+a86c+u4L5cQHw0IPiZePmDCOFksbM2/45YpiYHyd/OPsPrcueXu9s8fw4MXsvWIa1nIlGyuGaOC7Gu5Y5gQbM1tcSQLa2HxNqHk+NI5oy5zemLyBTtFE/KDCfXP3N6Vi1f+ZaREpwEW8TAuoKLbGMZLyII8HCsAmGqAorLcv2x+ejfPK7scLK7yqIzqECQyfbT0U8f0c70BDPtwgH4+9N+ZS/TcLsk1fUsR2oayTqWFR6/FsHzuJEJdRx8vOOX2EkAw7aKJUlGsAa0jmSHTnrvdjgQXKTf8yGWaUOqbwN+NMoIm7oVQtiE0bOXsRbcccNbWWad81O+37ZTE8w4fgonzWEZBemr56saP3FjC4pwWE7x7tSNIEsO+ozLmwmsnkB98cArZmPiZzm7XdVWaX4iB8i0sYHoKJLeKdrmEYj703CTkLe0DATn8WPJEMHqZsgRrsTd5aMSBLdqAnrwiZLC+3GSEom4HyDUs91uoBiZ1vdg8Rf3VM9tKwFgu5axjcg3Sku/utvtSPwwSdvhB3xvIC1WnpNGfe53jenREHTYCU8S7u/mgqvEm/Og11wo1QvnDZy4/L95FaGh7PQs9T7AbHryZm6Yx0bboD6MV1/3QNuwOGpk3P704kVG34lAuWli/c4R1i8h2ZwsBQOaqJhPH49e2LbeWRDUb3BY82uv1503288Fg1XeW5jAPw45PenD+sEdBwUJDsi4kd2KK4X+6AGJGADpmL0zcTlgXA8mwp9b8V5XlqgWr1c8vVquMdq+SQk8HZmjv/ZtvHxVdUrhGdQYnEH6hHxsgnyF+X6XTiTWb1em52RcVrAa6AK5a1FM5aP3KYs/1U/C58VIA7vMzD7r9pacysuYdje4WfayNDFd0bQHoin7DXtIqRvG+JgeHrMV+eHAvFqX3HvcJUQXvLdTESSHdiG0AftLevzJHTcGoDATYBzo6JNiVGMWtE//u2IB2WEcq1sjv/Iut8QOFAvdpiLThwWeoZgGodEV/ZyMdxAVSbSqelBkvl+hkznAdYpZIa1nxAkqtOkrS0n213s71sYELsfeXxoWPw3ym5LRiqGDAWG+BWWkkYNl4iMLHJyRiJ3veU7UavdS7AzxYs2PjOtqjaCxFxMGtvIN/IcDuW2DHGkp6XpWljGAghMfUi+SvvM4KsNOQ4EvMQQz2igXQTZNP1ZwdORyNSxcf/7FR0kldLA3Bd7TE9uPKvs/TaJ4/QxAtHPgBYbivqCn2Gj+Awdt6U5WhAjSEArXIKWKrsNludvcDt5hoVXb2Y4oXAZ4D6QkC8XHT8JvtiNCll4oe9ZERnZJJ4Wck58i2Du6fCslsDNkqVi/HGYS+AmZId2KjUlXU77T6QvmrMM5ldck2yoNVkT5nOuDfvStAEdo8Uv2VYxEb7ARBP1Yd8y6cd6y8NQ+V2refvhyGTyCZRVugtbkC1LHQMoy28tiwf83mZux2UJkRpudAlMjN6z1PEjG/E+UiuwmwPeZJZ5Svj30YZEhZfXkyMQ249F93lcY8RChxCyr/LEfNBU+pmTcgIGStmOq2D6+S+FQpKkdQTuQ5zeBkaQatd6Rw9i30D7pv15T+O/oCcTaS/GHOgdLJzU3fKMIBMY9OP9MHWvljBuUh3kGXeMbBN+PwEYNBw+Q3fWuUQxTetr1pcBWw5deEH2TT/GXFWB04cR/8gVSkZ+XCl2P+DjVPbBiWURcDwG7zmEGTCBflNrIQEkJJrnW5zE1DkO+dzk/L2q5JktgNL/cWJGNEDE1g0XU/OXo0ChqwPkfdstdUltDggqTCqmFE76xkc/un4Yh4Z6IkWMwX2ohYaPG/iWaeSAaS4ZVMzSEUuZoBqy/kFOKBI8DhlJOlQoNl4oAAcwEDXQ+EyRkW+Tu/ByC4L8oVwJbOQfnxi5kyIEvx0UVBruUE9BJhddd3yOZAscAvoSgs5fxNUcfUylVQu7KpmCWFYVnr+pS6zRCelDHnQsaLZThspE8gwjNFOASjCmKAhof4JFWS0XKj1b34EF3k75r5MYWP54rsOBAxLZSvssazVG/mVhP2xnrzyYiy84D5BgON6uk0wQd1OgtiT+4eGJhPCkjosxd/01RXF53rXJvpEXzmvJixqwc65adkIwfsjAVdpOfEpF8/OMgi7HZD1Hmuvu5ak8f901OMOF+Sl0e35b8C9+EWTdG+7u6oEKEaV0sCazDCl2p4Ah5dKY/dxhEKOFNYKNRahkciTY4gnQjxVw2y8uY9GzkJNEs3lXFgDvOIt6M96O/Lxc5d66qYxkaEwas5Dlg9z9ACPMS66Q7bez90nNxdoBfZ7fguxhYhn6Vc0j8NDoZQvMtvVeiI2am2+6jAPc5odTHVtIA9UONmmCADrXcyc9VrKC+oj+88d8XsxP52rv+/Mz5kW1Rq2I3Bf+IWAovEYLqiyvS50J3PPvZBldVsFCQO5Ao9hefhqIJAbZ2UA1ZfP2uw8bzm5N0HQGiX6n1edQl5tphKLxjT57uhJZH/s1TztdQvfLmlyVBmkkps8peqjK2qeW95g0dpJOsXRKYENVr9SzEeZh3QnaFwNW+p4iZtaH/4SKkI/SE/FL1o/HFVybfYDnBv8mXh/XY1HGsGCG4Zb+hWaNdPlkxGz4um+PXS7RDb1dN5uc1ubNJ8XvNVnCU++VbrWK3/bMwzhtQU6aiM19ZdJXraeVGM5ax5LTPbZt400u9ei05LYxgy/MzqsjHLqxNsKey6X9JCnCSbPsppSf3a4HJd55qbsBXo1g7OUNeIV7Ng+zvMc5qxL+dur5ZhlIrbKievRLXcsYwDnT8et75zlwICD5FXN6wFWu5bonM+zUL8hNK1JJ7TlOJYGxi1oOI2ZrGZ4IP8uK+QM2wv3COnflx3wbsoxh6hUGgBTFx4a/2pzkyHRA5221X5sEL+zmWZ/ntbyosvQWR/SSzatpzM2LYKOB1qLafhdIvyqUqlGjJshIwx+s+lHD2iKTQImXBFDW5g+b1SwDGMtAy0dwwDxZhUj3DJTdNQC7j04gkeyeC4f3JmZ68cfZeDv1mbU04uP4Qjp+XpmPp+Cl1Dvy1u1jXb5hdL8L35HR2pLnCXMDGbXg4dqfg+UkYYYHOsL5DZSOOO10y5RegR3CK02hWZodUbS8MTMQ/66hprTOU8aNAQTU8NNjojzcgoV5UwFh8bOypnTpIRjCbwor7u9eJjzq3qDNMn6YIAXCEHC4zKzORX8txC/RwFlfMWbZI4u5OBWr3JIb5MTOpK36pu89/zJcKAtX9GvCxkabP5vbanqQRqf4f4q/+3B9T5k2tAeoZjtMzLLsa2IPXFr0bthurOuX9vz+6GX1rsv6uD+Vyg0jcN5weJzYO2Nmi3gTnLhaaP0iyYst73+Lwn/v60iVaHv9s3fFb+qTWUnTJCPATHucXT2M4xOPN7vbw1C2+/1L/pDnVE87GF5nO5AAg/UUi9fy/jEbwqQsoFGAmOLMrJlDEktNSmwXCu48+yMqJ9gzUvnxwQrQqK/EudCTxAZJVIwXYJQaohyZG+ecyGAU2tb8QSO4PUmISd88OnbZKuyNVyOVSYAXhzVQokb2FIYeic20pqQQE42zi9ZpFsXQ38hW0hH0R3JGHTvC4qTDcPb8KtdDpwuysM/79er6rm0irCkIC6JeufMMzFaDNwPKByM4tQ2CYb81fDXr3DmHO12IlkKmUfqd9JS3ytGaC4aTT3ETXlTXEDAw6kn97bsu/D9HThFm6uQ60OxPy+PKCGpLSNvIW7aERFUbNo89Ji42WK+5r0+n7JDKDIJETE2gFx+7Wylrceq0Jd7KULuCc5mr8czmdAsBwpCzT5Ft5zFkl2p2IFM2WXPGXAw4hgF4CCm5azHM1c9JeEjNDfDNT3crAY0p9CgLlBs4KOIeyQnXNAsJPU6WKfXICGTfm0lT5wQGwQuLGv7JkSTX/Y3CmbSW67nkXMvrNN83AuMQTdK6ZdEYUdZGqrSf6laEfrVYOTUL3eGCCz9y/zpPDuo33tEv0C6SdKTJiXhyuJ/hWakspAwmVFKfq8TejAY5tjjRsfzYZczEg0c2qedrooEaho2KcFA2bB32vAIGybT5bN/D0gD6T5qxJfrtwp3EDG2pUMnvMzWiUcDCJ8mnNl+lIbnK0lToT9wBNURdvN8cm/CanHymxwtL5s1upBpiOfZw/TMXRJfugTQGKMel25nt2icv7bS8M4r4iJJW8Jyclgx/ZTKpmkIDbm2YovxEk0hPEDwTNaM+pkBSdryfnWO1laDmaK6uMJtGyPZ3+d+xOAO3ayj9DqCEvfdZWwmN0fM7/QcvqhGhBvuvVi7efOfU61BujRiiKQ89gptJV9nt6jZ31BuCOJOdYskaC/XTdLaw0D90HniHfr9HtSi6wEdJ7cwkiCcMpxke9SKjPQkhMHeP5gjJ/92KyeGEpwmmQkXvqMFvKtbp40tcXNs4ZEKcZM3Bit4CvGP+1RuJRIrkd584thSARhOPfuVSQxmEbe/Io5OiVeLmolvzR++sg3bZp3JvuwzCLkEMkXDXEEqlV41hkPXoZE07aFM5mjFg76I3r9/Ys0q2XPmhhYpccFn+pdNytQSUngoZHax/GFxPiVpMT5JNAw2f6LQ/mOmYn1foPYbVkZLhBQUJk3h1CJgXIjqrDrP7HuRq+l2ZWF3InOgsHFhhTVrgWWE8WmxMQz3oaRiLPEGMZHzpwcBB+z+MB50hpP5jLZkTGlJMwlj4il7JgCosftP8hC7+dQpQYyokQ/+0/zLYGLte7TN7kwNXeQH5Auep+vS0svkab4uVrpwzyMpjLedb273vftFVRdbJRrQXpB3+4Q2yw796cDjmCJ73+7OXiIv08X40rOxtv8wIH4pOGswgXJK1MmQvKNxD/sCtYfpODd8gtafx8/Ui3cxzWozaoxUABEdFM5rYRsT/R1Txwix1B/RBJ0K3pn5Whjp6HuImIYqCjnc/OwtGaycbaMbke7kRvNc4CdFzB+jTnWSdw5GXSwY8YIEcZE1B8dtMd8d2AZBKZ3yj0w4yszBz447C0uw+gcOkI7zWQw5pfJW1j6jqp4HQ83fxWpY6cOZ4dw0TzyZ90ShqMtD8kL3F+EY4CSB9MhtasMeu1QeTjljfFlAjHrWJ2bGpCqqC/PR6ltyKBD2zGinQ9ptT4UfZYAIw2M+AoKPFxJiFKySZZRoSyyn+c05C0xCQSpiVHt7mcsB3dsZLLcNOBumo4IfB4a4wbZSP5RcbnzaYhAU0uUwYYSNegqSYZy5xUxB7ZO0eH/aZbSDW+ppUJwNMQlZpN3LpdqTVfK/OQRErz3OD+KPoO47XrRU8STxq1jG52Aoy7XAiSOPBzUCwCUwperoe6yFb2YisRV/2/XRxbOH4i+2QbXWWKZsxRyRxyFslpTtR4z1oGVXwu6Pp4IojXvQtkpPoqNCLChD07twpncZRmkdIWxWSx6MZtuL7F4B7KviD9cIGiMs/fu469CTJ5UAT1ZCwcUSJdnVjOTQakK3AOOSEP5Ob03oF170PynzgVw4qkZnZx0fjcKPRbFgVP8epB7y2XI8Mrb0GxgGsrOvdirL9nb+5ftinAy8xeMn97ZJUnBMwJHey+sfPecBCn4diipeh775FxORQjNPmLw9NG0kmi5HDqB0Cu0Mbp1N9Gzvgaf81+CjhVupTRgP5C9rydGtd38xVXQC4lNA7TkLej2nArUH903Ul5d5vl0+NB0L6kFvjIZTn8iGPuRqX5O4KXZas6BHCGHkJ8k2dqJ3BKUIhtAeOH8K5CXRyc2pV26R54c1FU1Uq5KFHCla0iHafWi7l3MfNunjiOtG2tqYqAeNa/nJzL0ysfcm4ReN9jagtW1M6LYnMbYDw7wD4syu5Rhx865xgaHnXl0jjh1lrcFvtcyQd2eg6s/hj/XMsPzeZOWu+oJDNTdQpkHHCxk0/3D7o038rh2fK9MVp0CjsUKvmnLMpKCmLZN/beSEA/q2yzLA5r1O/F8uJDxspVATmZPQnxv05OtPcCASm+gev2/IYgb9Y5//jjWquNyX/lcRrX26dSG3eBOinhxMW7UqibVJDjpnnSYSYFIvUoIl4jkgBiJQW9YkL1Hf0Eb4iIs8KOS4xAhZFkMYFIwVekEvF6RuorFlO2Omztj37fOo+eos+pBFlEGGNrRi9paJRvcEuvqDx+fN5v8a2oK9/TmTrGfismEU0XKfULtZBF6x9LPztmP8zF/F104UT6BcSZZDITdqziWaMubUSXhaaZhTKIdlAt8K58XU3CmGKysC9j+Op3pgYITqymbU09kSY+myV6HRAd/QU2ucHW5IkYgfiwG6FcZGNrfqKZf1Hs+Ly0oingStJzAKK2alfwQ24rQumJUmz+M+JKAHGdb49OHUksxdmUGaA342tODrR5c7ODnhUnAJgTe3ujzX8jR61jUaOhnXfIxUuRh01J+NxTLaAGAPlqTq03q1sSmLpK0RgUOBuULYgvn5H7R3Q5ktGs48Ipi1Qat2N1dU9HiQkf3FQagT8SSFe2JQ3wgOAvsxpTHMVMX42ztyFWXUPXRp4trS7R2ZbJEM4sCczzYhUVxHJfQgobQl2bNt04ZkHNKtVojFtISjfY0AVIiPDtHKSOo3Q/ymJpMQ+oALmUAdh5DxLzlZKLOWybTk3bU5JU7+dAo6gR/d5KDqwHa8M4nc3KJu9JdFEpKjl1Yir006moO+9VIj3cVBdlYzsmENxJu6HfZ2i+LbGrwx182icvnn0nZ0iCB+39GHp2XyZbz4vp6zaGfR/h1jW5HME4XQXBrKctywVbNuvWovKs0zjuvfCOCfMsXSn+N9MKxENSfWzCu4umOlTUzblN86lR3uTv6DTuuIPBXLrBkMMlTtSdaJ+jYxeHVRnGLLBt5ZpN/GuTxH0CO4HuW8cMmJ7A32ugLzx3ngvestshKs912/xmBLtfXIV5OVfPxSnERwn6SWX/Y2sWucpLIQmd7KCBp59bIu/xG/aOX24eLGEvc4miT0ebgYhIPMAuBCFTYPwV3NCBfy7cUn0vt/FuuPo7Sbpf81XDao6RkQPlUX3n8kqF7qXixhumLFi0Up2+pbSjGeIPpKv+m9GLB4WIcE3gUXJrq+T+385/XeVd4N9dKGKnTTf+U94lj0dTvW5c/FDxleX6qcUXDnlGl42DRXahH4jkAhyVa/zhPwSQ+Q9k1dBzY0c69nypG3o5qaqjANteiCSGKAhG/emeJSjNTIPY4P9B164qYQDu2477yhiKM1VEvKl4zxlmc5LYy0RVMP2rain8Hu6lQO3WsPu4rn6kIEydp1OhNFtqwEs7o2xA66WI3PE2xQwOHDCswXFJtE66FIfAQvn0jA2F374uAv17ZFDpRl8ofa46Dwm4sxFaWW5kEm5QihPkrqBsqbjcmn2/Wo8HQFQd9mB6eDXNVqeEAlotIV1rR8AuVgYfBJ8BtX5HsvSHBNLamKI1QDTr/F/vnGVNhqvZXXrMGxGO6HUNz6QScfWit+NoWuPBW400LmX8B6ikZgta2ATLc3NkjDnqK8buLFmOsZotrMBLawMfmzNWit9WDqHVSkWPdY+MGW3qwJWneBz2LrlUL4KsFBNHdjmDyYj2NSf55SMkvTBVbT9rD4XVRdZVBQqhiwLCkMvOTAcPYKvT6mpoMqwctbdyykkbkkqckEj1iAdseBoGHMLUH0WbUPDLPGWmoL2XMyQeu7bHDpMZjynYYKmt78BXf7WWOymhlpbschpaNqM6NAzOz6Pp4AQ4+DNMz4ARsttubzcSrf9ev33mWKCv71HSXpgniA8rpSR6D18j4S17Qn9WPVnLJl5hMXCoblwMl93vzeTcu7cBlAuNGFArvp76AFwHh9+FKfvxZ+DJPCj70i+GGteRv6QeeHsV3f4UAu+ql6riQUFdWTOpAg58TrTPDFSxM9io73Y9sNwj4n2hL6LmKBGDXigMbSwtHTqx0E86dtH2LChiBsCudGcqsL7f5jJ9LcyGyUlHIalP9PtFB4+aKEAIPGgtPsQ8CL91NbfGRFinVk1XzwDHZtprbmS9QdatvSiirDnTQxNiXpblcwEyoxCBDW0Ygjw2ffntwT6ysOluI4t3niHlHBCpHvcQ0C8bm3bjfabRcGTgaR/lji8UwinIrnNro656TS2lcaDWyfRckkjWZuv9EclKdcL8M0kErq8G85MPfmuWiDWFwTaynqGFxL5UtgWnNrlt9PtfH7xKdThhEIfg017w+iV6lhg22rPr/Fw3pkaGmEBvh5jvphMwTFSxmuYUMVN9rb2rMAdje1cvC5p+uZ3iFI6frTkUgoj9uCMO373/kd/EIFnORRgXwLbTs9kKmDbzImAUVornqGOZgcad8lzdcius9evnGISP4hOalfYcl/xVuZF6/KUvzefX0p+80jf564FGEKe2zj5DLiCXaN1/iJAj1VTloLfbXMP7q9RLS3RY47xkDYBDDbnl7fo1TuFcWaERYqwx8oeYkgJRyyevHI8Nk6odau8s5NtfC7jvP/8WIDeSYrCa4XyInH2uPAJ+E7BK9qgYsTFUnXhFoNtFiU4nzez7UVHCUf7STx4sds3CmH2KTMIyLvZzvcO/fFUZqBKlzanD2BcecMl80JYT9TC8dhQZ8sHGLK+2qU0uMvcI8fBrrdfn8oav2N6dQuEYi3AhvhfS/Pmv4e4aqparNdvphENva5uh0GtZUhVTTaDZHEK7pnpxeuUZHkE3LYJalb5joIF+/xyI8C9fts/iQqjIy0lrw5Z13JdwT0D139ZxGkQhb8OQge5I64Q4IGq5fK3Q/2P6OUWZGxM+BaQi9F5kOz7Jap+dFBbK/HXA2jZPdLU34oc8/jY1orPGjyTX5NhMnfdmsYqMNVuS9yyJFWVfJDByIEEbPvbumMEezqe6Slq7nkRYw9lIIVQY49a1MW93W3aRxAcNsgWWTcHvZ1mJiJKVIRRBBHJPkuvU3skIbR4lEGb+JGKgb9bcL+rWPCV7t8pOW4Z6RtX7rQm4Nou3VXRGdbFobFstch+fFr47BmvQES0rFRHOp2Mi4aGsmmsw1dGvMxSG7i4c71Rv7hIWOyX/AbCJSVSIvain3/Q3+dB4/PCiId/FQTt7h02qaM0vq89HU4BEX/Kt/40Bi8ByXiaIrCNY81q66PDOQlZN9ET6PknK67dMjRf1hlbhZwW0JNQcbC+C0kyh7JSgVVZr7Zr1isZMP7hg2krKCN0RqnRi3PAe9alsXiM5uIRYnIhAhAT7liDd3sKnhZNNGx48DO2Lgnq8oBpk+ocXq+HLzG2/VXiAD0R/zrMLyO3yKwUm96XVxbSyUqspqjwp4lsoFwk0FLAs9ZtKpxulcx2i1zLp12v0vjWIbdi+Q1ukBySt7OKi/LM0bt5HLCuKgvy79qdYBeruyFxR3zmqLW8kb9JS/u/bO98cUPI5xkkdkvp2qY7HzpxeXrIuLh55dpxMC6G+I0xr5x2FZ8inMYWVSJR6Z6qcXg6Aj6VPY4nV8U1bIs1M1OCJSvGPU/CIFnKxEYF4txVtqGwbUgpA6B8GeWoD4qZlUVN0xNv8SFa6lIQpWNek6mp5tAmKAq/ocMJCgnsBgQR9WRN8+o4ij+J1YupiCuxUeWOQmGjJr9be7BC6etK/0LKU7uL/bjEfTGCLvccNXDy9chtzYh7D1V5fd710szd/fPoAxo5/J91I3J3hRcl1cWcYnGPfkWIFFgFJArG2pOx6LXkcJ83QuuTfTJ98yDwpGMZq0Sq12PYsuRKRw8F0hwxePDPjcqHM8kQpeiOiupPNr4dGl/9LTV9OBdvoBZg2kM9ScDqCsGK/zHS+aUATKhLOQ39m90WbCMZbpk6/8hh2fe0lrNM+1vV29DHuH7bA7WRO4eSUJrxdz3d1nxX9kdVJ6h3AFRl4DAJ4kKnaNXNazzslmCvkBw6FEdNeryM192zHvr5R0zkvnoOizAhO3s2tFtAbY96uImRkwEyxn9TaJW757PZz7IwaXpEQ+4eOsMMEjULYDaDySZxE1n4LHFOVFYw2vKpRQI3ZNPTTnpLkjAgMvfDZoUKr/R1YzqZoxMC+SOwV6H7Z1YQdQZGpNc2+U+LETvod5qHqIlHgmVKeyPwBKPdXq+VYZpEoe5CHK+lKJbIyf8jflYc4ta/pwy7SG/uYFlONtUYRGz/h0wW7AwWB4YADchULb9t2p8MdDGJqrptovBxHwxCssNuZYxN4fA64DqnEwW6O75cDA0wOjJaxjbmRpMQCgHzzosAatO+e5oYXLnLGV3o83Vu4nctuSnlDqi/ct6Uf4e9f4wfJ0NX1jXaHJ5dKGYOUczHfX2RyTnMNEKzWhWDKTD4Dh8Ld3aSyqec0yBpGb9GtRzNWA89F8JzrAE4DVah7Jnl4usCG44V4DjHHkFFLao3YBoFRTDCHO8KhrBfNUDLGRZbiaPF9zCKu+Mu5YUoFwqmF0poC5xzPMoxazP2Fx6KP0kHQaxU4ssHMUBU4Yl0OkguFsGJ2DH7ctgzkGOq7gt5nIhuo9Esoufza9Ze8u2J9bDBi6X2vuma2hqC/sQDTSmbdLExCbLxiFNXw76ldlqFNx+E62QMCdPoT+nzR9fgKQ/8dKEl3r4+86+UfWWP+szwC0Q/G8rjDUYmeWhIZmFInVdYrn2+3u3yHkFOFRRHMKSsxG5sEmBuv+gwAJcLVWgGHsXRKb6w9Sgl19tkshdWAR3y20i3KHgyOX8/Aq8h/5i4vS1tq5ZpglO/vRqX2YS5l4Nw3TuLG2VHON6wQGmwm70YDgPJ9PPx2fuC6h52dqubImifpb8sydokf/DEjuyHFIyquftrydFztEvv3TJBM385rOEEgrxlDb7HSX59/6p7UYrxhQ6uHNLWI9Lcpe7T8VvWlhneevw0MhhUlwvE5cgyZtPJEVXPBqJQPXl9M/tghzMO/O8osi/SzcZheuWU95Rq5Qi1Dnhdh9laf0myRFxEgL3AMUVFPxkcezd0WCgZ95n6oEhFAGQiKeClupkSBmV9QrZg+N6BnAXjWunGAIG2biTDbf4b0iP2llod1vra9JcxKM89BjEB4CAzxk6VspIor53wo++VpEx215dUi7GtwLIBlh9dw1z3BYQbGVlu5/c8vMeIN3U2UvJTs4qbfWv4qg6gTOkzb6Po7QdMjJV33qc/st6TxDuw+wseLR3YxbvbZZx+8X+a1KKhseQJJVHmrNdsncd98RTFbEUEHi8/UEwGeAOqa5z1cdrUvhi47RNPd4i7cBfqSmiZwDTFWKiPHlXeh62FfWG33AI9BiJc0YVwEObK6b64+i/wT19yg1MOMw933fU5gHBs8NGUoZ2G07mp7NMwS2XdF1kS78h5kWPexrAPSnDoigNg098J2+HbFCMmkXQWQ0KpeKtkM1aKkl+OovNTHs4J/QkG0H1cHVm3L6Y0abiUa5mouDKRsk0nXU/QMZtavWuS9iI1y50aXBYnl6YFsgQ6QBBuVNQuzua5QyaTD8XZTKoP3+exJdixHaC0Kb2BmZigf3dwzUOVtwHMw+XkfP1jD/Ird2xSRdEwWf4AwnpzpGqHjs5tgmItU6dZqUHRoMHAkI1j5GxRTtX35dbY53o1Zw4EsaL11NbfQEJ58NrFZ4xISMi8EZLEr2/Qbe0PD/R6tVyQ6JY7PgIgT7QkxRtPYJhoCWWZmKQUFkkctBi5huorVkQrfkfBFSC5wai7lPIZSR3jRzcEOYyG/evQstN6JQqou3d48x+FtYhK5uwa5q+Bl4jSJYZ9PYXiDdved7zD04NZxjEGWBkNo4sxLHTflfQA7q5tR8D9eeKt4cZiuVEHfRbP6774pELd+qTc6cHxIk5UfoGyEzgTaCdiZxVY+gs/24rVwU4lUjO+XSfWJDLn15Uw7cK5RHk54L67pynzXxv8gyQT8xyLuH4sMIPyvkb7kvlbOEIsKwhijTtyC2CVrq6x7p/I1OXhY0olr2DSZxrOJ5q3hKtt7bhkU42L0Pq1Fc41M5Ld9xcrsjYY14/QYy7wNnSeWNwlDEjUAk0OLUClC1SFPLbp3OL1uitpe130doe0gH4jgovd9vvOwNdQlLTlf9jcJ1BkhP2rkEU4dk7O6ZJMHJeswd/3PkAouLAHL0tBY+P/9GRU27X83n6YaSmtM8bGXMmmWbi0ptxJ/GhfenxkJAlYlk6bLXIL4808EqRDTqX+LEGo2PFnk/YFq1kURRbMHXOSLtRA1W3DobjAa2c+0l723nq0Vy5vcEgElvbYcxNE1/SqdgDYDLBgggN2QejseWABBR548j9qVyPE2zXCO64XD7WATaAf08y5V7gINY7HF54OLiD5YxdhwraJoDuOuEAW+RsqclszZy87mjAFsWESgZQbJQSbG++X6OENqBbpqBiUPaO4VResD2y0GQYVC1WchHD6EkTAKMrJcZSYSo/Tzh4TDel7CTdKJCSlbUwbp/vfbv8VoQInA0r141H7rNTx6Ca4s8PCs1lpzqZSKOJuIeLpxA9DJU3pvsA8QRVNGaU5M5FLP9fODDyr1O79qesM5aRkbT6TklWutEvZ3L93CmUtxryLyEUCR5+CyxnF7NU24rlsOWJ6s2E7BKBk/H9Oet7rZWcOLEsJhxyDdntt2M3NKVoAdwL2rUkmU82imn2zPEPYpXd3NWdmOFw2W6r1o+XWFlBKFcCt6Sk1nCQNISK4LgJ+/lHygERtjPvqfV59+TbhZpSb6ll/vktE64I9tnyDZnRTv6VRK6kSGqrJTS8zoeJP/Yme6domFGvXjTi5KQyGGI9FKSlue+x/JHSXr3MaG8c3w4delVp4pPk6zSMcL7C+CygRcePSy/mwjfvVoyRFZiOuAhkjsjcNNG3J2cf/WgfZDg5wTOsnuLqc5DwyqBGKs1t1QV0uUFSEmlE4rDCWBfWtyelsTdgLH6wIyDJvCYzMEDGCtTmJsqU0YrYhEEeyMBKDBxrNlDTu0hWEDLW7+m1HTF+Degh76tceWZXXUEvog9qhyEyZikuHm3QByajdVoITxBFlHNltv0+0Y54efNKDSAyBybDUhOpH6i/W0yG4ExXIxQXQf6lWp25p+wRSOOKu2sHRwUyvanDFZjLFxr3s2jk+EzXMkLZUhQpwqCNsRvj13FqqpM63xT7wl5szC9STYHnL0cLIly/dbruNGxK5pHjatRViVRah3LfEo0TytJIQwzbAmxX7iMdi4n37JQ9pMhp8ixplQ98cPLnJ6bkfsSrIXfrvOV3sVPKzDlPf6rDFHk4qtc69fX4vH7kcYuJq+4oZ5aeJlmIxRXOE3PL6ho6S5g2b8kYXvD1imMrnLaSljFgB5nNvg4Na9LqQ+z5gEH8JOAZCljvAgM/ly5fbxJwk8HH3X1qWQu6MKG1sB6WsvIQcoPLgciOGvzk5sPqHrro5btR19O89qkSI2nG/2jhLFc5BnlVupzPeA20LhycRrm41OQ3dtBTntSOl73xGWcpv7TYyqnvnhrcvaFPFYJTaxMNAPMMCeCst7X0hUu1jQ/quIMbWcb7gkmdUaYlq01lqKBO+bKVz94Gy/rKhpKShzdZ9yWXfP9IkBUaFXZMx6cgn4ti6JpjAis7BJEb0Au6GgdS5I+E2N58ATETIeJg/ldnCQs9FceUjH6ZC6bAqXtU53npnoNrWpUXmK744eEDW4RbqtGnJp5I/eDs+CO1UEIYe4eF1Go2EpbHpaEUEFHUTsuhygIlXs1qElzDJNGtVWKDWLGAwaPO3nTv/z9H8mPW/1s2Uf+ZPDCJFGViJakMu6bwato8ZZMqkki91nRlf8qzlZ9OamUrQc38g1rf8tGuwTuoKLqyt45fj/JdLa443ln4uvnl6w710Q+NvSC5wRPmL5gUkICo4dYOm/G447a2X+K6txuJhiDYg/QFwf5EPosayULwF4sywpgyrUnuzbXRb8oFXvPh7YKeROAVO0F/53ZFnugf/U502ovACxmQGO+TuKpSsKPrckwFvtWHzKl+lwa9ZnW8iSPTmEcx/g77msSxeRHV7qrrZkU3coFKwMOZBHaMapjsjVo3AS233RBMoyozeAHQ5Jl5PpuqXv+Yl3eBLlH3tm5Vo+opk4nQv7X4B1igvh+lugKGheh/D8ZZzHE+9uLCmpLE1flhUR5WCU+9xR37NIxNvlBMo9hCCM1mOqhMCIpe0cBBVr0xlumEYppZFn20ttgjFSzhnBewis/iKywsoy8lMVCWGOA0KlUmVhE1llxcBXHfAerDOjU7tmgRAbEJ9cGy5yl1/sDvhx1ulN3SqDg2B736nX1R+CV82NFAfC1ZZx6k+5AS/ioZPINmGh8emgJr7WKWWGMN27Ij4cBUlJPU2FgD2vQcvNY76gTQkvuTVb+JhcARUcRFmP0cp4AF0mjxcJlGThjxBIRNlCs+JjMUE938Z4fM3cmHgd4WIpMEEJEMrliSCNsBbhQSrhhiOuEzSY5+DI13lrmI7VKEvQOWDfI0/XDAX80y3TpRWIAzIbfSFzdEjNejVUPkj+Mf9GKdr+ME27CFpkxcvzSRYIKGdxKLaEqBbn6gp/19T54LI27a+FR40Jd1sBU6peXvaj6CvyBAQdmUQcq6UeS2q5sdoTWPYVwYzSXZ2K1gH9BY9FyPZPA9R/ZDmPfapAJ22vOy/PqFUko4EO6QZpEsMlzuMHAvsCAy9itJjz8Gxgvn2LbBTtvRq5U/ObJbhSmVy2CiC7EyB731jmKUCBXCuZekOJea8VM+xkzgwm0KWlRqHXpumg5RUBwAx4+DwNXL9k7VrBDlhCa7igWUoeGWxQKWyBrQ+/qx3XWdWT8bFjfQvZG0p21WyNhk0E0ZQmH791gOuGDvwgk201P0pwVxkXK4oh8gTXKYgtvOtPwWmXjU/tPhtbKINLGPYzAU0FxP1pdeeD9aJRiGcuSvB2m6+GbHwP1AnoXrysWUTxhWusbVD+gwJQlvTVh9qCzIXWTuKYSzOz6SpkoPaQjbB+Y1plZvuldCHLXxHu1CGIXP50Z2z0cQKU5YSvvX8W0QQ16k4ljej3+2gxnVDVYeeF/6IzRHliHpgMhAl7yfJ2aPOKOTBBQsdJWzlCDWO3/cuAhKwkxOPpbUXGI8W5iTWgnsMqHa693YHLryMwkvE6a1pwKWe44n8CvCG1cspUPqsGjBDxlJoQ34MHirOVd47KkvYWlmG68nKGYkcbBeyUW1LYhhWA9yR6iTlz9fZKMe89BCDd1GbSEVG8lJmMBAa4L33ZvtmWs34Z7Kcnj7gKJcLUIHDEvGJf91T9jMhhlupUef63qtajkrFEiL3jCLAnAwfld8toBk3yfnrS5hjYpGUbCM3icjlav40yFuVDcnJweEN2ruglfxn6gz5S3pDbDz95/TlmgDPsMQryZm3nNwL4XcNAdvij5kGHKGRjUqUzbCtVLXmf+dzVLF2NgLNdJGhPR4MN33rmscBh9vSS476DjEto/09TAVJ8TfF2Jevghdz417jMGNjvT+MOdsl0wmZ05ZP4LkgooVK834UiMut1pXtEYOSHcCYmLozW4jNPrJWjZvyMpbymrhgX/+ar5fjCWH276V/RMA7P7gtVMJeCdLM0wpZqI0B9UCxLycawf6OAROPv29FhYcJYl37b7zKFIjgPeTttipo9rl6zyAfXHdIj88UFvO61qNlHjL85t6KUNyTntihUNYjdOqhTNGBRasHfFzpIVSrnH3iO0PBkrKvW2AlAmZNBhS/k6UmxPVrCao7ubWmIysbeMFyv4Pb9HSf+0N2VB1+GjLu4V0S/1z7t71HE40L6cPe7BshDSXrwyU8xwpMM/eKP7B1Y6JsML0ak90VshMbEMKGzKR+WyWd8vxyTWqZeOUCBpF9/BuyS7f/F8wevsHsStv8k2yeBDmie/0vGRCNkvF2eBYynb4IyJPfZ+IiPx7/+cZ/U/U8IJrQk7Y2RRmRyy78RoEOf0PjJCC2pHoxq+Nw8KgVjWZTfrGOvneTIw/+E+ahQRSFawi4NCY0aniVQCjxg3Cv6kO3Ucsr+J4WvVKSsjj3L4BIAMLU9rgCDqL9f7DMLbD8Q2ZXIXrRg2gsoNIM3PuON3D3x5SVXWFTjfar1Ra0VVFR5ejZO+aclQMhRAWxB0plAY2iTI/E7bn8C7caESPeN1xumqQvavLJJVFm8NfXlE/6tad0z/lWNFd+XwkeST8BGOz+/6899dRn3TSRLPeSO4nm0ZyBfQBY/UqYWmGh0Y4tez+dG0rODbwQ1MM3xUlw7wPr7i1kHZLg5N5et2OVbUIkx4oxal9CKwDrNJZGoSp3hFQMIPAVQhYJL5UjxES6ZlJ4smr369BmG4m/hs3Hf5wC0XLyr77n0E5ZH91GRYFcv5f5fogiQMRJeHXmLNPTEdEReJB46WK0heOV+k10eB6MvLBVnVl7b/7g1M5He7FtCWx7i4l/w1P7Yh+pD4btCkr+o6bL/MBKQh0ydBCxlODqviQpAzrBbdbOSuImCVmBb/oNeQVPDqrdaZ8sS6Oaj/FqDNxfqKQ5Fz1qugoWC2Q4uSKwuZJxBQnl/fHdSlWdsjOf/3037k3aSnqi5j2Bmuxszi0Izt4lhWliH94neZe2II1Ze3OuFWFKfAimWU6OZccIOq/1o3a6Ghh3vZmYgxVbPoPxKtxd8MuSemEh9Y9Z7Y7R2Ng7IcrY2Ex7BC8piaIT357LdSHuy4PF4iYOHLtZzqmwuIVCvZMJYYLvhLMerY6cipFZUKUqmo+7DDexlAextnDzixiNTYhyvZKFZCY08bLVvqnwSxSkGzLtm5tAk5DvmaV8URzhTE6qBrC+2kOR7pXKZCFboPzeGx+UqZQ2A3gdVfSRyhKuSDX/cr4NJ4qkQr789jApGnuzWYqrejM6fgvgys3Gk+ODpwN8GB07LytnHTp9FRMOgDDGaC6F+4Dd4M08pAKWqQ8z/1sN5NRhwsbUatvzHe4pi+/BWoCLKHj8heOJqaBL28R8AuFAV70TXPUhozkzO8Z9xqUODFOy7/+eEzFvpXqCr7Zn1EmZuJofcLIo4el41Pn4LMX4M0Bjwr9qlYbueaZrVbvxcL7yTak3pnI+dxli34uJVCuEU8oGv/o1v+qqU/or7XdALAlpNDlCQNDOBaxdOCeHNr+IPnQ9GYGZltc/aZvO/kp0RCqUeUw4o781ODXIycWMWW4IWb4sha4w3w9tGuC9ULcE/cGgd5Exm0TR0wPx9MLVbmQulkrkvCks1Gp5u7P70pO8G7YoN1iuHnZgtvaqFfWYjvQ3Ke3Rm+GQt76cc1ixm+V5/JvcZCNae/vEaGFWEmbkM1RGKkbcWnJmyXotbFQohzMQyx/nwtEE2ih9CkRtrhHS8N0zL568/d+6NZoKkmL6UXb4CH/vYl/TgRJq5uc+62iRbmT208mkr9dbTcne4RKYz6p9losgI8NtVEDLRZ/CA7V036jYEem0VZB6tWpAdB2cxAXuJYHTLvfe65dZLrnFVbPHgeEBM8t6yGaCM7tsU8wG0ivbIITPFiqKnYQgisGW9vqxUIu/nkXNM6u6wcYQFCNzSatLhWXwWOZ7KCjLBES0TzwUSxX1AkFg0DdHPHQtYyh8MVrbirtoGn1Sip9e3+1ej7MniSgATCBQOGV4havlncMJ/rV4FXDPVENLjiPY2vHE+X6apmH/WJbrYTiqB4MdsSVtKlwKvy1r9x+s5O5i2BU54lq3v2zfKst56SZlw7tELOyvHuxL/t/5gmf6s+1dJyU2rEsnh4V1OcNBGkawG1lDLa3jJq14CCUz1wNSZf4gN5oWgslbmtkZVwe0tVk6ZOzUgzjtUia2hQ6RWEXzGbCuR2mH3sjWG1vBsVF2LUTyWyWpxvcvZ20tXAb+simmqx7bqJA8lLem71ndjNUaTQJHg8e5AmiFzTVzGcqsp/oGOaXr7QxMIni151oKTN8odgcgNH4pblA6/+be48vED4ZEp/fCUE8evei9jG4yJ5uScldKSGahhBaPM2QTofj7ZsSRs0ocv/2ZaIAnzsHPfr/X97AbCSy3gDISKnPCDk0MImp9RR2yZ4EFApcnLpMRHKMyYNSaerSWcJIYDkcu46zAhxXgCzGbniGjdZ1QyZ6YK+ur28chAGlcCze/P6GWqSfVDPzjGpR5e8/nmEObJpQ/cHsmMhitBgqhMp2/JxFodackXw5DHN4EXZVkSOnvMuq97x/gnYSqbS4qR7N/VVWeFAwCtTDDx5JKfGlfw3xVTq58jWOf1p/xHPTpIQsON2ZAR5gDBFyeOz4skntXySJe8xKNGjusgGs0v3GRTbLtEdCFpO3rJ5DKe5joYyxnyrkWtew7YYrMq3pGTT8fdCvPiLGjso70ZzzmRJm8Nwys39kLajwmFEKCVACAY+mLAXHyQ96TfSjabrLr63QoKvWIfLtFy+ySVoOLAsJ35yChAGYujflYzGWUjruLIhE+j1S4VI05OY8i7t6227ioTkN25LfQ95JgaAAQ1hhJMLlMfNyxPuzEtsjdgsAkVxY6aazaCo1tTB6cuTWt1Znk/yi7oWu82sTMhheIqFgHPJzBzvTAtvBNlqertIknRfgf28axOupm6+sBbJkBjTtzbDM7F+7hHu72oCTmjdCd+fTEtuIf9I0saaf0r+rCFRPnMXzHvUtlLXrwgpiQMkEWwnxIhcKCo1nKvAg3jVwo0zHGosqEqobIrytVbw6HKmmu7voATl34TCFf4YxrZDyqF2eqj6E1YIV+XYkgQsbFCK8Z3+0pezB+xTmwC9IXGHm5OsK3OsL1QyqOo2LpIAwt/idcWx4A08B3KPzp3kdlAn4wCRQGmmcihhwHthtOcem4qpKkl96+YGwc1QlhcWn7J/lTJXilCraLlhFcz3A+O5ZhxT0zaokQjP5vKMNL86FuTLW+QNKr/D5AFWHYwQX/ghqwlEo7rKsACpzXxge4TWslBRHvXH9gcNh1r+tDqkfCbmng5qiKqXrne8O3FprnwXUkv7k95xzonKx5KMtKiKhf4GUxlHBlDsoUretlKPZOuSEl6obX1J6zHaMyImNV7ywepyNbmJxJZHiCJbMRRXIZXsRTyZlTTEg9/pzHmwwyhWwpk5UHLZ0+JgmFDSE7bZzm1tsZe2B277yK5X7d+gTawB/fUQsgfWdcWBah29OCI2uc4VeqlTCUZL/2dUgaQAFMM9SNG7pD6KWpXSUusXMvK4ZWDuXqNX2MZ3IFmjL2CklXSVrkc2tQzYG0S+vcBYg2D2gY+bn7+posAd8ZgYIpE5n4Supp8zTInrXn85lMBfhu7Xly9+Jz5n8wzms9UN9AYgrXA39DlEYPBwRwQ7UMHDomR16vEfQCTT90+Px/XUzn+AIIFvgoqGltNm1pKmL13Q15JnaUo6RZnR407ldvLlbfHcCDbozHNk3lWZ6XqfV+mysrVi9mJgF1AR85RYt9s9yQDmoXDpJF+7uExm9ftLyDR11JZl2nTrJEMM0IYmjBDhHfOCsDRpatLL7TsWMsRrISj0G3W27Jej3GiPhVEZEt8d0VsIiaBDNDLDXII1VOT5LnZhCmpWg2GuvSZIwSCs34QDBqFO1TFPfrE63nMVVLCwnHdiaUdGAy8S1vRzYLHStS51250U3YnDis//kom3GOGe9rxxBRrOfholtPJR5LntuPWsKuP7b21QqdeUp/y3l3JxGVNIE5Ums1G0tgasE00YjMLoTF8iDNjh+jIrAIyLwbbgKeKVhMWKNoI6DLGAfVrlARrr/7RTLK6qv4fSgS2tke/zaH36vCT8Lx0/s6TaC9gZ/8XPdWDnVfv8SV2RC4+ZWRyb4Y793UV/+nN7eXUw5oPOxRsq0XaA2XjrfKNQbVKopyNF6C8yMv/5UwRXs3egnt4dWhpwJSSGYsflmmcJxWJwye8FH/yh8TTx/pqGTqkBOUSgLK35mPQymMfmhUrBuAdeAuX2FPlGo5Mo/R5cL97pfzu/Qq0ll6PXoMVGx746rHkQqgD8y9aaj6kkQPAUVeOdH3JMCDiL3+fXabdkUeKhLsfdXOPn2O+XXsgycLymMHtEUUPEVyeOk2xCWGaW6fcprfcPTgrxJJhHKEii72CMztNGEry96iAzxZH94En/M2WbcNR6DjtFYQ4zvEaMmCoepT1KbcNURr+Bm39u0EOavZXGcggW8NGP8Ih0acZdCIHYqe52erKlYg5431Q0lyJuAfZDUTtRRsTEarfoxe4aoFefzGWWqn+lIIyGk/nIbtdr2nF3OtyGoqpOGrDBzqceBqyYqojx8aphMQsRiWqfvQprfqIb0VjRdmYoBHvbNLRnujCHY1zyys0Dg9QdKniMJEWpTs+bmwwN7FeLJge/emc11Zc77zttVBKAuP3dPTnKi518vMKR/bM+jbrjHjgYS6hvikGYm+BhLMCVxl872g+v/3wSg2bPtM19cA5MfYbjs5N40hXWNjVHkLEvOGDN2R5RhD6eW9NmsS35fHaCWNfNuGod2XzpjgH3taQEKMXBOeq3Ovtt9hoTMSnYoKkNTC5qIdN5Nhx4hlWbqaUPOhvqLfKCnCI6s89LhmSNjIS1z+ctn6VPzkXWbkX1VX6iMLCNQLuJKdXVeRgXOmQEfTMWw3E06y2rvVjCMdNP9Mw09s0PgZkXTBOdzdQO4auvGbFo4SeOekYlq9mgqciduTGbDlBbI0hXxUB2FFcJV3tp7AQ5PDzil0ur4I26EdwVD5GC7mA4dAVYpAja5ySj2URvT2w8oqeLozghcfvSupbjoulGg3zamxZtE0OnOkgw1oLOY5U0oRzb3jzGM1nUf0rpE7PunXluL1idxPSRHtAbwst4ukA8h6skF7oJfmRqzpQrdeWPy694ViTaYsuqRuD3lJOcxWBQ+o8vz2NpVYpWt/87LDmU4gZ7UYynjVEblkqzAGXXb8PpX8dTU2VcQis46AQsmtEa42KN9Ns+8oZhi2N5oOqSIhaxzYe/oQi6srgoZUBo81+iaH2qTUZHRCSvQdpu5+rwaTknwzAi2SUBHVYbd9buGnKvfB2BYwLdl2l7eclsGCnt0Bu3QNe4yDMhl+eMQmoDdyfQ2HmRJLxvtaWZU+obw7HxgPJQxt641d25DJnPRQP3qYIuHOQEuXhE9AKQfAUVHzK8qfWPhCbdsVq658LuGxLQVb9mhwy5VgucSKqaj+06bu5ee4CIRmTuEBw1yQZaWLZVX3+aog84rsv2cYlBUxFue9ljbiiH+9o48O7juJ2eDGcAG3MhhKg0P+rnp3tRav4niAzvOqj5Iphn1F/VgsIXl6yRGQDZVhBxiZ9I8Qi+Cf0oXSmLCSkDWh5WWDETn9O85YVTVmiNBgcJ1ZzPPaiM7+5waIExO3//cO6BcucaVFr9gIZeJu4jYaMWHOsiqMrlB41lsuM+kHFtwLRLIPY5irsgvmyzVbcd8Hxe4H4ZRjm8vB3ae0yOV3jmgvFs+M+tLB18gJgYKhcxCf+LWMnuMi15W/HBWmketLgSOg8VPZGqWPenn8OusYhYPFqOpMk1snXIdkMRDIYBiQcnlQOB5XAJqVNcqlr9OohvQQ2E/F8rE2O3GzzMgZZndp+u+WBQ25lc5zxy3mMLySL6vlqMR0UJfwES97stylxDYpZMMfw1zg6L0kBA90rrY0w4pUDpqXWRLFAPmTZlu1T/L+/Qf2FSPkrdgO1DNrBQWm7pb3EMDU+owo8sc2opL1ES8l47098VazuPayHIGBHeopKMdtrIA0ytve6pzVjjCQY1zbRTi+GrEs/ClnI51ZGbCkjcz3tS5lAsgsAoZZfkVKoh+pW5NVkKbLHnCvPpG/CiNhMoeOQ6Q8Fy+weVhxZTgjT9WYL5XnB3aQWtOkWxT1Rd13Qd3NndRo9Usb++A5pzfLBaMHwJEbxfgiXXgjDmAYd4el60CbOIt8iKZRvU84hB37p17dsKiK/nn5Ba0/5EtM6tb/ClQL7LWlt5pF83RxJkSZ/CeVbjAlRKeq8CuOZYeQUx4dHjghM6fl+bc1rhwZCLUvjP7OOmjYD3vkRZN+ckrO+zAX54/y4qK6DtW2RtQ20ft4gmksAHVBVC5nk8pzIzbswbnTaWbhwLVhHzl/g6/AzH2rs35Z1Ev1XZrnwPE3xdvy2a5xs1gcVZb77gQ4md1TLKVTAh6SMzZoYn3/l6B20r9gERxl7yzvh8aY25qgJfg3yB4OtPSd2YrTXXrKytNQdGpo3eBja13jdtfkJ/Pan4DzuAWcZ56LPsPDQraowkaVLIgR9oJPRrKkInMYF4nvKemWO263f4KIf7qBmSM5vISdL7AYmV8+EdlP6w5tUGU9U/kJbAk/hGoMhgD16yH7I+9AYDHJHfAIrJqoTJLdNUAmAvzfKJ7KhgX4xlYJhturlv7HA/UeppKQ4vN57/PuwPWoTsWPBEbsVGPvfTxPCG87jpO50CULjERMHrylw+l6Cc3x5Ow/KNtC89IV0bsWWGkI3MheBgf5kNqBPCmoHjJk/boJjaAzytzYWYE7hRwn5SISVwiEz1idR65MYqYXuEWT/oCRL2nyB225hHGVAwjoaiZbwW7SW+l73MepweWfdbpAklnIqd2QKErqR4yI2oNY1CYiCRyCMexphFdzqWJOUQGA/znhfNMJceGyQVbnCq8LD/vVIMDUacTUHuzlv6lbHhY+d9TmE7P5WQUx8+2O4n9hVzWLkb+L0PKDiaWjkoFlLgzzdPSJ2Kj+s3abpf+J4b6a0DQrRiCWA/lD80Fi8Zwirt6qRUBGJNAsou5w124AcE0UeqJFHCvte5ComMJOCP0xvkGyczggo3uzkYAtXVsH5tAkv88PzCA39RrGmYRAXpGgUstq/uL3xd/CdcpErSnBtAjY4Lw8GMgZWw503SXeJUXMmDJlCzVGyooBxrGv9HCl/7EVsTQv/36n6zlkm/vrNiHxNwOKUvhfqB0e7mB8vWAE+HA2WJSPNXmhKhRI7A+WIZF1Z5Y0E96t0IKYYr4o/kqYza2Sjnp7ck+lRqTwtsWnY6Kcph65fIB0LZAspESPefnBDBUx/Lueh29eNX5rSTeHpt/K4k3qI1ldwMnYgqOsK+DSKdeaTM/hR1kNNDChU9q+rB3jFtP1frkuexLlcPyDtSXj5YP0Wc6hbuJNRuInPVfcBe0BQMU2Ym9ukfEDGT99S+7j4soSvgWg0iop4RIb4xe85+MXtlkKCMlSf4lsDHr6TG7tyILexn/ohwpjPClGnfW//Xjz0Sp1FZK9dRzyTfOT00BEW4BtJDiHDlmBEhy92zAzmnR0m0SdzhRJZaqPyFu1EA+4AOcqAhgN/nH5IPLdrRzA/vi+sNJa/pH4rdPR0esI1JQpGAlfa6nNH3oYmPoYyLyHE8LXdGmQik2J83DI+/egqvU7/ZarodUVhlWvdEzOieZ3NawgE8c4DejKB5epfwAcZDWr3OYESjDVNspmxhBsHWQF9+jUw09/oWQa69BRilByJiWWuOKVaT3CPaTxJtWlY/G2xWoy3856Aj2fYwZ2qKhgwZ5fseSBvCx/deTEcNgbA1gdxMoX3MBECSncOQ5iF7KSuAsO18M3+c6RDWT+CD7ABmQNNSPx7DcXn40Qr6jqNviBsmMsCqWxHI+urUCf7MZq1+d89sFoBAhBgwopidmGJNbpecO3uoDFLo2V6GKLqZchy6ZeUCohyWlaIHY9t4fpm21+0ihMbSEc7Fnu+UnzGRvQvFpNyjyJPhySPYc4Nc6qNx8iYiDazOtL2lPmVFY3BGtuk97qbTYdXqfq763q1WoNoXnfh/l6F6Z53xFybvb/LQ1lFSBsDxS3keZuy/gXQuBZPl6SOTfadRLCC+/UH2cKB/unHHh3O/fAam6VLUIk4re+qT+KI/ietqW4+9zvFjEpcZWqFdRbTtiYP+tQ1IG1HOKbNQqwc4XVQsgK46vCHdaqwqQpx4SWCrSlEXAL1NqjRdbih6SwAPlqbhqHxQDrG2UetAdRtwWTMMLt7B7wg84XL9OhJi/5kysM+1GRoixiCSRPF8Ar9kPFTUNKSeNnpKqh6XM6T5TTJ/TuQ5aMCdZTaK48HXLhEkNFpMRDBitGDHm6N7G9y6AYOVzHwf0RSWZR7pgmEhAX3nuq3LH5n+rGmUWnJduAiEzFcmCKVa6IoxtltXW2Lvka8pKtX6zUsarVkKyTfd1uTX2IsYXzgiSYMpXEcfMwPkmPYECpRZuBUSOyl6rhp7YcP/IFqwtKcUOOKvpLtL7NolePQP4aW0TmBYhmMRRfZDiMVNlu4WdspWlfROP+VOHnV095mca6txIbsWcczIH9mWI92flI4NsoA2sHzrEsGSgg5StEUa5b7oImHqa+7MMcW9DxBBTleBgx7IUGLaEUmg35JGHJMQBOzCKtJt0M75k/A5AVd2y2BRhBPzMmnEpci1S0SX17UbdUDZg7+sYrHSZ89WvP8zqcvLB4y0doeU+t/sckHbgyLhwD+tb+Cunks/rMen8VPaye+0o0gFd82ahxic43OhnIhUY931To39fgJhUbaB++rlpuGY4D0aMZ7ADOQB53JkenYnnwSuqMjfp4MjjktqpVQHDMd/FQSbu37S3AjgDxAURqB2aw8KKzqjiKY/DJcT7KNIjAvsy3NTw3DyxWKM1PFJMYzo8vZXGuR4V10bcczc/c+umo9jPSNHon6g+D1Lc4rCvSUvzyTcOG76g+fkp5Ae0EaNHpbEuMd8W1VszCiDQHK7AioFCjfCAMXSHnsQBCZuT9biux+z/+V6s9YSrgHIaGrpIOHAeBSCPWypaa1RvWjVgd9wx6siQ0wljvVOzWagkDSAFoaHnnoBlvFMs/m4shwRoq7wiLgQsn7OPdT6GAjOnwkSiZqR28JrfHljgvupEFkhNVJSnH2RuFpCHxStPcUzIxiskER017jc957KwasHQGD/dao+D3yIzSznwXBVZRz4viHQxk3oZBsLzvKxxagoPDEnPJ84+SB6AuN62gY6nKjjtcGyp3favS3c6T2NFeb8eTxC65y1kqo/vHL3xmHcCpkkYVyw+cM2zd7xClt9gRTwqU2RSS/djlkwc2acPrr5bKddk7DuVw4nGEOrF67NswMlg3gvBrfhVNuYyjf4wwENTI0Y+rfcePSRWPVuzL4P3EpT1HeWLxf2Ag+OduX+7TI8osLT9DBJUF4hEyeEH+aS8c5DCbhQe59kOcgoM0af2mmmy7hcTNxuPKUwQxDW+NmdmyekNRhGIQAJvqqfteSGeVQq+LEKlHN9MxXFTLLDg7K+7gTjoCMM0uxB3rXX+UFAfmW7as45d05GCTwa7xtV9R2Xmn5lIebkDhCoNcIQcNQycwS5kPQsCogMAwuH8yxB5IaSMhpu1JHqY3pCsq8XBLJ5pZ4l4kkjItjoLJh90pPFe8CkGCeT30U0sUVSl2+6iLYSaXPthDJFbUB/sg/2fsLXbejJyqnzjI58bNwjvDFZJKtE/hG+INiboJv86dl5ondMMW2OkncN5U/F4MWb//KjNYbTBvhHofTq51gWsKQ7Iuv7aLzT+AeijkgxXsQ1ZhkjXteorhXPjRQTmzryhiMSVIQCl6RI0aVg/3GbNFbrlmnEDoKMBB3bc+nF/AEIP2F9SiLAtykQlx2qwvbqb6z/xdkwCEs5CzSGrPxshDj1nMidZW+3qfwxspS6bCA96zysdQhdE8BU544sodwhxFFzD9+MuS/gTf7/quKHMcLlgNm3O2HNcfFAiAy82MqNwcI++vX2wef/I93Xgq/BUtIujHBCyjv9oMn0LGlFG/SINxWQTN7iFKFumimld/Ahk2W3IX63HqmOrKVVFj76b60PQgoKFOp95szDChqKohckeeuWJsxf+4hc/TKHdEthttx238zhfTYz14+su4s/JNVuxL66GF6mORshxtoY5GuQLc0bJbdGrHw+jMOpvti8LCpZKv2xWepN5huzvV6mBT+IzLtB9kgDuDeZBSU6CUJxixMEhXj+roPwCad+DRbGUT99wCozX4oHqPkYLboJBzfibDS1IUb7pSX0cZdYT6TgM1uMrE/KcMsA+tVP0b8sQk2xEAZZj0eaXTdhZSGqzddnRGw3XhoY/Kxzz3QF0PK7QEfPZt3+YEobBTCmYpXXrMQhNu5xDBSt5FMqjZOx/3PmQUYBZMlBbRM7zjYzRvJId7kYH7/RMlGgx6QFsNNSlbr7ZdCNJKJubgKHNF2jY6YDTAJFvpwg1OTlhXjzP0cHZK0bknMEGcCBrEeSwGZ4k2UScfXvG+4TSgxVECA/YVkzsCpt5cEB8ySjG4tuv4w5Qp4fqK5R8IXxdAwjAM11astFAiQicnlsmA0cWtH87rqtYnlOUq8X9sOtdWbcI8X83Ayg1+0bR5mCrYAI1NGbY8JvVMcg/BsmhEZQROX9+4ITtF8gYriBSoNpL4k3FAQjyLII9Bj552opt3SVkh7eKOKiMIKfFXk9VdxJfVr6g+wKcbmBULBtHEdBOLtPcmusAgj6fYOnnkjxN+QR4hm/qLcgjqrJwsgdGkgwtKU7Gw4pV3i3lCIpxFaAxNgFUT/UgWZwVaxvn9AbdHV50jXoDfhmYeAcCF+5R1eQc15XjHIyR9DzIs8h8FMZ4Qg/S1bYME34c6Yuy6L9wbWXuaOcXB5hCkxieInsYkDIgCYSLRzh2FhhMQwrl1s0wAOAmD1DIgvD/9jpbUAHVs6DcHQp/9nXSwhy2AyHjYWkNGlqalY0ckVtxuwz4je0/W9BrqblPEuzwwa3FmuM/FVZTSOojXzIjYvdTuC/Nlw4GrySNy2qyrPzeqVYp5RG4CFljcGnFDyGgihqF5FdkGiIpwD3LdpzawKwOlHqMm8G3h0hlPx2eqPek37OSovoZ5SrrXyfmQ4ViNIkjmZPME9iR1NB5yJZLbV1rsH8YhU0JVD6ahGdIeR6ZkXhUz2hmPqReXFOvN4VscRiB0YfWvTixCfvjONU6AfFw3msyCiRRoZ7QlvD2nro6uxWg9kcMG81OgUzbVSo35M0aOC+xjSxpMJE9he+Vqqxz/SeYL+jWyR38rTuajEvhjujox2mgOMpRccRTrChsJyJTHbqqyMZlztsA00bTfp7gRybT258d6rC+JhIEyLxetSw12iexep8/YdbIh4MlcBjI7/xN95AiO/OSJMOC/HR8qhD+hzgzlVg9ChXbhRGbKZL8CEvkVgNMjNTOMkd4BNeqrDaEiChhLUcnT2UnLUtahBS4h0bhNd3TOzzSL1DN46wtOAstHQxQCJQwrt8ov/0LkBVLgYD1eYEWSmo6xUhmolbtFPTQjeO6Uo/QE6DQP0vOBp61QEXhRHeX5lNiwZvmyR4rKQpw/AVV+rQG1qjYV3aJycnx42MHiAtP2MRsNwVHbC6uPWvfDLH/YZsEgMu9oLDCJW0jYyq4rQ0Re28Q+/qW7rIuYEDM3oDSLg0k6f8x8u+kO898kGWL+Zdo9L3igMqMtFcUO+UL6L9WOpD7zDb8xxYNG+Ww/ldl+opBHhFawTZYRpbt5B1tp/2zayqHKgpJHMcl2NlkrrTbnP1K542Wokg17rrb1D9e69ROuH8L8KhrQgxJwWK+UFRatA64wRi2qtCDidlCokjoXOWEOWoeTQyKaxBxcNGXH0XShSu1qEUWt8uQztYwZtgjq0bnVSvg3nRaKPyu1oOfGs46jfLkBPknbgUIpFxmgz/EOJ4J7TeQ9OcTD6PCmb1XSeHlwxySpXPpPAtbC8QWcNyaVPV07GAAGgqxOlnNgH9DOP7tGuJN8SyhGE8xZ+ZEQlG6Mnr9asvrDI1ValzF6CTAsnuKD55eKolO1W4yLYFaSxQbJS4cTHnAA55nFuGgrllHio4uZ4GcTXGimFoOOn16o4/01eKUrzJnZG9hXS365p/yWyHr3QSrQbM9UO8WgzxTXN/Rw/OKPUBqK8wPIaUqgnLU6lewgz1lkQ+BzaJPZNEGzRnIK8D0ChRmAJetwJTsNJqXwJwjM9806wa5GQXbKDwUTaUnws++aE6QSkRPQq0c5/DVWKevK2PDnIKmoYBYqqT7grewJ1uoL1fvdc21ea3GE+Xs0QAA==',
    'room-lmao': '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',
    'room-gp': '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',
    'room-rapid8': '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',
    'room-frcc': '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',
}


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


def top_bar(mark, user, pills="", links=""):
    """The corner of every page. The whole of it is the way back to the realm."""
    label = ('Real Humans &middot; <b>%s</b>' % mark) if mark else "Real Humans"
    return ('<header class=top><a class=brand href="/" title="Back to the realm">%s</a>'
            '<div class=spacer></div><span class=pill>@%s</span>%s%s</header>'
            % (label, esc(user.display or user.lichess_id), pills, links))


def realm_page(user, payload, admin=False, banner="") -> str:
    links = (('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    pills = ('<span class="pill acc">Tier %d &middot; %s</span>'
             % (payload["tier"], esc(payload["tier_name"])))
    body = (REALM_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("Realm", user, pills, links))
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
    <img src="/art/room-%s.webp" alt="" loading=lazy>
    <div class=rbody><span class=rlabel>%s points &middot; best %s</span>
      <h3>%s</h3><p>%s</p>
      <span class=rgo>%s</span></div>
  </a>""" % (room["key"], accent_of(room["key"]), room["key"],
             fmt(room["stats"]["points"]), fmt(room["stats"]["best"]), esc(room["name"]),
             esc(room["blurb"]),
             ("%d ready to claim" % mine) if mine else ("Enter" if room["stats"]["battles"]
                                                        else "No battles yet")))
    body = (PALACE_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("Palace of Quests", user, pills, links))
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
            .replace("__RESET__", (reset_form() if admin else "")))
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

<a class=passcard href="/quests/pass">
  <div class=passart><span>XP</span><span>PASS</span></div>
  <div class=rbody><span class=rlabel>__PASSOPEN__ &middot; __PASSTOTAL__ at your tier</span>
    <h3>The golden pass</h3>
    <p>A hundred levels, claimed by hand, fed only by quest XP. A whole Booster every fourth
    level, a pack every twenty-fifth, and the whole shelf at the hundredth.</p>
    <span class=rgo>Climb it &rarr;</span></div>
</a>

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
<p><b>XP, and only XP, feeds the pass.</b> A small quest pays about a hundred, a ladder six
hundred, a monument two thousand, at every tier, so an Inner Member walks the pass as fast as
an Elder does. Tier buys bigger prizes, not faster XP.</p>
</details>
<footer>Real Humans &middot; Palace of Quests &middot; points are the score Lichess shows</footer>
"""


# --------------------------------------------------------------------------- the room page
def _quest_card(q) -> str:
    prog = q["progress"]
    ink = TIER_STYLE[q["tier"]]["ink"]
    glyph = TIER_STYLE[q["tier"]]["glyph"]
    mini = ('<button class="qmini" type=button data-claim="%s">Claim</button>' % q["key"]
            if prog["done"] and not q["claimed"] else "")
    return ("""<article class="qcard%(done)s" data-key="%(key)s" data-tier="%(tier)d"
  data-bits="%(bits)d" data-xp="%(xp)d" data-effort="%(effort)d" data-pct="%(pct)d"
  data-done="%(isdone)d" data-claimed="%(isclaimed)d" style="--ink:%(ink)s"
  tabindex="0" role="button" aria-label="%(name)s">
  %(mini)s
  <div class=flip>
    <div class="face front"><span class=qname>%(name)s</span>%(glyph)s</div>
    <div class="face back"><b>%(bitsx)s</b><span>BITS</span>
      <span class=qxp>%(xpx)s XP</span><span class=qpc>%(pct)d%%</span></div>
  </div>
</article>""" % {"done": " done" if q["claimed"] else "", "key": q["key"], "tier": q["tier"],
                 "bits": q["bits"], "xp": q["xp"], "effort": q.get("effort") or 0,
                 "pct": prog["pct"], "isdone": 1 if prog["done"] else 0,
                 "isclaimed": 1 if q["claimed"] else 0, "ink": ink, "mini": mini,
                 "name": esc(q["name"]),
                 "glyph": ('<i class=tierglyph>%s</i>' % glyph) if glyph else "",
                 "bitsx": fmt(q["bits"]), "xpx": fmt(q["xp"])})


def _tier_rows(room) -> str:
    out = []
    for t in sorted({q["tier"] for q in room["quests"]}):
        qs = [q for q in room["quests"] if q["tier"] == t]
        style = TIER_STYLE[t]
        out.append("""<section class=tierrow data-tier="%d" style="--ink:%s">
  <h3 class=tierhead><span class=tiername>Tier %d &middot; %s</span>%s<span class=tierrule></span></h3>
  <div class=cardgrid>%s</div>
</section>""" % (t, style["ink"], t, esc(QUEST_TIER_NAME[t]),
                 ('<i class="tierglyph big">%s</i>' % style["glyph"]) if style["glyph"] else "",
                 "".join(_quest_card(q) for q in qs)))
    return "".join(out)


def room_page(user, board, room_key, admin=False, banner="") -> str:
    room = [r for r in board["rooms"] if r["key"] == room_key][0]
    links = ('<a class="btn crumb" href="/quests">Palace of Quests</a>'
             '<button class="btn" id=mystats type=button>My stats</button>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    quests = room["quests"]
    tiers = sorted({q["tier"] for q in quests})
    tier_opts = '<option value="0">Every tier I can see</option>' + "".join(
        '<option value="%d">Tier %d &middot; %s</option>' % (t, t, esc(QUEST_TIER_NAME[t]))
        for t in tiers)
    data = {"room": room_key, "name": room["name"], "tier": board["tier"],
            "plural": room["unit_plural"], "isAdmin": bool(admin),
            "quests": [{"key": q["key"], "name": q["name"], "line": q["line"],
                        "bits": q["bits"], "xp": q["xp"], "tier": q["tier"],
                        "kind": q["kind"], "items": q["items"],
                        "note": q["progress"].get("note") or "",
                        "pct": q["progress"]["pct"], "have": q["progress"]["have"],
                        "need": q["progress"]["need"],
                        "done": q["progress"]["done"], "claimed": q["claimed"]}
                       for q in quests]}
    stats = room["stats"]
    body = (ROOM_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__ACCENT__", accent_of(room_key))
            .replace("__TOP__", top_bar(esc(room["name"]), user, "", links))
            .replace("__TEST__", TESTBAR)
            .replace("__IMG__", room_key)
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
  <img src="/art/room-__IMG__.webp" alt="">
  <div class=rbody><span class=rlabel>Room</span><h1>__NAME__</h1>
    <p class=rhint>__BLURB__</p>__RULE__</div>
</div>
<div class=qstats>
  <div><span>points</span><b>__POINTS__</b></div>
  <div><span>__PLURAL__ with points</span><b>__COUNT__</b></div>
  <div><span>best battle</span><b>__BEST__</b></div>
  <div><span>longest run</span><b>__RUN__</b></div>
  <div><span>battles on record</span><b>__BATTLES__</b></div>
</div>

<div class=toolbar>
  <label>Tier <select id=fTier>__TierOpts__</select></label>
  <label>Sort <select id=fSort>
    <option value="effort">Difficulty</option>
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
      <div class=spacer></div><button class="btn qd-x" type=button id=dlgX>&times;</button></div>
    <h2 id=dlgName></h2>
    <p class=qline id=dlgLine></p>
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

/* ---- the flip, then the overlay ---------------------------------------------------- */
function payLine(q){
  var items = (q.items || []).map(function(i){ return i.emoji + ' ' + esc(i.name) + ' x' + i.qty; });
  return '<b>' + money(q.bits) + ' BITS</b> <span class=hint>' + money(q.xp) + ' XP' +
    (items.length ? ' &middot; ' + items.join(' &middot; ') : '') + '</span>';
}

function openQuest(key){
  var q = Q[key];
  if (!q) return;
  OPEN = key;
  var card = document.querySelector('.qcard[data-key="' + key + '"]');
  if (card) $('dlg').style.setProperty('--ink', card.style.getPropertyValue('--ink'));
  $('dlgChip').textContent = q.kind === 'mega' ? 'Monument' : ('Tier ' + q.tier);
  $('dlgName').textContent = q.name;
  $('dlgLine').textContent = q.line;
  $('dlgPay').innerHTML = payLine(q);
  $('dlgRes').innerHTML = '';
  $('dlgBusy').textContent = '';
  paintDialog();
  $('mask').className = 'qmask on';
  $('mask').setAttribute('aria-hidden', 'false');
  setTimeout(function(){ var el = $('dlgIds'); if (el && !q.claimed) el.focus(); }, 60);
}

function closeQuest(){
  OPEN = null;
  $('mask').className = 'qmask';
  $('mask').setAttribute('aria-hidden', 'true');
  document.querySelectorAll('.qcard.flipped').forEach(function(c){ c.classList.remove('flipped'); });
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
    var pc = card.querySelector('.qpc');
    if (pc) pc.textContent = q.progress.pct + '%';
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
      setTimeout(function(){ if (c.classList.contains('flipped')) openQuest(key); }, 230);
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
    if (Q[key] && !Q[key].claimed) { on.classList.add('flipped'); openQuest(key); }
  }
});
wire();
listing();
"""


# --------------------------------------------------------------------------- the pass
def pass_page(user, board, admin=False, banner="") -> str:
    links = ('<a class="btn crumb" href="/quests">Palace of Quests</a>'
             '<button class="btn" id=mystats type=button>My stats</button>'
             + ('<a class=btn href="/admin">Admin</a>' if admin else "")
             + '<a class=btn href="/logout">Log out</a>')
    rows, nxt = [], None
    for row in board["pass"]:
        if not row["claimed"] and nxt is None:
            nxt = row["level"]
    for row in board["pass"]:
        level = row["level"]
        state = "taken" if row["claimed"] else ("open" if row["open"] else "locked")
        if level == nxt:
            state += " next"
        if level == PASS_LEVELS:
            state += " final"
        elif level in PASS_PACKS:
            state += " pack"
        elif level % 4 == 0:
            state += " small"
        items = "".join('<span class=pi><i>%s</i>&times;%d</span>' % (i["emoji"], i["qty"])
                        for i in row["items"])
        kind = "plain"
        tag = ""
        if level == PASS_LEVELS:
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
        rows.append("""<div class="plevel %(state)s" data-level="%(level)d" data-kind="%(kind)s">
  <div class=pdot><span>%(level)d</span></div>
  <div class=pcard><div class=pline><b>%(bits)s BITS</b>%(items)s%(tag)s</div>
    <div class=pat>opens at %(at)s XP</div></div>
  <div class=pact>%(act)s</div>
</div>""" % {"state": state, "level": level, "bits": fmt(row["bits"]), "items": items,
             "kind": kind, "tag": tag, "at": fmt(row["at"]), "act": act})
    pct_from = board["level_at"] or 0
    pct_to = board["next"]["at"] if board["next"] else (board["level_at"] or 0)
    pct = (100 if not board["next"] else
           max(0, min(100, 100.0 * (board["xp"] - pct_from) / max(1, pct_to - pct_from))))
    mine_total = pass_total(board["tier"])
    if board["tier"] < 7:
        above = pass_total(board["tier"] + 1)
        mult = ('<b>A whole pass at tier %d is worth about %s BITS.</b> At tier %d it is about '
                '%s. The money is counted when you claim, so if a promotion is within reach it '
                'is worth leaving these levels sitting here until it lands.'
                % (board["tier"], fmt(mine_total), board["tier"] + 1, fmt(above)))
    else:
        mult = ('<b>A whole pass at tier 7 is worth about %s BITS</b>, the top of the ladder, so '
                'nothing is waiting above this one.' % fmt(mine_total))
    body = (PASS_PAGE
            .replace("__CSS__", PALACE_CSS)
            .replace("__TOP__", top_bar("XP Pass", user, "", links))
            .replace("__TEST__", TESTBAR)
            .replace("__LEVEL__", str(board["level"]))
            .replace("__LEVELS__", str(PASS_LEVELS))
            .replace("__XP__", fmt(board["xp"]))
            .replace("__TOTAL__", fmt(PASS_TOTAL))
            .replace("__MULT__", mult)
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
  <p class="rhint centre">__LEVELS__ levels, fed only by quest XP, claimed by hand, and nothing
  expires. Every fourth level hands over a whole Booster, every twenty-fifth is a checkpoint pack,
  and the hundredth is the whole shelf at once. Hover any level to see exactly what it holds. The
  levels past the end are already being written.</p>
  <div class=passsum>
    <div><b id=pLevel>__LEVEL__</b><span>level</span></div>
    <div><b id=pXp>__XP__</b><span>XP of __TOTAL__</span></div>
    <div><b id=pOpen role=button>__OPENNUM__</b><span id=pOpenLab>ready to claim</span></div>
  </div>
  <div class=pbar><i id=pFill style="width:__PCT__%"></i></div>
  <div class="hint centre" id=pNext>__NEXT__</div>
</div>
<div class=passmult>__MULT__</div>

<div class=pass id=passList>__ROWS__</div>
<div class=passend>More levels are being cut. When they are ready they will stand here, under
  the last bundle.</div>
<footer>Real Humans &middot; XP Pass &middot; __TOTAL__ XP from level 1 to __LEVELS__</footer>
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
.roomcard{display:flex;flex-direction:column;border:1px solid var(--line);border-radius:18px;
  overflow:hidden;text-decoration:none;color:var(--ink);background:#12100c;
  transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}
.roomcard:hover{transform:translateY(-3px);border-color:var(--acc);
  box-shadow:0 20px 50px -30px var(--acc)}
.roomcard img{display:block;width:100%;height:auto;aspect-ratio:16/9;object-fit:cover}
.rbody{padding:14px 16px 16px}
.roomcard h3,.passcard h3{font-family:Georgia,serif;font-weight:400;font-size:1.2rem;
  margin:4px 0 6px;color:var(--acc)}
.roomcard p,.passcard p{color:var(--muted);font-size:.86rem;margin:0 0 10px}
.rlabel{font-size:.66rem;letter-spacing:.12em;text-transform:uppercase;color:var(--muted)}
.rgo{font-size:.84rem;color:var(--acc)}

.passcard{display:flex;gap:18px;align-items:center;margin-top:18px;padding:16px;
  border:1px solid rgba(247,215,122,.45);border-radius:18px;text-decoration:none;
  color:var(--ink);background:linear-gradient(120deg,rgba(247,215,122,.10),rgba(247,215,122,.02)
  55%,rgba(255,255,255,.01))}
.passcard:hover{border-color:#f7d97a}
.passart{flex:none;width:96px;height:96px;border-radius:14px;display:flex;flex-direction:column;
  align-items:center;justify-content:center;gap:2px;
  background:linear-gradient(160deg,#f7e3a3,#c9a43c 55%,#8a6620);color:#2a1e06;
  font-family:Georgia,serif;font-weight:700;letter-spacing:.06em;
  box-shadow:0 10px 30px -14px #f7d97a}
.passart span{font-size:.95rem}

.btn.crumb{border-color:rgba(230,183,104,.45);color:var(--acc)}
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
.tierglyph{font-style:normal;font-size:.95rem;line-height:1}
.tierglyph.big{font-size:1.15rem}
.cardgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(158px,1fr));gap:12px}

/* ---- a quest card: name on the front, numbers on the back, flips on a click ----- */
.qcard{position:relative;height:118px;border-radius:14px;cursor:pointer;perspective:900px;
  border:1px solid var(--line);background:#12100c;
  box-shadow:inset 0 0 0 1px var(--line);
  border-color:var(--ink);
  background:linear-gradient(180deg,rgba(255,255,255,.05),rgba(255,255,255,.012))}
.qcard.done{opacity:.45}
.qcard .flip{position:absolute;inset:0;transform-style:preserve-3d;
  transition:transform .5s cubic-bezier(.3,.8,.3,1)}
.qcard.flipped .flip{transform:rotateY(180deg)}
.face{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;
  justify-content:center;gap:5px;padding:14px 12px;border-radius:13px;
  backface-visibility:hidden;-webkit-backface-visibility:hidden;text-align:center}
.face.front{border-radius:13px;
  background:linear-gradient(180deg,rgba(255,255,255,.05),rgba(0,0,0,.18))}
.face.front:after{content:'';position:absolute;inset:0;border-radius:13px;
  background:var(--ink);opacity:.07;pointer-events:none}
.face.back{transform:rotateY(180deg);background:#0b0a07;border:1px solid var(--ink)}
.qname{position:relative;z-index:1;color:var(--ink);font-size:.92rem;line-height:1.25;
  max-height:3.7em;overflow:hidden;
  display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical}
.face .tierglyph{position:absolute;top:6px;left:8px;opacity:.8}
.face.back b{font-family:Georgia,serif;color:var(--ink);font-size:1.05rem}
.face.back span{color:var(--muted);font-size:.72rem;letter-spacing:.06em}
.face.back .qxp{color:var(--ink);opacity:.8}
.qmini{position:absolute;top:6px;right:6px;z-index:3;padding:3px 9px;font-size:.7rem;
  font-weight:700;border-radius:8px;border:0;color:#241a05;letter-spacing:.04em;
  background:linear-gradient(180deg,#ffe9a8,#d8b25a);box-shadow:0 4px 12px -6px #000}
.qmini:hover{transform:none;filter:brightness(1.08)}

/* ---- the hand-in overlay -------------------------------------------------------- */
.qmask{position:fixed;inset:0;z-index:80;display:none;align-items:center;justify-content:center;
  padding:18px;background:rgba(5,4,3,.76)}
.qmask.on{display:flex}
.qdlg{width:min(660px,100%);max-height:88vh;overflow:auto;background:#12100c;
  border:1px solid var(--ink,var(--acc2));border-radius:18px;padding:20px 22px 22px;
  box-shadow:0 40px 90px -40px #000, 0 0 0 1px rgba(255,255,255,.04) inset;
  animation:pop .22s ease-out}
@keyframes pop{from{transform:scale(.94);opacity:0}to{transform:scale(1);opacity:1}}
.qdlg h2{font-family:Georgia,serif;font-weight:400;font-size:1.42rem;margin:8px 0 4px;
  color:var(--ink,var(--ink))}
.qd-head{display:flex;align-items:center;gap:10px}
.qd-x{padding:2px 10px;font-size:1.05rem;line-height:1.3}
.qchip{font-size:.6rem;letter-spacing:.1em;text-transform:uppercase;color:var(--muted);
  border:1px solid var(--line);border-radius:6px;padding:1px 6px;font-weight:400}
.qline{color:var(--muted);font-size:.9rem;margin:3px 0 0}
.qbar{height:6px;border-radius:99px;background:rgba(255,255,255,.08);overflow:hidden;
  margin:12px 0 6px}
.qbar i{display:block;height:100%;border-radius:99px;
  background:linear-gradient(90deg,var(--acc2),var(--ink,var(--acc)));transition:width .45s ease}
.qnote{color:var(--muted);font-size:.78rem;font-variant-numeric:tabular-nums}
.qd-pay{margin:12px 0 16px;padding:10px 12px;border:1px solid var(--line);border-radius:12px;
  background:rgba(255,255,255,.02)}
.qd-pay b{font-variant-numeric:tabular-nums;color:var(--ink,var(--acc))}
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
  .qcard .flip{transition:none}
}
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
    """One of the nine pictures. Immutable, so the browser keeps it for a year."""
    blob = ART.get(name)
    if not blob:
        return Response("no such picture", status_code=404)
    return Response(base64.b64decode(blob), media_type="image/webp",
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
    """The quests half of the same card: the tier, the pass, and the seven rooms."""
    tier = quest_tier_of(db, user)
    claimed = claims_of(db, user.id)
    rooms = []
    for room in QUEST_ROOMS:
        stats = room_stats(db, user.id, room["key"])
        mine = [k for k in claimed if k.startswith(room["key"] + ".")]
        rooms.append({"key": room["key"], "name": room["name"],
                      "unit": room["unit"],
                      "unit_plural": "days" if room["unit"] == "day" else "battles",
                      "points": stats["points"], "count": stats["count"],
                      "best": stats["best"], "battles": stats["battles"],
                      "claimed": len(mine)})
    xp = xp_total(db, user.id)
    bits = int(db.execute(select(func.coalesce(func.sum(QuestClaim.bits), 0))
                          .where(QuestClaim.user_id == user.id)).scalar() or 0)
    return {"tier": tier, "tier_name": QUEST_TIER_NAME[tier],
            "tier_long": QUEST_TIERS[tier - 1]["long"],
            "xp": xp, "level": pass_level(xp), "claimed": len(claimed),
            "pass_done": len(pass_taken(db, user.id)), "pass_levels": PASS_LEVELS,
            "bits": bits, "rooms": rooms}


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
        "quests": quest_card(db, user),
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
    return Response(pass_page(user, board, admin=admin, banner=view_banner(request)),
                    media_type="text/html")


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

