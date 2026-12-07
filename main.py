"""
Real Humans · Mystery BITS
==========================

One file. FastAPI + SQLAlchemy + openpyxl. Nothing else, because it has to be
pasted into a web editor by hand.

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
* the XP pass        = 40 levels fed only by quest XP, paid by hand, and rewards that arrive
                       quickly at the start, thin out in the middle and get heavy at the end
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
    "legacy_x3": {"name": "x3 Legacy Booster", "column": "legacy_x3_booster",
                  "emoji": "\U0001F6E1\uFE0F", "code": "1f6e1"},
    "legacy_x5": {"name": "x5 Legacy Booster", "column": "legacy_x5_booster",
                  "emoji": "\U0001F52E", "code": "1f52e"},
    "legacy_token": {"name": "Legacy Token", "column": "legacy_tokens", "emoji": "\U0001FA99",
                     "code": "1fa99"},
}
# Columns H .. R of the export, in order.
PRIZE_KEYS = ["static_logo", "moving_logo", "custom_prefix",
              "bits_x2", "bits_x3", "bits_x5", "bits_x10", "bits_x20",
              "legacy_x3", "legacy_x5", "legacy_token"]
# H, I, J stay the three things the sheet has always had; K to R are the boosters.
SHEET_PRIZE_COLUMNS = ["static_logo", "moving_logo", "custom_prefix"]

# A fragment turns into the booster of the same name, three at a time.
FRAGMENTS = {
    "frag_x2": "bits_x2",
    "frag_x3": "bits_x3",
    "frag_x5": "bits_x5",
    "frag_x10": "bits_x10",
}
FRAGMENT_ORDER = ["frag_x2", "frag_x3", "frag_x5", "frag_x10"]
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


def give_fragment(db, user_id, key, count=1, spin_id=None):
    """Add fragments and hand over a Booster for every three of them.

    Returns (boosters_made, fragments_left_over).
    """
    row = db.execute(select(Fragment).where(Fragment.user_id == user_id,
                                            Fragment.key == key)).scalars().first()
    if not row:
        row = Fragment(user_id=user_id, key=key, count=0)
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
]


def column_ddl(table, column, kind, dialect="sqlite") -> str:
    stamp = "TIMESTAMP" if dialect == "sqlite" else "TIMESTAMP WITH TIME ZONE"
    types = {"stamp": stamp,
             "bool": "BOOLEAN DEFAULT FALSE" if dialect == "sqlite" else "BOOLEAN DEFAULT FALSE",
             "wheel_number": "INTEGER DEFAULT 1",
             "short_text": "VARCHAR(48) DEFAULT ''"}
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
        have = {t: {c["name"] for c in inspect(engine).get_columns(t)}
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


def page(body, title="Real Humans · Mystery BITS", wheel=1):
    return ("<!doctype html><html lang=en><head><meta charset=utf-8>"
            "<meta name=viewport content='width=device-width,initial-scale=1'>"
            "<title>%s</title><style>%s</style></head><body data-w=\"%d\">"
            "<div class=wrap>%s</div></body></html>"
            % (esc(title), CSS, int(wheel or 1), body))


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


def index_page(user, payload, delta):
    js = (WHEEL_JS
          .replace("__DATA__", json_for_script(payload))
          .replace("__CODES__", json_for_script(EMOJI_CODES)))
    # The stats card is for everyone, the admin link is not. Both sit on the right, the same
    # way round on every page.
    nav = ('<a class=btn href="/quests">Quests</a>'
           '<button class="btn" id=mystats type=button>My stats</button>'
           + ('<a class=btn href="/admin">Admin</a>' if is_admin(user) else ""))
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
    return page("""
<header class=top><div class=brand>Real Humans \u00b7 <b>Mystery BITS</b></div>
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
       STATS_MODAL, MY_STATS_JS))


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
<header class=top><div class=brand>Real Humans \u00b7 <b>Mystery BITS</b></div></header>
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


def item_name(key):
    return (ITEMS.get(key) or {}).get("name", key)


def item_emoji(key):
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


def admin_guard(request, db):
    user = current_user(request, db)
    if is_admin(user):
        return user
    if ADMIN_KEY and hmac.compare_digest(request.headers.get("x-admin-key", ""), ADMIN_KEY):
        return user
    return None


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
<a class=btn href="/quests">Quests</a><a class=btn href="/">Site</a></header>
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
</style>
<div id=pmodal role=dialog aria-modal=true aria-label="Player">
  <div class=pm-card>
    <div class=pm-head>
      <span class=pm-name id=pmName>&mdash;</span>
      <span class=pill id=pmRank></span>
      <span class=pill id=pmTitle></span>
      <button class=pm-x id=pmClose type=button>Close &times;</button>
    </div>
    <div class=pm-wheels id=pmWheels></div>
    <div class=pm-sum id=pmSum></div>
    <div class=pm-two>
      <div>
        <div class="lab pm-sec">Fragments, kept for good</div>
        <div id=pmFrags></div>
      </div>
      <div>
        <div class="lab pm-sec">Owed now</div>
        <div id=pmOwed></div>
        <div class="lab pm-sec">Won in total</div>
        <div id=pmEver class=hint></div>
      </div>
    </div>
    <div class="lab pm-sec">Spins</div>
    <div class=pm-table>
      <table>
        <thead><tr><th>When</th><th>Wheel</th><th>Wager</th><th>Landed</th><th>Status</th>
          <th>Cost</th><th>Paid / owed</th></tr></thead>
        <tbody id=pmBody></tbody>
      </table>
    </div>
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
  async function open(url){
    var r = await fetch(url, {cache: 'no-store'});
    if (!r.ok) { alert('Could not load those stats.'); return; }
    var d = await r.json(), s = d.summary;
    document.getElementById('pmName').textContent = '@' + d.display;
    document.getElementById('pmRank').textContent = d.rank || 'no rank';
    document.getElementById('pmTitle').textContent = d.title || 'no title';
    document.getElementById('pmWheels').innerHTML = d.progress.map(function(p){
      var open = p.unlocked;
      return '<div class="' + (open ? '' : 'off') + '">' + p.numeral + ' \u00b7 ' + p.name +
        '<br><b>' + (open ? 'open' : 'locked') + '</b> \u00b7 ' +
        money(p.have) + ' / ' + money(p.need) + ' ' + p.unit + '</div>';
    }).join('');
    document.getElementById('pmSum').innerHTML = [
      ['Spins', money(s.spins)], ['Collected', money(s.collected)],
      ['Left early', money(s.forfeited)], ['Staked', money(s.staked)],
      ['Paid back', money(s.won)], ['Net', money(s.won - s.staked)],
      ['Biggest win', money(s.best)],
      ['Quest XP', money(d.quests ? d.quests.xp : 0)],
      ['Quests claimed', money(d.quests ? d.quests.claimed : 0)]
    ].map(function(p){
      return '<div><span>' + p[0] + '</span><b>' + p[1] + '</b></div>';
    }).join('');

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
    pm.classList.add('on');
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
    {"key": "ultra", "name": "Ultrabullet", "unit": "day", "pace": 25,
     "match": ("ultra",), "blurb": "Fifteen minutes of reflexes. Points come fast here."},
    {"key": "rl", "name": "Rapid League", "unit": "battle", "pace": 15,
     "match": ("rapid league",), "blurb": "The numbered league editions, one at a time."},
    {"key": "bundes", "name": "Bundesliga", "unit": "battle", "pace": 12,
     "match": ("bundesliga",), "blurb": "League fixtures, one match day at a time."},
    {"key": "lmao", "name": "LMAO", "unit": "day", "pace": 12,
     "match": ("lmao",), "blurb": "Day and night, every day. The oldest habit in the team."},
    {"key": "gp", "name": "GP", "unit": "day", "pace": 10,
     "match": ("gp chess", "grand prix"), "blurb": "Grand Prix days and nights."},
    {"key": "rapid8", "name": "Rapid 8+0", "unit": "day", "pace": 12,
     "match": ("rapid 8+0", "8+0"), "blurb": "Eight and zero, the long grind."},
    {"key": "frcc", "name": "FRCC", "unit": "battle", "pace": 12,
     "match": ("frcc",), "blurb": "The club nights."},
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
MEGA = {"pay": 8.0, "xp": 2000}
MEGA_LINE = "score %s points here, on %s %s, with %s %s in a row"

ROOM_NAMES = {
    "ultra": {"peak": "Fastest finger", "total": "The blur", "count": "Days of blur",
              "streak": "Unbroken blur", "row": "Blur streak", "fib": "The blur ladder",
              "mega": "The Ultrabullet Monument"},
    "rl": {"peak": "League night", "total": "Season haul", "count": "Editions played",
           "streak": "Consecutive editions", "row": "Edition streak",
           "fib": "The league ladder", "mega": "The League Monument"},
    "bundes": {"peak": "Match day", "total": "Season points", "count": "Match days",
               "streak": "Unbeaten attendance", "row": "Fixture streak",
               "fib": "The fixture ladder", "mega": "The Bundesliga Monument"},
    "lmao": {"peak": "A big night", "total": "The long haul", "count": "Nights out",
             "streak": "Every night", "row": "Laughing streak", "fib": "The laughing ladder",
             "mega": "The LMAO Monument"},
    "gp": {"peak": "Grand day", "total": "Grand total", "count": "Grand days",
           "streak": "Grand run", "row": "Grand streak", "fib": "The grand ladder",
           "mega": "The Grand Monument"},
    "rapid8": {"peak": "Eight and zero", "total": "The slow burn", "count": "Sessions",
               "streak": "Back to back nights", "row": "Session streak",
               "fib": "The eight ladder", "mega": "The Eight-Zero Monument"},
    "frcc": {"peak": "Club night", "total": "Club total", "count": "Club nights",
             "streak": "Club run", "row": "Club streak", "fib": "The club ladder",
             "mega": "The Club Monument"},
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
MEGA_ITEMS = {1: {}, 2: {}, 3: {"frag_x2": 1}, 4: {"frag_x2": 3},
              5: {"bits_x2": 1}, 6: {"bits_x3": 1, "frag_x5": 1},
              7: {"bits_x5": 1, "legacy_token": 1}}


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


def quest_specs(room_key, tier) -> list:
    """The seven quests of one room at one tier: the six, then the monument."""
    room = QUEST_ROOM[room_key]
    pace, daily = room["pace"], room["unit"] == "day"
    unit = "day" if daily else "battle"
    t = tier - 1
    names = ROOM_NAMES[room_key]
    out = []
    for arch in ARCH:
        spec = {"key": "%s.t%d.%s" % (room_key, tier, arch["key"]), "room": room_key,
                "tier": tier, "arch": arch["key"],
                "name": "%s · %s" % (names[arch["key"]], QUEST_TIER_NAME[tier]),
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
        if tier >= 3 and arch["key"] in ("fib", "row"):
            spec["items"] = dict(ARCH_ITEMS[tier])
        out.append(spec)
    mega = {"key": "%s.t%d.mega" % (room_key, tier), "room": room_key, "tier": tier,
            "arch": "mega", "name": "%s · %s" % (names["mega"], QUEST_TIER_NAME[tier]),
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


def quest_stats(rows, room_key) -> dict:
    """Everything one room's quests can ask about, from a player's rows."""
    room = QUEST_ROOM[room_key]
    gap = 1 if room["unit"] == "day" else 8
    events = quest_events(rows, room["unit"])
    return {"points": sum(int(p or 0) for _, p in rows),
            "best": max([int(p or 0) for _, p in rows] or [0]),
            "battles": len(rows),
            "count": sum(1 for _, p in events if p > 0),
            "longest": quest_have(events, 1, gap),
            "events": events, "gap": gap}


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


def mega_met(stats, spec) -> bool:
    return (stats["points"] >= spec["need_total"]
            and stats["count"] >= spec["need_count"]
            and stats["longest"] >= spec["need_streak"])


def quest_done(stats, spec) -> bool:
    if spec["kind"] == "mega":
        return mega_met(stats, spec)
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
def pass_need(level) -> int:
    return 120 + int(round(65 * (level - 1) ** 1.25))


PASS_TOTAL = sum(pass_need(n) for n in range(1, 41))
PASS_ROWS = [
    (1, 500, {}, "a first taste"), (2, 500, {}, ""), (3, 700, {"frag_x2": 1}, "a fragment"),
    (4, 700, {}, ""), (5, 900, {}, ""), (6, 900, {"static_logo": 1}, "a logo"),
    (7, 1100, {}, ""), (8, 1100, {}, ""), (9, 1300, {"frag_x2": 1}, "a fragment"),
    (10, 1500, {"moving_logo": 1}, "a logo"), (11, 1300, {}, ""), (12, 1300, {}, ""),
    (13, 1500, {"frag_x3": 1}, "a fragment"), (14, 1500, {}, ""), (15, 1700, {}, ""),
    (16, 1700, {"custom_prefix": 1}, "a prefix"), (17, 1900, {}, ""),
    (18, 1900, {}, ""), (19, 2100, {"frag_x3": 2}, "two fragments"),
    (20, 2300, {"bits_x2": 1}, "an x2 Booster"), (21, 2500, {}, ""), (22, 2500, {}, ""),
    (23, 2700, {}, ""), (24, 3000, {"frag_x5": 1}, "a fragment"), (25, 3200, {}, ""),
    (26, 3500, {"bits_x2": 1}, "an x2 Booster"), (27, 3800, {}, ""), (28, 4200, {}, ""),
    (29, 4600, {"frag_x5": 2}, "two fragments"), (30, 5000, {"legacy_token": 1}, "a token"),
    (31, 5500, {}, ""), (32, 6000, {}, ""), (33, 7000, {"bits_x3": 1}, "an x3 Booster"),
    (34, 8000, {}, ""), (35, 9000, {}, ""), (36, 10000, {"bits_x5": 1}, "an x5 Booster"),
    (37, 12000, {"frag_x10": 2}, "two fragments"), (38, 14000, {}, ""),
    (39, 16000, {"legacy_token": 2}, "two tokens"),
    (40, 20000, {"bits_x5": 1, "legacy_x3": 1}, "the top of the pass"),
]


def pass_table() -> list:
    out, cumulative = [], 0
    for level, bits, items, note in PASS_ROWS:
        need = pass_need(level)
        cumulative += need
        out.append({"level": level, "need": need, "at": cumulative, "bits": bits,
                    "items": dict(items), "note": note})
    return out


def pass_level(xp) -> int:
    level = 0
    for row in pass_table():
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
        rows = quest_rows(db, user.id, room["key"])
        stats = quest_stats(rows, room["key"])
        quests = []
        for t in range(1, tier + 1):
            for spec in quest_specs(room["key"], t):
                prog = quest_progress(stats, spec)
                quests.append({"key": spec["key"], "name": spec["name"], "line": spec["line"],
                               "tier": t, "tier_name": QUEST_TIER_NAME[t],
                               "kind": spec["kind"], "bits": spec["bits"], "xp": spec["xp"],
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
        "pass": [dict(row, claimed=row["level"] in taken,
                      open=row["level"] <= level and row["level"] not in taken,
                      items=_item_list(row["items"])) for row in table],
        "pass_open": len(opened),
        "rooms": rooms,
        "claimed": len(claimed),
        "bits_earned": int(db.execute(select(func.coalesce(func.sum(QuestClaim.bits), 0))
                                      .where(QuestClaim.user_id == user.id)).scalar() or 0),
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
            made, left = give_fragment(db, user_id, key, int(qty))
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
    stats = quest_stats(quest_rows(db, user.id, spec["room"]), spec["room"])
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
    got = []
    for row in want:
        items = _pay(db, user.id, row["bits"], row["items"], "pass%02d" % row["level"])
        db.add(PassClaim(user_id=user.id, level=row["level"]))
        got.append({"level": row["level"], "bits": row["bits"],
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
    """One battle from Lichess: its name, its clock, and every real-humans score."""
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
    roster = []
    for team in teams.get("teams") or []:
        if str(team.get("id") or "") == QUEST_TEAM:
            for p in team.get("players") or []:
                # Lichess nests the account: {"user": {"name": ..., "id": ...}, "score": n}
                who = p.get("user") or {}
                roster.append((str(who.get("id") or who.get("name") or p.get("name") or ""),
                               int(p.get("score") or 0)))
            break
    if not roster:
        raise Refused("Real Humans were not in that battle.")
    return {"id": tid, "name": name, "at": when, "day": when.date().isoformat(),
            "room": quest_room_of(name), "roster": roster, "players": len(roster),
            "total": sum(score for _, score in roster)}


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
    users = {name_key(u.lichess_id): u.id for u in db.query(User).all()}
    matched, added = 0, 0
    for name, score in data["roster"]:
        uid = users.get(name_key(name))
        if not uid:
            continue
        matched += 1
        row = db.execute(select(QuestScore).where(QuestScore.battle_id == data["id"],
                                                  QuestScore.user_id == uid)).scalars().first()
        if row:
            row.points, row.room, row.day, row.at = score, room_key, data["day"], data["at"]
        else:
            db.add(QuestScore(battle_id=data["id"], user_id=uid, room=room_key,
                              day=data["day"], at=data["at"], points=score))
            added += 1
    db.commit()
    return {"id": data["id"], "name": data["name"], "room": room_key, "day": data["day"],
            "players": data["players"], "total": data["total"], "matched": matched,
            "new": added}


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
  once however many times it is imported. Players can also enter their own ids on the quests
  page.</p>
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
      <a class=btn href="/quests">Quests page</a>
    </div>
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


QUEST_CSS = """
/* the quest board: its own blue, so it never looks like a wheel */
body[data-w="4"]{--acc:#8ab6e6;--acc2:#3f6b96;--glow:rgba(138,182,230,.45);
  --wash:#131f2b;--wash2:#080b0f}
.qhrow{display:flex;align-items:center;gap:18px;flex-wrap:wrap}
.qhrow .lab{margin:0}
.qhrow b{font-size:1.15rem}
.qhstat{display:flex;flex-direction:column;line-height:1.15}
.qhstat b{font-variant-numeric:tabular-nums;font-size:1.05rem}
.qhstat span{color:var(--muted);font-size:.68rem;letter-spacing:.1em;text-transform:uppercase}
.qbar{height:9px;border-radius:99px;background:rgba(255,255,255,.08);overflow:hidden;margin:12px 0 6px}
.qbar i{display:block;height:100%;width:0;border-radius:99px;
  background:linear-gradient(90deg,var(--acc2),var(--acc));transition:width .5s ease}
.qroom{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap;margin-bottom:2px}
.qroom h2{font-family:Georgia,serif;font-weight:400;font-size:1.45rem;margin:0}
.qstats{display:grid;grid-template-columns:repeat(auto-fit,minmax(104px,1fr));gap:8px;margin:14px 0 4px}
.qstats div{border:1px solid var(--line);border-radius:11px;padding:7px 10px}
.qstats span{display:block;color:var(--muted);font-size:.62rem;letter-spacing:.1em;
  text-transform:uppercase}
.qstats b{font-variant-numeric:tabular-nums}
.qtier{display:flex;align-items:center;gap:10px;margin:22px 0 8px;color:var(--muted);
  font-size:.72rem;letter-spacing:.14em;text-transform:uppercase}
.qtier:after{content:'';flex:1;height:1px;background:var(--line)}
.qtier.here{color:var(--acc)}
.qrow{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:14px;align-items:center;
  border:1px solid var(--line);border-radius:14px;padding:12px 14px;margin-bottom:9px;
  background:rgba(255,255,255,.015)}
.qrow .qn{font-weight:600}
.qrow .qline{color:var(--muted);font-size:.86rem;margin-top:2px}
.qrow .qnote{color:var(--muted);font-size:.74rem;margin-top:4px;font-variant-numeric:tabular-nums}
.qrow .qbar{height:5px;margin:8px 0 0;max-width:520px}
.qrow .qpay{text-align:right;min-width:132px}
.qrow .qpay b{display:block;font-variant-numeric:tabular-nums}
.qrow .qpay span{display:block;color:var(--muted);font-size:.74rem}
.qrow .qpay .btn,.qrow .qpay button{margin-top:8px;padding:5px 12px;font-size:.8rem}
.qrow.done{opacity:.55}
.qrow.done .qpay b{color:var(--good)}
.qrow.mega{border-color:rgba(242,193,78,.45);
  background:linear-gradient(180deg,rgba(242,193,78,.07),rgba(255,255,255,.015))}
.qrow.mega .qn{font-family:Georgia,serif;font-size:1.05rem}
.qtag{font-size:.62rem;letter-spacing:.1em;text-transform:uppercase;color:var(--muted);
  border:1px solid var(--line);border-radius:6px;padding:1px 6px;margin-left:8px;vertical-align:middle}
.qplist{max-height:52vh;overflow:auto;margin-top:10px}
.qp{display:grid;grid-template-columns:56px 1fr auto auto;gap:10px;align-items:center;
  padding:7px 2px;border-bottom:1px solid rgba(255,255,255,.05);font-size:.88rem}
.qp .lvl{color:var(--muted);font-variant-numeric:tabular-nums}
.qp.taken{opacity:.5}
.qp.open .lvl{color:var(--acc)}
.qp .pay{color:var(--muted);font-size:.8rem;text-align:right;font-variant-numeric:tabular-nums}
.qform{display:flex;gap:10px;flex-wrap:wrap;margin-top:10px}
.qform input{flex:1;min-width:220px}
.qres{margin-top:12px;font-size:.88rem}
.qres div{padding:3px 0;border-bottom:1px solid rgba(255,255,255,.05)}
.qtoast{position:fixed;left:50%;bottom:26px;transform:translateX(-50%);z-index:70;
  background:#101722;border:1px solid var(--acc);border-radius:12px;padding:10px 16px;
  color:var(--ink);font-size:.9rem;box-shadow:0 12px 40px -12px var(--glow)}
.qtoast.off{display:none}
"""

QUEST_PAGE = """<style>__CSS__</style>
<header class=top><div class=brand>Real Humans &middot; <b>Quests</b></div>
<div class=spacer></div><span class=pill>@__NAME__</span>
<span class="pill acc">__TIER__</span>__NAV__</header>

<div class="card qhead">
  <div class=qhrow>
    <div><div class=lab>XP pass</div><b id=qlvl>Level 0</b></div>
    <div class=qhstat><b id=qxp>0</b><span>XP from quests</span></div>
    <div class=qhstat><b id=qclm>0</b><span>quests claimed</span></div>
    <div class=qhstat><b id=qbits>0</b><span>BITS won</span></div>
  </div>
  <div class=qbar><i id=qbar></i></div>
  <div class=hint id=qnext></div>
  <div class=hint id=qtiernext></div>
</div>

<div class=tabs id=qtabs></div>
<div id=qroom></div>

<div class="card" id=qpasscard style="margin-top:18px">
  <div class=qhrow><div class=lab>XP pass</div>
    <div class=spacer></div>
    <button class=btn id=qclaimall type=button>Claim everything open</button></div>
  <p class=hint style="margin:8px 0 0">The pass only counts XP from quests. Every level is
  claimed by hand, and nothing ever expires.</p>
  <div class=qplist id=qplist></div>
</div>

<div class="card" style="margin-top:18px">
  <div class=lab>Enter a battle id</div>
  <p class=hint style="margin:6px 0 0">Paste the eight characters after
  <b>lichess.org/tournament/</b> from a battle you played for Real Humans. The site asks Lichess
  for the result itself, so there is nothing to fill in and nothing to inflate. A battle only
  counts once, whatever you do here.</p>
  <form class=qform id=qform><input id=qids placeholder="QCtdnS63" autocomplete=off>
    <button class=primary type=submit>Check it</button></form>
  <div class=qres id=qres></div>
</div>
<details class="card how" style="margin-top:18px"><summary>How the quests work</summary>
<p><b>Seven rooms.</b> A battle is filed under the room its name matches: LMAO, GP Chess,
rapid 8+0, anything with ULTRAbullet or Ultra League in it, Rapid League, Bundesliga, FRCC. The
name comes from Lichess, not from you, so a battle cannot be filed somewhere kinder.</p>
<p><b>Seven tiers.</b> Your tier is the hierarchical title from the BITS Bank (column L):
Aspirant to Inner Member is tier 1, Core Member and Steward 2, Manager and Grand Manager 3,
Leader 4, Elder, Patriarch and Ancestor 5, Immortal Disciple 6, Heavenly Guardian and above 7.
You see your tier and every tier below it.</p>
<p><b>What a quest counts.</b> Points, meaning the score Lichess shows for the battle, plus how
many days or battles you turned up for and how long your runs are. Nothing here looks at who you
played, your rating or your win rate, so there is nothing to farm and nothing to sandbag.</p>
<p><b>XP, and only XP, feeds the pass.</b> A small quest pays about a hundred, a ladder pays six
hundred and a Monument two thousand, at every tier, so an Inner Member moves along the pass as
fast as an Elder does. Tier buys bigger prizes, not faster XP.</p>
<p><b>Rewards</b> land in the same places the wheel pays: BITS on your balance, fragments and
Boosters on the list the admin hands over. Nothing expires and nothing resets.</p>
</details>
<footer>Real Humans &middot; Quests &middot; points are the score Lichess shows for a battle</footer>
<div class="qtoast off" id=qtoast></div>
<script>
var D = __DATA__;
var ROOM = null;
try { var saved = localStorage.getItem('bs_quest_room');
      if (saved && D.rooms.some(function(r){ return r.key === saved; })) ROOM = saved; } catch(e) {}
if (!ROOM) {
  // open on the room with something to claim, or failing that the one that has been played
  var best = null;
  D.rooms.forEach(function(r){
    var open = r.quests.filter(function(q){ return !q.claimed && q.progress.done; }).length;
    var score = open * 1000000 + r.stats.points;
    if (!best || score > best.score) best = {key: r.key, score: score};
  });
  ROOM = best ? best.key : 'lmao';
}
function esc(v){ return String(v == null ? '' : v).replace(/[&<>"]/g, function(c){
  return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }
function money(n){ return Number(n || 0).toLocaleString(); }
function room(){ return D.rooms.filter(function(r){ return r.key === ROOM; })[0] || D.rooms[0]; }

function head(){
  document.getElementById('qlvl').textContent = 'Level ' + D.level;
  document.getElementById('qxp').textContent = money(D.xp);
  document.getElementById('qclm').textContent = D.claimed;
  document.getElementById('qbits').textContent = money(D.bits_earned);
  var from = D.level_at || 0, to = D.next ? D.next.at : (D.level_at || 0);
  var pct = D.next ? Math.max(0, Math.min(100, 100 * (D.xp - from) / Math.max(1, to - from))) : 100;
  document.getElementById('qbar').style.width = pct + '%';
  document.getElementById('qnext').textContent = D.next
    ? ('level ' + D.next.level + ' at ' + money(D.next.at) + ' XP · ' + money(D.next.at - D.xp) + ' to go')
    : 'every level of the pass is open.';
  var ready = 0;
  D.rooms.forEach(function(r){ r.quests.forEach(function(q){
    if (!q.claimed && q.progress.done) ready++; }); });
  document.getElementById('qtiernext').innerHTML = (D.next_tier
    ? 'Tier ' + D.next_tier.t + ' \u00b7 ' + esc(D.next_tier.long) +
      ' opens ' + (D.rooms.length * 7) + ' more quests and a bigger purse.'
    : 'You are at the top tier. Every quest in the sect is yours to chase.') +
    (ready ? ' <b>' + ready + ' ready to claim.</b>' : '');
  document.getElementById('qclaimall').textContent = D.pass_open
    ? ('Claim ' + D.pass_open + ' open level' + (D.pass_open === 1 ? '' : 's'))
    : 'Nothing open yet';
  document.getElementById('qclaimall').disabled = !D.pass_open;
}

function tabs(){
  document.getElementById('qtabs').innerHTML = D.rooms.map(function(r){
    var open = r.quests.filter(function(q){ return !q.claimed && q.progress.done; }).length;
    return '<button class="tab' + (r.key === ROOM ? ' on' : '') + '" data-room="' + r.key + '">' +
      '<b>' + esc(r.name) + '</b><span>' + (open ? open + ' to claim' : r.stats.points + ' pts') +
      '</span></button>';
  }).join('');
}

function questRow(q){
  var p = q.progress, cls = 'qrow' + (q.kind === 'mega' ? ' mega' : '') +
    (q.claimed ? ' done' : '');
  var pay = '<b>' + money(q.bits) + ' BITS</b><span>' + money(q.xp) + ' XP' +
    (q.items.length ? ' · ' + q.items.map(function(i){ return i.emoji + ' ×' + i.qty; }).join(' ') : '') +
    '</span>';
  var btn = q.claimed
    ? '<button class=btn disabled type=button>Claimed</button>'
    : '<button class="btn' + (p.done ? ' primary' : '') + '" type=button data-claim="' + q.key +
      '"' + (p.done ? '' : ' disabled') + '>' + (p.done ? 'Claim' : p.pct + '%') + '</button>';
  return '<div class="' + cls + '"><div>' +
    '<div class=qn>' + esc(q.name) +
      '<span class=qtag>' + (q.kind === 'mega' ? 'Monument' : 'T' + q.tier) + '</span></div>' +
    '<div class=qline>' + esc(q.line) + '</div>' +
    '<div class=qbar><i style="width:' + p.pct + '%"></i></div>' +
    '<div class=qnote>' + esc(p.note || '') + '</div></div>' +
    '<div class=qpay>' + pay + btn + '</div></div>';
}

function roomView(){
  var r = room();
  var tiers = [];
  r.quests.forEach(function(q){ if (tiers.indexOf(q.tier) < 0) tiers.push(q.tier); });
  var out = '<div class="card"><div class=qroom><h2>' + esc(r.name) + '</h2>' +
    '<span class=hint>' + esc(r.blurb) + '</span></div>' +
    (r.stats.battles ? '' : '<p class=hint style="margin:10px 0 0">No ' + esc(r.name) +
      ' battles on record yet. Paste an id below and this fills itself in.</p>') +
    '<div class=qstats>' +
    '<div><span>points</span><b>' + money(r.stats.points) + '</b></div>' +
    '<div><span>' + esc(r.unit_plural) + ' with points</span><b>' + money(r.stats.count) + '</b></div>' +
    '<div><span>best battle</span><b>' + money(r.stats.best) + '</b></div>' +
    '<div><span>longest run</span><b>' + money(r.stats.longest) + '</b></div>' +
    '<div><span>battles on record</span><b>' + money(r.stats.battles) + '</b></div>' +
    '</div>';
  tiers.forEach(function(t){
    var qs = r.quests.filter(function(q){ return q.tier === t; });
    var mega = qs.filter(function(q){ return q.kind === 'mega'; });
    var six = qs.filter(function(q){ return q.kind !== 'mega'; });
    out += '<div class="qtier' + (t === D.tier ? ' here' : '') + '">Tier ' + t + ' · ' +
      esc(qs[0].tier_name) + '</div>';
    out += six.map(questRow).join('') + mega.map(questRow).join('');
  });
  out += '</div>';
  document.getElementById('qroom').innerHTML = out;
}

function passView(){
  document.getElementById('qplist').innerHTML = D.pass.map(function(row){
    var state = row.claimed ? 'taken' : (row.open ? 'open' : '');
    var items = row.items.map(function(i){ return i.emoji + ' ×' + i.qty; }).join(' ');
    var btn = row.claimed ? 'taken'
      : row.open ? '<button class="btn primary" type=button data-level="' + row.level + '">Claim</button>'
      : money(row.at - D.xp) + ' XP to go';
    return '<div class="qp ' + state + '"><div class=lvl>L' + row.level + '</div>' +
      '<div><b>' + money(row.bits) + ' BITS</b>' +
      (items ? ' <span class=hint>' + items + '</span>' : '') +
      (row.note ? ' <span class=hint>· ' + esc(row.note) + '</span>' : '') + '</div>' +
      '<div class=pay>' + money(row.at) + ' XP</div><div>' + btn + '</div></div>';
  }).join('');
}

function draw(){
  head(); tabs(); roomView(); passView();
  document.querySelectorAll('[data-room]').forEach(function(b){
    b.onclick = function(){
      ROOM = b.getAttribute('data-room');
      try { localStorage.setItem('bs_quest_room', ROOM); } catch(e) {}
      draw();
    };
  });
  document.querySelectorAll('[data-claim]').forEach(function(b){
    b.onclick = function(){ claimQuest(b.getAttribute('data-claim')); };
  });
  document.querySelectorAll('[data-level]').forEach(function(b){
    b.onclick = function(){ claimPass({level: Number(b.getAttribute('data-level'))}); };
  });
}

function toast(text, bad){
  var t = document.getElementById('qtoast');
  t.textContent = text;
  t.style.borderColor = bad ? 'var(--bad)' : 'var(--acc)';
  t.className = 'qtoast';
  clearTimeout(window.__qt);
  window.__qt = setTimeout(function(){ t.className = 'qtoast off'; }, 4200);
}

async function post(url, body){
  var r = await fetch(url, {method: 'POST', headers: {'Content-Type': 'application/json'},
                            body: JSON.stringify(body || {})});
  var d = await r.json().catch(function(){ return {}; });
  if (!r.ok) throw new Error(d.detail || 'That did not work.');
  return d;
}

async function claimQuest(key){
  try {
    var d = await post('/api/quests/claim', {key: key});
    toast('Claimed ' + d.name + ' · +' + money(d.bits) + ' BITS · +' + money(d.xp) + ' XP');
    D = d.board; draw();
  } catch (e) { toast(e.message, true); }
}

async function claimPass(body){
  try {
    var d = await post('/api/quests/pass', body);
    var bits = d.claimed.reduce(function(a, c){ return a + c.bits; }, 0);
    toast('Pass: +' + money(bits) + ' BITS from ' + d.claimed.length + ' level' +
          (d.claimed.length === 1 ? '' : 's'));
    D = d.board; draw();
  } catch (e) { toast(e.message, true); }
}

document.getElementById('qclaimall').onclick = function(){ claimPass({all: true}); };

document.getElementById('qform').onsubmit = async function(ev){
  ev.preventDefault();
  var ids = document.getElementById('qids').value.trim();
  if (!ids) return;
  var out = document.getElementById('qres');
  out.innerHTML = '<div class=hint>asking Lichess…</div>';
  try {
    var d = await post('/api/quests/submit', {ids: ids});
    out.innerHTML = d.results.map(function(r){
      return '<div>' + (r.ok ? '\\u2713 ' : '\\u00d7 ') + esc(r.note) + '</div>';
    }).join('');
    if (d.board) { D = d.board; draw(); }
    document.getElementById('qids').value = '';
  } catch (e) { out.innerHTML = '<div class=hint>' + esc(e.message) + '</div>'; }
};

draw();
</script>
"""


def quests_page(user, payload) -> str:
    nav = ('<a class=btn href="/">Wheels</a>'
           + ('<a class=btn href="/admin">Admin</a>' if is_admin(user) else "")
           + '<a class=btn href="/logout">Log out</a>')
    body = (QUEST_PAGE
            .replace("__CSS__", QUEST_CSS)
            .replace("__NAME__", esc(user.display or user.lichess_id))
            .replace("__TIER__", "Tier %d · %s" % (payload["tier"], payload["tier_name"]))
            .replace("__NAV__", nav)
            .replace("__DATA__", json_for_script(payload)))
    return page(body, title="Real Humans · Quests", wheel=4)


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
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(), media_type="text/html")
    touch(db, user, force=True)
    payload = player_payload(db, user)
    return Response(index_page(user, payload, payload["delta"]), media_type="text/html")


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
        "quests": {"xp": xp_total(db, uid), "level": pass_level(xp_total(db, uid)),
                   "claimed": len(claims_of(db, uid))},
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
    sweep(db)
    user = current_user(request, db)
    if not user:
        return Response(login_page(wheel=4), media_type="text/html")
    touch(db, user, force=True)
    return Response(quests_page(user, quest_board(db, user)), media_type="text/html")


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
    """A player enters the id of a battle they played. Lichess is the referee."""
    user = current_user(request, db)
    if not user:
        return JSONResponse({"detail": "sign in first"}, status_code=401)
    try:
        body = await request.json()
    except Exception:                                     # noqa: BLE001
        body = {}
    ids = split_ids((body or {}).get("ids"))
    if not ids:
        return JSONResponse({"detail": "Paste a battle id first."}, status_code=400)
    if len(ids) > MAX_SUBMIT:
        return JSONResponse({"detail": "That is %d ids. Send at most %d at a time."
                             % (len(ids), MAX_SUBMIT)}, status_code=400)
    results = []
    for tid in ids:
        try:
            got = import_battle(db, tid, by=user.id, pause=0.35)
            mine = db.execute(select(QuestScore).where(QuestScore.battle_id == got["id"],
                                                       QuestScore.user_id == user.id)).scalars().first()
            if not mine:
                results.append({"ok": False, "note": "%s: @%s was not in the Real Humans team."
                                % (got["name"] or tid, user.lichess_id)})
            else:
                results.append({"ok": True, "note": "%s \u00b7 %s \u00b7 you scored %s"
                                % (got["name"] or tid, QUEST_ROOM[got["room"]]["name"],
                                   "{:,}".format(int(mine.points or 0)))})
        except Refused as exc:
            results.append({"ok": False, "note": "%s: %s" % (tid, exc.message)})
        except Exception as exc:                          # noqa: BLE001
            results.append({"ok": False, "note": "%s: Lichess did not answer (%s)."
                            % (tid, exc.__class__.__name__)})
    return {"results": results, "board": quest_board(db, user)}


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

