"""
database.py — Persistent storage layer for FM Mailer
======================================================
Replaces fm_mappings.json / FM_MAPPINGS env-var with a proper SQL database.

Supported backends (auto-detected from DATABASE_URL env var):
  • PostgreSQL  — set DATABASE_URL=postgresql://... in Render dashboard
  • SQLite      — used automatically for local development (no env var needed)

Schema
------
  mappings (key TEXT PRIMARY KEY, value TEXT)
    Stores the full mappings payload as a compact JSON string.
    Keys: "sales", "branch", "invoice", "config", "customer_emails", "contacts"

  customer_emails (customer_name TEXT PRIMARY KEY, emails TEXT)
    Dedicated table so individual email updates don't require a full JSON
    re-serialise.  Kept in sync with the "customer_emails" key in mappings.

Usage
-----
  from database import db_load_mappings, db_save_mappings, db_update_customer_email
"""

import os
import json
import logging

from sqlalchemy import create_engine, text
from sqlalchemy.pool import StaticPool

log = logging.getLogger(__name__)

# ── engine ────────────────────────────────────────────────────────────────────

def _make_engine():
    url = os.environ.get("DATABASE_URL", "").strip()

    # Render provides postgres:// URLs; SQLAlchemy 1.4+ needs postgresql://
    if url.startswith("postgres://"):
        url = url.replace("postgres://", "postgresql://", 1)

    if url:
        log.info("DB: connecting to PostgreSQL  (%s…)", url[:40])
        return create_engine(url, pool_pre_ping=True)
    else:
        db_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fm_mailer.db")
        log.info("DB: using SQLite at %s", db_path)
        return create_engine(
            f"sqlite:///{db_path}",
            connect_args={"check_same_thread": False},
            poolclass=StaticPool,
        )


engine = _make_engine()

# ── schema ────────────────────────────────────────────────────────────────────

_DDL = [
    # Generic key-value store for top-level mapping sections
    """
    CREATE TABLE IF NOT EXISTS mappings (
        key   TEXT PRIMARY KEY,
        value TEXT NOT NULL DEFAULT '{}'
    )
    """,
    # Fine-grained customer_emails table — enables targeted UPDATE without
    # touching the rest of the mappings blob.
    """
    CREATE TABLE IF NOT EXISTS customer_emails (
        customer_name TEXT PRIMARY KEY,
        emails        TEXT NOT NULL DEFAULT ''
    )
    """,
]


def init_db():
    """Create tables and seed from fm_mappings.json if the DB is empty."""
    with engine.connect() as conn:
        for ddl in _DDL:
            conn.execute(text(ddl))
        conn.commit()

    # Seed from JSON file if the DB has no data yet
    _seed_from_json_file()
    log.info("DB initialised")


# ── seed ─────────────────────────────────────────────────────────────────────

def _seed_from_json_file():
    """
    One-time migration: if fm_mappings.json exists and the DB is empty,
    import it so no data is lost on the first deploy.
    """
    json_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fm_mappings.json")
    if not os.path.exists(json_path):
        return

    with engine.connect() as conn:
        row = conn.execute(text("SELECT COUNT(*) FROM mappings")).scalar()
        if row and row > 0:
            return  # already seeded

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        db_save_mappings(data)
        log.info("Seeded DB from %s", json_path)
    except Exception as exc:
        log.warning("Could not seed from JSON: %s", exc)


# ── public API ────────────────────────────────────────────────────────────────

_DEFAULT_MAPPINGS = {
    "sales": {},
    "branch": {},
    "invoice": "",
    "config": {},
    "customer_emails": {},
    "contacts": {},
}

MAPPING_KEYS = list(_DEFAULT_MAPPINGS.keys())


def db_load_mappings() -> dict:
    """
    Read all mapping sections from the DB and return them as one dict.
    Falls back to defaults for any section not yet stored.
    """
    result = dict(_DEFAULT_MAPPINGS)
    try:
        with engine.connect() as conn:
            rows = conn.execute(text("SELECT key, value FROM mappings")).fetchall()
        for key, raw in rows:
            if key in result:
                try:
                    result[key] = json.loads(raw)
                except json.JSONDecodeError:
                    result[key] = raw  # "invoice" is a plain string
    except Exception as exc:
        log.error("db_load_mappings error: %s", exc)
    return result


def db_save_mappings(data: dict):
    """
    Persist all mapping sections to the DB.
    Also keeps the customer_emails table in sync.
    """
    try:
        with engine.connect() as conn:
            for key in MAPPING_KEYS:
                if key not in data:
                    continue
                value = data[key]
                serialised = value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)
                conn.execute(
                    text(
                        "INSERT INTO mappings (key, value) VALUES (:k, :v) "
                        "ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value"
                        if _is_postgres() else
                        "INSERT OR REPLACE INTO mappings (key, value) VALUES (:k, :v)"
                    ),
                    {"k": key, "v": serialised},
                )

            # Sync customer_emails table
            cust_emails = data.get("customer_emails", {})
            if isinstance(cust_emails, dict):
                for cname, emails in cust_emails.items():
                    conn.execute(
                        text(
                            "INSERT INTO customer_emails (customer_name, emails) VALUES (:n, :e) "
                            "ON CONFLICT (customer_name) DO UPDATE SET emails = EXCLUDED.emails"
                            if _is_postgres() else
                            "INSERT OR REPLACE INTO customer_emails (customer_name, emails) VALUES (:n, :e)"
                        ),
                        {"n": cname, "e": emails},
                    )

            conn.commit()
        log.info(
            "db_save_mappings: saved %d sections, %d customer emails",
            len([k for k in MAPPING_KEYS if k in data]),
            len(data.get("customer_emails", {})),
        )
    except Exception as exc:
        log.error("db_save_mappings error: %s", exc)
        raise


def db_update_customer_email(customer_name: str, emails: str):
    """
    Update a single customer's email(s) — called automatically whenever
    the application modifies a customer email, so the DB stays current
    without a full mappings save.
    """
    try:
        with engine.connect() as conn:
            # Update customer_emails table
            conn.execute(
                text(
                    "INSERT INTO customer_emails (customer_name, emails) VALUES (:n, :e) "
                    "ON CONFLICT (customer_name) DO UPDATE SET emails = EXCLUDED.emails"
                    if _is_postgres() else
                    "INSERT OR REPLACE INTO customer_emails (customer_name, emails) VALUES (:n, :e)"
                ),
                {"n": customer_name, "e": emails},
            )

            # Also patch the customer_emails blob in the mappings table
            raw = None
            row = conn.execute(
                text("SELECT value FROM mappings WHERE key = 'customer_emails'")
            ).fetchone()
            if row:
                try:
                    raw = json.loads(row[0])
                except Exception:
                    raw = {}
            else:
                raw = {}
            raw[customer_name] = emails
            serialised = json.dumps(raw, ensure_ascii=False)
            conn.execute(
                text(
                    "INSERT INTO mappings (key, value) VALUES ('customer_emails', :v) "
                    "ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value"
                    if _is_postgres() else
                    "INSERT OR REPLACE INTO mappings (key, value) VALUES ('customer_emails', :v)"
                ),
                {"v": serialised},
            )

            conn.commit()
        log.info("db_update_customer_email: %s → %s", customer_name, emails)
    except Exception as exc:
        log.error("db_update_customer_email error: %s", exc)
        raise


def db_get_all_customer_emails() -> dict:
    """Return {customer_name: emails_string} from the dedicated table."""
    result = {}
    try:
        with engine.connect() as conn:
            rows = conn.execute(
                text("SELECT customer_name, emails FROM customer_emails")
            ).fetchall()
        for name, emails in rows:
            result[name] = emails
    except Exception as exc:
        log.error("db_get_all_customer_emails error: %s", exc)
    return result


# ── helper ────────────────────────────────────────────────────────────────────

def _is_postgres() -> bool:
    return "postgresql" in str(engine.url) or "postgres" in str(engine.url)
