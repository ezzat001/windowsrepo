import os
import io
import json
import pandas as pd
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max upload

# ── Config ─────────────────────────────────────────────────────────────────
CSV_PATH = os.environ.get("CSV_PATH", "data/calls.csv")

# ── Global in-memory store ─────────────────────────────────────────────────
_store = {
    "df":       pd.DataFrame(),
    "filename": None,
    "rows":     0,
}

# ── Required columns ───────────────────────────────────────────────────────
REQUIRED_COLUMNS = {
    "Call: Start Date",
    "Campaign: Name",
    "App User: Full Name",
    "Call Disposition: Name",
    "Call: Contact Id",
    "Contact: City",
}

# ── Load & clean ───────────────────────────────────────────────────────────
def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.rename(columns={
        "Call: Start Date":        "date",
        "Campaign: Name":          "campaign",
        "App User: Full Name":     "agent",
        "Call Disposition: Name":  "disposition",
        "Call: Contact Id":        "contact_id",
        "Contact: City":           "city",
    }, inplace=True)
    df["campaign"]    = df["campaign"].fillna("Inbound/Manual")
    df["date"]        = pd.to_datetime(df["date"], errors="coerce").dt.date.astype(str)
    df["agent"]       = df["agent"].fillna("")
    df["disposition"] = df["disposition"].fillna("")
    df["city"]        = df["city"].fillna("")
    return df


def load_from_path(path: str) -> pd.DataFrame:
    return clean(pd.read_csv(path))


def load_from_bytes(raw: bytes) -> pd.DataFrame:
    return clean(pd.read_csv(io.BytesIO(raw)))


# ── Boot ───────────────────────────────────────────────────────────────────
try:
    _store["df"]       = load_from_path(CSV_PATH)
    _store["filename"] = os.path.basename(CSV_PATH)
    _store["rows"]     = len(_store["df"])
    print(f"[✓] Loaded {_store['rows']:,} rows from {CSV_PATH}")
except FileNotFoundError:
    print(f"[!] No CSV at '{CSV_PATH}' — upload one via the dashboard.")


# ── Disposition sets (mirrors Looker Studio CASE logic) ───────────────────

# Used for: Conversations, Unique Conversations
CONVO_DISPOSITIONS = {
    "Lead", "Hung up", "Cash Buyer", "Not Interested",
    "Wrong Number", "Wrong Address", "Callback - Soon", "Callback - Later",
    "Sold", "Listed", "Business", "DNC All Numbers",
}

# Used for: Contact Rate  (human contacts only — no wrong/DNC)
CONTACT_DISPOSITIONS = {
    "Lead", "Hung up", "Cash Buyer", "Not Interested",
    "Callback - Soon", "Callback - Later", "Sold", "Listed",
}

# Used for: Wrong Number Rate
WRONG_DISPOSITIONS = {"Wrong Number", "Wrong Address", "Business"}


# ── Stats ──────────────────────────────────────────────────────────────────
def compute_stats(df: pd.DataFrame) -> dict:
    if df.empty:
        return {
            "kpis": {"dials":0,"unique_owners":0,"conversations":0,"unique_convos":0,"leads":0},
            "campaigns":[], "disp_types":[],
            "disp_by_campaign":{}, "leads_by_campaign":{}, "rates_by_campaign":{},
        }

    def safe_rate(num, den):
        return round(num / den * 100, 2) if den else 0

    # ── Top-level KPIs ────────────────────────────────────────────────────
    # Dials: COUNT(Call: Contact Id)
    dials = len(df)

    # Unique owners: distinct contact IDs across all dials
    unique_owners = int(df["contact_id"].nunique())

    # Conversations: rows where disposition is in CONVO_DISPOSITIONS
    convo_mask  = df["disposition"].isin(CONVO_DISPOSITIONS)
    conversations = int(convo_mask.sum())

    # Unique Conversations: COUNT_DISTINCT(contact_id) WHERE disposition IN convo set
    unique_convos = int(df.loc[convo_mask, "contact_id"].nunique())

    # Leads
    lead_mask = df["disposition"] == "Lead"
    leads     = int(lead_mask.sum())

    # ── Per-campaign breakdown ────────────────────────────────────────────
    campaigns  = sorted(df["campaign"].unique().tolist())
    disp_types = [d for d in df["disposition"].unique() if d]

    disp_by_campaign, leads_by_campaign, rates_by_campaign = {}, {}, {}

    for camp in campaigns:
        sub  = df[df["campaign"] == camp]
        n    = len(sub)                                             # dials for this campaign

        sub_convo_mask = sub["disposition"].isin(CONVO_DISPOSITIONS)
        sub_convos     = int(sub_convo_mask.sum())                  # conversations
        sub_uq_convos  = int(sub.loc[sub_convo_mask, "contact_id"].nunique())  # unique convos
        sub_leads      = int((sub["disposition"] == "Lead").sum())
        sub_contacts   = int(sub["disposition"].isin(CONTACT_DISPOSITIONS).sum())
        sub_wrongs     = int(sub["disposition"].isin(WRONG_DISPOSITIONS).sum())

        disp_by_campaign[camp]  = {d: int((sub["disposition"] == d).sum()) for d in disp_types}
        leads_by_campaign[camp] = sub_leads

        rates_by_campaign[camp] = {
            # Contact Rate  = contact dispositions / Dials
            "contact_rate": safe_rate(sub_contacts,  n),
            # Pickup Rate   = Conversations / Dials
            "pickup_rate":  safe_rate(sub_convos,    n),
            # Wrong Rate    = wrong dispositions / Unique Conversations
            "wrong_rate":   safe_rate(sub_wrongs,    sub_uq_convos),
            # Leads Rate    = Leads / Unique Conversations
            "leads_rate":   safe_rate(sub_leads,     sub_uq_convos),
        }

    return {
        "kpis": {
            "dials":         dials,
            "unique_owners": unique_owners,
            "conversations": conversations,
            "unique_convos": unique_convos,
            "leads":         leads,
        },
        "campaigns":         campaigns,
        "disp_types":        disp_types,
        "disp_by_campaign":  disp_by_campaign,
        "leads_by_campaign": leads_by_campaign,
        "rates_by_campaign": rates_by_campaign,
    }


def filter_df(df, campaign, agent, disposition, date_from, date_to):
    if campaign:    df = df[df["campaign"]    == campaign]
    if agent:       df = df[df["agent"]       == agent]
    if disposition: df = df[df["disposition"] == disposition]
    if date_from:   df = df[df["date"]        >= date_from]
    if date_to:     df = df[df["date"]        <= date_to]
    return df


def filter_opts(df):
    return dict(
        campaigns    = sorted(df["campaign"].unique().tolist()) if not df.empty else [],
        agents       = sorted([a for a in df["agent"].unique().tolist() if a]) if not df.empty else [],
        dispositions = sorted([d for d in df["disposition"].unique().tolist() if d]) if not df.empty else [],
        dates        = sorted(df["date"].unique().tolist()) if not df.empty else [],
    )


# ── Routes ─────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    opts = filter_opts(_store["df"])
    return render_template("dashboard.html",
        **opts,
        csv_filename = _store["filename"],
        csv_rows     = _store["rows"],
    )


@app.route("/api/data")
def api_data():
    df = filter_df(
        _store["df"],
        request.args.get("campaign",    ""),
        request.args.get("agent",       ""),
        request.args.get("disposition", ""),
        request.args.get("date_from",   ""),
        request.args.get("date_to",     ""),
    )
    return jsonify(compute_stats(df))


@app.route("/api/upload", methods=["POST"])
def api_upload():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "No file in request"}), 400

    f = request.files["file"]
    if not f.filename:
        return jsonify({"ok": False, "error": "Empty filename"}), 400
    if not f.filename.lower().endswith(".csv"):
        return jsonify({"ok": False, "error": "Only .csv files accepted"}), 400

    try:
        raw     = f.read()
        # Validate columns before committing
        headers = set(pd.read_csv(io.BytesIO(raw), nrows=0).columns)
        missing = REQUIRED_COLUMNS - headers
        if missing:
            return jsonify({"ok": False, "error": f"Missing columns: {', '.join(sorted(missing))}"}), 400

        df = load_from_bytes(raw)

        # Hot-swap — no restart needed
        _store["df"]       = df
        _store["filename"] = f.filename
        _store["rows"]     = len(df)

        # Persist to disk so it survives a restart
        os.makedirs("data", exist_ok=True)
        with open(CSV_PATH, "wb") as out:
            out.write(raw)

        print(f"[↑] Dataset replaced → {f.filename} ({len(df):,} rows)")

        opts = filter_opts(df)
        return jsonify({"ok": True, "filename": f.filename, "rows": len(df), **opts})

    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/status")
def api_status():
    return jsonify({"filename": _store["filename"], "rows": _store["rows"]})


if __name__ == "__main__":
    app.run(debug=True, port=5000)
