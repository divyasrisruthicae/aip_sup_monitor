# =============================================================
#  config.py  --  THE ONLY FILE YOU NEED TO EDIT
#  Add countries, team members, and schedule settings here.
# =============================================================

# Where snapshots (last-seen state) and Excel reports are saved
SNAPSHOT_DIR = "snapshots"
OUTPUT_DIR   = "reports"

# =============================================================
#  TEAM  --  everyone here receives the Excel report by email
# =============================================================
TEAM =[
    {"name": "Divya", "email": "divya.n@cae.com"},
]

# =============================================================
#  EMAIL
#  Uses Outlook desktop automation (Windows + Outlook profile)
# =============================================================
EMAIL = {
    "enabled":        True,                  # set True to send emails via Outlook
    "from_name":      "AIP Monitor",
    "from_address":   "divya.n@cae.com",
    "subject_prefix": "[AIP Monitor]",
}

# =============================================================
#  SOURCES  --  websites to monitor
#
#  Each source needs:
#    id          -- unique key, no spaces         e.g. "india_aai"
#    name        -- display name in the report    e.g. "India - AAI"
#    country     -- country name                  e.g. "India"
#    region      -- region group                  e.g. "Asia / Pacific"
#    url         -- full URL of the AIP page
#    language    -- language code of the site     e.g. "en", "fr", "de"
#    pagination  -- True if site has Next/page buttons
#    js_required -- True if page content loads via JavaScript
#    ignore_ssl  -- True if site has SSL certificate issues
# =============================================================
SOURCES = [

    # --- Asia / Pacific ---
    {
        "id":          "india_aai",
        "name":        "India - AAI AIP Supplements",
        "country":     "India",
        "region":      "Asia / Pacific",
        "url":         "https://aim-india.aai.aero/aip-supplements",
        "language":    "en",
        "pagination":  True,
        "js_required": True,
        "ignore_ssl":  True,
    },
    {
        "id":          "australia_airservices",
        "name":        "Australia - Airservices AIP SUP and AIC",
        "country":     "Australia",
        "region":      "Asia / Pacific",
        "url":         "https://www.airservicesaustralia.com/aip/aip.asp?pg=50",
        "language":    "en",
        "pagination":  False,
        "js_required": True,
        "ignore_ssl":  False,
    },

    {
        "id":          "hongkong_ais",
        "name":        "Hong Kong - AIS AIP Supplements",
        "country":     "Hong Kong",
        "region":      "Asia / Pacific",
        "url":         "https://www.ais.gov.hk/#",
        "language":    "en",
        "pagination":  False,
        "js_required": True,
        "ignore_ssl":  False,
    },

    # --- Europe ---
    {
        "id":          "france_sia",
        "name":        "France - SIA SUP AIP Metropole",
        "country":     "France",
        "region":      "Europe",
        "url":         "https://www.sia.aviation-civile.gouv.fr/documents/supaip/aip/id/6?___store=english",
        "language":    "en",
        "pagination":  False,
        "js_required": True,
        "ignore_ssl":  False,
    }

    # More countries can be added here in the same format, for example:
    # {
    #     "id":          "germany_dfs",
    #     "name":        "Germany - DFS AIP Supplements",=
    #     "country":     "Germany",
    #     "region":      "Europe",
    #     "url":         "https://...",
    #     "language":    "de",
    #     "pagination":  False,
    #     "js_required": False,
    #     "ignore_ssl":  False,
    # },

]

# =============================================================
#  SCHEDULE  --  when the monitor runs automatically
# =============================================================
SCHEDULE = {
    "frequency": "daily",   # "daily" or "weekly"
    "time":      "08:00",   # 24-hour format
    "day":       "monday",  # only used when frequency = "weekly"
}


# =============================================================
#  HELPERS  --  used by aip_monitor.py, do not edit below
# =============================================================
def get_all_sources():
    return SOURCES

def get_recipient_emails():
    return [m["email"] for m in TEAM]