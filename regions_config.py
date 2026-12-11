# =============================================================
#  regions_config.py  --  which countries belong to which region
#  (config.py and config_new.py are NOT touched)
#
#  "sources" = the "id" of each country from config.py / config_new.py
#  "team"    = who gets this region's email.
#              Leave it empty [] for now -> the email goes to the TEAM in config.py (you)
#              Later add owners like: {"name": "Owner Name", "email": "owner@cae.com"}
#
#  Each source must be in ONLY ONE region (they share snapshot files).
#  New country? Add it to config.py / config_new.py as usual, then add its id here.
# =============================================================

REGIONS = {
    "Africa": {
        "team": [],
        "sources": ["algeria_sia", "south_africa_sacaa", "egypt_nansc"],
    },
    "Asia Pacific": {
        "team": [],
        "sources": [
            "india_aai", "australia_airservices", "hongkong_ais", "thailand_caat",
            "indonesia_iwish", "korea_koca", "malaysia_caam", "singapore_caas",
            "japan_swim", "taiwan_caa", "asecna", "rwanda_asecna",
        ],
    },
    "Europe": {
        "team": [],
        # naviair = Denmark + Faroe Islands + Greenland (all Europe in the region list)
        "sources": [
            "france_sia", "latvia_lgs", "austria_acg", "naviair",
            "belgium_lux_skeyes", "germany_dfs",
            "iceland_avians", "finland_fintraffic",
        ],

    },
    "Middle East": {
        "team": [],
        "sources": ["saudi_sans"],
    },
    "North America": {
        "team": [],
        "sources": ["canada_navcanada", "cocesna", "panama_aac"],
    },
    "South America": {
        "team": [],
        "sources": ["argentina_anac", "paraguay_dinac"],
    },
}

# How many countries run at the same time (each opens its own browser).
# 3 is safe for a normal laptop. Try 4 if the PC is fast.
MAX_PARALLEL = 3

# Retry settings for failed countries (same idea as the main tool)
RETRY_ROUNDS       = 2
RETRY_WAIT_SECONDS = 20
