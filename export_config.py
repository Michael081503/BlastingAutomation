"""Edit the filenames here, then save and rerun the Streamlit app.

Change only the quoted names on the RIGHT. Keep the dictionary keys on the LEFT.
GEO filename settings are first. All output files are CSV.
GEO names below already include the Area. The app adds _Email or _Viber and .csv.
"""

# ==================== EDIT YOUR GEO FILENAMES HERE ====================
# Each entry is the full base filename for one group. All levels are combined.
# CSL, PL and SLA always use their Area's GEO NEGA LOANS file, at every status.
GEO_LOANS_FILENAMES_VERSION = 1
GEO_OUTPUT_FILENAMES = {
    # MINDANAO: edit the five filenames on the right.
    "mindanao_qualified_cards": "CS AMNESTY GEO CARDS - MINDANAO",
    "mindanao_qualified_bel": "CS AMNESTY GEO BEL - MINDANAO",
    "mindanao_blank_cards": "GEO NEGA CARDS - MINDANAO",
    "mindanao_blank_bel": "GEO NEGA BEL - MINDANAO",
    "mindanao_blank_other_products": "GEO NEGA LOANS - MINDANAO",

    # REGION 3: edit the five filenames on the right.
    "r3_qualified_cards": "CS AMNESTY GEO CARDS - R3",
    "r3_qualified_bel": "CS AMNESTY GEO BEL - R3",
    "r3_blank_cards": "GEO NEGA CARDS - R3",
    "r3_blank_bel": "GEO NEGA BEL - R3",
    "r3_blank_other_products": "GEO NEGA LOANS - R3",

    # Review files, used only when unmatched products or Areas are present.
    "mindanao_qualified_review": "GEO_QUALIFIED_OTHER_PRODUCTS_REVIEW_MINDANAO",
    "r3_qualified_review": "GEO_QUALIFIED_OTHER_PRODUCTS_REVIEW_R3",
    "area_review_qualified_cards": "CS AMNESTY GEO CARDS_AREA_REVIEW",
    "area_review_qualified_bel": "CS AMNESTY GEO BEL_AREA_REVIEW",
    "area_review_blank_cards": "GEO_BLANK_CARDS_AREA_REVIEW",
    "area_review_blank_bel": "GEO_BLANK_BEL_AREA_REVIEW",
    "area_review_blank_other_products": "GEO_BLANK_OTHER_PRODUCTS_AREA_REVIEW",
    "area_review_qualified_review": "GEO_QUALIFIED_OTHER_PRODUCTS_REVIEW_AREA_REVIEW",
}

# Name of the GEO ZIP download.
GEO_ZIP_FILENAME = "GEO_AREA_CHRISTMAS_AMNESTY_FILES.zip"

# Example: "CS AMNESTY GEO CARDS_MINDANAO" becomes
# CS AMNESTY GEO CARDS_MINDANAO_Email.csv and CS AMNESTY GEO CARDS_MINDANAO_Viber.csv.
# CHANNEL_SUFFIXES below controls the Email/Viber part for both workflows.


# ==================== STANDARD NEGATIVE FILENAMES ====================
# RECO doclass follows the first matching filename label, in this order.
RECO_DOCLASS_BY_FILENAME = {
    "L1": "SBC Cards L1",
    "L6": "SBC Cards L6",
    "PL": "PL Recovery",
}

OUTPUT_FILENAMES = {
    "qualified_cards_level_1": "CS AMNESTY NEGA CARDS - L1",
    "qualified_cards_level_6": "CS AMNESTY NEGA CARDS - L6",
    "qualified_bel": "CS AMNESTY NEGA BEL - PL",
    "blank_cards_level_1": "RECO NEGA CARDS - L1",
    "blank_cards_level_6": "RECO NEGA CARDS - L6",
    "blank_bel": "RECO NEGA BEL - PL",
    "blank_other_products": "RECO NEGA LOANS - PL",
    # Used only if qualified rows do not match any of the three rules above.
    "qualified_review": "NEGATIVE_QUALIFIED_REVIEW",
    # Used only for blank-status CARDS at levels other than Level 1 or Level 6.
    "blank_review": "NEGATIVE_BLANK_REVIEW",
}

# These are appended to EVERY base filename above (before the file extension).
CHANNEL_SUFFIXES = {
    "email": "_Email",
    "viber": "_Viber",
}

# Filename for the download containing all of the separate files.
ZIP_FILENAME = "NEGATIVE_CHRISTMAS_AMNESTY_FILES.zip"

# Source-tagged NEW ENDO accounts without populated GEO areas keep both contacts.
NEW_ENDO_OUTPUT_FILENAMES = {
    "cards_level_1": "NEW ENDO L1",
    "cards_level_6": "NEW ENDO L6",
    "bel": "NEW ENDO PL",
    "other_products": "NEW ENDO LOANS - PL",
    "cards_review": "NEW ENDO CARDS REVIEW",
}

# Convert the names on source-tagged endorsements to their CMS agent codes.
NEW_ENDO_AGENT_CODES: dict[str, str | None] = {
    "BRISTOL, WILMA MASUHOL": "WMBRISTOL",
    "CASTILLO, MA AURA MEJIA": "MMCASTILLO",
    "BARRAMEDA, DIANA REY REY": "DRBARRAMEDA",
    "CALIMQUIM, JULIUS SANCHEZ": "JSCALIMQUIM",
    "SALAMEDA, KIT JOHNLEY QUIAPO": "KSALAMEDA",
    "BARUA, JEHAN A.": "JBARUA",
    "DELA CRUZ, ERIKA MAE C.": "EMCDELACRUZ",
    "BULATAO, JOSHUA BORJA": "JBBULATAO",
    "RODRIGO, ROSE ANN": "RERODRIGO",
    "ROMARES, DANIELA JHANE": "DROMARES",
    "EVANGELIO, TRISHA MAE": "TEVANGELIO",
    "MAMARIL, ANDREA PABLO": "APMAMARIL",
    "DE GUZMAN, ROCHELLE FERRER": "RFDEGUZMAN",
    "BATALLER, JENAYRINE LABRADOR": "JBATALLER",
    "BUNGHANOY, THESSA": "THBUNGHANOY",
    "VINOYA, ROSALIE": "ROSVINOYA",
    "BELMONTE, JEYCEE PALATTAO": "JPBELMONTE",
    "URBANO, JERIZA MAE": "JURBANO",
    "TONGCO, KEVIN GABRIEL": "KTONGCO",
    "TAMPOS, ALTHEA ANGELINE": "ATAMPOS",
    "ERGUIZA, JOHN": "JERGUIZA",
    "CANO, RENZO DERECK": "RCANO",
    "ESCAÑO, ANTHON BUGAYONG": "ABESCAO",
    "MADRID, SIMEON": "SPMADRID",
    "MATOL, ROSALIN": "RPMATOL",
    "ROYOL, MARY LUZBHEL": None,
    "URETA, MIKE H.": "MIURETA",
    "DELOS REYES, ROLDAN JR.": "RBDELOSREYES",
    "MANGALIAG, GLENN MARK": "GAMANGALIAG",
    "BALUYOT, PAMELA": "PBBALUYOT",
    "SUEDO, DANIELA": "DSUEDO",
    "GABUTAN, TRICIA FE": "TGABUTAN",
    "BALBIRAN, FAMELA FAYE ROSALES": "FRBALBIRAN",
}

# Canonical names for the published agent codes used by CMS Taggings.
NEW_ENDO_CMS_AGENT_NAMES = {
    **{code: name for name, code in NEW_ENDO_AGENT_CODES.items() if code},
    "MVROYOL": "ROYOL, MARY LUZBHEL",
    "SPMADRID": "BALBIRAN, FAMELA FAYE ROSALES",
}


# Default destination for "Save files to folder". Relative paths start here in the project.
# You can also change this folder in the app before saving.
OUTPUT_FOLDER = "output"

# AUTOSTAT: primary_key containing BEL versus all other accounts.
AUTOSTAT_BEL_FILENAMES = {
    "BEL": "NEGATIVE B4 - BEL",
    "Other": "NEGATIVE B4 - CARDS",
}

# B2 blasting template: match DataGrid accounts to the current SBC database.
AUTOSTAT_B2_FILENAMES = {
    "CARDS": "NEGATIVE B2 - CARDS",
    "BEL": "NEGATIVE B2 - BEL",
}

# B4 blasting template: match DataGrid accounts to the B4 endorsement database.
AUTOSTAT_B4_FILENAMES = {
    "CARDS": "NEGATIVE B4 - CARDS",
    "BEL": "NEGATIVE B4 - BEL",
}

# Alternate exported accounts between these agents separately in each CARDS/BEL file.
COLLECTION_AGENTS = (
    ("Almera Ranceli", "AMRANCELI"),
    ("Kyarill Palima", "KPALIMA"),
)

# Shared GEO and RECO roster. RECO moves the first agent to the end each day.
GEO_RECO_AGENTS = (
    ("Andrea Mamaril", "APMAMARIL"),
    ("Rosalie Vinoya", "ROSVINOYA"),
    ("Jenayrine Bataller", "JBATALLER"),
)
GEO_RECO_CYCLE_START = "2026-10-30"

# GEO repeats this fixed order for every output group, every day.
GEO_AGENT_ROSTER_VERSION = 1
GEO_AGENTS = GEO_RECO_AGENTS
