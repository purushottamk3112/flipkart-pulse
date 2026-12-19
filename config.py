

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from zoneinfo import ZoneInfo

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
BROWSER_PROFILE_DIR = DATA_DIR / "chromium_profile"
RAW_DOWNLOADS_DIR = DATA_DIR / "raw_downloads"
EXPORTS_DIR = APP_DIR / "exports"
MAPPINGS_DIR = DATA_DIR / "mappings"
PLANS_DIR = DATA_DIR / "plans"
IRIS_DIR = DATA_DIR / "iris"
SOURCE_MONITOR_PROFILE_DIR = (
    APP_DIR.parent / "flipkart-ads-monitor" / "data" / "chromium_profile"
)

FLIPKART_AD_ORIGIN = "https://advertising.flipkart.com"
BUSINESS_ACCOUNT_ID = "PFDBTE4TH3DS"
IST = ZoneInfo("Asia/Kolkata")


@dataclass(frozen=True)
class AccountConfig:
    brand: str
    channel_label: str  # "Minutes", "National", "Grocery"
    channel_code: str   # "FKQ", "FKN", "FKG"
    report_for: str     # Flipkart dropdown: "Minutes", "Flipkart", "Grocery"
    account_id: str
    business_id: str = BUSINESS_ACCOUNT_ID
    account_name: str = ""

    @property
    def reports_url(self) -> str:
        return (
            f"{FLIPKART_AD_ORIGIN}/ad-account/reports/others"
            f"?baccount={self.business_id}&aaccount={self.account_id}"
        )


ACCOUNTS: tuple[AccountConfig, ...] = (
    # Nimyle
    AccountConfig(
        brand="Nimyle",
        channel_label="Minutes",
        channel_code="FKQ",
        report_for="Minutes",
        account_id="GZYZMVS3S8XL",
        account_name="Nimyle_Quick",
    ),
    AccountConfig(
        brand="Nimyle",
        channel_label="National",
        channel_code="FKN",
        report_for="Flipkart",
        account_id="KTYW5JR10QVW",
        account_name="Nimyle National ITC",
    ),
    AccountConfig(
        brand="Nimyle",
        channel_label="Grocery",
        channel_code="FKG",
        report_for="Grocery",
        account_id="8WPAUJC5FUYJ",
        account_name="Nimyle_Grocery",
    ),
    # Fiama
    AccountConfig(
        brand="Fiama",
        channel_label="Minutes",
        channel_code="FKQ",
        report_for="Minutes",
        account_id="JNGQ2414ONLE",
        account_name="Fiama_Quick",
    ),
    AccountConfig(
        brand="Fiama",
        channel_label="National",
        channel_code="FKN",
        report_for="Flipkart",
        account_id="7NZVX4TMSDO6",
        account_name="Fiama National ITC",
    ),
    AccountConfig(
        brand="Fiama",
        channel_label="Grocery",
        channel_code="FKG",
        report_for="Grocery",
        account_id="A97AEOOCYGNV",
        account_name="Fiama_Grocery",
    ),
    # Savlon
    AccountConfig(
        brand="Savlon",
        channel_label="Minutes",
        channel_code="FKQ",
        report_for="Minutes",
        account_id="4UKIBIH61EPV",
        account_name="Savlon_Quick",
    ),
    AccountConfig(
        brand="Savlon",
        channel_label="National",
        channel_code="FKN",
        report_for="Flipkart",
        account_id="1ZLM6XGW9LBO",
        account_name="Savlon National ITC",
    ),
    # Vivel
    AccountConfig(
        brand="Vivel",
        channel_label="Minutes",
        channel_code="FKQ",
        report_for="Minutes",
        account_id="MGZ1T4KXE3BG",
        account_name="Vivel_Quick",
    ),
    AccountConfig(
        brand="Vivel",
        channel_label="National",
        channel_code="FKN",
        report_for="Flipkart",
        account_id="A93UJT8XM200",
        account_name="Vivel National ITC",
    ),
    # Engage
    AccountConfig(
        brand="Engage",
        channel_label="Minutes",
        channel_code="FKQ",
        report_for="Minutes",
        account_id="Q2ZRC1E5NE5Q",
        account_name="Engage_Quick",
    ),
    AccountConfig(
        brand="Engage",
        channel_label="National",
        channel_code="FKN",
        report_for="Flipkart",
        account_id="KAWPOFFEM5IB",
        account_name="Engage National ITC",
    ),
)

# Canonical ordered portfolio list per brand (matches WOW Auto / Monthly templates)
BRAND_PORTFOLIOS: dict[str, list[str]] = {
    "Nimyle": ["HERBAL", "LEMONGRASS", "WHITE"],
    "Fiama": ["1.4L Refill", "895Ml SG", "JHM BW", "JHM soap", "SG", "Soap"],
    "Savlon": ["ASL", "HW 1300", "HW 650", "HW", "Acne BW", "Melanin BW", "Soap", "Wipes", "Spray"],
    "Vivel": ["400ml Refill BW", "1500ml Refill BW", "200ml Bottle-Ghar", "Vivel New Body Wash", "Soap"],
    "Engage": ["Deo", "Lamante", "Old EDP", "New EDP", "Perfume Spray", "Travel EDP", "Vibes", "Roll On"],
}

# Per-channel canonical portfolio lists so non-applicable portfolios (e.g. Fiama JHM BW in Minutes)
# are excluded cleanly across every brand.
CHANNEL_PORTFOLIOS: dict[tuple[str, str], list[str]] = {
    # Nimyle
    ("Nimyle", "FKQ"): ["HERBAL", "LEMONGRASS", "WHITE"],
    ("Nimyle", "FKN"): ["HERBAL", "LEMONGRASS", "WHITE"],
    ("Nimyle", "FKG"): ["HERBAL", "LEMONGRASS", "WHITE"],
    # Fiama (JHM BW is National-only; excluded from Minutes and Grocery)
    ("Fiama", "FKQ"): ["1.4L Refill", "895Ml SG", "JHM soap", "SG", "Soap"],
    ("Fiama", "FKN"): ["1.4L Refill", "895Ml SG", "JHM BW", "JHM soap", "SG", "Soap"],
    ("Fiama", "FKG"): ["1.4L Refill", "895Ml SG", "JHM soap", "SG", "Soap"],
    # Savlon (Minutes splits HW 1300/HW 650 + Spray/Wipes; National uses HW + Acne BW/Melanin BW)
    ("Savlon", "FKQ"): ["ASL", "HW 1300", "HW 650", "Soap", "Wipes", "Spray"],
    ("Savlon", "FKN"): ["ASL", "HW", "Acne BW", "Melanin BW", "Soap"],
    # Vivel (400ml & 200ml Bottle-Ghar are Minutes-only; 1500ml Refill BW is National-only)
    ("Vivel", "FKQ"): ["400ml Refill BW", "200ml Bottle-Ghar", "Vivel New Body Wash", "Soap"],
    ("Vivel", "FKN"): ["1500ml Refill BW", "Vivel New Body Wash", "Soap"],
    # Engage (New EDP is excluded by default from Minutes per Nov templates; live data still auto-adds if present)
    ("Engage", "FKQ"): ["Deo", "Lamante", "Old EDP", "Perfume Spray", "Travel EDP", "Vibes", "Roll On"],
    ("Engage", "FKN"): ["Deo", "Lamante", "Old EDP", "New EDP", "Perfume Spray", "Travel EDP", "Vibes", "Roll On"],
}

# Per-channel FSN Master portfolio overrides where the same SKU belongs to channel-specific buckets
CHANNEL_FSN_PORTFOLIO_MAP: dict[tuple[str, str], dict[str, str]] = {
    ("Savlon", "FKN"): {
        "HW 1300": "HW",
        "HW 650": "HW",
        "Hand Wash": "HW",
        "New Body Wash": "Acne BW",
    },
    ("Savlon", "FKQ"): {
        "HW": "HW 1300",
        "Hand Wash": "HW 650",
    },
}

# Per-channel campaign rules evaluated before brand-wide rules when channel_code is known
CHANNEL_CAMPAIGN_PORTFOLIO_RULES: dict[tuple[str, str], list[tuple[tuple[str, ...], str]]] = {
    ("Savlon", "FKQ"): [
        (("asl", "antiseptic"), "ASL"),
        (("1300ml", "1300"), "HW 1300"),
        (("650ml", "650"), "HW 650"),
        (("spray",), "Spray"),
        (("wipes", "wipe"), "Wipes"),
        (("soap", "soaps", "glycerin"), "Soap"),
    ],
    ("Savlon", "FKN"): [
        (("asl", "antiseptic"), "ASL"),
        (("hand wash", "handwash"), "HW"),
        (("acne",), "Acne BW"),
        (("melanin",), "Melanin BW"),
        (("soap", "soaps", "glycerin"), "Soap"),
    ],
}

# Ordered (token_tuple_any_match, target_portfolio) rules for Campaign Name mapping
# Evaluated top-to-bottom so more specific rules match first.
CAMPAIGN_PORTFOLIO_RULES: dict[str, list[tuple[tuple[str, ...], str]]] = {
    "Nimyle": [
        (("herbal", "herbals"), "HERBAL"),
        (("lemongrass", "lemo"), "LEMONGRASS"),
        (("white", "whites", "pine"), "WHITE"),
    ],
    "Fiama": [
        (("1400", "1.4l", "1.4 l", "refill"), "1.4L Refill"),
        (("895",), "895Ml SG"),
        (("jhmbody", "jhm body", "jhm_bw", "jhm bw"), "JHM BW"),
        (("jhm soap", "jhm_soap", "soaps jhm"), "JHM soap"),
        (("gbb", "soap", "soaps"), "Soap"),
        (("shower gel", "shower_gel", "_sg_", "sg_"), "SG"),
    ],
    "Savlon": [
        (("asl", "antiseptic"), "ASL"),
        (("1300ml", "1300"), "HW 1300"),
        (("650ml", "650"), "HW 650"),
        (("hand wash", "handwash"), "HW"),
        (("acne",), "Acne BW"),
        (("melanin",), "Melanin BW"),
        (("spray",), "Spray"),
        (("wipes", "wipe"), "Wipes"),
        (("soap", "soaps", "glycerin"), "Soap"),
    ],
    "Vivel": [
        (("1500ml", "1500"), "1500ml Refill BW"),
        (("400ml", "400"), "400ml Refill BW"),
        (("200ml", "bottle-ghar"), "200ml Bottle-Ghar"),
        (("vivel new body wash", "new body wash", "hyaluronic", "kojic"), "Vivel New Body Wash"),
        (("soap", "soaps"), "Soap"),
    ],
    "Engage": [
        (("new edp", "new_edp"), "New EDP"),
        (("old edp", "old_edp"), "Old EDP"),
        (("travel edp", "travel_edp", "travel_", "travel"), "Travel EDP"),
        (("lamante", "l'amante"), "Lamante"),
        (("perfume spray", "perfume_spray"), "Perfume Spray"),
        (("vibes", "mass gifting", "celebration"), "Vibes"),
        (("roll on", "roll_on", "rollon"), "Roll On"),
        (("deo", "nudge", "tickle"), "Deo"),
    ],
}

INTENTS: list[str] = ["Brand", "Comp", "Generic"]
GENDERS: list[str] = ["Men", "Women", "Unisex"]

PLACEMENTS_FKQ: list[str] = [
    "Home Page",
    "Product Page",
    "Top of Search",
    "Rest of Search",
    "Top of Browse",
    "Rest of Browse",
    "Cart page",
]

PLACEMENTS_FKN: list[str] = [
    "Home Page",
    "Product Page",
    "Top of Search",
    "Rest of Search",
    "Top of Browse",
    "Rest of Browse",
]


def ensure_directories() -> None:
    for d in (
        DATA_DIR,
        BROWSER_PROFILE_DIR,
        RAW_DOWNLOADS_DIR,
        EXPORTS_DIR,
        MAPPINGS_DIR,
        PLANS_DIR,
        IRIS_DIR,
    ):
        d.mkdir(parents=True, exist_ok=True)


# Flipkart IRIS (Brand Analytics & SOV) configuration per ITC brand and channel
IRIS_MARKETPLACE_MAP: dict[str, str] = {
    "National": "flipkart",
    "Minutes": "hyperlocal",
    "Both": "all",
}

IRIS_BRAND_CONFIG: dict[str, dict[str, object]] = {
    "Nimyle": {
        "brand_ids": ["nimyle"],
        "categories": ["householdsuppliesandconsummables"],
        "default_category": "householdsuppliesandconsummables",
        "seed_keywords": [
            "floor cleaner", "phenyl", "neem phenyl", "white phenyl", "floor cleaner liquid",
            "neem floor cleaner", "final", "nimyle", "nimyle floor cleaner",
            "lizol floor cleaner", "lizol", "beco floor cleaner", "gonyle",
            "domex floor cleaner", "black phenyl", "phenyle", "disinfectant floor cleaner",
        ],
        "competitors": [
            "Lizol", "Domex", "Beco", "Flipkart Supermart", "Gainda", "Vim", "Harpic",
            "Cleanmate", "Presto", "Nirmoya", "IHP", "Mr Muscle", "Sanifresh", "Trishul",
        ],
    },
    "Fiama": {
        "brand_ids": ["fiama", "fiama di wills"],
        "categories": ["grooming"],
        "default_category": "grooming",
        "seed_keywords": [
            "body wash", "shower gel", "soap", "soaps", "bath soaps", "soap bath soap",
            "fiama", "fiama soap", "fiama soaps", "fiama body wash", "fiama shower gel",
            "fiama gel bar", "dove soap", "pears soap", "pears body wash", "lux soap",
            "santoor soap", "cinthol soap", "nivea body wash", "chemist at play body wash",
        ],
        "competitors": [
            "Dove", "Pears", "Lux", "Santoor", "Cinthol", "Nivea", "Chemist at Play",
            "mCaffeine", "Dettol", "Lifebuoy", "Palmolive", "Biotique", "The Body Shop",
        ],
    },
    "Savlon": {
        "brand_ids": ["savlon"],
        "categories": ["grooming", "householdsuppliesandconsummables", "medicalsupplies"],
        "default_category": "grooming",
        "seed_keywords": [
            "handwash refill", "hand wash", "hand wash refill", "handwash refill pouch",
            "liquid handwash refill", "soaps", "soap", "wipes", "antiseptic liquid",
            "savlon", "savlon soap", "savlon hand wash", "savlon glycerin soap",
            "dettol liquid", "dettol hand wash", "dettol soap", "dettol wipes", "lifebuoy",
        ],
        "competitors": [
            "Dettol", "Lifebuoy", "Godrej Protekt", "Palmolive", "Lux", "Dove",
            "Santoor", "Betadine", "Peer", "Boroplus", "Himalaya",
        ],
    },
    "Vivel": {
        "brand_ids": ["vivel"],
        "categories": ["grooming"],
        "default_category": "grooming",
        "seed_keywords": [
            "body wash", "shower gel", "soap", "soaps", "body wash refill", "shower gel refill pack",
            "vivel", "vivel soap", "vivel body wash", "vivel kojic body wash",
            "dove soap", "lux soap", "santoor soap", "pears body wash", "chemist at play",
            "ghar soap", "nivea body wash",
        ],
        "competitors": [
            "Dove", "Lux", "Santoor", "Pears", "Chemist at Play", "Ghar",
            "mCaffeine", "Nivea", "Cinthol", "Medimix", "Rexona",
        ],
    },
    "Engage": {
        "brand_ids": ["engage", "engage blush"],
        "categories": ["fragrance"],
        "default_category": "fragrance",
        "seed_keywords": [
            "perfume", "perfumes", "body spray", "deo", "deodorant", "women perfume",
            "perfume men", "perfume combo", "deodorant women", "deo for men",
            "engage", "engage perfume", "engage body spray", "engage deo", "engage w2", "engage m1",
            "bellavita", "bellavita perfume", "fogg", "wild stone", "denver", "beardo", "plum perfume",
        ],
        "competitors": [
            "Bella Vita", "BellaVita", "Fogg", "Wild Stone", "Denver", "Beardo",
            "Plum", "Park Avenue", "Axe", "Nivea", "Secret", "The Man Company", "Riya", "Ramsons",
        ],
    },
}


def get_brands() -> list[str]:
    seen: list[str] = []
    for acc in ACCOUNTS:
        if acc.brand not in seen:
            seen.append(acc.brand)
    return seen


def get_accounts_for_brand(brand: str) -> list[AccountConfig]:
    return [a for a in ACCOUNTS if a.brand.lower() == brand.lower()]


def get_account(brand: str, channel_label: str) -> AccountConfig:
    for a in ACCOUNTS:
        if a.brand.lower() == brand.lower() and a.channel_label.lower() == channel_label.lower():
            return a
    raise ValueError(f"No account configured for brand={brand!r}, channel={channel_label!r}")


def get_portfolios_for_channel(brand: str, channel_code: str) -> list[str]:
    """Return the canonical portfolio list active for (brand, channel_code)."""
    ch_list = CHANNEL_PORTFOLIOS.get((brand, channel_code.upper()))
    if ch_list is not None:
        return list(ch_list)
    return list(BRAND_PORTFOLIOS.get(brand, []))


def resolve_fsn_portfolio_for_channel(brand: str, channel_code: str, portfolio: str) -> str:
    """Translate a brand-level FSN Master portfolio label into its channel-specific bucket."""
    ov = CHANNEL_FSN_PORTFOLIO_MAP.get((brand, channel_code.upper()))
    if not ov:
        return portfolio
    return ov.get(portfolio, portfolio)
