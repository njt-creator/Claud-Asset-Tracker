"""
Asset universe configuration.
Market cap estimates for commodities based on World Gold Council / IMF data.
All tickers verified against Yahoo Finance availability.
"""

# ---------------------------------------------------------------------------
# US Large-Cap Equities  (ticker, display name)
# ---------------------------------------------------------------------------
US_STOCKS = [
    ("NVDA",  "NVIDIA"),
    ("AAPL",  "Apple"),
    ("MSFT",  "Microsoft"),
    ("AMZN",  "Amazon"),
    ("GOOGL", "Alphabet (A)"),
    ("META",  "Meta Platforms"),
    ("TSLA",  "Tesla"),
    ("BRK-B", "Berkshire Hathaway B"),
    ("AVGO",  "Broadcom"),
    ("WMT",   "Walmart"),
    ("LLY",   "Eli Lilly"),
    ("JPM",   "JPMorgan Chase"),
    ("V",     "Visa"),
    ("XOM",   "ExxonMobil"),
    ("MA",    "Mastercard"),
    ("ORCL",  "Oracle"),
    ("COST",  "Costco"),
    ("NFLX",  "Netflix"),
    ("HD",    "Home Depot"),
    ("ABBV",  "AbbVie"),
    ("JNJ",   "Johnson & Johnson"),
    ("BAC",   "Bank of America"),
    ("PLTR",  "Palantir"),
    ("PM",    "Philip Morris"),
    ("UNH",   "UnitedHealth"),
    ("TMUS",  "T-Mobile US"),
    ("KO",    "Coca-Cola"),
    ("IBM",   "IBM"),
    ("GS",    "Goldman Sachs"),
    ("MRK",   "Merck"),
    ("CVX",   "Chevron"),
    ("PEP",   "PepsiCo"),
    ("ACN",   "Accenture"),
    ("CRM",   "Salesforce"),
    ("ADBE",  "Adobe"),
    ("AMD",   "AMD"),
    ("TXN",   "Texas Instruments"),
    ("CSCO",  "Cisco"),
    ("TMO",   "Thermo Fisher"),
    ("ISRG",  "Intuitive Surgical"),
    ("NOW",   "ServiceNow"),
    ("UBER",  "Uber"),
    ("BKNG",  "Booking Holdings"),
    ("QCOM",  "Qualcomm"),
    ("MU",    "Micron Technology"),
    ("CAT",   "Caterpillar"),
    ("LOW",   "Lowe's"),
    ("DE",    "Deere & Co"),
    ("DIS",   "Walt Disney"),
    ("SPGI",  "S&P Global"),
    ("AXP",   "American Express"),
    ("RTX",   "RTX Corp"),
    ("LMT",   "Lockheed Martin"),
    ("BLK",   "BlackRock"),
    ("AMGN",  "Amgen"),
    ("GILD",  "Gilead Sciences"),
    ("SYK",   "Stryker"),
    ("NEE",   "NextEra Energy"),
    ("PFE",   "Pfizer"),
    ("GE",    "GE Aerospace"),
    ("HON",   "Honeywell"),
    ("CI",    "Cigna"),
    ("ELV",   "Elevance Health"),
    ("PGR",   "Progressive"),
    ("CB",    "Chubb"),
    ("MMC",   "Marsh & McLennan"),
    ("CME",   "CME Group"),
    ("ICE",   "Intercontinental Exchange"),
    ("AON",   "Aon"),
    ("SCHW",  "Charles Schwab"),
    ("WFC",   "Wells Fargo"),
    ("MS",    "Morgan Stanley"),
    ("C",     "Citigroup"),
    ("USB",   "US Bancorp"),
    ("PNC",   "PNC Financial"),
    ("TT",    "Trane Technologies"),
    ("EMR",   "Emerson Electric"),
    ("ETN",   "Eaton"),
    ("AMAT",  "Applied Materials"),
    ("LRCX",  "Lam Research"),
    ("KLAC",  "KLA Corp"),
    ("MRVL",  "Marvell Technology"),
    ("ARM",   "ARM Holdings"),
    ("PANW",  "Palo Alto Networks"),
    ("CRWD",  "CrowdStrike"),
    ("SNOW",  "Snowflake"),
    ("DDOG",  "Datadog"),
    ("NET",   "Cloudflare"),
    ("SHOP",  "Shopify"),
    ("SQ",    "Block"),
    ("PYPL",  "PayPal"),
    ("COIN",  "Coinbase"),
    ("MSTR",  "MicroStrategy"),
]

# ---------------------------------------------------------------------------
# Global Equities (ADRs + primary US listings of non-US companies)
# ---------------------------------------------------------------------------
GLOBAL_STOCKS = [
    ("TSM",   "Taiwan Semiconductor", "Taiwan"),
    ("ASML",  "ASML Holding", "Netherlands"),
    ("NVO",   "Novo Nordisk", "Denmark"),
    ("SAP",   "SAP SE", "Germany"),
    ("SHEL",  "Shell", "UK/Netherlands"),
    ("TTE",   "TotalEnergies", "France"),
    ("AZN",   "AstraZeneca", "UK/Sweden"),
    ("SNY",   "Sanofi", "France"),
    ("RHHBY", "Roche Holding", "Switzerland"),
    ("NSRGY", "Nestlé", "Switzerland"),
    ("BHP",   "BHP Group", "Australia"),
    ("RIO",   "Rio Tinto", "UK/Australia"),
    ("VALE",  "Vale", "Brazil"),
    ("TM",    "Toyota Motor", "Japan"),
    ("HMC",   "Honda Motor", "Japan"),
    ("BABA",  "Alibaba Group", "China"),
    ("TCEHY", "Tencent Holdings", "China"),
    ("PDD",   "PDD Holdings", "China"),
    ("BIDU",  "Baidu", "China"),
    ("JD",    "JD.com", "China"),
    ("INFY",  "Infosys", "India"),
    ("WIT",   "Wipro", "India"),
    ("HDB",   "HDFC Bank", "India"),
    ("HSBC",  "HSBC Holdings", "UK"),
    ("BP",    "BP", "UK"),
    ("GSK",   "GSK", "UK"),
    ("LVMUY", "LVMH", "France"),
    ("OR",    "L'Oréal", "France"),  # OTC
    ("SIEGY", "Siemens", "Germany"),
    ("MBGAF", "Mercedes-Benz", "Germany"),
    ("BMWYY", "BMW", "Germany"),
    ("NVS",   "Novartis", "Switzerland"),
    ("UBS",   "UBS Group", "Switzerland"),
    ("2222.SR","Saudi Aramco", "Saudi Arabia"),
    ("005930.KS","Samsung Electronics", "South Korea"),
]

# ---------------------------------------------------------------------------
# Cryptocurrencies  (CoinGecko ID, display name, symbol)
# ---------------------------------------------------------------------------
CRYPTO_ASSETS = [
    ("bitcoin",          "Bitcoin",       "BTC"),
    ("ethereum",         "Ethereum",      "ETH"),
    ("tether",           "Tether",        "USDT"),   # stablecoin - mark
    ("binancecoin",      "BNB",           "BNB"),
    ("solana",           "Solana",        "SOL"),
    ("usd-coin",         "USD Coin",      "USDC"),   # stablecoin
    ("ripple",           "XRP",           "XRP"),
    ("dogecoin",         "Dogecoin",      "DOGE"),
    ("toncoin",          "Toncoin",       "TON"),
    ("cardano",          "Cardano",       "ADA"),
    ("avalanche-2",      "Avalanche",     "AVAX"),
    ("shiba-inu",        "Shiba Inu",     "SHIB"),
    ("chainlink",        "Chainlink",     "LINK"),
    ("polkadot",         "Polkadot",      "DOT"),
    ("bitcoin-cash",     "Bitcoin Cash",  "BCH"),
    ("tron",             "TRON",          "TRX"),
    ("near",             "NEAR Protocol", "NEAR"),
    ("litecoin",         "Litecoin",      "LTC"),
    ("uniswap",          "Uniswap",       "UNI"),
    ("internet-computer","Internet Computer","ICP"),
    ("ethereum-classic", "Ethereum Classic","ETC"),
    ("stellar",          "Stellar",       "XLM"),
    ("matic-network",    "Polygon",       "MATIC"),
    ("cosmos",           "Cosmos",        "ATOM"),
    ("monero",           "Monero",        "XMR"),
]

# ---------------------------------------------------------------------------
# Commodities
# yfinance futures tickers + supply data for market cap estimation
# Supply sources: World Gold Council, Silver Institute, USGS
# ---------------------------------------------------------------------------
COMMODITIES = [
    # (yf_ticker, display_name, unit, supply_for_mcap, supply_unit, supply_source)
    ("GC=F",  "Gold",         "USD/troy oz",   216265.0,   "tonnes",   "World Gold Council 2024"),
    ("SI=F",  "Silver",       "USD/troy oz",   1740000.0,  "tonnes",   "Silver Institute 2024"),
    ("CL=F",  "WTI Crude Oil","USD/bbl",       None,       None,       None),
    ("BZ=F",  "Brent Crude",  "USD/bbl",       None,       None,       None),
    ("NG=F",  "Natural Gas",  "USD/MMBtu",     None,       None,       None),
    ("HG=F",  "Copper",       "USD/lb",        None,       None,       None),
    ("PA=F",  "Palladium",    "USD/troy oz",   None,       None,       None),
    ("PL=F",  "Platinum",     "USD/troy oz",   None,       None,       None),
    ("ZC=F",  "Corn",         "USD/bushel",    None,       None,       None),
    ("ZW=F",  "Wheat",        "USD/bushel",    None,       None,       None),
    ("ZS=F",  "Soybeans",     "USD/bushel",    None,       None,       None),
    ("LE=F",  "Live Cattle",  "USD/lb",        None,       None,       None),
    ("LBS=F", "Lumber",       "USD/1000 bd ft",None,       None,       None),
    ("KC=F",  "Coffee",       "USD/lb",        None,       None,       None),
    ("CC=F",  "Cocoa",        "USD/metric ton",None,       None,       None),
    ("SB=F",  "Sugar",        "USD/lb",        None,       None,       None),
    ("CT=F",  "Cotton",       "USD/lb",        None,       None,       None),
]

# ---------------------------------------------------------------------------
# Market Indices / Benchmark ETFs
# ---------------------------------------------------------------------------
INDICES = [
    ("^GSPC",  "S&P 500 Index"),
    ("^DJI",   "Dow Jones Industrial"),
    ("^IXIC",  "NASDAQ Composite"),
    ("^RUT",   "Russell 2000"),
    ("^VIX",   "CBOE VIX (30d IV)"),
    ("^VIX3M", "CBOE VIX 3-Month"),
    ("^VIX6M", "CBOE VIX 6-Month"),
    ("^VIX1Y", "CBOE VIX 1-Year"),
    ("SPY",    "SPDR S&P 500 ETF"),
    ("QQQ",    "Invesco QQQ (NASDAQ 100)"),
    ("IWM",    "iShares Russell 2000 ETF"),
    ("VGK",    "Vanguard FTSE Europe ETF"),
    ("EEM",    "iShares MSCI Emerging Markets ETF"),
    ("EWJ",    "iShares MSCI Japan ETF"),
    ("EWZ",    "iShares MSCI Brazil ETF"),
    ("GLD",    "SPDR Gold Shares ETF"),
    ("SLV",    "iShares Silver Trust ETF"),
    ("USO",    "United States Oil Fund ETF"),
    ("TLT",    "iShares 20+ Year Treasury ETF"),
    ("HYG",    "iShares High Yield Corp Bond ETF"),
    ("DX-Y.NYB", "US Dollar Index"),
    ("BTC-USD","Bitcoin USD"),       # crypto crosscheck
    ("ETH-USD","Ethereum USD"),      # crypto crosscheck
]

# ---------------------------------------------------------------------------
# Volatility windows (trading days)
# ---------------------------------------------------------------------------
VOL_WINDOWS = {
    "HV10D":  10,
    "HV21D":  21,
    "HV63D":  63,
    "HV126D": 126,
    "HV252D": 252,
    "HV504D": 504,
}

# ---------------------------------------------------------------------------
# Stablecoin IDs (exclude from drawdown analysis - price is pegged)
# ---------------------------------------------------------------------------
STABLECOINS = {"tether", "usd-coin", "dai", "binance-usd", "frax", "tusd"}

# ---------------------------------------------------------------------------
# Commodity gold/silver above-ground supply constants
# Troy ounces per tonne = 32,150.7
# ---------------------------------------------------------------------------
TROY_OZ_PER_TONNE = 32_150.7

# ---------------------------------------------------------------------------
# CoinGecko API base URL (free tier, no key required for basic endpoints)
# ---------------------------------------------------------------------------
COINGECKO_BASE = "https://api.coingecko.com/api/v3"
COINGECKO_TIMEOUT = 30  # seconds

# ---------------------------------------------------------------------------
# Data staleness threshold (hours)
# ---------------------------------------------------------------------------
MAX_DATA_AGE_HOURS = 26  # flag as stale if older than this

# ---------------------------------------------------------------------------
# Output path
# ---------------------------------------------------------------------------
OUTPUT_PATH = "data/asset_tracker.xlsx"
CACHE_PATH  = "data/cache"

# ---------------------------------------------------------------------------
# Portfolio module (holdings, risk, optimization, stress testing)
# ---------------------------------------------------------------------------
HOLDINGS_PATH = "holdings.csv"

# Annualized risk-free rate assumption for Sharpe ratio / optimization
RISK_FREE_RATE = 0.045

# Confidence levels for Value-at-Risk / CVaR reporting
VAR_CONFIDENCE_LEVELS = (0.95, 0.99)

# Minimum weight drift (percentage points) before a rebalance trade is suggested
REBALANCE_BAND_PCT = 2.0

# Long-only optimization: max weight allowed in any single holding
MAX_SINGLE_WEIGHT = 0.40
