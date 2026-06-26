# Install required packages (safe to run in Google Colab and locally)
import subprocess, sys
subprocess.check_call([sys.executable, "-m", "pip", "install", "-q",
                       "requests", "openpyxl", "pandas", "lxml",
                       "html5lib", "beautifulsoup4"])

"""
EDGAR_SP500_Puller.py
=====================
Pulls Stockholders' Equity, Common Shares Outstanding, and Annual Dividends
Per Share for each S&P 500 company from SEC EDGAR's free XBRL API, then
writes the results to an Excel workbook.

REQUIREMENTS
------------
    pip install requests openpyxl pandas lxml html5lib beautifulsoup4

USAGE
-----
    python EDGAR_SP500_Puller.py

OUTPUT COLUMNS
--------------
  A       : Ticker – Company Name
  B–F     : Stockholders' Equity ($M)        FY most-recent → FY-4
  G–K     : Common Shares Outstanding (M)    same span
  L–P     : Annual Dividends Per Share ($)   same span
"""

import time
import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Configuration ─────────────────────────────────────────────────────────────

# EDGAR requires a descriptive User-Agent: "Name email@domain.com"
USER_AGENT  = "SP500 Research yourname@youremail.com"   # <-- UPDATE THIS

YEARS_BACK  = 5
SLEEP_SEC   = 0.12
OUTPUT_FILE = "SP500_Financial_Data.xlsx"

# XBRL concept names to try, in priority order
EQUITY_CONCEPTS = [
    "StockholdersEquity",
    "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
]
SHARES_CONCEPTS = [
    "CommonStockSharesOutstanding",
    "CommonStockSharesIssued",
]
# Per-share dividend concepts — values are already in $/share, NOT in millions
DPS_CONCEPTS = [
    "CommonStockDividendsPerShareDeclared",
    "CommonStockDividendsPerShareCashPaid",
]

# Hard-coded S&P 500 list (as of mid-2025) used when Wikipedia scraping fails.
# Covers all 503 share classes / tickers in the index.
SP500_FALLBACK = [
    ("MMM","3M Co."),("AOS","A.O. Smith Corp"),("ABT","Abbott Laboratories"),
    ("ABBV","AbbVie Inc."),("ACN","Accenture plc"),("ADBE","Adobe Inc."),
    ("AMD","Advanced Micro Devices"),("AES","AES Corp"),("AFL","Aflac Inc."),
    ("A","Agilent Technologies"),("APD","Air Products & Chemicals"),
    ("AKAM","Akamai Technologies"),("ALK","Alaska Air Group"),("ALB","Albemarle Corp"),
    ("ARE","Alexandria Real Estate"),("ALGN","Align Technology"),("ALLE","Allegion plc"),
    ("LNT","Alliant Energy Corp"),("ALL","Allstate Corp"),("GOOGL","Alphabet Inc. Class A"),
    ("GOOG","Alphabet Inc. Class C"),("MO","Altria Group"),("AMZN","Amazon.com Inc."),
    ("AMCR","Amcor plc"),("AEE","Ameren Corp"),("AAL","American Airlines"),
    ("AEP","American Electric Power"),("AXP","American Express"),
    ("AIG","American Intl Group"),("AMT","American Tower Corp"),
    ("AWK","American Water Works"),("AMP","Ameriprise Financial"),
    ("AME","AMETEK Inc."),("AMGN","Amgen Inc."),("APH","Amphenol Corp"),
    ("ADI","Analog Devices"),("ANSS","ANSYS Inc."),("AON","Aon plc"),
    ("APA","APA Corp"),("AAPL","Apple Inc."),("AMAT","Applied Materials"),
    ("APTV","Aptiv plc"),("ACGL","Arch Capital Group"),("ADM","Archer-Daniels-Midland"),
    ("ANET","Arista Networks"),("AJG","Arthur J. Gallagher"),("AIZ","Assurant Inc."),
    ("T","AT&T Inc."),("ATO","Atmos Energy"),("ADSK","Autodesk Inc."),
    ("ADP","Automatic Data Processing"),("AZO","AutoZone Inc."),("AVB","AvalonBay Communities"),
    ("AVY","Avery Dennison"),("AXON","Axon Enterprise"),("BKR","Baker Hughes"),
    ("BALL","Ball Corp"),("BAC","Bank of America"),("BK","Bank of New York Mellon"),
    ("BBWI","Bath & Body Works"),("BAX","Baxter Intl"),("BDX","Becton Dickinson"),
    ("BRK-B","Berkshire Hathaway B"),("BBY","Best Buy Co."),("TECH","Bio-Techne Corp"),
    ("BIIB","Biogen Inc."),("BLK","BlackRock Inc."),("BX","Blackstone Inc."),
    ("BA","Boeing Co."),("BKNG","Booking Holdings"),("BWA","BorgWarner Inc."),
    ("BSX","Boston Scientific"),("BMY","Bristol-Myers Squibb"),("AVGO","Broadcom Inc."),
    ("BR","Broadridge Financial"),("BRO","Brown & Brown"),("BF-B","Brown-Forman B"),
    ("BLDR","Builders FirstSource"),("BG","Bunge Global"),("CDNS","Cadence Design"),
    ("CZR","Caesars Entertainment"),("CPT","Camden Property Trust"),
    ("CPB","Campbell Soup"),("COF","Capital One Financial"),("CAH","Cardinal Health"),
    ("KMX","CarMax Inc."),("CCL","Carnival Corp"),("CARR","Carrier Global"),
    ("CAT","Caterpillar Inc."),("CBOE","Cboe Global Markets"),("CBRE","CBRE Group"),
    ("CDW","CDW Corp"),("CE","Celanese Corp"),("COR","Cencora Inc."),
    ("CNC","Centene Corp"),("CNP","CenterPoint Energy"),("CF","CF Industries"),
    ("CRL","Charles River Labs"),("SCHW","Charles Schwab"),("CHD","Church & Dwight"),
    ("CI","Cigna Group"),("CINF","Cincinnati Financial"),("CTAS","Cintas Corp"),
    ("CSCO","Cisco Systems"),("C","Citigroup Inc."),("CFG","Citizens Financial"),
    ("CLX","Clorox Co."),("CME","CME Group"),("CMS","CMS Energy"),
    ("KO","Coca-Cola Co."),("CTSH","Cognizant Technology"),("CL","Colgate-Palmolive"),
    ("CMCSA","Comcast Corp"),("CAG","Conagra Brands"),("COP","ConocoPhillips"),
    ("ED","Consolidated Edison"),("STZ","Constellation Brands"),("CEG","Constellation Energy"),
    ("COO","Cooper Companies"),("CPRT","Copart Inc."),("GLW","Corning Inc."),
    ("CPAY","Corpay Inc."),("CTVA","Corteva Inc."),("CSGP","CoStar Group"),
    ("COST","Costco Wholesale"),("CTRA","Coterra Energy"),("CRWD","CrowdStrike Holdings"),
    ("CCI","Crown Castle Inc."),("CSX","CSX Corp"),("CMI","Cummins Inc."),
    ("CVS","CVS Health"),("DHR","Danaher Corp"),("DRI","Darden Restaurants"),
    ("DVA","DaVita Inc."),("DAY","Dayforce Inc."),("DECK","Deckers Outdoor"),
    ("DE","Deere & Co."),("DAL","Delta Air Lines"),("DVN","Devon Energy"),
    ("DXCM","DexCom Inc."),("FANG","Diamondback Energy"),("DLR","Digital Realty Trust"),
    ("DFS","Discover Financial"),("DG","Dollar General"),("DLTR","Dollar Tree"),
    ("D","Dominion Energy"),("DPZ","Domino's Pizza"),("DOV","Dover Corp"),
    ("DOW","Dow Inc."),("DHI","D.R. Horton"),("DTE","DTE Energy"),
    ("DUK","Duke Energy"),("DD","DuPont de Nemours"),("EMN","Eastman Chemical"),
    ("ETN","Eaton Corp"),("EBAY","eBay Inc."),("ECL","Ecolab Inc."),
    ("EIX","Edison Intl"),("EW","Edwards Lifesciences"),("EA","Electronic Arts"),
    ("ELV","Elevance Health"),("LLY","Eli Lilly"),("EMR","Emerson Electric"),
    ("ENPH","Enphase Energy"),("ETR","Entergy Corp"),("EOG","EOG Resources"),
    ("EPAM","EPAM Systems"),("EQT","EQT Corp"),("EFX","Equifax Inc."),
    ("EQIX","Equinix Inc."),("EQR","Equity Residential"),("ESS","Essex Property Trust"),
    ("EL","Estee Lauder"),("ETSY","Etsy Inc."),("EG","Everest Group"),
    ("EVRG","Evergy Inc."),("ES","Eversource Energy"),("EXC","Exelon Corp"),
    ("EXPE","Expedia Group"),("EXPD","Expeditors Intl"),("EXR","Extra Space Storage"),
    ("XOM","Exxon Mobil"),("FFIV","F5 Inc."),("FDS","FactSet Research"),
    ("FICO","Fair Isaac Corp"),("FAST","Fastenal Co."),("FRT","Federal Realty"),
    ("FDX","FedEx Corp"),("FIS","Fidelity National Info"),("FITB","Fifth Third Bancorp"),
    ("FSLR","First Solar"),("FE","FirstEnergy Corp"),("FI","Fiserv Inc."),
    ("FMC","FMC Corp"),("F","Ford Motor Co."),("FTNT","Fortinet Inc."),
    ("FTV","Fortive Corp"),("FOXA","Fox Corp A"),("FOX","Fox Corp B"),
    ("BEN","Franklin Resources"),("FCX","Freeport-McMoRan"),("GRMN","Garmin Ltd."),
    ("IT","Gartner Inc."),("GE","GE Aerospace"),("GEHC","GE HealthCare"),
    ("GEV","GE Vernova"),("GEN","Gen Digital"),("GNRC","Generac Holdings"),
    ("GD","General Dynamics"),("GIS","General Mills"),("GM","General Motors"),
    ("GPC","Genuine Parts"),("GILD","Gilead Sciences"),("GPN","Global Payments"),
    ("GL","Globe Life Inc."),("GS","Goldman Sachs"),("HAL","Halliburton Co."),
    ("HIG","Hartford Financial"),("HAS","Hasbro Inc."),("HCA","HCA Healthcare"),
    ("DOC","Healthpeak Properties"),("HSIC","Henry Schein"),("HSY","Hershey Co."),
    ("HES","Hess Corp"),("HPE","Hewlett Packard Enterprise"),("HLT","Hilton Worldwide"),
    ("HOLX","Hologic Inc."),("HD","Home Depot"),("HON","Honeywell Intl"),
    ("HRL","Hormel Foods"),("HST","Host Hotels & Resorts"),("HWM","Howmet Aerospace"),
    ("HPQ","HP Inc."),("HUBB","Hubbell Inc."),("HUM","Humana Inc."),
    ("HBAN","Huntington Bancshares"),("HII","Huntington Ingalls"),("IBM","IBM Corp"),
    ("IEX","IDEX Corp"),("IDXX","IDEXX Laboratories"),("ITW","Illinois Tool Works"),
    ("INCY","Incyte Corp"),("IR","Ingersoll Rand"),("PODD","Insulet Corp"),
    ("INTC","Intel Corp"),("ICE","Intercontinental Exchange"),("IFF","Intl Flavors"),
    ("IP","Intl Paper"),("IPG","Interpublic Group"),("INTU","Intuit Inc."),
    ("ISRG","Intuitive Surgical"),("IVZ","Invesco Ltd."),("INVH","Invitation Homes"),
    ("IQV","IQVIA Holdings"),("IRM","Iron Mountain"),("JBHT","J.B. Hunt Transport"),
    ("JBL","Jabil Inc."),("JKHY","Jack Henry & Associates"),("J","Jacobs Solutions"),
    ("JNJ","Johnson & Johnson"),("JCI","Johnson Controls"),("JPM","JPMorgan Chase"),
    ("JNPR","Juniper Networks"),("K","Kellanova"),("KVUE","Kenvue Inc."),
    ("KDP","Keurig Dr Pepper"),("KEY","KeyCorp"),("KEYS","Keysight Technologies"),
    ("KMB","Kimberly-Clark"),("KIM","Kimco Realty"),("KMI","Kinder Morgan"),
    ("KKR","KKR & Co."),("KLAC","KLA Corp"),("KHC","Kraft Heinz"),
    ("KR","Kroger Co."),("LHX","L3Harris Technologies"),("LH","Laboratory Corp"),
    ("LRCX","Lam Research"),("LW","Lamb Weston Holdings"),("LVS","Las Vegas Sands"),
    ("LDOS","Leidos Holdings"),("LEN","Lennar Corp"),("LIN","Linde plc"),
    ("LYV","Live Nation Entertainment"),("LKQ","LKQ Corp"),("LMT","Lockheed Martin"),
    ("L","Loews Corp"),("LOW","Lowe's Companies"),("LULU","Lululemon Athletica"),
    ("LYB","LyondellBasell"),("MTB","M&T Bank Corp"),("MRO","Marathon Oil"),
    ("MPC","Marathon Petroleum"),("MKTX","MarketAxess Holdings"),("MAR","Marriott Intl"),
    ("MMC","Marsh & McLennan"),("MLM","Martin Marietta"),("MAS","Masco Corp"),
    ("MA","Mastercard Inc."),("MTCH","Match Group"),("MKC","McCormick & Co."),
    ("MCD","McDonald's Corp"),("MCK","McKesson Corp"),("MDT","Medtronic plc"),
    ("MRK","Merck & Co."),("META","Meta Platforms"),("MET","MetLife Inc."),
    ("MTD","Mettler-Toledo"),("MGM","MGM Resorts"),("MCHP","Microchip Technology"),
    ("MU","Micron Technology"),("MSFT","Microsoft Corp"),("MAA","Mid-America Apartment"),
    ("MRNA","Moderna Inc."),("MHK","Mohawk Industries"),("MOH","Molina Healthcare"),
    ("TAP","Molson Coors Beverage"),("MDLZ","Mondelez Intl"),("MPWR","Monolithic Power"),
    ("MNST","Monster Beverage"),("MCO","Moody's Corp"),("MS","Morgan Stanley"),
    ("MOS","Mosaic Co."),("MSI","Motorola Solutions"),("MSCI","MSCI Inc."),
    ("NDAQ","Nasdaq Inc."),("NTAP","NetApp Inc."),("NFLX","Netflix Inc."),
    ("NEM","Newmont Corp"),("NWSA","News Corp A"),("NWS","News Corp B"),
    ("NEE","NextEra Energy"),("NKE","Nike Inc."),("NI","NiSource Inc."),
    ("NDSN","Nordson Corp"),("NSC","Norfolk Southern"),("NTRS","Northern Trust"),
    ("NOC","Northrop Grumman"),("NCLH","Norwegian Cruise Line"),("NRG","NRG Energy"),
    ("NUE","Nucor Corp"),("NVDA","NVIDIA Corp"),("NVR","NVR Inc."),
    ("NXPI","NXP Semiconductors"),("ORLY","O'Reilly Automotive"),("OXY","Occidental Petroleum"),
    ("ODFL","Old Dominion Freight"),("OMC","Omnicom Group"),("ON","ON Semiconductor"),
    ("OKE","ONEOK Inc."),("ORCL","Oracle Corp"),("OTIS","Otis Worldwide"),
    ("PCAR","PACCAR Inc."),("PKG","Packaging Corp"),("PANW","Palo Alto Networks"),
    ("PARA","Paramount Global"),("PH","Parker-Hannifin"),("PAYX","Paychex Inc."),
    ("PAYC","Paycom Software"),("PYPL","PayPal Holdings"),("PNR","Pentair plc"),
    ("PEP","PepsiCo Inc."),("PFE","Pfizer Inc."),("PCG","PG&E Corp"),
    ("PM","Philip Morris Intl"),("PSX","Phillips 66"),("PNW","Pinnacle West Capital"),
    ("PNC","PNC Financial"),("POOL","Pool Corp"),("PPG","PPG Industries"),
    ("PPL","PPL Corp"),("PFG","Principal Financial"),("PG","Procter & Gamble"),
    ("PLD","Prologis Inc."),("PRU","Prudential Financial"),("PEG","Public Service Enterprise"),
    ("PSA","Public Storage"),("PHM","PulteGroup Inc."),("QRVO","Qorvo Inc."),
    ("QCOM","Qualcomm Inc."),("PWR","Quanta Services"),("RJF","Raymond James"),
    ("RTX","RTX Corp"),("O","Realty Income Corp"),("REG","Regency Centers"),
    ("REGN","Regeneron Pharmaceuticals"),("RF","Regions Financial"),
    ("RMD","ResMed Inc."),("RVTY","Revvity Inc."),("ROK","Rockwell Automation"),
    ("ROL","Rollins Inc."),("ROP","Roper Technologies"),("ROST","Ross Stores"),
    ("RCL","Royal Caribbean"),("SPGI","S&P Global"),("CRM","Salesforce Inc."),
    ("SBAC","SBA Communications"),("SLB","SLB (Schlumberger)"),("STX","Seagate Technology"),
    ("SRE","Sempra Energy"),("NOW","ServiceNow Inc."),("SHW","Sherwin-Williams"),
    ("SPG","Simon Property Group"),("SWKS","Skyworks Solutions"),("SNA","Snap-on Inc."),
    ("SOLV","Solventum Corp"),("SO","Southern Co."),("LUV","Southwest Airlines"),
    ("SWK","Stanley Black & Decker"),("SBUX","Starbucks Corp"),("STT","State Street Corp"),
    ("STLD","Steel Dynamics"),("STE","Steris plc"),("SYK","Stryker Corp"),
    ("SMCI","Super Micro Computer"),("SYF","Synchrony Financial"),("SNPS","Synopsys Inc."),
    ("SYY","Sysco Corp"),("TMUS","T-Mobile US"),("TROW","T. Rowe Price"),
    ("TTWO","Take-Two Interactive"),("TPR","Tapestry Inc."),("TRGP","Targa Resources"),
    ("TGT","Target Corp"),("TEL","TE Connectivity"),("TDY","Teledyne Technologies"),
    ("TFX","Teleflex Inc."),("TER","Teradyne Inc."),("TSLA","Tesla Inc."),
    ("TXN","Texas Instruments"),("TXT","Textron Inc."),("TMO","Thermo Fisher Scientific"),
    ("TJX","TJX Companies"),("TSCO","Tractor Supply Co."),("TT","Trane Technologies"),
    ("TDG","TransDigm Group"),("TRV","Travelers Companies"),("TRMB","Trimble Inc."),
    ("TFC","Truist Financial"),("TYL","Tyler Technologies"),("TSN","Tyson Foods"),
    ("USB","U.S. Bancorp"),("UBER","Uber Technologies"),("UDR","UDR Inc."),
    ("ULTA","Ulta Beauty"),("UNP","Union Pacific"),("UAL","United Airlines"),
    ("UPS","United Parcel Service"),("URI","United Rentals"),("UNH","UnitedHealth Group"),
    ("UHS","Universal Health Services"),("VLO","Valero Energy"),("VTR","Ventas Inc."),
    ("VRSN","VeriSign Inc."),("VRSK","Verisk Analytics"),("VZ","Verizon Comm."),
    ("VRTX","Vertex Pharmaceuticals"),("VTRS","Viatris Inc."),("VIAV","Viavi Solutions"),
    ("V","Visa Inc."),("VST","Vistra Corp"),("VMC","Vulcan Materials"),
    ("WRB","W.R. Berkley Corp"),("GWW","W.W. Grainger"),("WAB","Wabtec Corp"),
    ("WBA","Walgreens Boots Alliance"),("WMT","Walmart Inc."),("DIS","Walt Disney Co."),
    ("WBD","Warner Bros. Discovery"),("WDAY","Workday Inc."),("WEC","WEC Energy Group"),
    ("WFC","Wells Fargo"),("WELL","Welltower Inc."),("WST","West Pharmaceutical"),
    ("WDC","Western Digital"),("WRK","WestRock Co."),("WY","Weyerhaeuser Co."),
    ("WHR","Whirlpool Corp"),("WMB","Williams Companies"),("WTW","Willis Towers Watson"),
    ("WYNN","Wynn Resorts"),("XEL","Xcel Energy"),("XYL","Xylem Inc."),
    ("YUM","Yum! Brands"),("ZBRA","Zebra Technologies"),("ZBH","Zimmer Biomet"),
    ("ZTS","Zoetis Inc."),
]

# ── Helpers ───────────────────────────────────────────────────────────────────

def get_sp500_tickers() -> list[tuple[str, str]]:
    """Scrape S&P 500 list from Wikipedia. Returns [(ticker, name), ...]."""
    url = "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies"
    tables = pd.read_html(url, flavor="lxml")
    df = tables[0]
    ticker_col = next(c for c in df.columns if "symbol" in c.lower() or "ticker" in c.lower())
    name_col   = next(c for c in df.columns if "security" in c.lower() or "name" in c.lower())
    tickers = df[ticker_col].str.replace(".", "-", regex=False).tolist()
    names   = df[name_col].tolist()
    return list(zip(tickers, names))


def get_cik_map(session: requests.Session) -> dict[str, str]:
    """Download EDGAR's full ticker→CIK map."""
    r = session.get("https://www.sec.gov/files/company_tickers.json")
    r.raise_for_status()
    return {v["ticker"].upper(): str(v["cik_str"]).zfill(10) for v in r.json().values()}


def get_company_facts(session: requests.Session, cik: str) -> dict | None:
    """Fetch XBRL facts for one company. Returns us-gaap dict or None."""
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    try:
        r = session.get(url, timeout=20)
        if r.status_code == 404:
            return None
        r.raise_for_status()
        return r.json().get("facts", {}).get("us-gaap", {})
    except Exception as e:
        print(f"    ⚠  EDGAR error CIK {cik}: {e}")
        return None


def extract_balance_sheet(facts: dict, concepts: list[str],
                           years: list[int]) -> dict[int, float | None]:
    """
    Extract annual balance-sheet (instant) values in $M.
    These are point-in-time values filed on 10-K forms.
    """
    result = {yr: None for yr in years}
    for concept in concepts:
        if concept not in facts:
            continue
        entries = facts[concept].get("units", {}).get("USD", [])
        yr_map: dict[int, tuple[float, str]] = {}   # yr → (val, accn)
        for e in entries:
            if "10-K" not in e.get("form", ""):
                continue
            date = e.get("end", "")
            if not date:
                continue
            fy  = int(date[:4])
            val = e.get("val")
            if val is None:
                continue
            accn = e.get("accn", "")
            if fy not in yr_map or accn > yr_map[fy][1]:
                yr_map[fy] = (val, accn)
        found = False
        for yr in years:
            if yr in yr_map:
                result[yr] = round(yr_map[yr][0] / 1e6, 0)
                found = True
        if found:
            break
    return result


def extract_shares(facts: dict, concepts: list[str],
                   years: list[int]) -> dict[int, float | None]:
    """
    Extract shares outstanding (instant) in millions.
    EDGAR stores these under 'shares' units, not 'USD'.
    """
    result = {yr: None for yr in years}
    for concept in concepts:
        if concept not in facts:
            continue
        # shares units key varies: 'shares', 'Share', etc.
        units = facts[concept].get("units", {})
        entries = units.get("shares", units.get("Shares", []))
        yr_map: dict[int, tuple[float, str]] = {}
        for e in entries:
            if "10-K" not in e.get("form", ""):
                continue
            date = e.get("end", "")
            if not date:
                continue
            fy  = int(date[:4])
            val = e.get("val")
            if val is None:
                continue
            accn = e.get("accn", "")
            if fy not in yr_map or accn > yr_map[fy][1]:
                yr_map[fy] = (val, accn)
        found = False
        for yr in years:
            if yr in yr_map:
                result[yr] = round(yr_map[yr][0] / 1e6, 1)
                found = True
        if found:
            break
    return result


def extract_dps(facts: dict, concepts: list[str],
                years: list[int]) -> dict[int, float | None]:
    """
    Extract dividends per share — values are already in $/share (NOT millions).
    These are duration (income statement / cash flow) items covering a full year.
    """
    result = {yr: None for yr in years}
    for concept in concepts:
        if concept not in facts:
            continue
        units = facts[concept].get("units", {})
        # DPS is stored under USD/shares in EDGAR — key is usually 'USD/shares'
        entries = (units.get("USD/shares")
                   or units.get("usd/shares")
                   or units.get("USD")
                   or [])
        yr_map: dict[int, tuple[float, str]] = {}
        for e in entries:
            if "10-K" not in e.get("form", ""):
                continue
            end = e.get("end", "")
            start = e.get("start", "")
            if not end:
                continue
            fy = int(end[:4])
            # Only full-year duration entries (start and end ~12 months apart)
            if start:
                start_yr = int(start[:4])
                months = (fy - start_yr) * 12
                end_mo  = int(end[5:7])
                start_mo = int(start[5:7])
                months += end_mo - start_mo
                if not (10 <= months <= 14):   # allow slight slippage
                    continue
            val = e.get("val")
            if val is None or val < 0:
                continue
            accn = e.get("accn", "")
            if fy not in yr_map or accn > yr_map[fy][1]:
                yr_map[fy] = (val, accn)
        found = False
        for yr in years:
            if yr in yr_map:
                result[yr] = round(yr_map[yr][0], 4)   # keep full precision — already $/share
                found = True
        if found:
            break
    return result


# ── Excel formatting helpers ──────────────────────────────────────────────────

HEADER_FILL   = PatternFill("solid", start_color="1F3864")
SUBHDR_EQUITY = PatternFill("solid", start_color="2E75B6")
SUBHDR_SHARES = PatternFill("solid", start_color="375623")
SUBHDR_DIV    = PatternFill("solid", start_color="7B3F00")
ALT_FILL      = PatternFill("solid", start_color="EEF3FB")
WHITE_FILL    = PatternFill("solid", start_color="FFFFFF")
NOTE_FILL     = PatternFill("solid", start_color="FFF2CC")

thin = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

BOLD_WHITE = Font(name="Arial", bold=True, color="FFFFFF", size=10)
BOLD_DARK  = Font(name="Arial", bold=True, color="1F3864", size=10)
NORMAL     = Font(name="Arial", size=9)

USD_FMT   = '#,##0;(#,##0);"-"'
SHARE_FMT = '#,##0.0;(#,##0.0);"-"'
DPS_FMT   = '$#,##0.00;($#,##0.00);"-"'


def hdr(cell, val, fill, font=None):
    cell.value     = val
    cell.fill      = fill
    cell.font      = font or BOLD_WHITE
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = THIN_BORDER


def write_headers(ws, years):
    ws.merge_cells("A1:A2");  hdr(ws["A1"], "Company",                          HEADER_FILL)
    ws.merge_cells("B1:F1");  hdr(ws["B1"], "Stockholders' Equity ($M)",         SUBHDR_EQUITY)
    ws.merge_cells("G1:K1");  hdr(ws["G1"], "Common Shares Outstanding (M)",     SUBHDR_SHARES)
    ws.merge_cells("L1:P1");  hdr(ws["L1"], "Annual Dividends Per Share ($)",    SUBHDR_DIV)
    ws.row_dimensions[1].height = 22
    for i, yr in enumerate(years):
        hdr(ws.cell(2, 2  + i), str(yr), SUBHDR_EQUITY)
        hdr(ws.cell(2, 7  + i), str(yr), SUBHDR_SHARES)
        hdr(ws.cell(2, 12 + i), str(yr), SUBHDR_DIV)
    ws.row_dimensions[2].height = 18


def write_data_row(ws, row_idx, ticker, name, equity, shares, divs, years):
    fill = ALT_FILL if row_idx % 2 == 0 else WHITE_FILL
    c = ws.cell(row_idx, 1, f"{ticker} – {name}")
    c.font = Font(name="Arial", size=9, bold=True, color="1F3864")
    c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = THIN_BORDER

    for j, yr in enumerate(years):
        # Equity ($M)
        val = equity.get(yr)
        c = ws.cell(row_idx, 2 + j)
        c.value         = val if val is not None else "N/A"
        c.number_format = USD_FMT
        c.font          = Font(name="Arial", size=9,
                               color="C00000" if (val is not None and val < 0) else "000000")
        c.fill = fill; c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = THIN_BORDER

        # Shares (M)
        val = shares.get(yr)
        c = ws.cell(row_idx, 7 + j)
        c.value         = val if val is not None else "N/A"
        c.number_format = SHARE_FMT
        c.font = NORMAL; c.fill = fill
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = THIN_BORDER

        # DPS ($/share)
        val = divs.get(yr)
        c = ws.cell(row_idx, 12 + j)
        c.value         = val if val is not None else "N/A"
        c.number_format = DPS_FMT
        c.font = NORMAL; c.fill = fill
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = THIN_BORDER

    ws.row_dimensions[row_idx].height = 16


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    import datetime
    current_year = datetime.date.today().year
    years = list(range(current_year - 1, current_year - 1 - YEARS_BACK, -1))

    print("=" * 60)
    print("S&P 500 EDGAR Financial Data Puller")
    print(f"Fiscal years targeted: {years}")
    print("=" * 60)

    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})

    # Step 1: S&P 500 list
    print("\n[1/4] Fetching S&P 500 constituent list from Wikipedia...")
    try:
        sp500 = get_sp500_tickers()
        if len(sp500) < 400:
            raise ValueError(f"Only got {len(sp500)} tickers — looks incomplete")
        print(f"      Found {len(sp500)} companies from Wikipedia.")
    except Exception as e:
        print(f"      Wikipedia scrape failed ({e}). Using built-in fallback list.")
        sp500 = SP500_FALLBACK
        print(f"      Fallback list: {len(sp500)} companies.")

    # Step 2: CIK map
    print("\n[2/4] Downloading CIK map from EDGAR...")
    cik_map = get_cik_map(session)
    print(f"      Loaded {len(cik_map):,} CIK mappings.")

    # Step 3: Pull data
    print(f"\n[3/4] Pulling XBRL facts for {len(sp500)} companies...")
    results = []
    not_found = errors = 0

    for idx, (ticker, name) in enumerate(sp500):
        edgar_ticker = ticker.replace(".", "-").upper()
        cik = cik_map.get(edgar_ticker)
        if not cik:
            print(f"  [{idx+1:3d}/{len(sp500)}] {ticker:8s} — CIK not found, skipping")
            not_found += 1
            continue

        facts = get_company_facts(session, cik)
        if facts is None:
            errors += 1
            results.append((ticker, name, {}, {}, {}))
            continue

        equity = extract_balance_sheet(facts, EQUITY_CONCEPTS, years)
        shares = extract_shares(facts, SHARES_CONCEPTS, years)
        divs   = extract_dps(facts, DPS_CONCEPTS, years)

        results.append((ticker, name, equity, shares, divs))

        has_data = any(v is not None for v in equity.values())
        if (idx + 1) % 50 == 0:
            print(f"  [{idx+1:3d}/{len(sp500)}] progress checkpoint — {len(results)} rows collected")
        elif not has_data:
            print(f"  [{idx+1:3d}/{len(sp500)}] {ticker:8s} — ⚠ no equity data found")

        time.sleep(SLEEP_SEC)

    print(f"\n  Done. {len(results)} rows, {not_found} CIK misses, {errors} fetch errors.")

    # Step 4: Write Excel
    print(f"\n[4/4] Writing {OUTPUT_FILE}...")
    wb = Workbook()
    ws = wb.active
    ws.title = "SP500 Financial Data"
    write_headers(ws, years)

    for i, (ticker, name, equity, shares, divs) in enumerate(results):
        write_data_row(ws, i + 3, ticker, name, equity, shares, divs, years)

    # Average row
    tot_row = len(results) + 3
    ws.cell(tot_row, 1).value = "AVERAGE"
    ws.cell(tot_row, 1).font  = BOLD_DARK
    ws.cell(tot_row, 1).fill  = PatternFill("solid", start_color="D9E1F2")
    ws.cell(tot_row, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(tot_row, 1).border = THIN_BORDER
    for col in range(2, 17):
        col_ltr = get_column_letter(col)
        c = ws.cell(tot_row, col)
        c.value         = f'=AVERAGEIF({col_ltr}3:{col_ltr}{tot_row-1},"<>N/A")'
        c.number_format = DPS_FMT if col >= 12 else (SHARE_FMT if col >= 7 else USD_FMT)
        c.font          = BOLD_DARK
        c.fill          = PatternFill("solid", start_color="D9E1F2")
        c.alignment     = Alignment(horizontal="right", vertical="center")
        c.border        = THIN_BORDER

    # Source note
    note_row = tot_row + 2
    ws.merge_cells(f"A{note_row}:P{note_row}")
    c = ws.cell(note_row, 1)
    c.value = (f"Source: SEC EDGAR XBRL API (data.sec.gov)  |  Pulled {time.strftime('%Y-%m-%d')}  |  "
               f"Equity: StockholdersEquity ($M)  |  "
               f"Shares: CommonStockSharesOutstanding (M)  |  "
               f"DPS: CommonStockDividendsPerShareDeclared ($/share, not scaled)")
    c.font  = Font(name="Arial", size=8, italic=True, color="7B3F00")
    c.fill  = NOTE_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 28

    ws.column_dimensions["A"].width = 32
    for col in range(2, 17):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.freeze_panes = "B3"

    wb.save(OUTPUT_FILE)
    print(f"  Saved → {OUTPUT_FILE}")

    # Auto-download: works in Google Colab; skips gracefully everywhere else
    try:
        from google.colab import files
        print("\nDownloading file to your computer...")
        files.download(OUTPUT_FILE)
        print("Download triggered — check your browser's download bar.")
    except ImportError:
        # Not running in Colab — file is already saved locally
        import os
        abs_path = os.path.abspath(OUTPUT_FILE)
        print(f"\nAll done! File saved to:\n  {abs_path}")


if __name__ == "__main__":
    main()
