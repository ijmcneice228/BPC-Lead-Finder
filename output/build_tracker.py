# -*- coding: utf-8 -*-
"""Bridgepoint Consulting - NetSuite Prospecting Tracker builder."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------- palette ----------
NAVY = "1E2D40"; MIDBLUE = "2E4D7B"; TEAL = "1F7A8C"; AMBER = "F5A623"; BROWN = "6B4E2E"
GREEN = "2E7D32"; LINKEDIN = "0077B5"; WHITE = "FFFFFF"
ROW_A = "F5F5F5"; ROW_B = "FFFFFF"
PAIN_COLORS = {
    "Seq1": "FCE4C6",  # project/wip - light amber
    "Seq2": "E7D9F2",  # m&a - light purple
    "Seq3": "D6E9EC",  # consolidation - light teal
    "Seq4": "DCEDD3",  # nonprofit - light green
}
SEQ_ACCENT = {"Seq1": AMBER, "Seq2": "7A4FA3", "Seq3": TEAL, "Seq4": GREEN}
thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
ARIAL = "Arial"

def style_header_banner(ws, ncols, title, subtitle_row_vals):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name=ARIAL, size=14, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[1].height = 26
    for j, h in enumerate(subtitle_row_vals, start=1):
        cell = ws.cell(row=2, column=j, value=h)
        cell.font = Font(name=ARIAL, size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=MIDBLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = "A3"

def zebra(ws, r, ncols):
    fill = ROW_A if r % 2 == 0 else ROW_B
    for j in range(1, ncols + 1):
        cell = ws.cell(row=r, column=j)
        cell.border = BORDER
        if cell.fill.fgColor.rgb in (None, "00000000"):
            cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name=ARIAL, size=9)
        cell.alignment = Alignment(vertical="center", wrap_text=True)

# =====================================================================
# ACCOUNTS
# fields: coid,name,web,state,rev,emp,ind,sub,own,loc,pain,score,seq,aud,tier,signals
# =====================================================================
A = [
 ("9734424","Bowman Consulting Group","www.bowman.com","VA","$500M - $1B",2500,"Construction","Architecture, Engineering & Design","Public",35,"Acquisition integration and WIP at scale",5,"Seq2","A","A","Definitive agreement to be acquired by Bernhard Capital Partners for $1B (Aug 11 2026); acquisition led growth with serial survey firm buys; CLO succession Apr 2026; live ERP intent"),
 ("17858578","HKS","www.hksinc.com","TX","$250M - $500M",1919,"Construction","Architecture, Engineering & Design","Private",22,"Project accounting and WIP across studios",5,"Seq1","A","B","CEO Dan Noble divesting stake, leadership transition; global office expansion (Riyadh, Seattle); major NFL stadium project wins; live ERP intent"),
 ("44387200","Fischer Homes","www.fischerhomes.com","IN","$250M - $500M",450,"Construction","Commercial & Residential Construction","Private",33,"Job costing across expanding divisions",4,"Seq1","A","A","New CFO Chris Murphy; aggressive multi market expansion (Raleigh/Triangle 1200+ homesites); 10th largest private homebuilder; live ERP intent"),
 ("345537204","UniTek Global Services","www.unitekglobalservices.com","MS","$500M - $1B",750,"Construction","Civil Engineering Construction","Private",53,"Multi entity field services accounting",5,"Seq1","A","A","PE backed (New Mountain, BTG Pactual); acquired Concurrent Utility Services Jul 2026; serial acquirer; 53 locations; live ERP intent"),
 ("369760018","DeepWell Energy Services","www.dwservices.com","MS","$1B - $5B",1005,"Energy, Utilities & Waste","Oil & Gas Exploration & Services","Private",16,"Field ticketing and job costing across sites",5,"Seq1","A","B","$1.25B energy services operator across 16 locations; asset and field heavy operations; live ERP intent"),
 ("95945673","Prospect Waterproofing","www.pwcompany.com","VA","$25M - $50M",456,"Construction","Commercial & Residential Construction","Private",1,"WIP and job costing for specialty contractor",3,"Seq1","C","C","Specialty subcontractor with project based revenue and WIP exposure; live ERP intent"),
 ("357817775","BLOX","www.bloxbuilt.com","AL","$25M - $50M",600,"Construction","Commercial & Residential Construction","Private",2,"Manufacturing plus project cost integration",4,"Seq1","A","B","$40M Series B (ASH Ventures); largest US modular healthcare builder; leadership transition 2026; live ERP intent"),
 ("1327738226","Axxiom Elevator","www.axxiomelevator.com","FL","$50M - $100M",270,"Manufacturing","Industrial Machinery & Equipment","Private",1,"Acquisition roll up integration and field service",3,"Seq2","C","A","PE backed roll up: acquired Carolina Elevator Jul 2026 plus Ameritex, Quality, Liftech; new CFO Cody McCracken; dedicated M&A integration lead; live ERP intent"),
 ("355256026","MedPro Disposal","www.medprodisposal.com","IL","$25M - $50M",153,"Energy, Utilities & Waste","Waste Treatment, Environmental Services & Recycling","Private",3,"Recurring billing and route level costing",3,"Seq1","A","B","Medical waste services with recurring billing across 3 locations; live ERP intent"),
 ("346347271","loanDepot","www.loandepot.com","CA","$500M - $1B",4700,"Finance","Lending & Brokerage","Public",186,"Consolidation and close across 186 locations",5,"Seq3","C","B","New Chief Strategy Officer over M&A; Miami corporate center expansion; activist investor pressure; public mortgage lender; live ERP intent"),
 ("170934990","Navient Solutions","www.navient.com","VA","$500M - $1B",670,"Finance","Banking","Public",5,"Close automation and consolidated reporting",4,"Seq3","B","B","New CFO Steve Hauber consolidating finance, risk and compliance; new CEO Edward Bramson; Q2 originations up 60%; CFPB settlement; live ERP intent"),
 ("359672025","Benjamin F. Edwards & Co.","www.benjaminfedwards.com","MO","$250M - $500M",716,"Finance","Investment Banking","Private",69,"Multi branch consolidation and close",5,"Seq3","B","C","Wealth manager with 69+ branch offices and active branch expansion; live ERP intent"),
 ("272253174","Thornburg Investment Management","www.thornburg.com","NM","$100M - $250M",260,"Finance","Investment Banking","Private",1,"Fund and management company close",3,"Seq3","C","B","$60B AUM (up from $59B); launched new $1.8B strategy; private credit expansion; live ERP intent"),
 ("221659579","Prime Capital Financial","www.primefinancial.com","KS","$100M - $250M",430,"Finance","Investment Banking","Private",1,"RIA roll up consolidation",3,"Seq2","A","A","Carlyle acquiring minority stake via ~$600M hybrid capital Aug 2026; new President and CIO; first CHRO; acquisitive $30B RIA; live ERP intent"),
 ("33276362","Royal Alliance","www.royalalliance.com","NJ","$250M - $500M",513,"Finance","Investment Banking","Private",145,"Multi entity broker dealer consolidation",5,"Seq3","C","C","Broker dealer with 145 locations, part of Advisor Group/Osaic; live ERP intent"),
 ("24854834","Michigan First Credit Union","www.michiganfirst.com","MI","$25M - $50M",456,"Finance","Banking","Private",10,"Close and reporting across branches",4,"Seq3","C","C","Credit union with 10 branches and an insurance arm; CFO Janet Barden; live ERP intent"),
 ("461005748","Slice","www.startslice.com","NY","$10M - $25M",237,"Software","Financial Software","Private",3,"Scaling finance on a growth fintech",3,"Seq3","A","B","VC backed fintech ($50M Series C, $76M total); high growth payments platform for small business; live ERP intent"),
 ("45498944","SelectQuote","www.selectquote.com","KS","$1B - $5B",4269,"Insurance","Insurance","Public",2,"Close automation and audit readiness",5,"Seq3","C","A","New $415M credit facility Jan 2026; revenue up 12% to $537M; SelectRx growth; DOJ scrutiny raising audit stakes; live ERP intent"),
 ("31310603","ProAssurance","www.proassurance.com","AL","$1B - $5B",972,"Insurance","Insurance","Public",18,"Carve out and post acquisition integration",5,"Seq2","B","A","Acquired by The Doctors Company (closed Jun 2026), going private; $12B combined entity; S&P SmallCap 600 removal; classic integration window; live ERP intent"),
 ("94995329","Pioneer Title Agency","www.pioneertitleagency.com","AZ","$100M - $250M",620,"Insurance","Insurance","Private",65,"Multi branch title and escrow close",5,"Seq3","A","C","Family owned title insurer with 65 branches statewide; multi location close complexity; live ERP intent"),
 ("446112593","Via Benefits","www.viabenefits.com","UT","$25M - $50M",594,"Insurance","Insurance","Private",2,"Benefits administration financial reporting",4,"Seq3","C","C","Private benefits administration platform, 594 employees; live ERP intent (no discrete scoops surfaced)"),
 ("348289574","Child Mind Institute","www.childmind.org","NY","$10M - $25M",414,"Non-Profit & Charitable Organizations","Non-Profit & Charitable Organizations","Nonprofit",3,"Grant and fund accounting",3,"Seq4","C","B","Nonprofit with CFO and CIO in seat; new global center and program expansion; grant funded; live ERP intent"),
 ("80414199","Research Foundation for Mental Hygiene","www.rfmh.org","NY","$100M - $250M",1283,"Non-Profit & Charitable Organizations","Research & Development","Nonprofit",5,"Grant and fund accounting at scale",5,"Seq4","C","B","$132M research foundation administering state and federal grants; multiple controllers; grant heavy; live ERP intent"),
 ("348226507","The RealReal","www.therealreal.com","CA","$500M - $1B",3140,"Retail","Apparel & Accessories Retail","Public",5,"Revenue recognition and consignment accounting",5,"Seq3","A","A","Major warehouse automation capex (live Q4 2026); office relocation; GMV up 24%; consignment revenue recognition complexity; live ERP intent"),
 ("32489847","Regis Corporation","www.regiscorp.com","MN","$100M - $250M",1655,"Consumer Services","Barber Shops & Beauty Salons","Public",2,"Franchise expansion and multi unit consolidation",5,"Seq2","C","A","CEO transition (interim then permanent search); Alline salons acquisition integration; CFO Kersten Zupfer; franchise model; $105M capital raise; live ERP intent"),
]

SEQ_NAME = {
 "Seq1":"Project and WIP Reporting",
 "Seq2":"M&A Integration and Multi Entity Consolidation",
 "Seq3":"Financial Consolidation and Close Automation",
 "Seq4":"Nonprofit Fund and Grant Accounting",
}
PERSONAS = {
 "Seq1":("\U0001F4B0 CFO / VP Finance","\U0001F4CA Controller / Dir Accounting","\U0001F4CB Project / Ops Finance"),
 "Seq2":("\U0001F4B0 CFO","\U0001F4CA Controller / Dir Accounting","⚙️ VP / Dir M&A Integration"),
 "Seq3":("\U0001F4B0 CFO / VP Finance","\U0001F4CA Controller / Dir Accounting","\U0001F4BB CIO / Finance Systems"),
 "Seq4":("\U0001F4B0 CFO","\U0001F4CA Controller / Dir Finance","\U0001F4CB Dir Grants / FP&A"),
}

# =====================================================================
# CONTACTS  (company_coid, first, last, title, persona, email, acc, mobile, phone)
# =====================================================================
C = [
 ("9734424","Bruce","Labovitz","Chief Financial Officer & EVP","\U0001F4B0 CFO / Finance","blabovitz@bowman.com","98","(703) 517-1113",""),
 ("9734424","Stephanie","Adams","Corporate Controller","\U0001F4CA Controller / Accounting","sadams@bowmanconsulting.com","92","(571) 436-4717","(703) 464-1034"),
 ("9734424","Ruth","Chan","Controller","\U0001F4CA Controller / Accounting","ruthchan@bowman.com","95","(484) 716-9228","(215) 283-9444"),
 ("17858578","Wei","Zheng","Vice President, Finance","\U0001F4B0 CFO / Finance","wzheng@hksinc.com","98","(469) 995-0897",""),
 ("17858578","Jason","Gottfried","Controller","\U0001F4CA Controller / Accounting","jgottfried@hksinc.com","98","(832) 723-7484","(972) 852-6885"),
 ("44387200","Robert","Bosley","Chief Financial Officer","\U0001F4B0 CFO / Finance","rbosley@fischerhomes.com","98","(513) 205-8068",""),
 ("44387200","Christina","Carlton","Controller","\U0001F4CA Controller / Accounting","ccarlton@fischerhomes.com","98","(440) 829-8466","(859) 344-5995"),
 ("345537204","Steve","Forbes","VP & Corporate Controller","\U0001F4CA Controller / Accounting","sforbes@unitekglobalservices.com","98","","(267) 464-1717"),
 ("345537204","Rob","Stovall","Controller","\U0001F4CA Controller / Accounting","rstovall@unitekglobalservices.com","98","(469) 223-7085",""),
 ("369760018","Benson","Louis","Chief Financial Officer","\U0001F4B0 CFO / Finance","","89","(601) 408-6249",""),
 ("95945673","Maria","Allen","Manager, Accounts Receivable","\U0001F4CA Controller / Accounting","mallen@pwcompany.com","96","(703) 740-7018","(703) 450-2355"),
 ("357817775","Brett","Ford","Chief Financial Officer","\U0001F4B0 CFO / Finance","bford@bloxbuilt.com","98","(615) 573-1292",""),
 ("357817775","Hunter","Vitello","Director, Accounting","\U0001F4CA Controller / Accounting","hvitello@bloxbuilt.com","95","(251) 599-7963",""),
 ("357817775","Jeremiah","Askew","Assistant Controller","\U0001F4CA Controller / Accounting","jaskew@bloxbuilt.com","98","(205) 461-7358",""),
 ("1327738226","Cody","McCracken","Chief Financial Officer","\U0001F4B0 CFO / Finance","cody.mccracken@axxiomelevator.com","94","(954) 970-0020",""),
 ("1327738226","Charles","Hall","Regional Director, Finance","\U0001F4CA Controller / Accounting","chuck.hall@axxiomelevator.com","98","",""),
 ("1327738226","Daniel","Liu","Director, M&A Integrations","⚙️ M&A / Integration","daniel.liu@axxiomelevator.com","93","(267) 886-0342",""),
 ("355256026","Walter","Cwynar","Director, Finance","\U0001F4B0 CFO / Finance","wcwynar@medprodisposal.com","93","(630) 797-0095","(847) 794-1017"),
 ("355256026","Carrie","Halvorson","Controller","\U0001F4CA Controller / Accounting","carrie@medprodisposal.com","85","","(815) 261-1599"),
 ("346347271","Jp","Perez","VP, Internal Controls","\U0001F4CA Controller / Accounting","jpperez@loandepot.com","99","","(949) 434-5308"),
 ("346347271","Nicole","Deckert","Director, Treasury Operations","\U0001F4B0 CFO / Finance","ndeckert@loandepot.com","99","(714) 608-1394","(949) 461-3872"),
 ("170934990","Michael","Yurko","Managing Director, Accounting","\U0001F4CA Controller / Accounting","michael.m.yurko@navient.com","98","(856) 745-4333",""),
 ("170934990","Douglas","Damron","Managing Director, Corporate Tax","\U0001F4CA Controller / Accounting","douglas.damron@navient.com","98","(781) 608-4965","(703) 984-5663"),
 ("359672025","Brian","Vander Lugt","Managing Director, Investments","\U0001F4B0 CFO / Finance","brian.vanderlugt@benjaminfedwards.com","99","(651) 491-3356","(630) 871-2673"),
 ("272253174","Brian","Burrell","Managing Director / PM","\U0001F4B0 CFO / Finance","bburrell@thornburg.com","99","(414) 238-4955","(505) 467-7321"),
 ("221659579","Misty","Blackwelder","Tax Director","\U0001F4CA Controller / Accounting","mblackwelder@primefinancial.com","98","(817) 791-4475",""),
 ("221659579","William","Steih","Managing Director","\U0001F4B0 CFO / Finance","wsteih@primefinancial.com","96","",""),
 ("33276362","Christina","Lehmann","Division Chief Financial Officer","\U0001F4B0 CFO / Finance","","83","",""),
 ("24854834","Janet","Barden","Chief Financial Officer","\U0001F4B0 CFO / Finance","jbarden@michiganfirst.com","98","(312) 613-7994","(248) 727-6715"),
 ("461005748","Arthur","Royzen","Director, ISO Relations","⚙️ Ops / Growth","arthur@startslice.com","91","",""),
 ("45498944","Brandon","Thompson","Senior VP, Finance","\U0001F4B0 CFO / Finance","brandon.thompson@selectquote.com","98","(816) 863-2170",""),
 ("45498944","Lauren","Meisner","Controller","\U0001F4CA Controller / Accounting","lauren.meisner@selectquote.com","99","(913) 481-3781",""),
 ("45498944","Kahlie","Braun","Director, Assistant Controller","\U0001F4CA Controller / Accounting","kahlie.braun@selectquote.com","98","(816) 589-6188",""),
 ("45498944","Chidananda","Krishna","Senior Director, Finance Technology","\U0001F4BB CIO / Finance Systems","anand.krishna@selectquote.com","98","(816) 213-6212",""),
 ("31310603","Lawrence","Cochran","Chief Investment Officer & Head of Treasury","\U0001F4B0 CFO / Finance","lcochran@proassurance.com","98","(205) 807-7538",""),
 ("31310603","Brandi","Gullahorn","Director, Financial Reporting","\U0001F4CA Controller / Accounting","brandigullahorn@proassurance.com","96","(205) 242-3196","(205) 802-4735"),
 ("94995329","Samantha","Crum","Controller","\U0001F4CA Controller / Accounting","samantha.crum@pioneertitleagency.com","93","(520) 439-6701","(520) 439-6721"),
 ("348289574","Anne","Schettini-Lynch","Chief Financial Officer","\U0001F4B0 CFO / Finance","annemarie.schettini-lynch@childmind.org","99","",""),
 ("348289574","Dmitriy","Goyzman","Director, Finance & Accounting","\U0001F4CA Controller / Accounting","dmitriy.goyzman@childmind.org","98","","(646) 547-3448"),
 ("348289574","Persefoni","Fokas","Director, Financial Planning & Reporting","\U0001F4CB Dir Grants / FP&A","persefoni.fokas@childmind.org","94","(516) 749-2565",""),
 ("80414199","Michael","Kavanaugh","Controller","\U0001F4CA Controller / Accounting","mkavanaugh@rfmh.org","94","(518) 486-4221","(518) 486-4211"),
 ("80414199","Jeff","Blackburn","Controller","\U0001F4CA Controller / Accounting","jblackburn@rfmh.org","86","(516) 404-2289","(518) 486-4211"),
 ("80414199","Margaret","Kurk","Director, Financial (OnTrackNY)","\U0001F4CB Dir Grants / FP&A","mkurk@rfmh.org","94","","(646) 774-8461"),
 ("348226507","Steven","Lo","SVP, Chief Accounting Officer","\U0001F4B0 CFO / Finance","steve.lo@therealreal.com","98","(415) 238-0612",""),
 ("348226507","Kelsey","Neidig","Senior Director, Finance","\U0001F4CA Controller / Accounting","kelsey.neidig@therealreal.com","98","",""),
 ("348226507","Thomas","Dawson","Senior Director, Revenue Accounting","\U0001F4CA Controller / Accounting","thomas.dawson@therealreal.com","93","(818) 585-7539","(310) 695-1795"),
 ("32489847","Kersten","Zupfer","EVP & Chief Financial Officer","\U0001F4B0 CFO / Finance","kersten.zupfer@regiscorp.com","98","","(612) 416-3663"),
 ("32489847","Brett","Swenson","VP, FP&A","\U0001F4CA Controller / Accounting","bret.swenson@regiscorp.com","98","(952) 994-3772","(952) 806-1709"),
]

# =====================================================================
# EXTRA SIGNALS (scoops/news)  coid,type,category,detail,strength,date,relevance
# =====================================================================
SIG = [
 ("9734424","Scoop","M&A","Definitive agreement to be acquired by Bernhard Capital Partners for $1B ($43.00/share cash)","M&A","2026-08-11","New PE ownership drives a systems and reporting review; strong window for ERP modernization"),
 ("9734424","News","Leadership","CLO succession: Elizabeth Abdoo promoted to Chief Legal Officer (May 2026)","Exec Move","2026-04-17","Governance turnover around a transaction signals broader back office change"),
 ("9734424","News","M&A","Acquired Smith & Associates Land Surveying; acquisition led growth strategy","Acquisition","2026-05-04","Serial acquirer needs multi entity consolidation and standardized project accounting"),
 ("17858578","News","Leadership","CEO Dan Noble divesting stake amid leadership transition","Exec Move","2024-02-22","Leadership change opens evaluation window for finance systems"),
 ("17858578","News","Expansion","Opened new offices in Riyadh and Seattle; 29 global cities","Expansion","2024-06-05","Global studio footprint raises multi currency and project consolidation needs"),
 ("44387200","News","Leadership","Named new CFO Chris Murphy","New Finance Leader","2024-05-08","New CFO is the classic trigger to reassess ERP and close process"),
 ("44387200","News","Expansion","Expanding Triangle footprint with 1200+ homesites","Expansion","2026-05-26","Rapid division growth strains job costing and consolidated reporting"),
 ("345537204","News","M&A","Acquired Concurrent Utility Services (advised by XLCS Partners)","Acquisition","2026-07-23","New entity to integrate into the financial system this quarter"),
 ("345537204","News","Funding","BTG Pactual strategic investment alongside New Mountain Finance","Funding","2025-02-27","PE sponsors expect scalable finance operations and clean reporting"),
 ("357817775","News","Funding","ASH Ventures completed $40M Series B investment","Funding","2021-01-26","Institutional capital raises the bar on financial reporting and controls"),
 ("357817775","News","Leadership","Executive management leadership transitions announced","Exec Move","2026-05-29","Leadership change opens a systems evaluation window"),
 ("1327738226","Scoop","M&A","Acquired Carolina Elevator Service","M&A","2026-07-29","Latest in a roll up; each deal adds an entity to consolidate in NetSuite"),
 ("1327738226","News","Leadership","Appointed Cody McCracken as Chief Financial Officer","New Finance Leader","2024-12-05","New CFO building finance for a PE backed roll up needs a scalable ERP"),
 ("1327738226","News","M&A","Partnered with Ameritex, Quality and Liftech Elevator","Acquisition","2025-09-11","Multiple acquisitions demand one consolidation and intercompany platform"),
 ("346347271","News","Leadership","Rick Calle returns as Chief Strategy Officer over M&A and revenue ops","Exec Move","2025-10-13","Strategy and M&A leadership signals appetite for platform investment"),
 ("346347271","Scoop","Expansion","Opening a new Miami corporate center to expand East Coast hub","Expansion","2026-07-28","Footprint expansion adds entities and cost centers to consolidate"),
 ("170934990","News","Leadership","Steve Hauber named CFO, consolidating finance, legal, risk and compliance","New Finance Leader","2026-01-18","A new CFO consolidating functions is a prime ERP and close automation trigger"),
 ("170934990","News","Leadership","Board Chair Edward Bramson to be appointed CEO (June 2026)","Exec Move","2026-04-08","Top leadership change often cascades into finance systems review"),
 ("272253174","News","Growth","AUM reaches $60B; launched new $1.8B strategy","Growth","2026-07-29","Asset growth and new vehicles increase management company reporting complexity"),
 ("221659579","Scoop","M&A","Carlyle acquiring minority stake via ~$600M hybrid capital solution","Capital Event","2026-08-10","Major capital event plus acquisitive RIA equals consolidation and reporting overhaul"),
 ("221659579","News","Leadership","New President Scott Duba and new CIO Will McGough named","Exec Move","2026-01-22","Fresh leadership backing national expansion evaluates core systems"),
 ("221659579","News","M&A","Acquired a Texas tax advisory firm; $30B acquisitive RIA","Acquisition","2025-10-22","Ongoing acquisitions require repeatable entity onboarding in the ERP"),
 ("461005748","News","Funding","VC backed fintech ($50M Series C, $76M total funding)","Funding","2022-06-01","Growth stage fintech scaling finance operations is a NetSuite sweet spot"),
 ("45498944","News","Capital Event","Closed new $415M credit facility ($325M term loan + $90M revolver)","Capital Event","2026-01-12","Refinancing and covenant reporting raise the bar on the close and controls"),
 ("45498944","News","Growth","Revenue up 12% to $537M; SelectRx signed multi year PBM deal","Growth","2026-02-05","Growth plus DOJ scrutiny make audit ready close automation urgent"),
 ("31310603","News","M&A","Acquisition by The Doctors Company closed; going private","M&A","2026-06-26","Carve out and integration is a classic ERP re platform trigger"),
 ("31310603","News","Capital Event","Removed from S&P SmallCap 600 following take private","Capital Event","2026-06-24","Transition off public index reshapes reporting stack and systems"),
 ("348289574","News","Leadership","CIO Erin Osbourn and CFO in seat; new global center launched","Exec Move","2024-10-21","Tech and finance leadership plus program growth support an ERP move"),
 ("348226507","Scoop","Expansion","Investing in Automated Storage and Retrieval System (live Q4 2026); +35% capacity","Facility Expansion","2026-08-12","Major operations capex often pairs with finance systems modernization"),
 ("348226507","News","Growth","Q1 GMV up 24% to $606M; consignment revenue up 18%","Growth","2026-05-08","Consignment revenue recognition complexity is a strong NetSuite fit"),
 ("32489847","News","Leadership","CEO transition (interim Jim Lain, permanent search); CFO Kersten Zupfer","Exec Move","2025-06-23","Leadership turnover plus a named CFO opens a systems evaluation window"),
 ("32489847","News","M&A","Completed Alline salons acquisition; integrating into portfolio","Acquisition","2025-02-12","Franchise plus acquisition growth needs multi unit consolidation"),
]

wb = openpyxl.Workbook()

# ---------------- TAB 1: Account List & Scoring ----------------
ws1 = wb.active; ws1.title = "Account List & Scoring"
headers1 = ["ZI Company ID","Company","Website","State","Revenue Range","Employees","Industry","Sub-Industry","Ownership","Locations","Primary Pain Point","Pain Score","Signal Tier","ERP Intent","Persona 1","Persona 2","Persona 3","Sequence Assigned","Key Buying Signals"]
style_header_banner(ws1, len(headers1), "Bridgepoint Consulting  |  NetSuite Prospecting Tracker  -  Account List & Scoring", headers1)
r = 3
for a in A:
    coid,name,web,state,rev,emp,ind,sub,own,loc,pain,score,seq,aud,tier,sigs = a
    p1,p2,p3 = PERSONAS[seq]
    vals = [coid,name,web,state,rev,emp,ind,sub,own,loc,pain,score,tier,"100 (aud %s)"%aud,p1,p2,p3,SEQ_NAME[seq],sigs]
    for j,v in enumerate(vals, start=1):
        ws1.cell(row=r, column=j, value=v)
    zebra(ws1, r, len(headers1))
    # color pain point + sequence cells
    ws1.cell(row=r, column=11).fill = PatternFill("solid", fgColor=PAIN_COLORS[seq])
    ws1.cell(row=r, column=18).fill = PatternFill("solid", fgColor=PAIN_COLORS[seq])
    # tier color
    tcell = ws1.cell(row=r, column=13)
    tcolor = {"A":"C6432F","B":"D98A00","C":"6B7280"}[tier]
    tcell.font = Font(name=ARIAL, size=9, bold=True, color=WHITE)
    tcell.fill = PatternFill("solid", fgColor=tcolor)
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    # score bold centered
    sc = ws1.cell(row=r, column=12); sc.font = Font(name=ARIAL, size=10, bold=True); sc.alignment = Alignment(horizontal="center", vertical="center")
    r += 1
widths1 = [12,26,24,7,15,10,16,22,10,10,26,8,8,12,20,20,20,26,60]
for j,w in enumerate(widths1, start=1): ws1.column_dimensions[get_column_letter(j)].width = w
ws1.sheet_properties.tabColor = NAVY

# ---------------- TAB 2: Contact Directory ----------------
ws2 = wb.create_sheet("Contact Directory")
headers2 = ["Company","ZI Co. ID","First Name","Last Name","Job Title","Persona","Primary Pain Point","Sequence","Business Email","Email","Phone","Mobile","Accuracy","Status","Notes"]
style_header_banner(ws2, len(headers2), "Bridgepoint Consulting  |  NetSuite Prospecting Tracker  -  Contact Directory", headers2)
acct_by_id = {a[0]: a for a in A}
r = 3
for c in C:
    coid,fn,ln,title,persona,email,acc,mob,ph = c
    a = acct_by_id[coid]
    pain = a[10]; seq = a[12]
    email_flag = "✓" if email else ""
    phone_flag = ph if ph else ""
    mob_flag = mob if mob else ""
    status = "Ready" if email else "Needs email"
    notes = "" if email else "No verified email in ZoomInfo; use phone/mobile"
    vals = [a[1],coid,fn,ln,title,persona,pain,SEQ_NAME[seq],email,email_flag,phone_flag,mob_flag,acc,status,notes]
    for j,v in enumerate(vals, start=1):
        ws2.cell(row=r, column=j, value=v)
    zebra(ws2, r, len(headers2))
    ws2.cell(row=r, column=7).fill = PatternFill("solid", fgColor=PAIN_COLORS[seq])
    ws2.cell(row=r, column=8).fill = PatternFill("solid", fgColor=PAIN_COLORS[seq])
    if email:
        ec = ws2.cell(row=r, column=10); ec.fill = PatternFill("solid", fgColor="C8E6C9"); ec.alignment = Alignment(horizontal="center")
    r += 1
# Via Benefits placeholder row (no finance contact surfaced)
vb = acct_by_id["446112593"]
vals = [vb[1],"446112593","-","-","(no finance contact in ZoomInfo)","\U0001F4B0 CFO / Finance",vb[10],SEQ_NAME[vb[12]],"","","","","","No contact","ZoomInfo returned no finance persona; try CEO office or LinkedIn"]
for j,v in enumerate(vals, start=1): ws2.cell(row=r, column=j, value=v)
zebra(ws2, r, len(headers2))
widths2 = [24,11,12,14,30,26,26,26,32,7,16,16,9,12,34]
for j,w in enumerate(widths2, start=1): ws2.column_dimensions[get_column_letter(j)].width = w
ws2.sheet_properties.tabColor = MIDBLUE

# ---------------- TAB 3: Signals ----------------
ws3 = wb.create_sheet("Signals")
headers3 = ["Company","ZI Co. ID","Signal Type","Signal Category","Signal Detail","Strength / Type","Signal Date","Relevance Note"]
style_header_banner(ws3, len(headers3), "Bridgepoint Consulting  |  NetSuite Prospecting Tracker  -  Signals (Intent + Scoops + News)", headers3)
# build combined: intent row per company then scoops/news
sig_by_id = {}
for s in SIG: sig_by_id.setdefault(s[0], []).append(s)
r = 3
for a in A:
    coid = a[0]; aud = a[13]
    # intent row
    vals = [a[1],coid,"Intent","ERP / Cloud ERP","Actively researching Enterprise Resource Planning and Cloud ERP","Score 100 / Aud %s"%aud,"2026-08-08","Peak ERP intent within the last week signals an open active evaluation"]
    for j,v in enumerate(vals, start=1): ws3.cell(row=r, column=j, value=v)
    zebra(ws3, r, len(headers3))
    ws3.cell(row=r, column=3).fill = PatternFill("solid", fgColor=TEAL); ws3.cell(row=r, column=3).font = Font(name=ARIAL, size=9, bold=True, color=WHITE)
    r += 1
    for s in sig_by_id.get(coid, []):
        vals = [a[1],coid,s[1],s[2],s[3],s[4],s[5],s[6]]
        for j,v in enumerate(vals, start=1): ws3.cell(row=r, column=j, value=v)
        zebra(ws3, r, len(headers3))
        col = AMBER if s[1]=="Scoop" else ("8E44AD" if s[1]=="News" else TEAL)
        cc = ws3.cell(row=r, column=3); cc.fill = PatternFill("solid", fgColor=col); cc.font = Font(name=ARIAL, size=9, bold=True, color=WHITE)
        r += 1
widths3 = [26,11,12,18,50,18,12,54]
for j,w in enumerate(widths3, start=1): ws3.column_dimensions[get_column_letter(j)].width = w
ws3.sheet_properties.tabColor = AMBER

# ---------------- TAB 4: Activity Log ----------------
ws4 = wb.create_sheet("Activity Log")
headers4 = ["Date","Company","Contact Name","Activity Type","Sequence / Step","Outcome","Follow-Up Date","Notes"]
style_header_banner(ws4, len(headers4), "Bridgepoint Consulting  |  NetSuite Prospecting Tracker  -  Activity Log", headers4)
for r in range(3, 153):
    for j in range(1, len(headers4)+1):
        ws4.cell(row=r, column=j, value="")
    zebra(ws4, r, len(headers4))
widths4 = [12,24,22,16,18,18,14,40]
for j,w in enumerate(widths4, start=1): ws4.column_dimensions[get_column_letter(j)].width = w
ws4.sheet_properties.tabColor = BROWN

# ---------------- TAB 5: Outreach Sequences ----------------
ws5 = wb.create_sheet("Outreach Sequences")
headers5 = ["Company","Contact First","Contact Last","Job Title","Sequence Name","Step #","Channel","Day","Subject Line","Message Body"]
style_header_banner(ws5, len(headers5), "Bridgepoint Consulting  |  NetSuite Prospecting Tracker  -  Outreach Sequences", headers5)

# sequence copy: seq -> list of (step, channel, day, subject_template, body_template)  {company} {first}
SEQS = {
"Seq1":[
 (1,"Email",1,"Project Visibility Across {company} Job Sites",
  "Most engineering and construction finance teams I work with hit the same wall as they scale: percent complete and WIP live in spreadsheets while the GL tells a different story by the time month end closes. When project managers and accounting work from separate numbers, revenue recognition and cash forecasting both suffer. Bridgepoint helps firms like {company} get WIP, job costing, and percent complete reporting running natively in NetSuite so the field and finance share one set of numbers. Worth a short conversation to compare notes on how your team handles project accounting today?"),
 (2,"LinkedIn",3,"Connection request",
  "Sent a note on project and WIP reporting inside NetSuite. Most AEC teams we work with were stitching job costing together across tools before they moved it into one system. Curious how {company} handles percent complete today. Open to connecting."),
 (3,"Email",7,"One Source of Truth for {company} Job Costing",
  "Following up with a different angle. The firms that get the most out of NetSuite are the ones that stop treating project accounting as a month end reconciliation exercise and start running it in real time. That shift usually cuts days off the close and gives leadership a live view of margin by project. We have taken engineering and specialty contractor teams through exactly that transition. If reducing close time or tightening WIP accuracy is on your list this year, I would value a short call."),
 (4,"Call",10,"Voicemail script",
  "Hi {first}, this is [Rep] with Bridgepoint Consulting. I work with engineering and construction finance teams on getting job costing and WIP reporting running cleanly inside NetSuite. I sent you a couple of notes and wanted to put a voice to them. If project accuracy or a faster close is something your team is focused on, I would love fifteen minutes. You can reach me at [phone] and I will follow up by email as well. Thanks {first}."),
 (5,"Email",15,"Closing the Loop with {company}",
  "I will step back so I am not crowding your inbox. Before I do, one idea worth keeping: the construction and AEC teams that shorten their close the most treat WIP and percent complete as live data feeding the GL, not a manual true up at period end. If that becomes a priority for {company}, I am happy to share how peer firms made the move and what it did for their reporting. Either way, wishing your team a smooth quarter."),
],
"Seq2":[
 (1,"Email",1,"Folding New Entities into {company} Cleanly",
  "Every acquisitive company I work with runs into the same friction: each deal brings another chart of accounts, another close calendar, and another system to reconcile. Consolidation turns into a manual exercise and finance spends the first two weeks of every month just getting to one number. Bridgepoint helps growth minded firms like {company} stand up NetSuite as the consolidation layer so new entities are integrated in weeks, not quarters, with intercompany and eliminations handled automatically. Given your recent activity, worth comparing notes on how integration is going?"),
 (2,"LinkedIn",3,"Connection request",
  "Reached out about multi entity consolidation in NetSuite. Most teams going through an active acquisition phase were closing each entity separately before they centralized it. Curious how {company} is handling consolidation across the portfolio. Happy to connect."),
 (3,"Email",7,"Faster Close Across Every {company} Entity",
  "Different angle from my last note. The finance teams that integrate acquisitions well are not the ones with the biggest teams, they are the ones with one system doing intercompany, eliminations, and consolidated reporting in real time. That is usually the difference between a five day close and a fifteen day close once you are running several entities. We have taken PE backed and acquisitive companies through that build. If consolidation or close speed is a live topic at {company}, I would value a short call."),
 (4,"Call",10,"Voicemail script",
  "Hi {first}, this is [Rep] with Bridgepoint Consulting. I help finance teams at acquisitive companies get multi entity consolidation and intercompany running cleanly inside NetSuite. I sent a couple of notes and wanted to connect the dots in person. If integrating entities or tightening the close is on your plate right now, fifteen minutes would be worth it. Reach me at [phone] and I will follow up by email too. Thanks {first}."),
 (5,"Email",15,"Last Note for {company}",
  "I will give your inbox a rest. One thought to leave you with: the companies that scale through acquisition without adding finance headcount are the ones that treat consolidation as a system capability, not a monthly project. If that becomes a priority as {company} keeps growing, I am glad to walk through how peers structured it. Wishing you a clean close this period."),
],
"Seq3":[
 (1,"Email",1,"Shortening the Month End Close at {company}",
  "The finance leaders I talk with in financial services and insurance tell me the same thing: the close takes too long, too much of it is manual, and audit prep eats the team alive. When reconciliations and consolidations live in spreadsheets, every period end becomes a scramble and reporting is always a step behind the business. Bridgepoint helps companies like {company} automate the close and consolidation inside NetSuite so month end is measured in days and the audit trail builds itself. Open to a short conversation on where your close stands today?"),
 (2,"LinkedIn",3,"Connection request",
  "Sent a note on close automation in NetSuite. Most finance teams we work with were carrying the close on spreadsheets and manual reconciliations before they moved it into one system. Curious how long month end runs at {company}. Open to connecting."),
 (3,"Email",7,"Audit Ready Reporting for {company}",
  "Following up with a proof point. The teams that automate their close typically cut it roughly in half and walk into audits with the support already assembled. For a regulated business that is not just convenience, it is risk reduction. We have taken finance and insurance teams through that shift inside NetSuite, from consolidation to reconciliations to reporting. If a faster, cleaner close is on your agenda this year, I would value fifteen minutes."),
 (4,"Call",10,"Voicemail script",
  "Hi {first}, this is [Rep] with Bridgepoint Consulting. I work with finance teams in financial services and insurance on automating the close and consolidation inside NetSuite. I sent you a couple of notes and wanted to put a voice to them. If shortening month end or getting ahead of audit is a focus for your team, I would welcome a short call. You can reach me at [phone], and I will follow up by email. Thanks {first}."),
 (5,"Email",15,"Wrapping Up with {company}",
  "I will stop crowding your inbox. One idea to hold onto: the finance teams with the calmest month end are the ones that stopped doing consolidation and reconciliations by hand and let the system carry it. If tightening the close becomes a priority at {company}, I am happy to share how comparable teams approached it and what it freed up. Either way, wishing you a smooth quarter close."),
],
"Seq4":[
 (1,"Email",1,"Grant and Fund Reporting Made Simpler at {company}",
  "Finance leaders at mission driven organizations tell me the same story: tracking restricted funds and grant spend across programs turns into a spreadsheet maze, and every funder wants reporting in a different format. When fund accounting lives outside your core system, board and grantor reporting becomes a manual lift every single time. Bridgepoint helps nonprofits like {company} run fund accounting, grant tracking, and program level reporting natively in NetSuite so compliance reporting takes hours instead of weeks. Worth a short conversation on how your team handles restricted funds today?"),
 (2,"LinkedIn",3,"Connection request",
  "Reached out about grant and fund accounting in NetSuite. Most nonprofit finance teams we work with were tracking restricted funds in spreadsheets before they moved it into one system. Curious how {company} manages program level reporting today. Happy to connect."),
 (3,"Email",7,"Board Ready Numbers for {company}",
  "Different angle from my last note. The nonprofits that get the most from NetSuite are the ones that stop rebuilding grant and program reports by hand and let the system produce them on demand. That usually means faster board packages, cleaner audits, and far less time spent proving how restricted dollars were spent. We have taken mission driven finance teams through exactly that. If grant compliance or reporting speed is on your list, I would value a short call."),
 (4,"Call",10,"Voicemail script",
  "Hi {first}, this is [Rep] with Bridgepoint Consulting. I work with nonprofit finance teams on running fund accounting and grant reporting cleanly inside NetSuite. I sent a couple of notes and wanted to connect in person. If simplifying grant compliance or speeding up board reporting is a focus for {company}, fifteen minutes would be well spent. Reach me at [phone] and I will follow up by email. Thanks {first}."),
 (5,"Email",15,"One Last Note for {company}",
  "I will give your inbox a break. A thought to leave behind: the nonprofit finance teams under the least pressure at reporting time are the ones running fund and grant accounting inside one system rather than reconciling it after the fact. If that becomes a priority for {company}, I am glad to share how peer organizations set it up. Wishing your team well this season."),
],
}
CH_COLOR = {"Email":NAVY,"LinkedIn":LINKEDIN,"Call":GREEN}
r = 3
allC = C + [("446112593","(no contact)","-","(no finance contact in ZoomInfo)","",".","","","")]
for c in allC:
    coid,fn,ln,title = c[0],c[1],c[2],c[3]
    a = acct_by_id[coid]; seq = a[12]; company = a[1]
    for (step,channel,day,subj,body) in SEQS[seq]:
        subj_f = subj.replace("{company}", company)
        body_f = body.replace("{company}", company).replace("{first}", fn)
        vals = [company,fn,ln,title,SEQ_NAME[seq],step,channel,day,subj_f,body_f]
        for j,v in enumerate(vals, start=1): ws5.cell(row=r, column=j, value=v)
        zebra(ws5, r, len(headers5))
        chc = ws5.cell(row=r, column=7); chc.fill = PatternFill("solid", fgColor=CH_COLOR[channel]); chc.font = Font(name=ARIAL, size=9, bold=True, color=WHITE); chc.alignment = Alignment(horizontal="center", vertical="center")
        ws5.cell(row=r, column=10).alignment = Alignment(vertical="top", wrap_text=True)
        ws5.row_dimensions[r].height = 80
        r += 1
widths5 = [22,14,14,26,30,7,10,6,34,120]
for j,w in enumerate(widths5, start=1): ws5.column_dimensions[get_column_letter(j)].width = w
ws5.sheet_properties.tabColor = TEAL

import os
out = "/mnt/user-data/outputs/Michael_McNeice_NetSuite_ProspectingTracker.xlsx"
os.makedirs(os.path.dirname(out), exist_ok=True)
wb.save(out)
# also save a copy in project output
wb.save("/home/user/BPC-Lead-Finder/output/Michael_McNeice_NetSuite_ProspectingTracker.xlsx")
print("SAVED", out)
print("Accounts:", len(A), "Contacts:", len(C), "Signals rows:", len(A)+len(SIG), "Seq rows:", (len(C)+1)*5)
