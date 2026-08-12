# -*- coding: utf-8 -*-
"""Bridgepoint Consulting - CONFIRMED NetSuite Customers Tracker (optimization / BPCare)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

NAVY="1E2D40"; MIDBLUE="2E4D7B"; TEAL="1F7A8C"; AMBER="F5A623"; BROWN="6B4E2E"; GREEN="2E7D32"; LINKEDIN="0077B5"; WHITE="FFFFFF"
ROW_A="F5F5F5"; ROW_B="FFFFFF"
PAIN_COLORS={"A":"E7D9F2","B":"D6E9EC","C":"FCE4C6","D":"DCEDD3"}
thin=Side(style="thin",color="CCCCCC"); BORDER=Border(left=thin,right=thin,top=thin,bottom=thin); ARIAL="Arial"

def banner(ws,ncols,title,heads):
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
    c=ws.cell(row=1,column=1,value=title); c.font=Font(name=ARIAL,size=14,bold=True,color=WHITE)
    c.alignment=Alignment(horizontal="left",vertical="center",indent=1); c.fill=PatternFill("solid",fgColor=NAVY)
    ws.row_dimensions[1].height=26
    for j,h in enumerate(heads,1):
        cell=ws.cell(row=2,column=j,value=h); cell.font=Font(name=ARIAL,size=10,bold=True,color=WHITE)
        cell.fill=PatternFill("solid",fgColor=MIDBLUE); cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=BORDER
    ws.row_dimensions[2].height=30; ws.freeze_panes="A3"

def zebra(ws,r,ncols):
    fill=ROW_A if r%2==0 else ROW_B
    for j in range(1,ncols+1):
        cell=ws.cell(row=r,column=j); cell.border=BORDER
        if cell.fill.fgColor.rgb in (None,"00000000"): cell.fill=PatternFill("solid",fgColor=fill)
        cell.font=Font(name=ARIAL,size=9); cell.alignment=Alignment(vertical="center",wrap_text=True)

# coid,name,web,state,rev,emp,ind,sub,own,loc,pain,score,seq,tier,trigger
A=[
 ("1999107","ATI Restoration","www.atirestoration.com","CA","$1B - $5B",2600,"Energy, Utilities & Waste","Waste / Restoration","Private",43,"Multi entity consolidation across acquired branches",5,"A","A","Restoration roll up: 2,600 employees across 43 acquired locations; continuous multi entity consolidation load"),
 ("132677707","FIRST ONSITE","www.firstonsite.com","CO","$1B - $5B",2300,"Construction","Commercial & Residential Construction","Private",74,"Parent and entity reporting across 74 locations",5,"A","A","Restoration platform, 74 locations, subsidiary of FirstService Corp; parent plus entity close complexity"),
 ("1312576456","Kelso Industries","www.kelso-industries.com","UT","$1B - $5B",3500,"Finance","Venture Capital & Private Equity","Private",1,"PE platform consolidation across divisions",5,"A","A","PE built HVAC and mechanical platform founded 2021, $2.2B across acquired divisions; heavy consolidation need"),
 ("346295607","E2 Optics","www.e2optics.com","CO","$1B - $5B",2000,"Construction","Commercial & Residential Construction","Private",8,"Project and WIP reporting on NetSuite",5,"C","B","High growth technology infrastructure contractor, $1.27B, 8 locations; project and WIP reporting complexity"),
 ("120537649","Tower Engineering Professionals","www.tepgroup.net","NC","$500M - $1B",1400,"Construction","Architecture, Engineering & Design","Private",27,"Project accounting across 27 offices",5,"C","B","Engineering firm, 27 locations, $891M; project accounting and multi office close"),
 ("1333273751","Pave America","www.paveamerica.com","VA","$1B - $5B",1600,"Construction","Civil Engineering Construction","Private",2,"Acquisition roll up consolidation",5,"A","A","Paving roll up founded 2023, $1B across acquired contractors; regional CFO structure signals consolidation strain"),
 ("5000027848","Mariani Premier Group","www.marianipremiergroup.com","IL","$1B - $5B",5000,"Holding Companies & Conglomerates","Landscape Services","Private",1,"Holding company multi entity integration",5,"A","A","Landscaping holding company founded 2022, 5,000 employees; dedicated Head of M&A indicates active acquisition integration"),
 ("234012913","STRIKE","www.strikeusa.com","TX","$1B - $5B",2466,"Construction","Civil Engineering Construction","Private",6,"Project controls and WIP reporting",5,"C","B","Pipeline and energy construction, $1.57B, 2,466 employees; project controls and WIP heavy"),
 ("1339332051","AIR Control Concepts","www.aircontrolconcepts.com","VA","$1B - $5B",2500,"Construction","Commercial & Residential Construction","Private",1,"Mechanical roll up consolidation",5,"A","B","Mechanical and HVAC contractor roll up, $1.59B, 2,500 employees; multiple regional finance and treasury leads"),
 ("11501998","Diversified","www.onediversified.com","TX","$1B - $5B",2600,"Business Services","AV / IT Integration","Private",43,"Global multi entity consolidation",5,"A","A","Global AV and IT integration, 43 locations; dedicated Director of Financial Reporting, Consolidations and Technical Accounting"),
 ("5000032909","Reworld Waste","www.reworldwaste.com","NJ","$1B - $5B",4500,"Energy, Utilities & Waste","Waste Treatment, Environmental Services & Recycling","Private",1,"Regional close and consolidated reporting",5,"B","B","Waste to energy operator, 4,500 employees; regional CFO structure (East region CFO) signals multi entity complexity"),
 ("447428004","Priority Waste","www.prioritywaste.com","MI","$1B - $5B",1400,"Energy, Utilities & Waste","Waste Treatment, Environmental Services & Recycling","Private",13,"Acquisition roll up consolidation",5,"A","B","Waste roll up founded 2005, 13 locations, $1B; acquisitive consolidation load"),
 ("5000034057","Azuria Water Solutions","www.azuria.com","MO","$1B - $5B",2300,"Construction","Civil Engineering Construction","Private",1,"Holding company multi entity structure",5,"A","B","Water infrastructure holding company; ultimate parent of Inframark; multi entity structure to consolidate"),
 ("435418234","Inframark","www.inframark.com","PA","$1B - $5B",3500,"Energy, Utilities & Waste","Water Treatment","Private",13,"Parent and entity close and reporting",5,"B","B","Water services operator, 3,500 employees, 13 locations, subsidiary of Azuria; parent and entity reporting"),
 ("28312209","NW Natural","www.nwnatural.com","OR","$1B - $5B",1214,"Energy, Utilities & Waste","Electricity, Oil & Gas","Private",8,"Regulated close and reporting",5,"B","A","Gas utility with interim CFO in seat (leadership transition); regulated reporting complexity"),
 ("354058208","Cortland","www.cortland.com","GA","$1B - $5B",2166,"Real Estate","Real Estate","Private",27,"Property level and consolidated reporting",5,"B","B","Multifamily real estate operator, 27 locations, $2.2B; property level and consolidated reporting"),
 ("9603701","BH Management Services","www.livebh.com","IA","$1B - $5B",2787,"Real Estate","Real Estate","Private",21,"Investor reporting and multi entity close",5,"B","B","Property management, 21 locations, backed by Pretium Partners; investor reporting complexity"),
 ("101695711","Sun Communities","www.suninc.com","MI","$1B - $5B",3607,"Real Estate","Real Estate","Public",49,"REIT reporting and property consolidation",5,"B","B","Public REIT, 49 locations, $2.3B; SEC reporting and multi property consolidation"),
 ("128647330","Walker & Dunlop","www.walkerdunlop.com","MD","$1B - $5B",1466,"Finance","Lending & Brokerage","Public",54,"Multi office close and reporting",5,"B","B","Public commercial real estate finance firm, 54 locations; recent capital raise (Mar 2026); reporting complexity"),
 ("347319862","Vesta Property Services","www.vestapropertyservices.com","FL","$1B - $5B",1300,"Real Estate","Real Estate","Private",15,"Multi entity property close",5,"B","B","Property services, 15 locations; CFO and CAO both in seat; multi entity close"),
 ("347523953","World Insurance Associates","www.worldinsurance.com","NJ","$1B - $5B",2800,"Insurance","Insurance","Private",25,"Continuous acquisition integration",5,"A","A","Insurance brokerage roll up founded 2011, 25 locations; EVP of Insurance Acquisitions signals continuous M&A integration"),
 ("5000056100","Trucordia","www.trucordia.com","UT","$500M - $1B",5000,"Insurance","Insurance","Private",1,"Acquisition pipeline and entity onboarding",5,"A","A","Insurance brokerage roll up, 5,000 employees; VP of M&A signals active acquisition pipeline and entity onboarding"),
 ("40878875","Victory Capital","www.vcm.com","TX","$1B - $5B",699,"Finance","Investment Banking","Public",8,"Multi boutique consolidation and reporting",4,"A","B","Public multi boutique asset manager, acquisitive; Director of Financial Reporting and Technical Accounting"),
 ("1105777739","World Vision","www.worldvision.org","WA","$1B - $5B",1021,"Non-Profit & Charitable Organizations","Non-Profit & Charitable Organizations","Nonprofit",21,"International fund and grant accounting",5,"D","A","Global nonprofit, $1.44B, 21 locations; international program fund and grant accounting"),
 ("348330270","Feeding America","www.feedingamerica.org","IL","Over $5B",450,"Non-Profit & Charitable Organizations","Non-Profit & Charitable Organizations","Nonprofit",2,"Fund and grant accounting across network",3,"D","B","National nonprofit food bank network, $5B in kind; fund and grant accounting across member network"),
]
SEQ_NAME={"A":"NetSuite Multi Entity and M&A Optimization","B":"NetSuite Close and Reporting Optimization","C":"NetSuite Project and WIP Optimization","D":"NetSuite Nonprofit Fund Accounting Optimization"}
PERSONAS={
 "A":("\U0001F4B0 CFO / Finance Leader","\U0001F4CA Controller / Consolidations","⚙️ VP / Head of M&A"),
 "B":("\U0001F4B0 CFO / VP Finance","\U0001F4CA Controller / Dir Accounting","\U0001F4BB Finance Systems / NetSuite Admin"),
 "C":("\U0001F4B0 CFO / VP Finance","\U0001F4CA Controller / Dir Accounting","\U0001F4CB Project / Ops Finance"),
 "D":("\U0001F4B0 CFO / Finance Leader","\U0001F4CA Controller / Dir Accounting","\U0001F4CB Dir Grants / FP&A"),
}
# coid,first,last,title,persona,email,acc,mobile,phone
C=[
 ("1999107","Adam","Lowell","Regional Director, Finance (East)","\U0001F4B0 CFO / Finance","adam.lowell@atirestoration.com","98","(516) 690-0135",""),
 ("1999107","Eric","Hum","Corporate Controller","\U0001F4CA Controller / Accounting","eric.hum@atirestoration.com","93","","(714) 283-9990"),
 ("132677707","David","Schaefer","Vice President, Finance","\U0001F4B0 CFO / Finance","david.schaefer@firstonsite.com","98","",""),
 ("132677707","Valerie","Fleming","Controller","\U0001F4CA Controller / Accounting","valerie.fleming@firstonsite.com","99","(240) 672-1865","(240) 747-5507"),
 ("132677707","Laurel","Placido","Vice President, Accounting","\U0001F4CA Controller / Accounting","laurel.placido@firstonsite.com","98","(940) 230-0987","(817) 546-2879"),
 ("1312576456","Todd","Stepan","Vice President, Finance","\U0001F4B0 CFO / Finance","tstepan@kelso-industries.com","95","(801) 258-1534",""),
 ("1312576456","Robbie","Keefover","Divisional VP, Finance (Northeast)","\U0001F4CA Controller / Accounting","rkeefover@kelso-industries.com","95","",""),
 ("346295607","James","Carter","Chief Financial Officer","\U0001F4B0 CFO / Finance","james@e2.org","82","","(303) 565-5634"),
 ("346295607","Grant","Baesman","Vice President, Finance","\U0001F4CA Controller / Accounting","grant.baesman@e2optics.com","95","",""),
 ("120537649","Roger","Shannon","Chief Financial Officer","\U0001F4B0 CFO / Finance","rshannon@tepgroup.net","92","(256) 808-5539",""),
 ("120537649","Megan","Ely","Controller","\U0001F4CA Controller / Accounting","mely@tepgroup.net","94","",""),
 ("1333273751","Kyle","Houff","Regional Chief Financial Officer","\U0001F4B0 CFO / Finance","","90","(540) 860-2173",""),
 ("1333273751","Clare","Morin","Controller","\U0001F4CA Controller / Accounting","cmorin@paveamerica.com","91","(603) 236-2526",""),
 ("5000027848","Matthew","McNaul","Chief Financial Officer, Mountain Region","\U0001F4B0 CFO / Finance","matt.mcnaul@marianipremiergroup.com","98","(513) 716-7566",""),
 ("5000027848","Sebastian","Tomassoni","SVP, Head of Mergers & Acquisitions","⚙️ VP / Head of M&A","stomassoni@marianipremiergroup.com","94","(732) 395-1481",""),
 ("5000027848","David","Hasenbank","VP, Financial Planning & Analysis","\U0001F4CA Controller / Accounting","dhasenbank@marianipremiergroup.com","94","(708) 259-8433",""),
 ("234012913","Brad","Fielding","Vice President & Controller","\U0001F4CA Controller / Accounting","brad.fielding@strikeusa.com","98","(832) 585-9309","(713) 389-3045"),
 ("1339332051","Gregory","Lattanzi","Director, Treasury","\U0001F4B0 CFO / Finance","glattanzi@aircontrolconcepts.com","98","(910) 508-3396",""),
 ("1339332051","Phillip","Slocum","Director, Technical Accounting","\U0001F4CA Controller / Accounting","pslocum@aircontrolconcepts.com","99","(804) 248-6419",""),
 ("11501998","David","Sharp","Chief Financial Officer","\U0001F4B0 CFO / Finance","dsharp@diversifiedus.com","98","(404) 512-2788","(770) 441-5250"),
 ("11501998","Mark","Wisinski","Director, Financial Reporting, Consolidations & Technical Accounting","\U0001F4CA Controller / Accounting","mwisinski@onediversified.com","96","(608) 438-8238",""),
 ("5000032909","Paul","Scherzer","EVP & Chief Financial Officer","\U0001F4B0 CFO / Finance","pscherzer@reworldwaste.com","99","(289) 775-8660",""),
 ("5000032909","Sandy","Oleyar","Region CFO & VP (East)","\U0001F4B0 CFO / Finance","soleyar@reworldwaste.com","99","(973) 580-6413","(862) 345-5434"),
 ("5000032909","Austin","Blake","Senior Director, Finance","\U0001F4CA Controller / Accounting","ablake@reworldwaste.com","99","(336) 239-4641",""),
 ("5000034057","Rebecca","Riordan","Senior VP, Treasury & Tax","\U0001F4B0 CFO / Finance","rriordan@azuria.com","98","(773) 230-2063",""),
 ("5000034057","Jodi","McGahan","Vice President, Finance (Products)","\U0001F4CA Controller / Accounting","jmcgahan@azuria.com","98","(636) 299-7354","(636) 530-8078"),
 ("435418234","Ozong","Etta","Chief Financial Officer","\U0001F4B0 CFO / Finance","ozong.etta@inframark.com","98","(213) 247-2411",""),
 ("435418234","Andrew","Obaugh","Vice President, Finance","\U0001F4CA Controller / Accounting","andrew.obaugh@inframark.com","99","(281) 841-0188","(281) 646-2313"),
 ("28312209","Brody","Wilson","Interim CFO, VP, Treasurer & Chief Accounting Officer","\U0001F4B0 CFO / Finance","brody.wilson@nwnatural.com","98","(503) 757-0975","(503) 721-2524"),
 ("28312209","Amanda","Faulk","Director, Accounting","\U0001F4CA Controller / Accounting","asf@nwnatural.com","93","(541) 990-1385",""),
 ("354058208","Sherrie","Ricker","VP, Tax Compliance & Reporting","\U0001F4CA Controller / Accounting","sherrie.ricker@cortland.com","98","(770) 891-0592",""),
 ("9603701","Thomas","Dusty","Chief Financial Officer","\U0001F4B0 CFO / Finance","dthomas@bhmanagement.com","98","(515) 783-6179","(515) 558-0566"),
 ("9603701","Angela","Lloyd","Director of Budgeting","\U0001F4CA Controller / Accounting","angie.lloyd@livebh.com","98","(515) 865-9689",""),
 ("101695711","Alexander","Candia","Senior VP, Strategy & Asset Management","⚙️ VP / Strategy","acandia@suncommunities.com","99","(310) 488-5241",""),
 ("128647330","Albert","Elmore","Director","\U0001F4CA Controller / Accounting","aelmore@walkerdunlop.com","99","(770) 630-3526",""),
 ("347319862","Daniel","Armstrong","Chief Financial Officer","\U0001F4B0 CFO / Finance","darmstrong@vestapropertyservices.com","94","(904) 813-5019",""),
 ("347319862","Christine","Richie","Chief Accounting Officer","\U0001F4CA Controller / Accounting","crichie@vestapropertyservices.com","95","(561) 702-0538",""),
 ("347319862","Lisa","Kappakas","Controller","\U0001F4CA Controller / Accounting","lkappakas@vestapropertyservices.com","85","",""),
 ("347523953","Ann","Casey","Senior Director, Finance, Revenue & Trust Ops","\U0001F4B0 CFO / Finance","anncasey@worldinsurance.com","99","(312) 929-6773",""),
 ("347523953","Bradley","Unger","Head EVP, Insurance Acquisitions","⚙️ VP / Head of M&A","bradleyunger@worldinsurance.com","99","(617) 504-7219","(732) 712-2230"),
 ("5000056100","Shelley","Rathsam","Vice President, Mergers & Acquisitions","⚙️ VP / Head of M&A","shelley.rathsam@trucordia.com","99","(858) 692-1557",""),
 ("5000056100","Chris","Berg","Vice President, Shared Services","\U0001F4CA Controller / Accounting","chris.berg@trucordia.com","98","(801) 362-2294","(385) 422-3995"),
 ("40878875","Lisa","Seballos","Director, Finance","\U0001F4B0 CFO / Finance","lseballos@vcm.com","98","","(216) 898-2466"),
 ("40878875","Alexandra","Chrysikos","Director, Financial Reporting & Technical Accounting","\U0001F4CA Controller / Accounting","achrysikos@vcm.com","98","",""),
 ("1105777739","Eric","Johnson","SVP & Chief Financial Officer","\U0001F4B0 CFO / Finance","erjohnson@worldvision.org","98","",""),
 ("1105777739","Jennifer","Brenner","VP, Financial Planning, Analysis & Treasury","\U0001F4CB Dir Grants / FP&A","jbrenner@worldvision.org","98","(253) 970-7966","(253) 815-2753"),
 ("1105777739","Dori","Maycumber","Director, Accounting Operations","\U0001F4CA Controller / Accounting","dmaycumber@worldvision.org","98","","(253) 815-2380"),
 ("348330270","Carol","Fischbach","Vice President, Financial Planning","\U0001F4B0 CFO / Finance","cclavadetscher@feedingamerica.org","99","",""),
 ("348330270","Jessica","Hager","National Senior Director, Strategic Planning","\U0001F4CB Dir Grants / FP&A","jessicahager@feedingamerica.org","99","(312) 315-1628","(312) 641-5355"),
]

wb=openpyxl.Workbook()
acct={a[0]:a for a in A}

# TAB1
ws1=wb.active; ws1.title="Account List & Scoring"
h1=["ZI Company ID","Company","Website","State","Revenue Range","Employees","Industry","Sub-Industry","Ownership","Locations","NetSuite Status","Primary Optimization Need","Score","Priority","Persona 1","Persona 2","Persona 3","Sequence Assigned","Optimization Trigger"]
banner(ws1,len(h1),"Bridgepoint Consulting  |  Confirmed NetSuite Customers  -  Account List & Scoring (Optimization / BPCare)",h1)
r=3
for a in A:
    coid,name,web,state,rev,emp,ind,sub,own,loc,pain,score,seq,tier,trig=a
    p1,p2,p3=PERSONAS[seq]
    vals=[coid,name,web,state,rev,emp,ind,sub,own,loc,"NetSuite (confirmed)",pain,score,tier,p1,p2,p3,SEQ_NAME[seq],trig]
    for j,v in enumerate(vals,1): ws1.cell(row=r,column=j,value=v)
    zebra(ws1,r,len(h1))
    ns=ws1.cell(row=r,column=11); ns.fill=PatternFill("solid",fgColor="2E7D32"); ns.font=Font(name=ARIAL,size=9,bold=True,color=WHITE); ns.alignment=Alignment(horizontal="center",vertical="center")
    ws1.cell(row=r,column=12).fill=PatternFill("solid",fgColor=PAIN_COLORS[seq])
    ws1.cell(row=r,column=18).fill=PatternFill("solid",fgColor=PAIN_COLORS[seq])
    tc=ws1.cell(row=r,column=14); tcol={"A":"C6432F","B":"D98A00","C":"6B7280"}[tier]; tc.fill=PatternFill("solid",fgColor=tcol); tc.font=Font(name=ARIAL,size=9,bold=True,color=WHITE); tc.alignment=Alignment(horizontal="center",vertical="center")
    sc=ws1.cell(row=r,column=13); sc.font=Font(name=ARIAL,size=10,bold=True); sc.alignment=Alignment(horizontal="center",vertical="center")
    r+=1
for j,w in enumerate([12,26,24,7,14,10,18,22,10,10,16,28,7,8,20,20,22,28,58],1): ws1.column_dimensions[get_column_letter(j)].width=w
ws1.sheet_properties.tabColor=NAVY

# TAB2 Contacts
ws2=wb.create_sheet("Contact Directory")
h2=["Company","ZI Co. ID","First Name","Last Name","Job Title","Persona","Optimization Need","Sequence","Business Email","Email","Phone","Mobile","Accuracy","Status","Notes"]
banner(ws2,len(h2),"Bridgepoint Consulting  |  Confirmed NetSuite Customers  -  Contact Directory",h2)
r=3
for c in C:
    coid,fn,ln,title,persona,email,acc,mob,ph=c
    a=acct[coid]; seq=a[12]
    status="Ready" if email else "Needs email"; notes="" if email else "No verified email in ZoomInfo; use mobile"
    vals=[a[1],coid,fn,ln,title,persona,a[10],SEQ_NAME[seq],email,("✓" if email else ""),ph,mob,acc,status,notes]
    for j,v in enumerate(vals,1): ws2.cell(row=r,column=j,value=v)
    zebra(ws2,r,len(h2))
    ws2.cell(row=r,column=7).fill=PatternFill("solid",fgColor=PAIN_COLORS[seq])
    ws2.cell(row=r,column=8).fill=PatternFill("solid",fgColor=PAIN_COLORS[seq])
    if email:
        ec=ws2.cell(row=r,column=10); ec.fill=PatternFill("solid",fgColor="C8E6C9"); ec.alignment=Alignment(horizontal="center")
    r+=1
pw=acct["447428004"]
vals=[pw[1],"447428004","-","-","(no finance contact in ZoomInfo)","\U0001F4B0 CFO / Finance",pw[10],SEQ_NAME[pw[12]],"","","","","","No contact","ZoomInfo returned no finance persona; try CEO office or LinkedIn"]
for j,v in enumerate(vals,1): ws2.cell(row=r,column=j,value=v)
zebra(ws2,r,len(h2))
for j,w in enumerate([24,11,12,14,34,26,26,26,34,7,16,16,9,12,32],1): ws2.column_dimensions[get_column_letter(j)].width=w
ws2.sheet_properties.tabColor=MIDBLUE

# TAB3 Signals
ws3=wb.create_sheet("Signals")
h3=["Company","ZI Co. ID","Signal Type","Signal Category","Signal Detail","Strength","Signal Date","Relevance Note"]
banner(ws3,len(h3),"Bridgepoint Consulting  |  Confirmed NetSuite Customers  -  Signals",h3)
r=3
for a in A:
    coid=a[0]
    # tech install row
    vals=[a[1],coid,"Tech Install","NetSuite ERP","NetSuite ERP and SuiteCloud products detected in current technology stack","Confirmed","2026-08-12","Existing NetSuite customer: engagement is optimization / BPCare, not net new implementation"]
    for j,v in enumerate(vals,1): ws3.cell(row=r,column=j,value=v)
    zebra(ws3,r,len(h3)); tc=ws3.cell(row=r,column=3); tc.fill=PatternFill("solid",fgColor="2E7D32"); tc.font=Font(name=ARIAL,size=9,bold=True,color=WHITE)
    r+=1
    # optimization trigger row
    vals=[a[1],coid,"Firmographic","Optimization Trigger",a[14],a[13],"2026-08-12","Firmographic indicator that the existing NetSuite footprint is likely under configured for current scale"]
    for j,v in enumerate(vals,1): ws3.cell(row=r,column=j,value=v)
    zebra(ws3,r,len(h3)); tc=ws3.cell(row=r,column=3); tc.fill=PatternFill("solid",fgColor=AMBER); tc.font=Font(name=ARIAL,size=9,bold=True,color=WHITE)
    r+=1
for j,w in enumerate([26,11,13,18,52,10,12,52],1): ws3.column_dimensions[get_column_letter(j)].width=w
ws3.sheet_properties.tabColor=AMBER

# TAB4 Activity Log
ws4=wb.create_sheet("Activity Log")
h4=["Date","Company","Contact Name","Activity Type","Sequence / Step","Outcome","Follow-Up Date","Notes"]
banner(ws4,len(h4),"Bridgepoint Consulting  |  Confirmed NetSuite Customers  -  Activity Log",h4)
for r in range(3,153):
    for j in range(1,len(h4)+1): ws4.cell(row=r,column=j,value="")
    zebra(ws4,r,len(h4))
for j,w in enumerate([12,24,22,16,18,18,14,40],1): ws4.column_dimensions[get_column_letter(j)].width=w
ws4.sheet_properties.tabColor=BROWN

# TAB5 Sequences
ws5=wb.create_sheet("Outreach Sequences")
h5=["Company","Contact First","Contact Last","Job Title","Sequence Name","Step #","Channel","Day","Subject Line","Message Body"]
banner(ws5,len(h5),"Bridgepoint Consulting  |  Confirmed NetSuite Customers  -  Outreach Sequences (Optimization)",h5)
SEQS={
"A":[
 (1,"Email",1,"Getting More from NetSuite Across {company} Entities","You already run NetSuite, so this is not a pitch to replace anything. The teams I work with at acquisitive companies tell me the same thing: NetSuite is in place, but every new acquisition still means a manual scramble to map another chart of accounts, reconcile intercompany, and pull a consolidated number. The platform can do far more of that automatically than most roll ups have configured. Bridgepoint helps companies like {company} tune NetSuite so new entities onboard in days and consolidation runs itself. Worth a short conversation on how integration is going on your side?"),
 (2,"LinkedIn",3,"Connection request","Saw {company} runs NetSuite. Most acquisitive teams we work with had it in place but were still consolidating new entities by hand. Curious how entity onboarding feels on your end. Open to connecting."),
 (3,"Email",7,"Faster Entity Onboarding for {company}","Following up with a specific angle. When a NetSuite instance was configured for one company and then asked to carry a dozen acquisitions, intercompany and eliminations usually get bolted on rather than built in. That is where the close slows down. We tune NetSuite for acquisitive companies so consolidation, intercompany, and entity onboarding are native, not manual. If integration speed or close time is a topic at {company}, I would value fifteen minutes."),
 (4,"Call",10,"Voicemail script","Hi {first}, this is [Rep] with Bridgepoint Consulting. You already run NetSuite, and I work with acquisitive companies on getting more out of it, specifically multi entity consolidation and clean intercompany as you integrate acquisitions. I sent a couple of notes and wanted to put a voice to them. If entity onboarding or the close is on your plate, fifteen minutes would be worth it. Reach me at [phone]. Thanks {first}."),
 (5,"Email",15,"Last Note for {company}","I will give your inbox a rest. One idea to keep: most roll ups on NetSuite are using a fraction of what it can do for consolidation, and closing that gap is usually weeks of work, not a re implementation. If tightening multi entity close becomes a priority at {company}, I am glad to show what good looks like. Wishing you a clean close this period."),
],
"B":[
 (1,"Email",1,"Tightening the NetSuite Close at {company}","Since {company} already runs NetSuite, this is about getting more from it rather than replacing it. The finance leaders I talk with tell me the same thing: the system is in place, but the close still leans on spreadsheets, manual reconciliations, and reports that get rebuilt every period. Most of that can be automated inside NetSuite with the right configuration. Bridgepoint helps teams like yours turn month end into a shorter, cleaner process and build reporting that refreshes itself. Open to a short conversation on where your close stands today?"),
 (2,"LinkedIn",3,"Connection request","Saw {company} runs NetSuite. Most finance teams we work with had it in place but were still carrying the close on spreadsheets. Curious how long month end runs for you. Open to connecting."),
 (3,"Email",7,"Reporting That Refreshes Itself at {company}","A specific angle from my last note. Teams that tune NetSuite well stop rebuilding board and management reports by hand and let saved searches and dashboards carry it, which usually takes real days out of the close. For a regulated or investor backed business that is risk reduction as much as convenience. If a faster, cleaner close is on your agenda, I would value fifteen minutes."),
 (4,"Call",10,"Voicemail script","Hi {first}, this is [Rep] with Bridgepoint Consulting. You already run NetSuite, and I help finance teams get more from it, specifically automating the close and building reporting that does not need rebuilding every month. I sent you a couple of notes and wanted to connect. If shortening month end is a focus, I would welcome a short call at [phone]. Thanks {first}."),
 (5,"Email",15,"Wrapping Up with {company}","I will stop crowding your inbox. One thought: most teams on NetSuite are leaving close automation and reporting capability on the table, and closing that gap is configuration work, not a rebuild. If tightening the close becomes a priority at {company}, I am happy to show what peers have done. Either way, wishing you a smooth quarter close."),
],
"C":[
 (1,"Email",1,"Project and WIP Visibility Inside {company} NetSuite","Since {company} already runs NetSuite, this is about getting more from it, not replacing it. The construction and engineering finance teams I work with tell me the same thing: NetSuite runs the GL, but WIP, percent complete, and job costing still live in spreadsheets alongside it. The platform can carry that natively with the right setup, so the field and finance finally share one set of numbers. Bridgepoint helps firms like yours get project accounting running inside NetSuite. Worth a short conversation on how you handle WIP today?"),
 (2,"LinkedIn",3,"Connection request","Saw {company} runs NetSuite. Most contractor and AEC teams we work with had it for the GL but were still tracking WIP and job costing in spreadsheets. Curious how percent complete works on your side. Open to connecting."),
 (3,"Email",7,"One Source of Truth for {company} Job Costing","A specific angle from my last note. When NetSuite runs finance but project accounting sits outside it, month end becomes a reconciliation exercise and margin by project is always a step behind. Teams that bring WIP and percent complete into NetSuite usually take days out of the close and get a live view of job margin. If tightening WIP accuracy or close time is on your list, I would value fifteen minutes."),
 (4,"Call",10,"Voicemail script","Hi {first}, this is [Rep] with Bridgepoint Consulting. You already run NetSuite, and I work with construction and engineering finance teams on getting job costing and WIP reporting running inside it rather than in spreadsheets. I sent a couple of notes and wanted to connect. If project accuracy or the close is a focus, fifteen minutes at [phone] would be worth it. Thanks {first}."),
 (5,"Email",15,"Last Note for {company}","I will give your inbox a rest. One idea to keep: most contractors on NetSuite still run WIP outside the system, and bringing it in is configuration work, not a re implementation. If that becomes a priority at {company}, I am glad to show what good looks like. Wishing your team a strong quarter."),
],
"D":[
 (1,"Email",1,"Getting More from NetSuite for {company} Fund Reporting","Since {company} already runs NetSuite, this is about getting more from it rather than replacing anything. The nonprofit finance leaders I work with tell me the same thing: NetSuite is in place, but restricted fund tracking and grant reporting still spill into spreadsheets, and every funder wants a different format. The platform can carry fund accounting and program level reporting natively with the right configuration. Bridgepoint helps organizations like yours make grant and board reporting a matter of hours, not weeks. Worth a short conversation on how you handle restricted funds today?"),
 (2,"LinkedIn",3,"Connection request","Saw {company} runs NetSuite. Most nonprofit finance teams we work with had it in place but were still tracking restricted funds and grants in spreadsheets. Curious how program reporting works on your side. Open to connecting."),
 (3,"Email",7,"Board Ready Numbers from {company} NetSuite","A specific angle from my last note. Nonprofits that tune NetSuite well stop rebuilding grant and program reports by hand and let the system produce them on demand, which means faster board packages and cleaner audits. For a grant funded organization that is real time back to the mission. If grant compliance or reporting speed is on your list, I would value fifteen minutes."),
 (4,"Call",10,"Voicemail script","Hi {first}, this is [Rep] with Bridgepoint Consulting. You already run NetSuite, and I work with nonprofit finance teams on getting fund accounting and grant reporting running cleanly inside it. I sent a couple of notes and wanted to connect. If simplifying grant compliance or board reporting is a focus for {company}, fifteen minutes at [phone] would be well spent. Thanks {first}."),
 (5,"Email",15,"One Last Note for {company}","I will give your inbox a break. One thought: most nonprofits on NetSuite are not using its fund accounting and reporting depth fully, and closing that gap is configuration, not a rebuild. If it becomes a priority for {company}, I am glad to share how peer organizations set it up. Wishing your team well this season."),
],
}
CHC={"Email":NAVY,"LinkedIn":LINKEDIN,"Call":GREEN}
r=3
for c in C:
    coid,fn,ln,title=c[0],c[1],c[2],c[3]; a=acct[coid]; seq=a[12]; company=a[1]
    for (step,ch,day,subj,body) in SEQS[seq]:
        vals=[company,fn,ln,title,SEQ_NAME[seq],step,ch,day,subj.replace("{company}",company),body.replace("{company}",company).replace("{first}",fn)]
        for j,v in enumerate(vals,1): ws5.cell(row=r,column=j,value=v)
        zebra(ws5,r,len(h5))
        cc=ws5.cell(row=r,column=7); cc.fill=PatternFill("solid",fgColor=CHC[ch]); cc.font=Font(name=ARIAL,size=9,bold=True,color=WHITE); cc.alignment=Alignment(horizontal="center",vertical="center")
        ws5.cell(row=r,column=10).alignment=Alignment(vertical="top",wrap_text=True); ws5.row_dimensions[r].height=82
        r+=1
for j,w in enumerate([22,14,14,30,30,7,10,6,34,120],1): ws5.column_dimensions[get_column_letter(j)].width=w
ws5.sheet_properties.tabColor=TEAL

import os
out="/mnt/user-data/outputs/Michael_McNeice_NetSuite_CUSTOMERS_Tracker.xlsx"
os.makedirs(os.path.dirname(out),exist_ok=True)
wb.save(out); wb.save("/home/user/BPC-Lead-Finder/output/Michael_McNeice_NetSuite_CUSTOMERS_Tracker.xlsx")
print("SAVED",out); print("Accounts",len(A),"Contacts",len(C),"emails",sum(1 for c in C if c[5]))
