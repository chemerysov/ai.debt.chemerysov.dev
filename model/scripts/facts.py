"""What the filings, the fund files and the rate tables say, with sources. Money in $m, rates in %."""
import datetime as dt
D = dt.date
VAL = D(2026, 12, 21)
SEC = 'https://www.sec.gov/Archives/edgar/data/'
FUND = 'State Street, daily holdings of its bond funds, 21 December 2026 (market value divided by par value)'

PAR = [(0.5, 4.65), (1, 4.76), (2, 4.86), (3, 4.86), (5, 4.86), (7, 4.93), (10, 5.02), (20, 5.44), (30, 5.41)]
PAR_SRC = 'US Department of the Treasury, daily par yield curve rates, 21 December 2026'
INDEX = {'BB': 2.17, 'B': 4.09}
B_YIELD = 8.88
INDEX_SRC = 'ICE BofA US High Yield index option-adjusted spreads by rating, 18 December 2026, from FRED (Federal Reserve Bank of St. Louis)'

CREDIT = {
    'CoreWeave': [(9.25, D(2030, 6, 1), 86.769), (9.0, D(2031, 2, 1), 81.443), (9.75, D(2031, 10, 1), 81.266), (9.625, D(2032, 7, 15), 79.407)],
    'Oracle': [(4.45, D(2030, 9, 26), 88.983), (4.95, D(2031, 2, 4), 89.702), (2.875, D(2031, 3, 25), 81.894), (7.45, D(2031, 11, 4), 98.310)],
    'Meta': [(4.2, D(2030, 11, 15), 95.572), (4.55, D(2031, 5, 15), 96.061), (4.55, D(2031, 8, 15), 96.301), (5.85, D(2031, 11, 15), 100.445)],
    'Amazon': [(4.1, D(2030, 11, 20), 95.618), (4.25, D(2031, 3, 13), 95.392), (4.8, D(2031, 7, 9), 97.203)],
    'Google': [(4.1, D(2030, 11, 15), 95.814), (4.1, D(2031, 2, 15), 95.491), (4.875, D(2031, 8, 15), 97.960)]}

def ys(y0, vals): return {y0 + i: v for i, v in enumerate(vals)}
def grow(d, last, g):
    y = max(d)
    while y < last: d[y + 1] = round(d[y] * (1 + g), 1); y += 1
    return d

B = []
def bond(**k): B.append(k)

# cash: cash available for debt service by calendar year. repay: scheduled repayments. est: True where no company forecast is public.
bond(key='raylan', name='Raylan Finance', site='Hawesville, Kentucky', dev='TeraWulf', tenant='Anthropic', behind='Google', early='BB', mw=401,
     size=5250, coupon=10.25, issue=97.5, mat=D(2031, 12, 15), accr=D(2026, 12, 28), price=99.751, done=D(2028, 6, 30), lease=D(2048, 3, 31), dsra=275,
     cash=grow(ys(2027, [33, 515, 613, 630, 647]), 2047, .03), repay=ys(2028, [42, 33, 56, 81]), rent=731, noi=613, nyr=2029, signed='Jul 2026', est=False,
     pricenote=FUND + '. The notes were priced at 97.5 on 16 December 2026 and close on 28 December 2026; the funds hold them ahead of closing',
     status='Under construction; buildings due from the fourth quarter of 2027 to the second quarter of 2028',
     behindnote="Google backs the rent of each building only once its last data hall is delivered. Until then the lease rests on Anthropic, which has no rating of its own; the BB index stands in for it",
     cashnote='TeraWulf, financial summary filed 14 December 2026, to 2031; then 3% growth a year, the growth of rent in that table. Offers to buy notes back early are left out',
     repaynote='TeraWulf, the same table, mandatory repayments', leasenote='20-year leases, two 5-year extensions',
     src=[('Pricing', '1083301/000162828026079803/tectonic-exx991pressreleas.htm'), ('Financial summary', '1083301/000162828026078720/wulf_consolidatedfinanci.htm'), ('Google credit support', '1083301/000162828026069810/wulf-20261104.htm')])
bond(key='helios', name='Galaxy Helios II', site='Dickens County, Texas', dev='Galaxy Digital', tenant='CoreWeave', behind='CoreWeave', early='CoreWeave', mw=260,
     size=3507, coupon=9.875, issue=99.5, mat=D(2031, 8, 1), accr=D(2026, 7, 28), price=88.709, done=D(2028, 3, 31), lease=D(2043, 1, 31), dsra=219,
     cash=ys(2027, [120, 424, 516, 531, 547, 564, 580, 598, 616, 634, 653, 673, 693, 714, 735, 757, 64]), repay=ys(2028, [12, 140, 140, 140]), rent=565, noi=516, nyr=2029, signed='2025', est=False,
     status='Under construction; first rent targeted for the second quarter of 2027', behindnote="CoreWeave's own promise",
     cashnote='Galaxy Digital, investor presentation filed 22 July 2026', repaynote='Indenture: 4% of the original principal a year; the first part-year from the same presentation', leasenote='15-year lease, two 5-year extensions',
     src=[('Presentation', '1859392/000185939226000068/launch8-kexhibit99172226.htm'), ('Indenture', '1859392/000185939226000079/closing8-kxex41indenture.htm')])
bond(key='corz', name='Core Scientific Finance I', site='Five sites in Texas, Georgia, North Carolina and Oklahoma', dev='Core Scientific', tenant='CoreWeave', behind='CoreWeave', early='CoreWeave', mw=588.5,
     size=3300, coupon=7.75, issue=99.25, mat=D(2031, 5, 15), accr=D(2026, 11, 15), price=93.441, done=D(2027, 6, 30), lease=D(2038, 9, 30), dsra=238,
     cash={y: round(v * .825, 1) for y, v in ys(2027, [391, 516, 764, 801, 830, 859, 889, 920, 952, 986, 900, 389]).items()}, repay=ys(2029, [189.75, 379.5, 379.5]), rent=801, noi=660.8, nyr=2030, signed='2024-2025', est=True,
     status='485 of 590 MW delivered and billed at 30 September 2026', behindnote="CoreWeave's own promise; rent is paid into an account pledged to the notes",
     cashnote='Estimate: lease payments expected at 30 September 2026 (Core Scientific Form 10-Q), plus the $1.8bn of leases not yet started, times the middle of its 80-85% margin on this contract',
     repaynote='Core Scientific, Form 10-Q for September 2026, table of debt maturities', leasenote='12-year licences (7 years at Austin), two 5-year extensions; $100 a kW a month, rising 3.5% a year. Half of each payment is offset until building costs CoreWeave advanced are used up',
     src=[('Description of the sites', '1839341/000119312526165121/d149019dex992.htm'), ('Form 10-Q', '1839341/000183934126000030/core-20260930.htm'), ('Indenture', '1839341/000119312526208905/d47435dex41.htm')])
bond(key='wulf', name='WULF Compute', site='Barker, New York', dev='TeraWulf', tenant='Fluidstack', behind='Google', early='B', mw=438,
     size=3200, coupon=7.75, issue=100, mat=D(2030, 10, 15), accr=D(2026, 10, 15), price=101.532, done=D(2027, 3, 31), lease=D(2037, 1, 31), dsra=265,
     cash=grow(ys(2027, [560, 620]), 2036, .03), repay=ys(2027, [224.8, 296.7, 302.7, 300.0]), rent=None, noi=638.6, nyr=2029, signed='Aug 2025', est=True,
     status='102 of 438 MW operating; the last building targeted for the first quarter of 2027', behindnote='Google can pay the rent and take over the lease, or pay a termination fee ($3.2bn in all, falling over time), from the day each building is delivered',
     cashnote="Estimate: TeraWulf's average of $700m a year for the campus over its 10-year leases, with rent growing 3% a year. A 60 MW lease to Core42 is included",
     repaynote="TeraWulf, Form 10-Q for September 2026, table of debt maturities; the part of 2030 before maturity follows the indenture's schedule", leasenote='10-year leases, two 5-year extensions',
     src=[('Pricing', '1083301/000110465925100142/tm2528904d1_ex99-1.htm'), ('Third-quarter presentation', '1083301/000162828026071306/terawulfq32026investorpr.htm'), ('Form 10-Q', '1083301/000162828026071671/wulf-20260930.htm')])
bond(key='cc1', name='APLD ComputeCo', site='Ellendale, North Dakota (two buildings)', dev='Applied Digital', tenant='CoreWeave', behind='CoreWeave', early='CoreWeave', mw=250,
     size=2350, coupon=9.25, issue=97, mat=D(2030, 12, 15), accr=D(2026, 12, 15), price=102.226, done=D(2026, 11, 19), lease=D(2041, 4, 30), dsra=177,
     cash={y: 389 for y in range(2027, 2041)}, repay=ys(2027, [91.1, 182.1, 182.1, 182.1]), rent=441.6, noi=389, nyr=2029, signed='May 2025', est=True,
     status='Delivered; rent has started (Fitch, 19 November 2026)', behindnote='CoreWeave moved the leases into a subsidiary in March 2026 and guarantees them',
     cashnote="Estimate: $10.71bn of rent for the campus less $4.09bn for its third building, level over 15 years, times the company's 88% margin. The yearly growth of this rent is not public; level rent is the reading closest to Fitch's average coverage of 1.26x",
     repaynote='Indenture: 7.75% of the original principal a year from the fourth payment date', leasenote='15-year leases, three 5-year extensions',
     src=[('Pricing', '1144879/000149315225022506/ex99-1.htm'), ('Indenture', '1144879/000149315225024479/ex4-1.htm'), ('Company presentation', '1144879/000114487926000069/apldpresentation11232026.htm')])
bond(key='clsk', name='CSDC Finance I', site='Sandersville, Georgia', dev='CleanSpark', tenant='Meta', behind='Meta', early='Meta', mw=175,
     size=2276, coupon=7.875, issue=98.5, mat=D(2031, 10, 1), accr=D(2026, 9, 25), price=99.482, done=D(2028, 3, 31), lease=D(2047, 11, 30), dsra=105,
     cash=ys(2027, [5, 220, 254, 261, 269, 277, 286, 294, 303, 312, 321, 331, 341, 351, 362, 373, 384, 395, 407, 419, 395]), repay={2028: 17, 2029: 'rule', 2030: 'rule', 2031: 'rule'}, cover=1.275, rent=254, noi=254, nyr=2029, signed='Jul 2026', est=False,
     status='Under construction; first rent due 30 November 2027, completion in March 2028', behindnote='Meta guarantees the rent of its subsidiary',
     cashnote='CleanSpark, financial summary filed 17 September 2026; 2036-2039, not shown there, grow 3% a year', repaynote='Indenture: from completion, whatever leaves cash at 1.275 times interest and repayments; the part-year 2028 from the financial summary, at the final coupon', leasenote='20-year lease, two 5-year extensions',
     src=[('Financial summary', '827876/000119312526393758/clsk-ex99_1.htm'), ('Pricing', '827876/000119312526395727/clsk-ex99_1.htm'), ('Indenture', '827876/000119312526402944/clsk-ex4_1.htm')])
bond(key='cc2', name='APLD ComputeCo 2', site='Harwood, North Dakota', dev='Applied Digital', tenant='Oracle', behind='Oracle', early='Oracle', mw=200,
     size=2150, coupon=6.75, issue=98, mat=D(2031, 3, 15), accr=D(2026, 9, 15), price=91.669, done=D(2027, 3, 1), lease=D(2041, 11, 30), dsra=148,
     cash=ys(2027, [204, 243, 249, 256, 262, 269, 275, 282, 264, 268, 275, 305, 319, 327, 251]), repay=ys(2027, [61, 99, 108, 116, 124]), rent=281, noi=249, nyr=2029, signed='Oct 2025', est=False,
     status='First capacity due in the second half of 2026, all of it early in 2027', behindnote="Oracle's own promise",
     cashnote='Applied Digital, financial summary filed 2 March 2026', repaynote='Applied Digital, the same table; indenture: 4.25% a year, rising', leasenote='15-year leases, two 5-year extensions',
     src=[('Financial summary', '1144879/000149315226008549/ex99-1.htm'), ('Pricing', '1144879/000149315226008772/ex99-1.htm'), ('Indenture', '1144879/000149315226009538/ex4-1.htm')])
bond(key='bp', name='Black Pearl Compute', site='Wink, Texas', dev='Cipher Digital', tenant='Amazon', behind='Amazon', early='Amazon', mw=216,
     size=2000, coupon=6.125, issue=100, mat=D(2031, 2, 15), accr=D(2026, 8, 15), price=99.184, done=D(2027, 3, 31), lease=D(2041, 10, 31), dsra=140,
     cash=ys(2027, [283, 311, 320, 330, 340, 350, 358, 371, 382, 393, 405, 417, 430, 443, 340]), repay=ys(2027, [117, 140, 140, 140, 140]), rent=319, noi=320, nyr=2029, signed='Nov 2025', est=False,
     status='First capacity delivered in August 2026, two months early; the rest due by March 2027', behindnote='Amazon.com guarantees the rent of its subsidiary',
     cashnote='Cipher Digital, presentation filed 3 February 2026; 2036-2039, not shown there, grow 3% a year', repaynote='Cipher Digital, the same table; indenture: 7% a year', leasenote='15-year lease, three 5-year extensions',
     src=[('Presentation', '1819989/000095010326001480/dp240991_ex9901.htm'), ('Indenture', '1819989/000095010326001966/dp241421_ex0401.htm')])
bond(key='barber', name='Cipher Compute', site='Barber Lake, Texas', dev='Cipher Digital', tenant='Fluidstack', behind='Google', early='B', mw=207,
     size=1733, coupon=7.125, issue=100, mat=D(2030, 11, 15), accr=D(2026, 11, 15), price=100.853, done=D(2027, 3, 31), lease=D(2047, 1, 31), dsra=136,
     cash=grow(ys(2027, [290, 312]), 2046, .03), repay=ys(2027, [152.0, 155.7, 160.4, 165.2]), rent=None, noi=321.4, nyr=2029, signed='Sep 2025, extended Oct 2026', est=True,
     status='Data halls due from the fourth quarter of 2026 to the first quarter of 2027', behindnote='Google backs the rent once the building is delivered',
     cashnote="Estimate: Cipher Digital's average of $411m a year over the 20-year lease, with rent growing 3% a year and the last data halls starting in the first quarter of 2027",
     repaynote='Indenture schedule for $1.4bn, raised in proportion for the $333m of notes added in November 2025', leasenote='20-year lease after the extension of October 2026',
     src=[('Lease extension', '1819989/000119312526419743/d134900dex991.htm'), ('Business update', '1819989/000181998926000047/cipherdigital_businessup.htm'), ('Indenture', '1819989/000095010325014692/dp237330_0401.htm')])
bond(key='cc3', name='APLD ComputeCo 3', site='Ellendale, North Dakota (third building)', dev='Applied Digital', tenant='CoreWeave', behind='CoreWeave', early='CoreWeave', mw=150,
     size=1590, coupon=7.0, issue=100, mat=D(2031, 6, 15), accr=D(2026, 12, 15), price=91.464, done=D(2027, 6, 30), lease=D(2042, 7, 31), dsra=81,
     cash=ys(2027, [138, 199, 205, 211, 217, 224, 219, 226, 233, 252, 259, 267, 275, 283, 292, 149]), repay=ys(2027, [22, 51, 59, 67, 75]), rent=227, noi=205, nyr=2029, signed='Aug 2025', est=False,
     status='Under construction; first rent due 30 January 2027, all capacity in the first half of 2027', behindnote="CoreWeave's own promise",
     cashnote='Applied Digital, financial summary filed 9 June 2026', repaynote='Applied Digital, the same table; indenture: 2.7% a year, rising', leasenote='15-year lease, three 5-year extensions',
     src=[('Financial summary', '1144879/000149315226027857/ex99-2.htm'), ('Pricing', '1144879/000149315226027979/ex99-1.htm'), ('Indenture', '1144879/000149315226028899/ex4-1.htm')])
bond(key='cc4', name='APLD ComputeCo 4', site='Boyce, Louisiana', dev='Applied Digital', tenant='Meta', behind='Meta', early='Meta', mw=150,
     size=1489, coupon=8.5, issue=95.607, mat=D(2031, 12, 15), accr=D(2026, 12, 11), price=99.300, done=D(2027, 9, 30), lease=D(2042, 7, 31), dsra=78,
     cash=ys(2027, [79, 186, 191, 196, 201, 207, 212, 218, 214, 208, 215, 229, 249, 256, 262, 158]), repay=ys(2027, [10, 41, 48, 56, 63]), rent=215, noi=191, nyr=2029, signed='Apr 2026', est=False,
     status='Under construction; first rent due 1 June 2027. About $1bn stays in escrow until the state regulator approves the power contract; without approval by 30 June 2027 the notes are repaid at about 96', behindnote='The tenant is a subsidiary of Meta',
     cashnote='Applied Digital, financial summary filed 7 December 2026', repaynote='Applied Digital, the same table; indenture: 2.25% a year, rising', leasenote='15-year lease, three 5-year extensions',
     src=[('Financial summary', '1144879/000149315226055548/ex99-1.htm'), ('Pricing', '1144879/000149315226055870/ex99-1.htm'), ('Indenture', '1144879/000149315226056589/ex4-1.htm')])
bond(key='flash', name='Flash Compute', site='Abernathy, Texas', dev='Fluidstack', tenant='Fluidstack', behind='Google', early='B', mw=168,
     size=1300, coupon=7.25, issue=100, mat=D(2030, 12, 31), accr=D(2026, 6, 30), price=98.268, done=D(2027, 2, 28), lease=D(2051, 12, 31), dsra=90,
     cash=grow(ys(2027, [180, 189, 195, 201, 207]), 2051, .03), repay=ys(2027, [85.5, 87.6, 90.2, 92.9]), rent=272, noi=192, nyr=2029, signed='Oct 2025', est=False,
     status='Due by the end of 2026; no filing confirms that rent has started', behindnote='Google backs the rent once the building is delivered, for up to $1.3bn, falling over 10 years. Tenant and owner have been the same group since July 2026',
     cashnote='TeraWulf and Fluidstack, presentation filed 18 December 2025, after land rent and the operating fee; then 3% growth a year', repaynote='Indenture schedule, with rent from January 2027', leasenote='25-year lease that the tenant can cut to 20 or 15 years',
     src=[('Presentation', '1083301/000110465925122293/tm2533501d1_ex99d1.htm'), ('Indenture', '1083301/000110465925124839/tm2534384d1_ex4-1.htm')])
bond(key='sting', name='Stingray Compute', site='Andrews, Texas', dev='Cipher Digital', tenant='Amazon', behind='Amazon', early='Amazon', mw=70,
     size=810, coupon=6.0, issue=100, mat=D(2031, 6, 15), accr=D(2026, 12, 15), price=96.281, done=D(2027, 5, 1), lease=D(2042, 4, 30), dsra=45,
     cash=ys(2027, [74, 112, 116, 119, 123, 126, 130, 134, 138, 142, 146, 151, 155, 160, 165, 41]), repay=ys(2027, [27, 45, 51, 57, 64]), rent=115, noi=116, nyr=2029, signed='2026', est=False,
     status='Under construction; rent due from 1 April 2027', behindnote='Amazon.com guarantees the rent of its subsidiary',
     cashnote='Cipher Digital, presentation filed 8 June 2026', repaynote='Cipher Digital, the same table', leasenote='15-year lease, three 5-year extensions',
     src=[('Presentation', '1819989/000095010326008635/dp248110_ex9901.htm'), ('Indenture', '1819989/000095010326008994/dp248453_ex0401.htm')])


# ---------------------------------------------------------------- the wider picture (review of 23 December 2026)
# Each loan can be repaid early from the second anniversary of issue at par plus half the coupon, a year later at par plus a quarter, then at par (indentures, "Optional Redemption").
# What the companies behind the rent owe, $m, from their latest quarterly reports. leases_signed = leases signed but not yet started, undiscounted, which appear on no balance sheet.
BACKERS = {
    'CoreWeave': dict(at='30 September 2026', debt=46873, leases=19346, leases_signed=47400, cash=4122, cfo=None, capex=None, src='CoreWeave, Form 10-Q for September 2026',
                      note='Recourse debt $41.6bn and non-recourse debt $5.3bn; equity $4.0bn. Third-quarter revenue $3,661m, operating income $207m, net interest expense $846m'),
    'Oracle': dict(at='30 November 2026', debt=124927, leases=53003, leases_signed=263000, cash=None, cfo=29510, capex=59324, months=6, src='Oracle, Form 10-Q for November 2026',
                   note='Non-current borrowings only; contracts signed with customers but not yet billed (remaining performance obligations) $638bn'),
    'Meta': dict(at='30 September 2026', debt=80922, leases=None, leases_signed=355730, cash=None, cfo=96873, capex=83055, months=9, src='Meta Platforms, Form 10-Q for September 2026', note='Long-term debt'),
    'Google': dict(at='30 September 2026', debt=125102, leases=24213, leases_signed=130500, cash=None, cfo=127149, capex=131953, months=9, src='Alphabet, Form 10-Q for September 2026', note='Long-term debt'),
    'Amazon': dict(at='30 September 2026', debt=173125, leases=None, leases_signed=164922, cash=None, cfo=168300, capex=215192, months=12, src='Amazon.com, Form 10-Q for September 2026', note='Long-term debt; cash flow and capital expenditure for the twelve months'),
}
# The developers, $m: debt of the whole group (the notes valued here included), cash, equity.
DEVELOPERS = {
    'TeraWulf': dict(at='30 September 2026', debt=5232, cash=1602, equity=None, note='Of which $2.5bn convertible notes of the parent, which also guarantees completion at Barker and Hawesville'),
    'Cipher Digital': dict(at='30 September 2026', debt=5560, cash=656, equity=600, note=''),
    'Applied Digital': dict(at='31 August 2026', debt=6264, cash=2950, equity=1602, note='Before APLD ComputeCo 4'),
    'Core Scientific': dict(at='30 September 2026', debt=4302, cash=804, equity=-1092, note='Left Chapter 11 in January 2024'),
    'Galaxy Digital': dict(at='30 September 2026', debt=6748, cash=1325, equity=1914, note=''),
    'CleanSpark': dict(at='30 September 2026', debt=4081, cash=205, equity=786, note=''),
}
# Loans of the same kind that are rated investment grade and repaid in full from rent: the same promise without the balloon.
HUT8 = [dict(name='Hut 8 DC (River Bend, Louisiana)', size=3250, coupon=6.192, mat=D(2042, 11, 15), priced=D(2026, 4, 28), mw=245, note='Fully repaid from rent by 2042; rated investment grade'),
        dict(name='Beacon Point DC (Nueces County, Texas)', size=4250, coupon=6.129, mat=D(2042, 11, 30), priced=D(2026, 6, 5), mw=352, note='Tenant rated AA- or higher; fully repaid from rent by 2042')]

# Terms added in the review. call: first date the issuer may repay early at par plus half the coupon (indentures, "Optional Redemption"); a year later the premium halves, then it is par.
# ispread: spread at issue over the 5-year Treasury, basis points. rating: of the notes, where a public source gives it.
AMC = 'American Compute, "High Yield Data Center Bonds", 19 December 2026'
EXTRA = {
    'raylan': dict(call=D(2028, 12, 15), priced='Dec 2026', ispread=618, rating='', callnote='not yet filed; assumed to follow the other twelve'),
    'helios': dict(call=D(2028, 8, 1), priced='Jul 2026', ispread=541, rating='BB- (S&P, Fitch)'),
    'corz': dict(call=D(2028, 5, 15), priced='Apr 2026', ispread=402, rating='BB- (Fitch)', fitx=3.9,
                 fitnote="CoreWeave paid for the equipment inside these buildings and owns it until its licences end (Core Scientific, description of the sites, 21 April 2026). Of the $5.5bn the sites cost, the owner pays for $1.5m per MW; the rest is about $7.8m per MW, and a new tenant is assumed to buy it from CoreWeave's creditors for half"),
    'wulf': dict(call=D(2027, 10, 15), priced='Oct 2025', ispread=420, rating='Ba2 (Moody\'s)'),
    'cc1': dict(call=D(2027, 12, 15), priced='Nov 2025', ispread=634, rating=''),
    'clsk': dict(call=D(2028, 10, 1), priced='Sep 2026', ispread=338, rating=''),
    'cc2': dict(call=D(2028, 3, 15), priced='Mar 2026', ispread=356, rating='BB category (Fitch)'),
    'bp': dict(call=D(2028, 2, 15), priced='Feb 2026', ispread=229, rating='Ba2 (Moody\'s), BB- (Fitch)'),
    'barber': dict(call=D(2027, 11, 15), priced='Nov 2025', ispread=341, rating='BB- (Fitch)'),
    'cc3': dict(call=D(2028, 6, 15), priced='Jun 2026', ispread=284, rating='BB- (Fitch)'),
    'cc4': dict(call=D(2028, 12, 15), priced='Dec 2026', ispread=478, rating='', ispreadnote='own arithmetic: yield at the issue price of 95.607 less the 5-year Treasury yield of 8 December 2026'),
    'flash': dict(call=D(2027, 12, 31), priced='Dec 2025', ispread=None, rating=''),
    'sting': dict(call=D(2028, 6, 15), priced='Jun 2026', ispread=188, rating=''),
}
for b in B: b.update(EXTRA[b['key']])

CREDIT['Nvidia'] = [(4.5, D(2031, 6, 15), 95.542), (2.0, D(2031, 6, 15), 85.802)]

# Loans of the same kind whose issuers are private: the funds price them, but no contract or forecast is public, so they are priced and not valued.
ALSO = [
    dict(name='Meridian Arc HoldCo', size=5700, coupon=6.25, mat=D(2031, 4, 30), price=91.099, mw=430, tenant='Fluidstack', behind='Google', dev='Next Frontier and Fluidstack',
         note='New Lebanon, Indiana. Leased to Fluidstack for 15 years, the lease guaranteed by Google. Sold at par in April 2026, the largest loan of the kind; Fitch rated it BB and put debt at about 92% of cost',
         src='PitchBook, 17 April 2026; Latham & Watkins, April 2026'),
    dict(name='PR RNO Property Owner 1', size=4585, coupon=6.5, mat=D(2031, 5, 1), price=81.733, mw=200, tenant='Nvidia', behind='Nvidia', dev='Fleet Data Centers (Tract Capital)',
         note='Peru Ridge, Storey County, Nevada. Leased to Nvidia for 16.4 years at a rent of 9.5% of what the campus costs to build. Sold before building permits or a long-term power contract; a ruling on the power supply is due from Nevada\'s utilities commission by 31 December 2026',
         src='Cahill, 1 May 2026; Measured AI, 21 December 2026'),
    dict(name='SV RNO Property Owner 1', size=3800, coupon=5.875, mat=D(2031, 3, 1), price=81.297, mw=200, tenant='Nvidia', behind='Nvidia', dev='Fleet Data Centers (Tract Capital)',
         note='South Valley, Storey County, Nevada. The sister campus of Peru Ridge, on the same terms',
         src='Cahill, 24 February 2026; Measured AI, 21 December 2026'),
    dict(name='Zenith Arc', size=2250, coupon=8.875, mat=D(2031, 8, 31), price=86.884, mw=None, tenant='Jane Street', behind=None, dev='',
         note='Oklahoma; reported to be leased to the trading firm Jane Street, which has no bonds in these funds', src='press reports'),
    dict(name='Edged Compute', size=1300, coupon=7.5, mat=D(2031, 4, 30), price=84.826, mw=114, tenant='CoreWeave and Alibaba Cloud', behind='CoreWeave', dev='Edged',
         note='Aurora, Illinois and Atlanta, Georgia; leased to CoreWeave (72 MW) and Alibaba Cloud (42 MW)', src='Bloomberg, 20 April 2026'),
    dict(name='Yondr JK 1', size=715, coupon=6.875, mat=D(2031, 6, 30), price=85.607, mw=48, tenant='not named', behind=None, dev='Yondr and JK Land Holdings',
         note='Loudoun County, Virginia; one 48 MW building', src='DatacenterDynamics, 25 June 2026'),
]
# Investment-grade bonds on single leased campuses: the same promise, repaid in full from rent over 10 to 23 years. spread: over the 10-year Treasury on the pricing date, basis points.
IG = [
    dict(name='Beignet Investor (Hyperion, Louisiana)', tenant='Meta', size=27300, coupon=6.581, due=2049, rating='A+ (S&P)', priced='Oct 2025', spread=None),
    dict(name='Sopaipilla Investor (El Paso, Texas)', tenant='Meta', size=12500, coupon=7.5, due=2048, rating='A+ (S&P), AA- (Fitch)', priced='Jul 2026', spread=None),
    dict(name='RD Michigan Property Owner I', tenant='Oracle', size=14000, coupon=7.5, due=2045, rating='BBB (KBRA)', priced='Apr 2026', spread=None),
    dict(name='QTS Fayetteville I (Georgia)', tenant='Microsoft', size=4600, coupon=5.7, due=2036, rating='Baa2 (Moody\'s)', priced='', spread=None),
    dict(name='Beacon Point DC (Texas)', tenant='not named, rated AA- or higher', size=4250, coupon=6.129, due=2042, rating='Baa2 (Moody\'s)', priced='Jun 2026', spread=158),
    dict(name='Hut 8 DC (River Bend, Louisiana)', tenant='Fluidstack, backed by Google', size=3250, coupon=6.192, due=2042, rating='BBB- (S&P, Fitch)', priced='Apr 2026', spread=183),
]
IG_SRC = 'American Compute, "Why Data Center Bonds Fell in 2026", 19 December 2026, from issuers\' releases and Apollo, "2027 Data Center Outlook", December 2026; spreads: coupon less the 10-year Treasury yield on the pricing date'
# The market around the loans.
MARKET = dict(
    fed=(680000, 'Debt issued for advanced computing, January to October 2026', 'Federal Reserve count, as reported on 13 November 2026'),
    dcbonds=(80000, 'Bonds sold to pay for US data centers, 2026 to mid-October', 'Forbes analysis of FactSet data, as reported on 22 October 2026'),
    dcjunk=(37000, 'Of which rated below investment grade (16 projects)', 'the same analysis; $8.6bn of $36bn in 2025'),
    anthropic=(900900, 'Anthropic: purchase commitments and leases, mostly for computing, at 30 September 2026', 'Anthropic, amended Form S-1, 17 November 2026; $70.7bn of it falls due within twelve months, against $131.8bn of cash and $33.2bn of revenue in the first nine months of 2026'),
    basket=((270, 'June 2026'), (580, 'mid-December 2026'), 'Spread of a Bank of America basket of 24 high-yield data center bonds, basis points', 'Apollo, "2027 Data Center Outlook", December 2026, as read by American Compute'),
    hy=((260, '28 August 2026'), (371, '17 December 2026'), 'Spread of the ICE BofA US High Yield index, basis points', 'FRED'),
    cds=((881, 'December 2025'), (452, 'June 2026'), (1195, 'mid-October 2026'), 'Cost of insuring CoreWeave\'s debt for five years, basis points a year', 'The Next Web, 11 June 2026; Bloomberg, October 2026'),
    vol=(0.155, 'Yearly volatility of the yield of BB-rated bonds', 'Standard deviation of daily changes in the logarithm of the ICE BofA BB US High Yield effective yield, December 2023 to December 2026 (FRED), times the square root of 252'),
)

# ---------------------------------------------------------------- the safer form of the same loan (added 23 December 2026)
# Ordinary bonds of the tenants due in about ten years, the life of an investment-grade bond on a single campus.
CREDIT10 = {
    'Google': [(4.7, D(2035, 11, 15), 92.168), (4.8, D(2036, 2, 15), 93.04), (5.45, D(2036, 8, 15), 97.38)],
    'Meta': [(4.875, D(2035, 11, 15), 91.139), (5.25, D(2036, 5, 15), 93.021), (6.55, D(2036, 11, 15), 100.993)],
    'Microsoft': [(5.55, D(2036, 11, 3), 99.891)],
    'Oracle': [(5.7, D(2036, 2, 4), 82.713), (3.85, D(2036, 7, 15), 70.249), (8.0, D(2037, 2, 4), 96.465)],
}
CHART = "read off Apollo's chart of Bloomberg prices (\"2027 Data Center Outlook\", 16 December 2026, slide 96) at its last point, about 15 December 2026, to about half a point"
def ramp(total, first, last, years=15, g=.03):
    """Yearly cash of a lease whose capacity starts in equal monthly parts from `first` to `last`, each part paying for `years` with rent rising g a year, scaled to `total` over the term."""
    n = (last.year - first.year) * 12 + last.month - first.month + 1; out = {}
    for k in range(n):
        for m in range(years * 12):
            i = first.month - 1 + k + m; y = first.year + i // 12
            out[y] = out.get(y, 0) + (1 + g) ** (m // 12)
    f = total / sum(out.values())
    return {y: round(v * f, 1) for y, v in sorted(out.items())}
_rb = [41429039, 44959857, 48409176, 52224919, 55962302, 60082862, 64128650, 68575233, 72951117, 77746332, 82475442, 87643387, 92750384, 98316746, 103827926, 109820080, 115763471, 122210593, 128616075, 135549254, 142448674, 149901037, 157328337, 165335180, 173326533, 181925462, 190519414, 199750491, 208988116, 17033911]
_bp = [39026381, 82899031, 88390915, 94576416, 100516855, 107180482, 113600729, 120775174, 127708539, 135428624, 142910600, 151213416, 159281822, 168206870, 176901999, 186491349, 195856127, 206154575, 216234728, 227289977, 238134210, 249997049, 261657240, 274381744, 286913138, 98272010]
def _dates(y, m, d, n): return [D(y + (m - 1 + 6 * i) // 12, (m - 1 + 6 * i) % 12 + 1, d) for i in range(n)]
SAFE = [
    dict(key='riverbend', name='Hut 8 DC (River Bend)', site='St. Francisville, Louisiana', dev='Hut 8', tenant='Fluidstack', behind='Google', early='Google', credit='Google', mw=245,
         size=3250, coupon=6.192, issue=100, mat=D(2042, 11, 15), accr=D(2026, 11, 15), price=92.1, done=D(2028, 5, 15), lease=D(2043, 5, 15), dsra=72, amort=True, call=None,
         inst=dict(zip(_dates(2028, 5, 15, 30), (x / 1e6 for x in _rb))), cash=ramp(6900, D(2027, 5, 1), D(2028, 4, 1)), noi=None, nyr=2029, signed='Dec 2025', est=True, rent=None,
         priced='Apr 2026', ispread=183, rating='BBB- (S&P, Fitch)',
         pricenote=CHART[0].upper() + CHART[1:] + '. Hut 8 put its fair value at $3.05bn, or 93.8, on 30 September 2026 (Form 10-Q)',
         status='Under construction; the first data hall is due in the second quarter of 2027 and the rest over the following year',
         behindnote='Google guarantees the lease, by a guarantee of the same date, for its first 15 years; it is taken as in force from the start',
         cashnote="Estimate: Hut 8's $6.9bn of cash after running costs over the 15-year lease, with rent rising 3% a year, spread over capacity that starts month by month from May 2027 to April 2028",
         repaynote='Indenture, section 14.02: thirty installments from May 2028 that repay the notes in full', leasenote='15-year lease, three 5-year extensions; the tenant pays the running costs',
         src=[('Pricing', '1964789/000110465926049810/tm2612880d1_ex99-1.htm'), ('Lease', 'https://canada.hut8.com/resources/press-releases/hut-8-signs-15-year-245-mw-ai-data-center-lease-at-river-bend-campus-with-total-contract-value-of-usd7-0-billion')]),
    dict(key='beacon', name='Beacon Point DC', site='Nueces County, Texas', dev='Hut 8', tenant='not named', behind='a company rated AA- or higher', early='a company rated AA- or higher', credit='Meta', mw=352,
         size=4250, coupon=6.129, issue=100, mat=D(2042, 11, 30), accr=D(2026, 11, 30), price=87.7, done=D(2028, 4, 30), lease=D(2043, 4, 30), dsra=85, amort=True, call=None,
         inst=dict(zip(_dates(2030, 5, 30, 26), (x / 1e6 for x in _bp))), cash=ramp(9800 * 6900 / 7000, D(2027, 8, 1), D(2028, 4, 1)), noi=None, nyr=2029, signed='Mar 2026', est=True, rent=None,
         priced='Jun 2026', ispread=158, rating="Baa2 (Moody's)",
         pricenote=CHART[0].upper() + CHART[1:] + '. Hut 8 put its fair value at $3.90bn, or 91.8, on 30 September 2026 (Form 10-Q)',
         status='Under construction; the first data hall is due in the third quarter of 2027. The reserve for interest runs to about April 2028, taken as the date of full delivery',
         behindnote="The tenant is not named; the notes say only that it is rated AA- or higher. Its chance of failing is taken as Meta's, the weakest company in this report that fits",
         cashnote="Estimate: the lease's $9.8bn of rent over 15 years, less running costs in the proportion of River Bend's, with rent rising 3% a year, spread over capacity that starts month by month from August 2027 to April 2028",
         repaynote='Indenture, section 14.02: twenty-six installments from May 2030 that repay the notes in full', leasenote='15-year lease, three 5-year extensions; the tenant pays the running costs',
         src=[('Closing', 'https://www.stocktitan.net/news/HUT/hut-8-closes-4-25-billion-of-investment-grade-senior-secured-notes-rne46xy1jowx.html')]),
]
for b in SAFE: b['noi'] = b['cash'][2029]; assert abs(sum(b['inst'].values()) - b['size']) < 1e-3, (b['key'], sum(b['inst'].values()))
# The four other investment-grade bonds: no contract is public, so they are priced and not valued. level: half-yearly level payments assumed to repay the bond, since the schedules are not public (None: repaid at maturity).
IGP = [
    dict(name='Beignet Investor (Hyperion, Louisiana)', tenant='Meta', credit='Meta', size=27300, coupon=6.581, mat=D(2049, 5, 30), price=91.2, level=40,
         note="Meta's leases run for four years at a time, with options to extend, and Meta guarantees part of the campus's value for the first 16 years if it does not renew. The press put the yield at about 7.55% at a price of 91"),
    dict(name='Sopaipilla Investor (El Paso, Texas)', tenant='Meta', credit='Meta', size=12500, coupon=7.5, mat=D(2048, 6, 30), price=97.8, level=37,
         note='Sold in July 2026 at a yield of about 7.5%; the coupon and the day of the final maturity are assumed. The lease starts in 2028'),
    dict(name='RD Michigan Property Owner I', tenant='Oracle', credit='Oracle', size=14000, coupon=7.5, mat=D(2045, 6, 30), price=81.9, level=31,
         note="Oracle guarantees the four leases. KBRA's rating case has rent covering debt payments 1.14 times on average. The day of the final maturity is assumed"),
    dict(name='QTS Fayetteville I (Georgia)', tenant='Microsoft', credit='Microsoft', size=4600, coupon=5.7, mat=D(2036, 4, 30), price=88.0, level=None,
         note='Ten-year notes of April 2026; taken as repaid at maturity, on an assumed day'),
]
IGP_SRC = 'Prices: ' + CHART + '. Terms: American Compute, "Why Data Center Bonds Fell in 2026", 19 December 2026'
for x in IG:
    x['price'] = {'Beignet': 91.2, 'Sopaipilla': 97.8, 'RD Michigan': 81.9, 'QTS': 88.0, 'Beacon': 87.7, 'Hut 8': 92.1}[next(k for k in ('Beignet', 'Sopaipilla', 'RD Michigan', 'QTS', 'Beacon', 'Hut 8') if x['name'].startswith(k))]
