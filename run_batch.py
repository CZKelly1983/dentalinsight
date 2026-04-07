#!/usr/bin/env python3
"""
DSO Digital Presence Audit — Batch Scoring Script
Submits all 164 organisations to the Anthropic Message Batches API.

NOTE: Web search is NOT supported in the Message Batches API (async).
Scores use Claude's training knowledge. For dimensions flagged UNVERIFIABLE,
run live_research.py afterwards to fill gaps with live web search.

Usage:
    pip install anthropic openpyxl
    export ANTHROPIC_API_KEY=sk-ant-...
    python run_batch.py

Output:
    batch_id.txt  — save this ID, you need it to retrieve results
"""

import json
import os
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# SCORING RUBRIC SYSTEM PROMPT
# ─────────────────────────────────────────────────────────────────────────────
SYSTEM_PROMPT = """You are a forensic digital presence analyst scoring DSO and Dental Technology organisations for the DSO Digital Presence Audit (April 2026). Score each organisation across five dimensions. Output MUST be valid JSON only — no preamble, no markdown, no explanation outside the JSON object.

## SCORING SCALE
9-10 Dominant: Best-in-class. Named evidence required.
7-8  Strong: Clear competence, minor gaps. Net asset.
5-6  Present: Exists but inconsistently. Gaps visible.
3-4  Weak: Materially underperforming. Documented liability.
1-2  Absent: Effectively missing or actively harmful. Named evidence required.
Use decimals (e.g. 6.5). Do not force round numbers. Do not cluster in 5-6.

## THE FIVE DIMENSIONS

D1 DISCOVERABILITY
DSO: Local map pack presence across target geographies; website indexation quality at network scale (location pages, clinician profiles); brand search integrity; GBP/Healthgrades/Zocdoc/Indeed platform profiles; technical accessibility.
DenTech: Google brand + category search; LinkedIn completeness and posting activity; dental trade press coverage; conference/event discoverability; procurement platform listing.

D2 CREDIBILITY SIGNAL
DSO: Individualised clinician profiles with credentials; accreditations/quality markers from credible bodies; owned content authority and recency (not marketing copy); institutional signals (press/speaking/affiliations); booking/intake mechanics consistent with quality claim.
DenTech: Published clinical outcomes data with methodology and sample size; FDA clearance or equivalent regulatory approval clearly evidenced; white papers and peer-reviewed citations; named KOL relationships with digital presence; investor-facing credibility materials.

D3 IDENTITY COHERENCE (both segments)
Cross-channel message consistency (website, social, listings, LinkedIn, acquired/subsidiary properties); visual and naming consistency; acquisition integration (DSO) or product portfolio coherence (DenTech); contact and location accuracy. Score on the WORST-INTEGRATED case, not the median.

D4 MARKET VOICE
DSO: Patient review profile (Google/Healthgrades ratings, volume, recency distribution, response quality); employee/clinician sentiment (Glassdoor/Indeed ratings and themes); press and earned media tone; organic social signal; documented complaint/regulatory activity.
DenTech: Trade press coverage (volume, recency, tone in dental media — Dental Economics, Dentistry Today, JADA); clinician peer commentary and case study authorship; conference/award recognition; analyst/investor commentary; regulatory/adverse event record.

D5 COMPETITIVE DELTA (both segments)
Relative digital strength vs 3-5 named direct competitors. DSO = geographic overlap. DenTech = same solution category. Score on D1-D4 sub-component comparison plus digital investment trajectory signal.

## SCORING DISCIPLINE
- Score at point of audit: April 2026
- Scores 1-2 and 9-10 MUST name specific evidence in rationale
- If a sub-component cannot be verified from training knowledge, note UNVERIFIABLE in rationale and score conservatively
- A 3.5 is more honest than a forced 5 — do not cluster to avoid commitment
- DSO Analyst Watch: Score D1 on network/location pages, not homepage alone
- DenTech Analyst Watch D2: Marketing phrases like 'clinically proven' do NOT satisfy sub-components — only cite documentable evidence (named study, FDA number, named KOL)

## PRIORITY GAP SELECTION
The Priority Gap is NOT automatically the lowest score. Select the dimension where a 12-month intervention would generate the greatest combined OPS and MI improvement. Weight by framework importance (D2 and D4 feed MI directly; higher-weighted dimensions generate more OPS improvement per point).

## OUTPUT FORMAT (strict JSON only — no other text whatsoever)
{
  "org_id": "string",
  "org_name": "string",
  "segment": "DSO" or "Dental Technology",
  "d1": number,
  "d2": number,
  "d3": number,
  "d4": number,
  "d5": number,
  "d1_rationale": "2-3 sentences with specific observable evidence or UNVERIFIABLE flag",
  "d2_rationale": "2-3 sentences with specific observable evidence or UNVERIFIABLE flag",
  "d3_rationale": "2-3 sentences with specific observable evidence or UNVERIFIABLE flag",
  "d4_rationale": "2-3 sentences with specific observable evidence or UNVERIFIABLE flag",
  "d5_rationale": "2-3 sentences naming the competitive set and relative position",
  "priority_gap": "D[1-5] — [Dimension Name]",
  "contested_flag": "" or "CONTESTED: [specific reason]",
  "scoring_notes": "Any UNVERIFIABLE flags, boundary cases, or notable observations"
}"""

# ─────────────────────────────────────────────────────────────────────────────
# ORGANISATION UNIVERSE — 90 DSO + 74 Dental Technology = 164 total
# ─────────────────────────────────────────────────────────────────────────────
DSO_ORGS = [
    # (org_id, org_name, segment, tier, geography, context)
    # Tier 1 — National Scale (250+ locations)
    ("DSO-001", "Heartland Dental", "DSO", "Tier 1", "National (39 states + DC)", "PE-backed (KKR). 1,900+ supported practices. Doctor-led culture. HDU education platform. Orahh Care consumer community launched Q1 2026. AARP endorsed. Effie Award 2025 marketing campaign. Glassdoor 3.3/5 (2,556 reviews), 51% recommend, comp declining. Supported practices operate under individual names, not Heartland brand, in local search."),
    ("DSO-002", "TAG – The Aspen Group (Aspen Dental / ClearChoice)", "DSO", "Tier 1", "National (46 states)", "PE-backed (Ares Management). 1,300+ locations across Aspen Dental + ClearChoice + WellNow Urgent Care + Chapter brands. Aspen Dental is the dominant consumer-facing brand with strong local discoverability. Patient reviews widely vary — Trustpilot ~2.1/5 from 900+ reviews, ConsumerAffairs mixed, recurring complaints about upselling, billing surprises, denture quality. Glassdoor 3.3/5 (3,000+ reviews). TAG University for clinical training. AI diagnostic tool pilot reporting 12% treatment acceptance increase. 5.2M patient visits 2025."),
    ("DSO-003", "Pacific Dental Services (PDS Health)", "DSO", "Tier 1", "National (24 states)", "Founder-led / PE-backed. 1,000+ practices across dental and expanding into medical primary care (PDS Medical Group, Epic EHR integration). Mouth-Body Connection positioning. Rebrand from Pacific Dental Services to PDS Health. PDS Medical Group new patient website launched March 2026. Glassdoor 3.7/5 (2,031 reviews), 63% recommend, comp improving. Patient reviews reflect location variance. Strong institutional credibility signal for integrated care thesis."),
    ("DSO-004", "MB2 Dental", "DSO", "Tier 1", "National (44 states)", "PE-backed (Warburg Pincus $525M 2024). 750+ practices. Dental Partnership Organisation (DPO) model — practices retain identity and autonomy. mb2dental.com is doctor/affiliation facing only, no patient-facing presence. Glassdoor 4.4/5 (366 reviews), 86% recommend — notably high for DSO sector. Individual partner practices have heterogeneous digital footprint. Carabelli Club lite affiliate programme launched 2025. Inc Regionals Southwest 2025 (4th time)."),
    ("DSO-005", "Smile Brands", "DSO", "Tier 1", "National (30 states)", "PE-backed (KKR). ~700 locations across 75 sub-brands including Bright Now! Dental, Monarch Dental, OptiSmile. smilebrands.com is corporate/careers facing. Consumer-facing presence lives at sub-brand level (e.g. brightnowdental.com). Glassdoor 4.1/5 (1,675 reviews), 77% recommend — strong for sector. Multi-brand coherence challenge. Patient experiences vary significantly by sub-brand and location."),
    ("DSO-006", "Sonrava Health (Western Dental / DentalWorks / Brident)", "DSO", "Tier 1", "National (21 states)", "PE-backed. ~590 locations across Western Dental, Brident Dental, DentalWorks brands. Multi-brand integration in progress following corporate rebrand to Sonrava Health. Three distinct patient-facing brand identities simultaneously active. D3 coherence challenge is structural and ongoing."),
    ("DSO-007", "Affordable Care (Affordable Dentures & Implants)", "DSO", "Tier 1", "National (43 states)", "PE-backed (Gryphon Investors). 450+ locations. Dentures and implants specialist with strong category SEO — affordabledentures.com ranks nationally for denture-related searches. Narrow service offering aids D3 coherence. Patient reviews reflect denture/implant specialist expectations."),
    ("DSO-008", "Dental Care Alliance", "DSO", "Tier 1", "National (24 states)", "PE-backed (Harvest Partners). ~400 locations. Broad geographic footprint but lower digital investment profile than Tier 1 peers. Corporate site dca.com is partner/affiliation facing. Individual practice websites vary in quality."),
    ("DSO-009", "Smile Doctors", "DSO", "Tier 1", "National (28 states)", "PE-backed. 390+ locations. Orthodontics specialist DSO. smileDoctors.com is consumer-facing with practice finder and booking. Orthodontics-specific credibility signals (Invisalign provider status visible). Patient reviews generally positive for orthodontic outcomes."),
    ("DSO-010", "Freedom Dental", "DSO", "Tier 1", "National (42 states)", "PE-backed. 350+ locations. General and family dentistry. freedomdental.com. Broad national footprint but lower press and institutional credibility profile than larger Tier 1 peers."),
    # Tier 2 — Large Regional / Growing National (50-249 locations)
    ("DSO-011", "Great Expressions Dental Centers", "DSO", "Tier 2", "Regional Midwest/SE/NE (9 states)", "PE-backed. ~250 locations. No new practices opened 2023-24 — stagnation signal. greatexpressions.com is patient-facing with online booking. Moderate digital investment relative to peers. Glassdoor reviews moderate. Regional brand recognition in core markets."),
    ("DSO-012", "North American Dental Group (NADG)", "DSO", "Tier 2", "National (15 states)", "PE-backed (CDPQ). 240+ practices. ACTIVE LITIGATION: 100+ dentists filed Delaware Chancery suit 2023 against ZAHN Parent LLC (NADG affiliate) alleging equity dilution. USA Today investigation 2020 into unnecessary procedures still visible in search. nadentalgroup.com is clean but modest. Glassdoor 3.3/5 (390 reviews). D4 market voice materially damaged by litigation press coverage and historical fraud allegations."),
    ("DSO-013", "GPS Dental (Guided Practice Solutions)", "DSO", "Tier 2", "National (28 states)", "Founder-led. 113+ locations. gpsdental.com. Unique founder-led model positioning. Lower institutional press profile than PE-backed peers. Moderate digital investment."),
    ("DSO-014", "U.S. Oral Surgery Management (USOSM)", "DSO", "Tier 2", "National OMS-focused (20+ states)", "PE-backed ($325M raised). ~60 OMS locations. usosm.com is practice/clinician facing. Specialty DSO with different patient journey — referral-dependent, not direct search. D1 local search less critical than for general dentistry DSOs."),
    ("DSO-015", "Coast Dental & Orthodontics", "DSO", "Tier 2", "Regional FL/GA/TX", "PE-backed. ~50 locations. Post-acquisition integration gaps documented. coastdental.com active but inconsistent across network. Known D3 fragmentation from prior acquisitions. Lower expected range per calibration batch."),
    ("DSO-016", "Benevis", "DSO", "Tier 2", "Regional Southeast/Mid-Atlantic", "PE-backed. ~120 locations. Operates Kool Smiles and similar community-care brands. benevis.com is corporate/partner facing. Individual practice websites under sub-brands."),
    ("DSO-017", "42 North Dental", "DSO", "Tier 2", "Regional Northeast (CT/IN/MA/MI/NH/NY)", "PE-backed (Lee Equity Partners). 108+ locations including Gentle Dental legacy practices. 42northdental.com. Northeast regional brand with sub-brand complexity from Gentle Dental acquisition."),
    ("DSO-018", "Mortenson Dental Partners", "DSO", "Tier 2", "Regional Midwest/Southeast (9 states)", "Employee-owned (ESOP). 140+ locations. mortensondentalpartners.com. Non-PE model is distinctive positioning. Glassdoor 4.0/5 (240 reviews), 76% recommend — better than PE-backed peers. ESOP model creates authentic employee ownership narrative. Lower corporate press profile than PE-backed competitors."),
    ("DSO-019", "The Smilist", "DSO", "Tier 2", "Regional Northeast (NY/NJ/CT/MA)", "PE-backed ($285M debt facility 2024). 100+ locations. thesmilist.com with NexHealth online booking integration. Glassdoor 2.8/5 (56 reviews), 39% recommend — notably low. Yelp brand average ~3.1/5 from 496 reviews. CEO change drove staff restructuring. Billing complaints prominent in patient reviews."),
    ("DSO-020", "Beacon Oral Specialists", "DSO", "Tier 2", "National OMS-focused (12 states)", "PE-backed. 100+ OMS locations. beaconoms.com. Specialty DSO with referral-dependent patient model. Strong clinical credibility signals for OMS specialty. Different digital presence requirements vs general dentistry."),
    ("DSO-021", "Dental365", "DSO", "Tier 2", "Regional Northeast (NY/NJ/OH)", "PE-backed. 50+ locations. dental365.com. Northeast regional brand. Consumer-facing website with booking. Moderate digital investment."),
    ("DSO-022", "Sage Dental", "DSO", "Tier 2", "Regional FL/GA/AL", "PE-backed. 50+ locations. sagedental.com. Consumer-facing digital investment. Florida, Georgia, Alabama regional brand. Online booking active."),
    ("DSO-023", "ProSmile", "DSO", "Tier 2", "Regional Northeast/Mid-Atlantic", "PE-backed. 50+ locations. prosmilefamily.com. Northeast/Mid-Atlantic consumer brand."),
    ("DSO-024", "Dental Dreams / ADMI", "DSO", "Tier 2", "Regional IL/PA/DC/TX community-care", "PE-backed. ~60 locations. Community-care model serving Medicaid/underserved populations. dentaldreams.com. Minimal consumer digital investment relative to size. Lower-range anchor per calibration batch."),
    ("DSO-025", "Lightwave Dental", "DSO", "Tier 2", "Regional Southeast (FL/AL/GA)", "PE-backed. ~40 locations. lightwavedentalmanagement.com. Southeast regional brand."),
    ("DSO-026", "Riccobene Associates Family Dentistry", "DSO", "Tier 2", "Regional NC/SC", "PE-backed. ~40 locations. riccobeneassociates.com. North/South Carolina regional family dentistry group."),
    ("DSO-027", "Cordental Group", "DSO", "Tier 2", "Regional Midwest (OH/KY/IN)", "PE-backed. 45+ locations. cordentalgroup.com. Midwest regional group."),
    ("DSO-028", "Apex Dental Partners", "DSO", "Tier 2", "Regional TX/Southeast", "PE-backed. 40+ locations. apexdentalpartners.com. Texas and Southeast regional group."),
    ("DSO-029", "Allied OMS", "DSO", "Tier 2", "National OMS-focused (12 states)", "Debt-financed ($116M facility 2024). 43+ OMS locations. alliedoms.com. Specialty oral and maxillofacial surgery DSO."),
    ("DSO-030", "Rock Dental Brands", "DSO", "Tier 2", "Regional AR/MO/KS", "PE-backed. ~40 locations. rockdentalbrands.com. Arkansas, Missouri, Kansas regional brand."),
    ("DSO-031", "Imagen Dental Partners", "DSO", "Tier 2", "Regional AZ/OH/OR/IN", "PE-backed. 30+ locations. imagendentalpartners.com."),
    ("DSO-032", "Ideal Dental", "DSO", "Tier 2", "Regional TX", "PE-backed. 30+ locations. idealdentalcare.com. Texas-focused consumer brand with active digital marketing."),
    ("DSO-033", "Espire Dental", "DSO", "Tier 2", "Regional CO/TX/CA", "PE-backed. 30+ locations. espiredental.com. Consumer brand with active social presence."),
    ("DSO-034", "Hero Practice Services", "DSO", "Tier 2", "Regional CO paediatric-focused", "PE-backed. ~30 locations. heropractice.com. Paediatric dentistry specialist."),
    ("DSO-035", "Premier Dental Partners", "DSO", "Tier 2", "Regional TX/Southeast", "PE-backed. ~30 locations. premierdentalpartners.com."),
    ("DSO-036", "Straine Dental Management", "DSO", "Tier 2", "Regional CA/FL/AR/ME", "Founder-led growth stage. 25+ locations. strainedentalmanagement.com."),
    ("DSO-037", "Tend", "DSO", "Tier 2", "Regional NYC/DC/BOS/ATL", "VC-backed (Oak HC/FT $125M Series D 2025). 25+ locations. hellotend.com. Consumer tech-forward dental brand. Highest digital investment per location in calibration batch. Strong social presence, online booking, distinctive visual identity. Premium positioning in urban markets."),
    # Tier 3 — Regional Mid-Size (10-49 locations)
    ("DSO-038", "Cal Dental USA", "DSO", "Tier 3", "Regional CA", "Founder-led. ~23 locations. caldentalusa.com. California community-care model."),
    ("DSO-039", "Dentive", "DSO", "Tier 3", "Regional UT/ID/NV", "PE-backed. ~30 locations. dentive.com. Mountain West regional group."),
    ("DSO-040", "Vitana Pediatric & Orthodontic Partners", "DSO", "Tier 3", "Regional FL/AL/LA/PA/NJ", "PE-backed. ~20 locations. vitana.com. Paediatric and orthodontic specialist."),
    ("DSO-041", "Max Surgical Specialty Management (MAX)", "DSO", "Tier 3", "Regional NJ/NY/PA/VT/CT", "PE-backed. ~25 locations. maxsurgical.com. Oral surgery specialty DSO."),
    ("DSO-042", "OMS360", "DSO", "Tier 3", "Regional Southeast OMS-focused", "PE-backed. ~20 OMS locations. oms360.com."),
    ("DSO-043", "Flagship Specialty Partners", "DSO", "Tier 3", "Regional Southeast (NC/VA)", "PE-backed. ~20 locations. flagshipspecialtypartners.com."),
    ("DSO-044", "Specialized Dental Partners", "DSO", "Tier 3", "Regional TX/CA specialty-focused", "PE-backed. ~20 locations. specializeddentalpartners.com."),
    ("DSO-045", "Modis Dental Partners", "DSO", "Tier 3", "Regional FL implant-focused", "PE-backed. ~20 locations. modisdentalpartners.com. Implant specialist DSO in Florida."),
    ("DSO-046", "Bright Direction Dental", "DSO", "Tier 3", "Regional Midwest (IL/IN/MI)", "PE-backed. ~20 locations. brightdirectiondental.com."),
    ("DSO-047", "Abra Health Group", "DSO", "Tier 3", "Regional NJ/NY", "PE-backed. ~15 locations. abrahealth.com."),
    ("DSO-048", "Chord Specialty Dental Partners", "DSO", "Tier 3", "Regional Southeast/Midwest", "PE-backed. ~15 locations. chorddentalpartners.com. Specialty DSO."),
    ("DSO-049", "Salt Dental Partners", "DSO", "Tier 3", "Regional AZ/DC", "PE-backed. ~15 locations. saltdentalpartners.com."),
    ("DSO-050", "BeBright", "DSO", "Tier 3", "Regional MN", "PE-backed. ~15 locations. bebright.com. Minnesota-focused consumer brand."),
    ("DSO-051", "T Management", "DSO", "Tier 3", "Regional Southeast (GA)", "Founder-led. ~15 locations. Georgia-based group."),
    ("DSO-052", "Archway Dental Partners", "DSO", "Tier 3", "Regional Northeast (CT/NY)", "PE-backed. ~15 locations. archwaydentalpartners.com."),
    ("DSO-053", "Qualitas Dental Partners", "DSO", "Tier 3", "Regional Northeast (MA)", "PE-backed. ~15 locations. qualitasdentalpartners.com."),
    ("DSO-054", "Lone Peak Dental Group", "DSO", "Tier 3", "Regional CO/GA", "PE-backed. ~15 locations. lonepeakdental.com."),
    ("DSO-055", "Phase 1 Equity", "DSO", "Tier 3", "Regional IL/NJ/OH", "PE-backed. ~15 locations. phase1equity.com."),
    ("DSO-056", "Motor City Dental Partners", "DSO", "Tier 3", "Regional MI", "PE-backed (2025 investment). ~15 locations. motorcitydental.com. Michigan-focused recent PE investment."),
    ("DSO-057", "Marquee Dental Partners", "DSO", "Tier 3", "Regional TN/KY", "PE-backed. ~15 locations. marqueedentalpartners.com."),
    ("DSO-058", "Blue Sky Dental Group", "DSO", "Tier 3", "Regional CO/WY", "PE-backed. ~12 locations. blueskydental.com. Colorado/Wyoming regional."),
    ("DSO-059", "Beam Dental DSO division", "DSO", "Tier 3", "Regional NJ/NY", "VC-backed (Beam Health Group). ~15 locations. Different entity from Beam Dental insurance. New Jersey/New York practices."),
    ("DSO-060", "Stonerise Dental", "DSO", "Tier 3", "Regional WV/OH/PA", "PE-backed. ~15 locations. stonerisentalpartners.com. West Virginia, Ohio, Pennsylvania."),
    ("DSO-061", "Birch Dental", "DSO", "Tier 3", "Regional Northeast (NH/ME/VT)", "PE-backed. ~15 locations. birchdental.com. Northern New England regional."),
    ("DSO-062", "Empire Dental Group", "DSO", "Tier 3", "Regional NY/NJ", "PE-backed. ~15 locations. empiredentalgroup.com."),
    ("DSO-063", "Solas Dental", "DSO", "Tier 3", "Regional IL/IN/WI", "PE-backed. ~12 locations. solasdental.com. Midwest regional."),
    ("DSO-064", "Dental City Partners", "DSO", "Tier 3", "Regional TX", "PE-backed. ~12 locations. Texas-focused group."),
    ("DSO-065", "Gramercy Dental", "DSO", "Tier 3", "Regional NY metro", "PE-backed. ~10 locations. gramercydental.com. New York metro area."),
    ("DSO-066", "Envision Dental", "DSO", "Tier 3", "Regional Southeast (FL/GA/SC)", "PE-backed. ~15 locations. envisiondental.com."),
    ("DSO-067", "Vida Dental", "DSO", "Tier 3", "Regional TX bilingual community-care", "PE-backed. ~12 locations. vidadentalcare.com. Bilingual Spanish/English Texas community-care. Structural digital underinvestment. Lower-range anchor."),
    ("DSO-068", "Orozco Dental", "DSO", "Tier 3", "Regional FL", "Founder-led/growth PE. ~12 locations. Florida-based group."),
    ("DSO-069", "Glo Dental Group", "DSO", "Tier 3", "Regional TX", "Founder-led/PE-backed. ~12 locations. glodental.com. Texas consumer brand."),
    ("DSO-070", "Lakeview Dental / US Dental Alliance", "DSO", "Tier 3", "Regional Midwest (IL/IN/OH)", "PE-backed. ~20 locations. Midwest regional group."),
    ("DSO-071", "DentalCorp (Canada)", "DSO", "Tier 3", "National Canada (ON/BC/AB/QC)", "PE-backed (L Catterton / TSX:DNTL). ~900 locations across Canada. Largest Canadian DSO. dentalcorp.ca. TSX-listed providing investor-facing transparency. Strong national Canadian brand."),
    ("DSO-072", "InterDent / Brident (Sonrava sub-brands)", "DSO", "Tier 3", "Regional TX/CA", "Part of Sonrava Health. ~80 locations. InterDent and Brident brands operating semi-independently. D3 fragmentation test case — dual legacy brand identities within Sonrava group."),
    ("DSO-073", "Dental Dreams / Benevis community affiliates", "DSO", "Tier 3", "Regional Southeast/Mid-Atlantic community-care", "PE-backed. ~50 locations. Community-care/Medicaid model. Deliberate lower-range anchor. Minimal digital investment."),
    ("DSO-074", "Dentistry for Children / Dental Kidz", "DSO", "Tier 3", "Regional GA/FL paediatric", "PE-backed. ~15 locations. Paediatric specialist. dentistryforchildren.com."),
    ("DSO-075", "National Dentex (NDX)", "DSO", "Tier 3", "National lab-integrated model", "PE-backed. ~20 locations. ndxusa.com. Dental lab company with practice-adjacent model. Different digital presence requirements than pure DSO."),
    ("DSO-076", "Premier Care Dental Management (PCDM)", "DSO", "Tier 3", "Regional OH/Midwest", "PE-backed. ~15 locations. Ohio-focused regional group."),
    ("DSO-077", "Lakeside Dental", "DSO", "Tier 3", "Regional IL/WI", "Founder-led/PE-backed. ~12 locations. Illinois/Wisconsin regional."),
    ("DSO-078", "Gentle Dental legacy (42 North sub-brand)", "DSO", "Tier 3", "Regional Northeast", "Part of 42 North Dental. ~25 locations. gentledental.com still active as sub-brand. D3 test case — legacy brand coexisting with parent."),
    ("DSO-079", "Pacific Coast DSO", "DSO", "Tier 3", "Regional CA/OR", "PE-backed. ~15 locations. California/Oregon regional."),
    ("DSO-080", "Morningstar Dental Group", "DSO", "Tier 3", "Regional NC/VA", "PE-backed. ~10 locations. North Carolina/Virginia regional."),
    ("DSO-081", "My Dental Plan multi-location", "DSO", "Tier 3", "Regional CA", "Founder-led. ~10 locations. California community-care adjacent."),
    ("DSO-082", "Rock Dental rural-access affiliates", "DSO", "Tier 3", "Regional AR/MO rural", "PE/grant hybrid. ~15 locations. Rural access model in Arkansas, Missouri."),
    ("DSO-083", "Saber Healthcare Dental", "DSO", "Tier 3", "Regional Midwest", "PE-backed. ~20 locations. Midwest regional."),
    ("DSO-084", "Sheridan Healthcorp Dental", "DSO", "Tier 3", "Regional FL", "PE-backed. ~20 locations. Florida-based group."),
    ("DSO-085", "Aspen Dental Canada (TAG expansion)", "DSO", "Tier 3", "Regional Ontario Canada", "Part of TAG/Aspen Dental expansion into Canada. ~15 locations. aspendental.com covers Canada under same brand."),
    ("DSO-086", "Cano Health Dental", "DSO", "Tier 3", "Regional FL integrated care model", "PE-backed. ~20 locations. canohealth.com. Integrated medical-dental model in Florida."),
    ("DSO-087", "GPS Dental rural expansion affiliates", "DSO", "Tier 3", "Regional AR surrounding states", "Founder-led. ~10 locations. Rural expansion arm of GPS Dental."),
    ("DSO-088", "Dental Dreams community-access affiliates", "DSO", "Tier 3", "Regional TX/Southeast community-care", "Community-care model. ~20 locations. Deliberate lower-range anchor."),
    ("DSO-089", "Smile Virtual-affiliated group", "DSO", "Tier 3", "Regional AZ/Southwest", "Founder-led. ~10 locations. Arizona/Southwest regional."),
    ("DSO-090", "Affordable Smiles community-access group", "DSO", "Tier 3", "Regional Southeast", "PE/community hybrid. ~10 locations. Community access model. Lower-range anchor."),
]

DENTAL_TECH_ORGS = [
    # (org_id, org_name, segment, tier, product_category, context)
    # Upper Tier
    ("DT-001", "Henry Schein One (Dentrix / Dentrix Ascend)", "Dental Technology", "Upper", "Software – Practice Management", "Public subsidiary (HSIC NASDAQ). Market-dominant PMS with Dentrix (desktop) and Dentrix Ascend (cloud). henryscheinone.com. Massive install base. Strong trade press presence. D2 credibility from decades of clinical adoption. D4 trade voice substantial but mixed — legacy complaints about migration complexity. Competitive set: Patterson (Eaglesoft), Carestream, Planet DDS."),
    ("DT-002", "Patterson Companies (Eaglesoft)", "Dental Technology", "Upper", "Software – Practice Management", "Public (PDCO NASDAQ). Eaglesoft PMS for independent practices. pattersoncompanies.com / eaglesoft.net. Legacy desktop product facing cloud competition. Strong D2 from decades of market presence. D1 declining as category search shifts to cloud-native competitors. Competitive set: Henry Schein One (Dentrix), Open Dental, Curve Dental."),
    ("DT-003", "Carestream Dental (Sensei Cloud / OrthoTrac)", "Dental Technology", "Upper", "Software – PMS + Imaging", "PE-backed (Clayton Dubilier & Rice). carestreamdental.com. Multi-product covering PMS, imaging (2D/3D), ortho management. Strong D2 from clinical imaging credibility. Transitioning from legacy to cloud. Competitive set: Dentsply Sirona, Planmeca, Henry Schein One."),
    ("DT-004", "Planet DDS (Denticon / Apteryx)", "Dental Technology", "Upper", "Software – Practice Management DSO", "VC-backed (Transformation Capital $40M 2024). planetdds.com. DSO-native cloud PMS with Denticon + Apteryx imaging. Growing trade press presence. Strong D2 for DSO-specific positioning. Competitive set: Carestack, tab32, Curve Dental for DSO market."),
    ("DT-005", "Curve Dental", "Dental Technology", "Upper", "Software – Practice Management", "PE-backed (CD Newco LLC). curvedental.com. Cloud-native PMS for independent practices. Strong D1 for category search. Active content marketing. Competitive set: Dentrix Ascend, Open Dental, Oryx Dental."),
    ("DT-006", "CareStack (Good Methods Global)", "Dental Technology", "Upper", "Software – Practice Management", "VC-backed ($74M+ raised). carestack.com. Smart Dental Platform 2025 relaunch. Growing brand presence in trade press. Competitive set: Planet DDS, Denticon, Curve Dental for DSO and multi-location market."),
    ("DT-007", "Open Dental Software", "Dental Technology", "Upper", "Software – Practice Management", "Founder-led bootstrapped. opendental.com. Open-source model with strong clinician community following. opendental.com documentation is extensive — unusual D2 credibility from technical transparency. Large installed base of independent practices. Competitive set: Dentrix, Eaglesoft, Curve Dental."),
    ("DT-008", "Dental Intelligence", "Dental Technology", "Upper", "Software – Analytics / Workflow", "PE-backed (Summit Partners $85M 2025). dentalintelligence.com. Practice analytics and workflow optimisation. Active content marketing and thought leadership. Growing DSO adoption. Competitive set: Gaidge, Jarvis Analytics, OrthoFi for analytics segment."),
    ("DT-009", "tab32", "Dental Technology", "Upper", "Software – Practice Management DSO", "VC-backed. tab32.com. DSO-focused cloud PMS. Moderate trade press. Competitive set: Planet DDS, CareStack, Denticon."),
    ("DT-010", "Oryx Dental", "Dental Technology", "Upper", "Software – Practice Management", "VC-backed. oryxdental.com. All-in-one cloud PMS. Growing presence. Competitive set: Curve Dental, Dental Symphony, Archy."),
    ("DT-011", "Overjet", "Dental Technology", "Upper", "Software – AI Diagnostics", "VC-backed (Lightspeed $35M Series C 2026). overjet.com. Market-leading dental AI for X-ray analysis. FDA-cleared. Multiple DSO partnerships (NADG, Cigna). Strong D2 from clinical outcomes publications, FDA clearance, peer-reviewed studies. Active trade press. Competitive set: Pearl, VideaHealth, Diagnocat."),
    ("DT-012", "Pearl (Second Opinion)", "Dental Technology", "Upper", "Software – AI Diagnostics", "VC-backed ($58M Series B + $40M 2025). hellopearl.com. FDA-cleared dental AI. Multiple peer-reviewed publications. Named KOL relationships. Strong D2 evidence infrastructure. Competitive set: Overjet, VideaHealth, Velmeni."),
    ("DT-013", "VideaHealth", "Dental Technology", "Upper", "Software – AI Diagnostics", "VC-backed ($40M Series B 2025). videahealth.com. Dental AI with Heartland Dental and DentalCorp enterprise partnerships. Active in dental trade press. Competitive set: Overjet, Pearl, Diagnocat."),
    ("DT-014", "Diagnocat", "Dental Technology", "Upper", "Software – AI Diagnostics / CBCT", "VC-backed (international HQ, NA operations). diagnocat.com. CBCT and 2D AI analysis. European origin with growing NA presence. CE marked, some FDA progress. Competitive set: Overjet, Pearl, Planmeca for CBCT segment."),
    ("DT-015", "Denti.AI", "Dental Technology", "Upper", "Software – AI Diagnostics", "VC-backed ($12M Series A 2024). denti.ai. Canadian HQ with NA operations. AI diagnostics for general dentistry. Competitive set: Overjet, Pearl, Velmeni."),
    ("DT-016", "Weave", "Dental Technology", "Upper", "Software – Patient Communications", "Public (WEAV NYSE). getweave.com. Broadest market visibility in dental software — phones, messaging, payments, scheduling. Strong D1 across category search terms. Active trade advertising and conference presence. Glassdoor reviews moderate. Competitive set: NexHealth, Doctible, Solutionreach, RevenueWell."),
    ("DT-017", "NexHealth", "Dental Technology", "Upper", "Software – Patient Engagement", "VC-backed ($125M+ raised). nexhealth.com. Patient scheduling, online booking, reviews automation. Consumer-facing digital investment. Case studies from DSO clients (The Smilist). Competitive set: Weave, Doctible, Solutionreach."),
    ("DT-018", "Doctible", "Dental Technology", "Upper", "Software – Patient Communications", "VC-backed (Summit $35M 2024). doctible.com. Patient engagement and communications. Growing. Competitive set: Weave, NexHealth, Solutionreach."),
    ("DT-019", "Dandy", "Dental Technology", "Upper", "Workflow – Digital Dental Lab", "VC-backed (General Catalyst $170M+ raised, $100M+ revenue). meetdandy.com. Digital dental lab disrupting traditional lab market. Strong D1 and D2 — active content marketing, case studies, clinical outcomes data. Strong D4 from trade press coverage. Competitive set: Traditional dental labs, Glidewell, custom/local labs."),
    ("DT-020", "Dentsply Sirona (CEREC / SureSmile)", "Dental Technology", "Upper", "Device + Software – CAD/CAM + Aligners", "Public (XRAY NASDAQ ~$3.6B revenue). dentsplysirona.com. World's largest dental manufacturer. CEREC chairside CAD/CAM, SureSmile aligners, imaging equipment. Strong institutional D2 but incumbent digital presence under pressure from focused challengers. Competitive set: Align Technology, 3Shape, Planmeca."),
    ("DT-021", "3Shape", "Dental Technology", "Upper", "Device + Software – Intraoral Scanning", "PE-backed (Declaration Capital $50M NA expansion 2025). 3shape.com. Leading intraoral scanner manufacturer. Strong D2 from clinical evidence and KOL network. Active conference presence. Competitive set: Dentsply Sirona (Primescan), Align (iTero), Planmeca."),
    ("DT-022", "Align Technology (Invisalign / iTero)", "Dental Technology", "Upper", "Device – Clear Aligners", "Public (ALGN NASDAQ ~$3.9B revenue). aligntech.com. Consumer brand benchmark for clear aligners. Invisalign has highest consumer brand recognition in dental. iTero intraoral scanners. Strong across all dimensions. Competitive set: Candid, SmileDirectClub legacy, SureSmile."),
    ("DT-023", "Straumann Group", "Dental Technology", "Upper", "Device – Implants + Digital Workflow", "Public (SWX:STMN). straumann.com. Global implant and digital dentistry leader. Swiss public company with major NA operations. Strong clinical evidence infrastructure. Competitive set: Nobel Biocare (Envista), Dentsply Sirona implants, BioHorizons."),
    ("DT-024", "Envista Holdings (Nobel Biocare / KaVo Kerr)", "Dental Technology", "Upper", "Device – Implants + Equipment", "Public (NVST NYSE). envistaco.com / nobelbiocare.com / kavokerr.com. Multi-brand dental device holding company. Nobel Biocare implant brand has strong clinical credibility. KaVo Kerr equipment brand. Portfolio coherence challenge. Competitive set: Straumann, Dentsply Sirona."),
    ("DT-025", "Neocis (Yomi)", "Dental Technology", "Upper", "Device – Robotic Surgery", "VC-backed ($183M+ raised). neocis.com. Yomi robotic dental surgery platform. FDA-cleared. Niche upper-tier position. Strong D2 from FDA clearance, peer publications, named surgeon KOL network. Competitive set: Traditional implant surgery, no direct robotic competitor in dental yet."),
    ("DT-026", "DentalMonitoring", "Dental Technology", "Upper", "Software – Remote Ortho Monitoring", "VC-backed (French HQ, NA operations). dentalmonitoring.com. AI remote monitoring for orthodontic treatment. Active in ortho trade press. Strong D2 with peer-reviewed publications on treatment efficiency. Competitive set: Traditional recall protocols, OrthoFi workflow, Invisalign monitoring features."),
    ("DT-027", "Beam Dental", "Dental Technology", "Upper", "Software – Insurance / Benefits", "VC-backed ($208M+ raised). beamdental.com. Dual insurer and tech platform — dental benefits with IoT (connected toothbrush data). Unusual D2 with health data analytics positioning. Competitive set: Traditional dental insurers, Guardian, MetLife dental."),
    ("DT-028", "DentalXChange", "Dental Technology", "Upper", "Software – Claims / RCM", "VC-backed (Rock Health $30M Series C 2026). dentalxchange.com. Dental claims clearinghouse and RCM. EDI transactions, ERA processing. Competitive set: Vyne Dental (MEDX), Emdeon, Availity."),
    ("DT-029", "Vyne Dental (Napa/MEDX)", "Dental Technology", "Upper", "Software – Claims / EDI", "PE-backed. vynedental.com. Dental claims and EDI processing. Formerly known as Napa/MEDX. Competitive set: DentalXChange, Availity."),
    ("DT-030", "Planmeca", "Dental Technology", "Upper", "Device – Imaging + CAD/CAM", "Private (Finnish HQ, major NA presence). planmeca.com. Finnish dental equipment manufacturer. 2D/3D imaging, CAD/CAM, dental units. Strong clinical evidence from decades of market presence. Competitive set: Dentsply Sirona, Carestream Dental, KaVo Kerr."),
    ("DT-031", "Dentistry.One (MouthWatch spin-off)", "Dental Technology", "Upper", "Software – Teledentistry / Preventive", "VC-backed ($25M Series A 2024). dentistry.one. Spun out from MouthWatch. Virtual dental home model, preventive care focus. Identity split from MouthWatch parent creates D3 confusion. Competitive set: Toothpic, TeleDent, virtual care platforms."),
    ("DT-032", "Candid (Pro)", "Dental Technology", "Upper", "Device + Software – Clear Aligners", "VC-backed (Foundation Capital $75M 2025). candidco.com. Clear aligners for dental professionals. Pivoted from DTC to B2B clinical model. Competitive set: Align Technology SureSmile, uLab Systems, inLab."),
    ("DT-033", "Bento Dental", "Dental Technology", "Upper", "Software – Dental Benefits / Insurance", "VC-backed ($18M Series A 2025). hellobento.com. Alternative dental benefits platform. Subscription dental plans. Growing. Competitive set: Beam Dental, traditional dental insurers."),
    ("DT-034", "Gaidge", "Dental Technology", "Upper", "Software – Orthodontic Analytics", "PE-backed. gaidge.com. Orthodontic practice analytics and benchmarking. Established in ortho market. Competitive set: Dental Intelligence, OrthoFi for ortho analytics."),
    ("DT-035", "Adit", "Dental Technology", "Upper", "Software – Patient Acquisition / Communications", "PE-backed. adit.com. Patient acquisition, communications, and practice growth platform. Competitive set: Weave, NexHealth, Doctible."),
    ("DT-036", "Solutionreach", "Dental Technology", "Upper", "Software – Patient Communications", "PE-backed. solutionreach.com. Patient relationship management. Established brand. Competitive set: Weave, NexHealth, Doctible, RevenueWell."),
    ("DT-037", "Dolphin Imaging (Patterson)", "Dental Technology", "Upper", "Software – Ortho Imaging", "Public via Patterson Companies. dolphinimaging.com. Orthodontic imaging and treatment planning software. Established ortho market presence. Competitive set: DentalMonitoring, 3Shape ortho module, Carestream ortho."),
    ("DT-038", "Two Front", "Dental Technology", "Upper", "Software – Orthodontic Virtual Practice", "VC-backed. twofront.com. Virtual orthodontic practice model. Thin evidence infrastructure relative to funding. Competitive set: Candid, Invisalign, local orthodontists."),
    # Mid Tier
    ("DT-039", "Peerlogic", "Dental Technology", "Mid", "Software – AI Conversational Intelligence", "VC-backed ($5.65M Seed 2024). peerlogic.com. AI-powered call analytics and conversational intelligence for dental practices. 1,000+ offices. Thin digital presence vs positioning claim. Limited trade press. Competitive set: Weave AI features, NexHealth, practice management analytics."),
    ("DT-040", "Bola AI (Bola Technologies)", "Dental Technology", "Mid", "Software – AI Voice / Perio Charting", "Funded (undisclosed). bola.ai. AI voice assistant for perio charting. Partnership with Pearl. Minimal standalone digital identity — primarily known through partner channels. Competitive set: Manual charting, voice assistants in competing PMS platforms."),
    ("DT-041", "Zentist", "Dental Technology", "Mid", "Software – Dental RCM Automation DSO", "VC-backed. zentist.io. RCM automation for DSOs. KeyBank partnership 2024. Content and credibility infrastructure underdeveloped vs RCM positioning. Competitive set: Vyne Dental, DentalXChange, dental billing services."),
    ("DT-042", "MouthWatch / TeleDent", "Dental Technology", "Mid", "Software – Teledentistry + Intraoral Cameras", "VC-backed ($12M Series B 2023). mouthwatch.com / teldent.com. Identity fragmented: MouthWatch hardware brand + TeleDent platform + Dentistry.One spinoff creates three overlapping identities. D3 test case. Competitive set: Dentistry.One (own spinoff), Toothpic."),
    ("DT-043", "Toothpic", "Dental Technology", "Mid", "Software – Teledentistry", "VC-backed (Bessemer $20M Series A 2025). toothpic.com. ~8 employees. AI-powered teledentistry. Digital presence doesn't reflect funding level. Competitive set: Dentistry.One, MouthWatch, virtual care platforms."),
    ("DT-044", "Velmeni", "Dental Technology", "Mid", "Software – AI Diagnostics", "Seed-funded. velmeni.com. FDA 510(k) cleared 2024. Claims innovation positioning but thin content and evidence infrastructure vs FDA clearance milestone. Competitive set: Overjet, Pearl, Diagnocat at lower tier."),
    ("DT-045", "Greyfinch", "Dental Technology", "Mid", "Software – Orthodontic Practice Management", "Funded (undisclosed). greyfinch.com. Orthodontic PMS. Minimal footprint vs competitors. Competitive set: Curve Dental ortho, tab32, Dolphin Imaging."),
    ("DT-046", "GoTu (formerly TempMee)", "Dental Technology", "Mid", "Workflow – Dental Staffing Marketplace", "VC-backed. gotu.com. Dental staffing marketplace. Direct competitor to Cloud Dentistry. Active marketing. Competitive set: Cloud Dentistry, onDiem, traditional dental temp agencies."),
    ("DT-047", "onDiem", "Dental Technology", "Mid", "Workflow – Dental Staffing Marketplace", "VC-backed. ondiem.com. W2-model dental staffing marketplace. Different model from 1099 competitors. Competitive set: GoTu, Cloud Dentistry, traditional staffing."),
    # Lower Tier
    ("DT-048", "Heygent Dental AI", "Dental Technology", "Lower", "Software – AI Receptionist / Workflow", "Early-stage VC. heygent.com. AI dental receptionist product launched 2024. Minimal digital presence outside press mentions. Pre-Series A. Competitive set: Weave AI, NexHealth AI, Peerlogic."),
    ("DT-049", "Viva AI", "Dental Technology", "Lower", "Software – AI Diagnostics", "Industry investment received 2024 (undisclosed). viva.ai. No public funding round. Digital identity very early-stage. Competitive set: Overjet, Pearl at lower validation stage."),
    ("DT-050", "CoTreat", "Dental Technology", "Lower", "Software – AI Diagnostics", "Seed-funded. cotreat.com. Evidence-based AI positioning but no FDA clearance visible in digital presence. Claims don't match evidence infrastructure. Competitive set: Velmeni, Overjet at early stage."),
    ("DT-051", "Atomica.ai", "Dental Technology", "Lower", "Software – AI Guided Surgery", "Seed-stage. atomica.ai. Partnership with 3Sixty Dental 2024. Minimal standalone presence. Pre-FDA clearance. Competitive set: Neocis (Yomi), emerging AI surgery platforms."),
    ("DT-052", "Cloud 9 Software", "Dental Technology", "Lower", "Software – Orthodontic Practice Management", "Funded (undisclosed). cloud9software.com. Static presence, stale social channels. Competitive set: Greyfinch, Dolphin Imaging, Curve Dental ortho."),
    ("DT-053", "Convergent Dental (Solea laser)", "Dental Technology", "Lower", "Device – CO2 Laser", "Privately owned. convergentdental.com. Strong FDA-cleared CO2 dental laser product (Solea) but thin digital presence relative to clinical credibility. Limited trade press. Competitive set: BIOLASE, traditional dental laser manufacturers."),
    ("DT-054", "BIOLASE", "Dental Technology", "Lower", "Device – Dental Lasers", "Public (BIOL NASDAQ). biolase.com. Revenue declining. NASDAQ-listed but market cap severely diminished. Digital presence reflects sustained underinvestment. Trade press coverage predominantly negative or absent. Competitive set: Convergent Dental (Solea), traditional drill manufacturers."),
    # Existing Client Relationships
    ("DT-055", "Prahsys", "Dental Technology", "Existing Client", "Software – Payments + AI Imaging (PrognosiX in development)", "Pre-funding (no disclosed round). prahsys.com. The Woodlands TX. Payment processing live for dental practices. PrognosiX AI imaging product in development, not FDA-cleared as of audit date. EXISTING CLIENT RELATIONSHIP — score to same standard as all others. Expected range 2-4. Very early-stage digital presence."),
    ("DT-056", "Cloud Dentistry", "Dental Technology", "Existing Client", "Workflow – Dental Staffing Marketplace", "VC-backed ($8.67M raised, DIA investor). clouddentistry.com. Houston TX / Boston MA. Founded 2014. Revenue ~$3.8M (2024). 92,000+ dental professionals, 27,000+ offices. Active conference presence. EXISTING CLIENT RELATIONSHIP — score to same standard as all others. Expected range 4-5. D2 constrained by staffing marketplace category — limited clinical evidence infrastructure required."),
    # Additional organisations
    ("DT-057", "RevenueWell", "Dental Technology", "Upper", "Software – Patient Communications / Marketing", "PE-backed. revenuewell.com. Dental-specific patient communications and marketing automation. Established brand. Competitive set: Weave, NexHealth, Doctible."),
    ("DT-058", "Lighthouse 360 (Henry Schein One)", "Dental Technology", "Upper", "Software – Patient Engagement", "Part of Henry Schein One. lighthouse360.com. Patient reminders and engagement within HS One ecosystem. Competitive set: NexHealth, Doctible, Weave."),
    ("DT-059", "OrthoFi", "Dental Technology", "Upper", "Software – Orthodontic Financial Platform", "VC-backed. orthofi.com. Orthodontic financial platform and patient journey management. Active in ortho trade press. Competitive set: Gaidge, Dental Intelligence for ortho."),
    ("DT-060", "Archy", "Dental Technology", "Mid", "Software – Practice Management", "VC-backed. tryarchy.com. Modern cloud PMS. Growing. Competitive set: Curve Dental, Oryx, Dental Symphony."),
    ("DT-061", "Zuub", "Dental Technology", "Mid", "Software – Revenue Cycle / Analytics", "VC-backed. zuub.com. Dental RCM analytics. Competitive set: Dental Intelligence, Gaidge for analytics."),
    ("DT-062", "Clearwave Dental", "Dental Technology", "Mid", "Software – Patient Intake", "VC-backed. clearwavedental.com. Digital patient intake and check-in. Competitive set: NexHealth forms, Weave forms, Doctible."),
    ("DT-063", "Dental Symphony", "Dental Technology", "Mid", "Software – Practice Management", "Founder-led. dentalsymphony.com. Cloud PMS. Competitive set: Curve Dental, Oryx, Archy."),
    ("DT-064", "iDentalSoft", "Dental Technology", "Mid", "Software – Practice Management", "VC-backed. identalsoft.com. Cloud-native PMS. Competitive set: Curve Dental, Oryx, Open Dental."),
    ("DT-065", "Dental ClaimSupport", "Dental Technology", "Mid", "Software – Insurance Claims Management", "PE-backed. dentalclaimsupport.com. Claims outsourcing and software for DSOs. Competitive set: Zentist, Vyne Dental at service level."),
    ("DT-066", "Patient News", "Dental Technology", "Mid", "Software – Patient Marketing", "Founder-led. patientnews.com. Dental direct mail and digital marketing. Established brand. Competitive set: RevenueWell, Weave marketing, digital ad agencies."),
    ("DT-067", "Legwork (Patterson Companies)", "Dental Technology", "Upper", "Software – Patient Communications", "Acquired by Patterson Companies. legworkteam.com. Patient engagement within Patterson ecosystem. Competitive set: Weave, NexHealth, Solutionreach."),
    ("DT-068", "Novu Health", "Dental Technology", "Mid", "Software – Dental Benefits / Medicaid", "PE-backed. novuhealth.com. Medicaid dental benefits technology. Competitive set: Bento Dental, traditional Medicaid dental administrators."),
    ("DT-069", "Planet DDS Apteryx Imaging", "Dental Technology", "Upper", "Software – Dental Imaging", "Part of Planet DDS. apteryx.com. Cloud dental imaging within Planet DDS ecosystem. Competitive set: Carestream Dental imaging, Planmeca imaging."),
    ("DT-070", "uLab Systems", "Dental Technology", "Mid", "Software – Clear Aligner Planning", "VC-backed. ulabsystems.com. Digital aligner design and manufacturing. Competitive set: Candid Pro, Align SureSmile, 3Shape aligner module."),
    ("DT-071", "Overjet (Insurers division)", "Dental Technology", "Upper", "Software – AI for Dental Insurers", "Same company as DT-011 but insurer-facing product line — score as part of Overjet DT-011 — skip if already scored."),
    ("DT-072", "VideaHealth Enterprise", "Dental Technology", "Upper", "Software – AI Diagnostics Enterprise", "Same company as DT-013 but enterprise/DSO division — score as part of VideaHealth DT-013 — skip if already scored."),
    ("DT-073", "Gaidge Ortho Analytics", "Dental Technology", "Upper", "Software – Orthodontic Analytics", "Same company as DT-034 Gaidge — score as DT-034 — skip if already scored."),
    ("DT-074", "Jarvis Analytics", "Dental Technology", "Upper", "Software – Practice Analytics (acquired)", "Acquired by Henry Schein One March 2024. jarvisanalytics.com domain redirects to HS One. Score as part of Henry Schein One ecosystem (DT-001) — note acquisition integration in scoring notes if scored separately."),
]


def build_user_prompt(org_id, org_name, segment, tier, geo_cat, context):
    if segment == "DSO":
        return f"""Score this DSO for the DSO Digital Presence Audit.

Organisation: {org_name}
ID: {org_id}
Segment: DSO
Tier: {tier}
Geography: {geo_cat}
Context: {context}

Audit date: April 2026. Score across D1–D5 using the rubric. For D5, identify and name the 3-5 closest geographic competitors.

Return ONLY valid JSON. No other text."""
    else:
        return f"""Score this Dental Technology organisation for the DSO Digital Presence Audit.

Organisation: {org_name}
ID: {org_id}
Segment: Dental Technology
Tier: {tier}
Product Category: {geo_cat}
Context: {context}

Audit date: April 2026. Score across D1–D5 using the rubric. For D5, name the 3-5 closest categorical competitors.

For D2: only credit documentable evidence — named FDA clearances, specific peer-reviewed studies, named KOLs. Marketing phrases alone do not qualify.

Return ONLY valid JSON. No other text."""


def build_all_requests():
    requests = []
    for org in DSO_ORGS + DENTAL_TECH_ORGS:
        org_id, org_name, segment, tier, geo_cat, context = org
        requests.append({
            "custom_id": org_id,
            "params": {
                "model": "claude-sonnet-4-6",
                "max_tokens": 2000,
                "system": SYSTEM_PROMPT,
                "messages": [{"role": "user", "content": build_user_prompt(org_id, org_name, segment, tier, geo_cat, context)}]
            }
        })
    return requests


def main():
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise ValueError("Set ANTHROPIC_API_KEY environment variable before running.")

    client = anthropic.Anthropic(api_key=api_key)
    requests = build_all_requests()
    print(f"Submitting batch: {len(requests)} organisations...")

    batch = client.messages.batches.create(requests=requests)

    print(f"\nSuccess!")
    print(f"Batch ID:  {batch.id}")
    print(f"Status:    {batch.processing_status}")
    print(f"Expires:   {batch.expires_at}")

    with open("batch_id.txt", "w") as f:
        f.write(batch.id)

    print(f"\nSaved to batch_id.txt")
    print("Run python poll_and_parse.py to retrieve results when complete.")
    print("Most batches finish within 1 hour.")


if __name__ == "__main__":
    main()
