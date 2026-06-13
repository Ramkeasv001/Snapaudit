/* ============================================================================
   SnapAudit Refinement Engine v1.0  —  100% offline, zero dependencies
   ----------------------------------------------------------------------------
   What it does
     1. SnapRefine.refine(observation, location, opts)
        → One professional 1–2 line observation that fuses LOCATION +
          WHAT WAS SEEN + THE RISK IT CREATES. Deterministic per finding,
          but every finding in a batch reads differently (no two alike).
     2. SnapRefine.recommend(observation, opts)
        → { corrective, preventive, monitoring } — three distinct,
          naturally-worded actions (immediate fix · system fix · review loop).
     3. SnapRefine.legal(observation)
        → All legal references whose trigger words appear in the text,
          grouped by HSE category (from the SnapAudit Keyword DB).
     4. SnapRefine.renderLegalDropdown(containerEl, observation)
        → Drops a styled <select> of matched legal clauses into your UI.
     5. SnapRefine.reword(...)  → same finding, different voice (bump variant).
     6. SnapRefine.refineBatch([...]) → polish whole table, anti-repetition on.

   Integration (Stage 3 "Polish All" / "Re-word All"):
     <script src="refinement-engine.js"></script>
     const out = SnapRefine.refine(row.observation, row.location,
                                   { severity: row.severity });
     const rec = SnapRefine.recommend(row.observation,
                                   { severity: row.severity, location: row.location });
     SnapRefine.renderLegalDropdown(cellEl, row.observation);
   ========================================================================== */
(function (global) {
  'use strict';

  /* ==========================================================================
     1 · LEGAL DATABASE  (embedded from SnapAudit_HSE_Keyword_Database.xlsx)
     ========================================================================== */
  const LEGAL_DB = {"Electrical Safety":[["earth","IS 3043:2018 – Code of Practice for Earthing"],["cable","IS 694:2010 – PVC Insulated Cables for working voltages up to 1100V"],["wiring","IS 732:2019 – Code of Practice for Electrical Wiring Installations"],["conduit","IS 9537 – Conduits for Electrical Installations"],["fuse","IS 13703 – HRC Cartridge Fuse Links up to 650V"],["mcb","IS 8828 / IS/IEC 60898 – Miniature Circuit Breakers"],["elcb","IS 12640 – Residual Current Operated Circuit Breakers (RCCB/ELCB)"],["switchgear","IS/IEC 60947 – Low-Voltage Switchgear and Controlgear"],["panel","IS 8623 – Factory Built Assemblies of Switchgear & Controlgear"],["transformer","CEA (Safety & Electric Supply) Regulations, 2010 – Reg. 38 (Transformers)"],["danger","IS 2551 – Danger Notice Plates"],["loto","IS 5216 (Part 1):1982 – Safety Procedures & Practices in Electrical Work"],["shock","CEA (Safety & Electric Supply) Regulations, 2010 – Reg. 43 (First-aid / shock treatment)"],["clearance","CEA (Safety & Electric Supply) Regulations, 2010 – Reg. 64 (Clearances)"],["default","CEA (Measures relating to Safety & Electric Supply) Regulations, 2010"]],"Fire Protection":[["extinguisher","IS 2190:2010 – Selection, Installation & Maintenance of First-aid Fire Extinguishers"],["hydrant","IS 3844:1989 – Installation & Maintenance of Internal Hydrants and Hose Reels"],["sprinkler","IS 15105:2002 – Design & Installation of Fixed Automatic Sprinkler Systems"],["hose","IS 3844:1989 – Internal Hydrants and Hose Reels"],["alarm","IS 2189:2008 – Automatic Fire Detection and Alarm System"],["detector","IS 2189:2008 – Automatic Fire Detection and Alarm System"],["smoke","NBC 2016, Part 4 – Fire & Life Safety (Smoke Management)"],["foam","IS 4989 – Foam Concentrate for Fire-fighting"],["exit","NBC 2016, Part 4 – Fire & Life Safety (Means of Egress)"],["pump","IS 12469 / IS 15301 – Fire Pumps for Hydrant & Sprinkler Systems"],["flammable","Factories Act, 1948 – Section 37 (Explosive or inflammable dust, gas)"],["compartment","NBC 2016, Part 4 – Fire & Life Safety (Compartmentation)"],["default","Factories Act, 1948 – Section 38 (Precautions in case of fire)"]],"Mechanical Integrity":[["guard","Factories Act, 1948 – Section 21 (Fencing of machinery)"],["crane","IS 3177:2020 – Code of Practice for Electric Overhead Travelling Cranes"],["hoist","Factories Act, 1948 – Section 28 (Hoists and lifts)"],["chain","Factories Act, 1948 – Section 29 (Lifting machines, chains, ropes & tackle)"],["sling","IS 2762:1982 – Wire Rope Slings and Sling Legs"],["rope","IS 2266 – Steel Wire Ropes for General Engineering Purposes"],["press","IS 4460 – Safety Requirements for the Use of Power Presses"],["conveyor","IS 7155 – Code of Practice for Conveyor Safety"],["pressure","Factories Act, 1948 – Section 31 (Pressure plant)"],["boiler","Boilers Act, 1923 read with Indian Boiler Regulations, 1950"],["vessel","IS 2825:1969 – Code for Unfired Pressure Vessels"],["revolving","Factories Act, 1948 – Section 30 (Revolving machinery – safe speed)"],["default","Factories Act, 1948 – Section 21 (Fencing of machinery)"]],"Civil & Structural":[["concrete","IS 456:2000 – Code of Practice for Plain and Reinforced Concrete"],["crack","IS 456:2000 – Plain & Reinforced Concrete (crack-width limits)"],["steel","IS 800:2007 – General Construction in Steel"],["weld","IS 816:1969 – Code of Practice for Metal Arc Welding for Structures"],["foundation","IS 1904:1986 – Design & Construction of Foundations in Soils"],["load","IS 875 (Part 2):1987 – Design Loads (Imposed Loads)"],["seismic","IS 1893 (Part 1):2016 – Criteria for Earthquake Resistant Design"],["ductile","IS 13920:2016 – Ductile Detailing of RC Structures"],["floor","Factories Act, 1948 – Section 32 (Floors, stairs & means of access)"],["stair","Factories Act, 1948 – Section 32 (Floors, stairs & means of access)"],["excavation","BOCW (RE&CS) Central Rules, 1998 – Excavation & Shoring provisions"],["default","Factories Act, 1948 – Section 40 (Safety of buildings and machinery)"]],"Housekeeping & Order":[["cleanliness","Factories Act, 1948 – Section 11 (Cleanliness)"],["spill","Factories Act, 1948 – Section 11 (Cleanliness – floors free from obstruction)"],["waste","Factories Act, 1948 – Section 12 (Disposal of wastes and effluents)"],["dust","Factories Act, 1948 – Section 14 (Dust and fume)"],["lighting","Factories Act, 1948 – Section 17 (Lighting)"],["drainage","Factories Act, 1948 – Section 11(1)(c) (Effective drainage)"],["aisle","Factories Act, 1948 – Section 32 (Means of access kept clear)"],["stacking","IS 4082:1996 – Stacking & Storage of Construction Materials at Site"],["leak","Factories Act, 1948 – Section 11 (Cleanliness)"],["clutter","Factories Act, 1948 – Section 32 (Means of access)"],["segregation","Factories Act, 1948 – Section 12 (Disposal of wastes)"],["default","Factories Act, 1948 – Section 11 (Cleanliness)"]],"PPE Compliance":[["helmet","IS 2925:1984 – Industrial Safety Helmets"],["goggle","IS 5983:1980 – Eye Protectors"],["glove","IS 6994 (Part 1):1973 – Industrial Safety Gloves"],["shoe","IS 15298 (Part 2):2016 – Personal Protective Equipment – Safety Footwear"],["earplug","IS 9167:1979 – Ear Protectors"],["respirator","IS 9473 – Respiratory Protective Devices"],["face","IS 8521 (Part 1):1977 – Face Shields"],["apron","IS 4501:1981 – Aprons (Rubberized / Leather)"],["vest","IS 15809:2017 – High Visibility Warning Clothing"],["eye","Factories Act, 1948 – Section 35 (Protection of eyes)"],["fallarrest","IS 3521:1999 – Industrial Safety Belts and Harnesses"],["default","Factories Act, 1948 – Section 7A (General duties of the occupier – provision of PPE)"]],"Environmental Control":[["effluent","Water (Prevention & Control of Pollution) Act, 1974 – Section 24"],["emission","Air (Prevention & Control of Pollution) Act, 1981 – Section 22"],["noise","Noise Pollution (Regulation & Control) Rules, 2000"],["stack","Air (Prevention & Control of Pollution) Act, 1981 (CPCB stack emission norms)"],["discharge","Water (Prevention & Control of Pollution) Act, 1974 – Section 24"],["consent","Water Act, 1974 – Sec 25 / Air Act, 1981 – Sec 21 (Consent to Establish/Operate)"],["ewaste","E-Waste (Management) Rules, 2022"],["plastic","Plastic Waste Management Rules, 2016"],["hazardous waste","Hazardous & Other Wastes (Management & Transboundary Movement) Rules, 2016"],["groundwater","Environment (Protection) Rules, 1986 / CGWA Guidelines"],["monitoring","Environment (Protection) Act, 1986 – Section 7 & EP Rules, 1986"],["default","Environment (Protection) Act, 1986 – Section 7 (Discharge in excess of standards)"]],"Chemical & Hazmat Management":[["sds","MSIHC Rules, 1989 – Safety Data Sheet (Schedule 9) under EPA 1986"],["cylinder","Gas Cylinders Rules, 2016 (PESO)"],["lpg","Static & Mobile Pressure Vessels (Unfired) Rules, 2016 (PESO)"],["petroleum","Petroleum Rules, 2002 (PESO) under Petroleum Act, 1934"],["explosive","Explosives Rules, 2008 (PESO) under Explosives Act, 1884"],["label","MSIHC Rules, 1989 – Labelling of Hazardous Chemicals (Schedule)"],["toxic","Factories Act, 1948 – Section 41B (Hazardous process – disclosure)"],["corrosive","MSIHC Rules, 1989 (under EPA 1986)"],["bund","Petroleum Rules, 2002 – Dyke / Impounding requirements (PESO)"],["threshold","MSIHC Rules, 1989 – Schedules 2 & 3 (Threshold Quantities)"],["spillage","Chemical Accidents (EPPR) Rules, 1996"],["default","MSIHC Rules, 1989 (under Environment Protection Act, 1986)"]],"Ergonomics & Manual Handling":[["lifting","Factories Act, 1948 – Section 34 (Excessive weights)"],["weight","Factories Act, 1948 – Section 34 (Excessive weights)"],["carry","Factories Act, 1948 – Section 34 (Excessive weights)"],["manual","Factories Act, 1948 – Section 34 (Excessive weights)"],["strain","Factories Act, 1948 – Section 34 (Excessive weights)"],["posture","Factories Act, 1948 – Section 7A (General duties – safe systems of work)"],["repetitive","Factories Act, 1948 – Section 7A (General duties – safe systems of work)"],["seating","Factories Act, 1948 – Section 44 (Facilities for sitting)"],["fatigue","Factories Act, 1948 – Sections 51 & 54 (Weekly / Daily working hours)"],["vibration","Factories Act, 1948 – Section 7A (General duties – working environment)"],["workstation","Factories Act, 1948 – Section 7A (General duties – working environment)"],["default","Factories Act, 1948 – Section 34 (Excessive weights)"]],"Emergency Preparedness":[["evacuation","NBC 2016, Part 4 – Fire & Life Safety (Means of Egress)"],["assembly","NBC 2016, Part 4 – Fire & Life Safety (Assembly / refuge area)"],["drill","MSIHC Rules, 1989 – Rule 13 (Mock drills under On-site Emergency Plan)"],["siren","IS 2189:2008 – Fire Detection & Alarm System (warning siren)"],["firstaid","Factories Act, 1948 – Section 45 (First-aid appliances)"],["onsite","MSIHC Rules, 1989 – Rule 13 (On-site Emergency Plan)"],["offsite","MSIHC Rules, 1989 – Rule 14 (Off-site Emergency Plan)"],["spill","Chemical Accidents (EPPR) Rules, 1996"],["alarm","IS 2189:2008 – Automatic Fire Detection & Alarm System"],["disaster","Disaster Management Act, 2005"],["ambulance","Factories Act, 1948 – Section 45 (First-aid / ambulance room)"],["default","Factories Act, 1948 – Section 41B (On-site emergency plan / disclosure)"]],"Working at Height":[["scaffold","IS 3696 (Part 1):1987 – Safety Code for Scaffolds"],["ladder","IS 3696 (Part 2):1991 – Safety Code for Ladders"],["harness","IS 3521:1999 – Industrial Safety Belts and Harnesses"],["lanyard","IS 3521:1999 – Industrial Safety Belts and Harnesses"],["anchor","IS 3521:1999 – Industrial Safety Belts and Harnesses (anchorage)"],["net","IS 11057:1984 – Specification for Industrial Safety Nets"],["platform","BOCW (RE&CS) Central Rules, 1998 – Working Platforms"],["guardrail","NBC 2016, Part 4 – Guard rails / parapets on working levels"],["opening","Factories Act, 1948 – Section 33 (Pits, sumps, openings in floors)"],["roof","Factories Act, 1948 – Section 32 (Means of access – fragile roofs)"],["fall","BOCW Act, 1996 read with BOCW Central Rules, 1998 (Fall protection)"],["default","BOCW Act, 1996 read with BOCW (RE&CS) Central Rules, 1998 (Work at height)"]],"Permit to Work":[["hotwork","Factories Act, 1948 – Section 37 + OISD-STD-105 (Work Permit System)"],["coldwork","OISD-STD-105 – Work Permit System"],["isolation","IS 5216 (Part 1):1982 + OISD-STD-105 (Energy isolation)"],["clearance","OISD-STD-105 – Work Permit System"],["authorization","OISD-STD-105 – Work Permit System"],["validity","OISD-STD-105 – Work Permit System (permit time validity)"],["gastest","OISD-STD-105 + Factories Act, 1948 – Section 36 (atmosphere testing)"],["radiography","AERB Safety Code for Industrial Radiography (under Atomic Energy Act, 1962)"],["excavation","BOCW (RE&CS) Central Rules, 1998 – Excavation permit"],["blanking","OISD-STD-105 – Work Permit System (positive isolation)"],["heightpermit","OISD-STD-105 – Work Permit System (work at height)"],["default","OISD-STD-105 (Work Permit System) read with Factories Act, 1948 – Section 41B"]],"Confined Space":[["manhole","Factories Act, 1948 – Section 36 (Precautions against dangerous fumes/gases)"],["tank","Factories Act, 1948 – Section 36 (Precautions against dangerous fumes/gases)"],["vessel","Factories Act, 1948 – Section 36 (Precautions against dangerous fumes/gases)"],["oxygen","Factories Act, 1948 – Section 36 (Testing for adequacy of oxygen)"],["ventilation","Factories Act, 1948 – Section 13 (Ventilation and temperature)"],["gastest","Factories Act, 1948 – Section 36 (Atmosphere testing before entry)"],["entry","Factories Act, 1948 – Section 36 (Precautions against dangerous fumes/gases)"],["portablelight","Factories Act, 1948 – Section 36A (Portable electric light ≤ 24V)"],["sewer","Prohibition of Employment as Manual Scavengers Act, 2013 (sewer/septic entry)"],["standby","Factories Act, 1948 – Section 36 (Responsible person to keep watch)"],["purging","Factories Act, 1948 – Section 36 (Rendering atmosphere safe)"],["default","Factories Act, 1948 – Section 36 (Precautions against dangerous fumes, gases, etc.)"]],"HSE Management System":[["audit","IS/ISO 45001:2018 – Clause 9.2 (Internal Audit)"],["policy","IS/ISO 45001:2018 – Clause 5.2 (OH&S Policy)"],["training","Factories Act, 1948 – Section 41B(4) + IS/ISO 45001:2018 Cl. 7.2"],["committee","Factories Act, 1948 – Section 41G (Safety Committee)"],["safetyofficer","Factories Act, 1948 – Section 40B (Safety Officers)"],["accident","Factories Act, 1948 – Section 88 (Notice of certain accidents)"],["incident","Factories Act, 1948 – Section 88A (Notice of dangerous occurrences)"],["disease","Factories Act, 1948 – Section 89 (Notice of certain diseases)"],["risk","IS/ISO 45001:2018 – Clause 6.1.2 (Hazard ID & Risk Assessment)"],["inspection","Factories Act, 1948 – Section 9 (Powers of Inspectors)"],["objective","IS/ISO 45001:2018 – Clause 6.2 (OH&S Objectives)"],["default","Factories Act, 1948 – Section 7A (General duties of the occupier)"]],"Contractor Safety":[["contractor","Contract Labour (Regulation & Abolition) Act, 1970"],["license","Contract Labour (R&A) Act, 1970 – Section 12 (Licensing of contractors)"],["registration","Contract Labour (R&A) Act, 1970 – Section 7 (Registration of establishments)"],["subcontractor","Contract Labour (Regulation & Abolition) Act, 1970"],["migrant","Inter-State Migrant Workmen (RE&CS) Act, 1979"],["compensation","Employees' Compensation Act, 1923"],["esi","Employees' State Insurance Act, 1948"],["muster","Contract Labour (R&A) Central Rules, 1971 (Muster roll / registers)"],["amenities","Contract Labour (R&A) Act, 1970 – Sections 16–18 (Welfare amenities)"],["induction","Factories Act, 1948 – Section 7A + IS/ISO 45001:2018 Cl. 7.2"],["wages","Code on Wages, 2019 / Contract Labour (R&A) Central Rules, 1971"],["default","Contract Labour (Regulation & Abolition) Act, 1970"]],"Road & Traffic Safety":[["speed","Motor Vehicles Act, 1988 – Section 112 (Limits of speed)"],["seatbelt","Central Motor Vehicles Rules, 1989 – Rule 125 (Seat belts)"],["helmet","Motor Vehicles Act, 1988 – Section 129 (Protective headgear)"],["license","Motor Vehicles Act, 1988 – Section 3 (Necessity for driving licence)"],["signage","IRC:67-2012 – Code of Practice for Road Signs"],["marking","IRC:35-2015 – Code of Practice for Road Markings"],["pedestrian","IRC:103-2012 – Guidelines for Pedestrian Facilities"],["reverse","Central Motor Vehicles Rules, 1989 – Rule 119 (Audible warning / horn)"],["forklift","Factories Act, 1948 – Section 29 (Lifting machines) + ISO 3691"],["banksman","Factories Act, 1948 – Section 7A (Safe system of work)"],["parking","Central Motor Vehicles Rules, 1989 / Motor Vehicles Act, 1988"],["default","Motor Vehicles Act, 1988 read with Central Motor Vehicles Rules, 1989"]]};

  /* Natural-language aliases: compound trigger keywords rarely appear
     verbatim in field notes, so map them to real-world phrasings. */
  const ALIASES = {
    hotwork:       ['hot work', 'hot-work', 'welding work', 'gas cutting', 'grinding spark'],
    coldwork:      ['cold work', 'cold-work'],
    gastest:       ['gas test', 'gas-test', 'gas testing', 'atmosphere test', 'lel test', 'o2 test'],
    fallarrest:    ['fall arrest', 'fall-arrest', 'full body harness', 'safety harness', 'double lanyard'],
    heightpermit:  ['height permit', 'work at height permit', 'wah permit'],
    portablelight: ['portable light', 'hand lamp', 'inspection lamp', '24v lamp', '24 v lamp'],
    safetyofficer: ['safety officer', 'hse officer', 'safety supervisor'],
    firstaid:      ['first aid', 'first-aid', 'firstaid box', 'first aid box'],
    'hazardous waste': ['hazardous waste', 'haz waste', 'hazwaste'],
    earplug:       ['ear plug', 'earplug', 'ear muff', 'earmuff', 'hearing protection'],
    elcb:          ['elcb', 'rccb', 'rcd', 'residual current'],
    mcb:           ['mcb', 'circuit breaker', 'breaker'],
    loto:          ['loto', 'lock out', 'lockout', 'tag out', 'tagout', 'lock-out'],
    sds:           ['sds', 'msds', 'safety data sheet'],
    ewaste:        ['e-waste', 'ewaste', 'e waste'],
    esi:           ['esi ', 'esic'],
    ppe:           ['ppe'],
    seatbelt:      ['seat belt', 'seatbelt', 'seat-belt'],
    guardrail:     ['guardrail', 'guard rail', 'hand rail', 'handrail', 'toe board', 'toeboard'],
    banksman:      ['banksman', 'signal man', 'signalman', 'spotter', 'flagman'],
    subcontractor: ['subcontractor', 'sub contractor', 'sub-contractor'],
    muster:        ['muster'],
    lpg:           ['lpg', 'propane'],
    manhole:       ['manhole', 'man hole'],
    workstation:   ['workstation', 'work station'],
    stacking:      ['stack of', 'stacking', 'stacked'],
    revolving:     ['revolving', 'rotating'],
    onsite:        ['on-site emergency', 'onsite emergency', 'on site emergency'],
    offsite:       ['off-site emergency', 'offsite emergency', 'off site emergency']
  };

  /* ==========================================================================
     2 · HAZARD KNOWLEDGE BASE
     Per HSE category: how to NAME the condition and what RISK it creates.
     Multiple phrasings per slot → the variation writer mixes them.
     ========================================================================== */
  const HAZARDS = {
    'Electrical Safety': {
      label: ['an electrical hazard', 'an unsafe electrical condition', 'a live-equipment hazard'],
      risks: ['electric shock or electrocution of personnel', 'arc-flash burns to nearby workers',
              'a fire-ignition source within the work area', 'fatal contact with energised parts',
              'equipment burnout and unplanned shutdown']
    },
    'Fire Protection': {
      label: ['a fire-safety deficiency', 'a compromised fire-response capability', 'a fire-protection gap'],
      risks: ['delayed first response to an incipient fire', 'rapid fire spread before containment',
              'failed or obstructed emergency egress during a fire', 'escalation of a minor ignition into a major loss event',
              'smoke inhalation injuries during evacuation']
    },
    'Mechanical Integrity': {
      label: ['a machine-guarding / mechanical hazard', 'an unsafe mechanical condition', 'a lifting / machinery hazard'],
      risks: ['entanglement, crushing or amputation injury', 'struck-by injury from moving or falling parts',
              'catastrophic failure of the lifting arrangement', 'dropped-load impact on personnel below',
              'caught-in / caught-between injury at the running nip point']
    },
    'Civil & Structural': {
      label: ['a structural-integrity concern', 'a civil / structural defect', 'a load-bearing deficiency'],
      risks: ['progressive structural deterioration and possible collapse', 'falling debris striking personnel',
              'loss of load-bearing capacity under service loads', 'trip-and-fall injury on the defective surface',
              'collapse of the excavation / structure onto workers']
    },
    'Housekeeping & Order': {
      label: ['a housekeeping lapse', 'a poor-housekeeping condition', 'an obstructed / disordered work area'],
      risks: ['slip, trip and fall injuries to personnel', 'blocked emergency egress in an evacuation',
              'fire loading from accumulated combustible material', 'concealment of other hazards beneath the clutter',
              'manual-handling strain while working around obstructions']
    },
    'PPE Compliance': {
      label: ['a PPE non-compliance', 'unprotected exposure of personnel', 'a personal-protection gap'],
      risks: ['direct injury from the unmitigated workplace hazard', 'head / eye / hand injury on contact with the hazard',
              'noise-induced hearing loss with continued exposure', 'foot crush injury from falling or rolling objects',
              'preventable injury that the prescribed PPE is meant to stop']
    },
    'Environmental Control': {
      label: ['an environmental non-conformance', 'an uncontrolled environmental release', 'an environmental-control gap'],
      risks: ['contamination of soil, drains or groundwater', 'statutory consent-condition violation and regulatory action',
              'community nuisance and complaint escalation', 'exceedance of permitted discharge / emission limits',
              'long-term environmental liability for the site']
    },
    'Chemical & Hazmat Management': {
      label: ['a hazardous-material control failure', 'an unsafe chemical storage / handling condition', 'a hazmat exposure risk'],
      risks: ['toxic exposure to personnel handling or passing the material', 'fire or explosion of the stored substance',
              'chemical burns on accidental contact', 'an uncontrolled release requiring emergency response',
              'incompatible-material reaction within the storage area']
    },
    'Ergonomics & Manual Handling': {
      label: ['an ergonomic / manual-handling risk', 'an unsafe manual-handling practice', 'a musculoskeletal-strain condition'],
      risks: ['musculoskeletal disorder and lower-back injury', 'cumulative strain injury with repeated exposure',
              'acute sprain while moving the excessive load', 'fatigue-driven errors in subsequent tasks',
              'long-term repetitive-strain disorder']
    },
    'Emergency Preparedness': {
      label: ['an emergency-readiness gap', 'a compromised emergency-response provision', 'a preparedness deficiency'],
      risks: ['delayed or failed response during a real emergency', 'confusion and lost time during evacuation',
              'untreated injuries pending arrival of outside help', 'failure of the on-site emergency plan when activated',
              'higher casualty severity in an actual incident']
    },
    'Working at Height': {
      label: ['a work-at-height hazard', 'an unprotected fall exposure', 'a fall-from-height risk'],
      risks: ['a fall from height with fatal or disabling outcome', 'falling tools or material striking persons below',
              'collapse of the access / platform arrangement under load', 'a swing-fall injury due to improper anchorage',
              'fatal fall through the unprotected opening']
    },
    'Permit to Work': {
      label: ['a permit-to-work control failure', 'a breakdown in permit discipline', 'an unauthorised-work condition'],
      risks: ['work proceeding without verified hazard controls', 'simultaneous-operations conflict between work parties',
              'energy release on unisolated equipment', 'ignition of flammables during uncontrolled hot work',
              'loss of accountability for who is working where']
    },
    'Confined Space': {
      label: ['a confined-space entry hazard', 'an unsafe confined-space condition', 'a hazardous-atmosphere exposure'],
      risks: ['asphyxiation in an oxygen-deficient atmosphere', 'toxic-gas exposure inside the space',
              'an unrescuable casualty without standby and retrieval arrangements', 'flammable-atmosphere ignition inside the space',
              'multiple fatalities from impulsive rescue attempts']
    },
    'HSE Management System': {
      label: ['a management-system gap', 'an HSE-system non-conformance', 'a safety-governance weakness'],
      risks: ['systemic recurrence of preventable incidents', 'statutory non-compliance attracting enforcement action',
              'unidentified hazards escaping the risk-assessment net', 'erosion of safety culture and reporting discipline',
              'audit findings remaining open without closure ownership']
    },
    'Contractor Safety': {
      label: ['a contractor-management gap', 'a contract-workforce compliance lapse', 'a contractor-control deficiency'],
      risks: ['untrained contract workers exposed to site hazards', 'statutory liability under contract-labour law',
              'unverified competency performing safety-critical work', 'denial of statutory welfare / compensation entitlements',
              'principal-employer liability for the contractor default']
    },
    'Road & Traffic Safety': {
      label: ['a vehicle / traffic hazard', 'an unsafe vehicle-movement condition', 'a traffic-management gap'],
      risks: ['vehicle–pedestrian collision within the plant', 'a reversing strike on personnel in the blind zone',
              'loss of vehicle control causing impact damage and injury', 'ejection injury to unrestrained occupants in a collision',
              'forklift tip-over or load strike during movement']
    },
    _generic: {
      label: ['an unsafe condition', 'a safety non-conformance', 'a workplace hazard'],
      risks: ['injury to personnel working in or transiting the area', 'escalation into a recordable incident if left unaddressed',
              'harm to people, assets or the environment', 'a preventable incident with lost-time potential']
    }
  };

  /* Keyword-level risk overrides — sharper consequences for common triggers. */
  const KEYWORD_RISKS = {
    extinguisher: 'a failed first-attack on an incipient fire',
    exit:         'trapped occupants during an emergency evacuation',
    guard:        'amputation or entanglement at the exposed moving part',
    scaffold:     'collapse of the access structure with workers on it',
    ladder:       'a fall during ascent / descent on the defective ladder',
    harness:      'an unarrested fall from the working level',
    opening:      'a fall of person or material through the unprotected opening',
    cable:        'electric shock and a trip hazard along the routing',
    earth:        'shock from fault current finding a path through personnel',
    spill:        'slips on the contaminated surface and spread of the spilled material',
    spillage:     'slips on the contaminated surface and spread of the spilled material',
    cylinder:     'rupture, jet fire or toppling of the pressurised cylinder',
    excavation:   'collapse of the excavation side walls onto workers',
    oxygen:       'asphyxiation of the entrant in the oxygen-deficient space',
    forklift:     'a strike on pedestrians sharing the travel route',
    noise:        'noise-induced hearing loss with continued unprotected exposure',
    dust:         'respiratory illness and reduced visibility in the work zone',
    helmet:       'head injury from falling or swinging objects',
    goggle:       'eye injury from flying particles, sparks or splashes',
    face:         'facial and eye injury from flying particles or splash',
    glove:        'hand laceration, abrasion or chemical-contact injury',
    vest:         'workers going unseen and being struck by moving vehicles or plant',
    respirator:   'inhalation of harmful dust, fumes or vapours',
    earplug:      'noise-induced hearing loss with continued unprotected exposure',
    shoe:         'foot crush or puncture injury',
    hoist:        'dropped load or carriage failure striking persons below',
    pressure:     'sudden energy release from the pressurised system',
    boiler:       'catastrophic pressure-part failure with blast and steam release',
    stair:        'a fall on the defective stair with serious injury potential',
    floor:        'trip-and-fall injury on the damaged floor surface',
    lighting:     'errors, collisions and missed hazards in the poorly lit area',
    flammable:    'ignition of the flammable inventory by a stray energy source',
    weld:         'failure of the welded joint under service load',
    crack:        'crack propagation leading to structural failure',
    waste:        'pollution, vermin attraction and fire loading from accumulated waste',
    effluent:     'pollution of the receiving drain / water body',
    emission:     'breach of permitted air-emission limits',
    lifting:      'lower-back injury to the person handling the excessive weight',
    seatbelt:     'ejection or impact injury to the unrestrained occupant in a collision',
    speed:        'loss of control and collision within the premises',
    alarm:        'occupants receiving no early warning of fire',
    detector:     'late detection allowing the fire to develop undetected',
    hydrant:      'inadequate firewater delivery during an emergency',
    manhole:      'a fall into, or hazardous-atmosphere exposure at, the open manhole',
    crane:        'dropped-load or boom-contact incident during the lift',
    sling:        'sling failure and load drop during the lift',
    conveyor:     'drawing-in injury at the conveyor nip points',
    transformer:  'arc blast and oil fire at the transformer installation',
    panel:        'shock or flash-over at the open electrical panel',
    bund:         'unconfined spread of any tank-content release',
    label:        'misidentification and wrong handling of the hazardous chemical',
    toxic:        'acute toxic exposure to anyone contacting the substance',
    ventilation:  'build-up of heat, fumes or contaminants in the workspace',
    posture:      'cumulative musculoskeletal strain at the workstation',
    fatigue:      'fatigue-related errors and slowed hazard reaction',
    training:     'workers performing tasks without the competency the task demands',
    induction:    'new persons entering the site unaware of its hazards',
    drill:        'an untested, unrehearsed response when a real emergency occurs',
    assembly:     'headcount confusion and delayed accounting during evacuation',
    evacuation:   'delayed, disorderly escape in an emergency'
  };

  /* Trigger words that indicate the GOOD thing is ABSENT/DEFECTIVE — used to
     phrase the deficiency naturally. (Heuristic only; the raw text leads.) */
  const NEG_HINTS = /\b(no|not|without|missing|absent|lack|lacking|damaged|broken|defective|expired|blocked|obstructed|inadequate|improper|unsafe|loose|exposed|open|leak|overdue|non[- ]?functional|not working|faulty|bypass|removed|torn|corroded|rusted|unsecured|untrained|unauthorised|unauthorized|overloaded|congested)\b/i;

  /* ==========================================================================
     3 · VARIATION WRITER  (seeded — stable per finding, distinct across batch)
     ========================================================================== */
  function xmur3(str) {
    let h = 1779033703 ^ str.length;
    for (let i = 0; i < str.length; i++) {
      h = Math.imul(h ^ str.charCodeAt(i), 3432918353);
      h = (h << 13) | (h >>> 19);
    }
    return function () {
      h = Math.imul(h ^ (h >>> 16), 2246822507);
      h = Math.imul(h ^ (h >>> 13), 3266489909);
      return (h ^= h >>> 16) >>> 0;
    };
  }
  function mulberry32(a) {
    return function () {
      a |= 0; a = (a + 0x6D2B79F5) | 0;
      let t = Math.imul(a ^ (a >>> 15), 1 | a);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }
  function makeRng(key) { return mulberry32(xmur3(key)()); }

  /* pick() with anti-repetition: a shared "recently used" ledger per pool id
     so batch operations never emit the same frame twice in a row. */
  const _recent = {};
  function pick(rng, pool, poolId) {
    if (!pool || !pool.length) return '';
    if (pool.length === 1) return pool[0];
    const used = _recent[poolId] || [];
    const fresh = pool.filter(p => !used.includes(p));
    const src = fresh.length ? fresh : pool;
    const choice = src[Math.floor(rng() * src.length)];
    const keep = pool.length - 1;
    _recent[poolId] = used.concat(choice).slice(-keep);
    return choice;
  }
  function cap(s)  { return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }
  function low(s)  { return s ? s.charAt(0).toLowerCase() + s.slice(1) : s; }
  function clean(s){
    return String(s || '').replace(/\s+/g, ' ').trim().replace(/[.;,\s]+$/, '');
  }
  function art(s)  { return /^[aeiou]/i.test(s) ? 'an ' + s : 'a ' + s; }

  /* ==========================================================================
     4 · DETECTION — trigger words → categories + legal references
     ========================================================================== */
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

  function buildMatchers() {
    const list = [];
    Object.keys(LEGAL_DB).forEach(cat => {
      LEGAL_DB[cat].forEach(([kw, ref]) => {
        if (kw === 'default') return;
        const forms = ALIASES[kw] ? ALIASES[kw].slice() : [];
        if (!ALIASES[kw]) forms.push(kw);
        const pats = forms.map(f =>
          new RegExp('(^|[^a-z])' + escapeRe(f.toLowerCase()).replace(/\\ /g, '[\\s-]*') + '(s|es|ed|ing)?(?=$|[^a-z])', 'i'));
        list.push({ cat, kw, ref, pats });
      });
    });
    return list;
  }
  const MATCHERS = buildMatchers();
  const DEFAULTS = {};
  Object.keys(LEGAL_DB).forEach(cat => {
    const d = LEGAL_DB[cat].find(r => r[0] === 'default');
    if (d) DEFAULTS[cat] = d[1];
  });

  /* Ambient words that appear in everyday site language — half weight so they
     don't hijack the primary category (e.g. "floor" in "spill on floor"). */
  const LOW_WEIGHT = new Set(['floor','face','load','pump','entry','eye','net','carry',
    'weight','press','panel','chain','rope','clearance','opening','marking','monitoring',
    'objective','risk','consent','label','standby','validity','parking','seating','exit']);
  const CAT_PRIORITY = ['Working at Height','Confined Space','Permit to Work','Fire Protection',
    'Electrical Safety','Chemical & Hazmat Management','Mechanical Integrity','Road & Traffic Safety',
    'PPE Compliance','Housekeeping & Order','Emergency Preparedness','Environmental Control',
    'Ergonomics & Manual Handling','Civil & Structural','Contractor Safety','HSE Management System'];

  function detect(text) {
    const t = ' ' + String(text || '').toLowerCase() + ' ';
    const hits = [];
    const seen = new Set();
    MATCHERS.forEach(m => {
      if (m.pats.some(p => p.test(t))) {
        const key = m.cat + '|' + m.ref;
        if (!seen.has(key)) { seen.add(key); hits.push({ category: m.cat, keyword: m.kw, reference: m.ref }); }
      }
    });
    const score = {};
    hits.forEach(h => { score[h.category] = (score[h.category] || 0) + (LOW_WEIGHT.has(h.keyword) ? 0.5 : 1); });
    let primary = null, best = 0;
    Object.keys(score)
      .sort((a, b) => CAT_PRIORITY.indexOf(a) - CAT_PRIORITY.indexOf(b))
      .forEach(c => { if (score[c] > best) { best = score[c]; primary = c; } });
    return { hits, primary, negative: NEG_HINTS.test(text || '') };
  }

  /* ==========================================================================
     5 · OBSERVATION REFINEMENT
     Output: ONE flowing sentence (max two) = location + observed condition
             + the risk it creates. Twelve frames × phrase pools × synonyms.
     ========================================================================== */
  const SEV_TONE = {
    critical: { urgency: ['posing an immediate risk of', 'creating imminent danger of', 'directly exposing personnel to'],
                tag: 'critical' },
    high:     { urgency: ['creating a serious risk of', 'exposing personnel to', 'giving rise to a significant risk of'],
                tag: 'high' },
    medium:   { urgency: ['creating a risk of', 'which may lead to', 'with the potential to cause'],
                tag: 'medium' },
    low:      { urgency: ['which, if left unattended, could result in', 'with residual potential for', 'which over time may contribute to'],
                tag: 'low' }
  };

  function riskPhrase(rng, det, sevKey) {
    // keyword-specific risks take priority (most relevant); rotate if several
    let kwHits = det.hits.filter(h => KEYWORD_RISKS[h.keyword]);
    const inPrimary = kwHits.filter(h => h.category === det.primary);
    if (inPrimary.length) kwHits = inPrimary;            // most relevant category wins
    if (kwHits.length) return KEYWORD_RISKS[kwHits[Math.floor(rng() * kwHits.length)].keyword];
    const hz = HAZARDS[det.primary] || HAZARDS._generic;
    return pick(rng, hz.risks, 'risk:' + (det.primary || 'g'));
  }

  function hazardLabel(rng, det) {
    const hz = HAZARDS[det.primary] || HAZARDS._generic;
    return pick(rng, hz.label, 'label:' + (det.primary || 'g'));
  }

  const OBS_FRAMES = [
    // {L}=location, {O}=observed condition (lower-cased lead), {R}=risk, {U}=urgency connector, {H}=hazard label
    (L,O,R,U,H) => `At ${L}, ${O}, ${U} ${R}.`,
    (L,O,R,U,H) => `${cap(O)} was observed at ${L}, ${U} ${R}.`,
    (L,O,R,U,H) => `During the walkaround of ${L}, it was noted that ${O} — ${U} ${R}.`,
    (L,O,R,U,H) => `Inspection of ${L} revealed that ${O}; this constitutes ${H} ${U} ${R}.`,
    (L,O,R,U,H) => `${cap(O)} at ${L} presents ${H}, ${U} ${R}.`,
    (L,O,R,U,H) => `It was observed at ${L} that ${O}, a condition ${U} ${R}.`,
    (L,O,R,U,H) => `${cap(L)} was found with ${O}, ${U} ${R}.`,
    (L,O,R,U,H) => `A site check at ${L} identified that ${O}. The condition ${U2(U)} ${R}.`,
    (L,O,R,U,H) => `${cap(O)} — noted at ${L} — represents ${H} ${U} ${R}.`,
    (L,O,R,U,H) => `Within ${L}, ${O}, thereby ${ger(U)} ${R}.`,
    (L,O,R,U,H) => `The audit identified ${O} at ${L}; if uncorrected, this ${U2(U)} ${R}.`,
    (L,O,R,U,H) => `${cap(O)} persists at ${L} and remains ${H}, ${U} ${R}.`
  ];
  // helpers to keep grammar natural when a frame needs a finite verb / gerund
  function U2(u) { // "creating a risk of" → "creates a risk of", etc.
    return u.replace(/^posing/, 'poses').replace(/^creating/, 'creates')
            .replace(/^exposing personnel to/, 'exposes personnel to')
            .replace(/^giving rise to/, 'gives rise to')
            .replace(/^directly exposing personnel to/, 'directly exposes personnel to')
            .replace(/^which may lead to/, 'may lead to')
            .replace(/^with the potential to cause/, 'has the potential to cause')
            .replace(/^which, if left unattended, could result in/, 'could, if left unattended, result in')
            .replace(/^with residual potential for/, 'carries residual potential for')
            .replace(/^which over time may contribute to/, 'may over time contribute to');
  }
  function ger(u) { // ensure a gerund-led connector for "thereby ___"
    return u.replace(/^which may lead to/, 'risking').replace(/^with the potential to cause/, 'risking')
            .replace(/^which, if left unattended, could result in/, 'inviting')
            .replace(/^with residual potential for/, 'retaining potential for')
            .replace(/^which over time may contribute to/, 'gradually inviting')
            .replace(/^directly exposing personnel to/, 'directly exposing personnel to');
  }

  /* Normalise the raw field note into a clause that can sit mid-sentence. */
  function normaliseObservation(raw) {
    let o = clean(raw);
    o = o.replace(/^(it was (observed|noted|found|seen) that)\s*/i, '')
         .replace(/^(observed|noted|found|seen)\s*[:\-]?\s*/i, '')
         .replace(/^(there (is|are|was|were))\s+/i, '')
         .replace(/^(found|seen)\s+/i, '');
    return /^[A-Z][A-Z0-9]/.test(o) ? o : low(o);
  }

  function refine(observation, location, opts) {
    opts = opts || {};
    const loc = clean(location) || 'the work area';
    const obsRaw = clean(observation);
    if (!obsRaw) return '';
    const sevKey = String(opts.severity || 'medium').toLowerCase();
    const tone = SEV_TONE[sevKey] || SEV_TONE.medium;
    const variant = opts.variant | 0;
    const rng = makeRng('obs|' + obsRaw + '|' + loc + '|' + variant);

    const det = detect(obsRaw + ' ' + loc);
    const O = normaliseObservation(obsRaw);
    const R = riskPhrase(rng, det, sevKey);
    const U = pick(rng, tone.urgency, 'urg:' + sevKey);
    const H = hazardLabel(rng, det);
    const frame = pick(rng, OBS_FRAMES, 'frame:obs');
    let out = frame(loc, O, R, U, H);
    out = out.replace(/\s+/g, ' ').replace(/\s+([,.;])/g, '$1').trim();
    return out;
  }

  /* ==========================================================================
     6 · RECOMMENDATIONS — corrective + preventive + monitoring & review
     ========================================================================== */
  const CORRECTIVE_BANK = {
    'Electrical Safety': ['de-energise and isolate the affected circuit, then have a licensed electrician rectify the defect before re-energising',
      'barricade the affected equipment, apply lock-out/tag-out and restore compliant insulation, earthing and protection',
      'remove the equipment from service and repair / replace the defective electrical component under a controlled isolation'],
    'Fire Protection': ['restore the fire-protection provision to full service — replace, recharge or unblock it — and clear all access to it',
      'reinstate the affected fire system immediately and tag it with the service / inspection date',
      'remove the obstruction / defect and verify the system\'s operability with a function check'],
    'Mechanical Integrity': ['stop the machine, refit a compliant guard / lifting accessory and verify integrity before releasing it back to operation',
      'withdraw the defective equipment from service, quarantine it and repair or replace it with certified equipment',
      'isolate the machine, complete the mechanical repair and prove safe operation under supervision before restart'],
    'Civil & Structural': ['cordon off the affected structure / surface and carry out engineered repair under competent supervision',
      'restrict loading / access on the defective element and execute permanent civil repair to the approved specification',
      'shore or barricade the area immediately and rectify the structural defect per the engineer\'s recommendation'],
    'Housekeeping & Order': ['clear, clean and reinstate the area immediately, disposing of waste to designated bins and restoring clear access',
      'remove the obstruction / spill at once, restore demarcated walkways and return materials to designated storage',
      'organise the area now — segregate materials, clean the surface and reopen the blocked route'],
    'PPE Compliance': ['stop the task, issue the correct PPE to the persons involved and resume only with PPE worn correctly',
      'withdraw the workers from the exposure, provide compliant PPE and brief them on its mandatory use',
      'enforce immediate PPE compliance at the task and replace any damaged / expired items from stock'],
    'Environmental Control': ['contain and stop the release at source, recover the contaminated material and dispose of it through authorised channels',
      'arrest the discharge immediately, deploy containment and remediate the affected area per the waste-management plan',
      'halt the non-compliant activity, contain the impact and restore operations within consent limits'],
    'Chemical & Hazmat Management': ['secure the chemical properly — correct storage, labelling, segregation and containment — before any further handling',
      'remove the substance to compliant storage, restore labels / SDS access and bund the storage as required',
      'contain the material safely, segregate incompatibles and re-establish controlled access to the store'],
    'Ergonomics & Manual Handling': ['stop the manual task and complete it using mechanical aids or team lifting within safe load limits',
      'reduce the load / re-arrange the task immediately so no individual handles beyond the safe limit',
      'suspend the activity and re-set the workstation / handling method to eliminate the strain'],
    'Emergency Preparedness': ['reinstate the emergency provision immediately — restock, repair or unblock it — and verify it is fit for use',
      'restore the readiness item to serviceable condition and communicate its availability to the area team',
      'correct the deficiency now and walk-test the emergency arrangement end-to-end'],
    'Working at Height': ['stop the work at height, install compliant fall protection / access and resume only after verification by a competent person',
      'withdraw personnel from the exposed edge / opening, provide guarding or fall arrest, and re-authorise the task',
      'suspend the activity, rectify the access / protection arrangement and re-inspect before anyone goes back up'],
    'Permit to Work': ['stop the job, withdraw the workforce and recommence only under a valid, fully authorised permit with verified controls',
      'suspend the activity until the permit, isolations and gas tests are completed and countersigned',
      'halt the work and regularise it through the permit office with all precautions verified on site'],
    'Confined Space': ['evacuate the space immediately and re-enter only after gas testing, ventilation, standby and rescue arrangements are verified',
      'stop the entry, restore atmosphere testing / ventilation / attendant controls and re-authorise under the permit',
      'withdraw the entrant, secure the opening and re-establish full confined-space entry controls before any re-entry'],
    'HSE Management System': ['close the specific gap now — issue / update the document, complete the action or assign the accountable owner with a date',
      'correct the non-conformance immediately and record the closure evidence in the HSE system',
      'address the lapse at once and brief the responsible function on the corrected requirement'],
    'Contractor Safety': ['stop the affected contractor activity and regularise the statutory / competency requirement before work resumes',
      'suspend the contractor\'s task until valid licences, registrations and trained personnel are confirmed',
      'rectify the contractor-compliance gap immediately and verify documentation at the gate'],
    'Road & Traffic Safety': ['enforce the traffic control on the spot — stop the unsafe movement and apply the correct rule before vehicles proceed',
      'halt the vehicle activity, correct the unsafe practice and release movement under the site traffic rules',
      'apply immediate traffic-management measures and remove the offending vehicle / practice from the route'],
    _generic: ['correct the unsafe condition immediately and make the area safe before normal work continues',
      'eliminate the hazard at source without delay and verify the area is safe to occupy',
      'rectify the deficiency promptly and confirm the corrective work on site']
  };

  const PREVENTIVE_BANK = {
    'Electrical Safety': ['institute a periodic electrical inspection and thermography programme with LOTO discipline for all maintenance interventions',
      'roll out preventive maintenance for electrical assets and refresher training on safe electrical work for the crew',
      'engineer out the exposure — proper routing, enclosures, ELCB/RCCB protection — and audit electrical integrity quarterly'],
    'Fire Protection': ['place all fire-protection equipment on a tagged monthly inspection schedule with annual third-party servicing',
      'embed fire-equipment checks into the area owner\'s routine and train occupants in first-response use',
      'map fire-equipment locations, assign custodians and verify access clearance during every walkdown'],
    'Mechanical Integrity': ['bring the machine into the guarding / lifting-gear inspection register with statutory periodic examination',
      'enforce a no-guard-no-operation rule and pre-use checks for lifting tackle, supported by operator training',
      'schedule preventive maintenance and competent-person certification for the equipment class involved'],
    'Civil & Structural': ['add the structure to the civil-integrity inspection plan with documented periodic condition surveys',
      'control loading on structures through posted limits and engineering review of modifications',
      'institute routine structural walkdowns and a defect-reporting channel with engineering follow-up'],
    'Housekeeping & Order': ['implement a 5S / housekeeping ownership programme with area-wise responsibility and daily close-out checks',
      'designate storage locations and waste streams, and include housekeeping scoring in the weekly inspection',
      'assign area custodians, mark walkways and aisles, and review housekeeping standards in toolbox talks'],
    'PPE Compliance': ['enforce a task-PPE matrix at the workplace, with supervisor spot checks and a stocked PPE issue point',
      'embed PPE verification in the pre-job brief and disciplinary escalation for repeat non-use',
      'review the PPE risk assessment, ensure correct sizing / availability and run periodic compliance audits'],
    'Environmental Control': ['establish routine environmental monitoring against consent limits with documented review of results',
      'engineer secondary containment / treatment and train operators on environmental operating limits',
      'integrate environmental checks into the area inspection routine and review legal compliance quarterly'],
    'Chemical & Hazmat Management': ['implement a chemical-inventory and compatibility-storage system with SDS access at point of use',
      'train handlers on the chemicals in use and audit storage, labelling and containment monthly',
      'control procurement-to-disposal of chemicals through an authorised register with periodic verification'],
    'Ergonomics & Manual Handling': ['conduct ergonomic risk assessment of the task family and introduce mechanical aids / job rotation',
      'train the team in safe manual-handling technique and set posted load limits for solo lifts',
      'redesign the workstation / task layout to remove the strain and review exposure periodically'],
    'Emergency Preparedness': ['schedule periodic drills and readiness inspections of all emergency provisions with documented findings',
      'assign custodians for emergency equipment and verify readiness during monthly walkdowns',
      'refresh the emergency plan and train all occupants on roles, routes and assembly arrangements'],
    'Working at Height': ['mandate inspected, certified access equipment and a work-at-height permit with rescue arrangements for all such tasks',
      'institute scaffold tagging, pre-use ladder checks and competency training for all height work',
      'engineer permanent edge protection where exposure is routine and audit height-work compliance weekly'],
    'Permit to Work': ['retrain permit issuers / receivers and audit live permits in the field for control verification',
      'strengthen the permit system with site-verification steps and periodic management permit audits',
      'integrate isolation, gas-test and cross-permit checks into the permit workflow with refresher training'],
    'Confined Space': ['maintain a confined-space register with entry-permit, gas-test, attendant and rescue requirements enforced for every entry',
      'train entrants, attendants and supervisors, and drill the rescue plan for registered spaces',
      'lock and sign all confined-space access points so entry is physically impossible without authorisation'],
    'HSE Management System': ['embed the requirement in the management-system routine — schedule, ownership, KPI and management review',
      'strengthen the relevant procedure and verify adoption through the internal-audit cycle',
      'set a measurable objective, assign accountability and track the item in the HSE committee'],
    'Contractor Safety': ['strengthen contractor pre-qualification, induction and statutory-document verification before mobilisation',
      'institute periodic contractor-compliance audits covering licences, training, welfare and payments',
      'embed contractor-control checkpoints — gate verification, supervision ratios, toolbox talks — into routine site control'],
    'Road & Traffic Safety': ['implement a site traffic-management plan — segregation, signage, speed control and reversing assistance — and enforce it',
      'train and authorise all drivers / operators, with periodic checks of licences and vehicle fitness',
      'engineer pedestrian–vehicle segregation on the route and audit traffic behaviour weekly'],
    _generic: ['conduct a risk assessment of the activity and embed the resulting controls into the routine procedure',
      'introduce a periodic inspection of this condition with clear ownership for sustained compliance',
      'train the work team on the requirement and verify adherence through routine supervision']
  };

  const MONITORING_BANK = [
    'Verify closure on site within {d} and add the item to the {freq} area-inspection checklist; track status to closure in the {forum}.',
    'Re-inspect the location within {d}; thereafter monitor through {freq} walkdowns, with effectiveness reviewed at the {forum}.',
    'Assign the action to the responsible person with a target of {d}; confirm completion with photographic evidence and review the trend in the {forum}.',
    'Include the condition in the {freq} supervisor checklist and audit compliance during the next internal audit; report status to the {forum}.',
    'Track the action in the findings register with a due date of {d}, verify effectiveness after closure, and review recurrence at the {forum}.',
    'Schedule a follow-up check within {d} and sustain control via {freq} monitoring; escalate any repeat finding to the {forum}.'
  ];
  const MON_DAYS  = { critical: '24 hours', high: '3 days', medium: '7 days', low: '14 days' };
  const MON_FREQ  = ['weekly', 'fortnightly', 'monthly'];
  const MON_FORUM = ['HSE committee meeting', 'weekly HSE review', 'monthly safety committee', 'site HSE review meeting'];

  function recommend(observation, opts) {
    opts = opts || {};
    const obsRaw = clean(observation);
    if (!obsRaw) return { corrective: '', preventive: '', monitoring: '' };
    const sevKey = String(opts.severity || 'medium').toLowerCase();
    const variant = opts.variant | 0;
    const rng = makeRng('rec|' + obsRaw + '|' + (opts.location || '') + '|' + variant);
    const det = detect(obsRaw + ' ' + (opts.location || ''));
    const cat = det.primary && CORRECTIVE_BANK[det.primary] ? det.primary : '_generic';

    const corr = cap(pick(rng, CORRECTIVE_BANK[cat], 'corr:' + cat)) + '.';
    const prev = cap(pick(rng, PREVENTIVE_BANK[cat] || PREVENTIVE_BANK._generic, 'prev:' + cat)) + '.';
    const monFrame = pick(rng, MONITORING_BANK, 'mon');
    const mon = monFrame
      .replace('{d}', MON_DAYS[sevKey] || MON_DAYS.medium)
      .replace(/\{freq\}/g, pick(rng, MON_FREQ, 'monfreq'))
      .replace('{forum}', pick(rng, MON_FORUM, 'monforum'));
    return { corrective: corr, preventive: prev, monitoring: mon };
  }


  /* ==========================================================================
     6b · v2 — IMMEDIATE ACTION BANK + VDB-GROUNDED RECOMMENDATIONS
     ========================================================================== */
  const IMMEDIATE_BANK = {
    'Electrical Safety': ['de-energise and isolate the affected circuit now and barricade the equipment against contact',
      'switch off and lock out the supply to the affected equipment immediately, keeping personnel clear',
      'cordon off the equipment at once and restrict access to authorised electricians only'],
    'Fire Protection': ['position serviceable interim cover (extinguisher / fire watch) at the location right away and clear access to fire equipment',
      'restore an immediate first-response capability at the spot and remove anything blocking fire equipment or exits',
      'deploy a temporary extinguisher and fire watch at the area now until the system is restored'],
    'Mechanical Integrity': ['stop the machine / lifting operation immediately and tag the equipment out of service',
      'shut down and isolate the equipment now, keeping personnel clear of the danger zone',
      'suspend operation at once and quarantine the defective equipment / tackle'],
    'Civil & Structural': ['cordon off the affected structure / surface immediately and restrict loading and access',
      'barricade the defective element now and divert personnel to a safe route',
      'restrict access below / on the affected structure at once pending engineering assessment'],
    'Housekeeping & Order': ['clear the obstruction / contain the spill immediately and restore safe passage',
      'remove the immediate hazard from the walkway / work area right away',
      'contain and demarcate the affected area now and re-open safe access'],
    'PPE Compliance': ['stop the exposed task and issue the correct PPE to the persons involved before any resumption',
      'withdraw the unprotected workers from the exposure immediately and provide compliant PPE',
      'halt the activity until every person at the task is wearing the prescribed PPE'],
    'Environmental Control': ['stop the release at source immediately and deploy containment to protect drains and soil',
      'arrest the discharge now and bund / absorb the affected area',
      'shut off the source of the release at once and prevent spread beyond the immediate area'],
    'Chemical & Hazmat Management': ['secure the material now — restrict access, contain any leakage and separate incompatibles',
      'isolate the chemical storage / handling immediately and control ignition sources nearby',
      'contain the substance at once and keep unauthorised persons away from the store'],
    'Ergonomics & Manual Handling': ['pause the manual task and complete it with mechanical aids or team lifting',
      'stop the strain-inducing activity now and re-plan the lift within safe limits',
      'interrupt the task immediately and arrange handling support before continuing'],
    'Emergency Preparedness': ['reinstate interim emergency cover now (restock / unblock / repair) and inform the area team',
      'restore the provision to usable condition immediately and communicate its status',
      'apply a temporary arrangement at once so emergency response is not left uncovered'],
    'Working at Height': ['stop the work at height and withdraw personnel from the exposed edge / opening immediately',
      'suspend the height activity now and prevent access to the unprotected area',
      'bring the workers down at once and barricade the access until protection is restored'],
    'Permit to Work': ['stop the job and withdraw the workforce until a valid permit with verified precautions is in place',
      'suspend the activity immediately pending permit, isolation and gas-test verification',
      'halt the work now and hold the area until the permit office regularises the job'],
    'Confined Space': ['evacuate the space immediately and secure the opening against re-entry',
      'withdraw the entrant now and post a watch at the secured opening',
      'order all persons out of the space at once and barricade the entry point'],
    'HSE Management System': ['flag the gap to the responsible function today and apply an interim arrangement',
      'notify the accountable owner immediately and put a temporary control in place',
      'record the non-conformance now and bridge it with an interim measure'],
    'Contractor Safety': ['suspend the affected contractor activity until the statutory / competency requirement is verified',
      'stop the contractor task immediately pending verification of licences and trained personnel',
      'hold the contract work at once and verify documentation before any resumption'],
    'Road & Traffic Safety': ['stop the unsafe vehicle movement on the spot and enforce the correct rule before traffic proceeds',
      'halt the vehicle activity immediately and control the route with a banksman / barriers',
      'remove the offending vehicle / practice from the route now and marshal traffic safely'],
    _generic: ['make the area safe immediately — stop the activity and apply an interim control',
      'remove or barricade the immediate hazard now before normal work continues',
      'apply an instant interim measure and keep personnel clear of the hazard']
  };

  /* VDB access — vdb.js defines window.SNAPAUDIT_VDB; Node tests can inject */
  function getVDB() {
    return (typeof SNAPAUDIT_VDB !== 'undefined' && SNAPAUDIT_VDB) ||
           (global.SNAPAUDIT_VDB) || null;
  }
  let _ref2doc = null;
  function vdbDocFor(reference) {
    const vdb = getVDB(); if (!vdb) return null;
    if (!_ref2doc) { _ref2doc = {}; vdb.documents.forEach(d => { _ref2doc[d.reference] = d; }); }
    return _ref2doc[reference] || null;
  }

  const CITE = ['in line with', 'in accordance with', 'as required by', 'to meet the requirements of', 'per'];

  /* Resolve which VDB document should drive a recommendation.
     Priority: explicit chosen reference (from the user's dropdown) →
     a trigger hit in the primary category → any trigger hit →
     the primary category's statutory default. */
  function resolveDoc(det, opts) {
    if (opts && opts.standardRef) {
      const d = vdbDocFor(opts.standardRef);
      if (d) return d;
    }
    let stdHit = det.hits.find(h => h.category === det.primary) || det.hits[0] || null;
    let doc = stdHit ? vdbDocFor(stdHit.reference) : null;
    if (!doc && det.primary && DEFAULTS[det.primary]) doc = vdbDocFor(DEFAULTS[det.primary]);
    return doc;
  }

  /* Phrase the code + multi-part citation neatly: "IS 3696 (Part 1 & Part 2)". */
  function citeCode(doc) {
    if (!doc) return '';
    if (doc.parts && doc.parts.length > 1)
      return doc.code + ' (' + doc.parts.map(p => p.part.replace(/\s*\(.*\)/, '')).join(' & ') + ')';
    return doc.code;
  }

  /* Take the most actionable clause out of a VDB requirement sentence, and
     phrase it as a corrective directive (so the action reads from the standard,
     not a generic template). */
  function requirementToCorrective(doc, rng) {
    const reqFirst = doc.requirement.split(/;|\. /)[0].trim().replace(/\.$/, '');
    let body = low(reqFirst)
      .replace(/^all\s+/, '')
      .replace(/\bmust be\b/g, 'shall be')
      .replace(/\bmust\b/g, 'shall')
      .replace(/\bmust have\b/g, 'shall have');
    return 'Bring the condition into compliance so that ' + body + ', ' +
           pick(rng, CITE, 'cite') + ' ' + citeCode(doc) + '.';
  }

  /* v2 recommend — now VDB-document-driven.
     If a standard is chosen/matched, the immediate/corrective/preventive actions
     are sourced from THAT document's own action fields (with the requirement woven
     in), varied so no two findings read alike. Falls back to category templates
     only when no standard resolves at all. */
  function recommendV2(observation, opts) {
    opts = opts || {};
    const obsRaw = clean(observation);
    if (!obsRaw) return { immediate: '', corrective: '', preventive: '', monitoring: '', standard: null, source: 'none' };
    const sevKey = String(opts.severity || 'medium').toLowerCase();
    const variant = opts.variant | 0;
    const rng = makeRng('rec2|' + obsRaw + '|' + (opts.location || '') + '|' + (opts.standardRef || '') + '|' + variant);
    const det = detect(obsRaw + ' ' + (opts.location || ''));
    const cat = det.primary && CORRECTIVE_BANK[det.primary] ? det.primary : '_generic';
    const doc = resolveDoc(det, opts);

    let immediate, corrective, preventive, source;

    if (doc && doc.actions) {
      // ── VDB-DRIVEN: compose from the chosen/matched standard's own content ──
      source = 'vdb';
      // immediate: prefer the standard's own immediate action; vary lead-in by severity
      const urg = { critical: 'Immediately, ', high: 'Without delay, ', medium: 'Promptly, ', low: 'As a first step, ' }[sevKey] || '';
      let imm = low(doc.actions.immediate)
        .replace(/\s+immediately\b/gi, '').replace(/\s+at once\b/gi, '').replace(/\s+now\b/gi, '')
        .replace(/\s+right away\b/gi, '');
      immediate = cap(urg + imm);

      // corrective: blend the standard's corrective action with its requirement clause,
      // so the directive is grounded in what the code actually demands
      const useReq = rng() < 0.5;
      corrective = useReq ? requirementToCorrective(doc, rng)
                          : doc.actions.corrective.replace(/\{code\}/g, citeCode(doc));
      if (!/\b(IS|NBC|OISD|IRC|Act|Rules|Regulations|CEA|AERB)\b/.test(corrective))
        corrective = corrective.replace(/\.?$/, '') + ', ' + pick(rng, CITE, 'cite') + ' ' + citeCode(doc) + '.';

      // preventive: the standard's preventive action, plus the sustained-compliance tail
      preventive = doc.actions.preventive.replace(/\{code\}/g, citeCode(doc));
      if (rng() < 0.6)
        preventive = preventive.replace(/\.?$/, '') + '; sustain compliance with ' +
          doc.reference.split('\u2013')[0].trim() + '.';
    } else {
      // ── TEMPLATE FALLBACK: no standard resolved ──
      source = 'template';
      immediate = cap(pick(rng, IMMEDIATE_BANK[cat] || IMMEDIATE_BANK._generic, 'imm:' + cat)) + '.';
      corrective = cap(pick(rng, CORRECTIVE_BANK[cat], 'corr:' + cat)
        .replace(/^(stop|suspend|halt|withdraw|evacuate)[^,]*,\s*(then\s*)?/i, '')) + '.';
      preventive = cap(pick(rng, PREVENTIVE_BANK[cat] || PREVENTIVE_BANK._generic, 'prev:' + cat)) + '.';
    }

    const monFrame = pick(rng, MONITORING_BANK, 'mon');
    const monitoring = monFrame
      .replace('{d}', MON_DAYS[sevKey] || MON_DAYS.medium)
      .replace(/\{freq\}/g, pick(rng, MON_FREQ, 'monfreq'))
      .replace('{forum}', pick(rng, MON_FORUM, 'monforum'));

    return { immediate, corrective, preventive, monitoring, source,
             standard: doc ? { code: doc.code, reference: doc.reference, parts: doc.parts, requirement: doc.requirement } : null };
  }

  /* ==========================================================================
     7b · OFFLINE VDB RETRIEVER (TF-IDF cosine) \u2014 for RAG / knowledge panel
     ========================================================================== */
  let _idx = null;
  function tok(s) { return String(s||'').toLowerCase().match(/[a-z0-9]{2,}/g) || []; }
  function buildIndex() {
    const vdb = getVDB(); if (!vdb) return null;
    const docs = vdb.documents, N = docs.length, df = {};
    const tfs = docs.map(d => {
      const tf = {}; tok(d.text).forEach(w => tf[w] = (tf[w]||0) + 1);
      Object.keys(tf).forEach(w => df[w] = (df[w]||0) + 1);
      return tf;
    });
    const vecs = tfs.map(tf => {
      const v = {}; let norm = 0;
      Object.keys(tf).forEach(w => { const x = (1+Math.log(tf[w])) * Math.log(1 + N/df[w]); v[w]=x; norm += x*x; });
      norm = Math.sqrt(norm)||1; Object.keys(v).forEach(w => v[w] /= norm);
      return v;
    });
    _idx = { docs, vecs, df, N };
    return _idx;
  }
  function searchVDB(query, k) {
    const idx = _idx || buildIndex(); if (!idx) return [];
    k = k || 5;
    const qtf = {}; tok(query).forEach(w => qtf[w] = (qtf[w]||0) + 1);
    const qv = {}; let qn = 0;
    Object.keys(qtf).forEach(w => { if (idx.df[w]) { const x = (1+Math.log(qtf[w])) * Math.log(1 + idx.N/idx.df[w]); qv[w]=x; qn += x*x; } });
    qn = Math.sqrt(qn)||1;
    const scored = idx.docs.map((d,i) => {
      let s = 0; const v = idx.vecs[i];
      Object.keys(qv).forEach(w => { if (v[w]) s += (qv[w]/qn) * v[w]; });
      return { score: s, doc: d };
    }).filter(x => x.score > 0).sort((a,b) => b.score - a.score).slice(0, k);
    return scored;
  }

  /* Convenience: one combined recommendation string (for single-cell exports). */
  function recommendText(observation, opts) {
    if (getVDB()) {
      const r = recommendV2(observation, opts);
      return 'Immediate action: ' + r.immediate +
             ' Corrective action: ' + r.corrective +
             ' Preventive action: ' + r.preventive +
             ' Monitoring & review: ' + r.monitoring;
    }
    const r = recommend(observation, opts);
    return 'Corrective action: ' + r.corrective +
           ' Preventive action: ' + r.preventive +
           ' Monitoring & review: ' + r.monitoring;
  }

  /* ==========================================================================
     7 · LEGAL LOOKUP + DROPDOWN
     ========================================================================== */
  function legal(observation) {
    const det = detect(observation);
    const grouped = {};
    det.hits.forEach(h => {
      (grouped[h.category] = grouped[h.category] || []).push(h);
    });
    // de-duplicate identical references within a category
    Object.keys(grouped).forEach(c => {
      const seen = new Set();
      grouped[c] = grouped[c].filter(h => !seen.has(h.reference) && seen.add(h.reference));
    });
    // if a category was detected but only via its own default, add the default
    if (!det.hits.length && det.primary && DEFAULTS[det.primary]) {
      grouped[det.primary] = [{ category: det.primary, keyword: 'default', reference: DEFAULTS[det.primary] }];
    }
    return { primary: det.primary, groups: grouped, flat: det.hits };
  }

  function renderLegalDropdown(container, observation, opts) {
    opts = opts || {};
    const el = typeof container === 'string' ? document.querySelector(container) : container;
    if (!el) return null;
    const res = legal(observation);
    const sel = document.createElement('select');
    sel.className = opts.className || 'sa-legal-dd';
    sel.setAttribute('aria-label', 'Applicable legal references');

    const cats = Object.keys(res.groups);
    if (!cats.length) {
      const o = document.createElement('option');
      o.textContent = 'No trigger word matched — add detail or pick category default';
      o.value = '';
      sel.appendChild(o);
      Object.keys(DEFAULTS).forEach(cat => {
        const og = document.createElement('option');
        og.value = DEFAULTS[cat];
        og.textContent = cat + ' (default): ' + DEFAULTS[cat];
        sel.appendChild(og);
      });
    } else {
      const head = document.createElement('option');
      head.value = '';
      head.textContent = '⚖ ' + res.flat.length + ' legal reference' + (res.flat.length === 1 ? '' : 's') + ' matched — select to apply';
      sel.appendChild(head);
      cats.forEach(cat => {
        const grp = document.createElement('optgroup');
        grp.label = cat;
        res.groups[cat].forEach(h => {
          const o = document.createElement('option');
          o.value = h.reference;
          o.textContent = (h.keyword !== 'default' ? '“' + h.keyword + '” → ' : '') + h.reference;
          grp.appendChild(o);
        });
        // always offer the category default as a fallback row
        if (DEFAULTS[cat] && !res.groups[cat].some(h => h.reference === DEFAULTS[cat])) {
          const o = document.createElement('option');
          o.value = DEFAULTS[cat];
          o.textContent = 'Category default → ' + DEFAULTS[cat];
          grp.appendChild(o);
        }
        sel.appendChild(grp);
      });
    }
    if (opts.onSelect) sel.addEventListener('change', e => opts.onSelect(e.target.value, res));
    el.innerHTML = '';
    el.appendChild(sel);
    return sel;
  }

  /* ==========================================================================
     8 · BATCH HELPERS  (Polish All / Re-word All)
     ========================================================================== */
  function resetVariety() { Object.keys(_recent).forEach(k => delete _recent[k]); }

  function refineBatch(rows, opts) {
    opts = opts || {};
    resetVariety();
    return rows.map(r => {
      const variant = (r.variant | 0) + (opts.bump ? 1 : 0);
      return {
        refinedObservation: refine(r.observation, r.location, { severity: r.severity, variant }),
        recommendation: recommend(r.observation, { severity: r.severity, location: r.location, variant }),
        legal: legal((r.observation || '') + ' ' + (r.location || '')),
        variant
      };
    });
  }

  /* Re-word: same finding, new voice — pass the next variant number. */
  function reword(observation, location, opts) {
    opts = opts || {};
    return refine(observation, location, Object.assign({}, opts, { variant: (opts.variant | 0) + 1 }));
  }

  /* ==========================================================================
     EXPORT
     ========================================================================== */
  /* For the UI dropdown: every standard a finding could be governed by,
     grouped, de-duplicated, each with the VDB doc attached so the caller can
     preview requirement/parts. The chosen reference is later passed back to
     recommendV2 as opts.standardRef. */
  function standardsFor(observation, location) {
    const lg = legal((observation || '') + ' ' + (location || ''));
    const out = [], seen = new Set();
    Object.keys(lg.groups).forEach(cat => {
      lg.groups[cat].forEach(h => {
        if (seen.has(h.reference)) return; seen.add(h.reference);
        const doc = vdbDocFor(h.reference);
        out.push({ category: cat, keyword: h.keyword, reference: h.reference,
                   code: doc ? doc.code : '', parts: doc ? doc.parts : [],
                   requirement: doc ? doc.requirement : '' });
      });
    });
    return { primary: lg.primary, options: out };
  }

  const API = { refine, reword, recommend, recommendV2, recommendText, legal, renderLegalDropdown,
                standardsFor,
                searchVDB, vdbDocFor,
                detect, refineBatch, resetVariety, LEGAL_DB, DEFAULTS, version: '2.0.0' };
  if (typeof module !== 'undefined' && module.exports) module.exports = API;
  global.SnapRefine = API;
})(typeof window !== 'undefined' ? window : globalThis);
