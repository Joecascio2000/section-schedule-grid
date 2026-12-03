/**
 * ==============================================================================================
 * CHAFFEY COLLEGE | ACADEMIC SCHEDULE GRID & ROOM CONFLICT ANALYZER
 * ==============================================================================================
 * Author: Antigravity Frontend Web Developer & UI/UX Designer
 * Platform: Pure Client-Side Web Application (100% GitHub Pages Ready)
 * Libraries: SheetJS (XLSX), html2canvas, jsPDF
 *
 * Core Technical Highlights & Data Pipeline:
 * 1. SECTION UNIQUE ID GROUPING:
 *    Academic sections frequently span multiple schedule rows (e.g. Lecture + Lab meetings).
 *    Rows sharing the same `Section Unique ID` and `Section Name` are aggregated into a single
 *    parent Course Section object containing an array of schedule meeting blocks.
 *
 * 2. SCHEDULE - DAYS NUMERICAL MAPPING:
 *    The `Schedule - Days` column uses a numerical format (e.g., "1", "2", "2,4").
 *    Values are comma-split and mapped to day integers:
 *    1 = Monday, 2 = Tuesday, 3 = Wednesday, 4 = Thursday, 5 = Friday, 6 = Saturday, 7 = Sunday.
 *
 * 3. SECTION TRAITS COMMA SPLITTING:
 *    The `Section Traits` column contains comma-separated values (e.g. "Not Basic Skills,In-Person").
 *    Values are trimmed and split into distinct arrays to populate individual filter tags.
 *
 * 4. CONFLICT DETECTION & STACKED CLASSES ENGINE:
 *    - STACKED CLASSES: Two different Section Unique IDs scheduled in the exact same Room on the
 *      same day/time with the SAME instructor. These are cross-listed concurrent courses and are
 *      NOT counted as room conflicts.
 *    - REAL ROOM CONFLICTS: Two different Section Unique IDs in the same Room on the same day/time
 *      with DIFFERENT instructors. These are flagged as scheduling errors.
 *    - DEFAULT TO ISOLATE CONFLICTS ONLY: When "View Room Conflicts" is activated, the grid
 *      immediately isolates only the conflicting sections.
 *
 * 5. VERTICALLY STACKED ROOM MATRIX:
 *    In Room Matrix view, instead of crowding all rooms onto one grid, each Building/Room expands
 *    into its own dedicated weekly calendar grid stacked vertically for clear room-by-room auditing.
 *
 * 6. GENERAL EDUCATION (GE) COVERAGE AUDIT VIEW:
 *    Evaluates GE Pattern and Area coverage for each campus location. Shows only GE sections with
 *    color-coded GE Area badges and identifies unscheduled/missing GE areas.
 * ==============================================================================================
 */

// --- 1. CONSTANTS & DAY MAPPINGS ---
/**
 * Numerical Day Mapping based on College scheduling specifications:
 * 1 = Monday, 2 = Tuesday, 3 = Wednesday, 4 = Thursday,
 * 5 = Friday, 6 = Saturday, 7 = Sunday.
 */
const DAY_MAP = {
  1: { id: 1, name: 'Monday', short: 'Mon' },
  2: { id: 2, name: 'Tuesday', short: 'Tue' },
  3: { id: 3, name: 'Wednesday', short: 'Wed' },
  4: { id: 4, name: 'Thursday', short: 'Thu' },
  5: { id: 5, name: 'Friday', short: 'Fri' },
  6: { id: 6, name: 'Saturday', short: 'Sat' },
  7: { id: 7, name: 'Sunday', short: 'Sun' }
};

// Standard California General Education Areas for Academic Auditing
// Valid Patterns: CalGETC (12 audited areas; 5C hidden) and Chaffey Local (7 audited areas)
const GE_STANDARD_AREAS = {
  'CALGETC': [
    { code: '1A', name: 'English Composition', desc: 'Written Communication', matchAreas: ['1A'] },
    { code: '1B', name: 'Critical Thinking and Composition', desc: 'Critical Thinking', matchAreas: ['1B'] },
    { code: '1C', name: 'Oral Communication', desc: 'Oral Communication / Public Speaking', matchAreas: ['1C'] },
    { code: '2',  name: 'Mathematical Concepts & Quantitative Reasoning', desc: 'Mathematics / Statistics', matchAreas: ['2'] },
    { code: '3A', name: 'Arts', desc: 'Arts, Cinema, Dance, Music, Theater', matchAreas: ['3A'] },
    { code: '3B', name: 'Humanities', desc: 'Literature, Philosophy, World Languages', matchAreas: ['3B'] },
    { code: '4',  name: 'Social and Behavioral Sciences', desc: 'History, Psychology, Sociology, Poli Sci', matchAreas: ['4'] },
    { code: '5A', name: 'Physical Sciences', desc: 'Chemistry, Physics, Astronomy, Geology', matchAreas: ['5A'] },
    { code: '5B', name: 'Biological Sciences', desc: 'Biology, Anatomy, Microbiology, Ecology', matchAreas: ['5B'] },
    { code: '6',  name: 'Ethnic Studies', desc: 'Ethnic Studies', matchAreas: ['6'] },
    { code: 'US-1', name: 'American Institutions: US-1', desc: 'Historical Development of American Institutions & Ideals', matchAreas: ['US-1', 'US1'] },
    { code: 'US-2', name: 'American Institutions: US-2 & US-3', desc: 'US Constitution & Government and CA State & Local Government', matchAreas: ['US-2', 'US2', 'US-3', 'US3'] }
  ],
  'CHAFFEY': [
    { code: '1A', name: 'English Composition', desc: 'Language & Rationality - English Composition', matchAreas: ['1A'] },
    { code: '1B or 1C', name: 'Communication & Analytical Thinking', desc: 'Critical Thinking (1B) or Oral Communication (1C)', matchAreas: ['1B', '1C'] },
    { code: '2',  name: 'Mathematics', desc: 'Mathematics Competency', matchAreas: ['2'] },
    { code: '3A or 3B', name: 'Arts & Humanities', desc: 'Arts (3A) or Humanities (3B)', matchAreas: ['3A', '3B'] },
    { code: '4',  name: 'Social and Behavioral Sciences', desc: 'Social & Behavioral Sciences', matchAreas: ['4'] },
    { code: '5',  name: 'Natural Sciences', desc: 'Physical and Life Sciences', matchAreas: ['5'] },
    { code: '6',  name: 'Ethnic Studies', desc: 'Ethnic Studies', matchAreas: ['6'] }
  ]
};

// Canonical sorting order for General Education areas
const GE_AREA_ORDER = ['1A', '1B', '1C', '2', '3A', '3B', '4', '5', '5A', '5B', '6', 'US-1', 'US1', 'US-2', 'US2', 'US-3', 'US3'];

/**
 * Hardcoded General Education overrides for CSU American Institutions graduation requirements under Cal-GETC:
 * CSU requires: One course from US-1 and one course from US-2 (satisfied by POLS-C1000 which covers both US-2 and US-3).
 * NOTE: These courses are CSU transfer graduation requirements rather than local associate degree requirements,
 * and are untagged in the college SIS. This override attaches them strictly to Cal-GETC.
 * Courses:
 * US-1 (Historical Development of American Institutions and Ideals):
 *   - HIST C1001 (HIST-C1001): United States History to 1877 (3)
 *   - HIST C1002 (HIST-C1002): United States History since 1865 (3)
 *   - HIST 50 (HIST-50): African-American History I (3)
 *   - HIST 51 (HIST-51): African-American History II (3)
 * US-2 (US Constitution and Government) & US-3 (CA State and Local Government):
 *   - POLS C1000 (POLS-C1000): American Government and Politics (3)
 */
const CALGETC_COURSE_OVERRIDES = {
  'HISTC1001': ['US-1'],
  'HISTC1002': ['US-1'],
  'HIST50':    ['US-1'],
  'HIST51':    ['US-1'],
  'POLSC1000': ['US-2', 'US-3']
};

function getCalGetcCourseOverrides(courseStr) {
  if (!courseStr) return null;
  const key = String(courseStr).toUpperCase().replace(/[^A-Z0-9]/g, '');
  return CALGETC_COURSE_OVERRIDES[key] || null;
}

function applyCalGetcOverridesToSection(sec) {
  if (!sec || !sec.course) return;
  const overrideAreas = getCalGetcCourseOverrides(sec.course);
  if (!overrideAreas || overrideAreas.length === 0) return;

  if (!sec.geAssociations) sec.geAssociations = [];
  if (!sec.gePatternAreaMap) sec.gePatternAreaMap = { 'CALGETC': new Set(), 'CHAFFEY': new Set() };
  if (!sec.gePatternAreaMap['CALGETC']) sec.gePatternAreaMap['CALGETC'] = new Set();
  if (!sec.generalEdPattern) sec.generalEdPattern = [];
  if (!sec.generalEdArea) sec.generalEdArea = [];

  if (!sec.generalEdPattern.includes('CALGETC')) {
    sec.generalEdPattern.push('CALGETC');
  }

  overrideAreas.forEach(areaCode => {
    const exists = sec.geAssociations.some(p => p.pattern === 'CALGETC' && p.area === areaCode);
    if (!exists) {
      sec.geAssociations.push({ pattern: 'CALGETC', area: areaCode });
    }
    sec.gePatternAreaMap['CALGETC'].add(areaCode);
    if (!sec.generalEdArea.includes(areaCode)) {
      sec.generalEdArea.push(areaCode);
    }
  });
}

function sortGeAreas(areas) {
  return Array.from(areas).sort((a, b) => {
    const idxA = GE_AREA_ORDER.indexOf(a);
    const idxB = GE_AREA_ORDER.indexOf(b);
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;
    return a.localeCompare(b);
  });
}

function formatGePatternLabel(pattern) {
  if (pattern === 'CALGETC') return 'CalGETC';
  if (pattern === 'CHAFFEY') return 'Chaffey Local';
  return pattern;
}

function formatGeAreaLabel(area) {
  return `Area ${area}`;
}

/**
 * Format a section's sanitized GE Pattern & Area associations for popovers and modals,
 * suppressing any references to CSU, CSUGE, or IGETC.
 */
function formatSectionGeInfo(sec) {
  if (!sec || !sec.geAssociations || sec.geAssociations.length === 0) {
    return {
      patternsFormatted: 'None',
      areasFormatted: 'None',
      combinedFormatted: 'None'
    };
  }

  const calAreas = Array.from((sec.gePatternAreaMap && sec.gePatternAreaMap['CALGETC']) || []);
  const chafAreas = Array.from((sec.gePatternAreaMap && sec.gePatternAreaMap['CHAFFEY']) || []);

  const patternsList = [];
  const parts = [];

  if (calAreas.length > 0) {
    patternsList.push('CalGETC');
    parts.push(`CalGETC (Area ${sortGeAreas(calAreas).join(', ')})`);
  }
  if (chafAreas.length > 0) {
    patternsList.push('Chaffey Local');
    parts.push(`Chaffey Local (Area ${sortGeAreas(chafAreas).join(', ')})`);
  }

  const uniqueAreas = sortGeAreas(new Set([...calAreas, ...chafAreas]));

  return {
    patternsFormatted: patternsList.join(', ') || 'None',
    areasFormatted: uniqueAreas.map(a => `Area ${a}`).join(', ') || 'None',
    combinedFormatted: parts.join(' • ') || 'None'
  };
}

/**
 * DATA NORMALIZATION HELPERS:
 * Consistent normalization for Location (Campuses), Schedule - Buildings, and ACCs.
 */

// 1. Location (Campus) Normalization:
// "Chino" -> "Chino Campus", "Fontana Center" -> "Fontana Campus", "Rancho Campus" -> "Rancho Campus", "Online" -> "Online Class"
function normalizeLocation(rawLoc) {
  if (!rawLoc) return '';
  const s = String(rawLoc).trim();
  const lower = s.toLowerCase();
  if (lower === 'chino' || lower === 'chino campus') return 'Chino Campus';
  if (lower === 'fontana center' || lower === 'fontana' || lower === 'fontana campus') return 'Fontana Campus';
  if (lower === 'rancho' || lower === 'rancho campus') return 'Rancho Campus';
  if (lower === 'online' || lower === 'online class' || lower === 'online classes') return 'Online Class';
  return s;
}

/**
 * Computes a numeric sort key for academic terms to ensure proper chronological order:
 * e.g., 2026/SU (Summer 2026) -> 2026/FA (Fall 2026) -> 2027/SP (Spring 2027).
 * Winter/Intercession (WI: 1), Spring (SP: 2), Summer (SU: 3), Fall (FA: 4).
 */
function getTermSortKey(termStr) {
  if (!termStr) return 999999;
  const s = String(termStr).trim().toUpperCase();
  const m = s.match(/(\d{4})[/-]?([A-Z]+)/) || s.match(/([A-Z]+)[/-]?(\d{4})/);
  if (m) {
    let year = 0;
    let sem = '';
    if (/^\d{4}$/.test(m[1])) {
      year = parseInt(m[1], 10);
      sem = m[2];
    } else {
      year = parseInt(m[2], 10);
      sem = m[1];
    }
    const semWeights = {
      'WI': 1, 'W': 1, 'WINTER': 1,
      'SP': 2, 'SPRING': 2,
      'SU': 3, 'SUMMER': 3, 'SUM': 3,
      'FA': 4, 'FALL': 4
    };
    const semWeight = semWeights[sem] || 5;
    return year * 10 + semWeight;
  }
  return s;
}

function sortTerms(termsList) {
  return Array.from(termsList).sort((a, b) => {
    const keyA = getTermSortKey(a);
    const keyB = getTermSortKey(b);
    if (typeof keyA === 'number' && typeof keyB === 'number') {
      return keyA - keyB;
    }
    return String(a).localeCompare(String(b));
  });
}

// 2. Schedule - Building Normalization:
// "G" -> "Gym" (desc: "Gymnasium"), "Via" -> "Canvas" (desc: "Online")
function normalizeBuilding(bldgRaw, descRaw) {
  let bldg = String(bldgRaw || '').trim();
  let desc = String(descRaw || '').trim();

  const bldgUpper = bldg.toUpperCase();
  if (bldgUpper === 'G') {
    bldg = 'Gym';
    if (!desc || desc.toUpperCase() === 'G') desc = 'Gymnasium';
  } else if (bldgUpper === 'VIA') {
    bldg = 'Canvas';
    if (!desc || desc.toUpperCase() === 'VIA') desc = 'Online';
  }

  return { building: bldg, buildingDesc: desc };
}

// Format Building Dropdown and filter labels (e.g. "BE - Business Education")
function formatBuildingDropdownLabel(bldg, desc) {
  if (!bldg) return '';
  if (desc && desc.toLowerCase() !== bldg.toLowerCase()) {
    return `${bldg} - ${desc}`;
  }
  return bldg;
}

// 3. ACC (Academic & Career Community) Normalization:
// Normalizes variations (including "-Chino" variants) to the 8 standard categories
const STANDARD_ACCS = [
  'ACD: Arts, Communication, and Design',
  'BTH: Business, Technology, and Hospitality',
  'HW: Health and Wellness',
  'MIT: Manufacturing, Industrial Design, and Transportation',
  'PCS: Public Service, Culture, and Society',
  'STEM: Science, Technology, Engineering, and Mathematics',
  'Counseling and Matriculation',
  'Athletics'
];

function normalizeAcc(rawAcc) {
  if (!rawAcc) return '';
  let s = String(rawAcc).trim();
  const parts = s.split(',').map(p => p.trim()).filter(Boolean);
  if (parts.length > 0) {
    s = parts[0];
  }

  const sl = s.toLowerCase();

  // ACD: Arts, Communication, and Design (including -Chino variant)
  if (sl.includes('art') || sl.includes('communication') || sl.startsWith('acd')) {
    return 'ACD: Arts, Communication, and Design';
  }

  // BTH: Business, Technology, and Hospitality (including -Chino variant)
  if (sl.includes('business') || sl.includes('hosp') || sl.startsWith('bth')) {
    return 'BTH: Business, Technology, and Hospitality';
  }

  // HW: Health and Wellness
  if (sl.includes('health') || sl.includes('wellness') || sl.startsWith('hw')) {
    return 'HW: Health and Wellness';
  }

  // MIT: Manufacturing, Industrial Design, and Transportation
  if (sl.includes('manufacturing') || sl.includes('transportation') || sl.includes('ind design') || sl.startsWith('mit')) {
    return 'MIT: Manufacturing, Industrial Design, and Transportation';
  }

  // PCS: Public Service, Culture, and Society
  if (sl.includes('public service') || sl.includes('society') || sl.includes('culture') || sl.startsWith('pcs')) {
    return 'PCS: Public Service, Culture, and Society';
  }

  // STEM: Science, Technology, Engineering, and Mathematics
  if (sl.includes('stem') || sl.includes('science') || sl.includes('math') || sl.includes('engineering')) {
    return 'STEM: Science, Technology, Engineering, and Mathematics';
  }

  // Counseling and Matriculation
  if (sl.includes('counseling') || sl.includes('matriculation')) {
    return 'Counseling and Matriculation';
  }

  // Athletics
  if (sl.includes('athletic') || sl.includes('kinesiology')) {
    return 'Athletics';
  }

  return s;
}

function sortAccs(accList) {
  return Array.from(accList).sort((a, b) => {
    const idxA = STANDARD_ACCS.indexOf(a);
    const idxB = STANDARD_ACCS.indexOf(b);
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;
    return a.localeCompare(b);
  });
}

// Built-in Dataset matching Schedule Sections Building-Room Grids.xlsx
// Enriched with stacked classes and multi-campus GE sections for full feature demonstration
const BUILT_IN_DATASET = [
  {
    "Section Unique ID": "210928",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-40",
    "Section Name": "FASHD-40-48898",
    "Section Number": "48898",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Rhodes, Linda",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "12:00:00 PM",
    "Schedule - End Time": "12:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210928",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-40",
    "Section Name": "FASHD-40-48898",
    "Section Number": "48898",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Rhodes, Linda",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "1:00:00 PM",
    "Schedule - End Time": "3:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  // STACKED CLASS EXAMPLE: FASHD-45 meets at the same time & room as FASHD-40 with SAME instructor (Rhodes, Linda)
  {
    "Section Unique ID": "210929",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-45",
    "Section Name": "FASHD-45-48900",
    "Section Number": "48900",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Rhodes, Linda",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "1:00:00 PM",
    "Schedule - End Time": "3:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210954",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-40",
    "Section Name": "FASHD-40-48924",
    "Section Number": "48924",
    "Location": "Chino Campus",
    "Day or Evening": "E",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Zero Textbook Cost ($0),ZTC; Inst mat free to stu",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Kim, Hyo Jeong",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "6:00:00 PM",
    "Schedule - End Time": "6:50:00 PM",
    "Schedule - Days": "4",
    "Schedule - Start Date": "Aug 20, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210954",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-40",
    "Section Name": "FASHD-40-48924",
    "Section Number": "48924",
    "Location": "Chino Campus",
    "Day or Evening": "E",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Zero Textbook Cost ($0),ZTC; Inst mat free to stu",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Kim, Hyo Jeong",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "7:00:00 PM",
    "Schedule - End Time": "9:50:00 PM",
    "Schedule - Days": "4",
    "Schedule - Start Date": "Aug 20, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210963",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-42",
    "Section Name": "FASHD-42-48933",
    "Section Number": "48933",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Green, Jasmine",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "9:30:00 AM",
    "Schedule - End Time": "10:20:00 AM",
    "Schedule - Days": "5",
    "Schedule - Start Date": "Aug 21, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210963",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-42",
    "Section Name": "FASHD-42-48933",
    "Section Number": "48933",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Green, Jasmine",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "10:30:00 AM",
    "Schedule - End Time": "1:20:00 PM",
    "Schedule - Days": "5",
    "Schedule - Start Date": "Aug 21, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "210994",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-470",
    "Section Name": "FASHD-470-48964",
    "Section Number": "48964",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Gomez, Lylia",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "206",
    "Schedule - Start Time": "12:00:00 PM",
    "Schedule - End Time": "2:50:00 PM",
    "Schedule - Days": "4",
    "Schedule - Start Date": "Aug 20, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "211007",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-61",
    "Section Name": "FASHD-61-48977",
    "Section Number": "48977",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Zero Textbook Cost ($0),ZTC; No assc inst materia",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Rhodes, Linda",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "9:30:00 AM",
    "Schedule - End Time": "11:20:00 AM",
    "Schedule - Days": "1",
    "Schedule - Start Date": "Aug 17, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "211007",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-61",
    "Section Name": "FASHD-61-48977",
    "Section Number": "48977",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Zero Textbook Cost ($0),ZTC; No assc inst materia",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Rhodes, Linda",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "11:30:00 AM",
    "Schedule - End Time": "2:20:00 PM",
    "Schedule - Days": "1",
    "Schedule - Start Date": "Aug 17, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "211058",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Merchandising",
    "Course": "FASHM-60",
    "Section Name": "FASHM-60-49027",
    "Section Number": "49027",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Early 14-Week",
    "Modality": "In-Person",
    "Number of Weeks": 14,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,In-Person,Traditional Textbook,Early 14-Week Class",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Johnson, Tara",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "206",
    "Schedule - Start Time": "9:30:00 AM",
    "Schedule - End Time": "11:05:00 AM",
    "Schedule - Days": "2,4",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Nov 10, 2026"
  },
  {
    "Section Unique ID": "213779",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-72",
    "Section Name": "FASHD-72-51708",
    "Section Number": "51708",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "14-Week",
    "Modality": "In-Person",
    "Number of Weeks": 14,
    "Section Traits": "14-Week Class,In-Person,Not Basic Skills,Not Coop Work Experience,Zero Textbook Cost ($0),ZTC; No-cost OER",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Green, Jasmine",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "3:00:00 PM",
    "Schedule - End Time": "4:05:00 PM",
    "Schedule - Days": "1",
    "Schedule - Start Date": "Sep 9, 2026",
    "Schedule - End Date": "Dec 9, 2026"
  },
  {
    "Section Unique ID": "213779",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-72",
    "Section Name": "FASHD-72-51708",
    "Section Number": "51708",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "14-Week",
    "Modality": "In-Person",
    "Number of Weeks": 14,
    "Section Traits": "14-Week Class,In-Person,Not Basic Skills,Not Coop Work Experience,Zero Textbook Cost ($0),ZTC; No-cost OER",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Green, Jasmine",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "4:05:00 PM",
    "Schedule - End Time": "5:20:00 PM",
    "Schedule - Days": "1",
    "Schedule - Start Date": "Sep 9, 2026",
    "Schedule - End Date": "Dec 9, 2026"
  },
  {
    "Section Unique ID": "213779",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Fashion Design",
    "Course": "FASHD-72",
    "Section Name": "FASHD-72-51708",
    "Section Number": "51708",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "14-Week",
    "Modality": "In-Person",
    "Number of Weeks": 14,
    "Section Traits": "14-Week Class,In-Person,Not Basic Skills,Not Coop Work Experience,Zero Textbook Cost ($0),ZTC; No-cost OER",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Green, Jasmine",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHCM",
    "Schedule - Building Description": "Chino Community Center Bldg",
    "Schedule - Room": "203",
    "Schedule - Start Time": "3:00:00 PM",
    "Schedule - End Time": "5:20:00 PM",
    "Schedule - Days": "3",
    "Schedule - Start Date": "Sep 9, 2026",
    "Schedule - End Date": "Dec 9, 2026"
  },
  // Chino Campus GE Courses (Covering Area 1C, Area 1A, Area 3A)
  {
    "Section Unique ID": "209114",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Communication Studies",
    "Course": "COMM-C1000",
    "Section Name": "COMM-C1000-47109",
    "Section Number": "47109",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "14-Week",
    "Modality": "In-Person",
    "Number of Weeks": 14,
    "Section Traits": "Not Basic Skills,Not Coop Work Experience,Local GE Math Comp Only,In-Person,14-Week Class,Zero Textbook Cost ($0),ZTC; Mix of No-Cost",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "1C,1C",
    "Faculty Name": "Ith, Phatana",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instruction Bldg",
    "Schedule - Room": "241",
    "Schedule - Start Time": "9:00:00 AM",
    "Schedule - End Time": "10:50:00 AM",
    "Schedule - Days": "2,4",
    "Schedule - Start Date": "Sep 8, 2026",
    "Schedule - End Date": "Dec 11, 2026"
  },
  {
    "Section Unique ID": "209115",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Art",
    "Course": "ART-10",
    "Section Name": "ART-10-47200",
    "Section Number": "47200",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Zero Textbook Cost ($0)",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "3A,3A",
    "Faculty Name": "Gale, Robert",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instruction Bldg",
    "Schedule - Room": "120",
    "Schedule - Start Time": "11:00:00 AM",
    "Schedule - End Time": "12:20:00 PM",
    "Schedule - Days": "2,4",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "209116",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "English",
    "Course": "ENGL-1A",
    "Section Name": "ENGL-1A-47300",
    "Section Number": "47300",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "1A,1A",
    "Faculty Name": "Alvarez, Maria",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instruction Bldg",
    "Schedule - Room": "240",
    "Schedule - Start Time": "9:00:00 AM",
    "Schedule - End Time": "10:50:00 AM",
    "Schedule - Days": "1,3",
    "Schedule - Start Date": "Aug 17, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  // Rancho Campus GE Sections
  {
    "Section Unique ID": "220101",
    "Term": "2026/FA",
    "ACC": "STEM: Science, Technology, Engineering, and Mathematics",
    "Subject": "Mathematics",
    "Course": "MATH-25",
    "Section Name": "MATH-25-50111",
    "Section Number": "50111",
    "Location": "Rancho Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "Not Basic Skills,In-Person,Transferable to UC/CSU,Zero Textbook Cost ($0)",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "2,2",
    "Faculty Name": "Brouwer, Peter",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "VSS",
    "Schedule - Building Description": "Vocational & Student Support",
    "Schedule - Room": "101",
    "Schedule - Start Time": "10:00:00 AM",
    "Schedule - End Time": "11:50:00 AM",
    "Schedule - Days": "1,3",
    "Schedule - Start Date": "Aug 17, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "220102",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "English",
    "Course": "ENGL-1A",
    "Section Name": "ENGL-1A-50222",
    "Section Number": "50222",
    "Location": "Rancho Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "CALGETC",
    "General Ed Area": "1A",
    "Faculty Name": "Miller, Sarah",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "WH",
    "Schedule - Building Description": "Wargin Hall",
    "Schedule - Room": "140",
    "Schedule - Start Time": "1:00:00 PM",
    "Schedule - End Time": "2:50:00 PM",
    "Schedule - Days": "2,4",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  // Evening & Weekend Sections Demo
  {
    "Section Unique ID": "224501",
    "Term": "2026/FA",
    "ACC": "PCS: Public Service, Culture, and Society",
    "Subject": "Psychology",
    "Course": "PSYCH-1",
    "Section Name": "PSYCH-1-51204",
    "Section Number": "51204",
    "Location": "Chino Campus",
    "Day or Evening": "E",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Evening Class,Zero Textbook Cost ($0)",
    "General Ed Pattern": "CALGETC",
    "General Ed Area": "CalGETC,4",
    "Faculty Name": "Alvarez, Marco",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "101",
    "Schedule - Start Time": "6:00:00 PM",
    "Schedule - End Time": "8:50:00 PM",
    "Schedule - Days": "1,3",
    "Schedule - Start Date": "Aug 17, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "224502",
    "Term": "2026/FA",
    "ACC": "ACD: Arts, Communication, and Design",
    "Subject": "Art",
    "Course": "ART-10",
    "Section Name": "ART-10-51402",
    "Section Number": "51402",
    "Location": "Chino Campus",
    "Day or Evening": "E",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Friday Class,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "CALGETC",
    "General Ed Area": "CalGETC,3A",
    "Faculty Name": "Ramirez, Elena",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "102",
    "Schedule - Start Time": "4:30:00 PM",
    "Schedule - End Time": "7:20:00 PM",
    "Schedule - Days": "5",
    "Schedule - Start Date": "Aug 21, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "224503",
    "Term": "2026/FA",
    "ACC": "STEM: Science, Technology, Engineering, and Mathematics",
    "Subject": "Biology",
    "Course": "BIOL-10",
    "Section Name": "BIOL-10-51610",
    "Section Number": "51610",
    "Location": "Rancho Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Weekend College,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "CALGETC",
    "General Ed Area": "CalGETC,5B",
    "Faculty Name": "Chen, David",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "WH",
    "Schedule - Building Description": "Wargin Hall",
    "Schedule - Room": "140",
    "Schedule - Start Time": "9:00:00 AM",
    "Schedule - End Time": "12:10:00 PM",
    "Schedule - Days": "6",
    "Schedule - Start Date": "Aug 22, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  // Multi-Instructor Program Stacking Demo (DENTAL Stack vs RADTEC Conflict)
  {
    "Section Unique ID": "225101",
    "Term": "2026/FA",
    "ACC": "STEM: Science, Technology, Engineering, and Mathematics",
    "Subject": "Dental Assisting",
    "Course": "DENTAL-100",
    "Section Name": "DENTAL-100-52010",
    "Section Number": "52010",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Dental Clinic Cohort,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Warren, James",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "101",
    "Schedule - Start Time": "2:00:00 PM",
    "Schedule - End Time": "3:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "225102",
    "Term": "2026/FA",
    "ACC": "STEM: Science, Technology, Engineering, and Mathematics",
    "Subject": "Dental Assisting",
    "Course": "DENTAL-102",
    "Section Name": "DENTAL-102-52012",
    "Section Number": "52012",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Dental Clinic Cohort,Low-Cost Textbook (<$50)",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Nguyen, Tina",
    "Schedule - Instruction Type": "Lab; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "101",
    "Schedule - Start Time": "2:00:00 PM",
    "Schedule - End Time": "3:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "225103",
    "Term": "2026/FA",
    "ACC": "STEM: Science, Technology, Engineering, and Mathematics",
    "Subject": "Radiologic Technology",
    "Course": "RADTEC-10",
    "Section Name": "RADTEC-10-52020",
    "Section Number": "52020",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Section Traits": "In-Person,Radiologic Clinic",
    "General Ed Pattern": "",
    "General Ed Area": "",
    "Faculty Name": "Davis, Robert",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "101",
    "Schedule - Start Time": "3:00:00 PM",
    "Schedule - End Time": "4:50:00 PM",
    "Schedule - Days": "2",
    "Schedule - Start Date": "Aug 18, 2026",
    "Schedule - End Date": "Dec 18, 2026"
  },
  {
    "Section Unique ID": "226001",
    "Term": "2027/SP",
    "ACC": "BTH: Business, Technology, and Hospitality",
    "Subject": "Business",
    "Course": "BUS-10",
    "Title": "Introduction to Business",
    "Section Name": "BUS-10-61001",
    "Section Number": "61001",
    "Location": "Online Class",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "Online",
    "Number of Weeks": 18,
    "Capacity": 40,
    "Active Students": 38,
    "Total Hours": 54,
    "Estimated FTES": 3.9,
    "Section Traits": "Online,Zero Textbook Cost ($0)",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "4,4",
    "Faculty Name": "Casillas, Marcus",
    "Schedule - Instruction Type": "Online Lec; Canvas",
    "Schedule - Building": "Canvas",
    "Schedule - Building Description": "Online",
    "Schedule - Room": "ONLINE",
    "Schedule - Start Time": "",
    "Schedule - End Time": "",
    "Schedule - Days": "",
    "Schedule - Start Date": "Jan 12, 2027",
    "Schedule - End Date": "May 15, 2027"
  },
  {
    "Section Unique ID": "226002",
    "Term": "2027/SP",
    "ACC": "BTH: Business, Technology, and Hospitality",
    "Subject": "Business",
    "Course": "BUS-10",
    "Title": "Introduction to Business",
    "Section Name": "BUS-10-61002",
    "Section Number": "61002",
    "Location": "Chino Campus",
    "Day or Evening": "D",
    "Calendar Session": "Full-Term",
    "Modality": "In-Person",
    "Number of Weeks": 18,
    "Capacity": 35,
    "Active Students": 32,
    "Total Hours": 54,
    "Estimated FTES": 3.3,
    "Section Traits": "In-Person",
    "General Ed Pattern": "CHAFFEY,CALGETC",
    "General Ed Area": "4,4",
    "Faculty Name": "Casillas, Marcus",
    "Schedule - Instruction Type": "Lec; Required In-Person Mtgs",
    "Schedule - Building": "CHMB",
    "Schedule - Building Description": "Chino Main Instructional Bldg",
    "Schedule - Room": "102",
    "Schedule - Start Time": "9:30:00 AM",
    "Schedule - End Time": "10:50:00 AM",
    "Schedule - Days": "2,4",
    "Schedule - Start Date": "Jan 12, 2027",
    "Schedule - End Date": "May 15, 2027"
  }
];

const SPREADSHEET_EXACT_DATASET = BUILT_IN_DATASET.slice(0, 14);
const MULTI_CAMPUS_DATASET = BUILT_IN_DATASET;

// --- 2. APPLICATION STATE ---
const appState = {
  rawRows: [],             // All parsed spreadsheet rows
  sections: [],            // Grouped parent course objects
  filteredSections: [],    // Currently matched parent course objects after all active filters
  scheduleBlocks: [],      // Flattened list of individual day meeting occurrences
  filteredBlocks: [],      // Currently displayed meeting blocks after filtering
  conflicts: [],           // List of detected real room conflicts (different instructors)
  stackedPairs: [],        // List of detected stacked classes (same instructor or known cohort program)
  isConflictMode: false,   // "View Room Conflicts" toggle state
  conflictsOnly: true,     // Default to Isolate Conflicts Only when conflict mode is active!
  daySpan: 'active',       // Default to Active Days: only days with scheduled classes in view
  layoutMode: 'room',      // Default to Room View rather than Day View
  geSubLayout: 'room',     // Default GE Coverage grid view to Room View
  eveningSubLayout: 'room',// Default Evening Coverage grid view to Room View
  fasttrackSubLayout: 'room', // Default Fast-Track Coverage grid view to Room View
  fasttrackActiveTab: 'all',  // Default to showing all Fast-Track audit items (pairs and unpaired)
  efficiencySubLayout: 'room', // Default Efficiency grid view to Room View
  efficiencyActiveTab: 'all',  // Default to showing all Efficiency audit items
  currentEfficiencyAnalysis: null,
  waitlistSubLayout: 'room',   // Default Waitlist grid view to Room View
  waitlistActiveTab: 'all',    // 'all', 'actionable', 'absorb', 'monitor'
  waitlistModalityFilter: 'all', // 'all', 'Online', 'In-Person', 'Hybrid'
  waitlistSearchQuery: '',
  currentWaitlistAnalysis: null,
  ztcSubLayout: 'room',        // Default ZTC grid view to Room View
  ztcMetricMode: 'both',       // 'both', 'unique', 'sections'
  ztcSortBy: 'unique_ztc_desc',// 'unique_ztc_desc', 'sec_ztc_desc', 'lct_desc', 'trad_desc', 'unscheduled_desc', 'title_asc'
  ztcDegreeFilter: 'all',      // 'all', 'associate', 'certificate'
  ztcSearchQuery: '',
  ztcSelectedProgram: '',      // Selected Program ID for course-by-course breakdown
  ztcCourseTab: 'all',         // 'all', 'trad_only', 'unscheduled', 'ztc', 'lct'
  ztcSelectedCourse: '',       // Optional course filter within selected program for grid below
  currentZtcAnalysis: null,
  programCoverageSubLayout: 'room',  // Default to Room View ('day', 'room')
  programCoverageActiveTab: 'chains',// 'chains', 'all', 'missing', 'scheduled', 'ge'
  programCoverageSelectedProgram: '',// Selected Program ID (e.g. 'S078 - Business Administration...')
  programCoverageSelectedTerms: null,// null = follow sidebar Term filter; Set = custom selected terms in Program Coverage
  programCoverageActivePathway: 'optimal', // 'optimal', 'daytime', 'evening', 'alternate'
  programCoverageMaxPerTerm: 0,      // 0 = No Limit (conflicts only), or max courses per semester
  programCoverageTravelBuffer: 30,   // Minutes required between physical meetings at different campuses
  programCoverageCatalogSearch: '',  // Search query in catalog view
  programCoverageDegreeFilter: 'all',// 'all', 'associate', 'certificate'
  programCoverageCatalogStatusFilter: 'all', // 'all', 'conflict_limited', 'full_offered', 'full_completable', etc.
  programCoverageCatalogSort: 'offering_desc', // 'offering_desc', 'completable_desc', 'gap_desc', 'courses_desc', 'title_asc'
  currentProgramCoverageAnalysis: null,
  geActivePattern: 'CALGETC', // Active pattern for GE Coverage audit
  geShowMissingOnly: false,
  filters: {
    term: '',
    search: '',
    location: '',
    building: '',
    room: '',
    dayEvening: new Set(),
    geArea: new Set(),
    gePattern: new Set(),
    program: new Set(),
    acc: new Set(),
    subject: new Set(),
    course: new Set(),
    modality: new Set(),
    session: new Set(),
    traits: new Set()
  },
  programs: new Map(),           // Map of programId -> { id, code, title, isAssociate, courses: Set() }
  courseToProgramsMap: new Map() // Map of courseName -> Set of programIds
};

// --- 2.5 PROGRAM OF STUDY DATA & MAPPING ---

/**
 * Helper to retrieve scheduled sections matching a program course requirement.
 * Accommodates work experience courses coded with 'ABCD' (e.g., ID-482ABCD),
 * which can be satisfied by any of the scheduled broken out variants:
 * ID-482A, ID-482B, ID-482C, or ID-482D.
 */
function getMatchingScheduledSectionsForProgramCourse(courseReq, courseSecMap) {
  if (!courseReq || !courseSecMap) return [];
  const reqNorm = String(courseReq).trim().toUpperCase();

  if (reqNorm.endsWith('ABCD')) {
    const base = reqNorm.slice(0, -4);
    const variants = [reqNorm, `${base}A`, `${base}B`, `${base}C`, `${base}D`];
    const found = [];
    const seenSecIds = new Set();
    variants.forEach(v => {
      const list = courseSecMap.get(v) || [];
      list.forEach(sec => {
        if (!seenSecIds.has(sec.sectionUniqueId)) {
          seenSecIds.add(sec.sectionUniqueId);
          found.push(sec);
        }
      });
    });
    return found;
  }

  return courseSecMap.get(reqNorm) || [];
}

/**
 * Checks if a scheduled section course matches a program requirement,
 * including ABCD work experience course variants (e.g. ID-482A satisfies ID-482ABCD).
 */
function isCourseSatisfyingProgramRequirement(secCourse, reqCourse) {
  if (!secCourse || !reqCourse) return false;
  const s = String(secCourse).trim().toUpperCase();
  const r = String(reqCourse).trim().toUpperCase();
  if (s === r) return true;
  if (r.endsWith('ABCD')) {
    const base = r.slice(0, -4);
    if (s === `${base}A` || s === `${base}B` || s === `${base}C` || s === `${base}D`) return true;
  }
  return false;
}

/**
 * Applies a list of program objects to appState.programs and appState.courseToProgramsMap.
 * Program object structure: { id, code, title, isAssociate, courses: string[] }
 */
function applyProgramData(programData) {
  if (!programData) return;
  const programArray = Array.isArray(programData) ? programData : Object.values(programData);
  if (!Array.isArray(programArray) || programArray.length === 0) return;

  const progMap = new Map();
  const courseMap = new Map();

  programArray.forEach(p => {
    const code = String(p.code || '').trim();
    const title = String(p.title || '').trim();
    const pId = p.id || `${code} - ${title}`;
    const isAssociate = p.isAssociate !== undefined
      ? Boolean(p.isAssociate)
      : (code.toUpperCase().startsWith('A') || code.toUpperCase().startsWith('S'));

    const coursesSet = new Set();
    (p.courses || []).forEach(c => {
      const cNorm = String(c).trim().toUpperCase();
      if (cNorm) coursesSet.add(cNorm);
    });

    progMap.set(pId, {
      id: pId,
      code: code,
      title: title,
      isAssociate: isAssociate,
      courses: coursesSet
    });

    coursesSet.forEach(c => {
      if (!courseMap.has(c)) {
        courseMap.set(c, new Set());
      }
      courseMap.get(c).add(pId);

      // If work experience course ends with ABCD (e.g. ID-482ABCD), also map individual scheduled variants
      if (c.endsWith('ABCD')) {
        const base = c.slice(0, -4);
        ['A', 'B', 'C', 'D'].forEach(suffix => {
          const variant = `${base}${suffix}`;
          if (!courseMap.has(variant)) {
            courseMap.set(variant, new Set());
          }
          courseMap.get(variant).add(pId);
        });
      }
    });
  });

  appState.programs = progMap;
  appState.courseToProgramsMap = courseMap;
  populateFilterControls();
}

/**
 * Parses raw JSON rows from a Program Summary CSV or XLSX file.
 * Rows must match active programs and combine Local Code + Program Entity Title.
 */
function parseProgramSummaryRows(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return [];

  const programMap = new Map();

  rows.forEach(row => {
    const status = String(row['Program Status'] || '').trim();
    if (status.toLowerCase() !== 'active') return;

    const code = String(row['Local Code'] || '').trim();
    const title = String(row['Program Entity Title'] || '').trim();
    if (!code || !title) return;

    const progId = `${code} - ${title}`;
    const codeUpper = code.toUpperCase();
    const isAssociate = codeUpper.startsWith('A') || codeUpper.startsWith('S');

    if (!programMap.has(progId)) {
      programMap.set(progId, {
        id: progId,
        code: code,
        title: title,
        isAssociate: isAssociate,
        courses: []
      });
    }

    const subj = String(row['Program_Course Block_Course Block Item Course Subject Code'] || '').trim().toUpperCase();
    const num = String(row['Program_Course Block_Course Block Item Course Number'] || '').trim().toUpperCase();

    if (subj && num) {
      const crse = `${subj}-${num}`;
      const progObj = programMap.get(progId);
      if (!progObj.courses.includes(crse)) {
        progObj.courses.push(crse);
      }
    }
  });

  return Array.from(programMap.values());
}

/**
 * Auto-loads program data on startup with zero-maintenance auto-discovery:
 * 1. Checks window.CHAFFEY_PROGRAM_DATA (from program-data.js) for instant offline loading.
 * 2. Checks localStorage cache for any previously parsed latest CSV.
 * 3. On GitHub Pages / web servers: Queries GitHub REST API to auto-discover any new 'Program Summary*.csv' file!
 * 4. On local dev servers (Python, Node, Live Server): Auto-scans directory listing for 'Program Summary*.csv'.
 * 5. Falls back to standard candidate filenames.
 */
async function loadProgramSummaryData() {
  // Step 1: Immediately apply pre-bundled program data for instant startup
  if (window.CHAFFEY_PROGRAM_DATA) {
    applyProgramData(window.CHAFFEY_PROGRAM_DATA);
  }

  // Check localStorage cache
  try {
    const cached = localStorage.getItem('chaffey_program_cache');
    if (cached) {
      const parsedCache = JSON.parse(cached);
      if (Array.isArray(parsedCache) && parsedCache.length > 0) {
        applyProgramData(parsedCache);
      }
    }
  } catch (_) {}

  // Step 2: Auto-discover Program Summary CSV files dynamically if served over HTTP/HTTPS
  if (window.location.protocol === 'http:' || window.location.protocol === 'https:') {
    let candidateUrls = [
      'Program Summary.csv',
      'program-summary.csv',
      'Program Summary 2026-10-19_112619.csv'
    ];

    // Method A: Auto-discovery via GitHub repository contents API (works on GitHub Pages and online)
    try {
      const ghRepoUrl = 'https://api.github.com/repos/Joecascio2000/section-schedule-grid/contents/';
      const ghResp = await fetch(ghRepoUrl);
      if (ghResp.ok) {
        const ghFiles = await ghResp.json();
        if (Array.isArray(ghFiles)) {
          const matching = ghFiles.filter(f => f.name && /^program\s*summary.*\.csv$/i.test(f.name));
          matching.sort((a, b) => b.name.localeCompare(a.name));
          const ghUrls = matching.map(f => f.download_url || f.name);
          candidateUrls = Array.from(new Set([...ghUrls, ...candidateUrls]));
        }
      }
    } catch (_) {}

    // Method B: Auto-discovery via local server directory listing (e.g. Python http.server or Live Server)
    try {
      const dirResp = await fetch('./');
      if (dirResp.ok) {
        const dirHtml = await dirResp.text();
        const matches = dirHtml.match(/href=["']([^"']*program\s*summary[^"']*\.csv)["']/gi);
        if (matches) {
          const discovered = matches.map(m => decodeURIComponent(m.replace(/^href=["']|["']$/g, '')));
          discovered.sort((a, b) => b.localeCompare(a));
          candidateUrls = Array.from(new Set([...discovered, ...candidateUrls]));
        }
      }
    } catch (_) {}

    // Step 3: Fetch and parse the latest candidate CSV
    for (const url of candidateUrls) {
      try {
        const resp = await fetch(url);
        if (resp.ok) {
          const csvText = await resp.text();
          if (typeof XLSX !== 'undefined') {
            const wb = XLSX.read(csvText, { type: 'string' });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
            if (jsonRows.length > 0) {
              const parsed = parseProgramSummaryRows(jsonRows);
              if (parsed.length > 0) {
                applyProgramData(parsed);
                try {
                  localStorage.setItem('chaffey_program_cache', JSON.stringify(parsed));
                } catch (_) {}
                console.log(`[Auto-Loader] Loaded ${parsed.length} active programs from ${url}`);
                break;
              }
            }
          }
        }
      } catch (_) {}
    }
  }
}

/**
 * Formats Day or Evening codes (e.g. 'D' -> 'Day (D)', 'E' -> 'Evening (E)')
 */
function formatDayEveningLabel(val) {
  if (!val) return 'Unspecified';
  const upper = String(val).trim().toUpperCase();
  if (upper === 'D' || upper === 'DAY') return 'Day (D)';
  if (upper === 'E' || upper === 'EVENING') return 'Evening (E)';
  return val;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

// --- 3. TIME PARSING & FORMATTING UTILITIES ---

function parseTimeToMinutes(val) {
  if (val === null || val === undefined || val === '') return null;

  if (typeof val === 'number') {
    if (val >= 0 && val < 1) {
      return Math.round(val * 24 * 60);
    }
    if (val >= 100 && val <= 2400) {
      const h = Math.floor(val / 100);
      const m = val % 100;
      return h * 60 + m;
    }
  }

  if (val instanceof Date) {
    return val.getHours() * 60 + val.getMinutes();
  }

  const str = String(val).trim();
  if (!str) return null;

  const ampmMatch = str.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i);
  if (ampmMatch) {
    let hours = parseInt(ampmMatch[1], 10);
    const minutes = parseInt(ampmMatch[2], 10);
    const meridiem = ampmMatch[3].toUpperCase();
    if (meridiem === 'PM' && hours < 12) hours += 12;
    if (meridiem === 'AM' && hours === 12) hours = 0;
    return hours * 60 + minutes;
  }

  const milMatch = str.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (milMatch) {
    const hours = parseInt(milMatch[1], 10);
    const minutes = parseInt(milMatch[2], 10);
    return hours * 60 + minutes;
  }

  return null;
}

function formatMinutesToAmPm(minutes) {
  if (minutes === null || minutes === undefined || isNaN(minutes)) return '';
  let h = Math.floor(minutes / 60);
  const m = minutes % 60;
  const meridiem = h >= 12 ? 'PM' : 'AM';
  h = h % 12;
  if (h === 0) h = 12;
  return `${h}:${m < 10 ? '0' : ''}${m} ${meridiem}`;
}

function normalizeFacultyName(name) {
  if (!name) return '';
  return String(name).toLowerCase().replace(/[^a-z0-9]/g, ' ').replace(/\s+/g, ' ').trim();
}

/**
 * Helper to identify Evening and Weekend Class blocks/sections:
 * - Scheduled on Friday (5), Saturday (6), or Sunday (7)
 * - Scheduled on or after 4:30 PM (startMinutes >= 990)
 * - Schedule Type is "E" evening OR Day or Evening column is "E"
 */
function isEveningBlock(block) {
  if (!block) return false;
  if (block.day === 5 || block.day === 6 || block.day === 7) return true;
  if (block.startMinutes !== null && block.startMinutes >= 990) return true;
  const sec = block.parentSection;
  if (sec) {
    if (sec.dayOrEvening && String(sec.dayOrEvening).trim().toUpperCase().startsWith('E')) return true;
    if (block.instructionType && String(block.instructionType).toUpperCase().includes('EVENING')) return true;
    if (sec.sectionTraits && sec.sectionTraits.some(t => t.toUpperCase().includes('EVENING'))) return true;
  }
  return false;
}

function isEveningSection(sec) {
  if (!sec) return false;
  if (sec.dayOrEvening && String(sec.dayOrEvening).trim().toUpperCase().startsWith('E')) return true;
  if (sec.scheduleBlocks && sec.scheduleBlocks.some(b => {
    const days = b.days || [];
    const isFriSatSun = days.some(d => d === 5 || d === 6 || d === 7);
    const isLate = b.startMinutes !== null && b.startMinutes >= 990;
    const isEveType = b.instructionType && String(b.instructionType).toUpperCase().includes('EVENING');
    return isFriSatSun || isLate || isEveType;
  })) return true;
  if (sec.sectionTraits && sec.sectionTraits.some(t => t.toUpperCase().includes('EVENING'))) return true;
  return false;
}

/**
 * Helpers to identify Fast-Track 1 & Fast-Track 2 sections and meeting blocks.
 * Fast-Track 1: First 8-week session in the 18-week semester.
 * Fast-Track 2: Second 8-week session in the 18-week semester.
 */
function getFastTrackSessionType(sec) {
  if (!sec) return null;
  const sess = String(sec.calendarSession || '').toLowerCase();
  if (sess.includes('fast-track 1') || sess.includes('fast track 1') || sess === 'ft1') return 'FT1';
  if (sess.includes('fast-track 2') || sess.includes('fast track 2') || sess === 'ft2') return 'FT2';
  return null;
}

function isFastTrackSection(sec) {
  return Boolean(getFastTrackSessionType(sec));
}

function isFastTrackBlock(block) {
  return block ? isFastTrackSection(block.parentSection) : false;
}

/**
 * Helper to identify virtual rooms, online classes, and Canvas environments.
 * As specified: location = "Online Class" and Buildings = "Canvas - Online" (as well as Canvas, Via, Online)
 * are virtual rooms and entirely online, and cannot result in room scheduling conflicts.
 */
function isVirtualRoomOrOnline(blk) {
  if (!blk) return false;
  const bldg = String(blk.building || '').trim().toUpperCase();
  const room = String(blk.room || '').trim().toUpperCase();
  const bldgDesc = String(blk.buildingDesc || '').trim().toUpperCase();
  const inst = String(blk.instructionType || '').trim().toUpperCase();

  const sec = blk.parentSection;
  const loc = String(sec?.location || '').trim().toUpperCase();
  const modality = String(sec?.modality || '').trim().toUpperCase();

  // Location = Online Class / Online
  if (loc === 'ONLINE CLASS' || loc === 'ONLINE' || loc.includes('ONLINE')) return true;

  // Fully Online Modality
  if (modality === 'ONLINE' || modality === 'FULLY ONLINE' || (modality.includes('ONLINE') && !modality.includes('IN-PERSON') && !modality.includes('HYBRID'))) return true;

  // Buildings = Canvas - Online, Canvas, Via, Online
  if (bldg === 'CANVAS' || bldg === 'VIA' || bldg === 'ONLINE' || bldg === 'CANVAS - ONLINE' || bldg.includes('CANVAS') || bldg.includes('ONLINE')) return true;
  if (bldgDesc === 'CANVAS' || bldgDesc === 'VIA' || bldgDesc === 'ONLINE' || bldgDesc === 'CANVAS - ONLINE' || bldgDesc.includes('CANVAS') || bldgDesc.includes('ONLINE')) return true;

  // Rooms = Online, Canvas, Internet, Virtual
  if (room === 'CANVAS' || room === 'ONLINE' || room === 'INTERNET' || room === 'VIRTUAL' || room.includes('ONLINE') || room.includes('CANVAS')) return true;

  // Instruction type strictly online
  if (inst.includes('ONLINE') && !inst.includes('IN-PERSON') && !inst.includes('HYBRID')) return true;

  return false;
}

/**
 * Helper to determine if a scheduled meeting block/component has complete physical scheduling info.
 * For Fast-Track Coverage:
 * - IGNORES meeting components/parts that do not list days, times, locations, or hours (e.g., Success Center Hrs in #209439).
 * - IGNORES components/parts listed as Online Lec / Canvas / Via (e.g., Online Lec; Location: Canvas CANVAS in #213742).
 */
function isPhysicalMeetingBlock(blk) {
  if (!blk) return false;
  // Must list meeting days (supports meetingRow with blk.days and calendar block with blk.day / blk.meetingRow.days)
  const days = blk.days || (blk.meetingRow && blk.meetingRow.days) || (blk.day ? [blk.day] : []);
  if (!days || days.length === 0) return false;
  // Must list start and end times
  if (blk.startMinutes === null || blk.endMinutes === null) return false;
  // Must list building & room
  const bldg = String(blk.building || '').trim();
  const room = String(blk.room || '').trim();
  if (!bldg || !room) return false;

  // Ignore virtual rooms, online classes, and Canvas environments
  if (isVirtualRoomOrOnline(blk)) return false;

  const bldgUpper = bldg.toUpperCase();
  const roomUpper = room.toUpperCase();
  const instUpper = String(blk.instructionType || '').toUpperCase();

  // Ignore components/parts listed as Online Lec / Canvas / Via (Online)
  if (bldgUpper === 'CANVAS' || bldgUpper === 'VIA' || bldgUpper === 'ONLINE') return false;
  if (roomUpper === 'CANVAS' || roomUpper === 'ONLINE') return false;
  if (instUpper.includes('ONLINE') && !instUpper.includes('IN-PERSON')) return false;

  return true;
}

/**
 * ==============================================================================================
 * ENROLLMENT EFFICIENCY & LOW ENROLLED LOGIC:
 * Evaluates whether a section is Low Enrolled according to institutional criteria:
 * - If Capacity >= 30: Low enrolled if Active Students < 20.
 * - If Capacity between 17 and 29: Low enrolled if Active Students < 17.
 * - If Capacity > 0 and < 17: Low enrolled if Fill Rate (Active / Capacity) < 70%.
 * - Otherwise: Not low enrolled.
 * ==============================================================================================
 */
function isLowEnrolledSection(sec) {
  if (!sec) return false;
  const cap = Number(sec.capacity) || 0;
  const active = Number(sec.activeStudents) || 0;
  if (cap >= 30 && active < 20) return true;
  if (cap >= 17 && cap <= 29 && active < 17) return true;
  if (cap > 0 && cap < 17 && (active / cap) < 0.70) return true;
  return false;
}

function getLowEnrolledReason(sec) {
  if (!sec) return '';
  const cap = Number(sec.capacity) || 0;
  const active = Number(sec.activeStudents) || 0;
  const fillPct = cap > 0 ? Math.round((active / cap) * 100) : 0;

  if (cap >= 30 && active < 20) {
    return `Capacity ${cap} (≥30) with only ${active} students enrolled (threshold: 20 students, currently ${fillPct}% fill).`;
  }
  if (cap >= 17 && cap <= 29 && active < 17) {
    return `Capacity ${cap} (17–29) with only ${active} students enrolled (threshold: 17 students, currently ${fillPct}% fill).`;
  }
  if (cap > 0 && cap < 17 && (active / cap) < 0.70) {
    const requiredStudents = Math.ceil(cap * 0.70);
    return `Small-capacity class (${cap} seats) at ${fillPct}% fill rate (threshold: 70%, requires at least ${requiredStudents} students).`;
  }
  return '';
}

/**
 * Classifies a section's textbook cost status from Section Traits:
 * - 'ZTC'  : Zero Textbook Cost ($0, ZTC, No Cost)
 * - 'LCT'  : Low-Cost Textbook (<$50, LCT, Low Cost)
 * - 'TRAD' : Traditional Cost (or Unknown / no textbook trait present)
 * Priority: ZTC > LCT > TRAD
 */
function getSectionTextbookCostStatus(sec) {
  if (!sec) return 'TRAD';
  const traitsArr = Array.isArray(sec.sectionTraits) ? sec.sectionTraits : [];
  const raw = String(sec.sectionTraitsRaw || '');
  const combined = (traitsArr.join(' | ') + ' | ' + raw).toLowerCase();

  if (!combined.trim()) return 'TRAD';

  // ZTC (Zero Textbook Cost)
  if (
    combined.includes('zero textbook cost') ||
    combined.includes('zero-cost') ||
    combined.includes('zero cost') ||
    combined.includes('($0)') ||
    combined.includes('no cost textbook') ||
    combined.includes('no-cost textbook') ||
    combined.includes('free textbook') ||
    /\bztc\b/.test(combined)
  ) {
    return 'ZTC';
  }

  // LCT (Low-Cost Textbook)
  if (
    combined.includes('low-cost textbook') ||
    combined.includes('low cost textbook') ||
    combined.includes('low-cost') ||
    combined.includes('low cost') ||
    combined.includes('<$50') ||
    combined.includes('< $50') ||
    combined.includes('<$40') ||
    combined.includes('< $40') ||
    /\blct\b/.test(combined) ||
    /\bltc\b/.test(combined)
  ) {
    return 'LCT';
  }

  // Unknown or explicitly Traditional -> Traditional
  return 'TRAD';
}

// --- 4. DATA NORMALIZATION & GROUPING LOGIC ---

/**
 * INLINE COMMENT EXPLAINING SCHEDULE - DAYS NUMERICAL MAPPING:
 * The spreadsheet represents days of the week as integers or comma-delimited strings
 * (e.g., "1", "2", "2,4").
 * We split by comma, trim whitespace, and map each value:
 * 1 = Monday, 2 = Tuesday, 3 = Wednesday, 4 = Thursday, 5 = Friday, 6 = Saturday, 7 = Sunday.
 * Returns an array of valid day numbers (e.g., [2, 4]).
 */
function parseScheduleDays(daysRaw) {
  if (daysRaw === null || daysRaw === undefined) return [];
  const str = String(daysRaw).trim();
  if (!str) return [];

  // Fallback if Excel/CSV coercion stripped comma from e.g. "1,3" -> 13 or "2,4" -> 24
  if (!str.includes(',') && /^[1-7]{2,7}$/.test(str)) {
    return Array.from(new Set(str.split('').map(d => parseInt(d, 10))));
  }

  return str.split(',')
    .map(d => parseInt(d.trim(), 10))
    .filter(d => !isNaN(d) && d >= 1 && d <= 7);
}

/**
 * INLINE COMMENT EXPLAINING DUPLICATE SCHEDULE CHECKING:
 * In institutional schedule datasets, a section can have duplicate rows with identical
 * schedule parameters (instruction type, building, room, days, start time, end time, and dates).
 * For example, SECTION UNIQUE ID #213157 contains identical rows for NURVN-403L lab meetings.
 * We detect and deduplicate these exact duplicate rows so that:
 * 1. Only unique schedule components appear in section details and modals.
 * 2. Only single, unique meeting blocks are rendered on the calendar grids.
 * 3. Exact duplicate records do not produce duplicate entries or false room conflicts.
 */
function isDuplicateMeetingComponent(existingBlocks, newBlock) {
  if (!existingBlocks || existingBlocks.length === 0) return false;

  const newBldg = (newBlock.building || '').trim().toUpperCase();
  const newRoom = (newBlock.room || '').trim().toUpperCase();
  const newType = (newBlock.instructionType || '').trim().toUpperCase();
  const newStartMin = newBlock.startMinutes;
  const newEndMin = newBlock.endMinutes;
  const newDaysRaw = String(newBlock.daysRaw || '').trim();
  const newDays = Array.isArray(newBlock.days) ? newBlock.days.slice().sort().join(',') : '';
  const newStartDate = String(newBlock.startDate || '').trim().toUpperCase();
  const newEndDate = String(newBlock.endDate || '').trim().toUpperCase();

  return existingBlocks.some(b => {
    const bBldg = (b.building || '').trim().toUpperCase();
    const bRoom = (b.room || '').trim().toUpperCase();
    const bType = (b.instructionType || '').trim().toUpperCase();
    const bStartMin = b.startMinutes;
    const bEndMin = b.endMinutes;
    const bDaysRaw = String(b.daysRaw || '').trim();
    const bDays = Array.isArray(b.days) ? b.days.slice().sort().join(',') : '';
    const bStartDate = String(b.startDate || '').trim().toUpperCase();
    const bEndDate = String(b.endDate || '').trim().toUpperCase();

    const sameLocation = bBldg === newBldg && bRoom === newRoom;
    const sameTimes = bStartMin === newStartMin && bEndMin === newEndMin;
    const sameDays = (bDaysRaw === newDaysRaw) || (bDays === newDays);
    const sameType = bType === newType;
    const sameDates = bStartDate === newStartDate && bEndDate === newEndDate;

    return sameLocation && sameTimes && sameDays && sameType && sameDates;
  });
}

/**
 * INLINE COMMENT EXPLAINING SECTION TRAITS COMMA SPLITTING:
 * The `Section Traits` column contains comma-separated values
 * (e.g., "Not Basic Skills,Not Coop Work Experience,In-Person,Low-Cost Textbook (<$50)").
 * We split on ',', trim each entry, filter out empty strings, and store them as a distinct array.
 * This allows each individual trait to be populated into a dynamic multi-select filter list.
 */
function parseCommaSeparatedList(rawStr) {
  if (!rawStr) return [];
  return String(rawStr)
    .split(',')
    .map(s => s.trim())
    .filter(s => s.length > 0);
}

/**
 * INLINE COMMENT EXPLAINING GENERAL EDUCATION MULTIVALUED ASSOCIATIONS:
 * In scheduling records, `General Ed Pattern` and `General Ed Area` are multivalued
 * position-correlated comma-separated lists. E.g.:
 * General Ed Pattern: "CHAFFEY,IGETC,CSU,CALGETC"
 * General Ed Area:    "2,2,B4,2"
 * Index 0 maps CHAFFEY -> Area 2
 * Index 1 maps IGETC -> Area 2
 * Index 2 maps CSU -> Area B4
 * Index 3 maps CALGETC -> Area 2
 *
 * Requirements:
 * 1. Hide all references to CSU and IGETC patterns.
 * 2. CalGETC valid options: 1A, 1B, 1C, 2, 3A, 3B, 4, 5A, 5B, 6, US1 (hide 5C).
 * 3. Chaffey Local valid options: 1A, 1B, 1C, 2, 3A, 3B, 4, 5, 6 (remove invalid 2A).
 */
function parseGeAssociations(patternRaw, areaRaw) {
  if (!patternRaw || !areaRaw) return [];
  const patterns = String(patternRaw).split(',').map(s => s.trim()).filter(Boolean);
  const areas = String(areaRaw).split(',').map(s => s.trim()).filter(Boolean);

  const minLen = Math.min(patterns.length, areas.length);
  const associations = [];
  const seen = new Set();

  for (let i = 0; i < minLen; i++) {
    const rawP = patterns[i].toUpperCase();
    const rawA = areas[i].toUpperCase();

    let normPattern = null;
    if (rawP === 'CALGETC' || rawP.includes('CALGETC')) {
      normPattern = 'CALGETC';
    } else if (rawP === 'CHAFFEY' || rawP.includes('CHAFFEY')) {
      normPattern = 'CHAFFEY';
    }
    // Omit CSU, CSUGE, IGETC, etc.
    if (!normPattern) continue;

    if (normPattern === 'CALGETC') {
      let normArea = rawA;
      if (rawA === 'US1' || rawA === 'US-1') normArea = 'US-1';
      else if (rawA === 'US2' || rawA === 'US-2') normArea = 'US-2';
      else if (rawA === 'US3' || rawA === 'US-3') normArea = 'US-3';

      const validCalGetc = ['1A', '1B', '1C', '2', '3A', '3B', '4', '5A', '5B', '6', 'US-1', 'US-2', 'US-3'];
      if (validCalGetc.includes(normArea)) {
        const key = `${normPattern}:${normArea}`;
        if (!seen.has(key)) {
          seen.add(key);
          associations.push({ pattern: normPattern, area: normArea });
        }
      }
    } else if (normPattern === 'CHAFFEY') {
      const validChaffey = ['1A', '1B', '1C', '2', '3A', '3B', '4', '5', '6'];
      if (validChaffey.includes(rawA)) {
        const key = `${normPattern}:${rawA}`;
        if (!seen.has(key)) {
          seen.add(key);
          associations.push({ pattern: normPattern, area: rawA });
        }
      }
    }
  }

  return associations;
}

/**
 * INLINE COMMENT EXPLAINING SECTION UNIQUE ID GROUPING:
 * A single academic course section can have multiple rows in the scheduling spreadsheet
 * (for example, a Lecture meeting and a Lab meeting in FASHD-40, or multiple meeting days).
 * We group rows by composite key: `${Section Unique ID}||${Section Name}`.
 * The primary course attributes (Subject, Course, Modality, Faculty, Traits, etc.) are
 * captured on the parent section object. Each individual row is preserved as a schedule block
 * in the parent's `scheduleBlocks` array.
 */
function processRawDataset(rawData) {
  appState.rawRows = rawData;
  const sectionMap = new Map();
  const allMeetingBlocks = [];

  rawData.forEach((row, rowIndex) => {
    const sectionUniqueId = String(row['Section Unique ID'] || `SEC_${rowIndex}`).trim();
    const sectionName = String(row['Section Name'] || 'Unknown Section').trim();
    const groupKey = `${sectionUniqueId}||${sectionName}`;

    if (!sectionMap.has(groupKey)) {
      const traitsList = parseCommaSeparatedList(row['Section Traits']);
      const associations = parseGeAssociations(row['General Ed Pattern'], row['General Ed Area']);
      const patternSet = new Set();
      const areaSet = new Set();
      const patternAreaMap = { 'CALGETC': new Set(), 'CHAFFEY': new Set() };

      associations.forEach(pair => {
        patternSet.add(pair.pattern);
        areaSet.add(pair.area);
        if (patternAreaMap[pair.pattern]) {
          patternAreaMap[pair.pattern].add(pair.area);
        }
      });

      const rowTitle = String(row['Title'] || row['Course Title'] || '').trim();
      const rowCap = parseFloat(row['Capacity']);
      const rowCapacity = !isNaN(rowCap) ? rowCap : 0;
      const rowAct = parseFloat(row['Active Students']);
      const rowActive = !isNaN(rowAct) ? rowAct : 0;
      const rowHrs = parseFloat(row['Total Hours']);
      const rowHours = !isNaN(rowHrs) ? rowHrs : 0;
      const rowFtesRaw = parseFloat(row['Estimated FTES']);
      const rowFtes = !isNaN(rowFtesRaw) ? rowFtesRaw : (rowHours > 0 ? (rowActive * rowHours) / 525 : 0);

      const rowWaitActiveRaw = parseFloat(row['Active Students on Waitlist']);
      const rowWaitActive = !isNaN(rowWaitActiveRaw) ? rowWaitActiveRaw : 0;
      const rowWaitCapRaw = parseFloat(row['Waitlist Capacity']);
      const rowWaitCapacity = !isNaN(rowWaitCapRaw) ? rowWaitCapRaw : 0;

      sectionMap.set(groupKey, {
        sectionUniqueId: sectionUniqueId,
        sectionName: sectionName,
        title: rowTitle,
        capacity: rowCapacity,
        activeStudents: rowActive,
        activeWaitlist: rowWaitActive,
        waitlistCapacity: rowWaitCapacity,
        totalHours: rowHours,
        estimatedFtes: rowFtes,
        unfilledSeats: Math.max(0, rowCapacity - rowActive),
        fillRate: rowCapacity > 0 ? (rowActive / rowCapacity) : 0,
        lostFtes: rowHours > 0
          ? (Math.max(0, rowCapacity - rowActive) * rowHours) / 525
          : (rowActive > 0 ? (Math.max(0, rowCapacity - rowActive) * rowFtes / rowActive) : 0),
        isLowEnrolled: isLowEnrolledSection({ capacity: rowCapacity, activeStudents: rowActive }),
        sectionNumber: String(row['Section Number'] || '').trim(),
        term: String(row['Term'] || '').trim(),
        acc: normalizeAcc(row['ACC']),
        subject: String(row['Subject'] || '').trim(),
        course: String(row['Course'] || '').trim(),
        location: normalizeLocation(row['Location']),
        dayOrEvening: String(row['Day or Evening'] || '').trim(),
        calendarSession: String(row['Calendar Session'] || '').trim(),
        modality: String(row['Modality'] || '').trim(),
        numberOfWeeks: row['Number of Weeks'] || '',
        facultyName: String(row['Faculty Name'] || '').trim(),
        sectionTraits: traitsList,
        sectionTraitsRaw: row['Section Traits'] || '',
        textbookCost: getSectionTextbookCostStatus({ sectionTraits: traitsList, sectionTraitsRaw: row['Section Traits'] || '' }),
        geAssociations: associations,
        gePatternAreaMap: patternAreaMap,
        generalEdPattern: Array.from(patternSet),
        generalEdPatternRaw: row['General Ed Pattern'] || '',
        generalEdArea: Array.from(areaSet),
        generalEdAreaRaw: row['General Ed Area'] || '',
        scheduleBlocks: []
      });
    }

    const parentSection = sectionMap.get(groupKey);

    // Merge or update enrollment fields if present on subsequent rows
    const rowTitle = String(row['Title'] || row['Course Title'] || '').trim();
    if (rowTitle && !parentSection.title) parentSection.title = rowTitle;
    const rowCap = parseFloat(row['Capacity']);
    if (!isNaN(rowCap) && rowCap > 0 && parentSection.capacity === 0) parentSection.capacity = rowCap;
    const rowAct = parseFloat(row['Active Students']);
    if (!isNaN(rowAct) && rowAct > 0 && parentSection.activeStudents === 0) parentSection.activeStudents = rowAct;
    const rowHrs = parseFloat(row['Total Hours']);
    if (!isNaN(rowHrs) && rowHrs > 0 && parentSection.totalHours === 0) parentSection.totalHours = rowHrs;
    const rowFtes = parseFloat(row['Estimated FTES']);
    if (!isNaN(rowFtes) && rowFtes > 0 && parentSection.estimatedFtes === 0) parentSection.estimatedFtes = rowFtes;

    parentSection.unfilledSeats = Math.max(0, parentSection.capacity - parentSection.activeStudents);
    parentSection.fillRate = parentSection.capacity > 0 ? (parentSection.activeStudents / parentSection.capacity) : 0;
    parentSection.lostFtes = parentSection.totalHours > 0
      ? (parentSection.unfilledSeats * parentSection.totalHours) / 525
      : (parentSection.activeStudents > 0 && parentSection.estimatedFtes > 0 ? (parentSection.unfilledSeats * parentSection.estimatedFtes / parentSection.activeStudents) : 0);
    parentSection.isLowEnrolled = isLowEnrolledSection(parentSection);

    // Merge any additional GE associations across multiple rows of the same section if present
    if (row['General Ed Pattern'] && row['General Ed Area']) {
      const rowAssocs = parseGeAssociations(row['General Ed Pattern'], row['General Ed Area']);
      rowAssocs.forEach(pair => {
        if (!parentSection.geAssociations.some(p => p.pattern === pair.pattern && p.area === pair.area)) {
          parentSection.geAssociations.push(pair);
          if (!parentSection.generalEdPattern.includes(pair.pattern)) {
            parentSection.generalEdPattern.push(pair.pattern);
          }
          if (!parentSection.generalEdArea.includes(pair.area)) {
            parentSection.generalEdArea.push(pair.area);
          }
          if (parentSection.gePatternAreaMap[pair.pattern]) {
            parentSection.gePatternAreaMap[pair.pattern].add(pair.area);
          }
        }
      });
    }

    const startMinutes = parseTimeToMinutes(row['Schedule - Start Time']);
    const endMinutes = parseTimeToMinutes(row['Schedule - End Time']);
    const daysArray = parseScheduleDays(row['Schedule - Days']);
    const bldgNorm = normalizeBuilding(row['Schedule - Building'], row['Schedule - Building Description']);

    const meetingRow = {
      rowId: `row_${rowIndex}`,
      instructionType: String(row['Schedule - Instruction Type'] || 'Instruction').trim(),
      building: bldgNorm.building,
      buildingDesc: bldgNorm.buildingDesc,
      room: String(row['Schedule - Room'] || '').trim(),
      startTimeRaw: row['Schedule - Start Time'],
      endTimeRaw: row['Schedule - End Time'],
      startTimeStr: formatMinutesToAmPm(startMinutes) || String(row['Schedule - Start Time'] || ''),
      endTimeStr: formatMinutesToAmPm(endMinutes) || String(row['Schedule - End Time'] || ''),
      startMinutes: startMinutes,
      endMinutes: endMinutes,
      daysRaw: row['Schedule - Days'],
      days: daysArray,
      startDate: row['Schedule - Start Date'] || '',
      endDate: row['Schedule - End Date'] || '',
      parentSection: parentSection
    };

    // Duplicate schedule checking: ensure only unique schedule components are added
    // to parentSection.scheduleBlocks and allMeetingBlocks
    const isDuplicate = isDuplicateMeetingComponent(parentSection.scheduleBlocks, meetingRow);
    if (!isDuplicate) {
      parentSection.scheduleBlocks.push(meetingRow);

      if (daysArray.length > 0 && startMinutes !== null && endMinutes !== null) {
        daysArray.forEach(dayNumber => {
          allMeetingBlocks.push({
            blockId: `block_${rowIndex}_d${dayNumber}`,
            day: dayNumber,
            days: daysArray,
            startMinutes: startMinutes,
            endMinutes: endMinutes,
            duration: Math.max(endMinutes - startMinutes, 20),
            instructionType: meetingRow.instructionType,
            building: meetingRow.building,
            buildingDesc: meetingRow.buildingDesc,
            room: meetingRow.room,
            startTimeStr: meetingRow.startTimeStr,
            endTimeStr: meetingRow.endTimeStr,
            startDate: meetingRow.startDate,
            endDate: meetingRow.endDate,
            parentSection: parentSection,
            meetingRow: meetingRow,
            isConflict: false,
            conflictsWith: [],
            isStacked: false,
            stackedWith: []
          });
        });
      }
    }
  });

  // Apply hardcoded Cal-GETC tagging overrides for American Institutions (US-1, US-2, US-3)
  sectionMap.forEach(sec => {
    applyCalGetcOverridesToSection(sec);
  });

  appState.sections = Array.from(sectionMap.values());
  appState.filteredSections = appState.sections;
  appState.scheduleBlocks = allMeetingBlocks;

  // Determine available terms and default to earliest term (e.g. 2026/SU < 2026/FA < 2027/SP)
  const uniqueTerms = Array.from(new Set(appState.sections.map(s => s.term).filter(Boolean)));
  const sortedTerms = sortTerms(uniqueTerms);
  if (sortedTerms.length > 0) {
    if (!appState.filters.term || !uniqueTerms.includes(appState.filters.term)) {
      appState.filters.term = sortedTerms[0];
    }
  }

  const bldgDescMap = new Map();
  allMeetingBlocks.forEach(b => {
    if (b.building && b.buildingDesc && !bldgDescMap.has(b.building)) {
      bldgDescMap.set(b.building, b.buildingDesc);
    }
  });
  appState.buildingDescMap = bldgDescMap;

  populateFilterControls();
  applyFiltersAndRender();
}

// --- 5. CONFLICT & STACKED CLASSES ENGINE ---

/**
 * Known specialized programs that stack classes across cohorts, even with different instructors:
 * - AMT (Aviation Maintenance Technology)
 * - NURADN (Nursing ADN)
 * - DENTAL (Dental Assisting / Dental Hygiene)
 * - RADTEC (Radiologic Technology)
 * - AUTOTEC (Automotive Technology)
 * - NURVN (Vocational Nursing)
 * If overlapping classes belong to the SAME program from this list, mark them as Stacked rather than Conflict.
 * If subjects differ (e.g. DENTAL vs RADTEC), it remains a true Room Conflict.
 */
const MULTI_INSTRUCTOR_STACK_PROGRAMS = ['AMT', 'NURADN', 'DENTAL', 'RADTEC', 'AUTOTEC', 'NURVN'];

function getSectionStackSubject(sec) {
  if (!sec) return '';
  const subj = String(sec.subject || '').trim().toUpperCase();
  const crse = String(sec.course || '').trim().toUpperCase();

  for (const prog of MULTI_INSTRUCTOR_STACK_PROGRAMS) {
    if (subj === prog || subj.startsWith(prog) || subj.includes(prog)) return prog;
    if (crse === prog || crse.startsWith(prog)) return prog;
  }

  // Common descriptive names in schedule data
  if (subj.includes('AVIATION') || subj.includes('AERONAUT') || crse.startsWith('AMT')) return 'AMT';
  if (subj.includes('NURADN') || (subj.includes('NURSING') && subj.includes('ADN')) || crse.startsWith('NURADN')) return 'NURADN';
  if (subj.includes('DENTAL') || crse.startsWith('DENTAL')) return 'DENTAL';
  if (subj.includes('RADTEC') || subj.includes('RADIOLOG') || crse.startsWith('RADTEC')) return 'RADTEC';
  if (subj.includes('AUTOTEC') || subj.includes('AUTOMOTIVE') || crse.startsWith('AUTOTEC')) return 'AUTOTEC';
  if (subj.includes('NURVN') || subj.includes('VOCATIONAL') || (subj.includes('NURSING') && subj.includes('VN')) || crse.startsWith('NURVN')) return 'NURVN';

  return '';
}

/**
 * Helper to parse academic date values (strings like 'Aug 17, 2026', ISO dates, Date objects,
 * or numeric Excel serial dates) into epoch timestamps.
 */
function parseDateToTimestamp(dateVal) {
  if (dateVal === null || dateVal === undefined || dateVal === '') return null;
  if (dateVal instanceof Date) {
    return isNaN(dateVal.getTime()) ? null : dateVal.getTime();
  }
  if (typeof dateVal === 'number') {
    if (dateVal > 20000 && dateVal < 80000) {
      return Math.round((dateVal - 25569) * 86400 * 1000);
    }
    return null;
  }
  const str = String(dateVal).trim();
  if (!str) return null;
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    const num = parseFloat(str);
    if (num > 20000 && num < 80000) {
      return Math.round((num - 25569) * 86400 * 1000);
    }
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    const isoTs = Date.parse(`${str}T00:00:00Z`);
    return isNaN(isoTs) ? null : isoTs;
  }
  const ts = Date.parse(str);
  return isNaN(ts) ? null : ts;
}

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/**
 * Formats an academic date cell (string, Date, or Excel serial number) cleanly.
 */
function formatScheduleDate(dateVal, compact = false) {
  if (dateVal === null || dateVal === undefined) return '';
  const str = String(dateVal).trim();
  if (!str) return '';

  if (typeof dateVal === 'number' || /^\d{5}(\.\d+)?$/.test(str)) {
    const num = typeof dateVal === 'number' ? dateVal : parseFloat(str);
    if (num > 20000 && num < 80000) {
      const d = new Date(Math.round((num - 25569) * 86400 * 1000));
      if (!isNaN(d.getTime())) {
        const m = SHORT_MONTHS[d.getUTCMonth()];
        const day = d.getUTCDate();
        return compact ? `${m} ${day}` : `${m} ${day}, ${d.getUTCFullYear()}`;
      }
    }
  }

  const isoMatch = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (isoMatch) {
    const yr = parseInt(isoMatch[1], 10);
    const mo = parseInt(isoMatch[2], 10) - 1;
    const dy = parseInt(isoMatch[3], 10);
    const m = SHORT_MONTHS[mo];
    if (m && dy >= 1 && dy <= 31) {
      return compact ? `${m} ${dy}` : `${m} ${dy}, ${yr}`;
    }
  }

  if (dateVal instanceof Date && !isNaN(dateVal.getTime())) {
    const m = SHORT_MONTHS[dateVal.getMonth()];
    const day = dateVal.getDate();
    return compact ? `${m} ${day}` : `${m} ${day}, ${dateVal.getFullYear()}`;
  }

  const ts = Date.parse(str);
  if (!isNaN(ts)) {
    const d = new Date(ts);
    const m = SHORT_MONTHS[d.getMonth()];
    const day = d.getDate();
    return compact ? `${m} ${day}` : `${m} ${day}, ${d.getFullYear()}`;
  }

  return str;
}

/**
 * Formats a section or block's Start & End Date span(s) for tooltips, modals, and chips.
 */
function formatSectionDateRange(block, candidateBlocks = [], compact = false) {
  const blocksToCheck = (block && (block.startDate || block.endDate))
    ? [block]
    : (candidateBlocks || []);
  const ranges = [];
  const seen = new Set();

  blocksToCheck.forEach(b => {
    const sStr = formatScheduleDate(b?.startDate, compact);
    const eStr = formatScheduleDate(b?.endDate, compact);
    if (!sStr && !eStr) return;
    const label = (sStr && eStr) ? `${sStr} – ${eStr}` : (sStr || eStr);
    if (!seen.has(label)) {
      seen.add(label);
      ranges.push(label);
    }
  });

  return ranges.length > 0 ? ranges.join('; ') : 'N/A';
}

/**
 * Detects whether two overlapping meeting blocks represent a Fast-track 1 and Fast-track 2 pairing
 * where Fast-track 1 ends before Fast-track 2 begins (or non-overlapping date spans).
 * These are sequential courses that share a room across the term without conflicting.
 */
function isSequentialFastTrackPair(blockA, blockB) {
  const secA = blockA?.parentSection;
  const secB = blockB?.parentSection;
  if (!secA || !secB) return false;

  const sessA = String(secA.calendarSession || '').toLowerCase();
  const sessB = String(secB.calendarSession || '').toLowerCase();

  const isA_FT1 = sessA.includes('fast-track 1') || sessA.includes('fast track 1') || sessA === 'ft1';
  const isA_FT2 = sessA.includes('fast-track 2') || sessA.includes('fast track 2') || sessA === 'ft2';
  const isB_FT1 = sessB.includes('fast-track 1') || sessB.includes('fast track 1') || sessB === 'ft1';
  const isB_FT2 = sessB.includes('fast-track 2') || sessB.includes('fast track 2') || sessB === 'ft2';

  let ft1Block = null;
  let ft2Block = null;

  if (isA_FT1 && isB_FT2) {
    ft1Block = blockA;
    ft2Block = blockB;
  } else if (isA_FT2 && isB_FT1) {
    ft1Block = blockB;
    ft2Block = blockA;
  } else {
    return false;
  }

  // Fast-track 1 must end on or before Fast-track 2 begins
  const end1 = parseDateToTimestamp(ft1Block.endDate || ft1Block.meetingRow?.endDate);
  const start2 = parseDateToTimestamp(ft2Block.startDate || ft2Block.meetingRow?.startDate);

  if (end1 !== null && start2 !== null) {
    return end1 <= start2;
  }

  // If date strings are unavailable, FT1 and FT2 are inherently sequential
  return true;
}

/**
 * Evaluates Room Scheduling Conflicts & Stacked Classes.
 * - STACKED CLASSES: Overlapping classes with the SAME instructor, classes in the same cohort
 *   program (AMT, NURADN, DENTAL, RADTEC), OR sequential Fast-Track 1 & Fast-Track 2 pairings.
 * - REAL ROOM CONFLICTS: Overlapping classes with DIFFERENT instructors / DIFFERENT programs.
 */
function evaluateRoomConflicts(blocks) {
  blocks.forEach(b => {
    b.isConflict = false;
    b.conflictsWith = [];
    b.isStacked = false;
    b.stackedWith = [];
  });

  const conflictPairs = [];
  const stackedPairs = [];

  for (let i = 0; i < blocks.length; i++) {
    const a = blocks[i];
    if (!a.building || !a.room) continue;
    if (isVirtualRoomOrOnline(a)) continue;

    for (let j = i + 1; j < blocks.length; j++) {
      const b = blocks[j];
      if (!b.building || !b.room) continue;
      if (isVirtualRoomOrOnline(b)) continue;

      if (a.parentSection.sectionUniqueId === b.parentSection.sectionUniqueId) continue;
      if (a.day !== b.day) continue;

      if (a.building.toUpperCase() !== b.building.toUpperCase()) continue;
      if (a.room.toUpperCase() !== b.room.toUpperCase()) continue;

      const hasTimeOverlap = a.startMinutes < b.endMinutes && b.startMinutes < a.endMinutes;

      if (hasTimeOverlap) {
        const facA = normalizeFacultyName(a.parentSection.facultyName);
        const facB = normalizeFacultyName(b.parentSection.facultyName);
        const isSameInstructor = facA && facB && facA === facB && facA !== 'staff' && facA !== 'tba';

        const stackProgA = getSectionStackSubject(a.parentSection);
        const stackProgB = getSectionStackSubject(b.parentSection);

        // Check if both classes share the same program known to stack across instructors (AMT, NURADN, DENTAL, RADTEC, AUTOTEC, NURVN)
        const isSameProgramMultiStack = stackProgA && stackProgB && (stackProgA === stackProgB);

        // Check if both classes are sections of the exact same course (cohort labs / cross-listed sections)
        const crseA = String(a.parentSection.course || '').trim().toUpperCase();
        const crseB = String(b.parentSection.course || '').trim().toUpperCase();
        const isSameCourse = Boolean(crseA && crseB && crseA === crseB);

        // Check if this is a Fast-Track 1 and Fast-Track 2 pairing where FT1 ends before FT2 begins
        const isFastTrackSeq = isSequentialFastTrackPair(a, b);

        const isStacked = isSameInstructor || isSameProgramMultiStack || isSameCourse || isFastTrackSeq;

        if (isStacked) {
          // STACKED CLASS: Same room, day, time, and either same faculty, same specialized program, same course, OR sequential FT1/FT2!
          a.isStacked = true;
          b.isStacked = true;
          if (!a.stackedWith.includes(b)) a.stackedWith.push(b);
          if (!b.stackedWith.includes(a)) b.stackedWith.push(a);

          let stackReason = '';
          if (isFastTrackSeq) {
            stackReason = `Fast-Track Sequential Session (FT1 & FT2 - Non-overlapping Dates)`;
          } else if (isSameInstructor) {
            stackReason = `Same Instructor: ${a.parentSection.facultyName}`;
          } else if (isSameProgramMultiStack) {
            stackReason = `Cohort Program Stack: ${stackProgA} (Multi-Instructor)`;
          } else if (isSameCourse) {
            stackReason = `Same Course Cohort Stack: ${crseA} (Multi-Instructor)`;
          } else {
            stackReason = `Stacked Sections (${crseA} & ${crseB})`;
          }

          stackedPairs.push({
            day: a.day,
            building: a.building,
            room: a.room,
            faculty: a.parentSection.facultyName,
            facultyB: b.parentSection.facultyName,
            program: stackProgA || '',
            reason: stackReason,
            isMultiInstructor: isSameProgramMultiStack && !isSameInstructor,
            isFastTrack: isFastTrackSeq,
            blockA: a,
            blockB: b,
            overlapStart: Math.max(a.startMinutes, b.startMinutes),
            overlapEnd: Math.min(a.endMinutes, b.endMinutes)
          });
        } else {
          // REAL ROOM CONFLICT: Different instructors (or different programs) in the same room at the same time!
          a.isConflict = true;
          b.isConflict = true;
          if (!a.conflictsWith.includes(b)) a.conflictsWith.push(b);
          if (!b.conflictsWith.includes(a)) b.conflictsWith.push(a);

          conflictPairs.push({
            day: a.day,
            building: a.building,
            room: a.room,
            blockA: a,
            blockB: b,
            overlapStart: Math.max(a.startMinutes, b.startMinutes),
            overlapEnd: Math.min(a.endMinutes, b.endMinutes)
          });
        }
      }
    }
  }

  appState.conflicts = conflictPairs;
  appState.stackedPairs = stackedPairs;
  updateConflictUI();
  return conflictPairs;
}

function updateConflictUI() {
  const conflictCount = appState.conflicts.length;
  const stackedCount = appState.stackedPairs.length;

  const statConflicts = document.getElementById('stat-conflicts');
  const statStacked = document.getElementById('stat-stacked');
  const conflictPill = document.getElementById('metric-conflicts-pill');
  const stackedPill = document.getElementById('metric-stacked-pill');
  const controlsConflictBadge = document.getElementById('controls-conflict-badge');
  const banner = document.getElementById('conflict-alert-banner');
  const bannerDesc = document.getElementById('conflict-banner-desc');
  const switcher = document.getElementById('conflict-mode-switcher');

  if (statConflicts) statConflicts.textContent = conflictCount;
  if (controlsConflictBadge) controlsConflictBadge.textContent = conflictCount;
  if (statStacked) statStacked.textContent = stackedCount;

  if (conflictCount > 0) {
    conflictPill?.classList.add('has-conflicts');
    if (appState.isConflictMode) {
      if (banner) banner.style.display = 'flex';
      if (bannerDesc) bannerDesc.textContent = `${conflictCount} room conflict${conflictCount > 1 ? 's' : ''} detected across schedule.`;
      if (switcher) switcher.style.display = 'inline-flex';
    } else {
      if (banner) banner.style.display = 'none';
      if (switcher) switcher.style.display = 'none';
    }
  } else {
    conflictPill?.classList.remove('has-conflicts');
    if (banner) banner.style.display = 'none';
    if (!appState.isConflictMode && switcher) switcher.style.display = 'none';
  }

  if (stackedCount > 0) {
    stackedPill?.classList.add('has-stacked');
  } else {
    stackedPill?.classList.remove('has-stacked');
  }
}

// --- 6. FILTERING LOGIC ---

/**
 * Checks if a section satisfies all active filters, optionally excluding one dimension.
 * This leave-one-out evaluation powers faceted cross-filtering across all filter dimensions.
 */
function matchesOtherFilters(sec, excludeDimension = null) {
  const {
    term, search, location, building, room,
    dayEvening, geArea, gePattern, program, acc, subject, course,
    modality, session, traits
  } = appState.filters;

  if (excludeDimension !== 'term') {
    if (term) {
      if ((sec.term || '').trim().toLowerCase() !== term.toLowerCase()) return false;
    } else if (
      appState.layoutMode === 'program_coverage' &&
      appState.programCoverageSelectedTerms instanceof Set &&
      appState.programCoverageSelectedTerms.size > 0
    ) {
      if (!appState.programCoverageSelectedTerms.has(sec.term)) return false;
    }
  }

  if (search) {
    const searchLower = search.toLowerCase().trim();
    const combined = `${sec.sectionName} ${sec.course} ${sec.subject} ${sec.facultyName} ${sec.location} ${sec.scheduleBlocks.map(b => `${b.building} ${b.room}`).join(' ')}`.toLowerCase();
    if (!combined.includes(searchLower)) return false;
  }

  if (excludeDimension !== 'location' && location) {
    if (sec.location.toLowerCase() !== location.toLowerCase()) return false;
  }

  if (excludeDimension !== 'dayEvening' && dayEvening.size > 0) {
    if (!dayEvening.has(sec.dayOrEvening)) return false;
  }

  if (excludeDimension !== 'acc' && acc.size > 0) {
    if (!acc.has(sec.acc)) return false;
  }

  if (excludeDimension !== 'subject' && subject.size > 0) {
    if (!subject.has(sec.subject)) return false;
  }

  if (excludeDimension !== 'course' && course.size > 0) {
    if (!course.has(sec.course)) return false;
  }

  if (excludeDimension !== 'modality' && modality.size > 0) {
    if (!modality.has(sec.modality)) return false;
  }

  if (excludeDimension !== 'session' && session.size > 0) {
    if (!session.has(sec.calendarSession)) return false;
  }

  if (excludeDimension !== 'program' && program.size > 0) {
    let matchesProgram = false;
    for (const progId of program) {
      const prog = appState.programs.get(progId);
      if (!prog) continue;

      if (prog.courses) {
        if (prog.courses.has(sec.course)) {
          matchesProgram = true;
          break;
        }
        // Check ABCD work experience course variants (e.g. ID-482A satisfies ID-482ABCD)
        for (const reqCourse of prog.courses) {
          if (isCourseSatisfyingProgramRequirement(sec.course, reqCourse)) {
            matchesProgram = true;
            break;
          }
        }
        if (matchesProgram) break;
      }

      if (prog.isAssociate) {
        const isGe = (sec.geAssociations && sec.geAssociations.length > 0) ||
                     (sec.generalEdArea && sec.generalEdArea.length > 0) ||
                     (sec.generalEdPattern && sec.generalEdPattern.length > 0);
        if (isGe) {
          matchesProgram = true;
          break;
        }
      }
    }
    if (!matchesProgram) return false;
  }

  // Respect multivalued associated GE Pattern & GE Area pairing
  if (excludeDimension !== 'gePattern' && excludeDimension !== 'geArea') {
    if (gePattern.size > 0 && geArea.size > 0) {
      const hasMatchingPair = (sec.geAssociations || []).some(pair =>
        gePattern.has(pair.pattern) && geArea.has(pair.area)
      );
      if (!hasMatchingPair) return false;
    } else if (gePattern.size > 0) {
      const hasGePat = (sec.geAssociations || []).some(pair => gePattern.has(pair.pattern));
      if (!hasGePat) return false;
    } else if (geArea.size > 0) {
      const hasGeArea = (sec.geAssociations || []).some(pair => geArea.has(pair.area));
      if (!hasGeArea) return false;
    }
  } else if (excludeDimension === 'gePattern') {
    if (geArea.size > 0) {
      const hasGeArea = (sec.geAssociations || []).some(pair => geArea.has(pair.area));
      if (!hasGeArea) return false;
    }
  } else if (excludeDimension === 'geArea') {
    if (gePattern.size > 0) {
      const hasGePat = (sec.geAssociations || []).some(pair => gePattern.has(pair.pattern));
      if (!hasGePat) return false;
    }
  }

  if (excludeDimension !== 'traits' && traits.size > 0) {
    const hasTrait = Array.from(traits).some(t => sec.sectionTraits.includes(t));
    if (!hasTrait) return false;
  }

  const checkBuilding = (excludeDimension !== 'building' && excludeDimension !== 'location') && Boolean(building);
  const checkRoom = (excludeDimension !== 'room' && excludeDimension !== 'building' && excludeDimension !== 'location') && Boolean(room);

  if (checkBuilding || checkRoom) {
    const hasMatchingBlock = sec.scheduleBlocks.some(b => {
      if (checkBuilding && b.building.toLowerCase() !== building.toLowerCase()) return false;
      if (checkRoom && b.room.toLowerCase() !== room.toLowerCase()) return false;
      return true;
    });
    if (!hasMatchingBlock) return false;
  }

  return true;
}

function hasAnyActiveFiltersExcept(dim) {
  const f = appState.filters;
  if (f.search) return true;
  if (dim !== 'term' && (f.term || (appState.layoutMode === 'program_coverage' && appState.programCoverageSelectedTerms instanceof Set && appState.programCoverageSelectedTerms.size > 0))) return true;
  if (dim !== 'location' && f.location) return true;
  if (dim !== 'building' && f.building) return true;
  if (dim !== 'room' && f.room) return true;
  if (dim !== 'dayEvening' && f.dayEvening.size > 0) return true;
  if (dim !== 'geArea' && f.geArea.size > 0) return true;
  if (dim !== 'gePattern' && f.gePattern.size > 0) return true;
  if (dim !== 'program' && f.program.size > 0) return true;
  if (dim !== 'acc' && f.acc.size > 0) return true;
  if (dim !== 'subject' && f.subject.size > 0) return true;
  if (dim !== 'course' && f.course.size > 0) return true;
  if (dim !== 'modality' && f.modality.size > 0) return true;
  if (dim !== 'session' && f.session.size > 0) return true;
  if (dim !== 'traits' && f.traits.size > 0) return true;
  return false;
}

/**
 * Returns the set of valid options for a specific dimension based on sections that match
 * all other active filters (leave-one-out).
 */
function getValidFacetValues(dimension) {
  const valid = new Set();
  const sections = appState.sections;
  const areaFilter = appState.filters.geArea;
  const patFilter = appState.filters.gePattern;

  for (let i = 0; i < sections.length; i++) {
    const sec = sections[i];
    if (!matchesOtherFilters(sec, dimension)) continue;

    switch (dimension) {
      case 'term':
        if (sec.term) valid.add(sec.term);
        break;
      case 'location':
        if (sec.location && sec.location.trim().toLowerCase() !== 'other') {
          valid.add(sec.location);
        }
        break;
      case 'acc':
        if (sec.acc) valid.add(sec.acc);
        break;
      case 'program':
        if (sec.course && appState.courseToProgramsMap.has(sec.course)) {
          const progIds = appState.courseToProgramsMap.get(sec.course);
          progIds.forEach(pId => valid.add(pId));
        }
        break;
      case 'subject':
        if (sec.subject) valid.add(sec.subject);
        break;
      case 'course':
        if (sec.course) valid.add(sec.course);
        break;
      case 'modality':
        if (sec.modality) valid.add(sec.modality);
        break;
      case 'session':
        if (sec.calendarSession) valid.add(sec.calendarSession);
        break;
      case 'dayEvening':
        if (sec.dayOrEvening) valid.add(sec.dayOrEvening);
        break;
      case 'traits':
        if (sec.sectionTraits) sec.sectionTraits.forEach(t => valid.add(t));
        break;
      case 'gePattern':
        if (sec.geAssociations) {
          sec.geAssociations.forEach(pair => {
            if (areaFilter.size === 0 || areaFilter.has(pair.area)) {
              valid.add(pair.pattern);
            }
          });
        }
        break;
      case 'geArea':
        if (sec.geAssociations) {
          sec.geAssociations.forEach(pair => {
            if (patFilter.size === 0 || patFilter.has(pair.pattern)) {
              valid.add(pair.area);
            }
          });
        }
        break;
    }
  }

  if (dimension === 'program' && !hasAnyActiveFiltersExcept('program')) {
    appState.programs.forEach((_, pId) => valid.add(pId));
  }

  return valid;
}

/**
 * Prunes any values from a filter Set that are no longer valid under active cross-filters.
 */
function pruneInvalidSelections(filterSet, validSet) {
  let pruned = false;
  Array.from(filterSet).forEach(item => {
    if (!validSet.has(item)) {
      filterSet.delete(item);
      pruned = true;
    }
  });
  return pruned;
}

let isPopulatingFilters = false;

function populateFilterControls() {
  if (isPopulatingFilters) return;
  isPopulatingFilters = true;

  try {
    let hadPruning = false;

    const terms = getValidFacetValues('term');
    const locations = getValidFacetValues('location');
    const accs = getValidFacetValues('acc');
    const programs = getValidFacetValues('program');
    const subjects = getValidFacetValues('subject');
    const courses = getValidFacetValues('course');
    const modalities = getValidFacetValues('modality');
    const sessions = getValidFacetValues('session');
    const dayEvenings = getValidFacetValues('dayEvening');
    const gePatterns = getValidFacetValues('gePattern');
    const geAreas = getValidFacetValues('geArea');
    const traits = getValidFacetValues('traits');

    // Automatically prune invalid selections in multi-select dimensions
    if (pruneInvalidSelections(appState.filters.acc, accs)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.program, programs)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.subject, subjects)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.course, courses)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.modality, modalities)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.session, sessions)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.dayEvening, dayEvenings)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.gePattern, gePatterns)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.geArea, geAreas)) hadPruning = true;
    if (pruneInvalidSelections(appState.filters.traits, traits)) hadPruning = true;

    // Academic Term Dropdown (Main Filter)
    const termSelect = document.getElementById('filter-term');
    if (termSelect) {
      const allDatasetTerms = new Set(appState.sections.map(s => s.term).filter(Boolean));
      if (appState.filters.term && !terms.has(appState.filters.term)) {
        if (!allDatasetTerms.has(appState.filters.term)) {
          const sortedAll = sortTerms(Array.from(allDatasetTerms));
          appState.filters.term = sortedAll[0] || '';
          hadPruning = true;
        }
      }
      const currentTerm = appState.filters.term;
      const displayTerms = new Set(terms);
      if (currentTerm && allDatasetTerms.has(currentTerm)) {
        displayTerms.add(currentTerm);
      }
      const sortedTerms = sortTerms(displayTerms);
      const customTerms = (
        appState.layoutMode === 'program_coverage' &&
        !currentTerm &&
        appState.programCoverageSelectedTerms instanceof Set &&
        appState.programCoverageSelectedTerms.size > 1
      ) ? sortTerms(Array.from(appState.programCoverageSelectedTerms)) : [];

      const termKey = sortedTerms.join('|') + '::' + currentTerm + '::' + customTerms.join(',');
      if (termSelect._lastKey !== termKey) {
        termSelect._lastKey = termKey;
        termSelect.innerHTML = '<option value="">All Terms</option>';
        if (customTerms.length > 1) {
          const customOpt = document.createElement('option');
          customOpt.value = '__custom_terms__';
          customOpt.textContent = `${customTerms.join(', ')} (${customTerms.length} Terms)`;
          customOpt.selected = true;
          termSelect.appendChild(customOpt);
        }
        sortedTerms.forEach(t => {
          const opt = document.createElement('option');
          opt.value = t;
          opt.textContent = t;
          if (t === currentTerm) opt.selected = true;
          termSelect.appendChild(opt);
        });
      }
      const countTerm = document.getElementById('count-term');
      if (countTerm) countTerm.textContent = `(${terms.size})`;
    }

    // Location Dropdown (Excludes 'Other' so it never shows in dropdown)
    const locSelect = document.getElementById('filter-location');
    if (locSelect) {
      const validLocations = Array.from(locations).filter(l => l.trim().toLowerCase() !== 'other');
      if (appState.filters.location && !validLocations.includes(appState.filters.location)) {
        appState.filters.location = '';
        hadPruning = true;
      }
      const currentLoc = appState.filters.location;
      const sortedLocs = validLocations.sort();
      const locKey = sortedLocs.join('|') + '::' + currentLoc;
      if (locSelect._lastKey !== locKey) {
        locSelect._lastKey = locKey;
        locSelect.innerHTML = '<option value="">All Locations</option>';
        sortedLocs.forEach(loc => {
          const opt = document.createElement('option');
          opt.value = loc;
          opt.textContent = loc;
          if (loc === currentLoc) opt.selected = true;
          locSelect.appendChild(opt);
        });
      }
      const countLoc = document.getElementById('count-location');
      if (countLoc) countLoc.textContent = `(${validLocations.length})`;
    }

    if (updateCascadingBuildingAndRoom()) {
      hadPruning = true;
    }

    renderCheckboxList('list-ge-area', sortGeAreas(geAreas), appState.filters.geArea, 'badge-ge-area', formatGeAreaLabel);
    renderCheckboxList('list-ge-pattern', Array.from(gePatterns).sort(), appState.filters.gePattern, 'badge-ge-pattern', formatGePatternLabel);
    renderCheckboxList('list-acc', sortAccs(accs), appState.filters.acc, 'badge-acc');
    renderCheckboxList('list-program', Array.from(programs).sort(), appState.filters.program, 'badge-program', null, 'filter-program-search');
    renderCheckboxList('list-subject', Array.from(subjects).sort(), appState.filters.subject, 'badge-subject', null, 'filter-subject-search');
    renderCheckboxList('list-course', Array.from(courses).sort(), appState.filters.course, 'badge-course', null, 'filter-course-search');
    renderCheckboxList('list-modality', Array.from(modalities).sort(), appState.filters.modality, 'badge-modality');
    renderCheckboxList('list-session', Array.from(sessions).sort(), appState.filters.session, 'badge-session');
    renderCheckboxList('list-day-evening', Array.from(dayEvenings).sort(), appState.filters.dayEvening, 'badge-day-evening', formatDayEveningLabel);
    renderCheckboxList('list-traits', Array.from(traits).sort(), appState.filters.traits, 'badge-traits', null, 'filter-traits-search');

    if (hadPruning) {
      applyFiltersAndRender();
    }
  } finally {
    isPopulatingFilters = false;
  }
}

function updateCascadingBuildingAndRoom() {
  let hadPruning = false;
  const selectedBuilding = appState.filters.building;

  const validBuildings = new Set();
  const bldgDescMap = appState.buildingDescMap || new Map();
  const validRooms = new Set();

  appState.sections.forEach(sec => {
    if (matchesOtherFilters(sec, 'building')) {
      sec.scheduleBlocks.forEach(b => {
        if (b.building) {
          validBuildings.add(b.building);
          if (b.buildingDesc && !bldgDescMap.has(b.building)) {
            bldgDescMap.set(b.building, b.buildingDesc);
          }
        }
      });
    }

    if (matchesOtherFilters(sec, 'room')) {
      sec.scheduleBlocks.forEach(b => {
        if (!selectedBuilding || b.building.toLowerCase() === selectedBuilding.toLowerCase()) {
          if (b.room) validRooms.add(b.room);
        }
      });
    }
  });

  appState.buildingDescMap = bldgDescMap;

  const bldgSelect = document.getElementById('filter-building');
  if (bldgSelect) {
    if (appState.filters.building && !validBuildings.has(appState.filters.building)) {
      appState.filters.building = '';
      hadPruning = true;
    }
    const currentBldg = appState.filters.building;
    const sortedBldgs = Array.from(validBuildings).sort();
    const bldgKey = sortedBldgs.join('|') + '::' + currentBldg;
    if (bldgSelect._lastKey !== bldgKey) {
      bldgSelect._lastKey = bldgKey;
      bldgSelect.innerHTML = '<option value="">All Buildings</option>';
      sortedBldgs.forEach(bldg => {
        const opt = document.createElement('option');
        opt.value = bldg;
        const desc = bldgDescMap.get(bldg);
        opt.textContent = formatBuildingDropdownLabel(bldg, desc);
        if (bldg === currentBldg) opt.selected = true;
        bldgSelect.appendChild(opt);
      });
    }
    const countBldg = document.getElementById('count-building');
    if (countBldg) countBldg.textContent = `(${validBuildings.size})`;
  }

  const roomSelect = document.getElementById('filter-room');
  if (roomSelect) {
    if (appState.filters.room && !validRooms.has(appState.filters.room)) {
      appState.filters.room = '';
      hadPruning = true;
    }
    const currentRoom = appState.filters.room;
    const sortedRooms = Array.from(validRooms).sort();
    const roomKey = sortedRooms.join('|') + '::' + currentRoom;
    if (roomSelect._lastKey !== roomKey) {
      roomSelect._lastKey = roomKey;
      roomSelect.innerHTML = '<option value="">All Rooms</option>';
      sortedRooms.forEach(room => {
        const opt = document.createElement('option');
        opt.value = room;
        opt.textContent = room;
        if (room === currentRoom) opt.selected = true;
        roomSelect.appendChild(opt);
      });
    }
    const countRoom = document.getElementById('count-room');
    if (countRoom) countRoom.textContent = `(${validRooms.size})`;
  }

  return hadPruning;
}

function renderCheckboxList(containerId, items, selectedSet, badgeId, labelFormatter = null, searchInputId = null) {
  const container = document.getElementById(containerId);
  if (!container) return;

  const searchInput = searchInputId ? document.getElementById(searchInputId) : null;
  const searchQuery = searchInput ? searchInput.value.toLowerCase().trim() : '';

  const renderKey = items.join('|') + '::' + Array.from(selectedSet).sort().join(',') + '::' + searchQuery;
  if (container._renderKey === renderKey) {
    updateBadge(badgeId, selectedSet.size);
    return;
  }
  container._renderKey = renderKey;

  const prevScrollTop = container.scrollTop;
  container.innerHTML = '';

  items.forEach(item => {
    const label = document.createElement('label');
    label.className = 'checkbox-label';

    const checkbox = document.createElement('input');
    checkbox.type = 'checkbox';
    checkbox.value = item;
    checkbox.checked = selectedSet.has(item);

    checkbox.addEventListener('change', () => {
      if (checkbox.checked) {
        selectedSet.add(item);
        if (containerId === 'list-program') {
          appState.programCoverageSelectedProgram = item;
          appState.programCoverageCatalogView = false;
          appState.programCoverageActivePathway = 'optimal';
        }
      } else {
        selectedSet.delete(item);
        if (containerId === 'list-program') {
          if (appState.programCoverageSelectedProgram === item) {
            appState.programCoverageSelectedProgram = selectedSet.size > 0
              ? Array.from(selectedSet)[selectedSet.size - 1]
              : '';
            appState.programCoverageActivePathway = 'optimal';
          }
        }
      }
      updateBadge(badgeId, selectedSet.size);
      applyFiltersAndRender();
    });

    const span = document.createElement('span');
    const labelText = labelFormatter ? labelFormatter(item) : item;
    span.textContent = labelText;

    label.appendChild(checkbox);
    label.appendChild(span);

    if (searchQuery && !labelText.toLowerCase().includes(searchQuery)) {
      label.style.display = 'none';
    }

    container.appendChild(label);
  });

  container.scrollTop = prevScrollTop;
  updateBadge(badgeId, selectedSet.size);
}

function updateBadge(badgeId, count) {
  const badge = document.getElementById(badgeId);
  if (badge) {
    badge.textContent = count;
    if (count > 0) badge.classList.add('active');
    else badge.classList.remove('active');
  }
}

function applyFiltersAndRender() {
  const { building, room } = appState.filters;

  // Filter Parent Sections using matchesOtherFilters with no excluded dimension
  let matchedSections = appState.sections.filter(sec => matchesOtherFilters(sec, null));

  const matchedSectionIds = new Set(matchedSections.map(s => s.sectionUniqueId));

  // Filter Meeting Blocks
  let filteredBlocks = appState.scheduleBlocks.filter(block => {
    if (!matchedSectionIds.has(block.parentSection.sectionUniqueId)) return false;
    if (building && block.building.toLowerCase() !== building.toLowerCase()) return false;
    if (room && block.room.toLowerCase() !== room.toLowerCase()) return false;
    return true;
  });

  // Evaluate Conflicts and Stacked Classes across filtered set
  evaluateRoomConflicts(filteredBlocks);

  // If in GE Coverage view, show only sections belonging to the active GE audit pattern
  if (appState.layoutMode === 'ge') {
    const activePat = appState.geActivePattern || 'CALGETC';
    filteredBlocks = filteredBlocks.filter(b =>
      b.parentSection.geAssociations &&
      b.parentSection.geAssociations.some(pair => pair.pattern === activePat)
    );
  }

  // If in Evening Coverage view, show only Evening/Weekend classes
  if (appState.layoutMode === 'evening') {
    filteredBlocks = filteredBlocks.filter(isEveningBlock);
  }

  // If in Fast-Track Coverage view, analyze physical Fast-Track 1 & 2 offerings and slice by active tab
  if (appState.layoutMode === 'fasttrack') {
    const ftScopeBlocks = filteredBlocks.filter(b => isFastTrackBlock(b) && isPhysicalMeetingBlock(b));
    const ftAnalysis = analyzeFastTrackOfferings(matchedSections, ftScopeBlocks);
    appState.currentFtAnalysis = ftAnalysis;

    const activeTab = appState.fasttrackActiveTab || 'all';
    if (activeTab === 'optimized') {
      const pairedRowIds = new Set();
      const tabSecIds = new Set();
      ftAnalysis.optPairs.forEach(p => {
        if (p.block1 && p.block1.rowId) pairedRowIds.add(p.block1.rowId);
        if (p.block2 && p.block2.rowId) pairedRowIds.add(p.block2.rowId);
        if (p.sec1 && p.sec1.sectionUniqueId) tabSecIds.add(p.sec1.sectionUniqueId);
        if (p.sec2 && p.sec2.sectionUniqueId) tabSecIds.add(p.sec2.sectionUniqueId);
      });
      filteredBlocks = ftScopeBlocks.filter(b => {
        const rowId = (b.meetingRow && b.meetingRow.rowId) || b.rowId;
        return pairedRowIds.has(rowId);
      });
      matchedSections = matchedSections.filter(s => tabSecIds.has(s.sectionUniqueId));
    } else if (activeTab === 'unoptimized') {
      const pairedRowIds = new Set();
      const tabSecIds = new Set();
      ftAnalysis.unoptPairs.forEach(p => {
        if (p.block1 && p.block1.rowId) pairedRowIds.add(p.block1.rowId);
        if (p.block2 && p.block2.rowId) pairedRowIds.add(p.block2.rowId);
        if (p.sec1 && p.sec1.sectionUniqueId) tabSecIds.add(p.sec1.sectionUniqueId);
        if (p.sec2 && p.sec2.sectionUniqueId) tabSecIds.add(p.sec2.sectionUniqueId);
      });
      filteredBlocks = ftScopeBlocks.filter(b => {
        const rowId = (b.meetingRow && b.meetingRow.rowId) || b.rowId;
        return pairedRowIds.has(rowId);
      });
      matchedSections = matchedSections.filter(s => tabSecIds.has(s.sectionUniqueId));
    } else if (activeTab === 'unpaired') {
      const unpairedRowIds = new Set();
      const tabSecIds = new Set();
      ftAnalysis.unpairedList.forEach(u => {
        if (u.block && u.block.rowId) unpairedRowIds.add(u.block.rowId);
        if (u.section && u.section.sectionUniqueId) tabSecIds.add(u.section.sectionUniqueId);
      });
      filteredBlocks = ftScopeBlocks.filter(b => {
        const rowId = (b.meetingRow && b.meetingRow.rowId) || b.rowId;
        return unpairedRowIds.has(rowId);
      });
      matchedSections = matchedSections.filter(s => tabSecIds.has(s.sectionUniqueId));
    } else {
      // 'all' tab: all physical Fast-Track blocks in current scope
      filteredBlocks = ftScopeBlocks;
      const ftSecIds = new Set();
      ftAnalysis.pairs.forEach(p => {
        if (p.sec1 && p.sec1.sectionUniqueId) ftSecIds.add(p.sec1.sectionUniqueId);
        if (p.sec2 && p.sec2.sectionUniqueId) ftSecIds.add(p.sec2.sectionUniqueId);
      });
      ftAnalysis.unpairedList.forEach(u => {
        if (u.section && u.section.sectionUniqueId) ftSecIds.add(u.section.sectionUniqueId);
      });
      matchedSections = matchedSections.filter(s => ftSecIds.has(s.sectionUniqueId));
    }
  }

  // If in Efficiency Audit view, analyze enrollment efficiency and slice by active tab
  if (appState.layoutMode === 'efficiency') {
    const effAnalysis = analyzeEnrollmentEfficiency(matchedSections, filteredBlocks);
    appState.currentEfficiencyAnalysis = effAnalysis;

    const activeTab = appState.efficiencyActiveTab || 'all';
    let tabSecs = matchedSections;
    if (activeTab === 'low_enrolled') {
      tabSecs = effAnalysis.lowEnrolledSections;
    } else if (activeTab === 'healthy') {
      tabSecs = effAnalysis.healthySections;
    } else if (activeTab === 'critical') {
      tabSecs = effAnalysis.criticalSections;
    } else if (activeTab === 'high_lost_ftes') {
      tabSecs = effAnalysis.highLostFtesSections;
    }

    if (activeTab !== 'all') {
      const tabSecIdSet = new Set(tabSecs.map(s => s.sectionUniqueId));
      filteredBlocks = filteredBlocks.filter(b => tabSecIdSet.has(b.parentSection.sectionUniqueId));
      matchedSections = tabSecs;
    }
  }

  // If in Program Coverage view, analyze program offerings & student schedule completability and slice if in Day/Room grid view
  if (appState.layoutMode === 'program_coverage') {
    let activeProgId = '';
    if (appState.filters.program.size > 0) {
      if (appState.programCoverageSelectedProgram && appState.filters.program.has(appState.programCoverageSelectedProgram)) {
        activeProgId = appState.programCoverageSelectedProgram;
      } else {
        activeProgId = Array.from(appState.filters.program)[appState.filters.program.size - 1];
        appState.programCoverageSelectedProgram = activeProgId;
      }
    } else {
      activeProgId = appState.programCoverageSelectedProgram;
    }

    if (!activeProgId && !appState.programCoverageCatalogView && appState.programs.size > 0) {
      const busProg = 'S078 - Business Administration 2.0 for Transfer AS-T';
      activeProgId = appState.programs.has(busProg) ? busProg : Array.from(appState.programs.keys())[0];
      appState.programCoverageSelectedProgram = activeProgId;
    }

    const progAnalysis = getOrComputeProgramCoverageAnalysis(activeProgId);

    // If Day View or Room View is toggled beneath the coverage audit
    if (appState.programCoverageSubLayout === 'day' || appState.programCoverageSubLayout === 'room') {
      const activeTab = appState.programCoverageActiveTab || 'chains';
      const targetCourses = new Set();
      let usePathwaySecIds = null;
      if (progAnalysis && progAnalysis.single) {
        if (activeTab === 'chains' && progAnalysis.single.simulation) {
          const pathways = progAnalysis.single.simulation.pathways || {};
          const chosenKey = appState.programCoverageActivePathway || 'optimal';
          const activePathway = pathways[chosenKey] || pathways.optimal;
          if (activePathway && Array.isArray(activePathway.assigned) && activePathway.assigned.length > 0) {
            const secIdSet = new Set();
            let hasPhysicalOrTimed = false;
            activePathway.assigned.forEach(item => {
              if (item.section && item.section.sectionUniqueId) {
                secIdSet.add(item.section.sectionUniqueId);
                if (!item.isAsync && item.section.scheduleBlocks && item.section.scheduleBlocks.some(b => b.days && b.days.length > 0 && b.startMinutes !== null)) {
                  hasPhysicalOrTimed = true;
                }
              }
            });
            if (hasPhysicalOrTimed && secIdSet.size > 0) {
              usePathwaySecIds = secIdSet;
            }
          }
        }
        if (!usePathwaySecIds) {
        if (activeTab === 'scheduled') {
          progAnalysis.single.scheduledCourses.forEach(c => {
            targetCourses.add(c.course);
            (c.sections || []).forEach(s => targetCourses.add(s.course));
            if (c.course.endsWith('ABCD')) {
              const base = c.course.slice(0, -4);
              ['A', 'B', 'C', 'D'].forEach(l => targetCourses.add(`${base}${l}`));
            }
          });
        } else if (activeTab === 'missing') {
          targetCourses.clear();
        } else if (activeTab === 'ge') {
          if (progAnalysis.single.geAudit) {
            progAnalysis.single.geAudit.areas.forEach(a => {
              (a.courses || []).forEach(c => targetCourses.add(c));
            });
          }
        } else {
          // 'all'
          progAnalysis.single.requiredCourses.forEach(c => {
            targetCourses.add(c);
            if (c.endsWith('ABCD')) {
              const base = c.slice(0, -4);
              ['A', 'B', 'C', 'D'].forEach(l => targetCourses.add(`${base}${l}`));
            }
          });
        }
        }
      }

      if (usePathwaySecIds) {
        const hasCustomTerms = appState.programCoverageSelectedTerms instanceof Set && appState.programCoverageSelectedTerms.size > 0;
        if (hasCustomTerms) {
          matchedSections = appState.sections.filter(s => usePathwaySecIds.has(s.sectionUniqueId));
          filteredBlocks = appState.scheduleBlocks.filter(b => {
            if (!usePathwaySecIds.has(b.parentSection.sectionUniqueId)) return false;
            if (building && b.building.toLowerCase() !== building.toLowerCase()) return false;
            if (room && b.room.toLowerCase() !== room.toLowerCase()) return false;
            return true;
          });
        } else {
          matchedSections = matchedSections.filter(s => usePathwaySecIds.has(s.sectionUniqueId));
          filteredBlocks = filteredBlocks.filter(b => usePathwaySecIds.has(b.parentSection.sectionUniqueId));
        }
      } else if (targetCourses.size > 0) {
        matchedSections = matchedSections.filter(s => targetCourses.has(s.course));
        const matchedSecIds = new Set(matchedSections.map(s => s.sectionUniqueId));
        filteredBlocks = filteredBlocks.filter(b => matchedSecIds.has(b.parentSection.sectionUniqueId));
      } else if (activeTab === 'missing') {
        matchedSections = [];
        filteredBlocks = [];
      }
    }
  }

  // If in Waitlist Audit view, analyze waitlist demand and slice by active tab
  if (appState.layoutMode === 'waitlist') {
    const waitlistAnalysis = analyzeWaitlistDemand(matchedSections, filteredBlocks);
    appState.currentWaitlistAnalysis = waitlistAnalysis;

    const activeTab = appState.waitlistActiveTab || 'all';
    let targetCohorts = waitlistAnalysis.allCohorts;
    if (activeTab === 'actionable') {
      targetCohorts = waitlistAnalysis.actionableCohorts;
    } else if (activeTab === 'absorb') {
      targetCohorts = waitlistAnalysis.absorbCohorts;
    } else if (activeTab === 'monitor') {
      targetCohorts = waitlistAnalysis.monitorCohorts;
    }

    if (appState.waitlistModalityFilter && appState.waitlistModalityFilter !== 'all') {
      targetCohorts = targetCohorts.filter(c => c.modality === appState.waitlistModalityFilter);
    }

    const waitlistSecIds = new Set();
    targetCohorts.forEach(c => {
      c.sections.forEach(s => waitlistSecIds.add(s.sectionUniqueId));
    });

    matchedSections = matchedSections.filter(s => waitlistSecIds.has(s.sectionUniqueId));
    filteredBlocks = filteredBlocks.filter(b => waitlistSecIds.has(b.parentSection.sectionUniqueId));
  }

  // If in ZTC / Textbook Cost Audit view, analyze all programs and optionally slice grid to selected program/course
  if (appState.layoutMode === 'ztc') {
    const ztcAnalysis = analyzeProgramTextbookCosts(matchedSections);
    appState.currentZtcAnalysis = ztcAnalysis;

    if (appState.ztcSelectedProgram) {
      const selectedProgStats = ztcAnalysis.programMap.get(appState.ztcSelectedProgram);
      if (selectedProgStats) {
        const targetSecIds = new Set();
        const activeCourseTab = appState.ztcCourseTab || 'all';
        const selectedCourseNorm = (appState.ztcSelectedCourse || '').toUpperCase();

        selectedProgStats.courses.forEach(c => {
          if (selectedCourseNorm && c.course !== selectedCourseNorm) return;
          if (activeCourseTab === 'trad_only' && c.bestCostTier !== 'TRAD') return;
          if (activeCourseTab === 'unscheduled' && c.isScheduled) return;
          if (activeCourseTab === 'ztc' && !c.hasZtc) return;
          if (activeCourseTab === 'lct' && !c.hasLct) return;
          c.sections.forEach(s => targetSecIds.add(s.sectionUniqueId));
        });

        matchedSections = matchedSections.filter(s => targetSecIds.has(s.sectionUniqueId));
        filteredBlocks = filteredBlocks.filter(b => targetSecIds.has(b.parentSection.sectionUniqueId));
      } else {
        appState.ztcSelectedProgram = '';
        appState.ztcSelectedCourse = '';
      }
    }
  }

  // REQUIREMENT 1: If Conflict Mode is active:
  if (appState.isConflictMode) {
    if (appState.conflictsOnly) {
      filteredBlocks = filteredBlocks.filter(b => b.isConflict);
    } else {
      // "Show in Context": Show all classes in context, but ONLY for classrooms with one or more conflicts!
      const conflictRooms = new Set();
      (appState.conflicts || []).forEach(c => {
        const key = `${c.building} ${c.room}`.trim().toUpperCase();
        if (key) conflictRooms.add(key);
      });
      filteredBlocks = filteredBlocks.filter(b => {
        const key = `${b.building} ${b.room}`.trim().toUpperCase();
        return conflictRooms.has(key);
      });
      const contextSecIds = new Set(filteredBlocks.map(b => b.parentSection.sectionUniqueId));
      matchedSections = matchedSections.filter(s => contextSecIds.has(s.sectionUniqueId));
    }
  }

  appState.filteredBlocks = filteredBlocks;
  appState.filteredSections = matchedSections;

  document.getElementById('stat-total-sections').textContent = appState.sections.length;
  document.getElementById('stat-total-meetings').textContent = appState.scheduleBlocks.length;
  document.getElementById('status-sections-count').textContent = matchedSections.length;
  document.getElementById('status-meetings-count').textContent = filteredBlocks.length;

  renderActiveFilterPills();
  dispatchViewRender();

  // Dynamically update cascading filter controls
  populateFilterControls();
}

function renderActiveFilterPills() {
  const container = document.getElementById('active-pills-list');
  const bar = document.getElementById('active-filters-bar');
  if (!container || !bar) return;

  container.innerHTML = '';
  let activeCount = 0;

  function addPill(label, value, onRemove) {
    activeCount++;
    const pill = document.createElement('div');
    pill.className = 'filter-pill';
    pill.innerHTML = `<span>${label}: <strong>${value}</strong></span><span class="pill-remove">&times;</span>`;
    pill.querySelector('.pill-remove').addEventListener('click', onRemove);
    container.appendChild(pill);
  }

  if (appState.filters.term) {
    addPill('Term', appState.filters.term, () => {
      appState.filters.term = '';
      appState.programCoverageSelectedTerms = null;
      const termSelect = document.getElementById('filter-term');
      if (termSelect) {
        termSelect._lastKey = null;
        termSelect.value = '';
      }
      populateFilterControls();
      applyFiltersAndRender();
    });
  } else if (
    appState.layoutMode === 'program_coverage' &&
    appState.programCoverageSelectedTerms instanceof Set &&
    appState.programCoverageSelectedTerms.size > 1
  ) {
    const customList = sortTerms(Array.from(appState.programCoverageSelectedTerms));
    addPill('Terms', customList.join(', '), () => {
      appState.programCoverageSelectedTerms = null;
      const termSelect = document.getElementById('filter-term');
      if (termSelect) {
        termSelect._lastKey = null;
        termSelect.value = '';
      }
      populateFilterControls();
      applyFiltersAndRender();
    });
  }

  if (appState.filters.search) {
    addPill('Search', appState.filters.search, () => {
      appState.filters.search = '';
      document.getElementById('filter-search').value = '';
      applyFiltersAndRender();
    });
  }

  if (appState.filters.location) {
    addPill('Location', appState.filters.location, () => {
      appState.filters.location = '';
      document.getElementById('filter-location').value = '';
      updateCascadingBuildingAndRoom();
      applyFiltersAndRender();
    });
  }

  if (appState.filters.building) {
    const bldgCode = appState.filters.building;
    const bldgDesc = appState.buildingDescMap?.get(bldgCode);
    const bldgLabel = formatBuildingDropdownLabel(bldgCode, bldgDesc);
    addPill('Building', bldgLabel, () => {
      appState.filters.building = '';
      document.getElementById('filter-building').value = '';
      updateCascadingBuildingAndRoom();
      applyFiltersAndRender();
    });
  }

  if (appState.filters.room) {
    addPill('Room', appState.filters.room, () => {
      appState.filters.room = '';
      document.getElementById('filter-room').value = '';
      applyFiltersAndRender();
    });
  }

  appState.filters.dayEvening.forEach(val => {
    addPill('Day/Evening', formatDayEveningLabel(val), () => {
      appState.filters.dayEvening.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.geArea.forEach(area => {
    addPill('GE Area', `Area ${area}`, () => {
      appState.filters.geArea.delete(area);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.gePattern.forEach(pat => {
    addPill('GE Pattern', formatGePatternLabel(pat), () => {
      appState.filters.gePattern.delete(pat);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.acc.forEach(val => {
    addPill('ACC', val, () => {
      appState.filters.acc.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.program.forEach(val => {
    addPill('Program', val, () => {
      appState.filters.program.delete(val);
      if (appState.programCoverageSelectedProgram === val) {
        appState.programCoverageSelectedProgram = appState.filters.program.size > 0
          ? Array.from(appState.filters.program)[appState.filters.program.size - 1]
          : '';
        appState.programCoverageActivePathway = 'optimal';
      }
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.subject.forEach(val => {
    addPill('Subject', val, () => {
      appState.filters.subject.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.course.forEach(val => {
    addPill('Course', val, () => {
      appState.filters.course.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.modality.forEach(val => {
    addPill('Modality', val, () => {
      appState.filters.modality.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.session.forEach(val => {
    addPill('Session', val, () => {
      appState.filters.session.delete(val);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  appState.filters.traits.forEach(trait => {
    addPill('Trait', trait, () => {
      appState.filters.traits.delete(trait);
      populateFilterControls();
      applyFiltersAndRender();
    });
  });

  bar.style.display = activeCount > 0 ? 'flex' : 'none';
}

// --- 7. SCHEDULE GRID & VIEW MODE DISPATCHER ---

/**
 * Dispatches view rendering based on active layout mode:
 * - 'day': Standard Day View calendar with side-by-side tiles
 * - 'room': Stacked Room View (vertically stacked grids by Building/Room)
 * - 'ge': General Education Coverage Audit Dashboard & GE Schedule (swappable to Day or Room View)
 * - 'evening': Evening & Weekend Coverage Audit Dashboard & Schedule (swappable to Day or Room View)
 * - 'fasttrack': Fast-Track Coverage Audit Dashboard & Schedule (swappable to Day or Room View)
 */
function dispatchViewRender() {
  const welcomeHero = document.getElementById('welcome-upload-hero');
  const standardGrid = document.getElementById('schedule-grid');
  const stackedContainer = document.getElementById('room-matrix-stacked');
  const geContainer = document.getElementById('ge-coverage-container');
  const eveningContainer = document.getElementById('evening-coverage-container');
  const fasttrackContainer = document.getElementById('fasttrack-coverage-container');
  const efficiencyContainer = document.getElementById('efficiency-container');
  const programContainer = document.getElementById('program-coverage-container');
  const waitlistContainer = document.getElementById('waitlist-coverage-container');
  const ztcContainer = document.getElementById('ztc-coverage-container');

  // If no sections are loaded yet, display prominent Step 1 upload hero
  if (appState.sections.length === 0) {
    if (welcomeHero) welcomeHero.style.display = 'flex';
    if (standardGrid) standardGrid.style.display = 'none';
    if (stackedContainer) stackedContainer.style.display = 'none';
    if (geContainer) geContainer.style.display = 'none';
    if (eveningContainer) eveningContainer.style.display = 'none';
    if (fasttrackContainer) fasttrackContainer.style.display = 'none';
    if (efficiencyContainer) efficiencyContainer.style.display = 'none';
    if (programContainer) programContainer.style.display = 'none';
    if (waitlistContainer) waitlistContainer.style.display = 'none';
    if (ztcContainer) ztcContainer.style.display = 'none';
    return;
  }

  // Hide welcome hero once data is loaded
  if (welcomeHero) welcomeHero.style.display = 'none';

  // Hide all audit containers first (the active mode below will reveal its own)
  if (geContainer) geContainer.style.display = 'none';
  if (eveningContainer) eveningContainer.style.display = 'none';
  if (fasttrackContainer) fasttrackContainer.style.display = 'none';
  if (efficiencyContainer) efficiencyContainer.style.display = 'none';
  if (programContainer) programContainer.style.display = 'none';
  if (waitlistContainer) waitlistContainer.style.display = 'none';
  if (ztcContainer) ztcContainer.style.display = 'none';

  if (appState.layoutMode === 'room') {
    if (standardGrid) standardGrid.style.display = 'none';
    if (stackedContainer) {
      stackedContainer.style.display = 'flex';
      renderStackedRoomMatrix();
    }
  } else if (appState.layoutMode === 'ge') {
    if (geContainer) {
      geContainer.style.display = 'flex';
      renderGeCoverageDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View
    if (appState.geSubLayout === 'room') {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    } else {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    }
  } else if (appState.layoutMode === 'evening') {
    if (eveningContainer) {
      eveningContainer.style.display = 'flex';
      renderEveningCoverageDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View
    if (appState.eveningSubLayout === 'room') {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    } else {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    }
  } else if (appState.layoutMode === 'fasttrack') {
    if (fasttrackContainer) {
      fasttrackContainer.style.display = 'flex';
      renderFastTrackCoverageDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View
    if (appState.fasttrackSubLayout === 'room') {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    } else {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    }
  } else if (appState.layoutMode === 'efficiency') {
    if (efficiencyContainer) {
      efficiencyContainer.style.display = 'flex';
      renderEfficiencyDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View
    if (appState.efficiencySubLayout === 'room') {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    } else {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    }
  } else if (appState.layoutMode === 'program_coverage') {
    if (programContainer) {
      programContainer.style.display = 'flex';
      renderProgramCoverageDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View (Default to Room View)
    if (appState.programCoverageSubLayout === 'day') {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    } else {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    }
  } else if (appState.layoutMode === 'waitlist') {
    if (waitlistContainer) {
      waitlistContainer.style.display = 'flex';
      renderWaitlistDashboard();
    }
    // Swap grid below coverage audit to either Day View or Room View (Default to Room View)
    if (appState.waitlistSubLayout === 'day') {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    } else {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    }
  } else if (appState.layoutMode === 'ztc') {
    if (ztcContainer) {
      ztcContainer.style.display = 'flex';
      renderZtcDashboard();
    }
    // Swap grid below ZTC audit to either Day View or Room View (Default to Room View)
    if (appState.ztcSubLayout === 'day') {
      if (stackedContainer) stackedContainer.style.display = 'none';
      if (standardGrid) {
        standardGrid.style.display = 'grid';
        renderScheduleGrid();
      }
    } else {
      if (standardGrid) standardGrid.style.display = 'none';
      if (stackedContainer) {
        stackedContainer.style.display = 'flex';
        renderStackedRoomMatrix();
      }
    }
  } else {
    // Default 'day' view
    if (stackedContainer) stackedContainer.style.display = 'none';
    if (standardGrid) {
      standardGrid.style.display = 'grid';
      renderScheduleGrid();
    }
  }
}

/**
 * Google Calendar Style Interval Graph Partitioning Algorithm:
 * Resolves overlapping tiles within a day column and assigns sub-column slots.
 */
function resolveTileOverlaps(dayBlocks) {
  if (dayBlocks.length === 0) return [];

  const sorted = [...dayBlocks].sort((a, b) => {
    if (a.startMinutes !== b.startMinutes) return a.startMinutes - b.startMinutes;
    return b.duration - a.duration;
  });

  const clusters = [];
  let currentCluster = [];
  let clusterEnd = -1;

  sorted.forEach(block => {
    if (currentCluster.length === 0) {
      currentCluster.push(block);
      clusterEnd = block.endMinutes;
    } else {
      if (block.startMinutes < clusterEnd) {
        currentCluster.push(block);
        clusterEnd = Math.max(clusterEnd, block.endMinutes);
      } else {
        clusters.push(currentCluster);
        currentCluster = [block];
        clusterEnd = block.endMinutes;
      }
    }
  });

  if (currentCluster.length > 0) {
    clusters.push(currentCluster);
  }

  clusters.forEach(cluster => {
    const columns = [];

    cluster.forEach(block => {
      let placedCol = -1;
      for (let i = 0; i < columns.length; i++) {
        const lastInCol = columns[i][columns[i].length - 1];
        if (block.startMinutes >= lastInCol.endMinutes) {
          columns[i].push(block);
          placedCol = i;
          break;
        }
      }

      if (placedCol === -1) {
        columns.push([block]);
        placedCol = columns.length - 1;
      }

      block.layoutCol = placedCol;
    });

    const totalCols = columns.length;
    cluster.forEach(block => {
      block.totalCols = totalCols;
    });
  });

  return sorted;
}

/**
 * Standard Day Calendar View (Single Grid with Smart Overlapping Column Placements)
 */
function renderScheduleGrid() {
  const gridContainer = document.getElementById('schedule-grid');
  if (!gridContainer) return;
  gridContainer.innerHTML = '';

  const blocks = appState.filteredBlocks;

  // Limit Day View to <= 200 blocks to prevent overcrowded congestion
  if (blocks.length > 200) {
    gridContainer.style.gridTemplateColumns = '1fr';
    gridContainer.style.gridTemplateRows = 'auto';
    gridContainer.innerHTML = `
      <div class="grid-limit-warning">
        <div class="limit-warning-icon">
          <svg width="34" height="34" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>
        </div>
        <h3>Too Many Sections to Display in Day View</h3>
        <p>The current selection contains <strong>${blocks.length} scheduled meetings</strong>. Day View is limited to displaying up to 200 blocks to prevent visual clutter and overlapping congestion.</p>
        <p class="limit-warning-hint">Please update your filters (such as Location, Building, or Subject) to narrow down results, or switch to the <strong>Room View</strong> to inspect grids room-by-room.</p>
        <button type="button" class="btn btn-switch-room-matrix" id="btn-switch-to-room-matrix">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="9" y1="21" x2="9" y2="9"/></svg>
          <span>Switch to Room View</span>
        </button>
      </div>
    `;

    document.getElementById('btn-switch-to-room-matrix')?.addEventListener('click', () => {
      if (appState.layoutMode === 'ge') {
        appState.geSubLayout = 'room';
      } else if (appState.layoutMode === 'evening') {
        appState.eveningSubLayout = 'room';
      } else if (appState.layoutMode === 'fasttrack') {
        appState.fasttrackSubLayout = 'room';
      } else if (appState.layoutMode === 'efficiency') {
        appState.efficiencySubLayout = 'room';
      } else if (appState.layoutMode === 'program_coverage') {
        appState.programCoverageSubLayout = 'room';
      } else if (appState.layoutMode === 'waitlist') {
        appState.waitlistSubLayout = 'room';
      } else if (appState.layoutMode === 'ztc') {
        appState.ztcSubLayout = 'room';
      } else {
        appState.layoutMode = 'room';
        updateLayoutButtonUI('room');
      }
      dispatchViewRender();
    });

    return;
  }

  let displayDays = [1, 2, 3, 4, 5];
  if (appState.daySpan === 6) displayDays = [1, 2, 3, 4, 5, 6];
  if (appState.daySpan === 7) displayDays = [1, 2, 3, 4, 5, 6, 7];
  if (appState.daySpan === 'weekend') displayDays = [5, 6, 7];
  if (appState.daySpan === 'active') {
    const activeDayNums = new Set(blocks.map(b => b.day));
    displayDays = [1, 2, 3, 4, 5, 6, 7].filter(d => activeDayNums.has(d));
    if (displayDays.length === 0) displayDays = [1, 2, 3, 4, 5];
  }

  let minMinutes = 7 * 60;
  let maxMinutes = 22 * 60;

  if (blocks.length > 0) {
    const earliestClass = Math.min(...blocks.map(b => b.startMinutes));
    const latestClass = Math.max(...blocks.map(b => b.endMinutes));
    minMinutes = Math.max(6 * 60, Math.floor((earliestClass - 30) / 60) * 60);
    maxMinutes = Math.min(23 * 60, Math.ceil((latestClass + 30) / 60) * 60);
  }

  const slotDuration = 30;
  const totalSlots = Math.ceil((maxMinutes - minMinutes) / slotDuration);
  const rowHeightPx = 32;

  const dayColCount = displayDays.length;
  gridContainer.style.gridTemplateColumns = `80px repeat(${dayColCount}, minmax(180px, 1fr))`;
  gridContainer.style.gridTemplateRows = `auto repeat(${totalSlots}, ${rowHeightPx}px)`;

  const cornerCell = document.createElement('div');
  cornerCell.className = 'grid-corner-cell';
  cornerCell.textContent = 'TIME';
  gridContainer.appendChild(cornerCell);

  displayDays.forEach((dayNum, dayIndex) => {
    const dayMeta = DAY_MAP[dayNum];
    const dayHeader = document.createElement('div');
    dayHeader.className = 'grid-day-header';
    dayHeader.style.gridColumn = `${dayIndex + 2}`;
    dayHeader.style.gridRow = '1';

    const dayBlocks = blocks.filter(b => b.day === dayNum);

    const nameSpan = document.createElement('span');
    nameSpan.className = 'day-name';
    nameSpan.textContent = dayMeta.name;

    const countSpan = document.createElement('span');
    countSpan.className = 'day-count';
    countSpan.textContent = `${dayBlocks.length} meetings`;

    dayHeader.appendChild(nameSpan);
    dayHeader.appendChild(countSpan);
    gridContainer.appendChild(dayHeader);
  });

  for (let slot = 0; slot < totalSlots; slot++) {
    const slotMinutes = minMinutes + (slot * slotDuration);
    const isHourMark = slotMinutes % 60 === 0;

    const timeCell = document.createElement('div');
    timeCell.className = `grid-time-cell ${isHourMark ? 'hour-mark' : ''}`;
    timeCell.style.gridColumn = '1';
    timeCell.style.gridRow = `${slot + 2}`;
    timeCell.textContent = isHourMark ? formatMinutesToAmPm(slotMinutes) : `:30`;
    gridContainer.appendChild(timeCell);
  }

  displayDays.forEach((dayNum, dayIndex) => {
    const dayColIndex = dayIndex + 2;

    for (let slot = 0; slot < totalSlots; slot++) {
      const slotMinutes = minMinutes + (slot * slotDuration);
      const isHourMark = slotMinutes % 60 === 0;

      const cell = document.createElement('div');
      cell.className = `grid-cell ${isHourMark ? 'hour-mark' : ''}`;
      cell.style.gridColumn = `${dayColIndex}`;
      cell.style.gridRow = `${slot + 2}`;
      gridContainer.appendChild(cell);
    }

    const dayCanvas = document.createElement('div');
    dayCanvas.className = 'grid-day-column';
    dayCanvas.style.gridColumn = `${dayColIndex}`;
    dayCanvas.style.gridRow = `2 / span ${totalSlots}`;
    dayCanvas.style.height = `${totalSlots * rowHeightPx}px`;

    const dayBlocks = blocks.filter(b => b.day === dayNum);
    const resolvedBlocks = resolveTileOverlaps(dayBlocks);

    resolvedBlocks.forEach(block => {
      const topOffset = ((block.startMinutes - minMinutes) / slotDuration) * rowHeightPx;
      const tileHeight = Math.max(((block.endMinutes - block.startMinutes) / slotDuration) * rowHeightPx - 2, 28);
      const colWidthPercent = 100 / block.totalCols;
      const leftPercent = block.layoutCol * colWidthPercent;

      const tileEl = createScheduleTileElement(block, leftPercent, colWidthPercent, topOffset, tileHeight);
      dayCanvas.appendChild(tileEl);
    });

    gridContainer.appendChild(dayCanvas);
  });

  if (blocks.length === 0) {
    const emptyState = document.createElement('div');
    emptyState.className = 'grid-empty-state';
    emptyState.style.gridColumn = `1 / span ${dayColCount + 1}`;
    emptyState.style.gridRow = '2 / span 10';
    emptyState.innerHTML = `
      <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="8" y1="12" x2="16" y2="12"/></svg>
      <h3>No Schedule Sections Match Active Criteria</h3>
      <p>Adjust your location, building, GE pattern, or conflict filters to see classes.</p>
    `;
    gridContainer.appendChild(emptyState);
  }
}

/**
 * REQUIREMENT 2: STACKED ROOM MATRIX VIEW
 * Vertically stacks dedicated weekly calendar grids for each Building & Room currently in view.
 */
function renderStackedRoomMatrix() {
  const container = document.getElementById('room-matrix-stacked');
  if (!container) return;
  container.innerHTML = '';

  const blocks = appState.filteredBlocks;
  if (blocks.length === 0) {
    container.innerHTML = `
      <div class="grid-empty-state">
        <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><line x1="8" y1="12" x2="16" y2="12"/></svg>
        <h3>No Rooms with Sections in Current Filter</h3>
        <p>Adjust your filters to see room schedules.</p>
      </div>
    `;
    return;
  }

  // Group blocks by unique Building & Room
  const roomGroups = new Map();
  blocks.forEach(b => {
    const key = `${b.building} ${b.room}`.trim() || 'Unassigned Room';
    if (!roomGroups.has(key)) {
      roomGroups.set(key, []);
    }
    roomGroups.get(key).push(b);
  });

  const sortedRooms = Array.from(roomGroups.keys()).sort();

  let displayDays = [1, 2, 3, 4, 5];
  if (appState.daySpan === 6) displayDays = [1, 2, 3, 4, 5, 6];
  if (appState.daySpan === 7) displayDays = [1, 2, 3, 4, 5, 6, 7];
  if (appState.daySpan === 'weekend') displayDays = [5, 6, 7];
  if (appState.daySpan === 'active') {
    const activeDayNums = new Set(blocks.map(b => b.day));
    displayDays = [1, 2, 3, 4, 5, 6, 7].filter(d => activeDayNums.has(d));
    if (displayDays.length === 0) displayDays = [1, 2, 3, 4, 5];
  }

  const slotDuration = 30;
  const rowHeightPx = 32;
  let minMinutes = 7 * 60;
  let maxMinutes = 22 * 60;
  if (blocks.length > 0) {
    const earliestClass = Math.min(...blocks.map(b => b.startMinutes));
    const latestClass = Math.max(...blocks.map(b => b.endMinutes));
    minMinutes = Math.max(6 * 60, Math.floor((earliestClass - 30) / 60) * 60);
    maxMinutes = Math.min(23 * 60, Math.ceil((latestClass + 30) / 60) * 60);
  }
  const totalSlots = Math.ceil((maxMinutes - minMinutes) / slotDuration);

  // Render a clean stacked card for each room
  sortedRooms.forEach(roomKey => {
    const roomBlocks = roomGroups.get(roomKey);
    const firstBlock = roomBlocks[0];
    const bldgDesc = firstBlock.buildingDesc || firstBlock.building;
    const campusLoc = firstBlock.parentSection.location || 'Campus';
    const coursesInRoom = Array.from(new Set(roomBlocks.map(b => b.parentSection.course))).sort();

    const card = document.createElement('div');
    card.className = 'room-matrix-card';

    // Room Card Header
    const cardHeader = document.createElement('div');
    cardHeader.className = 'room-card-header';
    cardHeader.innerHTML = `
      <div class="room-card-title-group">
        <span class="room-code-badge">${roomKey}</span>
        <div>
          <div class="room-bldg-desc">${bldgDesc}</div>
          <div style="font-size:11px; color:var(--text-muted);">${campusLoc.includes('Campus') ? campusLoc : `${campusLoc} Campus`}</div>
        </div>
      </div>
      <div class="room-card-meta">
        <span class="room-meta-pill"><strong>${roomBlocks.length}</strong> Meetings Scheduled</span>
        <span class="room-meta-pill">Courses: <strong>${coursesInRoom.join(', ')}</strong></span>
      </div>
    `;
    card.appendChild(cardHeader);

    // Dedicated Calendar Grid for this Room
    const gridWrapper = document.createElement('div');
    gridWrapper.className = 'room-calendar-grid-wrapper';

    const roomGrid = document.createElement('div');
    roomGrid.className = 'schedule-grid';
    roomGrid.style.gridTemplateColumns = `80px repeat(${displayDays.length}, minmax(160px, 1fr))`;
    roomGrid.style.gridTemplateRows = `auto repeat(${totalSlots}, ${rowHeightPx}px)`;

    const cornerCell = document.createElement('div');
    cornerCell.className = 'grid-corner-cell';
    cornerCell.textContent = 'TIME';
    roomGrid.appendChild(cornerCell);

    displayDays.forEach((dayNum, dayIndex) => {
      const dayMeta = DAY_MAP[dayNum];
      const dayHeader = document.createElement('div');
      dayHeader.className = 'grid-day-header';
      dayHeader.style.gridColumn = `${dayIndex + 2}`;
      dayHeader.style.gridRow = '1';

      const meetingsOnDay = roomBlocks.filter(b => b.day === dayNum);
      dayHeader.innerHTML = `
        <span class="day-name">${dayMeta.name}</span>
        <span class="day-count">${meetingsOnDay.length} in this room</span>
      `;
      roomGrid.appendChild(dayHeader);
    });

    for (let slot = 0; slot < totalSlots; slot++) {
      const slotMinutes = minMinutes + (slot * slotDuration);
      const isHourMark = slotMinutes % 60 === 0;

      const timeCell = document.createElement('div');
      timeCell.className = `grid-time-cell ${isHourMark ? 'hour-mark' : ''}`;
      timeCell.style.gridColumn = '1';
      timeCell.style.gridRow = `${slot + 2}`;
      timeCell.textContent = isHourMark ? formatMinutesToAmPm(slotMinutes) : ':30';
      roomGrid.appendChild(timeCell);
    }

    displayDays.forEach((dayNum, dayIndex) => {
      const dayColIndex = dayIndex + 2;

      for (let slot = 0; slot < totalSlots; slot++) {
        const slotMinutes = minMinutes + (slot * slotDuration);
        const isHourMark = slotMinutes % 60 === 0;

        const cell = document.createElement('div');
        cell.className = `grid-cell ${isHourMark ? 'hour-mark' : ''}`;
        cell.style.gridColumn = `${dayColIndex}`;
        cell.style.gridRow = `${slot + 2}`;
        roomGrid.appendChild(cell);
      }

      const dayCanvas = document.createElement('div');
      dayCanvas.className = 'grid-day-column';
      dayCanvas.style.gridColumn = `${dayColIndex}`;
      dayCanvas.style.gridRow = `2 / span ${totalSlots}`;
      dayCanvas.style.height = `${totalSlots * rowHeightPx}px`;

      const dayRoomBlocks = roomBlocks.filter(b => b.day === dayNum);
      const resolvedBlocks = resolveTileOverlaps(dayRoomBlocks);

      resolvedBlocks.forEach(block => {
        const topOffset = ((block.startMinutes - minMinutes) / slotDuration) * rowHeightPx;
        const tileHeight = Math.max(((block.endMinutes - block.startMinutes) / slotDuration) * rowHeightPx - 2, 28);
        const colWidthPercent = 100 / block.totalCols;
        const leftPercent = block.layoutCol * colWidthPercent;

        const tileEl = createScheduleTileElement(block, leftPercent, colWidthPercent, topOffset, tileHeight);
        dayCanvas.appendChild(tileEl);
      });

      roomGrid.appendChild(dayCanvas);
    });

    gridWrapper.appendChild(roomGrid);
    card.appendChild(gridWrapper);
    container.appendChild(card);
  });
}

/**
 * Helper to determine GE Area Badge color class with unique high-contrast colors per area
 */
function getGeAreaBadgeClass(areaStr) {
  if (!areaStr) return 'ge-color-other';
  const s = String(areaStr).trim().toUpperCase();

  if (s === '1A') return 'ge-color-1a';
  if (s === '1B') return 'ge-color-1b';
  if (s === '1C') return 'ge-color-1c';
  if (s === '1B OR 1C' || s.includes('1B OR 1C') || (s.includes('1B') && s.includes('1C'))) return 'ge-color-1b';
  if (s === '2') return 'ge-color-2';
  if (s === '3A') return 'ge-color-3a';
  if (s === '3B') return 'ge-color-3b';
  if (s === '3A OR 3B' || s.includes('3A OR 3B') || (s.includes('3A') && s.includes('3B'))) return 'ge-color-3a';
  if (s === '4') return 'ge-color-4';
  if (s === '5A') return 'ge-color-5a';
  if (s === '5B') return 'ge-color-5b';
  if (s === '5') return 'ge-color-5a';
  if (s === '6') return 'ge-color-6';
  if (s === 'US-1' || s === 'US1' || s.includes('US1') || s.includes('US-1')) return 'ge-color-us1';
  if (s === 'US-2' || s === 'US2' || s.includes('US2') || s.includes('US-2')) return 'ge-color-us2';
  if (s === 'US-3' || s === 'US3' || s.includes('US3') || s.includes('US-3')) return 'ge-color-us2';
  if (s.startsWith('US')) return 'ge-color-us1';

  // Fallbacks
  if (s.startsWith('1A')) return 'ge-color-1a';
  if (s.startsWith('1B')) return 'ge-color-1b';
  if (s.startsWith('1C')) return 'ge-color-1c';
  if (s.startsWith('2')) return 'ge-color-2';
  if (s.startsWith('3A')) return 'ge-color-3a';
  if (s.startsWith('3B')) return 'ge-color-3b';
  if (s.startsWith('4')) return 'ge-color-4';
  if (s.startsWith('5A')) return 'ge-color-5a';
  if (s.startsWith('5B')) return 'ge-color-5b';
  if (s.startsWith('5')) return 'ge-color-5a';
  if (s.startsWith('6')) return 'ge-color-6';

  return 'ge-color-other';
}

/**
 * Helper to render the Schedule Grid View switcher bar (Day View vs Room View)
 * positioned directly below the audit content and directly above the schedule grid.
 */
function createDashboardGridViewBar(subLayoutStateKey, dashboardTitle) {
  const bar = document.createElement('div');
  bar.className = 'dashboard-grid-view-bar';
  const currentSub = appState[subLayoutStateKey] || 'room';

  bar.innerHTML = `
    <div class="grid-view-bar-left">
      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
        <rect x="3" y="3" width="18" height="18" rx="2"/>
        <path d="M3 9h18M9 21V9"/>
      </svg>
      <div>
        <div class="grid-view-bar-title">Schedule Grid View: ${dashboardTitle}</div>
        <div class="grid-view-bar-desc">Toggle between Day View calendar and Room Matrix for sections matching this audit</div>
      </div>
    </div>
    <div class="sub-layout-switcher">
      <span class="sub-layout-label">Grid View:</span>
      <div class="btn-sub-toggle-group">
        <button type="button" class="btn-sub-layout-toggle ${currentSub === 'day' ? 'active' : ''}" data-sublayout="day" title="View scheduled classes in Day View">Day View</button>
        <button type="button" class="btn-sub-layout-toggle ${currentSub === 'room' ? 'active' : ''}" data-sublayout="room" title="View scheduled classes in Room View">Room View</button>
      </div>
    </div>
  `;

  bar.querySelectorAll('.btn-sub-layout-toggle').forEach(btn => {
    btn.addEventListener('click', () => {
      const mode = btn.getAttribute('data-sublayout');
      appState[subLayoutStateKey] = mode;
      bar.querySelectorAll('.btn-sub-layout-toggle').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      if (subLayoutStateKey === 'programCoverageSubLayout') {
        applyFiltersAndRender();
      } else {
        dispatchViewRender();
      }
    });
  });

  return bar;
}

/**
 * REQUIREMENT 3: GENERAL EDUCATION (GE) COVERAGE AUDIT VIEW
 * Audits GE Pattern & Area offerings for the selected campus,
 * displaying coverage status, missing areas, interactive course chips,
 * and swappable calendar grid (Day View vs Room View).
 * Valid Patterns: CalGETC (11 areas) and Chaffey Local (7 areas).
 */
function renderGeCoverageDashboard() {
  const container = document.getElementById('ge-coverage-container');
  if (!container) return;
  container.innerHTML = '';

  let activePattern = appState.geActivePattern || 'CALGETC';
  if (activePattern !== 'CHAFFEY') activePattern = 'CALGETC';
  appState.geActivePattern = activePattern;

  const standardAreas = GE_STANDARD_AREAS[activePattern] || GE_STANDARD_AREAS['CALGETC'];
  const patternDisplayLabel = activePattern === 'CHAFFEY' ? 'Chaffey Local' : 'CalGETC';

  // Construct comprehensive scope label from active filters
  const scopeParts = [];
  if (appState.filters.location) scopeParts.push(appState.filters.location);
  else scopeParts.push('All Campuses');

  if (appState.filters.building) scopeParts.push(`Bldg ${appState.filters.building}`);
  if (appState.filters.room) scopeParts.push(`Room ${appState.filters.room}`);
  if (appState.filters.subject.size > 0) scopeParts.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) scopeParts.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.filters.dayEvening.size > 0) scopeParts.push(`Type: ${Array.from(appState.filters.dayEvening).map(formatDayEveningLabel).join(', ')}`);
  if (appState.filters.acc.size > 0) scopeParts.push(`ACC: ${Array.from(appState.filters.acc).join(', ')}`);
  if (appState.filters.modality.size > 0) scopeParts.push(`Modality: ${Array.from(appState.filters.modality).join(', ')}`);
  if (appState.filters.session.size > 0) scopeParts.push(`Session: ${Array.from(appState.filters.session).join(', ')}`);
  if (appState.filters.search) scopeParts.push(`"${appState.filters.search}"`);

  const scopeLabel = scopeParts.join(' • ');

  // Base sections respect all active user filters!
  const baseSections = appState.filteredSections || appState.sections;
  const currentSections = baseSections.filter(sec => {
    return sec.geAssociations && sec.geAssociations.some(a => a.pattern === activePattern);
  });

  const areaCoverageMap = new Map();
  standardAreas.forEach(a => {
    areaCoverageMap.set(a.code, {
      meta: a,
      offerings: []
    });
  });

  currentSections.forEach(sec => {
    const secAreas = (sec.gePatternAreaMap && sec.gePatternAreaMap[activePattern]) || new Set();
    standardAreas.forEach(stdArea => {
      const satisfies = stdArea.matchAreas.some(targetArea => secAreas.has(targetArea));
      if (satisfies) {
        const item = areaCoverageMap.get(stdArea.code);
        if (item && !item.offerings.some(o => o.sectionUniqueId === sec.sectionUniqueId)) {
          item.offerings.push(sec);
        }
      }
    });
  });

  // Cal-GETC Area 3A & 3B Mutual Exclusivity Check:
  // Students are required to take two distinct classes (one for Area 3A and one for Area 3B).
  // A single course (e.g. PHOTO-1) cannot satisfy both areas simultaneously.
  // If the union of unique courses across both Area 3A and Area 3B is less than 2,
  // then Area 3B is marked deficient because at least one additional distinct course must be offered.
  if (activePattern === 'CALGETC') {
    const data3A = areaCoverageMap.get('3A');
    const data3B = areaCoverageMap.get('3B');
    if (data3A && data3B && data3A.offerings.length > 0 && data3B.offerings.length > 0) {
      const courses3A = new Set(data3A.offerings.map(s => (s.course || '').trim().toUpperCase()).filter(Boolean));
      const courses3B = new Set(data3B.offerings.map(s => (s.course || '').trim().toUpperCase()).filter(Boolean));
      const union3 = new Set([...courses3A, ...courses3B]);

      if (union3.size < 2) {
        const sharedCourse = Array.from(union3)[0] || 'Scheduled course';
        data3B.unfulfilledByConflict = true;
        data3B.sharedCourse = sharedCourse;
        data3B.conflictReason = `Dual-Area Overlap Conflict: ${sharedCourse} is the only course scheduled across both Area 3A and Area 3B in this scope. Students cannot use ${sharedCourse} to satisfy both requirements. At least one additional distinct course must be offered in Area 3B or Area 3A for full coverage.`;
        data3A.sharedCourseNote = `Note: ${sharedCourse} is also scheduled for Area 3B, but students cannot use the same course to satisfy both requirements.`;
      }
    }
  }

  let coveredCount = 0;
  let missingCount = 0;
  areaCoverageMap.forEach(v => {
    const isCovered = v.offerings.length > 0 && !v.unfulfilledByConflict;
    if (isCovered) coveredCount++;
    else missingCount++;
  });

  const coveragePercent = standardAreas.length > 0 ? Math.round((coveredCount / standardAreas.length) * 100) : 0;

  // 1. Header Row (Title, Campus, Pattern Tabs, and Sub-Layout Switcher)
  const headerRow = document.createElement('div');
  headerRow.className = 'ge-coverage-header';
  headerRow.innerHTML = `
    <div class="ge-coverage-title">
      <h3>
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#990000" stroke-width="2"><path d="M12 2L2 7l10 5 10-5-10-5zM2 17l10 5 10-5M2 12l10 5 10-5"/></svg>
        General Education Coverage Audit: <span>${scopeLabel}</span>
      </h3>
      <p>Identify active offerings and unscheduled GE requirements for <strong>${patternDisplayLabel}</strong>.</p>
    </div>
    <div class="ge-header-controls">
      <div style="display:flex; align-items:center; gap:6px;">
        <span style="font-size:11px; font-weight:700; color:var(--text-muted);">PATTERN:</span>
        <div class="ge-pattern-tabs" id="ge-pattern-tabs">
          <button type="button" class="ge-pattern-tab ${activePattern === 'CALGETC' ? 'active' : ''}" data-pattern="CALGETC">CalGETC</button>
          <button type="button" class="ge-pattern-tab ${activePattern === 'CHAFFEY' ? 'active' : ''}" data-pattern="CHAFFEY">Chaffey Local</button>
        </div>
      </div>
    </div>
  `;
  container.appendChild(headerRow);

  // Pattern Tab switch listener
  headerRow.querySelectorAll('.ge-pattern-tab').forEach(tab => {
    tab.addEventListener('click', () => {
      appState.geActivePattern = tab.getAttribute('data-pattern');
      renderGeCoverageDashboard();
      applyFiltersAndRender();
    });
  });

  // 2. Summary Status Bar
  const summaryBar = document.createElement('div');
  summaryBar.className = 'ge-audit-summary-bar';
  summaryBar.innerHTML = `
    <div class="ge-audit-stat-group">
      <div class="ge-stat-item">
        <span class="ge-stat-label">Coverage Rate:</span>
        <span class="ge-stat-val ${coveragePercent >= 80 ? 'val-covered' : ''}">${coveragePercent}%</span>
      </div>
      <div class="ge-stat-item">
        <span class="ge-stat-label">Scheduled Areas:</span>
        <span class="ge-stat-val val-covered">${coveredCount} of ${standardAreas.length} Areas</span>
      </div>
      <div class="ge-stat-item">
        <span class="ge-stat-label">Missing Requirements:</span>
        <span class="ge-stat-val val-missing">${missingCount} Unscheduled Areas</span>
      </div>
    </div>
    <div>
      <label class="checkbox-label" style="font-size:11px; font-weight:600;">
        <input type="checkbox" id="chk-ge-missing-only" ${appState.geShowMissingOnly ? 'checked' : ''} />
        <span>Highlight Missing Areas Only</span>
      </label>
    </div>
  `;
  container.appendChild(summaryBar);

  summaryBar.querySelector('#chk-ge-missing-only')?.addEventListener('change', (e) => {
    appState.geShowMissingOnly = e.target.checked;
    renderGeCoverageDashboard();
  });

  // 3. Grid of GE Area Cards
  const areasGrid = document.createElement('div');
  areasGrid.className = 'ge-areas-grid';

  let renderedCardsCount = 0;
  areaCoverageMap.forEach((data, areaCode) => {
    const isCovered = data.offerings.length > 0 && !data.unfulfilledByConflict;
    if (appState.geShowMissingOnly && isCovered) return;

    renderedCardsCount++;
    const card = document.createElement('div');
    card.className = `ge-area-card ${isCovered ? 'is-covered' : 'is-missing'}`;

    const colorClass = getGeAreaBadgeClass(areaCode);

    const offeringsChips = data.offerings.map(sec => {
      const times = sec.scheduleBlocks.map(b => `${DAY_MAP[b.days[0]]?.short || ''} ${b.startTimeStr}`).join(', ');
      return `<span class="ge-course-chip" data-sec-id="${sec.sectionUniqueId}" title="${sec.sectionName} (${times})">${sec.course} (${sec.facultyName || 'Staff'})</span>`;
    }).join('');

    let statusPillHtml = '';
    if (data.unfulfilledByConflict) {
      statusPillHtml = `<span class="ge-status-pill status-missing">⚠ Deficient (Shared with 3A)</span>`;
    } else if (isCovered) {
      statusPillHtml = `<span class="ge-status-pill status-covered">✓ ${data.offerings.length} Scheduled</span>`;
    } else {
      statusPillHtml = `<span class="ge-status-pill status-missing">⚠ Missing in ${scopeLabel}</span>`;
    }

    let cardBodyHtml = '';
    if (data.unfulfilledByConflict) {
      cardBodyHtml = `
        <div style="font-size:11px; color:#b91c1c; font-weight:600; margin-top:4px; line-height:1.4;">
          ⚠ Dual-Area Overlap Conflict: <strong>${data.sharedCourse}</strong> is the only course scheduled across both Area 3A and Area 3B in this scope. Students cannot use ${data.sharedCourse} to satisfy both areas. At least one additional distinct course must be offered for full coverage.
        </div>
        <div class="ge-area-courses-list" style="margin-top:6px;">
          ${offeringsChips}
        </div>
      `;
    } else if (isCovered) {
      cardBodyHtml = `
        <div class="ge-area-courses-list">
          ${offeringsChips}
        </div>
        ${data.sharedCourseNote ? `
          <div style="font-size:10.5px; color:var(--text-muted); margin-top:4px;">
            ℹ ${data.sharedCourseNote}
          </div>
        ` : ''}
      `;
    } else {
      cardBodyHtml = `
        <div style="font-size:11px; color:#b91c1c; font-weight:600; margin-top:2px;">
          No class section scheduled for Area ${areaCode}
        </div>
      `;
    }

    card.innerHTML = `
      <div class="ge-area-card-header">
        <span class="ge-area-badge ${colorClass}">Area ${areaCode}</span>
        ${statusPillHtml}
      </div>
      <div class="ge-area-name">${data.meta.name}</div>
      <div style="font-size:10.5px; color:var(--text-muted);">${data.meta.desc}</div>
      ${cardBodyHtml}
    `;

    areasGrid.appendChild(card);
  });

  if (renderedCardsCount === 0 && appState.geShowMissingOnly) {
    areasGrid.innerHTML = `
      <div style="grid-column: 1 / -1; padding: 28px; text-align: center; background: var(--bg-card); border: 1px dashed var(--border-color); border-radius: 8px; color: var(--text-secondary); font-size: 13px;">
        <span style="font-size: 18px; margin-right: 6px;">🎉</span>
        <strong>All ${standardAreas.length} general education areas are scheduled!</strong> No unscheduled requirements exist for this scope.
      </div>
    `;
  }

  container.appendChild(areasGrid);

  // Attach hover and click listeners to all section chips in GE Coverage
  container.querySelectorAll('.ge-course-chip').forEach(chip => {
    const secId = chip.getAttribute('data-sec-id');
    const sec = appState.sections.find(s => s.sectionUniqueId === secId);
    if (sec) {
      chip.addEventListener('mouseenter', (e) => showPopover(e, sec));
      chip.addEventListener('mousemove', (e) => positionPopover(e));
      chip.addEventListener('mouseleave', hidePopover);
      chip.addEventListener('click', () => showSectionModal(sec));
    }
  });

  // Schedule Grid View Switcher directly above the grid below
  container.appendChild(createDashboardGridViewBar('geSubLayout', 'General Education Coverage'));
}

/**
 * REQUIREMENT 6: EVENING & WEEKEND COVERAGE AUDIT VIEW
 * Audits Evening & Weekend course offerings:
 * - Classes scheduled on Friday, Saturday, or Sunday (days 5, 6, 7)
 * - Classes scheduled on or after 4:30 PM (startMinutes >= 990)
 * - Schedule Type is "E" evening
 */
function renderEveningCoverageDashboard() {
  const container = document.getElementById('evening-coverage-container');
  if (!container) return;
  container.innerHTML = '';

  // Construct comprehensive scope label from active filters
  const scopeParts = [];
  if (appState.filters.location) scopeParts.push(appState.filters.location);
  else scopeParts.push('All Campuses');

  if (appState.filters.building) scopeParts.push(`Bldg ${appState.filters.building}`);
  if (appState.filters.room) scopeParts.push(`Room ${appState.filters.room}`);
  if (appState.filters.subject.size > 0) scopeParts.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) scopeParts.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.filters.dayEvening.size > 0) scopeParts.push(`Type: ${Array.from(appState.filters.dayEvening).map(formatDayEveningLabel).join(', ')}`);
  if (appState.filters.acc.size > 0) scopeParts.push(`ACC: ${Array.from(appState.filters.acc).join(', ')}`);
  if (appState.filters.modality.size > 0) scopeParts.push(`Modality: ${Array.from(appState.filters.modality).join(', ')}`);
  if (appState.filters.session.size > 0) scopeParts.push(`Session: ${Array.from(appState.filters.session).join(', ')}`);
  if (appState.filters.search) scopeParts.push(`"${appState.filters.search}"`);

  const scopeLabel = scopeParts.join(' • ');

  // Base sections respect ALL active filters (Building, Room, Subject, ACC, Search, etc.)
  const baseSections = appState.filteredSections || appState.sections;
  const eveningSections = baseSections.filter(sec => {
    // If building or room filter is active, only include sections that actually have an evening meeting in that building/room
    const matchingBlocks = sec.scheduleBlocks.filter(b => {
      if (appState.filters.building && b.building.toLowerCase() !== appState.filters.building.toLowerCase()) return false;
      if (appState.filters.room && b.room.toLowerCase() !== appState.filters.room.toLowerCase()) return false;
      return true;
    });

    if (appState.filters.building || appState.filters.room) {
      return matchingBlocks.some(isEveningBlock);
    }
    return isEveningSection(sec);
  });

  const eveningBlocks = appState.filteredBlocks.filter(isEveningBlock);

  // Categorize sections by time band / schedule pattern
  const weekdayEarlyEve = [];  // Mon-Thu, start between 4:30 PM (990) and 6:30 PM (1110)
  const weekdayLateNight = []; // Mon-Thu, start after 6:30 PM (1110)
  const fridayOfferings = [];  // Friday classes
  const weekendOfferings = []; // Saturday & Sunday classes

  eveningSections.forEach(sec => {
    // Only inspect blocks matching the active building & room filters
    const relevantBlocks = sec.scheduleBlocks.filter(b => {
      if (appState.filters.building && b.building.toLowerCase() !== appState.filters.building.toLowerCase()) return false;
      if (appState.filters.room && b.room.toLowerCase() !== appState.filters.room.toLowerCase()) return false;
      return true;
    });

    relevantBlocks.forEach(b => {
      const days = b.days || [];
      if (days.includes(6) || days.includes(7)) {
        if (!weekendOfferings.includes(sec)) weekendOfferings.push(sec);
      }
      if (days.includes(5)) {
        if (!fridayOfferings.includes(sec)) fridayOfferings.push(sec);
      }
      const hasMonThu = days.some(d => d >= 1 && d <= 4);
      if (hasMonThu) {
        if (b.startMinutes !== null && b.startMinutes >= 990 && b.startMinutes < 1110) {
          if (!weekdayEarlyEve.includes(sec)) weekdayEarlyEve.push(sec);
        } else if (b.startMinutes !== null && b.startMinutes >= 1110) {
          if (!weekdayLateNight.includes(sec)) weekdayLateNight.push(sec);
        } else if (String(sec.dayOrEvening).toUpperCase().startsWith('E')) {
          if (!weekdayEarlyEve.includes(sec)) weekdayEarlyEve.push(sec);
        }
      }
    });
  });

  const totalEveningCount = eveningSections.length;
  const activeRoomsSet = new Set(eveningBlocks.map(b => `${b.building} ${b.room}`));

  // 1. Header Row
  const headerRow = document.createElement('div');
  headerRow.className = 'evening-coverage-header';
  headerRow.innerHTML = `
    <div class="evening-coverage-title">
      <h3>
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#990000" stroke-width="2"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>
        Evening & Weekend Coverage Audit: <span>${scopeLabel}</span>
      </h3>
      <p>Auditing classes scheduled Friday–Sunday, starting at/after 4:30 PM, or designated Evening.</p>
    </div>
  `;
  container.appendChild(headerRow);

  // 2. Summary KPI Cards
  const summaryBar = document.createElement('div');
  summaryBar.className = 'evening-audit-summary-bar';
  summaryBar.innerHTML = `
    <div class="evening-stat-card highlight-card">
      <span class="evening-stat-card-title">Total Evening/Weekend</span>
      <span class="evening-stat-card-value">${totalEveningCount}</span>
      <span class="evening-stat-card-sub">Active course sections</span>
    </div>
    <div class="evening-stat-card">
      <span class="evening-stat-card-title">Weekday Evenings</span>
      <span class="evening-stat-card-value">${weekdayEarlyEve.length + weekdayLateNight.length}</span>
      <span class="evening-stat-card-sub">Mon–Thu classes (4:30 PM+)</span>
    </div>
    <div class="evening-stat-card friday-card">
      <span class="evening-stat-card-title">Friday Offerings</span>
      <span class="evening-stat-card-value">${fridayOfferings.length}</span>
      <span class="evening-stat-card-sub">Friday schedule sessions</span>
    </div>
    <div class="evening-stat-card weekend-card">
      <span class="evening-stat-card-title">Weekend Offerings</span>
      <span class="evening-stat-card-value">${weekendOfferings.length}</span>
      <span class="evening-stat-card-sub">Saturday & Sunday sessions</span>
    </div>
    <div class="evening-stat-card">
      <span class="evening-stat-card-title">Active Rooms</span>
      <span class="evening-stat-card-value">${activeRoomsSet.size}</span>
      <span class="evening-stat-card-sub">Classrooms utilized</span>
    </div>
  `;
  container.appendChild(summaryBar);

  // 3. Time Bands Breakdown Grid
  const bandsGrid = document.createElement('div');
  bandsGrid.className = 'evening-bands-grid';

  const bandsConfig = [
    {
      title: 'Weekday Twilight & Early Evening',
      timeDesc: 'Mon–Thu starting 4:30 PM – 6:30 PM',
      sections: weekdayEarlyEve,
      tag: '4:30 PM – 6:30 PM',
      tagClass: 'evening-tag-weekday'
    },
    {
      title: 'Weekday Late Evening / Night',
      timeDesc: 'Mon–Thu starting 6:30 PM and later',
      sections: weekdayLateNight,
      tag: '6:30 PM – 10:00 PM',
      tagClass: 'evening-tag-night'
    },
    {
      title: 'Friday Afternoon & Evening',
      timeDesc: 'Friday academic meetings',
      sections: fridayOfferings,
      tag: 'Friday Classes',
      tagClass: 'evening-tag-friday'
    },
    {
      title: 'Weekend College (Sat & Sun)',
      timeDesc: 'Saturday & Sunday intensive sessions',
      sections: weekendOfferings,
      tag: 'Sat / Sun',
      tagClass: 'evening-tag-weekend'
    }
  ];

  bandsConfig.forEach(band => {
    const card = document.createElement('div');
    card.className = 'evening-band-card';

    const chipsHtml = band.sections.length > 0
      ? band.sections.map(sec => {
          const times = sec.scheduleBlocks
            .filter(b => {
              if (appState.filters.building && b.building.toLowerCase() !== appState.filters.building.toLowerCase()) return false;
              if (appState.filters.room && b.room.toLowerCase() !== appState.filters.room.toLowerCase()) return false;
              return true;
            })
            .map(b => `${DAY_MAP[b.days[0]]?.short || ''} ${b.startTimeStr}`).join(', ');
          return `<span class="ge-course-chip" data-sec-id="${sec.sectionUniqueId}" title="${sec.sectionName} (${times})">${sec.course} (${sec.facultyName || 'Staff'})</span>`;
        }).join('')
      : `<span style="font-size:12px; color:var(--text-muted); font-style:italic;">No classes currently scheduled in this band matching active filters (${scopeLabel}).</span>`;

    card.innerHTML = `
      <div class="evening-band-header">
        <div>
          <strong style="font-size:13px; color:var(--text-primary);">${band.title}</strong>
          <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">${band.timeDesc}</div>
        </div>
        <span class="evening-band-tag ${band.tagClass}">${band.tag} (${band.sections.length})</span>
      </div>
      <div class="evening-courses-list">
        ${chipsHtml}
      </div>
    `;

    bandsGrid.appendChild(card);
  });

  container.appendChild(bandsGrid);

  // Attach hover and click listeners to all section chips in Evening Coverage
  container.querySelectorAll('.ge-course-chip').forEach(chip => {
    const secId = chip.getAttribute('data-sec-id');
    const sec = appState.sections.find(s => s.sectionUniqueId === secId);
    if (sec) {
      chip.addEventListener('mouseenter', (e) => showPopover(e, sec));
      chip.addEventListener('mousemove', (e) => positionPopover(e));
      chip.addEventListener('mouseleave', hidePopover);
      chip.addEventListener('click', () => showSectionModal(sec));
    }
  });

  // Schedule Grid View Switcher directly above the grid below
  container.appendChild(createDashboardGridViewBar('eveningSubLayout', 'Evening & Weekend Coverage'));
}

/**
 * ==============================================================================================
 * REQUIREMENT 10: FAST-TRACK SEQUENTIAL OFFERING & PAIRING AUDIT VIEW
 * ==============================================================================================
 * Analyzes Fast-Track 1 (first 8 weeks) and Fast-Track 2 (second 8 weeks) offerings:
 * 1. Matching Pairs: FT1 and FT2 scheduled in the same room on the same day/timeslot.
 * 2. Optimized Pairings:
 *    - Cross-GE Spanning: FT1 satisfies one GE Area and FT2 satisfies a different GE Area.
 *    - Sequential Department Cohorts: Consecutive courses in same program (e.g. CISGAME-1 -> CISGAME-2).
 *    - Mixed GE + Major: Combines a GE requirement with a degree major prerequisite.
 * 3. Unoptimized Pairings:
 *    - Redundant GE Area: Both FT1 and FT2 satisfy the identical GE Area (already fulfilled in FT1).
 *    - Same Course Repeated: Both FT1 and FT2 offer identical course (e.g. KINLEC-16 -> KINLEC-16).
 * 4. Unpaired Fast-Track Offerings:
 *    - FT1 offered without a complementary FT2 in that room/timeslot (student has empty second 8 weeks).
 *    - FT2 offered without a complementary FT1 in that room/timeslot (student has empty first 8 weeks).
 */
function analyzeFastTrackOfferings(baseSections, activeBlocks) {
  function getSectionGeAreaSet(sec) {
    const areas = new Set();
    if (sec && sec.geAssociations) {
      sec.geAssociations.forEach(pair => {
        if (pair.area) areas.add(pair.area);
      });
    }
    return areas;
  }

  // REQUIREMENT: For Fast-Track Coverage, ignore Scheduled Meeting Components or Parts that do not list days,
  // times, locations, or hours (etc). Also ignore components/parts listed as Online Lec; Canvas CANVAS (Online).
  function getRelevantBlocks(sec) {
    return (sec.scheduleBlocks || []).filter(b => {
      if (!isPhysicalMeetingBlock(b)) return false;
      if (appState.filters.building && b.building.toLowerCase() !== appState.filters.building.toLowerCase()) return false;
      if (appState.filters.room && b.room.toLowerCase() !== appState.filters.room.toLowerCase()) return false;
      return true;
    });
  }

  // Only consider Fast-Track sections that have valid scheduled physical classroom meetings
  const ftSections = baseSections.filter(s => isFastTrackSection(s) && getRelevantBlocks(s).length > 0);
  const ft1Sections = ftSections.filter(s => getFastTrackSessionType(s) === 'FT1');
  const ft2Sections = ftSections.filter(s => getFastTrackSessionType(s) === 'FT2');

  const pairs = [];
  const matchedMeetingKeySet = new Set();

  ft1Sections.forEach(s1 => {
    const blocks1 = getRelevantBlocks(s1);
    blocks1.forEach(b1 => {
      if (!b1.building || !b1.room || b1.startMinutes === null || b1.endMinutes === null) return;
      const b1Days = b1.days || [];
      if (b1Days.length === 0) return;

      ft2Sections.forEach(s2 => {
        const blocks2 = getRelevantBlocks(s2);
        blocks2.forEach(b2 => {
          if (!b2.building || !b2.room || b2.startMinutes === null || b2.endMinutes === null) return;
          if (b1.building.toLowerCase() !== b2.building.toLowerCase()) return;
          if (b1.room.toLowerCase() !== b2.room.toLowerCase()) return;

          const b2Days = b2.days || [];
          const commonDays = b1Days.filter(d => b2Days.includes(d));
          if (commonDays.length === 0) return;

          // Check for overlapping schedule timeslot
          if (b1.startMinutes < b2.endMinutes && b2.startMinutes < b1.endMinutes) {
            const pairKey = `${s1.sectionUniqueId}_${b1.rowId}__${s2.sectionUniqueId}_${b2.rowId}`;
            if (matchedMeetingKeySet.has(pairKey)) return;
            matchedMeetingKeySet.add(pairKey);

            const ge1 = getSectionGeAreaSet(s1);
            const ge2 = getSectionGeAreaSet(s2);
            const isSameCourse = s1.course.toUpperCase() === s2.course.toUpperCase();

            let status = 'OPTIMIZED';
            let reasonType = '';
            let reasonText = '';

            if (ge1.size > 0 && ge2.size > 0) {
              const commonGe = [...ge1].filter(a => ge2.has(a));
              if (commonGe.length > 0 && commonGe.length === ge1.size && commonGe.length === ge2.size) {
                status = 'UNOPTIMIZED';
                reasonType = 'ge_redundant';
                reasonText = `Redundant GE Area: Both courses satisfy Area ${sortGeAreas(commonGe).join(', ')}. Students who satisfied Area ${sortGeAreas(commonGe).join(', ')} in Fast-Track 1 have no incentive to register in Fast-Track 2.`;
              } else {
                status = 'OPTIMIZED';
                reasonType = 'ge_cross';
                reasonText = `Cross-GE Spanning: Satisfies Area ${sortGeAreas(ge1).join(', ')} (FT1) → Area ${sortGeAreas(ge2).join(', ')} (FT2). Enables students to fulfill two distinct GE requirements in one continuous semester timeslot.`;
              }
            } else if (ge1.size === 0 && ge2.size === 0) {
              if (isSameCourse) {
                status = 'UNOPTIMIZED';
                reasonType = 'same_course';
                reasonText = `Same Course Repeated: Both Fast-Track sessions offer identical course ${s1.course}. Students cannot repeat the same course for duplicate degree credit.`;
              } else {
                status = 'OPTIMIZED';
                reasonType = 'sequential_cohort';
                reasonText = `Sequential Program Cohort: Progressive course pair (${s1.course} → ${s2.course}) enables program majors to accelerate through consecutive degree prerequisites in a single term.`;
              }
            } else {
              status = 'OPTIMIZED';
              reasonType = 'mixed_ge_major';
              const geSide = ge1.size > 0 ? `Area ${sortGeAreas(ge1).join(', ')} (${s1.course})` : `Area ${sortGeAreas(ge2).join(', ')} (${s2.course})`;
              const majorSide = ge1.size > 0 ? `Major Course (${s2.course})` : `Major Course (${s1.course})`;
              reasonText = `Balanced GE + Major Pairing: Strategically pairs ${geSide} with ${majorSide} for an accelerated degree-applicable schedule.`;
            }

            pairs.push({
              key: pairKey,
              sec1: s1,
              block1: b1,
              sec2: s2,
              block2: b2,
              building: b1.building,
              buildingDesc: b1.buildingDesc,
              room: b1.room,
              days: commonDays,
              daysStr: commonDays.map(d => DAY_MAP[d]?.name || d).join(', '),
              timeSpanStr: `${b1.startTimeStr} – ${b1.endTimeStr}`,
              status: status,
              reasonType: reasonType,
              reasonText: reasonText
            });
          }
        });
      });
    });
  });

  // Identify Unpaired Offerings
  const unpairedList = [];

  ft1Sections.forEach(s => {
    const blocks = getRelevantBlocks(s);
    blocks.forEach(b => {
      const isMeetingPaired = pairs.some(p => p.sec1.sectionUniqueId === s.sectionUniqueId && p.block1.rowId === b.rowId);
      if (!isMeetingPaired) {
        unpairedList.push({
          type: 'FT1',
          sessionLabel: 'Fast-Track 1 (First 8-Weeks)',
          missingLabel: 'Missing Fast-Track 2 Companion',
          missingDesc: 'Scheduled in the first 8 weeks without a complementary Fast-Track 2 course in this room & timeslot. The classroom sits unutilized for the second 8 weeks.',
          section: s,
          block: b,
          building: b.building,
          buildingDesc: b.buildingDesc,
          room: b.room,
          days: b.days || [],
          daysStr: (b.days || []).map(d => DAY_MAP[d]?.name || d).join(', '),
          timeSpanStr: `${b.startTimeStr} – ${b.endTimeStr}`
        });
      }
    });
  });

  ft2Sections.forEach(s => {
    const blocks = getRelevantBlocks(s);
    blocks.forEach(b => {
      const isMeetingPaired = pairs.some(p => p.sec2.sectionUniqueId === s.sectionUniqueId && p.block2.rowId === b.rowId);
      if (!isMeetingPaired) {
        unpairedList.push({
          type: 'FT2',
          sessionLabel: 'Fast-Track 2 (Second 8-Weeks)',
          missingLabel: 'Missing Fast-Track 1 Companion',
          missingDesc: 'Scheduled in the second 8 weeks without a complementary Fast-Track 1 course in this room & timeslot. The classroom sits unutilized for the first 8 weeks.',
          section: s,
          block: b,
          building: b.building,
          buildingDesc: b.buildingDesc,
          room: b.room,
          days: b.days || [],
          daysStr: (b.days || []).map(d => DAY_MAP[d]?.name || d).join(', '),
          timeSpanStr: `${b.startTimeStr} – ${b.endTimeStr}`
        });
      }
    });
  });

  const optPairs = pairs.filter(p => p.status === 'OPTIMIZED');
  const unoptPairs = pairs.filter(p => p.status === 'UNOPTIMIZED');

  return {
    totalFtSections: ftSections.length,
    totalFt1Sections: ft1Sections.length,
    totalFt2Sections: ft2Sections.length,
    pairs: pairs,
    optPairs: optPairs,
    unoptPairs: unoptPairs,
    unpairedList: unpairedList
  };
}

function renderFastTrackCoverageDashboard() {
  const container = document.getElementById('fasttrack-coverage-container');
  if (!container) return;
  container.innerHTML = '';

  const scopeParts = [];
  if (appState.filters.location) scopeParts.push(appState.filters.location);
  else scopeParts.push('All Campuses');

  if (appState.filters.building) scopeParts.push(`Bldg ${appState.filters.building}`);
  if (appState.filters.room) scopeParts.push(`Room ${appState.filters.room}`);
  if (appState.filters.subject.size > 0) scopeParts.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) scopeParts.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.filters.acc.size > 0) scopeParts.push(`ACC: ${Array.from(appState.filters.acc).join(', ')}`);
  if (appState.filters.modality.size > 0) scopeParts.push(`Modality: ${Array.from(appState.filters.modality).join(', ')}`);
  if (appState.filters.search) scopeParts.push(`"${appState.filters.search}"`);

  const scopeLabel = scopeParts.join(' • ');

  const ftAnalysis = appState.currentFtAnalysis || analyzeFastTrackOfferings(appState.filteredSections || appState.sections, appState.filteredBlocks);

  // 1. Header Row
  const headerRow = document.createElement('div');
  headerRow.className = 'fasttrack-coverage-header';
  headerRow.innerHTML = `
    <div class="fasttrack-coverage-title">
      <h3>
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#ea580c" stroke-width="2"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></svg>
        Fast-Track Sequential Pairing Audit: <span>${scopeLabel}</span>
      </h3>
      <p>Auditing Fast-Track 1 & 2 strategic pairings, cross-GE coverage, cohort sequencing, and unpaired offerings.</p>
    </div>
  `;
  container.appendChild(headerRow);

  // 2. Summary KPI Cards
  const summaryBar = document.createElement('div');
  summaryBar.className = 'fasttrack-summary-bar';
  summaryBar.innerHTML = `
    <div class="fasttrack-stat-card highlight-card">
      <span class="fasttrack-stat-card-title">Fast-Track Sections</span>
      <span class="fasttrack-stat-card-value">${ftAnalysis.totalFtSections}</span>
      <span class="fasttrack-stat-card-sub">${ftAnalysis.totalFt1Sections} FT1 &bull; ${ftAnalysis.totalFt2Sections} FT2</span>
    </div>
    <div class="fasttrack-stat-card">
      <span class="fasttrack-stat-card-title">Pairings Formed</span>
      <span class="fasttrack-stat-card-value">${ftAnalysis.pairs.length}</span>
      <span class="fasttrack-stat-card-sub">Matching room & timeslot</span>
    </div>
    <div class="fasttrack-stat-card opt-card">
      <span class="fasttrack-stat-card-title">Optimized Pairings</span>
      <span class="fasttrack-stat-card-value">${ftAnalysis.optPairs.length}</span>
      <span class="fasttrack-stat-card-sub">Cross-GE & sequential cohorts</span>
    </div>
    <div class="fasttrack-stat-card unopt-card">
      <span class="fasttrack-stat-card-title">Unoptimized Pairings</span>
      <span class="fasttrack-stat-card-value">${ftAnalysis.unoptPairs.length}</span>
      <span class="fasttrack-stat-card-sub">Redundant GE or duplicate courses</span>
    </div>
    <div class="fasttrack-stat-card unpaired-card">
      <span class="fasttrack-stat-card-title">Unpaired Offerings</span>
      <span class="fasttrack-stat-card-value">${ftAnalysis.unpairedList.length}</span>
      <span class="fasttrack-stat-card-sub">Single 8-week offerings</span>
    </div>
  `;
  container.appendChild(summaryBar);

  // 3. Tab Filter Bar
  const totalItemsCount = ftAnalysis.pairs.length + ftAnalysis.unpairedList.length;
  const activeTab = appState.fasttrackActiveTab || 'all';

  const navBar = document.createElement('div');
  navBar.className = 'fasttrack-audit-nav';
  navBar.innerHTML = `
    <div class="fasttrack-audit-tabs">
      <button type="button" class="ft-tab-btn ${activeTab === 'all' ? 'active' : ''}" data-tab="all">
        <span>All Items</span>
        <span class="ft-tab-badge">${totalItemsCount}</span>
      </button>
      <button type="button" class="ft-tab-btn tab-opt ${activeTab === 'optimized' ? 'active' : ''}" data-tab="optimized">
        <span>✓ Optimized Pairings</span>
        <span class="ft-tab-badge">${ftAnalysis.optPairs.length}</span>
      </button>
      <button type="button" class="ft-tab-btn tab-unopt ${activeTab === 'unoptimized' ? 'active' : ''}" data-tab="unoptimized">
        <span>⚠ Unoptimized Pairings</span>
        <span class="ft-tab-badge">${ftAnalysis.unoptPairs.length}</span>
      </button>
      <button type="button" class="ft-tab-btn tab-unpaired ${activeTab === 'unpaired' ? 'active' : ''}" data-tab="unpaired">
        <span>⚡ Unpaired Offerings</span>
        <span class="ft-tab-badge">${ftAnalysis.unpairedList.length}</span>
      </button>
    </div>
    <div style="font-size:11.5px; color:var(--text-muted);">
      Click any course card to inspect full section details & meetings.
    </div>
  `;
  container.appendChild(navBar);

  // Tab switching listener
  navBar.querySelectorAll('.ft-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.fasttrackActiveTab = btn.getAttribute('data-tab');
      applyFiltersAndRender();
    });
  });

  // 4. Cards Grid
  const cardsGrid = document.createElement('div');
  cardsGrid.className = 'fasttrack-cards-grid';

  let itemsRenderedCount = 0;

  // Render Pairings
  if (activeTab === 'all' || activeTab === 'optimized' || activeTab === 'unoptimized') {
    const pairsToRender = ftAnalysis.pairs.filter(p => {
      if (activeTab === 'optimized') return p.status === 'OPTIMIZED';
      if (activeTab === 'unoptimized') return p.status === 'UNOPTIMIZED';
      return true;
    });

    pairsToRender.forEach(p => {
      itemsRenderedCount++;
      const isOpt = p.status === 'OPTIMIZED';
      const card = document.createElement('div');
      card.className = 'ft-pair-card';

      const ge1Badges = (p.sec1.generalEdArea || []).map(a => `<span class="ge-area-badge ${getGeAreaBadgeClass(a)}">Area ${a}</span>`).join(' ');
      const ge2Badges = (p.sec2.generalEdArea || []).map(a => `<span class="ge-area-badge ${getGeAreaBadgeClass(a)}">Area ${a}</span>`).join(' ');

      card.innerHTML = `
        <div class="ft-card-top-bar">
          <div style="display:flex; align-items:center; gap:8px;">
            <span class="ft-room-badge">${p.building} ${p.room}</span>
            <span class="ft-days-time">
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
              ${p.daysStr} &bull; ${p.timeSpanStr}
            </span>
          </div>
          <span class="ft-status-pill ${isOpt ? 'status-optimized' : 'status-unoptimized'}">
            ${isOpt ? '✓ Optimized Pairing' : '⚠ Unoptimized Pairing'}
          </span>
        </div>
        <div class="ft-reason-banner ${isOpt ? 'banner-optimized' : 'banner-unoptimized'}">
          <span>${isOpt ? '✓' : '⚠'}</span>
          <span>${p.reasonText}</span>
        </div>
        <div class="ft-sections-split">
          <div class="ft-slot-card ft-slot-1" data-sec-id="${p.sec1.sectionUniqueId}" title="Click to view ${p.sec1.course} section details">
            <span class="ft-slot-tag tag-ft1">Fast-Track 1 (1st 8 Wks)</span>
            <div class="ft-slot-course">${p.sec1.course}</div>
            <div class="ft-slot-title">${p.sec1.sectionName}</div>
            <div class="ft-slot-meta">
              <span><strong>Faculty:</strong> ${p.sec1.facultyName || 'Staff'}</span>
              <span><strong>Time:</strong> ${p.block1.startTimeStr} – ${p.block1.endTimeStr}</span>
            </div>
            ${ge1Badges ? `<div class="ft-slot-badges">${ge1Badges}</div>` : ''}
          </div>
          <div class="ft-split-arrow">➔</div>
          <div class="ft-slot-card ft-slot-2" data-sec-id="${p.sec2.sectionUniqueId}" title="Click to view ${p.sec2.course} section details">
            <span class="ft-slot-tag tag-ft2">Fast-Track 2 (2nd 8 Wks)</span>
            <div class="ft-slot-course">${p.sec2.course}</div>
            <div class="ft-slot-title">${p.sec2.sectionName}</div>
            <div class="ft-slot-meta">
              <span><strong>Faculty:</strong> ${p.sec2.facultyName || 'Staff'}</span>
              <span><strong>Time:</strong> ${p.block2.startTimeStr} – ${p.block2.endTimeStr}</span>
            </div>
            ${ge2Badges ? `<div class="ft-slot-badges">${ge2Badges}</div>` : ''}
          </div>
        </div>
      `;

      cardsGrid.appendChild(card);
    });
  }

  // Render Unpaired Offerings
  if (activeTab === 'all' || activeTab === 'unpaired') {
    ftAnalysis.unpairedList.forEach(u => {
      itemsRenderedCount++;
      const card = document.createElement('div');
      card.className = 'ft-unpaired-card';

      const geBadges = (u.section.generalEdArea || []).map(a => `<span class="ge-area-badge ${getGeAreaBadgeClass(a)}">Area ${a}</span>`).join(' ');

      card.innerHTML = `
        <div class="ft-card-top-bar">
          <div style="display:flex; align-items:center; gap:8px;">
            <span class="ft-room-badge">${u.building} ${u.room}</span>
            <span class="ft-days-time">
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>
              ${u.daysStr} &bull; ${u.timeSpanStr}
            </span>
          </div>
          <span class="ft-status-pill status-unpaired">⚠ ${u.missingLabel}</span>
        </div>
        <div class="ft-reason-banner banner-unpaired">
          <span>⚠</span>
          <span>${u.missingDesc}</span>
        </div>
        <div class="ft-unpaired-body">
          <div class="ft-slot-card" data-sec-id="${u.section.sectionUniqueId}" title="Click to view ${u.section.course} section details">
            <span class="ft-slot-tag ${u.type === 'FT1' ? 'tag-ft1' : 'tag-ft2'}">${u.sessionLabel}</span>
            <div class="ft-slot-course">${u.section.course}</div>
            <div class="ft-slot-title">${u.section.sectionName}</div>
            <div class="ft-slot-meta">
              <span><strong>Faculty:</strong> ${u.section.facultyName || 'Staff'}</span>
              <span><strong>Scheduled:</strong> ${u.daysStr} &bull; ${u.timeSpanStr}</span>
              <span><strong>Room:</strong> ${u.building} ${u.room} ${u.buildingDesc ? `(${u.buildingDesc})` : ''}</span>
            </div>
            ${geBadges ? `<div class="ft-slot-badges">${geBadges}</div>` : ''}
          </div>
        </div>
      `;

      cardsGrid.appendChild(card);
    });
  }

  if (itemsRenderedCount === 0) {
    cardsGrid.innerHTML = `
      <div style="grid-column: 1 / -1; padding: 36px 20px; text-align: center; background: var(--bg-surface); border: 1px dashed var(--border-color); border-radius: 8px; color: var(--text-secondary); font-size: 13.5px;">
        <span style="font-size: 22px; display: block; margin-bottom: 8px;">🎉</span>
        <strong>No Fast-Track items found for this view filter (${activeTab}) in scope: ${scopeLabel}.</strong>
        <p style="margin-top: 6px; font-size: 12px; color: var(--text-muted);">Adjust your sidebar filters or switch to 'All Items' tab above.</p>
      </div>
    `;
  }

  container.appendChild(cardsGrid);

  // Attach hover and click listeners to all section slots in Fast-Track Coverage
  container.querySelectorAll('.ft-slot-card').forEach(slot => {
    const secId = slot.getAttribute('data-sec-id');
    const sec = appState.sections.find(s => s.sectionUniqueId === secId);
    if (sec) {
      slot.addEventListener('mouseenter', (e) => showPopover(e, sec));
      slot.addEventListener('mousemove', (e) => positionPopover(e));
      slot.addEventListener('mouseleave', hidePopover);
      slot.addEventListener('click', () => showSectionModal(sec));
    }
  });

  // Schedule Grid View Switcher directly above the grid below
  container.appendChild(createDashboardGridViewBar('fasttrackSubLayout', 'Fast-Track Coverage'));
}

// --- 8B. ENROLLMENT EFFICIENCY & PRODUCTIVITY AUDIT DASHBOARD ---

/**
 * Analyzes enrollment efficiency metrics across the current filtered set of sections:
 * - Institutional Low Enrolled evaluations
 * - Aggregate capacity, active students, and overall fill rate
 * - Generated vs. Lost FTES calculations
 * - Fill Rate Tier distributions
 * - Academic Community (ACC) efficiency breakdowns
 */
function analyzeEnrollmentEfficiency(baseSections, activeBlocks) {
  const sections = baseSections || [];
  const totalSections = sections.length;

  let totalCapacity = 0;
  let totalActive = 0;
  let totalEstimatedFtes = 0;
  let totalLostFtes = 0;

  const lowEnrolledSections = [];
  const healthySections = [];
  const criticalSections = [];
  const highLostFtesSections = [];

  let tierOptCount = 0;
  let tierHighCount = 0;
  let tierMedCount = 0;
  let tierLowCount = 0;

  const accMap = new Map();

  sections.forEach(sec => {
    const cap = Number(sec.capacity) || 0;
    const act = Number(sec.activeStudents) || 0;
    const ftes = Number(sec.estimatedFtes) || 0;
    const lost = Number(sec.lostFtes) || 0;
    const fillRate = cap > 0 ? (act / cap) : 0;

    totalCapacity += cap;
    totalActive += act;
    totalEstimatedFtes += ftes;
    totalLostFtes += lost;

    if (sec.isLowEnrolled) {
      lowEnrolledSections.push(sec);
    }
    if (cap > 0 && fillRate >= 0.80) {
      healthySections.push(sec);
      tierOptCount++;
    } else if (cap > 0 && fillRate >= 0.65) {
      tierHighCount++;
    } else if (cap > 0 && fillRate >= 0.50) {
      tierMedCount++;
    } else {
      tierLowCount++;
    }

    if (cap > 0 && fillRate < 0.50) {
      criticalSections.push(sec);
    }

    if (lost >= 2.0) {
      highLostFtesSections.push(sec);
    }

    const accKey = sec.acc || 'Unassigned';
    if (!accMap.has(accKey)) {
      accMap.set(accKey, {
        acc: accKey,
        sectionsCount: 0,
        capacity: 0,
        active: 0,
        estimatedFtes: 0,
        lostFtes: 0,
        lowEnrolledCount: 0
      });
    }
    const accItem = accMap.get(accKey);
    accItem.sectionsCount++;
    accItem.capacity += cap;
    accItem.active += act;
    accItem.estimatedFtes += ftes;
    accItem.lostFtes += lost;
    if (sec.isLowEnrolled) {
      accItem.lowEnrolledCount++;
    }
  });

  // --- ONLINE FTES APPORTIONMENT FOR CHINO AND FONTANA CAMPUSES ---
  // Online FTES is apportioned to Chino and Fontana based on the percentage of
  // In-Person FTES generated at that location by Subject across the district (including 'Other' location).
  const locNorm = (appState.filters.location || '').trim().toLowerCase();
  const isChino = locNorm.includes('chino');
  const isFontana = locNorm.includes('fontana');
  let onlineApportionedFtes = 0;
  const subjectApportionmentDetails = [];
  const accApportionedMap = new Map();

  if (isChino || isFontana) {
    const termFilter = appState.filters.term;
    const allTermSections = termFilter
      ? appState.sections.filter(s => s.term === termFilter)
      : appState.sections;

    // Group district in-person and online sections by subject
    // Sections at 'Other' location are in-person district offerings and must be calculated into district in-person FTES
    const districtInPersonBySubj = new Map();
    const districtOnlineBySubj = new Map();
    const subjAccMap = new Map();

    allTermSections.forEach(s => {
      const subj = s.subject || 'Unknown';
      if (s.acc) subjAccMap.set(subj, s.acc);

      const sLoc = (s.location || '').toLowerCase();
      const isOtherLoc = sLoc === 'other';
      const isOnline = !isOtherLoc && (sLoc === 'online class' || sLoc.includes('online'));
      if (isOnline) {
        if (!districtOnlineBySubj.has(subj)) districtOnlineBySubj.set(subj, []);
        districtOnlineBySubj.get(subj).push(s);
      } else {
        if (!districtInPersonBySubj.has(subj)) districtInPersonBySubj.set(subj, []);
        districtInPersonBySubj.get(subj).push(s);
      }
    });

    // In-person sections at target campus in current active filter scope
    const targetInPersonBySubj = new Map();
    sections.forEach(s => {
      const sLoc = (s.location || '').toLowerCase();
      const isOnline = sLoc === 'online class' || sLoc.includes('online');
      if (!isOnline) {
        const subj = s.subject || 'Unknown';
        if (!targetInPersonBySubj.has(subj)) targetInPersonBySubj.set(subj, []);
        targetInPersonBySubj.get(subj).push(s);
      }
    });

    // Calculate apportionment for each subject scheduled at target campus based on FTES sum
    targetInPersonBySubj.forEach((campusSecs, subj) => {
      const locCnt = campusSecs.length;
      const campusFtes = campusSecs.reduce((sum, s) => sum + (Number(s.estimatedFtes) || 0), 0);

      const distInPersonSecs = districtInPersonBySubj.get(subj) || [];
      const distCnt = distInPersonSecs.length;
      const distFtes = distInPersonSecs.reduce((sum, s) => sum + (Number(s.estimatedFtes) || 0), 0);

      const onlineSecs = districtOnlineBySubj.get(subj) || [];
      const onlineFtes = onlineSecs.reduce((sum, s) => sum + (Number(s.estimatedFtes) || 0), 0);

      // Subject Share percentage is strictly based on the sum of in-person FTES rather than section counts
      const sharePct = distFtes > 0 ? (campusFtes / distFtes) : 0;
      const allocatedFtes = sharePct * onlineFtes;
      onlineApportionedFtes += allocatedFtes;

      const acc = subjAccMap.get(subj) || (campusSecs[0] && campusSecs[0].acc) || 'Unassigned';
      accApportionedMap.set(acc, (accApportionedMap.get(acc) || 0) + allocatedFtes);

      subjectApportionmentDetails.push({
        subject: subj,
        locCnt,
        campusFtes,
        distCnt,
        distFtes,
        sharePct,
        onlineCnt: onlineSecs.length,
        onlineFtes,
        allocatedFtes,
        acc
      });
    });

    subjectApportionmentDetails.sort((a, b) => a.subject.localeCompare(b.subject));
  }

  // Update ACC items with apportioned online FTES
  accApportionedMap.forEach((onlineFtes, accKey) => {
    if (!accMap.has(accKey)) {
      accMap.set(accKey, {
        acc: accKey,
        sectionsCount: 0,
        capacity: 0,
        active: 0,
        estimatedFtes: 0,
        onlineApportionedFtes: onlineFtes,
        totalEstimatedFtes: onlineFtes,
        lostFtes: 0,
        lowEnrolledCount: 0
      });
    } else {
      const item = accMap.get(accKey);
      item.onlineApportionedFtes = onlineFtes;
      item.totalEstimatedFtes = item.estimatedFtes + onlineFtes;
    }
  });

  const overallFillRate = totalCapacity > 0 ? (totalActive / totalCapacity) * 100 : 0;
  const totalRealizedFtes = totalEstimatedFtes + onlineApportionedFtes;
  const totalPotentialFtes = totalRealizedFtes + totalLostFtes;
  const ftesRealizationRate = totalPotentialFtes > 0 ? (totalRealizedFtes / totalPotentialFtes) * 100 : 0;

  const accBreakdown = Array.from(accMap.values()).map(item => {
    item.fillRate = item.capacity > 0 ? (item.active / item.capacity) * 100 : 0;
    item.totalEstimatedFtes = item.estimatedFtes + (item.onlineApportionedFtes || 0);
    return item;
  }).sort((a, b) => (b.totalEstimatedFtes || b.estimatedFtes) - (a.totalEstimatedFtes || a.estimatedFtes));

  return {
    totalSections,
    totalCapacity,
    totalActive,
    overallFillRate,
    totalEstimatedFtes,
    onlineApportionedFtes,
    totalRealizedFtes,
    totalLostFtes,
    totalPotentialFtes,
    ftesRealizationRate,
    lowEnrolledSections,
    healthySections,
    criticalSections,
    highLostFtesSections,
    tiers: {
      optimal: { count: tierOptCount, pct: totalSections > 0 ? (tierOptCount / totalSections) * 100 : 0 },
      high: { count: tierHighCount, pct: totalSections > 0 ? (tierHighCount / totalSections) * 100 : 0 },
      moderate: { count: tierMedCount, pct: totalSections > 0 ? (tierMedCount / totalSections) * 100 : 0 },
      low: { count: tierLowCount, pct: totalSections > 0 ? (tierLowCount / totalSections) * 100 : 0 }
    },
    accBreakdown,
    subjectApportionmentDetails,
    isLocationApportioned: (isChino || isFontana)
  };
}

/**
 * Renders the Enrollment Efficiency & Productivity Audit Dashboard:
 * - Executive KPI bar (Low Enrolled count, Fill Rate %, FTES, Lost FTES, Potential FTES)
 * - Fill Rate Tier progress bars and ACC efficiency breakdown table
 * - Filter tabs (All, Low Enrolled, Healthy, Critical, High Lost FTES)
 * - Section cards with fill gauges, FTES metrics, and low-enrolled reason banners
 * - Synchronizes directly with the underlying Room View and Day View grids
 */
function renderEfficiencyDashboard() {
  const container = document.getElementById('efficiency-container');
  if (!container) return;
  container.innerHTML = '';

  const effAnalysis = appState.currentEfficiencyAnalysis || analyzeEnrollmentEfficiency(appState.sections, appState.scheduleBlocks);

  // Scope label for current filters
  const scopeParts = [];
  if (appState.filters.location) scopeParts.push(appState.filters.location);
  else scopeParts.push('All Campuses');

  if (appState.filters.building) scopeParts.push(`Bldg ${appState.filters.building}`);
  if (appState.filters.room) scopeParts.push(`Room ${appState.filters.room}`);
  if (appState.filters.acc.size > 0) scopeParts.push(`ACC: ${Array.from(appState.filters.acc).join(', ')}`);
  if (appState.filters.subject.size > 0) scopeParts.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) scopeParts.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.filters.dayEvening.size > 0) scopeParts.push(`Type: ${Array.from(appState.filters.dayEvening).map(formatDayEveningLabel).join(', ')}`);
  if (appState.filters.modality.size > 0) scopeParts.push(`Modality: ${Array.from(appState.filters.modality).join(', ')}`);
  if (appState.filters.session.size > 0) scopeParts.push(`Session: ${Array.from(appState.filters.session).join(', ')}`);
  if (appState.filters.search) scopeParts.push(`"${appState.filters.search}"`);

  const scopeLabel = scopeParts.join(' • ');

  // 1. Header Row
  const headerRow = document.createElement('div');
  headerRow.className = 'efficiency-header';
  headerRow.innerHTML = `
    <div class="efficiency-title">
      <h3>
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M18 20V10M12 20V4M6 20v-6"/></svg>
        Enrollment Efficiency & Productivity Audit: <span>${scopeLabel}</span>
      </h3>
      <p>Analyze institutional low-enrolled thresholds, fill rates, generated vs. lost FTES, and academic community productivity.</p>
    </div>
  `;
  container.appendChild(headerRow);

  // 2. Summary KPI Cards
  const lowEnrolledPct = effAnalysis.totalSections > 0
    ? ((effAnalysis.lowEnrolledSections.length / effAnalysis.totalSections) * 100).toFixed(1)
    : '0.0';
  const unfilledSeats = Math.max(0, effAnalysis.totalCapacity - effAnalysis.totalActive);
  const isApportioned = effAnalysis.isLocationApportioned && effAnalysis.onlineApportionedFtes > 0;

  const summaryBar = document.createElement('div');
  summaryBar.className = 'efficiency-summary-bar';

  let onlineCardHtml = '';
  if (isApportioned) {
    onlineCardHtml = `
      <div class="eff-stat-card online-ftes-card">
        <span class="eff-stat-card-title">Apportioned Online FTES</span>
        <span class="eff-stat-card-value" style="color:#0284c7;">+${effAnalysis.onlineApportionedFtes.toFixed(1)}</span>
        <span class="eff-stat-card-sub">In-person FTES weighted share of online offerings</span>
      </div>
    `;
  }

  summaryBar.innerHTML = `
    <div class="eff-stat-card alert-card">
      <span class="eff-stat-card-title">Low Enrolled Alert</span>
      <span class="eff-stat-card-value">${effAnalysis.lowEnrolledSections.length}</span>
      <span class="eff-stat-card-sub">${lowEnrolledPct}% of offerings &bull; Institutional criteria</span>
    </div>
    <div class="eff-stat-card fill-card">
      <span class="eff-stat-card-title">Average Fill Rate</span>
      <span class="eff-stat-card-value">${effAnalysis.overallFillRate.toFixed(1)}%</span>
      <span class="eff-stat-card-sub">${effAnalysis.totalActive.toLocaleString()} enrolled / ${effAnalysis.totalCapacity.toLocaleString()} seats</span>
    </div>
    <div class="eff-stat-card ftes-card">
      <span class="eff-stat-card-title">${isApportioned ? 'In-Person Est. FTES' : 'Estimated FTES'}</span>
      <span class="eff-stat-card-value">${effAnalysis.totalEstimatedFtes.toFixed(1)}</span>
      <span class="eff-stat-card-sub">${isApportioned ? `${effAnalysis.totalRealizedFtes.toFixed(1)} Total with Online FTES` : 'Active census productivity'}</span>
    </div>
    ${onlineCardHtml}
    <div class="eff-stat-card lost-card">
      <span class="eff-stat-card-title">Lost / Missing FTES</span>
      <span class="eff-stat-card-value">${effAnalysis.totalLostFtes.toFixed(1)}</span>
      <span class="eff-stat-card-sub">${unfilledSeats.toLocaleString()} unfilled campus seats</span>
    </div>
    <div class="eff-stat-card potential-card">
      <span class="eff-stat-card-title">Potential FTES</span>
      <span class="eff-stat-card-value">${effAnalysis.totalPotentialFtes.toFixed(1)}</span>
      <span class="eff-stat-card-sub">${effAnalysis.ftesRealizationRate.toFixed(1)}% realization rate${isApportioned ? ` (${effAnalysis.totalRealizedFtes.toFixed(1)} realized)` : ''}</span>
    </div>
  `;
  container.appendChild(summaryBar);

  // 3. Analytics Row (Tiers & ACC Breakdown)
  const analyticsRow = document.createElement('div');
  analyticsRow.className = 'efficiency-analytics-row';

  // Tier progress panel
  const tierPanel = document.createElement('div');
  tierPanel.className = 'efficiency-panel';
  tierPanel.innerHTML = `
    <div class="efficiency-panel-title">
      <span>Fill Rate Distribution</span>
      <span style="font-size:11px; font-weight:600; color:var(--text-muted);">${effAnalysis.totalSections} Total Sections</span>
    </div>
    <div class="tier-bar-row">
      <span class="tier-label">Full / Optimal (≥80%)</span>
      <div class="tier-bar-track">
        <div class="tier-bar-fill fill-opt" style="width: ${effAnalysis.tiers.optimal.pct.toFixed(1)}%;"></div>
      </div>
      <span class="tier-stats">${effAnalysis.tiers.optimal.count} (${effAnalysis.tiers.optimal.pct.toFixed(0)}%)</span>
    </div>
    <div class="tier-bar-row">
      <span class="tier-label">High Demand (65–79%)</span>
      <div class="tier-bar-track">
        <div class="tier-bar-fill fill-high" style="width: ${effAnalysis.tiers.high.pct.toFixed(1)}%;"></div>
      </div>
      <span class="tier-stats">${effAnalysis.tiers.high.count} (${effAnalysis.tiers.high.pct.toFixed(0)}%)</span>
    </div>
    <div class="tier-bar-row">
      <span class="tier-label">Moderate (50–64%)</span>
      <div class="tier-bar-track">
        <div class="tier-bar-fill fill-med" style="width: ${effAnalysis.tiers.moderate.pct.toFixed(1)}%;"></div>
      </div>
      <span class="tier-stats">${effAnalysis.tiers.moderate.count} (${effAnalysis.tiers.moderate.pct.toFixed(0)}%)</span>
    </div>
    <div class="tier-bar-row">
      <span class="tier-label">Critical / Underfilled (&lt;50%)</span>
      <div class="tier-bar-track">
        <div class="tier-bar-fill fill-low" style="width: ${effAnalysis.tiers.low.pct.toFixed(1)}%;"></div>
      </div>
      <span class="tier-stats">${effAnalysis.tiers.low.count} (${effAnalysis.tiers.low.pct.toFixed(0)}%)</span>
    </div>
  `;

  // ACC Breakdown Panel
  const accPanel = document.createElement('div');
  accPanel.className = 'efficiency-panel';
  const accRowsHtml = effAnalysis.accBreakdown.map(item => `
    <tr>
      <td style="font-weight:700; max-width:160px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${item.acc}">${item.acc}</td>
      <td style="text-align:right;">${item.sectionsCount}</td>
      <td style="text-align:right;"><strong>${item.fillRate.toFixed(1)}%</strong></td>
      <td style="text-align:right;">${item.estimatedFtes.toFixed(1)}</td>
      ${isApportioned ? `
        <td style="text-align:right; color:#0284c7; font-weight:700;">+${(item.onlineApportionedFtes || 0).toFixed(1)}</td>
        <td style="text-align:right; font-weight:800; color:var(--text-primary);">${item.totalEstimatedFtes.toFixed(1)}</td>
      ` : ''}
      <td style="text-align:right; color:#d97706; font-weight:600;">${item.lostFtes.toFixed(1)}</td>
      <td style="text-align:right;">
        ${item.lowEnrolledCount > 0 ? `<span style="color:#dc2626; font-weight:700;">⚠ ${item.lowEnrolledCount}</span>` : `<span style="color:#059669;">0</span>`}
      </td>
    </tr>
  `).join('');

  accPanel.innerHTML = `
    <div class="efficiency-panel-title">
      <span>Academic Community (ACC) Breakdown</span>
      <span style="font-size:11px; font-weight:600; color:var(--text-muted);">${effAnalysis.accBreakdown.length} Communities</span>
    </div>
    <div class="efficiency-table-container">
      <table class="efficiency-table">
        <thead>
          <tr>
            <th>ACC</th>
            <th style="text-align:right;">Secs</th>
            <th style="text-align:right;">Fill %</th>
            <th style="text-align:right;">${isApportioned ? 'In-Person FTES' : 'Est FTES'}</th>
            ${isApportioned ? `
              <th style="text-align:right;" title="Apportioned share of online FTES by subject">Online Est FTES</th>
              <th style="text-align:right;">Total FTES</th>
            ` : ''}
            <th style="text-align:right;">Lost FTES</th>
            <th style="text-align:right;">Low Enr</th>
          </tr>
        </thead>
        <tbody>
          ${accRowsHtml || `<tr><td colspan="${isApportioned ? 8 : 6}" style="text-align:center; color:var(--text-muted);">No ACC data</td></tr>`}
        </tbody>
      </table>
    </div>
  `;

  analyticsRow.appendChild(tierPanel);
  analyticsRow.appendChild(accPanel);
  container.appendChild(analyticsRow);

  // If Location is Chino or Fontana, render the Subject-Level Online FTES Apportionment Table
  if (isApportioned && effAnalysis.subjectApportionmentDetails && effAnalysis.subjectApportionmentDetails.length > 0) {
    const locName = (appState.filters.location || '').toLowerCase();
    const targetCampusLabel = locName.includes('chino') ? 'Chino Campus' : 'Fontana Campus';
    const subjectPanel = document.createElement('div');
    subjectPanel.className = 'efficiency-panel';
    subjectPanel.style.marginTop = '14px';

    const sortedDetails = [...effAnalysis.subjectApportionmentDetails].sort((a, b) => a.subject.localeCompare(b.subject));
    const subjectRowsHtml = sortedDetails.map(d => `
      <tr>
        <td style="font-weight:700; color:var(--text-primary);">${d.subject}</td>
        <td style="font-size:11px; color:var(--text-secondary); max-width:180px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${d.acc}">${d.acc}</td>
        <td style="text-align:right;"><strong>${d.campusFtes.toFixed(1)}</strong> <span style="font-size:10.5px; color:var(--text-muted);">(${d.locCnt} ${d.locCnt === 1 ? 'sec' : 'secs'})</span></td>
        <td style="text-align:right;"><strong>${d.distFtes.toFixed(1)}</strong> <span style="font-size:10.5px; color:var(--text-muted);">(${d.distCnt} ${d.distCnt === 1 ? 'sec' : 'secs'})</span></td>
        <td style="text-align:right; font-weight:700; color:var(--chaffey-red);">${(d.sharePct * 100).toFixed(1)}%</td>
        <td style="text-align:right;"><strong>${d.onlineFtes.toFixed(1)}</strong> <span style="font-size:10.5px; color:var(--text-muted);">(${d.onlineCnt} ${d.onlineCnt === 1 ? 'sec' : 'secs'})</span></td>
        <td style="text-align:right; font-weight:800; color:#0284c7;">+${d.allocatedFtes.toFixed(2)}</td>
      </tr>
    `).join('');

    subjectPanel.innerHTML = `
      <div class="efficiency-panel-title">
        <div>
          <span>Online FTES Subject Apportionment Audit: ${targetCampusLabel}</span>
          <div style="font-size:11px; font-weight:400; color:var(--text-muted); margin-top:2px;">
            Online FTES is apportioned to ${targetCampusLabel} based on its percentage share of in-person FTES generated by subject across the district (including all district in-person locations).
          </div>
        </div>
        <span style="font-size:11.5px; font-weight:700; color:#0284c7; background:var(--bg-surface-subtle); padding:4px 10px; border-radius:6px; border:1px solid var(--border-color);">
          Total: +${effAnalysis.onlineApportionedFtes.toFixed(1)} Online FTES
        </span>
      </div>
      <div class="efficiency-table-container">
        <table class="efficiency-table">
          <thead>
            <tr>
              <th>Subject</th>
              <th>ACC</th>
              <th style="text-align:right;">${targetCampusLabel.replace(' Campus', '')} In-Person FTES</th>
              <th style="text-align:right;">District In-Person FTES</th>
              <th style="text-align:right;">Subject Share %</th>
              <th style="text-align:right;">District Online FTES</th>
              <th style="text-align:right;">Apportioned Online FTES</th>
            </tr>
          </thead>
          <tbody>
            ${subjectRowsHtml}
          </tbody>
        </table>
      </div>
    `;
    container.appendChild(subjectPanel);
  }

  // 4. Tab Navigation Bar
  const activeTab = appState.efficiencyActiveTab || 'all';
  const navBar = document.createElement('div');
  navBar.className = 'efficiency-audit-nav';
  navBar.innerHTML = `
    <div class="efficiency-audit-tabs">
      <button type="button" class="eff-tab-btn ${activeTab === 'all' ? 'active' : ''}" data-tab="all">
        <span>All Sections</span>
        <span class="eff-tab-badge">${effAnalysis.totalSections}</span>
      </button>
      <button type="button" class="eff-tab-btn tab-low ${activeTab === 'low_enrolled' ? 'active' : ''}" data-tab="low_enrolled">
        <span>⚠ Low Enrolled Alert</span>
        <span class="eff-tab-badge">${effAnalysis.lowEnrolledSections.length}</span>
      </button>
      <button type="button" class="eff-tab-btn tab-healthy ${activeTab === 'healthy' ? 'active' : ''}" data-tab="healthy">
        <span>✓ Healthy Fill (≥80%)</span>
        <span class="eff-tab-badge">${effAnalysis.healthySections.length}</span>
      </button>
      <button type="button" class="eff-tab-btn tab-critical ${activeTab === 'critical' ? 'active' : ''}" data-tab="critical">
        <span>⚡ Critical (&lt;50%)</span>
        <span class="eff-tab-badge">${effAnalysis.criticalSections.length}</span>
      </button>
      <button type="button" class="eff-tab-btn tab-lost ${activeTab === 'high_lost_ftes' ? 'active' : ''}" data-tab="high_lost_ftes">
        <span>📉 High Lost FTES (≥2.0)</span>
        <span class="eff-tab-badge">${effAnalysis.highLostFtesSections.length}</span>
      </button>
    </div>
    <div style="font-size:11.5px; color:var(--text-muted);">
      Click any course card to inspect details. Grid below synchronizes to filtered sections.
    </div>
  `;
  container.appendChild(navBar);

  // Tab switching listener
  navBar.querySelectorAll('.eff-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.efficiencyActiveTab = btn.getAttribute('data-tab');
      applyFiltersAndRender();
    });
  });

  // 5. Section Cards Grid
  const cardsGrid = document.createElement('div');
  cardsGrid.className = 'efficiency-cards-grid';

  const sectionsToRender = appState.filteredSections || [];

  if (sectionsToRender.length === 0) {
    const emptyState = document.createElement('div');
    emptyState.style.cssText = 'grid-column: 1 / -1; padding: 36px 20px; text-align: center; color: var(--text-secondary); background: var(--bg-surface); border: 1px dashed var(--border-color); border-radius: 10px;';
    emptyState.innerHTML = `
      <div style="font-size: 24px; margin-bottom: 8px;">✓</div>
      <div style="font-weight: 700; font-size: 14px; color: var(--text-primary); margin-bottom: 4px;">No Sections in Selected Category</div>
      <div style="font-size: 12px; color: var(--text-muted);">There are no sections matching the "${activeTab.replace(/_/g, ' ')}" criteria under current filters.</div>
    `;
    cardsGrid.appendChild(emptyState);
  } else {
    const displayLimit = 120;
    const limitedSections = sectionsToRender.slice(0, displayLimit);

    limitedSections.forEach(sec => {
      const card = document.createElement('div');
      const isLow = sec.isLowEnrolled;
      const isHealthy = sec.fillRate >= 0.80;
      const isCrit = sec.fillRate < 0.50;

      card.className = `eff-section-card ${isLow ? 'is-low-enrolled' : (isHealthy ? 'is-healthy' : '')}`;

      const fillPct = Math.round(sec.fillRate * 100);
      let barColor = '#3b82f6';
      if (isLow || isCrit) barColor = '#ef4444';
      else if (isHealthy) barColor = '#10b981';
      else if (fillPct >= 65) barColor = '#3b82f6';
      else barColor = '#f59e0b';

      let statusBadge = '';
      if (isLow) {
        statusBadge = `<span class="eff-status-pill status-low">⚠ Low Enrolled</span>`;
      } else if (isHealthy) {
        statusBadge = `<span class="eff-status-pill status-healthy">✓ ${fillPct}% Full</span>`;
      } else if (isCrit) {
        statusBadge = `<span class="eff-status-pill status-low">⚡ ${fillPct}% Fill</span>`;
      } else {
        statusBadge = `<span class="eff-status-pill status-normal">● ${fillPct}% Fill</span>`;
      }

      card.innerHTML = `
        <div class="eff-card-top-bar">
          <div>
            <div class="eff-card-course">${sec.course}</div>
            <div style="font-size: 11px; color: var(--text-muted);">${sec.sectionName} (ID: ${sec.sectionUniqueId})</div>
            ${sec.title ? `<div class="eff-card-title">${sec.title}</div>` : ''}
          </div>
          <div>${statusBadge}</div>
        </div>

        ${isLow ? `
          <div class="eff-reason-banner">
            <span>⚠</span>
            <span>${getLowEnrolledReason(sec)}</span>
          </div>
        ` : ''}

        <div class="eff-fill-gauge-container">
          <div class="eff-fill-gauge-meta">
            <span>Enrolled / Capacity</span>
            <span><strong>${sec.activeStudents}</strong> / ${sec.capacity} (${fillPct}%)</span>
          </div>
          <div class="eff-fill-track">
            <div class="eff-fill-bar" style="width: ${Math.min(100, fillPct)}%; background-color: ${barColor};"></div>
          </div>
        </div>

        <div class="eff-metrics-row">
          <span class="eff-metric-tag"><strong>Faculty:</strong> ${sec.facultyName || 'Staff'}</span>
          <span class="eff-metric-tag"><strong>Location:</strong> ${sec.location}</span>
          <span class="eff-metric-tag"><strong>Est FTES:</strong> ${sec.estimatedFtes.toFixed(2)}</span>
          <span class="eff-metric-tag" style="color: ${sec.lostFtes >= 2.0 ? '#d97706' : 'var(--text-secondary)'};"><strong>Lost FTES:</strong> ${sec.lostFtes.toFixed(2)}</span>
          ${sec.acc ? `<span class="eff-metric-tag"><strong>ACC:</strong> ${sec.acc}</span>` : ''}
        </div>
      `;

      card.addEventListener('mouseenter', (e) => showPopover(e, sec));
      card.addEventListener('mousemove', (e) => positionPopover(e));
      card.addEventListener('mouseleave', hidePopover);
      card.addEventListener('click', () => showSectionModal(sec));

      cardsGrid.appendChild(card);
    });

    if (sectionsToRender.length > displayLimit) {
      const moreNote = document.createElement('div');
      moreNote.style.cssText = 'grid-column: 1 / -1; padding: 12px; text-align: center; font-size: 12px; color: var(--text-muted); background: var(--bg-surface-subtle); border-radius: 8px; border: 1px solid var(--border-color);';
      moreNote.textContent = `Showing first ${displayLimit} of ${sectionsToRender.length} sections. Use the sidebar filters to refine the list or view all in Room/Day View below.`;
      cardsGrid.appendChild(moreNote);
    }
  }

  container.appendChild(cardsGrid);

  // Bottom Grid View bar directly above the schedule grid
  container.appendChild(createDashboardGridViewBar('efficiencySubLayout', 'Efficiency Audit'));
}

// ==========================================================================
// --- 10.5 PROGRAM CORE OFFERINGS & STUDENT SCHEDULE SIMULATOR ---
// ==========================================================================

/**
 * Resolves the active semester list and scope sections for Program Coverage.
 * Respects sidebar Term filter unless custom semester pills are toggled inside Program Coverage,
 * and respects schedule-characteristic sidebar filters (modality, dayEvening, session, traits).
 */
function getProgramCoverageScopeTermsAndSections() {
  const allSections = appState.sections || [];
  const allTerms = sortTerms(Array.from(new Set(allSections.map(s => s.term).filter(Boolean))));

  let activeTerms = [];
  if (appState.programCoverageSelectedTerms instanceof Set && appState.programCoverageSelectedTerms.size > 0) {
    if (allTerms.length > 0) {
      activeTerms = allTerms.filter(t => appState.programCoverageSelectedTerms.has(t));
    } else {
      activeTerms = ['Current Term'];
    }
  }

  if (activeTerms.length === 0) {
    if (appState.filters.term) {
      activeTerms = [appState.filters.term];
    } else {
      activeTerms = allTerms.length > 0 ? [...allTerms] : ['Current Term'];
    }
  }

  const activeTermSet = new Set(activeTerms);
  const { modality, dayEvening, session, traits } = appState.filters;

  const scopeSections = allSections.filter(sec => {
    if (allTerms.length > 0 && !activeTermSet.has(sec.term)) return false;
    if (modality.size > 0 && !modality.has(sec.modality)) return false;
    if (dayEvening.size > 0 && !dayEvening.has(sec.dayOrEvening)) return false;
    if (session.size > 0 && !session.has(sec.calendarSession)) return false;
    if (traits.size > 0 && !Array.from(traits).some(t => sec.sectionTraits.includes(t))) return false;
    return true;
  });

  const extraFiltersKey = [
    Array.from(modality).sort().join(','),
    Array.from(dayEvening).sort().join(','),
    Array.from(session).sort().join(','),
    Array.from(traits).sort().join(',')
  ].join('|');

  return { allTerms, activeTerms, scopeSections, extraFiltersKey };
}

/**
 * Normalizes a schedule section into structured timed meeting blocks and an async flag
 * for single-student schedule chaining simulation.
 */
function normalizeSectionForSimulation(sec) {
  const term = String(sec.term || 'Current Term').trim() || 'Current Term';
  const campus = String(sec.location || '').trim();
  const isEvening = isEveningSection(sec);
  const ftType = getFastTrackSessionType(sec);
  const timedBlocks = [];

  (sec.scheduleBlocks || []).forEach(b => {
    const days = Array.isArray(b.days) ? b.days : [];
    if (days.length === 0) return;
    if (b.startMinutes === null || b.startMinutes === undefined) return;
    if (b.endMinutes === null || b.endMinutes === undefined) return;
    if (b.endMinutes <= b.startMinutes) return;

    const isVirtual = isVirtualRoomOrOnline({ ...b, parentSection: sec });
    const startDateTs = parseDateToTimestamp(b.startDate);
    const endDateTs = parseDateToTimestamp(b.endDate);
    const startTimeStr = b.startTimeStr || formatMinutesToAmPm(b.startMinutes);
    const endTimeStr = b.endTimeStr || formatMinutesToAmPm(b.endMinutes);

    days.forEach(day => {
      timedBlocks.push({
        day,
        start: b.startMinutes,
        end: b.endMinutes,
        startTimeStr,
        endTimeStr,
        startDate: b.startDate || '',
        endDate: b.endDate || '',
        startDateTs,
        endDateTs,
        ftType,
        isVirtual,
        campus: isVirtual ? 'Online' : campus,
        building: b.building || '',
        room: b.room || '',
        instructionType: b.instructionType || ''
      });
    });
  });

  timedBlocks.sort((a, b) => {
    if (a.day !== b.day) return a.day - b.day;
    if (a.start !== b.start) return a.start - b.start;
    return a.end - b.end;
  });

  const isAsync = timedBlocks.length === 0;
  const signature = isAsync
    ? `${term}|ASYNC`
    : `${term}|` + timedBlocks.map(t =>
        `${t.day}:${t.start}-${t.end}:${t.ftType || ''}:${t.startDateTs !== null ? t.startDateTs : ''}-${t.endDateTs !== null ? t.endDateTs : ''}:${t.isVirtual ? 'V' : t.campus}`
      ).join(';');

  return {
    section: sec,
    term,
    campus,
    isEvening,
    ftType,
    timedBlocks,
    isAsync,
    signature
  };
}

/**
 * Picks the best representative section among equivalent sections sharing the same schedule slot.
 */
function pickRepresentativeSection(sections) {
  if (!sections || sections.length === 0) return null;
  if (sections.length === 1) return sections[0];
  return [...sections].sort((a, b) => {
    const aOpen = (a.capacity || 0) > (a.activeStudents || 0) ? 1 : 0;
    const bOpen = (b.capacity || 0) > (b.activeStudents || 0) ? 1 : 0;
    if (bOpen !== aOpen) return bOpen - aOpen;
    if ((b.capacity || 0) !== (a.capacity || 0)) return (b.capacity || 0) - (a.capacity || 0);
    return String(a.sectionName || '').localeCompare(String(b.sectionName || ''));
  })[0];
}

/**
 * Groups offered sections of a course into deduplicated schedule SlotOptions.
 */
function buildCourseSlotOptions(courseCode, sections, normalizedSectionMap) {
  if (!sections || sections.length === 0) return [];
  const slotGroups = new Map();

  sections.forEach(sec => {
    let norm = normalizedSectionMap ? normalizedSectionMap.get(sec.sectionUniqueId) : null;
    if (!norm) {
      norm = normalizeSectionForSimulation(sec);
      if (normalizedSectionMap) normalizedSectionMap.set(sec.sectionUniqueId, norm);
    }

    if (!slotGroups.has(norm.signature)) {
      slotGroups.set(norm.signature, {
        optionKey: `${courseCode}::${norm.signature}`,
        course: courseCode,
        term: norm.term,
        isAsync: norm.isAsync,
        isEvening: norm.isEvening,
        ftType: norm.ftType,
        timedBlocks: norm.timedBlocks,
        signature: norm.signature,
        sections: []
      });
    }
    slotGroups.get(norm.signature).sections.push(sec);
  });

  const options = [];
  slotGroups.forEach(opt => {
    opt.representativeSection = pickRepresentativeSection(opt.sections);
    opt.isEvening = opt.sections.some(s => isEveningSection(s));
    options.push(opt);
  });

  options.sort((a, b) => {
    if (a.isAsync !== b.isAsync) return a.isAsync ? -1 : 1;
    const ka = getTermSortKey(a.term);
    const kb = getTermSortKey(b.term);
    if (ka !== kb) {
      if (typeof ka === 'number' && typeof kb === 'number') return ka - kb;
      return String(ka).localeCompare(String(kb));
    }
    const dayA = a.timedBlocks[0]?.day ?? 9;
    const dayB = b.timedBlocks[0]?.day ?? 9;
    if (dayA !== dayB) return dayA - dayB;
    return (a.timedBlocks[0]?.start ?? 0) - (b.timedBlocks[0]?.start ?? 0);
  });

  return options;
}

/**
 * Determines whether two SlotOptions conflict for a single student.
 * Handles direct time overlap, Fast-Track 1 -> Fast-Track 2 sequential date non-overlap,
 * online asynchronous flexibility, and physical inter-campus travel buffer.
 */
function checkSlotOptionConflict(optA, optB, travelBufferMins = 30) {
  if (!optA || !optB) return { conflict: false };
  if (optA.term !== optB.term) return { conflict: false };
  if (optA.isAsync || optB.isAsync) return { conflict: false };

  const blocksA = optA.timedBlocks || [];
  const blocksB = optB.timedBlocks || [];

  for (let i = 0; i < blocksA.length; i++) {
    const a = blocksA[i];
    for (let j = 0; j < blocksB.length; j++) {
      const b = blocksB[j];
      if (a.day !== b.day) continue;

      // Date-span overlap check (supports Fast-Track 1 -> Fast-Track 2 sequential chaining)
      if (a.startDateTs !== null && a.endDateTs !== null && b.startDateTs !== null && b.endDateTs !== null) {
        if ((a.ftType === 'FT1' && b.ftType === 'FT2' && a.endDateTs <= b.startDateTs) ||
            (b.ftType === 'FT1' && a.ftType === 'FT2' && b.endDateTs <= a.startDateTs)) {
          continue;
        }
        if (a.endDateTs < b.startDateTs || b.endDateTs < a.startDateTs) {
          continue;
        }
      } else if ((a.ftType === 'FT1' && b.ftType === 'FT2') || (a.ftType === 'FT2' && b.ftType === 'FT1')) {
        continue;
      }

      // Direct meeting time overlap
      if (a.start < b.end && b.start < a.end) {
        return {
          conflict: true,
          reason: 'time_overlap',
          day: a.day,
          blockA: a,
          blockB: b,
          gapMins: 0
        };
      }

      // Physical inter-campus travel buffer
      if (travelBufferMins > 0 && !a.isVirtual && !b.isVirtual && a.campus && b.campus &&
          a.campus.toLowerCase() !== b.campus.toLowerCase()) {
        const gapMins = a.end <= b.start ? (b.start - a.end) : (a.start - b.end);
        if (gapMins < travelBufferMins) {
          return {
            conflict: true,
            reason: 'campus_travel',
            day: a.day,
            blockA: a,
            blockB: b,
            gapMins
          };
        }
      }
    }
  }

  return { conflict: false };
}

/**
 * Exact Branch-and-Bound solver for a connected component of courses (or full set when term-capped).
 */
function solveScheduleComponent(entries, cap, nodeLimit, penalizedOptionKeys, travelBufferMins, termToIdx, numTerms) {
  const N = entries.length;
  if (N === 0) return [];

  // Flatten options and assign compact IDs for O(1) conflict matrix lookup
  const compCourses = [];
  let flatIdCounter = 0;

  entries.forEach(entry => {
    const optsMeta = entry.options.map(opt => {
      const flatId = flatIdCounter++;
      const termIdx = termToIdx.has(opt.term) ? termToIdx.get(opt.term) : 0;
      const penalty = (penalizedOptionKeys && penalizedOptionKeys.has(opt.optionKey)) ? 1 : 0;
      return {
        flatId,
        opt,
        termIdx,
        penalty,
        conflictDegree: 0
      };
    });
    compCourses.push({
      course: entry.course,
      opts: optsMeta
    });
  });

  const totalOpts = flatIdCounter;
  const conflictMatrix = new Uint8Array(totalOpts * totalOpts);

  for (let c1 = 0; c1 < N; c1++) {
    const opts1 = compCourses[c1].opts;
    for (let c2 = c1 + 1; c2 < N; c2++) {
      const opts2 = compCourses[c2].opts;
      for (let i = 0; i < opts1.length; i++) {
        const m1 = opts1[i];
        for (let j = 0; j < opts2.length; j++) {
          const m2 = opts2[j];
          if (m1.termIdx !== m2.termIdx) continue;
          if (checkSlotOptionConflict(m1.opt, m2.opt, travelBufferMins).conflict) {
            conflictMatrix[m1.flatId * totalOpts + m2.flatId] = 1;
            conflictMatrix[m2.flatId * totalOpts + m1.flatId] = 1;
            m1.conflictDegree++;
            m2.conflictDegree++;
          }
        }
      }
    }
  }

  // Sort options within each course: non-penalized first, fewest conflicts, chronological term, earliest start
  compCourses.forEach(c => {
    c.totalDegree = c.opts.reduce((sum, o) => sum + o.conflictDegree, 0);
    c.opts.sort((a, b) => {
      if (a.penalty !== b.penalty) return a.penalty - b.penalty;
      if (a.conflictDegree !== b.conflictDegree) return a.conflictDegree - b.conflictDegree;
      if (a.termIdx !== b.termIdx) return a.termIdx - b.termIdx;
      if (a.opt.isAsync !== b.opt.isAsync) return a.opt.isAsync ? -1 : 1;
      return (a.opt.timedBlocks[0]?.start ?? 0) - (b.opt.timedBlocks[0]?.start ?? 0);
    });
  });

  // Order courses by MRV (fewest options first, highest conflict degree first)
  compCourses.sort((a, b) => {
    if (a.opts.length !== b.opts.length) return a.opts.length - b.opts.length;
    return b.totalDegree - a.totalDegree;
  });

  // Greedy Seed Solution
  const seedTermCounts = new Array(Math.max(1, numTerms)).fill(0);
  const seedChosen = [];
  const seedChoices = new Array(N).fill(null);
  let seedPenalty = 0;

  for (let i = 0; i < N; i++) {
    const opts = compCourses[i].opts;
    for (let k = 0; k < opts.length; k++) {
      const m = opts[k];
      if (seedTermCounts[m.termIdx] >= cap) continue;
      let ok = true;
      for (let p = 0; p < seedChosen.length; p++) {
        if (conflictMatrix[seedChosen[p].flatId * totalOpts + m.flatId]) {
          ok = false;
          break;
        }
      }
      if (ok) {
        seedChosen.push(m);
        seedChoices[i] = m;
        seedTermCounts[m.termIdx]++;
        seedPenalty += m.penalty;
        break;
      }
    }
  }

  let bestCount = seedChosen.length;
  let bestPenalty = seedPenalty;
  let bestChoices = seedChoices.slice();

  const hasPenaltyPref = Boolean(penalizedOptionKeys && penalizedOptionKeys.size > 0);
  const maxPossibleByTerms = cap === Infinity ? N : Math.min(N, cap * Math.max(1, numTerms));
  if (bestCount === maxPossibleByTerms && (!hasPenaltyPref || bestPenalty === 0)) {
    return bestChoices.map((m, idx) => m ? { course: compCourses[idx].course, option: m.opt } : null).filter(Boolean);
  }

  // Exact Branch-and-Bound DFS
  const termCounts = new Array(Math.max(1, numTerms)).fill(0);
  const currentChosen = [];
  const currentChoices = new Array(N).fill(null);
  let nodesVisited = 0;
  let hitLimit = false;

  function remainingCapSlots() {
    if (cap === Infinity) return N;
    let rem = 0;
    for (let t = 0; t < termCounts.length; t++) {
      if (termCounts[t] < cap) rem += (cap - termCounts[t]);
    }
    return rem;
  }

  function dfs(idx, chosenCount, currPenalty) {
    if (hitLimit) return;
    nodesVisited++;
    if (nodesVisited >= nodeLimit) {
      hitLimit = true;
      return;
    }

    if (idx === N) {
      if (chosenCount > bestCount || (chosenCount === bestCount && currPenalty < bestPenalty)) {
        bestCount = chosenCount;
        bestPenalty = currPenalty;
        bestChoices = currentChoices.slice();
      }
      return;
    }

    const remCourses = N - idx;
    const remCap = cap === Infinity ? remCourses : Math.min(remCourses, remainingCapSlots());
    const upper = chosenCount + remCap;

    if (hasPenaltyPref) {
      if (upper < bestCount) return;
      if (upper === bestCount && currPenalty >= bestPenalty) return;
    } else {
      if (upper <= bestCount) return;
    }

    const opts = compCourses[idx].opts;
    for (let k = 0; k < opts.length; k++) {
      const m = opts[k];
      if (termCounts[m.termIdx] >= cap) continue;
      let ok = true;
      for (let p = 0; p < currentChosen.length; p++) {
        if (conflictMatrix[currentChosen[p].flatId * totalOpts + m.flatId]) {
          ok = false;
          break;
        }
      }
      if (!ok) continue;

      termCounts[m.termIdx]++;
      currentChosen.push(m);
      currentChoices[idx] = m;
      dfs(idx + 1, chosenCount + 1, currPenalty + m.penalty);
      currentChoices[idx] = null;
      currentChosen.pop();
      termCounts[m.termIdx]--;

      if (hitLimit) return;
    }

    // Branch: skip course idx
    const skipUpper = chosenCount + (cap === Infinity ? (remCourses - 1) : Math.min(remCourses - 1, remainingCapSlots()));
    if (skipUpper > bestCount || (hasPenaltyPref && skipUpper === bestCount && currPenalty < bestPenalty)) {
      dfs(idx + 1, chosenCount, currPenalty);
    }
  }

  dfs(0, 0, 0);

  const result = [];
  for (let i = 0; i < N; i++) {
    if (bestChoices[i]) {
      result.push({
        course: compCourses[i].course,
        option: bestChoices[i].opt
      });
    }
  }
  return result;
}

/**
 * Formats minutes-gap label for sequential same-day chained courses.
 */
function formatChainGapLabel(gapMins) {
  if (gapMins <= 0) return 'Back-to-back (0m)';
  if (gapMins >= 60) {
    const hrs = Math.floor(gapMins / 60);
    const mins = gapMins % 60;
    return mins > 0 ? `${hrs}h ${mins}m break` : `${hrs}h break`;
  }
  return `${gapMins}m break`;
}

/**
 * Builds rich diagnostics, term-by-term weekly grids, day chains, and conflict explanations
 * for a single simulated student schedule pathway.
 */
function buildPathwayDetails(assignments, allCourseEntries, filteredTerms, simOptions, termToIdx) {
  const travelBufferMins = simOptions?.travelBufferMins ?? 30;
  const maxCoursesPerTerm = simOptions?.maxCoursesPerTerm ?? 0;
  const cap = maxCoursesPerTerm > 0 ? maxCoursesPerTerm : Infinity;

  const assignedMap = new Map();
  const termCounts = new Array(Math.max(1, filteredTerms.length)).fill(0);

  // Sort assigned courses chronologically by term, timed before async, earliest day/start, course code
  const sortedAssignments = [...assignments].sort((a, b) => {
    const tA = termToIdx.has(a.option.term) ? termToIdx.get(a.option.term) : 0;
    const tB = termToIdx.has(b.option.term) ? termToIdx.get(b.option.term) : 0;
    if (tA !== tB) return tA - tB;
    if (a.option.isAsync !== b.option.isAsync) return a.option.isAsync ? 1 : -1;
    const dA = a.option.timedBlocks[0]?.day ?? 9;
    const dB = b.option.timedBlocks[0]?.day ?? 9;
    if (dA !== dB) return dA - dB;
    const sA = a.option.timedBlocks[0]?.start ?? 0;
    const sB = b.option.timedBlocks[0]?.start ?? 0;
    if (sA !== sB) return sA - sB;
    return a.course.localeCompare(b.course);
  });

  const assigned = sortedAssignments.map((a, idx) => {
    const tIdx = termToIdx.has(a.option.term) ? termToIdx.get(a.option.term) : 0;
    termCounts[tIdx] = (termCounts[tIdx] || 0) + 1;
    const item = {
      course: a.course,
      option: a.option,
      section: a.option.representativeSection,
      equivalentCount: a.option.sections.length,
      term: a.option.term,
      termIndex: tIdx,
      isAsync: a.option.isAsync,
      colorIdx: idx % 8
    };
    assignedMap.set(a.course, item);
    return item;
  });

  // Diagnose blocked courses (offered courses that couldn't be chained in this pathway)
  const blocked = [];
  allCourseEntries.forEach(entry => {
    if (assignedMap.has(entry.course)) return;

    if (!entry.options || entry.options.length === 0) {
      blocked.push({
        course: entry.course,
        options: entry.allOptions || [],
        conflictType: 'pathway_filter',
        conflictingCourses: [],
        blockReason: 'No sections offered matching this schedule profile (e.g., Daytime vs. Evening/Weekend).',
        suggestion: 'Switch to Max Core Path or adjust time-of-day flexibility.'
      });
      return;
    }

    let termCapBlockedOpt = null;
    let bestConflictChoice = null;

    entry.options.forEach(opt => {
      const tIdx = termToIdx.has(opt.term) ? termToIdx.get(opt.term) : 0;
      const sameTermAssigned = assigned.filter(a => a.term === opt.term);
      const conflicts = [];

      sameTermAssigned.forEach(a => {
        const res = checkSlotOptionConflict(opt, a.option, travelBufferMins);
        if (res.conflict) {
          conflicts.push({ assignedItem: a, detail: res });
        }
      });

      if (conflicts.length === 0 && termCounts[tIdx] >= cap) {
        if (!termCapBlockedOpt) termCapBlockedOpt = opt;
      } else if (conflicts.length > 0) {
        if (!bestConflictChoice || conflicts.length < bestConflictChoice.conflicts.length) {
          bestConflictChoice = { opt, conflicts };
        }
      }
    });

    if (termCapBlockedOpt) {
      blocked.push({
        course: entry.course,
        options: entry.options,
        conflictType: 'term_load_cap',
        conflictingCourses: [],
        blockReason: `Exceeds semester load cap (max ${cap} courses reached in ${termCapBlockedOpt.term}).`,
        suggestion: `Increase Max / Semester above ${cap} or include an additional semester in scope.`
      });
    } else if (bestConflictChoice) {
      const firstConf = bestConflictChoice.conflicts[0];
      const otherCourse = firstConf.assignedItem.course;
      const d = firstConf.detail;
      const dayShort = DAY_MAP[d.day]?.short || `Day ${d.day}`;
      const confCourseList = Array.from(new Set(bestConflictChoice.conflicts.map(c => c.assignedItem.course)));

      if (d.reason === 'campus_travel') {
        const locA = d.blockA.campus || 'Campus A';
        const locB = d.blockB.campus || 'Campus B';
        blocked.push({
          course: entry.course,
          options: entry.options,
          conflictType: 'campus_travel',
          conflictingCourses: confCourseList,
          blockReason: `Campus travel conflict on ${dayShort} (${bestConflictChoice.opt.term}): ${d.gapMins}m gap between ${locA} and ${locB} (${otherCourse}) is under ${travelBufferMins}m buffer.`,
          suggestion: `Offer ${entry.course} online, at ${locB}, or with at least a ${travelBufferMins}m gap.`
        });
      } else {
        const timeSpan = `${d.blockA.startTimeStr} – ${d.blockA.endTimeStr}`;
        blocked.push({
          course: entry.course,
          options: entry.options,
          conflictType: 'time_overlap',
          conflictingCourses: confCourseList,
          blockReason: `Overlaps on ${dayShort} ${timeSpan} (${bestConflictChoice.opt.term}) with ${confCourseList.join(', ')}.`,
          suggestion: `Add a section of ${entry.course} outside ${dayShort} ${timeSpan} or offer in another semester.`
        });
      }
    } else {
      blocked.push({
        course: entry.course,
        options: entry.options,
        conflictType: 'time_overlap',
        conflictingCourses: [],
        blockReason: 'No conflict-free slot available within current pathway constraints.',
        suggestion: 'Add an alternate section timeslot or expand semester scope.'
      });
    }
  });

  // Build term-by-term weekly timetable & chain flow
  const termSchedules = filteredTerms.map((term, termIndex) => {
    const termCourses = assigned.filter(a => a.term === term);
    const asyncCourses = termCourses.filter(a => a.isAsync);
    const timedCourses = termCourses.filter(a => !a.isAsync);

    const timedBlocks = [];
    timedCourses.forEach(item => {
      const weeksNum = parseFloat(item.section?.numberOfWeeks);
      const isShortSession = !isNaN(weeksNum) && weeksNum > 0 && weeksNum < 16;
      (item.option.timedBlocks || []).forEach(tb => {
        const sCompact = formatScheduleDate(tb.startDate, true);
        const eCompact = formatScheduleDate(tb.endDate, true);
        const dateCompactStr = (sCompact && eCompact) ? `${sCompact}–${eCompact}` : (sCompact || eCompact);
        timedBlocks.push({
          course: item.course,
          section: item.section,
          equivalentCount: item.equivalentCount,
          term,
          day: tb.day,
          start: tb.start,
          end: tb.end,
          startTimeStr: tb.startTimeStr,
          endTimeStr: tb.endTimeStr,
          startDate: tb.startDate || '',
          endDate: tb.endDate || '',
          startDateTs: tb.startDateTs ?? null,
          endDateTs: tb.endDateTs ?? null,
          dateCompactStr,
          isShortSession,
          campus: tb.campus,
          building: tb.building,
          room: tb.room,
          ftType: tb.ftType || item.option.ftType,
          isVirtual: tb.isVirtual,
          colorIdx: item.colorIdx,
          subCol: 0,
          subCols: 1
        });
      });
    });

    // Resolve side-by-side placement on same day (for sequential FT1+FT2 or short-term non-overlapping date courses)
    const dayChains = [];
    const activeDays = [1, 2, 3, 4, 5, 6, 7];

    activeDays.forEach(day => {
      const dayBlocks = timedBlocks
        .filter(b => b.day === day)
        .sort((a, b) => {
          if (a.start !== b.start) return a.start - b.start;
          if (a.startDateTs !== null && b.startDateTs !== null && a.startDateTs !== b.startDateTs) {
            return a.startDateTs - b.startDateTs;
          }
          const ftA = a.ftType === 'FT1' ? 0 : (a.ftType === 'FT2' ? 1 : 2);
          const ftB = b.ftType === 'FT1' ? 0 : (b.ftType === 'FT2' ? 1 : 2);
          return ftA - ftB;
        });

      if (dayBlocks.length === 0) return;

      // Assign side-by-side sub-columns for non-overlapping-date time-of-day overlaps
      const cols = [];
      dayBlocks.forEach(blk => {
        let placed = -1;
        for (let c = 0; c < cols.length; c++) {
          const last = cols[c][cols[c].length - 1];
          if (blk.start >= last.end) {
            cols[c].push(blk);
            placed = c;
            break;
          }
        }
        if (placed === -1) {
          cols.push([blk]);
          placed = cols.length - 1;
        }
        blk.subCol = placed;
      });
      if (cols.length > 1) {
        dayBlocks.forEach(blk => {
          const overlapsAny = dayBlocks.some(other => other !== blk && blk.start < other.end && other.start < blk.end);
          blk.subCols = overlapsAny ? cols.length : 1;
          if (!overlapsAny) blk.subCol = 0;
        });
      }

      const chainItems = dayBlocks.map((blk, idx) => {
        const next = dayBlocks[idx + 1] || null;
        let connector = null;
        if (next) {
          const isFtSeq = ((blk.ftType === 'FT1' && next.ftType === 'FT2') || (blk.ftType === 'FT2' && next.ftType === 'FT1')) && next.start < blk.end;
          const hasNonOverlappingDates = blk.endDateTs !== null && next.startDateTs !== null &&
            (blk.endDateTs < next.startDateTs || next.endDateTs < blk.startDateTs);
          if (isFtSeq || (hasNonOverlappingDates && next.start < blk.end)) {
            connector = { type: 'ft_seq', label: isFtSeq ? '⚡ Sequential 8-Wk Chain' : '📅 Sequential Dates' };
          } else {
            const gap = Math.max(0, next.start - blk.end);
            connector = {
              type: gap === 0 ? 'tight' : 'gap',
              label: formatChainGapLabel(gap)
            };
          }
        }
        return {
          ...blk,
          connector
        };
      });

      dayChains.push({
        day,
        dayName: DAY_MAP[day]?.name || `Day ${day}`,
        dayShort: DAY_MAP[day]?.short || `D${day}`,
        items: chainItems
      });
    });

    // Identify Fast-Track sequential pairs chained within this term
    const ft1List = timedCourses.filter(c => c.option.ftType === 'FT1');
    const ft2List = timedCourses.filter(c => c.option.ftType === 'FT2');
    const fastTrackChains = [];
    if (ft1List.length > 0 && ft2List.length > 0) {
      ft1List.forEach((c1, i) => {
        const c2 = ft2List[i] || ft2List[0];
        if (c2) {
          fastTrackChains.push({
            ft1Course: c1.course,
            ft2Course: c2.course
          });
        }
      });
    }

    let minHour = 8;
    let maxHour = 18;
    if (timedBlocks.length > 0) {
      const earliest = Math.min(...timedBlocks.map(b => b.start));
      const latest = Math.max(...timedBlocks.map(b => b.end));
      minHour = Math.max(6, Math.floor(earliest / 60));
      maxHour = Math.min(23, Math.ceil(latest / 60));
      if (maxHour < minHour + 2) maxHour = Math.min(23, minHour + 2);
    }

    return {
      term,
      termIndex,
      courses: termCourses,
      timedCoursesCount: timedCourses.length,
      asyncCourses,
      timedBlocks,
      dayChains,
      fastTrackChains,
      minHour,
      maxHour
    };
  });

  return {
    chainableCount: assigned.length,
    assigned,
    blocked,
    termSchedules
  };
}

/**
 * Solves for the maximum conflict-free chainable course set for a single student across filteredTerms.
 */
function solveStudentSchedule(courseSlotEntries, filteredTerms, simOptions = {}) {
  const termsList = (filteredTerms && filteredTerms.length > 0) ? filteredTerms : ['Current Term'];
  const termToIdx = new Map();
  termsList.forEach((t, idx) => termToIdx.set(t, idx));

  const travelBufferMins = simOptions.travelBufferMins ?? 30;
  const maxCoursesPerTerm = simOptions.maxCoursesPerTerm ?? 0;
  const cap = maxCoursesPerTerm > 0 ? maxCoursesPerTerm : Infinity;
  const nodeLimit = simOptions.nodeLimit ?? 3000;
  const penalizedOptionKeys = simOptions.penalizedOptionKeys || null;
  const includeDetails = Boolean(simOptions.includeDetails);

  const validEntries = (courseSlotEntries || []).filter(e => e.options && e.options.length > 0);
  let assignments = [];

  if (validEntries.length > 0) {
    if (cap === Infinity) {
      const fixedAssignments = [];
      const termCounts = new Array(Math.max(1, termsList.length)).fill(0);
      const remainingTimed = [];

      // 1. Pre-assign courses with an online asynchronous option (always conflict-free when uncapped)
      validEntries.forEach(entry => {
        const asyncOpts = entry.options.filter(o => o.isAsync);
        if (asyncOpts.length > 0) {
          asyncOpts.sort((a, b) => {
            const pA = (penalizedOptionKeys && penalizedOptionKeys.has(a.optionKey)) ? 1 : 0;
            const pB = (penalizedOptionKeys && penalizedOptionKeys.has(b.optionKey)) ? 1 : 0;
            if (pA !== pB) return pA - pB;
            const idxA = termToIdx.has(a.term) ? termToIdx.get(a.term) : 0;
            const idxB = termToIdx.has(b.term) ? termToIdx.get(b.term) : 0;
            if (termCounts[idxA] !== termCounts[idxB]) return termCounts[idxA] - termCounts[idxB];
            return idxA - idxB;
          });
          const chosen = asyncOpts[0];
          const chosenTermIdx = termToIdx.has(chosen.term) ? termToIdx.get(chosen.term) : 0;
          termCounts[chosenTermIdx]++;
          fixedAssignments.push({ course: entry.course, option: chosen });
        } else {
          remainingTimed.push(entry);
        }
      });

      // 2. Pre-assign timed courses that have at least one option conflict-free against ALL other timed courses
      const coreTimed = [];
      remainingTimed.forEach((entry, i) => {
        let safeOptions = [];
        for (let k = 0; k < entry.options.length; k++) {
          const opt = entry.options[k];
          let hasAnyConflict = false;
          for (let j = 0; j < remainingTimed.length; j++) {
            if (i === j) continue;
            const otherOpts = remainingTimed[j].options;
            for (let m = 0; m < otherOpts.length; m++) {
              if (opt.term === otherOpts[m].term && checkSlotOptionConflict(opt, otherOpts[m], travelBufferMins).conflict) {
                hasAnyConflict = true;
                break;
              }
            }
            if (hasAnyConflict) break;
          }
          if (!hasAnyConflict) safeOptions.push(opt);
        }

        if (safeOptions.length > 0) {
          safeOptions.sort((a, b) => {
            const pA = (penalizedOptionKeys && penalizedOptionKeys.has(a.optionKey)) ? 1 : 0;
            const pB = (penalizedOptionKeys && penalizedOptionKeys.has(b.optionKey)) ? 1 : 0;
            if (pA !== pB) return pA - pB;
            const idxA = termToIdx.has(a.term) ? termToIdx.get(a.term) : 0;
            const idxB = termToIdx.has(b.term) ? termToIdx.get(b.term) : 0;
            return idxA - idxB;
          });
          fixedAssignments.push({ course: entry.course, option: safeOptions[0] });
        } else {
          coreTimed.push(entry);
        }
      });

      // 3. Decompose remaining core courses into connected conflict components
      const coreLen = coreTimed.length;
      const visited = new Uint8Array(coreLen);
      const adj = Array.from({ length: coreLen }, () => []);

      for (let i = 0; i < coreLen; i++) {
        for (let j = i + 1; j < coreLen; j++) {
          let edge = false;
          const oA = coreTimed[i].options;
          const oB = coreTimed[j].options;
          for (let x = 0; x < oA.length && !edge; x++) {
            for (let y = 0; y < oB.length; y++) {
              if (oA[x].term === oB[y].term && checkSlotOptionConflict(oA[x], oB[y], travelBufferMins).conflict) {
                edge = true;
                break;
              }
            }
          }
          if (edge) {
            adj[i].push(j);
            adj[j].push(i);
          }
        }
      }

      const compAssignments = [];
      for (let i = 0; i < coreLen; i++) {
        if (visited[i]) continue;
        const queue = [i];
        visited[i] = 1;
        const compEntries = [];
        while (queue.length > 0) {
          const u = queue.shift();
          compEntries.push(coreTimed[u]);
          adj[u].forEach(v => {
            if (!visited[v]) {
              visited[v] = 1;
              queue.push(v);
            }
          });
        }

        if (compEntries.length === 1) {
          const singleEntry = compEntries[0];
          const sorted = [...singleEntry.options].sort((a, b) => {
            const pA = (penalizedOptionKeys && penalizedOptionKeys.has(a.optionKey)) ? 1 : 0;
            const pB = (penalizedOptionKeys && penalizedOptionKeys.has(b.optionKey)) ? 1 : 0;
            return pA - pB;
          });
          compAssignments.push({ course: singleEntry.course, option: sorted[0] });
        } else {
          const solved = solveScheduleComponent(compEntries, Infinity, nodeLimit, penalizedOptionKeys, travelBufferMins, termToIdx, termsList.length);
          solved.forEach(s => compAssignments.push(s));
        }
      }

      assignments = [...fixedAssignments, ...compAssignments];
    } else {
      // Term-capped mode couples courses across terms
      assignments = solveScheduleComponent(validEntries, cap, nodeLimit, penalizedOptionKeys, travelBufferMins, termToIdx, termsList.length);
    }
  }

  if (!includeDetails) {
    return { chainableCount: assignments.length };
  }

  return buildPathwayDetails(assignments, courseSlotEntries, termsList, simOptions, termToIdx);
}

/**
 * Identifies clusters of 2+ required courses whose only offered sections collide with one another,
 * creating structural schedule bottlenecks where at most 1 course in the group can be completed.
 */
function computeConflictBottleneckClusters(courseEntries, travelBufferMins) {
  const n = courseEntries.length;
  if (n < 2) return [];

  const mutualConflictAdj = Array.from({ length: n }, () => []);
  const pairInfo = new Map();

  for (let i = 0; i < n; i++) {
    const optsA = courseEntries[i].options || [];
    if (optsA.length === 0) continue;
    for (let j = i + 1; j < n; j++) {
      const optsB = courseEntries[j].options || [];
      if (optsB.length === 0) continue;

      let allConflict = true;
      let sampleConflict = null;
      for (let x = 0; x < optsA.length && allConflict; x++) {
        for (let y = 0; y < optsB.length; y++) {
          const res = checkSlotOptionConflict(optsA[x], optsB[y], travelBufferMins);
          if (!res.conflict) {
            allConflict = false;
            break;
          }
          if (!sampleConflict) {
            sampleConflict = { res, term: optsA[x].term };
          }
        }
      }

      if (allConflict && sampleConflict) {
        mutualConflictAdj[i].push(j);
        mutualConflictAdj[j].push(i);
        pairInfo.set(`${i}:${j}`, sampleConflict);
      }
    }
  }

  const visited = new Uint8Array(n);
  const clusters = [];

  for (let i = 0; i < n; i++) {
    if (visited[i] || mutualConflictAdj[i].length === 0) continue;
    const queue = [i];
    visited[i] = 1;
    const idxs = [];
    while (queue.length > 0) {
      const u = queue.shift();
      idxs.push(u);
      mutualConflictAdj[u].forEach(v => {
        if (!visited[v]) {
          visited[v] = 1;
          queue.push(v);
        }
      });
    }

    if (idxs.length >= 2) {
      let isClique = true;
      for (let a = 0; a < idxs.length && isClique; a++) {
        for (let b = a + 1; b < idxs.length; b++) {
          if (!mutualConflictAdj[idxs[a]].includes(idxs[b])) {
            isClique = false;
            break;
          }
        }
      }

      const firstPair = pairInfo.get(`${Math.min(idxs[0], idxs[1])}:${Math.max(idxs[0], idxs[1])}`);
      const d = firstPair?.res;
      const termStr = firstPair?.term || '';
      const dayShort = d ? (DAY_MAP[d.day]?.short || `Day ${d.day}`) : '';
      let windowLabel = termStr;
      if (d && d.blockA && d.blockB) {
        if (d.reason === 'campus_travel') {
          windowLabel = `${dayShort} • ${d.blockA.campus} ↔ ${d.blockB.campus} (<${travelBufferMins}m gap)${termStr ? ` (${termStr})` : ''}`;
        } else {
          const overlapStart = Math.max(d.blockA.start, d.blockB.start);
          const overlapEnd = Math.min(d.blockA.end, d.blockB.end);
          windowLabel = `${dayShort} ${formatMinutesToAmPm(overlapStart)} – ${formatMinutesToAmPm(overlapEnd)}${termStr ? ` (${termStr})` : ''}`;
        }
      }

      clusters.push({
        courses: idxs.map(k => courseEntries[k].course).sort(),
        windowLabel,
        isClique,
        reason: d?.reason || 'time_overlap'
      });
    }
  }

  return clusters;
}

/**
 * Generates candidate student pathways (Max Core, Daytime, Evening/Weekend, Alternate Track)
 * for a single program.
 */
function generateProgramPathways(scheduledCourses, filteredTerms, simOptions, normalizedSectionMap) {
  const baseEntries = scheduledCourses.map(item => {
    const options = buildCourseSlotOptions(item.course, item.sections, normalizedSectionMap);
    return {
      course: item.course,
      options,
      allOptions: options
    };
  });

  const optimal = solveStudentSchedule(baseEntries, filteredTerms, {
    ...simOptions,
    nodeLimit: 25000,
    includeDetails: true
  });

  const daytimeEntries = baseEntries.map(e => ({
    course: e.course,
    options: e.options.filter(o => !o.isEvening || o.isAsync),
    allOptions: e.allOptions
  }));
  const daytime = solveStudentSchedule(daytimeEntries, filteredTerms, {
    ...simOptions,
    nodeLimit: 15000,
    includeDetails: true
  });

  const eveningEntries = baseEntries.map(e => ({
    course: e.course,
    options: e.options.filter(o => o.isEvening || o.isAsync),
    allOptions: e.allOptions
  }));
  const evening = solveStudentSchedule(eveningEntries, filteredTerms, {
    ...simOptions,
    nodeLimit: 15000,
    includeDetails: true
  });

  const pathways = {
    optimal: { key: 'optimal', label: 'Max Core Path', icon: '🏆', ...optimal },
    daytime: { key: 'daytime', label: 'Daytime Block', icon: '☀️', ...daytime },
    evening: { key: 'evening', label: 'Evening / Weekend', icon: '🌙', ...evening }
  };

  // Generate Alternate Track if distinct non-overlapping slot choices exist
  if (optimal.assigned && optimal.assigned.length > 0) {
    const optOptionKeys = new Set(optimal.assigned.map(a => a.option.optionKey));
    const altResult = solveStudentSchedule(baseEntries, filteredTerms, {
      ...simOptions,
      nodeLimit: 15000,
      penalizedOptionKeys: optOptionKeys,
      includeDetails: true
    });

    const altOptionKeys = new Set((altResult.assigned || []).map(a => a.option.optionKey));
    let diffCount = 0;
    altOptionKeys.forEach(k => {
      if (!optOptionKeys.has(k)) diffCount++;
    });

    if (diffCount > 0 && altResult.chainableCount > 0 && altResult.chainableCount >= Math.ceil(optimal.chainableCount * 0.5)) {
      pathways.alternate = { key: 'alternate', label: 'Alternate Track', icon: '🔀', ...altResult };
    }
  }

  const conflictClusters = computeConflictBottleneckClusters(baseEntries, simOptions?.travelBufferMins ?? 30);

  return {
    pathways,
    conflictClusters
  };
}

/**
 * Memoized retrieval of Program Coverage & Simulation analysis so applyFiltersAndRender()
 * and renderProgramCoverageDashboard() never compute the catalog simulation twice.
 */
function getOrComputeProgramCoverageAnalysis(programId) {
  const { allTerms, activeTerms, scopeSections, extraFiltersKey } = getProgramCoverageScopeTermsAndSections();
  const simOptions = {
    travelBufferMins: Number(appState.programCoverageTravelBuffer ?? 30),
    maxCoursesPerTerm: Number(appState.programCoverageMaxPerTerm ?? 0)
  };

  const cacheKey = [
    programId || '',
    appState.filters.location || '',
    activeTerms.join('|'),
    extraFiltersKey,
    simOptions.maxCoursesPerTerm,
    simOptions.travelBufferMins,
    appState.programs.size
  ].join('::');

  const prev = appState.currentProgramCoverageAnalysis;
  if (prev && prev._cacheKey === cacheKey && prev._sectionsRef === appState.sections) {
    return prev;
  }

  const analysis = analyzeProgramCoverage(
    programId,
    appState.filters.location,
    scopeSections,
    activeTerms,
    simOptions,
    allTerms
  );
  analysis._cacheKey = cacheKey;
  analysis._sectionsRef = appState.sections;
  appState.currentProgramCoverageAnalysis = analysis;
  return analysis;
}

/**
 * Analyzes program core course offerings AND simulated single-student schedule completability
 * across the active location and semester scope.
 */
function analyzeProgramCoverage(programId, location, scopeSections, activeTermsOverride = null, simOptionsOverride = null, allTermsOverride = null) {
  const allSections = scopeSections || appState.sections || [];
  const locFilter = (location || '').trim().toLowerCase();
  const isDistrictWide = !locFilter || locFilter === 'all' || locFilter.includes('all');
  const locationLabel = isDistrictWide ? 'District-Wide' : location;

  const activeTerms = (activeTermsOverride && activeTermsOverride.length > 0)
    ? activeTermsOverride
    : sortTerms(Array.from(new Set(allSections.map(s => s.term).filter(Boolean))));
  const effectiveTerms = activeTerms.length > 0 ? activeTerms : ['Current Term'];

  const allAvailableTerms = (allTermsOverride && allTermsOverride.length > 0)
    ? allTermsOverride
    : sortTerms(Array.from(new Set((appState.sections || []).map(s => s.term).filter(Boolean))));

  const simOptions = {
    travelBufferMins: simOptionsOverride?.travelBufferMins ?? Number(appState.programCoverageTravelBuffer ?? 30),
    maxCoursesPerTerm: simOptionsOverride?.maxCoursesPerTerm ?? Number(appState.programCoverageMaxPerTerm ?? 0)
  };

  // Filter sections by location if specified
  const campusSections = !isDistrictWide
    ? allSections.filter(sec => {
        if (!sec.location) return false;
        const secLoc = sec.location.toLowerCase();
        return secLoc === locFilter || secLoc.includes(locFilter.replace(' campus', ''));
      })
    : allSections;

  // Build course-to-sections map and pre-normalize sections once
  const campusCourseSecMap = new Map();
  const normalizedSectionMap = new Map();
  campusSections.forEach(sec => {
    normalizedSectionMap.set(sec.sectionUniqueId, normalizeSectionForSimulation(sec));
    const c = (sec.course || '').trim().toUpperCase();
    if (!c) return;
    if (!campusCourseSecMap.has(c)) {
      campusCourseSecMap.set(c, []);
    }
    campusCourseSecMap.get(c).push(sec);
  });

  // Build district-wide course-to-sections map (to show other campus offerings for unoffered courses)
  const districtCourseSecMap = new Map();
  allSections.forEach(sec => {
    const c = (sec.course || '').trim().toUpperCase();
    if (!c) return;
    if (!districtCourseSecMap.has(c)) {
      districtCourseSecMap.set(c, []);
    }
    districtCourseSecMap.get(c).push(sec);
  });

  // Lazily memoize SlotOptions per normalized program course requirement across all programs
  const courseSlotOptionsCache = new Map();
  function getCachedSlotOptionsForCourse(courseReq) {
    const key = String(courseReq || '').trim().toUpperCase();
    if (courseSlotOptionsCache.has(key)) return courseSlotOptionsCache.get(key);
    const secs = getMatchingScheduledSectionsForProgramCourse(key, campusCourseSecMap);
    const opts = secs.length > 0 ? buildCourseSlotOptions(key, secs, normalizedSectionMap) : [];
    courseSlotOptionsCache.set(key, opts);
    return opts;
  }

  // Single program deep dive if programId is provided and exists
  let singleAnalysis = null;
  const prog = appState.programs.get(programId);
  if (prog) {
    const reqCourses = Array.from(prog.courses || []).sort();
    const scheduledCourses = [];
    const missingCourses = [];

    reqCourses.forEach(crse => {
      const secs = getMatchingScheduledSectionsForProgramCourse(crse, campusCourseSecMap);
      const otherSecs = getMatchingScheduledSectionsForProgramCourse(crse, districtCourseSecMap);
      const otherCampusOfferings = [];

      if (!isDistrictWide && otherSecs.length > 0) {
        const locMap = new Map();
        otherSecs.forEach(s => {
          const sLoc = (s.location || '').toLowerCase();
          const isCurrentCampus = sLoc === locFilter || sLoc.includes(locFilter.replace(' campus', ''));
          if (!isCurrentCampus) {
            const l = s.location || 'Other';
            locMap.set(l, (locMap.get(l) || 0) + 1);
          }
        });
        locMap.forEach((cnt, l) => {
          otherCampusOfferings.push({ location: l, count: cnt });
        });
      }

      let totalAct = 0;
      let totalCap = 0;
      const modalities = new Set();
      const rooms = new Set();
      secs.forEach(s => {
        totalAct += (s.activeStudents || 0);
        totalCap += (s.capacity || 0);
        if (s.modality) modalities.add(s.modality);
        (s.scheduleBlocks || []).forEach(b => {
          if (b.room && b.building) rooms.add(`${b.building} ${b.room}`);
        });
      });

      const auditItem = {
        course: crse,
        isScheduled: secs.length > 0,
        sections: secs,
        sectionCount: secs.length,
        otherOfferings: otherCampusOfferings,
        activeStudents: totalAct,
        capacity: totalCap,
        fillRate: totalCap > 0 ? (totalAct / totalCap) : 0,
        modalities: Array.from(modalities),
        rooms: Array.from(rooms),
        isChainedInOptimal: false,
        optimalBlockReason: ''
      };

      if (secs.length > 0) {
        scheduledCourses.push(auditItem);
      } else {
        missingCourses.push(auditItem);
      }
    });

    const totalRequired = reqCourses.length;
    const scheduledCount = scheduledCourses.length;
    const missingCount = missingCourses.length;
    const offeringRate = totalRequired > 0 ? Math.round((scheduledCount / totalRequired) * 100) : 0;

    let offeringStatusTier = 'incomplete';
    let offeringStatusLabel = '';
    if (isDistrictWide) {
      if (offeringRate === 100) {
        offeringStatusTier = 'completable';
        offeringStatusLabel = '100% Core Offered (District-Wide)';
      } else if (offeringRate >= 75) {
        offeringStatusTier = 'near';
        offeringStatusLabel = `High Core Offering (${scheduledCount}/${totalRequired} Offered)`;
      } else if (offeringRate >= 50) {
        offeringStatusTier = 'partial';
        offeringStatusLabel = `Partial Core Offering (${scheduledCount}/${totalRequired} Offered)`;
      } else {
        offeringStatusTier = 'incomplete';
        offeringStatusLabel = `Low Core Offering (${missingCount} Unoffered)`;
      }
    } else {
      if (offeringRate === 100) {
        offeringStatusTier = 'completable';
        offeringStatusLabel = `100% Core Offered at ${locationLabel}`;
      } else if (offeringRate >= 75) {
        offeringStatusTier = 'near';
        offeringStatusLabel = `High Core Offering at ${locationLabel} (${scheduledCount}/${totalRequired})`;
      } else if (offeringRate >= 50) {
        offeringStatusTier = 'partial';
        offeringStatusLabel = `Partial Core Offering at ${locationLabel} (${scheduledCount}/${totalRequired})`;
      } else {
        offeringStatusTier = 'incomplete';
        offeringStatusLabel = `Low Core Offering at ${locationLabel} (${missingCount} Unoffered)`;
      }
    }

    // Run Student Schedule Simulation & Pathway Chainability
    const simResult = generateProgramPathways(scheduledCourses, effectiveTerms, simOptions, normalizedSectionMap);
    const optimalPath = simResult.pathways.optimal;
    const chainableCount = optimalPath.chainableCount;
    const completableRate = totalRequired > 0 ? Math.round((chainableCount / totalRequired) * 100) : 0;
    const overlapBlockedCount = Math.max(0, scheduledCount - chainableCount);
    const overlapLossPct = Math.max(0, offeringRate - completableRate);

    const optimalAssignedSet = new Set((optimalPath.assigned || []).map(a => a.course));
    const optimalBlockedMap = new Map((optimalPath.blocked || []).map(b => [b.course, b]));
    scheduledCourses.forEach(item => {
      item.isChainedInOptimal = optimalAssignedSet.has(item.course);
      const blk = optimalBlockedMap.get(item.course);
      item.optimalBlockReason = blk ? blk.blockReason : '';
    });

    let completableTier = 'incomplete';
    let completableStatusLabel = '';
    const termCount = effectiveTerms.length;
    const termWord = `${termCount} Term${termCount > 1 ? 's' : ''}`;

    if (completableRate === 100) {
      completableTier = 'completable';
      completableStatusLabel = `100% Student Completable (${termWord})`;
    } else if (offeringRate === 100 && completableRate < 100) {
      completableTier = completableRate >= 75 ? 'near' : (completableRate >= 50 ? 'partial' : 'incomplete');
      completableStatusLabel = `Conflict-Limited (${chainableCount}/${totalRequired} Chainable)`;
    } else if (completableRate >= 75) {
      completableTier = 'near';
      completableStatusLabel = `Near Completable (${chainableCount}/${totalRequired} Chainable)`;
    } else if (completableRate >= 50) {
      completableTier = 'partial';
      completableStatusLabel = `Partially Completable (${chainableCount}/${totalRequired} Chainable)`;
    } else {
      completableTier = 'incomplete';
      completableStatusLabel = `Low Completability (${chainableCount}/${totalRequired} Chainable)`;
    }

    const simulation = {
      chainableCount,
      completableRate,
      overlapBlockedCount,
      overlapLossPct,
      completableTier,
      completableStatusLabel,
      pathways: simResult.pathways,
      conflictClusters: simResult.conflictClusters,
      activeTerms: effectiveTerms,
      simOptions
    };

    // General Education Breadth Analysis for Associate Degrees
    let geAudit = null;
    if (prog.isAssociate) {
      const calGetcAreas = GE_STANDARD_AREAS['CALGETC'] || [];
      const auditedGeAreas = [];
      let coveredGeCount = 0;

      calGetcAreas.forEach(areaDef => {
        const areaCode = areaDef.code;
        const matchTargets = areaDef.matchAreas || [areaCode];
        const matchingSecs = campusSections.filter(sec => {
          if (sec.geAssociations && sec.geAssociations.some(p => p.pattern === 'CALGETC' && matchTargets.includes(p.area))) return true;
          if (sec.gePatternAreaMap && sec.gePatternAreaMap['CALGETC'] && matchTargets.some(t => sec.gePatternAreaMap['CALGETC'].has(t))) return true;
          if (sec.generalEdArea && matchTargets.some(t => sec.generalEdArea.includes(t))) return true;
          return false;
        });

        const uniqueCourses = Array.from(new Set(matchingSecs.map(s => s.course))).sort();
        const isCovered = matchingSecs.length > 0;
        if (isCovered) coveredGeCount++;

        auditedGeAreas.push({
          code: areaCode,
          name: areaDef.name,
          desc: areaDef.desc,
          isCovered: isCovered,
          sections: matchingSecs,
          sectionCount: matchingSecs.length,
          courses: uniqueCourses
        });
      });

      // Cal-GETC Area 3A & 3B Mutual Exclusivity Check for Associate Degrees
      const area3A = auditedGeAreas.find(a => a.code === '3A');
      const area3B = auditedGeAreas.find(a => a.code === '3B');
      if (area3A && area3B && area3A.courses.length > 0 && area3B.courses.length > 0) {
        const union3 = new Set([...area3A.courses, ...area3B.courses]);
        if (union3.size < 2) {
          const sharedCourse = Array.from(union3)[0] || 'Scheduled course';
          area3B.isCovered = false;
          area3B.unfulfilledByConflict = true;
          area3B.sharedCourse = sharedCourse;
          area3B.conflictReason = `Dual-Area Overlap Conflict: ${sharedCourse} is the only course scheduled across both Area 3A and Area 3B in this scope. Students cannot use ${sharedCourse} for both requirements. At least one additional distinct course must be offered in Area 3B or Area 3A for full coverage.`;
          area3A.sharedCourseNote = `Note: ${sharedCourse} cannot also be used to satisfy Area 3B.`;
          coveredGeCount = Math.max(0, coveredGeCount - 1);
        }
      }

      const totalGeAreas = auditedGeAreas.length;
      const geCompleteness = totalGeAreas > 0 ? Math.round((coveredGeCount / totalGeAreas) * 100) : 0;

      geAudit = {
        areas: auditedGeAreas,
        coveredCount: coveredGeCount,
        totalAreas: totalGeAreas,
        completeness: geCompleteness
      };
    }

    singleAnalysis = {
      program: prog,
      requiredCourses: reqCourses,
      scheduledCourses: scheduledCourses,
      missingCourses: missingCourses,
      totalRequired: totalRequired,
      scheduledCount: scheduledCount,
      missingCount: missingCount,
      offeringRate: offeringRate,
      completeness: offeringRate,
      statusTier: offeringStatusTier,
      offeringStatusTier: offeringStatusTier,
      statusLabel: offeringStatusLabel,
      offeringStatusLabel: offeringStatusLabel,
      simulation: simulation,
      geAudit: geAudit,
      campusSectionsCount: campusSections.length,
      locationLabel: locationLabel,
      isDistrictWide: isDistrictWide
    };
  }

  // Multi-program Catalog Matrix Analysis (Offering Rate + Simulated Student Completability)
  const catalogList = [];
  appState.programs.forEach(p => {
    const reqs = Array.from(p.courses || []);
    let sched = 0;
    const courseEntries = [];

    reqs.forEach(c => {
      const opts = getCachedSlotOptionsForCourse(c);
      if (opts.length > 0) {
        sched++;
        courseEntries.push({ course: c, options: opts });
      }
    });

    const tot = reqs.length;
    const miss = Math.max(0, tot - sched);
    const offeringRate = tot > 0 ? Math.round((sched / tot) * 100) : 0;

    let offeringTier = 'incomplete';
    if (offeringRate === 100) offeringTier = 'completable';
    else if (offeringRate >= 75) offeringTier = 'near';
    else if (offeringRate >= 50) offeringTier = 'partial';

    const simFast = solveStudentSchedule(courseEntries, effectiveTerms, {
      ...simOptions,
      nodeLimit: 3000,
      includeDetails: false
    });
    const chainableCourses = simFast.chainableCount;
    const overlapBlockedCourses = Math.max(0, sched - chainableCourses);
    const completableRate = tot > 0 ? Math.round((chainableCourses / tot) * 100) : 0;
    const overlapLossPct = Math.max(0, offeringRate - completableRate);

    let completableTier = 'incomplete';
    if (completableRate === 100) completableTier = 'completable';
    else if (completableRate >= 75) completableTier = 'near';
    else if (completableRate >= 50) completableTier = 'partial';

    catalogList.push({
      id: p.id,
      code: p.code,
      title: p.title,
      isAssociate: p.isAssociate,
      totalCourses: tot,
      scheduledCourses: sched,
      offeredCourses: sched,
      missingCourses: miss,
      unofferedCourses: miss,
      offeringRate: offeringRate,
      completeness: offeringRate,
      offeringTier: offeringTier,
      statusTier: offeringTier,
      chainableCourses: chainableCourses,
      overlapBlockedCourses: overlapBlockedCourses,
      completableRate: completableRate,
      completableTier: completableTier,
      overlapLossPct: overlapLossPct,
      isConflictLimited: sched > chainableCourses
    });
  });

  // Default sort by offeringRate descending, then completableRate descending, then title
  catalogList.sort((a, b) => {
    if (b.offeringRate !== a.offeringRate) return b.offeringRate - a.offeringRate;
    if (b.completableRate !== a.completableRate) return b.completableRate - a.completableRate;
    return a.title.localeCompare(b.title);
  });

  return {
    single: singleAnalysis,
    catalog: catalogList,
    location: locationLabel,
    isDistrictWide: isDistrictWide,
    campusSectionsCount: campusSections.length,
    activeTerms: effectiveTerms,
    allTerms: allAvailableTerms,
    simOptions: simOptions
  };
}

/**
 * Renders the Program Core Offerings & Student Schedule Completability Audit Dashboard.
 */
function renderProgramCoverageDashboard() {
  const container = document.getElementById('program-coverage-container');
  if (!container) return;
  container.innerHTML = '';

  // Determine active program - prioritize checked programs from sidebar filter
  let activeProgId = '';
  if (appState.filters.program.size > 0) {
    if (appState.programCoverageSelectedProgram && appState.filters.program.has(appState.programCoverageSelectedProgram)) {
      activeProgId = appState.programCoverageSelectedProgram;
    } else {
      activeProgId = Array.from(appState.filters.program)[appState.filters.program.size - 1];
      appState.programCoverageSelectedProgram = activeProgId;
    }
  } else {
    activeProgId = appState.programCoverageSelectedProgram;
  }

  if (!activeProgId && appState.programs.size > 0) {
    const busProg = 'S078 - Business Administration 2.0 for Transfer AS-T';
    activeProgId = appState.programs.has(busProg) ? busProg : Array.from(appState.programs.keys())[0];
    appState.programCoverageSelectedProgram = activeProgId;
  }

  const analysis = getOrComputeProgramCoverageAnalysis(activeProgId);
  const single = analysis.single;
  const locationLabel = analysis.location;
  const isCatalogMode = Boolean(appState.programCoverageCatalogView);
  const activeTerms = analysis.activeTerms || [];
  const allTerms = analysis.allTerms || [];
  const termCount = activeTerms.length || 1;
  const termSummaryText = `${termCount} Semester${termCount > 1 ? 's' : ''}: ${activeTerms.join(', ')}`;

  // 1. HEADER ROW
  const headerRow = document.createElement('div');
  headerRow.className = 'prog-coverage-header';

  headerRow.innerHTML = `
    <div class="prog-coverage-title">
      <h3>
        <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#990000" stroke-width="2.2">
          <path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"/>
          <path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"/>
        </svg>
        Program Core Offerings &amp; Student Completability: <span>${escapeHtml(locationLabel)}</span>
        <span class="prog-term-badge">${escapeHtml(termSummaryText)}</span>
      </h3>
      <p>Measure <strong>Core Course Offerings</strong> separately from <strong>Simulated Student Completability</strong> (maximum conflict-free chainable courses a single student can complete in the filtered semester${termCount > 1 ? 's' : ''}).</p>
    </div>
  `;
  container.appendChild(headerRow);

  // 2. ACTIVE PROGRAM BAR, SEMESTER SCOPE PILLS & CATALOG TOGGLE
  const searchBar = document.createElement('div');
  searchBar.className = 'prog-controls-bar';

  const totalProgramsCount = appState.programs.size > 0 ? appState.programs.size : 202;
  const activeTermSet = new Set(activeTerms);
  const allTermsSelected = allTerms.length > 0 && allTerms.every(t => activeTermSet.has(t));

  let termPillsHtml = '';
  if (allTerms.length > 1) {
    termPillsHtml = `
      <div class="prog-term-scope-group" title="Select which semesters are included in the single-student schedule simulation">
        <span class="prog-term-scope-label">Semesters in Scope:</span>
        <div class="prog-term-pills">
          <button type="button" class="prog-term-pill ${allTermsSelected ? 'active' : ''}" data-term-action="all">
            All (${allTerms.length})
          </button>
          ${allTerms.map(t => `
            <button type="button" class="prog-term-pill ${activeTermSet.has(t) ? 'active' : ''}" data-term-val="${escapeHtml(t)}">
              ${escapeHtml(t)}
            </button>
          `).join('')}
        </div>
      </div>
    `;
  } else {
    termPillsHtml = `
      <div class="prog-term-scope-group">
        <span class="prog-term-scope-label">Simulation Scope:</span>
        <span class="prog-term-pill active" style="cursor:default;">${escapeHtml(activeTerms[0] || 'Current Term')}</span>
      </div>
    `;
  }

  searchBar.innerHTML = `
    <div style="display: flex; align-items: center; gap: 10px; flex: 1; min-width: 260px; flex-wrap: wrap;">
      <span style="font-size: 12px; font-weight: 700; color: var(--text-secondary); text-transform: uppercase;">Active Program:</span>
      <span class="prog-active-program-pill">
        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"/>
        <path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"/></svg>
        ${escapeHtml(activeProgId || 'No program selected (choose from filters on left)')}
      </span>
    </div>
    <div style="display: flex; align-items: center; gap: 12px; flex-wrap: wrap;">
      ${termPillsHtml}
      <button type="button" id="btn-toggle-catalog-view" class="btn btn-secondary" style="font-size: 12px; font-weight: 700; padding: 6px 12px;">
        ${isCatalogMode ? '← Back to Program Audit' : `Browse All ${totalProgramsCount} Programs`}
      </button>
    </div>
  `;
  container.appendChild(searchBar);

  // Sync Semesters in Scope selector -> sidebar Academic Term filter
  function syncSidebarTermFromScope(selectedSet) {
    const ordered = allTerms.filter(t => selectedSet.has(t));
    if (ordered.length === 0 || ordered.length >= allTerms.length) {
      appState.filters.term = '';
      appState.programCoverageSelectedTerms = null;
    } else if (ordered.length === 1) {
      appState.filters.term = ordered[0];
      appState.programCoverageSelectedTerms = null;
    } else {
      appState.filters.term = '';
      appState.programCoverageSelectedTerms = new Set(ordered);
    }

    const termSelect = document.getElementById('filter-term');
    if (termSelect) termSelect._lastKey = null;
    populateFilterControls();
    applyFiltersAndRender();
  }

  // Wire Semester Scope Pills
  searchBar.querySelectorAll('.prog-term-pill[data-term-action="all"]').forEach(btn => {
    btn.addEventListener('click', () => {
      syncSidebarTermFromScope(new Set(allTerms));
    });
  });

  searchBar.querySelectorAll('.prog-term-pill[data-term-val]').forEach(btn => {
    btn.addEventListener('click', () => {
      const termVal = btn.getAttribute('data-term-val');
      if (!termVal) return;
      const nextSet = new Set(activeTerms);
      if (nextSet.has(termVal)) {
        if (nextSet.size > 1) {
          nextSet.delete(termVal);
        } else {
          // Keep at least 1 semester active
          return;
        }
      } else {
        nextSet.add(termVal);
      }
      syncSidebarTermFromScope(nextSet);
    });
  });

  // Wire Catalog Toggle Button
  searchBar.querySelector('#btn-toggle-catalog-view')?.addEventListener('click', () => {
    appState.programCoverageCatalogView = !appState.programCoverageCatalogView;
    renderProgramCoverageDashboard();
  });

  // 3. MAIN CONTENT: Catalog View OR Single Program Audit Drilldown
  if (isCatalogMode || !single) {
    renderCatalogMatrixView(container, analysis);
  } else {
    renderSingleProgramAuditView(container, single, analysis);
  }

  // Schedule Grid View Switcher directly above the grid below
  container.appendChild(createDashboardGridViewBar('programCoverageSubLayout', 'Program Coverage'));
}

/**
 * Renders the Single Program Core Offerings & Student Schedule Simulator View.
 */
function renderSingleProgramAuditView(container, single, fullAnalysis) {
  const prog = single.program;
  const isAssociate = prog.isAssociate;
  const locationLabel = single.locationLabel;
  const sim = single.simulation;
  const termCount = (sim.activeTerms || []).length || 1;
  const termWord = `${termCount} Semester${termCount > 1 ? 's' : ''}`;

  // 1. EXECUTIVE HERO DUAL-METRIC CARD
  const heroCard = document.createElement('div');
  heroCard.className = 'prog-hero-card';

  let offeringFillClass = 'fill-danger';
  if (single.offeringRate === 100) offeringFillClass = 'fill-success';
  else if (single.offeringRate >= 65) offeringFillClass = 'fill-warning';

  let compFillColor = '#dc2626';
  if (sim.completableRate === 100) compFillColor = '#059669';
  else if (sim.completableRate >= 75) compFillColor = '#0284c7';
  else if (sim.completableRate >= 50) compFillColor = '#d97706';

  const blockedCoursesList = (sim.pathways?.optimal?.blocked || []).map(b => b.course);
  const missingCodes = single.missingCourses.map(c => c.course).join(', ');
  const blockedCodes = blockedCoursesList.join(', ');
  const scopePhrase = single.isDistrictWide ? 'across the district' : `at ${locationLabel}`;

  let recommendationText = '';
  let bannerStyle = '';
  if (single.missingCount === 0 && sim.overlapBlockedCount === 0) {
    recommendationText = `<strong>100% Core Offered &amp; 100% Student Completable!</strong> All ${single.totalRequired} required core courses are offered ${scopePhrase} and can be chained by a single student across ${termWord} with zero time or campus conflicts.`;
    bannerStyle = 'background-color: rgba(5, 150, 105, 0.08); border-color: rgba(5, 150, 105, 0.3); color: #065f46;';
  } else if (single.missingCount === 0 && sim.overlapBlockedCount > 0) {
    recommendationText = `<strong>100% Core Offered, but Conflict-Limited (${sim.completableRate}% Student Completable):</strong> All ${single.totalRequired} core courses are offered ${scopePhrase}, yet a single student can chain at most <strong>${sim.chainableCount}</strong> in ${termWord}. Schedule overlaps block <strong>${sim.overlapBlockedCount} course${sim.overlapBlockedCount > 1 ? 's' : ''}</strong> (<strong>${blockedCodes}</strong>). Add a non-overlapping section or distribute offerings across additional semesters.`;
    bannerStyle = 'background-color: rgba(217, 119, 6, 0.1); border-color: rgba(217, 119, 6, 0.35); color: #92400e;';
  } else if (single.missingCount > 0 && sim.overlapBlockedCount > 0) {
    recommendationText = `<strong>Dual Bottleneck (${single.offeringRate}% Core Offered → ${sim.completableRate}% Student Completable):</strong> (1) <strong>${single.missingCount} Unoffered Core Course${single.missingCount > 1 ? 's' : ''}</strong> ${scopePhrase}: <strong>${missingCodes}</strong>. (2) <strong>${sim.overlapBlockedCount} Offered Course${sim.overlapBlockedCount > 1 ? 's' : ''} Blocked by Overlap</strong>: <strong>${blockedCodes}</strong>.`;
  } else {
    recommendationText = `<strong>Unoffered Core Courses (${single.offeringRate}% Offered • ${sim.completableRate}% Completable):</strong> All ${single.scheduledCount} offered courses chain cleanly without overlap, but <strong>${single.missingCount} core course${single.missingCount > 1 ? 's' : ''}</strong> ${single.missingCount > 1 ? 'are' : 'is'} not scheduled ${scopePhrase}: <strong>${missingCodes}</strong>.`;
  }

  heroCard.innerHTML = `
    <div class="prog-hero-top">
      <div class="prog-hero-name">
        <span>${escapeHtml(prog.title)}</span>
        <span class="prog-badge-degree ${isAssociate ? 'prog-badge-associate' : 'prog-badge-cert'}">
          ${isAssociate ? 'Associate Degree' : 'Certificate of Achievement'}
        </span>
        <span style="font-size: 12px; font-weight: 700; color: var(--text-muted); font-family: var(--font-mono);">(${escapeHtml(prog.code)})</span>
      </div>
      <div style="display: flex; align-items: center; gap: 8px; flex-wrap: wrap;">
        <span class="prog-hero-status-pill status-${single.offeringStatusTier}" title="Share of required core courses with at least 1 section offered">
          ${escapeHtml(single.offeringStatusLabel)}
        </span>
        <span class="prog-hero-status-pill status-${sim.completableTier}" title="Maximum share a single student can complete without time or campus conflicts">
          ${escapeHtml(sim.completableStatusLabel)}
        </span>
      </div>
    </div>

    <!-- Dual Comparison Bars: Core Offering vs. Simulated Student Completability -->
    <div class="prog-dual-bars">
      <div class="prog-bar-row">
        <div class="prog-bar-label-col">
          <span class="prog-bar-title">Core Course Offerings</span>
          <span class="prog-bar-sub">${single.scheduledCount} / ${single.totalRequired} courses offered</span>
        </div>
        <div class="prog-progress-bar-bg">
          <div class="prog-progress-bar-fill ${offeringFillClass}" style="width: ${single.offeringRate}%;"></div>
        </div>
        <span class="prog-progress-label">${single.offeringRate}%</span>
      </div>

      <div class="prog-bar-row">
        <div class="prog-bar-label-col">
          <span class="prog-bar-title">Student Completability (${escapeHtml(termWord)})</span>
          <span class="prog-bar-sub">${sim.chainableCount} / ${single.totalRequired} conflict-free chainable</span>
        </div>
        <div class="prog-stacked-bar" title="Green/Blue = Chainable (${sim.chainableCount}), Amber Stripes = Offered but Blocked by Overlap (${sim.overlapBlockedCount}), Gray = Unoffered (${single.missingCount})">
          <div class="seg-chainable" style="width: ${sim.completableRate}%; background-color: ${compFillColor};"></div>
          ${sim.overlapLossPct > 0 ? `<div class="seg-overlap-blocked" style="width: ${sim.overlapLossPct}%;"></div>` : ''}
        </div>
        <span class="prog-progress-label" style="color: ${compFillColor};">${sim.completableRate}%</span>
      </div>

      <div class="prog-bar-legend">
        <span class="prog-legend-item"><span class="legend-swatch swatch-chainable" style="background:${compFillColor};"></span> <strong>${sim.chainableCount}</strong> Chainable Conflict-Free</span>
        <span class="prog-legend-item ${sim.overlapBlockedCount > 0 ? 'legend-warn' : ''}"><span class="legend-swatch swatch-overlap"></span> <strong>${sim.overlapBlockedCount}</strong> Blocked by Overlap</span>
        <span class="prog-legend-item"><span class="legend-swatch swatch-unoffered"></span> <strong>${single.missingCount}</strong> Unoffered</span>
      </div>
    </div>

    <!-- Recommendation Box -->
    <div class="prog-action-box" style="margin-top: 2px; ${bannerStyle}">
      ${recommendationText}
    </div>
  `;
  container.appendChild(heroCard);

  // 2. SUMMARY KPI STAT CARDS
  const summaryBar = document.createElement('div');
  summaryBar.className = 'prog-summary-bar';

  let totalActive = 0;
  let totalSections = 0;
  single.scheduledCourses.forEach(c => {
    totalActive += c.activeStudents;
    totalSections += c.sectionCount;
  });

  const dayPathCount = sim.pathways?.daytime?.chainableCount ?? 0;
  const evePathCount = sim.pathways?.evening?.chainableCount ?? 0;
  const asyncOfferedCount = single.scheduledCourses.filter(c => c.sections.some(s => normalizeSectionForSimulation(s).isAsync)).length;

  summaryBar.innerHTML = `
    <div class="prog-stat-card ${single.offeringRate === 100 ? 'opt-card' : 'highlight-card'}">
      <span class="prog-stat-title">Core Course Offerings</span>
      <span class="prog-stat-value">${single.offeringRate}%</span>
      <span class="prog-stat-sub">${single.scheduledCount} of ${single.totalRequired} core courses offered</span>
    </div>

    <div class="prog-stat-card ${sim.completableRate === 100 ? 'opt-card' : (sim.overlapBlockedCount > 0 ? 'warn-card' : 'highlight-card')}">
      <span class="prog-stat-title">Student Completable</span>
      <span class="prog-stat-value" style="color: ${compFillColor};">${sim.completableRate}%</span>
      <span class="prog-stat-sub">${sim.chainableCount} of ${single.totalRequired} chainable in ${escapeHtml(termWord)}${sim.overlapBlockedCount > 0 ? ` (-${sim.overlapLossPct}% overlap)` : ''}</span>
    </div>

    <div class="prog-stat-card ${single.missingCount > 0 ? 'alert-card' : 'opt-card'}">
      <span class="prog-stat-title">Unoffered Core Courses</span>
      <span class="prog-stat-value" style="color: ${single.missingCount > 0 ? 'var(--chaffey-red)' : '#059669'};">${single.missingCount}</span>
      <span class="prog-stat-sub">${single.missingCount > 0 ? '0 sections scheduled in scope' : '0 unoffered - 100% offered'}</span>
    </div>

    ${isAssociate && single.geAudit ? `
      <div class="prog-stat-card opt-card">
        <span class="prog-stat-title">GE Breadth Coverage</span>
        <span class="prog-stat-value">${single.geAudit.coveredCount} / ${single.geAudit.totalAreas}</span>
        <span class="prog-stat-sub">${single.geAudit.completeness}% CalGETC areas covered</span>
      </div>
    ` : `
      <div class="prog-stat-card">
        <span class="prog-stat-title">Pathway Flexibility</span>
        <span class="prog-stat-value" style="font-size: 16px;">Day ${dayPathCount} • Eve ${evePathCount}</span>
        <span class="prog-stat-sub">${asyncOfferedCount} course${asyncOfferedCount !== 1 ? 's' : ''} with Online Async options</span>
      </div>
    `}

    <div class="prog-stat-card">
      <span class="prog-stat-title">Student Enrollment</span>
      <span class="prog-stat-value">${totalActive}</span>
      <span class="prog-stat-sub">${totalSections} sections • ${escapeHtml(locationLabel)}</span>
    </div>
  `;
  container.appendChild(summaryBar);

  // 3. SUB-TABS NAVIGATION
  const navRow = document.createElement('div');
  navRow.className = 'prog-audit-nav';

  let currentTab = appState.programCoverageActiveTab || 'chains';
  if (currentTab === 'ge' && !(isAssociate && single.geAudit)) currentTab = 'chains';

  navRow.innerHTML = `
    <div class="prog-audit-tabs">
      <button type="button" class="prog-tab-btn ${currentTab === 'chains' ? 'active' : ''}" data-tab="chains">
        📅 Schedule Chains &amp; Simulator <span class="prog-tab-badge">${sim.chainableCount}/${single.totalRequired}</span>
      </button>
      <button type="button" class="prog-tab-btn ${currentTab === 'all' ? 'active' : ''}" data-tab="all">
        All Core Courses <span class="prog-tab-badge">${single.totalRequired}</span>
      </button>
      <button type="button" class="prog-tab-btn ${currentTab === 'missing' ? 'active' : ''}" data-tab="missing" style="${single.missingCount > 0 ? 'color: #dc2626;' : ''}">
        Unoffered Courses <span class="prog-tab-badge" style="${single.missingCount > 0 ? 'background-color: #fee2e2; color: #dc2626;' : ''}">${single.missingCount}</span>
      </button>
      <button type="button" class="prog-tab-btn ${currentTab === 'scheduled' ? 'active' : ''}" data-tab="scheduled">
        Offered Courses <span class="prog-tab-badge">${single.scheduledCount}</span>
      </button>
      ${isAssociate && single.geAudit ? `
        <button type="button" class="prog-tab-btn ${currentTab === 'ge' ? 'active' : ''}" data-tab="ge">
          GE Breadth Coverage <span class="prog-tab-badge">${single.geAudit.coveredCount}/${single.geAudit.totalAreas}</span>
        </button>
      ` : ''}
    </div>
    <div>
      <span style="font-size: 11.5px; color: var(--text-muted);">
        Click any scheduled block or section row to inspect details
      </span>
    </div>
  `;
  container.appendChild(navRow);

  // Wire Tab Clicks (re-slice bottom Day/Room schedule grid too!)
  navRow.querySelectorAll('.prog-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.programCoverageActiveTab = btn.getAttribute('data-tab');
      applyFiltersAndRender();
    });
  });

  // 4. TAB CONTENT
  if (currentTab === 'chains') {
    renderStudentScheduleSimulatorView(container, single);
    return;
  }

  const cardsGrid = document.createElement('div');
  cardsGrid.className = 'prog-cards-grid';

  if (currentTab === 'ge' && isAssociate && single.geAudit) {
    single.geAudit.areas.forEach(area => {
      const isAreaCovered = area.isCovered && !area.unfulfilledByConflict;
      const card = document.createElement('div');
      card.className = `prog-course-card ${isAreaCovered ? 'card-scheduled' : 'card-missing'}`;

      let statusTag = '';
      if (area.unfulfilledByConflict) {
        statusTag = `<span class="prog-course-status status-missing-tag">⚠ DEFICIENT (SHARED WITH 3A)</span>`;
      } else if (isAreaCovered) {
        statusTag = `<span class="prog-course-status status-scheduled-tag">✓ COVERED (${area.sectionCount} secs)</span>`;
      } else {
        statusTag = `<span class="prog-course-status status-missing-tag">⚠ UNOFFERED AT CAMPUS</span>`;
      }

      card.innerHTML = `
        <div class="prog-course-header">
          <div class="prog-course-code">Area ${escapeHtml(area.code)}: ${escapeHtml(area.name)}</div>
          ${statusTag}
        </div>
        <div style="font-size: 12px; color: var(--text-muted);">${escapeHtml(area.desc)}</div>

        ${area.unfulfilledByConflict ? `
          <div class="prog-action-box" style="margin-top: 6px;">
            <strong>Action Required:</strong> ${escapeHtml(area.conflictReason)}
          </div>
          <div style="font-size: 11.5px; color: var(--text-secondary); margin-top: 6px;">
            <strong>Scheduled Sections (Shared with 3A):</strong>
          </div>
          <div class="prog-sections-list">
            ${area.sections.slice(0, 4).map(sec => `
              <div class="prog-section-row" data-secid="${sec.sectionUniqueId}">
                <span><strong>${escapeHtml(sec.course)}</strong> (${escapeHtml(sec.sectionName)})</span>
                <span>${escapeHtml(sec.facultyName || 'Staff')} • ${sec.activeStudents}/${sec.capacity}</span>
              </div>
            `).join('')}
          </div>
        ` : isAreaCovered ? `
          <div style="font-size: 11.5px; color: var(--text-secondary); margin-top: 4px;">
            <strong>Fulfilling Courses:</strong> ${escapeHtml(area.courses.join(', '))}
            ${area.sharedCourseNote ? `<span style="display:block; font-size:10.5px; color:var(--text-muted); margin-top:2px;">ℹ ${escapeHtml(area.sharedCourseNote)}</span>` : ''}
          </div>
          <div class="prog-sections-list">
            ${area.sections.slice(0, 4).map(sec => `
              <div class="prog-section-row" data-secid="${sec.sectionUniqueId}">
                <span><strong>${escapeHtml(sec.course)}</strong> (${escapeHtml(sec.sectionName)})</span>
                <span>${escapeHtml(sec.facultyName || 'Staff')} • ${sec.activeStudents}/${sec.capacity}</span>
              </div>
            `).join('')}
            ${area.sections.length > 4 ? `
              <div style="font-size: 11px; text-align: center; color: var(--text-muted); padding: 4px;">+ ${area.sections.length - 4} more sections</div>
            ` : ''}
          </div>
        ` : `
          <div class="prog-action-box" style="margin-top: 6px;">
            Action Required: 0 sections satisfying CalGETC Area ${escapeHtml(area.code)} are offered at ${escapeHtml(locationLabel)}. Students must complete this requirement at another campus or online.
          </div>
        `}
      `;

      card.querySelectorAll('.prog-section-row').forEach(row => {
        const secId = row.getAttribute('data-secid');
        const matched = area.sections.find(s => s.sectionUniqueId === secId);
        if (matched) {
          row.addEventListener('click', () => showSectionModal(matched));
          row.addEventListener('mouseenter', (e) => showPopover(e, matched));
          row.addEventListener('mousemove', (e) => positionPopover(e));
          row.addEventListener('mouseleave', hidePopover);
        }
      });

      cardsGrid.appendChild(card);
    });
  } else {
    // Render Major Core Course Cards (Unoffered and/or Offered)
    let coursesToDisplay = [];
    if (currentTab === 'missing') {
      coursesToDisplay = single.missingCourses;
    } else if (currentTab === 'scheduled') {
      coursesToDisplay = single.scheduledCourses;
    } else {
      coursesToDisplay = [...single.missingCourses, ...single.scheduledCourses];
    }

    if (coursesToDisplay.length === 0) {
      const emptyMsg = document.createElement('div');
      emptyMsg.style.cssText = 'grid-column: 1 / -1; padding: 30px; text-align: center; font-size: 14px; color: var(--text-muted); background: var(--bg-surface-subtle); border-radius: 8px; border: 1px dashed var(--border-color);';
      emptyMsg.textContent = currentTab === 'missing'
        ? (single.isDistrictWide
            ? `No unoffered courses! All required core courses for ${prog.title} are offered across the district.`
            : `No unoffered courses! All required core courses for ${prog.title} are offered at ${locationLabel}.`)
        : `No offered courses in this view.`;
      cardsGrid.appendChild(emptyMsg);
    } else {
      coursesToDisplay.forEach(item => {
        const card = document.createElement('div');
        card.className = `prog-course-card ${item.isScheduled ? (item.isChainedInOptimal ? 'card-scheduled' : 'card-conflict-blocked') : 'card-missing'}`;

        const fillPct = Math.round(item.fillRate * 100);
        const isAbcdWorkExp = item.course.endsWith('ABCD');
        const abcdNote = isAbcdWorkExp
          ? `<span style="font-size: 11px; font-weight: 600; color: var(--text-muted); margin-left: 6px;">(Work Experience: A, B, C, or D)</span>`
          : '';
        const scheduledVariantList = isAbcdWorkExp && item.isScheduled
          ? Array.from(new Set(item.sections.map(s => s.course))).join(', ')
          : '';

        const chainStatusPill = item.isScheduled
          ? (item.isChainedInOptimal
              ? `<span class="prog-course-status status-chained-tag">🔗 Chained in Optimal Path</span>`
              : `<span class="prog-course-status status-overlap-tag">⚠ Blocked by Overlap</span>`)
          : '';

        card.innerHTML = `
          <div class="prog-course-header">
            <div class="prog-course-code">${escapeHtml(item.course)}${abcdNote}</div>
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              ${chainStatusPill}
              <span class="prog-course-status ${item.isScheduled ? 'status-scheduled-tag' : 'status-missing-tag'}">
                ${item.isScheduled ? `✓ ${item.sectionCount} Section${item.sectionCount > 1 ? 's' : ''} Offered` : '⚠ NOT OFFERED'}
              </span>
            </div>
          </div>

          ${item.isScheduled ? `
            ${!item.isChainedInOptimal && item.optimalBlockReason ? `
              <div class="prog-overlap-reason-box">
                <strong>Schedule Bottleneck:</strong> ${escapeHtml(item.optimalBlockReason)}
              </div>
            ` : ''}
            ${scheduledVariantList ? `
              <div style="font-size: 11.5px; color: #065f46; font-weight: 600; margin-top: 2px;">
                ✓ Requirement satisfied by offered course${item.sections.length > 1 ? 's' : ''}: <strong>${escapeHtml(scheduledVariantList)}</strong>
              </div>
            ` : ''}
            <div style="display: flex; align-items: center; justify-content: space-between; font-size: 11.5px; color: var(--text-secondary); margin-top: 2px;">
              <span><strong>Enrolled:</strong> ${item.activeStudents} / ${item.capacity} (${fillPct}% fill)</span>
              <span><strong>Modalities:</strong> ${escapeHtml(item.modalities.join(', ') || 'In-Person')}</span>
            </div>

            <div class="prog-sections-list">
              ${item.sections.map(sec => {
                const b = sec.scheduleBlocks[0] || {};
                const daysStr = b.daysRaw ? b.days.map(d => DAY_MAP[d]?.short || d).join('/') : 'TBA';
                const timeStr = b.startTimeStr ? `${b.startTimeStr} - ${b.endTimeStr}` : 'Async / TBA';
                const roomStr = b.room ? `${b.building} ${b.room}` : 'TBA';
                const termPrefix = sec.term ? `[${sec.term}] ` : '';
                return `
                  <div class="prog-section-row" data-secid="${sec.sectionUniqueId}">
                    <div>
                      <div><strong>${escapeHtml(sec.sectionName)}</strong> (#${escapeHtml(sec.sectionUniqueId)})</div>
                      <div style="font-size: 10.5px; color: var(--text-muted);">${escapeHtml(termPrefix)}${escapeHtml(daysStr)} ${escapeHtml(timeStr)} • ${escapeHtml(roomStr)}</div>
                    </div>
                    <div style="text-align: right;">
                      <div style="font-weight: 700; color: ${sec.isLowEnrolled ? 'var(--chaffey-red)' : 'var(--text-primary)'};">${sec.activeStudents}/${sec.capacity}</div>
                      <div style="font-size: 10px; color: var(--text-muted);">${escapeHtml(sec.facultyName || 'Staff')}</div>
                    </div>
                  </div>
                `;
              }).join('')}
            </div>

            ${item.otherOfferings && item.otherOfferings.length > 0 ? `
              <div style="font-size: 11px; color: var(--text-secondary); margin-top: 6px; padding: 4px 8px; background: var(--bg-surface-subtle); border-radius: 4px; border: 1px solid var(--border-color);">
                <strong>Also offered at other locations:</strong> ${item.otherOfferings.map(o => `${escapeHtml(o.location)} (${o.count} section${o.count > 1 ? 's' : ''})`).join(' • ')}
              </div>
            ` : ''}
          ` : `
            <div class="prog-action-box">
              <strong>Action Item:</strong> 0 sections of ${escapeHtml(item.course)} are offered ${single.isDistrictWide ? 'in the district' : `at ${escapeHtml(locationLabel)}`} during the selected semester(s).
            </div>

            ${item.otherOfferings.length > 0 ? `
              <div style="font-size: 11.5px; color: var(--text-secondary); margin-top: 6px;">
                <strong>Offered at other district locations:</strong>
                <ul style="margin: 4px 0 0 16px; padding: 0;">
                  ${item.otherOfferings.map(o => `<li>${escapeHtml(o.location)}: <strong>${o.count} section${o.count > 1 ? 's' : ''}</strong></li>`).join('')}
                </ul>
              </div>
            ` : `
              <div style="font-size: 11px; color: var(--text-muted); font-style: italic; margin-top: 4px;">
                Note: This course is currently not offered anywhere in the district for the selected semester(s).
              </div>
            `}
          `}
        `;

        if (item.isScheduled) {
          card.querySelectorAll('.prog-section-row').forEach(row => {
            const secId = row.getAttribute('data-secid');
            const matched = item.sections.find(s => s.sectionUniqueId === secId);
            if (matched) {
              row.addEventListener('click', () => showSectionModal(matched));
              row.addEventListener('mouseenter', (e) => showPopover(e, matched));
              row.addEventListener('mousemove', (e) => positionPopover(e));
              row.addEventListener('mouseleave', hidePopover);
            }
          });
        }

        cardsGrid.appendChild(card);
      });
    }
  }

  container.appendChild(cardsGrid);
}

/**
 * Renders the Single-Student Schedule Simulator & Chainable Course Blocks view.
 */
function renderStudentScheduleSimulatorView(container, single) {
  const sim = single.simulation;
  const pathways = sim.pathways || {};
  const pathwayList = ['optimal', 'daytime', 'evening', 'alternate']
    .map(k => pathways[k])
    .filter(Boolean);

  let activePathwayKey = appState.programCoverageActivePathway || 'optimal';
  if (!pathways[activePathwayKey]) {
    activePathwayKey = 'optimal';
    appState.programCoverageActivePathway = 'optimal';
  }
  const activePathway = pathways[activePathwayKey] || pathways.optimal;
  const totalReq = single.totalRequired || 0;

  // Map every section ID in this pathway for instant popover/modal attachment
  const secLookup = new Map();
  (activePathway.assigned || []).forEach(a => {
    if (a.section) secLookup.set(a.section.sectionUniqueId, a.section);
  });
  single.scheduledCourses.forEach(item => {
    (item.sections || []).forEach(s => secLookup.set(s.sectionUniqueId, s));
  });

  // 1. SIMULATOR TOOLBAR (Pathway Archetypes + Simulation Constraints)
  const toolbar = document.createElement('div');
  toolbar.className = 'sim-toolbar';

  const maxPerTerm = Number(appState.programCoverageMaxPerTerm ?? 0);
  const travelBuffer = Number(appState.programCoverageTravelBuffer ?? 30);

  toolbar.innerHTML = `
    <div class="sim-pathway-group">
      <span class="sim-toolbar-label">Student Pathway:</span>
      <div class="sim-pathway-pills">
        ${pathwayList.map(p => `
          <button type="button" class="sim-pathway-btn ${p.key === activePathwayKey ? 'active' : ''}" data-pathway="${p.key}">
            <span>${p.icon} ${escapeHtml(p.label)}</span>
            <span class="sim-pathway-badge">${p.chainableCount}/${totalReq}</span>
          </button>
        `).join('')}
      </div>
    </div>

    <div class="sim-controls-group">
      <label class="sim-control-item">
        <span>Max / Semester:</span>
        <select id="sim-max-per-term" class="sim-select">
          <option value="0" ${maxPerTerm === 0 ? 'selected' : ''}>No Limit (Conflicts Only)</option>
          <option value="5" ${maxPerTerm === 5 ? 'selected' : ''}>5 Courses (Full-Time)</option>
          <option value="4" ${maxPerTerm === 4 ? 'selected' : ''}>4 Courses</option>
          <option value="3" ${maxPerTerm === 3 ? 'selected' : ''}>3 Courses (Part-Time)</option>
          <option value="2" ${maxPerTerm === 2 ? 'selected' : ''}>2 Courses</option>
        </select>
      </label>

      <label class="sim-control-item" title="${single.isDistrictWide ? 'Minimum gap required when chaining physical classes at different campuses' : 'Applies when viewing All Locations (District-Wide) across multiple physical campuses'}">
        <span>Campus Travel:</span>
        <select id="sim-travel-buffer" class="sim-select" ${single.isDistrictWide ? '' : 'disabled'}>
          <option value="30" ${travelBuffer === 30 ? 'selected' : ''}>30 min Buffer</option>
          <option value="15" ${travelBuffer === 15 ? 'selected' : ''}>15 min Buffer</option>
          <option value="0" ${travelBuffer === 0 ? 'selected' : ''}>0 min (No Buffer)</option>
          <option value="45" ${travelBuffer === 45 ? 'selected' : ''}>45 min Buffer</option>
        </select>
      </label>
    </div>
  `;
  container.appendChild(toolbar);

  // Wire Pathway Switcher & Constraints
  toolbar.querySelectorAll('.sim-pathway-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.programCoverageActivePathway = btn.getAttribute('data-pathway');
      applyFiltersAndRender();
    });
  });

  toolbar.querySelector('#sim-max-per-term')?.addEventListener('change', (e) => {
    appState.programCoverageMaxPerTerm = parseInt(e.target.value, 10) || 0;
    applyFiltersAndRender();
  });

  toolbar.querySelector('#sim-travel-buffer')?.addEventListener('change', (e) => {
    appState.programCoverageTravelBuffer = parseInt(e.target.value, 10) || 0;
    applyFiltersAndRender();
  });

  // 2. TERM-BY-TERM CHAINABLE SCHEDULE CARDS
  const termsGrid = document.createElement('div');
  termsGrid.className = 'sim-terms-grid';

  const termSchedules = activePathway.termSchedules || [];

  termSchedules.forEach((ts, tIdx) => {
    const termCard = document.createElement('div');
    termCard.className = 'sim-term-card';

    const activeDays = [1, 2, 3, 4, 5, 6, 7].filter(d => ts.timedBlocks.some(b => b.day === d));
    const displayDays = activeDays.length > 0 ? activeDays : [1, 2, 3, 4, 5];
    const minHour = ts.minHour;
    const maxHour = ts.maxHour;
    const totalHours = Math.max(2, maxHour - minHour);
    const pxPerHour = 36;
    const totalGridHeight = totalHours * pxPerHour;
    const minTotalMinutes = minHour * 60;

    // Build hour labels and horizontal guide lines
    const hourTicks = [];
    for (let h = minHour; h <= maxHour; h++) {
      const label = h === 0 ? '12a' : (h < 12 ? `${h}a` : (h === 12 ? '12p' : `${h - 12}p`));
      hourTicks.push({ h, label, topPx: (h - minHour) * pxPerHour });
    }

    const timetableHtml = ts.timedBlocks.length > 0 ? `
      <div class="sim-mini-timetable">
        <div class="sim-tt-header">
          <div class="sim-tt-time-corner">TIME</div>
          ${displayDays.map(d => `<div class="sim-tt-day-head">${DAY_MAP[d]?.short || d}</div>`).join('')}
        </div>
        <div class="sim-tt-body" style="height: ${totalGridHeight}px;">
          <div class="sim-tt-time-axis" style="height: ${totalGridHeight}px;">
            ${hourTicks.slice(0, -1).map(tk => `
              <div class="sim-tt-time-tick" style="top: ${tk.topPx}px; height: ${pxPerHour}px;">${tk.label}</div>
            `).join('')}
          </div>
          <div class="sim-tt-days-wrap" style="grid-template-columns: repeat(${displayDays.length}, minmax(88px, 1fr)); height: ${totalGridHeight}px;">
            ${displayDays.map(d => {
              const dayBlks = ts.timedBlocks.filter(b => b.day === d);
              const blocksHtml = dayBlks.map(blk => {
                const topPx = Math.max(0, ((blk.start - minTotalMinutes) / 60) * pxPerHour);
                const heightPx = Math.max(24, ((blk.end - blk.start) / 60) * pxPerHour - 2);
                const widthPct = 100 / (blk.subCols || 1);
                const leftPct = (blk.subCol || 0) * widthPct;
                const ftTag = blk.ftType ? `<span class="sim-blk-ft">${blk.ftType}</span>` : '';
                const dateTag = (!blk.ftType && (blk.subCols > 1 || blk.isShortSession) && blk.dateCompactStr)
                  ? `<span class="sim-blk-dates" title="Session Dates">${escapeHtml(blk.dateCompactStr)}</span>`
                  : '';
                const altTag = blk.equivalentCount > 1 ? `<span class="sim-blk-alt" title="${blk.equivalentCount} equivalent sections in this timeslot">×${blk.equivalentCount}</span>` : '';
                const locText = blk.isVirtual
                  ? 'Online'
                  : [blk.building, blk.room].filter(Boolean).join(' ') || blk.campus;

                return `
                  <div class="sim-course-block sim-color-${blk.colorIdx}"
                       data-secid="${blk.section.sectionUniqueId}"
                       style="top:${topPx}px; height:${heightPx}px; left:calc(${leftPct}% + 2px); width:calc(${widthPct}% - 4px);">
                    <div class="sim-blk-top">
                      <span class="sim-blk-course">${escapeHtml(blk.course)}</span>
                      <span class="sim-blk-badges">${ftTag}${dateTag}${altTag}</span>
                    </div>
                    <div class="sim-blk-time">${escapeHtml(blk.startTimeStr)}–${escapeHtml(blk.endTimeStr)}</div>
                    ${heightPx >= 38 ? `<div class="sim-blk-loc">${escapeHtml(locText)}${single.isDistrictWide && !blk.isVirtual && blk.campus ? ` • ${escapeHtml(blk.campus.replace(' Campus', ''))}` : ''}</div>` : ''}
                  </div>
                `;
              }).join('');

              return `
                <div class="sim-tt-day-col" style="height: ${totalGridHeight}px;">
                  ${hourTicks.slice(0, -1).map(tk => `<div class="sim-tt-hour-line" style="top:${tk.topPx}px;"></div>`).join('')}
                  ${blocksHtml}
                </div>
              `;
            }).join('')}
          </div>
        </div>
      </div>
    ` : '';

    const dayChainsHtml = ts.dayChains.length > 0 ? `
      <div class="sim-day-chains">
        <div class="sim-section-subhead">Daily Chainable Sequence</div>
        ${ts.dayChains.map(dc => `
          <div class="sim-chain-row">
            <span class="sim-chain-day">${escapeHtml(dc.dayShort)}</span>
            <div class="sim-chain-items">
              ${dc.items.map(it => {
                const roomStr = it.isVirtual
                  ? 'Online Sync'
                  : ([it.building, it.room].filter(Boolean).join(' ') || it.campus);
                const campusTag = (!it.isVirtual && single.isDistrictWide && it.campus) ? ` · ${it.campus.replace(' Campus', '')}` : '';
                const ftBadge = it.ftType ? ` <span class="sim-chip-ft">${it.ftType}</span>` : '';
                const dateBadge = ((it.subCols > 1 || it.isShortSession) && it.dateCompactStr)
                  ? ` <span class="sim-chip-dates">${escapeHtml(it.dateCompactStr)}</span>`
                  : '';
                const altBadge = it.equivalentCount > 1 ? ` <span class="sim-chip-alt">+${it.equivalentCount - 1} alt</span>` : '';
                const connHtml = it.connector
                  ? `<span class="sim-chain-arrow ${it.connector.type === 'ft_seq' ? 'conn-ft' : (it.connector.type === 'tight' ? 'conn-tight' : '')}">
                       <span class="sim-conn-label">${escapeHtml(it.connector.label)}</span> ➔
                     </span>`
                  : '';
                return `
                  <button type="button" class="sim-chain-chip sim-color-${it.colorIdx}" data-secid="${it.section.sectionUniqueId}">
                    <strong>${escapeHtml(it.course)}</strong>${ftBadge}${dateBadge}
                    <span>${escapeHtml(it.startTimeStr)}–${escapeHtml(it.endTimeStr)}</span>
                    <span class="sim-chip-loc">${escapeHtml(roomStr)}${escapeHtml(campusTag)}</span>${altBadge}
                  </button>${connHtml}
                `;
              }).join('')}
            </div>
          </div>
        `).join('')}
        ${ts.fastTrackChains.length > 0 ? `
          <div class="sim-ft-summary-strip">
            ⚡ <strong>8-Week Sequential Fast-Track Chain:</strong> ${ts.fastTrackChains.map(fc => `${escapeHtml(fc.ft1Course)} (FT1) ➔ ${escapeHtml(fc.ft2Course)} (FT2)`).join(' • ')}
          </div>
        ` : ''}
      </div>
    ` : '';

    const asyncStripHtml = ts.asyncCourses.length > 0 ? `
      <div class="sim-async-strip">
        <div class="sim-section-subhead">Flexible / Online Asynchronous (Fits Any Schedule Slot)</div>
        <div class="sim-async-list">
          ${ts.asyncCourses.map(ac => `
            <button type="button" class="sim-async-chip sim-color-${ac.colorIdx}" data-secid="${ac.section.sectionUniqueId}">
              <span>🌐 <strong>${escapeHtml(ac.course)}</strong></span>
              <span class="sim-async-meta">${escapeHtml(ac.section.sectionName)}${ac.equivalentCount > 1 ? ` (+${ac.equivalentCount - 1} alt)` : ''}</span>
            </button>
          `).join('')}
        </div>
      </div>
    ` : '';

    termCard.innerHTML = `
      <div class="sim-term-header">
        <div class="sim-term-title-group">
          <span class="sim-term-badge">Semester ${tIdx + 1}</span>
          <h4>${escapeHtml(ts.term)}</h4>
        </div>
        <div class="sim-term-meta-pills">
          <span class="sim-meta-pill pill-count">${ts.courses.length} Course${ts.courses.length !== 1 ? 's' : ''} Chained</span>
          <span class="sim-meta-pill">${ts.timedCoursesCount} Timed • ${ts.asyncCourses.length} Async</span>
          ${ts.fastTrackChains.length > 0 ? `<span class="sim-meta-pill pill-ft">⚡ FT1→FT2 Chain</span>` : ''}
        </div>
      </div>

      ${ts.courses.length === 0 ? `
        <div class="sim-empty-term">
          No required courses from the <strong>${escapeHtml(activePathway.label)}</strong> pathway fall in ${escapeHtml(ts.term)}.
        </div>
      ` : `
        ${timetableHtml}
        ${dayChainsHtml}
        ${asyncStripHtml}
      `}
    `;

    // Wire popover + modal on all timetable blocks, day chain chips, and async chips
    termCard.querySelectorAll('[data-secid]').forEach(el => {
      const secId = el.getAttribute('data-secid');
      const sec = secLookup.get(secId);
      if (sec) {
        el.addEventListener('click', () => showSectionModal(sec));
        el.addEventListener('mouseenter', (e) => showPopover(e, sec));
        el.addEventListener('mousemove', (e) => positionPopover(e));
        el.addEventListener('mouseleave', hidePopover);
      }
    });

    termsGrid.appendChild(termCard);
  });

  container.appendChild(termsGrid);

  // 3. CONFLICT BOTTLENECKS, BLOCKED COURSES & UNOFFERED DIAGNOSTICS
  const diagPanel = document.createElement('div');
  diagPanel.className = 'sim-diagnostics-panel';

  const blockedList = activePathway.blocked || [];
  const clusters = sim.conflictClusters || [];
  const missingList = single.missingCourses || [];

  if (blockedList.length === 0 && missingList.length === 0) {
    diagPanel.innerHTML = `
      <div class="sim-all-clear-card">
        <span style="font-size: 22px;">✓</span>
        <div>
          <strong>Zero Schedule Bottlenecks in ${escapeHtml(activePathway.label)}!</strong>
          <div style="font-size: 12px; margin-top: 2px;">All ${totalReq} core courses are offered and chain cleanly into a conflict-free schedule across ${(sim.activeTerms || []).join(', ')}.</div>
        </div>
      </div>
    `;
  } else {
    let clustersHtml = '';
    if (clusters.length > 0) {
      clustersHtml = `
        <div class="sim-diag-section">
          <div class="sim-diag-heading">🔥 Structural Schedule Bottleneck Clusters</div>
          <div class="sim-bottlenecks-grid">
            ${clusters.map(cl => `
              <div class="sim-bottleneck-card">
                <div class="sim-bottleneck-window">${escapeHtml(cl.windowLabel)}</div>
                <div class="sim-bottleneck-courses">
                  ${cl.courses.map(c => `<span class="sim-bottleneck-chip">${escapeHtml(c)}</span>`).join('')}
                </div>
                <div class="sim-bottleneck-note">
                  All offered sections of these ${cl.courses.length} courses collide in this window — a student can take at most ${cl.isClique ? '1' : 'a subset'} in the selected semester(s).
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      `;
    }

    let blockedHtml = '';
    if (blockedList.length > 0) {
      blockedHtml = `
        <div class="sim-diag-section">
          <div class="sim-diag-heading">⚠ Offered Courses Blocked from ${escapeHtml(activePathway.label)} (${blockedList.length})</div>
          <div class="sim-blocked-grid">
            ${blockedList.map(blk => {
              let typeLabel = 'Time Overlap';
              let badgeCls = 'badge-overlap';
              if (blk.conflictType === 'campus_travel') {
                typeLabel = 'Campus Travel';
                badgeCls = 'badge-travel';
              } else if (blk.conflictType === 'term_load_cap') {
                typeLabel = 'Semester Cap';
                badgeCls = 'badge-cap';
              } else if (blk.conflictType === 'pathway_filter') {
                typeLabel = 'Pathway Filter';
                badgeCls = 'badge-filter';
              }

              const offeredSlotsSummary = (blk.options || []).slice(0, 3).map(o => {
                if (o.isAsync) return `${o.term}: Online Async`;
                const tb = o.timedBlocks[0];
                if (!tb) return o.term;
                const daysStr = Array.from(new Set(o.timedBlocks.map(b => DAY_MAP[b.day]?.short || b.day))).join('/');
                return `${o.term}: ${daysStr} ${tb.startTimeStr}–${tb.endTimeStr}`;
              }).join(' • ');

              return `
                <div class="sim-blocked-card">
                  <div class="sim-blocked-top">
                    <span class="sim-blocked-course">${escapeHtml(blk.course)}</span>
                    <span class="sim-blocked-badge ${badgeCls}">${typeLabel}</span>
                  </div>
                  ${offeredSlotsSummary ? `<div class="sim-blocked-slots"><strong>Offered:</strong> ${escapeHtml(offeredSlotsSummary)}${(blk.options || []).length > 3 ? ` (+${blk.options.length - 3} more)` : ''}</div>` : ''}
                  <div class="sim-blocked-reason">${escapeHtml(blk.blockReason)}</div>
                  <div class="sim-blocked-tip">💡 ${escapeHtml(blk.suggestion)}</div>
                </div>
              `;
            }).join('')}
          </div>
        </div>
      `;
    }

    let missingHtml = '';
    if (missingList.length > 0) {
      missingHtml = `
        <div class="sim-diag-section">
          <div style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px; margin-bottom:8px;">
            <div class="sim-diag-heading" style="margin-bottom:0;">✕ Unoffered Core Courses (${missingList.length})</div>
            <button type="button" id="btn-jump-unoffered-tab" class="btn btn-secondary" style="font-size:11px; padding:4px 10px; font-weight:700;">
              Inspect Unoffered Courses Details →
            </button>
          </div>
          <div class="sim-unoffered-pills">
            ${missingList.map(m => `<span class="sim-unoffered-pill">${escapeHtml(m.course)}</span>`).join('')}
          </div>
        </div>
      `;
    }

    diagPanel.innerHTML = `${clustersHtml}${blockedHtml}${missingHtml}`;

    diagPanel.querySelector('#btn-jump-unoffered-tab')?.addEventListener('click', () => {
      appState.programCoverageActiveTab = 'missing';
      applyFiltersAndRender();
    });
  }

  container.appendChild(diagPanel);
}

/**
 * Renders the All-Programs Catalog Matrix View with Core Offering vs. Simulated Student Completability,
 * interactive distribution charts, and focus-preserving live search.
 */
function renderCatalogMatrixView(container, analysis) {
  const catalog = analysis.catalog || [];
  const locationLabel = analysis.location;
  const activeTerms = analysis.activeTerms || [];
  const termCount = activeTerms.length || 1;
  const termWord = `${termCount} Term${termCount > 1 ? 's' : ''}`;

  const catalogBox = document.createElement('div');
  catalogBox.style.cssText = 'display: flex; flex-direction: column; gap: 14px;';

  const filterDegree = appState.programCoverageDegreeFilter || 'all';
  const statusFilter = appState.programCoverageCatalogStatusFilter || 'all';
  const sortMode = appState.programCoverageCatalogSort || 'offering_desc';

  let degreeCatalog = catalog;
  if (filterDegree === 'associate') {
    degreeCatalog = catalog.filter(p => p.isAssociate);
  } else if (filterDegree === 'certificate') {
    degreeCatalog = catalog.filter(p => !p.isAssociate);
  }

  const degTotal = degreeCatalog.length;
  const assocCount = catalog.filter(p => p.isAssociate).length;
  const certCount = catalog.filter(p => !p.isAssociate).length;

  // Compute aggregate catalog metrics & chart distributions over active degree scope
  let fullOffered = 0, highOffered = 0, partialOffered = 0, lowOffered = 0;
  let fullComp = 0, nearComp = 0, partialComp = 0, lowComp = 0;
  let conflictLimitedCount = 0;
  let sumOffering = 0, sumCompletable = 0;

  degreeCatalog.forEach(p => {
    sumOffering += p.offeringRate;
    sumCompletable += p.completableRate;
    if (p.isConflictLimited) conflictLimitedCount++;

    if (p.offeringRate === 100) fullOffered++;
    else if (p.offeringRate >= 75) highOffered++;
    else if (p.offeringRate >= 50) partialOffered++;
    else lowOffered++;

    if (p.completableRate === 100) fullComp++;
    else if (p.completableRate >= 75) nearComp++;
    else if (p.completableRate >= 50) partialComp++;
    else lowComp++;
  });

  const avgOff = degTotal > 0 ? Math.round(sumOffering / degTotal) : 0;
  const avgComp = degTotal > 0 ? Math.round(sumCompletable / degTotal) : 0;
  const avgGap = Math.max(0, avgOff - avgComp);
  const fullOffPct = degTotal > 0 ? Math.round((fullOffered / degTotal) * 100) : 0;
  const fullCompPct = degTotal > 0 ? Math.round((fullComp / degTotal) * 100) : 0;

  function makeChartBarRow(label, count, filterKey, fillCls) {
    const pct = degTotal > 0 ? Math.round((count / degTotal) * 100) : 0;
    return `
      <button type="button" class="prog-chart-row ${statusFilter === filterKey ? 'active' : ''}" data-status-filter="${filterKey}" title="Click to filter table to ${escapeHtml(label)}">
        <span class="prog-chart-lbl">${escapeHtml(label)}</span>
        <span class="prog-chart-track">
          <span class="prog-chart-fill ${fillCls}" style="width: ${pct}%;"></span>
        </span>
        <span class="prog-chart-val">${count} <span class="prog-chart-pct">(${pct}%)</span></span>
      </button>
    `;
  }

  catalogBox.innerHTML = `
    <!-- Executive Catalog KPI Summary Cards -->
    <div class="prog-catalog-summary-row">
      <div class="prog-stat-card opt-card">
        <span class="prog-stat-title">100% Core Offered</span>
        <span class="prog-stat-value">${fullOffered} <span style="font-size:13px; font-weight:600; color:var(--text-muted);">/ ${degTotal}</span></span>
        <span class="prog-stat-sub">${fullOffPct}% of programs offer every core course</span>
      </div>
      <div class="prog-stat-card highlight-card">
        <span class="prog-stat-title">100% Student Completable</span>
        <span class="prog-stat-value" style="color:#0284c7;">${fullComp} <span style="font-size:13px; font-weight:600; color:var(--text-muted);">/ ${degTotal}</span></span>
        <span class="prog-stat-sub">${fullCompPct}% completable in ${escapeHtml(termWord)} without overlap</span>
      </div>
      <div class="prog-stat-card ${conflictLimitedCount > 0 ? 'warn-card' : 'opt-card'}">
        <span class="prog-stat-title">Conflict-Limited Programs</span>
        <span class="prog-stat-value" style="color:${conflictLimitedCount > 0 ? '#d97706' : '#059669'};">${conflictLimitedCount}</span>
        <span class="prog-stat-sub">Offering % &gt; Completable % due to overlaps</span>
      </div>
      <div class="prog-stat-card">
        <span class="prog-stat-title">Avg Offering vs. Completable</span>
        <span class="prog-stat-value" style="font-size:18px;">${avgOff}% → ${avgComp}%</span>
        <span class="prog-stat-sub">${avgGap > 0 ? `-${avgGap}% average loss from course overlaps` : '0% average overlap loss'}</span>
      </div>
    </div>

    <!-- Side-by-Side Distribution Charts -->
    <div class="prog-catalog-charts-row">
      <div class="prog-chart-panel">
        <div class="prog-chart-panel-head">
          <span>Core Course Offering Distribution (${escapeHtml(locationLabel)})</span>
          <span class="prog-chart-hint">Click bar to filter</span>
        </div>
        <div class="prog-chart-bars">
          ${makeChartBarRow('100% Core Offered', fullOffered, 'full_offered', 'fill-success')}
          ${makeChartBarRow('75–99% High Offering', highOffered, 'offering_high', 'fill-info')}
          ${makeChartBarRow('50–74% Partial Offering', partialOffered, 'offering_partial', 'fill-warning')}
          ${makeChartBarRow('<50% Low Offering', lowOffered, 'offering_low', 'fill-danger')}
        </div>
      </div>

      <div class="prog-chart-panel">
        <div class="prog-chart-panel-head">
          <span>Simulated Student Completability (${escapeHtml(termWord)})</span>
          <span class="prog-chart-hint">Click bar to filter</span>
        </div>
        <div class="prog-chart-bars">
          ${makeChartBarRow('100% Completable', fullComp, 'full_completable', 'fill-success')}
          ${makeChartBarRow('75–99% Near Completable', nearComp, 'comp_near', 'fill-info')}
          ${makeChartBarRow('50–74% Partially Completable', partialComp, 'comp_partial', 'fill-warning')}
          ${makeChartBarRow('<50% Low Completability', lowComp, 'comp_low', 'fill-danger')}
        </div>
      </div>
    </div>

    <!-- Persistent Search & Filter Toolbar (never re-created while typing) -->
    <div class="prog-catalog-toolbar">
      <div>
        <h4 style="font-size: 15px; font-weight: 800; color: var(--text-primary); margin: 0;">
          Program Offerings &amp; Completability Matrix: ${escapeHtml(locationLabel)}
        </h4>
        <p style="font-size: 12px; color: var(--text-muted); margin-top: 2px;">
          Comparing Core Offering % vs. Conflict-Free Student Completability across ${escapeHtml(activeTerms.join(', '))}.
          <strong id="catalog-results-count" style="color:var(--text-primary); margin-left:4px;"></strong>
        </p>
      </div>

      <div class="prog-catalog-filters-row">
        <div class="catalog-search-wrap">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
          <input type="text" id="catalog-search-input" class="form-control" placeholder="Search code or program title..." />
          <button type="button" id="btn-clear-catalog-search" class="catalog-search-clear" title="Clear search" style="display:none;">&times;</button>
        </div>

        <div class="btn-sub-toggle-group" id="catalog-degree-group">
          <button type="button" class="btn-sub-layout-toggle ${filterDegree === 'all' ? 'active' : ''}" data-deg="all">All (${catalog.length})</button>
          <button type="button" class="btn-sub-layout-toggle ${filterDegree === 'associate' ? 'active' : ''}" data-deg="associate">Associate (${assocCount})</button>
          <button type="button" class="btn-sub-layout-toggle ${filterDegree === 'certificate' ? 'active' : ''}" data-deg="certificate">Certificates (${certCount})</button>
        </div>

        <select id="catalog-sort-select" class="sim-select" title="Sort catalog rows">
          <option value="offering_desc" ${sortMode === 'offering_desc' ? 'selected' : ''}>Sort: Highest Core Offering</option>
          <option value="completable_desc" ${sortMode === 'completable_desc' ? 'selected' : ''}>Sort: Highest Student Completable</option>
          <option value="gap_desc" ${sortMode === 'gap_desc' ? 'selected' : ''}>Sort: Largest Overlap Gap</option>
          <option value="courses_desc" ${sortMode === 'courses_desc' ? 'selected' : ''}>Sort: Most Core Courses</option>
          <option value="title_asc" ${sortMode === 'title_asc' ? 'selected' : ''}>Sort: Program Title (A–Z)</option>
        </select>
      </div>
    </div>

    <div class="prog-catalog-quick-pills" id="catalog-status-pills">
      <button type="button" class="prog-quick-pill ${statusFilter === 'all' ? 'active' : ''}" data-status-filter="all">All Programs (${degTotal})</button>
      <button type="button" class="prog-quick-pill ${statusFilter === 'conflict_limited' ? 'active' : ''}" data-status-filter="conflict_limited">⚠ Conflict-Limited (${conflictLimitedCount})</button>
      <button type="button" class="prog-quick-pill ${statusFilter === 'full_offered' ? 'active' : ''}" data-status-filter="full_offered">✓ 100% Core Offered (${fullOffered})</button>
      <button type="button" class="prog-quick-pill ${statusFilter === 'full_completable' ? 'active' : ''}" data-status-filter="full_completable">🏆 100% Completable (${fullComp})</button>
    </div>

    <div class="prog-catalog-table-container">
      <table class="prog-catalog-table">
        <thead>
          <tr>
            <th>Code</th>
            <th>Program Entity Title</th>
            <th>Type</th>
            <th>Core Courses</th>
            <th>${analysis.isDistrictWide ? 'Offered District-Wide' : 'Offered at Campus'}</th>
            <th>Unoffered</th>
            <th>Core Offering</th>
            <th>Student Completable (${escapeHtml(termWord)})</th>
            <th>Status</th>
            <th>Action</th>
          </tr>
        </thead>
        <tbody id="catalog-table-tbody"></tbody>
      </table>
    </div>
  `;

  container.appendChild(catalogBox);

  const searchInput = catalogBox.querySelector('#catalog-search-input');
  const clearBtn = catalogBox.querySelector('#btn-clear-catalog-search');
  const resultsCountEl = catalogBox.querySelector('#catalog-results-count');
  const tbodyEl = catalogBox.querySelector('#catalog-table-tbody');

  if (searchInput) {
    searchInput.value = appState.programCoverageCatalogSearch || '';
  }

  function matchesStatusFilter(p, sf) {
    if (!sf || sf === 'all') return true;
    if (sf === 'conflict_limited') return p.isConflictLimited;
    if (sf === 'full_offered') return p.offeringRate === 100;
    if (sf === 'full_completable') return p.completableRate === 100;
    if (sf === 'offering_high') return p.offeringRate >= 75 && p.offeringRate < 100;
    if (sf === 'offering_partial') return p.offeringRate >= 50 && p.offeringRate < 75;
    if (sf === 'offering_low') return p.offeringRate < 50;
    if (sf === 'comp_near') return p.completableRate >= 75 && p.completableRate < 100;
    if (sf === 'comp_partial') return p.completableRate >= 50 && p.completableRate < 75;
    if (sf === 'comp_low') return p.completableRate < 50;
    return true;
  }

  function renderCatalogTableBody() {
    const q = (appState.programCoverageCatalogSearch || '').toLowerCase().trim();
    const sf = appState.programCoverageCatalogStatusFilter || 'all';
    const sm = appState.programCoverageCatalogSort || 'offering_desc';

    if (clearBtn) {
      clearBtn.style.display = q.length > 0 ? 'flex' : 'none';
    }

    // Update active state on status pills & chart bars without touching searchInput
    catalogBox.querySelectorAll('[data-status-filter]').forEach(el => {
      el.classList.toggle('active', el.getAttribute('data-status-filter') === sf);
    });

    let rowsList = degreeCatalog.filter(p => matchesStatusFilter(p, sf));
    if (q) {
      rowsList = rowsList.filter(p =>
        p.title.toLowerCase().includes(q) ||
        p.code.toLowerCase().includes(q) ||
        p.id.toLowerCase().includes(q)
      );
    }

    rowsList = [...rowsList].sort((a, b) => {
      if (sm === 'completable_desc') {
        if (b.completableRate !== a.completableRate) return b.completableRate - a.completableRate;
        if (b.offeringRate !== a.offeringRate) return b.offeringRate - a.offeringRate;
        return a.title.localeCompare(b.title);
      }
      if (sm === 'gap_desc') {
        if (b.overlapLossPct !== a.overlapLossPct) return b.overlapLossPct - a.overlapLossPct;
        if (b.overlapBlockedCourses !== a.overlapBlockedCourses) return b.overlapBlockedCourses - a.overlapBlockedCourses;
        return b.offeringRate - a.offeringRate;
      }
      if (sm === 'courses_desc') {
        if (b.totalCourses !== a.totalCourses) return b.totalCourses - a.totalCourses;
        return a.title.localeCompare(b.title);
      }
      if (sm === 'title_asc') {
        return a.title.localeCompare(b.title);
      }
      // offering_desc
      if (b.offeringRate !== a.offeringRate) return b.offeringRate - a.offeringRate;
      if (b.completableRate !== a.completableRate) return b.completableRate - a.completableRate;
      return a.title.localeCompare(b.title);
    });

    if (resultsCountEl) {
      resultsCountEl.textContent = `Showing ${rowsList.length} of ${degTotal} programs`;
    }

    if (!tbodyEl) return;

    if (rowsList.length === 0) {
      tbodyEl.innerHTML = `
        <tr>
          <td colspan="10" style="text-align:center; padding: 28px; color: var(--text-muted); font-size: 13px;">
            No programs match the current search or status filter.
          </td>
        </tr>
      `;
      return;
    }

    tbodyEl.innerHTML = rowsList.map(p => {
      let offFillClass = 'fill-danger';
      if (p.offeringRate === 100) offFillClass = 'fill-success';
      else if (p.offeringRate >= 65) offFillClass = 'fill-warning';

      let compFillClass = 'fill-danger';
      if (p.completableRate === 100) compFillClass = 'fill-success';
      else if (p.completableRate >= 65) compFillClass = 'fill-warning';

      let statusBadgeText = '';
      let statusBadgeCls = p.completableTier;
      if (p.completableRate === 100) {
        statusBadgeText = analysis.isDistrictWide ? '✓ 100% Completable' : '✓ 100% Completable';
        statusBadgeCls = 'completable';
      } else if (p.offeringRate === 100 && p.isConflictLimited) {
        statusBadgeText = '⚠ 100% Offered (Overlap)';
        statusBadgeCls = 'near';
      } else if (p.offeringRate >= 75) {
        statusBadgeText = 'High Offering';
        statusBadgeCls = 'near';
      } else if (p.offeringRate >= 50) {
        statusBadgeText = 'Partial Offering';
        statusBadgeCls = 'partial';
      } else {
        statusBadgeText = 'Low Offering';
        statusBadgeCls = 'incomplete';
      }

      const overlapPill = p.overlapBlockedCourses > 0
        ? `<span class="prog-overlap-pill" title="${p.overlapBlockedCourses} offered course(s) blocked by schedule overlap">-${p.overlapBlockedCourses} overlap</span>`
        : '';

      return `
        <tr data-progid="${escapeHtml(p.id)}" style="cursor: pointer;">
          <td style="font-family: var(--font-mono); font-weight: 700;">${escapeHtml(p.code)}</td>
          <td style="font-weight: 700; color: var(--text-primary);">${escapeHtml(p.title)}</td>
          <td>
            <span class="prog-badge-degree ${p.isAssociate ? 'prog-badge-associate' : 'prog-badge-cert'}">
              ${p.isAssociate ? 'Associate' : 'Certificate'}
            </span>
          </td>
          <td style="font-weight: 700;">${p.totalCourses}</td>
          <td style="color: #059669; font-weight: 700;">${p.offeredCourses}</td>
          <td style="color: ${p.unofferedCourses > 0 ? '#dc2626' : 'var(--text-muted)'}; font-weight: 700;">${p.unofferedCourses}</td>
          <td style="min-width: 120px;">
            <div style="display: flex; align-items: center; gap: 7px;">
              <div class="prog-progress-bar-bg" style="flex: 1; height: 8px;">
                <div class="prog-progress-bar-fill ${offFillClass}" style="width: ${p.offeringRate}%;"></div>
              </div>
              <span style="font-size: 11px; font-weight: 700; min-width: 32px;">${p.offeringRate}%</span>
            </div>
          </td>
          <td style="min-width: 170px;">
            <div style="display: flex; align-items: center; gap: 7px;">
              <div class="prog-progress-bar-bg" style="flex: 1; height: 8px;">
                <div class="prog-progress-bar-fill ${compFillClass}" style="width: ${p.completableRate}%;"></div>
              </div>
              <span style="font-size: 11px; font-weight: 800; min-width: 32px;">${p.completableRate}%</span>
            </div>
            <div style="display:flex; align-items:center; gap:6px; margin-top:3px; font-size:10.5px; color:var(--text-muted);">
              <span>${p.chainableCourses}/${p.totalCourses} chainable</span>
              ${overlapPill}
            </div>
          </td>
          <td>
            <span class="prog-hero-status-pill status-${statusBadgeCls}" style="font-size: 10px; padding: 3px 8px; white-space: nowrap;">
              ${escapeHtml(statusBadgeText)}
            </span>
          </td>
          <td>
            <button type="button" class="btn btn-secondary btn-audit-prog" data-progid="${escapeHtml(p.id)}" style="font-size: 11px; padding: 4px 10px; font-weight: 700;">
              Audit
            </button>
          </td>
        </tr>
      `;
    }).join('');
  }

  // Initial table body render
  renderCatalogTableBody();

  // Wire Search Input WITHOUT re-rendering the entire dashboard or losing focus!
  searchInput?.addEventListener('input', (e) => {
    appState.programCoverageCatalogSearch = e.target.value;
    renderCatalogTableBody();
  });

  clearBtn?.addEventListener('click', () => {
    appState.programCoverageCatalogSearch = '';
    if (searchInput) {
      searchInput.value = '';
      searchInput.focus();
    }
    renderCatalogTableBody();
  });

  // Wire Degree Filter Buttons
  catalogBox.querySelectorAll('#catalog-degree-group .btn-sub-layout-toggle').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.programCoverageDegreeFilter = btn.getAttribute('data-deg');
      renderProgramCoverageDashboard();
    });
  });

  // Wire Chart Bars & Quick Status Filter Pills (update table only, preserve search focus)
  catalogBox.querySelectorAll('[data-status-filter]').forEach(el => {
    el.addEventListener('click', () => {
      const clicked = el.getAttribute('data-status-filter');
      if (el.classList.contains('prog-chart-row') && appState.programCoverageCatalogStatusFilter === clicked) {
        appState.programCoverageCatalogStatusFilter = 'all';
      } else {
        appState.programCoverageCatalogStatusFilter = clicked;
      }
      renderCatalogTableBody();
    });
  });

  // Wire Sort Select
  catalogBox.querySelector('#catalog-sort-select')?.addEventListener('change', (e) => {
    appState.programCoverageCatalogSort = e.target.value;
    renderCatalogTableBody();
  });

  // Event delegation for row & Audit button clicks
  tbodyEl?.addEventListener('click', (e) => {
    const row = e.target.closest('tr[data-progid]');
    if (!row) return;
    const pId = row.getAttribute('data-progid');
    if (pId) {
      appState.programCoverageSelectedProgram = pId;
      appState.programCoverageCatalogView = false;
      appState.programCoverageActivePathway = 'optimal';
      appState.filters.program.clear();
      appState.filters.program.add(pId);
      applyFiltersAndRender();
    }
  });
}

// ==========================================================================
// --- 10.6 WAITLIST DEMAND & SEAT CAPACITY EXPANSION AUDIT DASHBOARD ---
// ==========================================================================

/**
 * Analyzes active waitlists vs. open seat supply per cohort (term, campus location, modality, course).
 *
 * Core Business Rules:
 * 1. Modality Categories: 'Online', 'In-Person', 'Hybrid'.
 * 2. Group by cohort key: `${term}||${location}||${modalityCategory}||${course}`.
 * 3. Calculate total waitlist demand: `sum(s.activeWaitlist)`.
 * 4. Calculate total open seat supply: `sum(max(0, s.capacity - s.activeStudents))`.
 * 5. Net Unmet Demand = `totalWaitlist - totalOpenSeats`.
 * 6. Scenarios:
 *    - ABSORB (`netUnmetDemand <= 0`): Open seat supply in the same modality & location is sufficient
 *      to absorb all waitlisted students. Do NOT recommend adding sections.
 *    - ACTIONABLE (`netUnmetDemand >= viabilityThreshold`, where threshold is `avgCapacity * 0.65`):
 *      Existing sections are full/nearly full and unmet demand justifies adding +N sections:
 *      `recommendedSections = Math.max(1, Math.round(netUnmetDemand / avgCapacity))`
 *      `potentialFtes = recommendedSections * avgFtes`
 *    - MONITOR (`0 < netUnmetDemand < viabilityThreshold`): Unmet demand exists, but is below
 *      the threshold to fill an entire additional section. Monitor for further waitlist growth.
 */
function analyzeWaitlistDemand(baseSections, activeBlocks) {
  const sections = baseSections || [];
  const cohortsMap = new Map();

  let totalWaitlistedStudents = 0;
  let totalWaitlistedSections = 0;
  let totalUnmetDemand = 0;
  let totalAbsorbableWaitlist = 0;
  let totalRecommendedSections = 0;
  let totalPotentialFtes = 0.0;

  sections.forEach(sec => {
    const waitActive = Number(sec.activeWaitlist) || 0;
    const waitCap = Number(sec.waitlistCapacity) || 0;
    const act = Number(sec.activeStudents) || 0;
    const cap = Number(sec.capacity) || 0;
    const ftes = Number(sec.estimatedFtes) || 0;

    if (waitActive > 0) {
      totalWaitlistedSections++;
      totalWaitlistedStudents += waitActive;
    }

    // Determine normalized modality category
    let modality = 'In-Person';
    const locLower = (sec.location || '').toLowerCase();
    const modLower = (sec.modality || '').toLowerCase();
    if (locLower.includes('online') || modLower.includes('online')) {
      modality = 'Online';
    } else if (modLower.includes('hybrid')) {
      modality = 'Hybrid';
    }

    const term = sec.term || 'All';
    const loc = sec.location || 'All';
    const course = (sec.course || 'Unknown').trim();
    const key = `${term}||${loc}||${modality}||${course}`;

    if (!cohortsMap.has(key)) {
      cohortsMap.set(key, {
        key: key,
        term: term,
        location: loc,
        modality: modality,
        course: course,
        title: sec.title || '',
        subject: sec.subject || '',
        acc: sec.acc || '',
        sections: [],
        totalWaitlist: 0,
        totalWaitlistCapacity: 0,
        totalEnrolled: 0,
        totalCapacity: 0,
        totalOpenSeats: 0,
        totalEstimatedFtes: 0,
        sectionsWithWaitlistCount: 0,
        openSectionsCount: 0,
        fullSectionsCount: 0
      });
    }

    const c = cohortsMap.get(key);
    c.sections.push(sec);
    c.totalWaitlist += waitActive;
    c.totalWaitlistCapacity += waitCap;
    c.totalEnrolled += act;
    c.totalCapacity += cap;
    c.totalEstimatedFtes += ftes;

    const openSeats = Math.max(0, cap - act);
    c.totalOpenSeats += openSeats;

    if (waitActive > 0) c.sectionsWithWaitlistCount++;
    if (openSeats > 0) c.openSectionsCount++;
    if (cap > 0 && (act / cap) >= 0.95) c.fullSectionsCount++;
  });

  const allCohorts = [];
  const actionableCohorts = [];
  const absorbCohorts = [];
  const monitorCohorts = [];

  cohortsMap.forEach(c => {
    const secCount = c.sections.length;
    c.overallFillRate = c.totalCapacity > 0 ? (c.totalEnrolled / c.totalCapacity) * 100 : 0;
    c.avgCapacity = secCount > 0 ? Math.round(c.totalCapacity / secCount) : 30;
    c.avgFtes = secCount > 0 ? (c.totalEstimatedFtes / secCount) : 0;
    c.netUnmetDemand = c.totalWaitlist - c.totalOpenSeats;

    // Only process cohorts with waitlisted students (or display in waitlist audit)
    if (c.totalWaitlist === 0) {
      c.status = 'BALANCED';
      c.statusTier = 'balanced';
      c.statusLabel = 'No Waitlist';
      c.recommendation = 'Enrollment balanced with 0 waitlisted students.';
      c.recommendedSections = 0;
      c.potentialFtes = 0;
      return;
    }

    if (c.netUnmetDemand <= 0) {
      c.status = 'ABSORB';
      c.statusTier = 'absorb';
      c.statusLabel = 'Absorb in Open Seats';
      c.recommendation = `Open seat supply (${c.totalOpenSeats} seats across ${c.openSectionsCount} open section${c.openSectionsCount === 1 ? '' : 's'}) is sufficient to absorb all ${c.totalWaitlist} waitlisted students in this modality and location without scheduling new sections.`;
      c.recommendedSections = 0;
      c.potentialFtes = 0;
      totalAbsorbableWaitlist += c.totalWaitlist;
      absorbCohorts.push(c);
    } else {
      // Net Unmet Demand > 0
      totalUnmetDemand += c.netUnmetDemand;
      const targetCap = c.avgCapacity > 0 ? c.avgCapacity : 30;
      const viabilityThreshold = targetCap * 0.65; // ~65% fill needed to justify adding a section

      if (c.netUnmetDemand >= viabilityThreshold) {
        c.recommendedSections = Math.max(1, Math.round(c.netUnmetDemand / targetCap));
        c.status = 'ACTIONABLE';
        c.statusTier = 'actionable';
        c.statusLabel = `Add +${c.recommendedSections} Section${c.recommendedSections > 1 ? 's' : ''}`;
        c.recommendation = `High unmet demand (+${c.netUnmetDemand} waitlisted beyond available seats). Existing sections are nearly full (${c.overallFillRate.toFixed(0)}% fill). Recommend scheduling +${c.recommendedSections} additional section${c.recommendedSections > 1 ? 's' : ''}.`;
        c.potentialFtes = c.recommendedSections * c.avgFtes;

        totalRecommendedSections += c.recommendedSections;
        totalPotentialFtes += c.potentialFtes;
        actionableCohorts.push(c);
      } else {
        c.recommendedSections = 0;
        c.status = 'MONITOR';
        c.statusTier = 'monitor';
        c.statusLabel = 'Monitor Demand';
        c.recommendation = `Net unmet demand is +${c.netUnmetDemand} student${c.netUnmetDemand > 1 ? 's' : ''}, which is currently below the viability threshold (${Math.round(viabilityThreshold)} seats) to sustain an entire new section. Monitor waitlist growth.`;
        c.potentialFtes = 0;
        monitorCohorts.push(c);
      }
    }

    allCohorts.push(c);
  });

  // Sort cohorts
  allCohorts.sort((a, b) => b.netUnmetDemand - a.netUnmetDemand || b.totalWaitlist - a.totalWaitlist);
  actionableCohorts.sort((a, b) => b.netUnmetDemand - a.netUnmetDemand || b.totalWaitlist - a.totalWaitlist);
  absorbCohorts.sort((a, b) => b.totalWaitlist - a.totalWaitlist || a.course.localeCompare(b.course));
  monitorCohorts.sort((a, b) => b.netUnmetDemand - a.netUnmetDemand || a.course.localeCompare(b.course));

  return {
    totalWaitlistedStudents,
    totalWaitlistedSections,
    totalUnmetDemand,
    totalAbsorbableWaitlist,
    totalRecommendedSections,
    totalPotentialFtes,
    allCohorts,
    actionableCohorts,
    absorbCohorts,
    monitorCohorts
  };
}

/**
 * Renders the Waitlist Demand & Seat Capacity Audit Dashboard:
 * - Scope label driven by active filters
 * - 5 KPI summary cards (Waitlisted students, Unmet Demand, Recommended Sections, Potential FTES, Absorbable)
 * - Navigation tab bar (All Waitlists, Action Needed, Seats Available, Monitor)
 * - Modality filter pills (All, Online, In-Person, Hybrid)
 * - Search input for courses/titles
 * - Cohort cards with demand-supply gauges, recommendations, and collapsible section tables
 * - Bottom Schedule Grid View bar (Day View vs Room View)
 */
function renderWaitlistDashboard() {
  const container = document.getElementById('waitlist-coverage-container');
  if (!container) return;
  container.innerHTML = '';

  const analysis = appState.currentWaitlistAnalysis || analyzeWaitlistDemand(appState.sections, appState.scheduleBlocks);

  // Construct scope label from active filters
  const scopeParts = [];
  if (appState.filters.term) scopeParts.push(appState.filters.term);
  if (appState.filters.location) scopeParts.push(appState.filters.location);
  else scopeParts.push('All Campuses');

  if (appState.filters.building) scopeParts.push(`Bldg ${appState.filters.building}`);
  if (appState.filters.room) scopeParts.push(`Room ${appState.filters.room}`);
  if (appState.filters.subject.size > 0) scopeParts.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) scopeParts.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.filters.acc.size > 0) scopeParts.push(`ACC: ${Array.from(appState.filters.acc).join(', ')}`);
  if (appState.filters.modality.size > 0) scopeParts.push(`Modality: ${Array.from(appState.filters.modality).join(', ')}`);
  if (appState.filters.session.size > 0) scopeParts.push(`Session: ${Array.from(appState.filters.session).join(', ')}`);
  if (appState.filters.search) scopeParts.push(`"${appState.filters.search}"`);

  const scopeLabel = scopeParts.join(' • ');

  // 1. Header Row
  const headerRow = document.createElement('div');
  headerRow.className = 'waitlist-header';
  headerRow.innerHTML = `
    <div class="waitlist-title">
      <h3>
        <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#ea580c" stroke-width="2.2">
          <path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/>
          <circle cx="9" cy="7" r="4"/>
          <path d="M23 21v-2a4 4 0 0 0-3-3.87"/>
          <path d="M16 3.13a4 4 0 0 1 0 7.75"/>
        </svg>
        Waitlist Demand & Seat Capacity Audit: <span>${scopeLabel}</span>
      </h3>
      <p>Analyze section waitlists vs. open seat supply in the same location and modality to recommend viable section additions or absorption in open seats.</p>
    </div>
  `;
  container.appendChild(headerRow);

  // 2. Summary KPI Cards
  const summaryBar = document.createElement('div');
  summaryBar.className = 'waitlist-summary-bar';
  summaryBar.innerHTML = `
    <div class="waitlist-stat-card stat-waitlist">
      <span class="eff-stat-card-title">Waitlisted Students</span>
      <span class="eff-stat-card-value">${analysis.totalWaitlistedStudents.toLocaleString()}</span>
      <span class="eff-stat-card-sub">Across ${analysis.totalWaitlistedSections} sections with waitlists</span>
    </div>
    <div class="waitlist-stat-card stat-unmet">
      <span class="eff-stat-card-title">Net Unmet Demand</span>
      <span class="eff-stat-card-value">${analysis.totalUnmetDemand.toLocaleString()}</span>
      <span class="eff-stat-card-sub">Students waiting beyond open seat supply</span>
    </div>
    <div class="waitlist-stat-card stat-action">
      <span class="eff-stat-card-title">Recommended Additions</span>
      <span class="eff-stat-card-value" style="color:#059669;">+${analysis.totalRecommendedSections}</span>
      <span class="eff-stat-card-sub">Viable sections to schedule across ${analysis.actionableCohorts.length} cohorts</span>
    </div>
    <div class="waitlist-stat-card stat-ftes">
      <span class="eff-stat-card-title">Potential FTES Gain</span>
      <span class="eff-stat-card-value" style="color:#2563eb;">+${analysis.totalPotentialFtes.toFixed(1)}</span>
      <span class="eff-stat-card-sub">Estimated FTES productivity from added sections</span>
    </div>
    <div class="waitlist-stat-card stat-absorb">
      <span class="eff-stat-card-title">Absorbable Waitlist</span>
      <span class="eff-stat-card-value" style="color:#0284c7;">${analysis.totalAbsorbableWaitlist.toLocaleString()}</span>
      <span class="eff-stat-card-sub">${analysis.absorbCohorts.length} cohorts with open seats available</span>
    </div>
  `;
  container.appendChild(summaryBar);

  // 3. Navigation Tabs and Filter Controls
  const navBar = document.createElement('div');
  navBar.className = 'waitlist-audit-nav';

  const activeTab = appState.waitlistActiveTab || 'all';
  const activeModality = appState.waitlistModalityFilter || 'all';

  navBar.innerHTML = `
    <div class="waitlist-audit-tabs">
      <button type="button" class="waitlist-tab-btn ${activeTab === 'all' ? 'active' : ''}" data-tab="all">
        All Waitlisted <span class="waitlist-tab-badge">${analysis.allCohorts.length}</span>
      </button>
      <button type="button" class="waitlist-tab-btn ${activeTab === 'actionable' ? 'active' : ''}" data-tab="actionable" style="${activeTab === 'actionable' ? 'background:#059669; border-color:#059669;' : ''}">
        Action Needed: Add Sections <span class="waitlist-tab-badge">${analysis.actionableCohorts.length}</span>
      </button>
      <button type="button" class="waitlist-tab-btn ${activeTab === 'absorb' ? 'active' : ''}" data-tab="absorb" style="${activeTab === 'absorb' ? 'background:#0284c7; border-color:#0284c7;' : ''}">
        Seats Available: Absorb <span class="waitlist-tab-badge">${analysis.absorbCohorts.length}</span>
      </button>
      <button type="button" class="waitlist-tab-btn ${activeTab === 'monitor' ? 'active' : ''}" data-tab="monitor" style="${activeTab === 'monitor' ? 'background:#d97706; border-color:#d97706;' : ''}">
        Monitor Demand <span class="waitlist-tab-badge">${analysis.monitorCohorts.length}</span>
      </button>
    </div>

    <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
      <div class="btn-sub-toggle-group" id="waitlist-modality-group">
        <button type="button" class="btn-sub-layout-toggle ${activeModality === 'all' ? 'active' : ''}" data-mod="all">All</button>
        <button type="button" class="btn-sub-layout-toggle ${activeModality === 'Online' ? 'active' : ''}" data-mod="Online">Online</button>
        <button type="button" class="btn-sub-layout-toggle ${activeModality === 'In-Person' ? 'active' : ''}" data-mod="In-Person">In-Person</button>
        <button type="button" class="btn-sub-layout-toggle ${activeModality === 'Hybrid' ? 'active' : ''}" data-mod="Hybrid">Hybrid</button>
      </div>

      <input type="text" id="waitlist-search-input" class="form-control" placeholder="Search course or title..." value="${appState.waitlistSearchQuery || ''}" style="width: 190px; padding: 6px 10px; font-size: 12px; border-radius: 6px; border: 1px solid var(--border-color); background: var(--bg-surface); color: var(--text-primary);">
    </div>
  `;
  container.appendChild(navBar);

  // Wire Tab Buttons
  navBar.querySelectorAll('.waitlist-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.waitlistActiveTab = btn.getAttribute('data-tab');
      applyFiltersAndRender();
    });
  });

  // Wire Modality Buttons
  navBar.querySelectorAll('#waitlist-modality-group .btn-sub-layout-toggle').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.waitlistModalityFilter = btn.getAttribute('data-mod');
      applyFiltersAndRender();
    });
  });

  // Wire Search Input
  navBar.querySelector('#waitlist-search-input')?.addEventListener('input', (e) => {
    appState.waitlistSearchQuery = e.target.value.toLowerCase().trim();
    renderWaitlistDashboard();
  });

  // 4. Cohorts Grid
  let targetCohorts = analysis.allCohorts;
  if (activeTab === 'actionable') targetCohorts = analysis.actionableCohorts;
  else if (activeTab === 'absorb') targetCohorts = analysis.absorbCohorts;
  else if (activeTab === 'monitor') targetCohorts = analysis.monitorCohorts;

  if (activeModality !== 'all') {
    targetCohorts = targetCohorts.filter(c => c.modality === activeModality);
  }

  const query = appState.waitlistSearchQuery;
  if (query) {
    targetCohorts = targetCohorts.filter(c =>
      c.course.toLowerCase().includes(query) ||
      (c.title && c.title.toLowerCase().includes(query)) ||
      (c.subject && c.subject.toLowerCase().includes(query))
    );
  }

  const grid = document.createElement('div');
  grid.className = 'waitlist-cohorts-grid';

  if (targetCohorts.length === 0) {
    grid.innerHTML = `
      <div style="grid-column: 1 / -1; padding: 36px 20px; text-align: center; background: var(--bg-surface); border: 1px dashed var(--border-color); border-radius: 10px; color: var(--text-secondary);">
        <div style="font-size: 26px; margin-bottom: 8px;">✓</div>
        <div style="font-weight: 700; font-size: 14px; color: var(--text-primary); margin-bottom: 4px;">No Cohorts in Selected Category</div>
        <div style="font-size: 12px; color: var(--text-muted);">There are no waitlist cohorts matching the active criteria under current filters.</div>
      </div>
    `;
  } else {
    targetCohorts.forEach(c => {
      const card = document.createElement('div');
      card.className = 'waitlist-cohort-card';

      let badgeHtml = '';
      let bannerClass = '';
      if (c.status === 'ACTIONABLE') {
        badgeHtml = `<span class="waitlist-badge badge-actionable">+${c.recommendedSections} Section${c.recommendedSections > 1 ? 's' : ''} Recommended</span>`;
        bannerClass = 'banner-actionable';
      } else if (c.status === 'ABSORB') {
        badgeHtml = `<span class="waitlist-badge badge-absorb">Seats Available (Absorb)</span>`;
        bannerClass = 'banner-absorb';
      } else {
        badgeHtml = `<span class="waitlist-badge badge-monitor">Monitor Demand</span>`;
        bannerClass = 'banner-monitor';
      }

      // Compute visual demand vs. supply proportions
      const totalScale = Math.max(1, c.totalWaitlist + c.totalOpenSeats);
      const demandPct = Math.round((c.totalWaitlist / totalScale) * 100);
      const supplyPct = Math.max(0, 100 - demandPct);

      // Table rows for individual sections
      const sectionsRowsHtml = c.sections.map(sec => {
        const fill = Math.round(sec.fillRate * 100);
        const meetingTimes = (sec.scheduleBlocks || []).map(b => `${DAY_MAP[b.days[0]]?.short || ''} ${b.startTimeStr}`).join(', ') || 'Online / Arr';
        const roomStr = (sec.scheduleBlocks && sec.scheduleBlocks[0]?.building)
          ? `${sec.scheduleBlocks[0].building} ${sec.scheduleBlocks[0].room}`
          : (sec.location || 'Online');

        return `
          <tr data-secid="${sec.sectionUniqueId}">
            <td style="font-weight:700; font-family:var(--font-mono);">${sec.sectionName}</td>
            <td>${sec.facultyName || 'Staff'}</td>
            <td>${meetingTimes}</td>
            <td>${roomStr}</td>
            <td><strong>${sec.activeStudents}</strong> / ${sec.capacity} (${fill}%)</td>
            <td style="font-weight:700; color:${(sec.activeWaitlist || 0) > 0 ? '#ea580c' : 'var(--text-muted)'};">
              ${sec.activeWaitlist || 0} ${sec.waitlistCapacity ? `(Cap ${sec.waitlistCapacity})` : ''}
            </td>
          </tr>
        `;
      }).join('');

      card.innerHTML = `
        <div class="waitlist-card-header">
          <div>
            <span class="waitlist-course-badge">${c.course}</span>
            ${c.title ? `<div class="waitlist-course-title">${c.title}</div>` : ''}
            <div class="waitlist-card-meta">
              <span class="waitlist-tag">${c.location}</span>
              <span class="waitlist-tag" style="background:#f1f5f9; color:#0f172a;">${c.modality}</span>
              <span class="waitlist-tag">${c.sections.length} Section${c.sections.length > 1 ? 's' : ''}</span>
              ${c.term ? `<span class="waitlist-tag" style="font-weight:700; color:var(--chaffey-red);">${c.term}</span>` : ''}
            </div>
          </div>
          <div>${badgeHtml}</div>
        </div>

        <div class="waitlist-metrics-row">
          <div class="waitlist-metric-item">
            <span class="waitlist-metric-lbl">Total Waitlist</span>
            <span class="waitlist-metric-val" style="color:#ea580c;">${c.totalWaitlist}</span>
          </div>
          <div class="waitlist-metric-item">
            <span class="waitlist-metric-lbl">Open Seats</span>
            <span class="waitlist-metric-val" style="color:#059669;">${c.totalOpenSeats}</span>
          </div>
          <div class="waitlist-metric-item">
            <span class="waitlist-metric-lbl">Net Unmet Demand</span>
            <span class="waitlist-metric-val" style="color:${c.netUnmetDemand > 0 ? '#dc2626' : '#0284c7'};">
              ${c.netUnmetDemand > 0 ? `+${c.netUnmetDemand}` : 'Balanced'}
            </span>
          </div>
          <div class="waitlist-metric-item">
            <span class="waitlist-metric-lbl">Fill Rate</span>
            <span class="waitlist-metric-val">${c.overallFillRate.toFixed(0)}%</span>
          </div>
        </div>

        <div class="waitlist-gauge-container">
          <div class="waitlist-gauge-header">
            <span>Waitlist Demand: <strong>${c.totalWaitlist}</strong></span>
            <span>Open Seats Supply: <strong>${c.totalOpenSeats}</strong> (${c.openSectionsCount} open sec)</span>
          </div>
          <div class="waitlist-gauge-track">
            <div class="waitlist-gauge-demand" style="width: ${demandPct}%;" title="Waitlist Demand: ${c.totalWaitlist} (${demandPct}%)"></div>
            <div class="waitlist-gauge-supply" style="width: ${supplyPct}%;" title="Open Seats Supply: ${c.totalOpenSeats} (${supplyPct}%)"></div>
          </div>
        </div>

        <div class="waitlist-reason-banner ${bannerClass}">
          <strong>${c.status === 'ACTIONABLE' ? 'Recommendation:' : (c.status === 'ABSORB' ? 'Capacity Analysis:' : 'Observation:')}</strong>
          ${c.recommendation}
          ${c.potentialFtes > 0 ? `<div style="margin-top: 4px; font-weight: 700; color: #166534;">Projected FTES Yield: +${c.potentialFtes.toFixed(2)} FTES</div>` : ''}
        </div>

        <div>
          <button type="button" class="waitlist-toggle-sections">
            <span>View All ${c.sections.length} Section${c.sections.length > 1 ? 's' : ''}</span>
            <span class="toggle-icon">▼</span>
          </button>
          <div class="waitlist-sections-collapsible" style="display:none; margin-top:8px; overflow-x:auto;">
            <table class="waitlist-sections-table">
              <thead>
                <tr>
                  <th>Section</th>
                  <th>Faculty</th>
                  <th>Schedule</th>
                  <th>Room</th>
                  <th>Enrolled / Cap</th>
                  <th>Waitlist</th>
                </tr>
              </thead>
              <tbody>
                ${sectionsRowsHtml}
              </tbody>
            </table>
          </div>
        </div>
      `;

      // Wire accordion toggle
      const btnToggle = card.querySelector('.waitlist-toggle-sections');
      const collapsible = card.querySelector('.waitlist-sections-collapsible');
      const toggleIcon = card.querySelector('.toggle-icon');
      btnToggle?.addEventListener('click', () => {
        const isHidden = collapsible.style.display === 'none';
        collapsible.style.display = isHidden ? 'block' : 'none';
        toggleIcon.textContent = isHidden ? '▲' : '▼';
        btnToggle.style.borderStyle = isHidden ? 'solid' : 'dashed';
      });

      // Wire row clicks to section modal and popovers
      card.querySelectorAll('.waitlist-sections-table tr[data-secid]').forEach(row => {
        const secId = row.getAttribute('data-secid');
        const sec = c.sections.find(s => s.sectionUniqueId === secId);
        if (sec) {
          row.addEventListener('click', () => showSectionModal(sec));
          row.addEventListener('mouseenter', (e) => showPopover(e, sec));
          row.addEventListener('mousemove', (e) => positionPopover(e));
          row.addEventListener('mouseleave', hidePopover);
        }
      });

      grid.appendChild(card);
    });
  }

  container.appendChild(grid);

  // Bottom Grid View bar directly above the schedule grid
  container.appendChild(createDashboardGridViewBar('waitlistSubLayout', 'Waitlist Demand Audit'));
}

// ==============================================================================================
// 11.7 PROGRAM TEXTBOOK COST (ZTC / LCT / TRADITIONAL) AUDIT SUBSYSTEM
// ==============================================================================================

/**
 * Evaluates all active programs against the currently filtered schedule sections to compute
 * Zero Textbook Cost (ZTC), Low-Cost Textbook (LCT), and Traditional Cost (TRAD) metrics
 * both by Unique Required Classes and by Total Scheduled Sections, plus course-level breakdowns
 * and unscheduled (missing) course detection.
 */
function analyzeProgramTextbookCosts(matchedSections) {
  const courseSecMap = new Map();
  let overallZtc = 0;
  let overallLct = 0;
  let overallTrad = 0;

  (matchedSections || []).forEach(sec => {
    const cost = sec.textbookCost || getSectionTextbookCostStatus(sec);
    sec.textbookCost = cost;
    if (cost === 'ZTC') overallZtc++;
    else if (cost === 'LCT') overallLct++;
    else overallTrad++;

    const cKey = String(sec.course || '').trim().toUpperCase();
    if (!cKey) return;
    if (!courseSecMap.has(cKey)) courseSecMap.set(cKey, []);
    courseSecMap.get(cKey).push(sec);
  });

  const programStatsList = [];
  const programMap = new Map();
  const activeProgFilter = appState.filters.program;

  if (appState.programs && appState.programs.size > 0) {
    appState.programs.forEach(prog => {
      if (activeProgFilter && activeProgFilter.size > 0 && !activeProgFilter.has(prog.id)) return;

      const requiredCourses = Array.from(prog.courses || []).sort();
      const totalRequired = requiredCourses.length;
      if (totalRequired === 0) return;

      let scheduledCourseCount = 0;
      let uniqueZtcCount = 0;
      let uniqueLctBestCount = 0;
      let uniqueLctAnyCount = 0;
      let uniqueTradOnlyCount = 0;
      let uniqueTradAnyCount = 0;

      // Track deduplicated sections across all required courses in this program
      const seenProgramSecIds = new Set();
      let secZtcCount = 0;
      let secLctCount = 0;
      let secTradCount = 0;

      const courseDetails = requiredCourses.map(reqCourse => {
        const secs = getMatchingScheduledSectionsForProgramCourse(reqCourse, courseSecMap);
        const totalSecs = secs.length;
        const isScheduled = totalSecs > 0;

        let cZtc = 0;
        let cLct = 0;
        let cTrad = 0;
        let courseTitle = '';

        secs.forEach(s => {
          const status = s.textbookCost || getSectionTextbookCostStatus(s);
          if (status === 'ZTC') cZtc++;
          else if (status === 'LCT') cLct++;
          else cTrad++;
          if (!courseTitle && s.title) courseTitle = s.title;

          if (!seenProgramSecIds.has(s.sectionUniqueId)) {
            seenProgramSecIds.add(s.sectionUniqueId);
            if (status === 'ZTC') secZtcCount++;
            else if (status === 'LCT') secLctCount++;
            else secTradCount++;
          }
        });

        const hasZtc = cZtc > 0;
        const hasLct = cLct > 0;
        const hasTrad = cTrad > 0;

        let bestCostTier = 'UNSCHEDULED';
        if (isScheduled) {
          scheduledCourseCount++;
          if (hasZtc) {
            bestCostTier = 'ZTC';
            uniqueZtcCount++;
          } else if (hasLct) {
            bestCostTier = 'LCT';
            uniqueLctBestCount++;
          } else {
            bestCostTier = 'TRAD';
            uniqueTradOnlyCount++;
          }
          if (hasLct) uniqueLctAnyCount++;
          if (hasTrad) uniqueTradAnyCount++;
        }

        return {
          course: reqCourse,
          title: courseTitle,
          isScheduled,
          sections: secs,
          totalSections: totalSecs,
          ztcCount: cZtc,
          lctCount: cLct,
          tradCount: cTrad,
          ztcPct: isScheduled ? (cZtc / totalSecs) * 100 : 0,
          lctPct: isScheduled ? (cLct / totalSecs) * 100 : 0,
          tradPct: isScheduled ? (cTrad / totalSecs) * 100 : 0,
          hasZtc,
          hasLct,
          hasTrad,
          bestCostTier
        };
      });

      const unscheduledCourseCount = totalRequired - scheduledCourseCount;
      const totalSections = seenProgramSecIds.size;

      const stat = {
        id: prog.id,
        code: prog.code,
        title: prog.title,
        isAssociate: prog.isAssociate,
        totalRequired,
        scheduledCourseCount,
        unscheduledCourseCount,
        unscheduledPct: (unscheduledCourseCount / totalRequired) * 100,
        // Unique classes percentages (denominator = totalRequired)
        uniqueZtcCount,
        uniqueZtcPct: (uniqueZtcCount / totalRequired) * 100,
        uniqueLctBestCount,
        uniqueLctBestPct: (uniqueLctBestCount / totalRequired) * 100,
        uniqueLctAnyCount,
        uniqueLctAnyPct: (uniqueLctAnyCount / totalRequired) * 100,
        uniqueTradOnlyCount,
        uniqueTradOnlyPct: (uniqueTradOnlyCount / totalRequired) * 100,
        uniqueTradAnyCount,
        // Sections percentages (denominator = totalSections)
        totalSections,
        secZtcCount,
        secLctCount,
        secTradCount,
        secZtcPct: totalSections > 0 ? (secZtcCount / totalSections) * 100 : 0,
        secLctPct: totalSections > 0 ? (secLctCount / totalSections) * 100 : 0,
        secTradPct: totalSections > 0 ? (secTradCount / totalSections) * 100 : 0,
        courses: courseDetails
      };

      programStatsList.push(stat);
      programMap.set(prog.id, stat);
    });
  }

  // Default sort: descending by ZTC % (unique classes), then section ZTC %, then unique ZTC count, then title
  programStatsList.sort((a, b) => {
    if (Math.abs(b.uniqueZtcPct - a.uniqueZtcPct) > 0.01) return b.uniqueZtcPct - a.uniqueZtcPct;
    if (Math.abs(b.secZtcPct - a.secZtcPct) > 0.01) return b.secZtcPct - a.secZtcPct;
    if (b.uniqueZtcCount !== a.uniqueZtcCount) return b.uniqueZtcCount - a.uniqueZtcCount;
    return a.title.localeCompare(b.title);
  });

  const overallTotalSections = overallZtc + overallLct + overallTrad;
  const fullZtcProgramsCount = programStatsList.filter(p => p.totalRequired > 0 && p.uniqueZtcCount === p.totalRequired).length;
  const highZtcProgramsCount = programStatsList.filter(p => p.uniqueZtcPct >= 75).length;

  return {
    programs: programStatsList,
    programMap,
    overallTotalSections,
    overallZtc,
    overallLct,
    overallTrad,
    overallZtcPct: overallTotalSections > 0 ? (overallZtc / overallTotalSections) * 100 : 0,
    overallLctPct: overallTotalSections > 0 ? (overallLct / overallTotalSections) * 100 : 0,
    overallTradPct: overallTotalSections > 0 ? (overallTrad / overallTotalSections) * 100 : 0,
    fullZtcProgramsCount,
    highZtcProgramsCount
  };
}

/**
 * Exports the current Program Textbook Cost (ZTC / LCT / Traditional) analysis table as CSV.
 */
function exportZtcAuditCsv(analysis) {
  if (!analysis || !analysis.programs || analysis.programs.length === 0) {
    showToast('No program textbook cost data to export.');
    setTimeout(hideToast, 2500);
    return;
  }

  const headers = [
    'Program Code', 'Program Title', 'Degree Type', 'Required Courses', 'Scheduled Courses', 'Not Scheduled Courses', 'Not Scheduled %',
    'Unique Classes ZTC Count', 'Unique Classes ZTC %', 'Unique Classes LCT (No ZTC) Count', 'Unique Classes LCT (No ZTC) %',
    'Unique Classes Trad Only Count', 'Unique Classes Trad Only %',
    'Total Sections', 'Sections ZTC Count', 'Sections ZTC %', 'Sections LCT Count', 'Sections LCT %', 'Sections Trad Count', 'Sections Trad %',
    'Traditional-Only Courses (No ZTC/LCT)', 'Not Scheduled Courses List'
  ];

  const rows = analysis.programs.map(p => {
    const tradOnlyList = p.courses.filter(c => c.bestCostTier === 'TRAD').map(c => c.course).join('; ');
    const missingList = p.courses.filter(c => !c.isScheduled).map(c => c.course).join('; ');
    return [
      `"${p.code}"`,
      `"${(p.title || '').replace(/"/g, '""')}"`,
      `"${p.isAssociate ? 'Associate Degree' : 'Certificate'}"`,
      p.totalRequired,
      p.scheduledCourseCount,
      p.unscheduledCourseCount,
      `"${p.unscheduledPct.toFixed(1)}%"`,
      p.uniqueZtcCount,
      `"${p.uniqueZtcPct.toFixed(1)}%"`,
      p.uniqueLctBestCount,
      `"${p.uniqueLctBestPct.toFixed(1)}%"`,
      p.uniqueTradOnlyCount,
      `"${p.uniqueTradOnlyPct.toFixed(1)}%"`,
      p.totalSections,
      p.secZtcCount,
      `"${p.secZtcPct.toFixed(1)}%"`,
      p.secLctCount,
      `"${p.secLctPct.toFixed(1)}%"`,
      p.secTradCount,
      `"${p.secTradPct.toFixed(1)}%"`,
      `"${tradOnlyList}"`,
      `"${missingList}"`
    ].join(',');
  });

  const csvContent = 'data:text/csv;charset=utf-8,' + [headers.join(','), ...rows].join('\n');
  const link = document.createElement('a');
  link.setAttribute('href', encodeURI(csvContent));
  const termSuffix = appState.filters.term ? `_${appState.filters.term.replace('/', '-')}` : '';
  const locSuffix = appState.filters.location ? `_${appState.filters.location.replace(/\s+/g, '_')}` : '';
  link.setAttribute('download', `Chaffey_Program_ZTC_Audit${locSuffix}${termSuffix}_${new Date().toISOString().slice(0, 10)}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

/**
 * Renders the Program Textbook Cost (ZTC / LCT / Traditional) Audit Dashboard.
 */
function renderZtcDashboard() {
  const container = document.getElementById('ztc-coverage-container');
  if (!container) return;

  const analysis = appState.currentZtcAnalysis || analyzeProgramTextbookCosts(appState.filteredSections);
  container.innerHTML = '';

  const termStr = appState.filters.term || 'All Terms';
  const locStr = appState.filters.location || 'District-Wide (All Campuses)';
  const metricMode = appState.ztcMetricMode || 'both';
  const sortBy = appState.ztcSortBy || 'unique_ztc_desc';
  const degreeFilter = appState.ztcDegreeFilter || 'all';

  // 1. Header
  const header = document.createElement('div');
  header.className = 'ztc-header';
  header.innerHTML = `
    <div class="ztc-title-group">
      <h2>
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"/><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"/></svg>
        Program Textbook Cost Audit (ZTC / LCT / Traditional)
      </h2>
      <p>
        Evaluates Zero Textbook Cost (<strong>ZTC</strong>), Low-Cost Textbook (<strong>LCT</strong>), and <strong>Traditional</strong> (including unknown) offerings from Section Traits for <strong>${locStr}</strong> (${termStr}).
      </p>
    </div>
    <div class="ztc-header-actions">
      <div class="btn-sub-toggle-group" id="ztc-metric-mode-group" title="Toggle how percentages are displayed in the ranking table">
        <button type="button" class="btn-sub-layout-toggle ${metricMode === 'both' ? 'active' : ''}" data-metric="both">Both Metrics</button>
        <button type="button" class="btn-sub-layout-toggle ${metricMode === 'unique' ? 'active' : ''}" data-metric="unique">Unique Classes %</button>
        <button type="button" class="btn-sub-layout-toggle ${metricMode === 'sections' ? 'active' : ''}" data-metric="sections">Sections %</button>
      </div>
      <button type="button" class="btn btn-sm btn-outline" id="btn-export-ztc-csv" title="Download program ZTC/LCT/Traditional audit as CSV">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
        Export CSV
      </button>
    </div>
  `;
  container.appendChild(header);

  header.querySelectorAll('#ztc-metric-mode-group .btn-sub-layout-toggle').forEach(btn => {
    btn.addEventListener('click', () => {
      appState.ztcMetricMode = btn.getAttribute('data-metric');
      if (appState.ztcMetricMode === 'sections' && appState.ztcSortBy === 'unique_ztc_desc') {
        appState.ztcSortBy = 'sec_ztc_desc';
      } else if (appState.ztcMetricMode === 'unique' && appState.ztcSortBy === 'sec_ztc_desc') {
        appState.ztcSortBy = 'unique_ztc_desc';
      }
      renderZtcDashboard();
    });
  });

  header.querySelector('#btn-export-ztc-csv')?.addEventListener('click', () => exportZtcAuditCsv(analysis));

  // Guard if no program curriculum data is loaded
  if (!appState.programs || appState.programs.size === 0) {
    const emptyBox = document.createElement('div');
    emptyBox.className = 'ztc-empty-state';
    emptyBox.innerHTML = `
      <strong>No Active Program Curriculum Data Loaded</strong>
      <p>Upload a <code>Program Summary*.csv</code> file to evaluate program-level ZTC, LCT, and Traditional textbook offerings.</p>
    `;
    container.appendChild(emptyBox);
    container.appendChild(createDashboardGridViewBar('ztcSubLayout', 'ZTC / Textbook Cost Audit'));
    return;
  }

  // 2. Executive KPI Summary Bar
  const kpiBar = document.createElement('div');
  kpiBar.className = 'ztc-kpi-bar';
  kpiBar.innerHTML = `
    <div class="ztc-kpi-card kpi-programs">
      <div class="ztc-kpi-label">Programs Audited</div>
      <div class="ztc-kpi-value">${analysis.programs.length}</div>
      <div class="ztc-kpi-sub">${analysis.fullZtcProgramsCount} at 100% ZTC · ${analysis.highZtcProgramsCount} at ≥75% ZTC</div>
    </div>
    <div class="ztc-kpi-card kpi-ztc">
      <div class="ztc-kpi-label">ZTC Sections (Zero Cost)</div>
      <div class="ztc-kpi-value" style="color: #059669;">${Math.round(analysis.overallZtcPct)}%</div>
      <div class="ztc-kpi-sub">${analysis.overallZtc.toLocaleString()} of ${analysis.overallTotalSections.toLocaleString()} sections</div>
    </div>
    <div class="ztc-kpi-card kpi-lct">
      <div class="ztc-kpi-label">LCT Sections (Low Cost)</div>
      <div class="ztc-kpi-value" style="color: #0284c7;">${Math.round(analysis.overallLctPct)}%</div>
      <div class="ztc-kpi-sub">${analysis.overallLct.toLocaleString()} of ${analysis.overallTotalSections.toLocaleString()} sections</div>
    </div>
    <div class="ztc-kpi-card kpi-trad">
      <div class="ztc-kpi-label">Traditional / Unknown</div>
      <div class="ztc-kpi-value" style="color: #d97706;">${Math.round(analysis.overallTradPct)}%</div>
      <div class="ztc-kpi-sub">${analysis.overallTrad.toLocaleString()} of ${analysis.overallTotalSections.toLocaleString()} sections</div>
    </div>
  `;
  container.appendChild(kpiBar);

  // 3. Selected Program Course-by-Course Breakdown Panel (if a program is selected)
  const selectedProg = appState.ztcSelectedProgram ? analysis.programMap.get(appState.ztcSelectedProgram) : null;
  if (selectedProg) {
    const detailPanel = document.createElement('div');
    detailPanel.className = 'ztc-detail-panel';
    detailPanel.id = 'ztc-detail-panel';

    const activeCourseTab = appState.ztcCourseTab || 'all';
    const selectedCourseNorm = (appState.ztcSelectedCourse || '').toUpperCase();

    const tradOnlyCourses = selectedProg.courses.filter(c => c.bestCostTier === 'TRAD');
    const unscheduledCourses = selectedProg.courses.filter(c => !c.isScheduled);
    const ztcCourses = selectedProg.courses.filter(c => c.hasZtc);
    const lctCourses = selectedProg.courses.filter(c => c.hasLct);

    let visibleCourses = selectedProg.courses;
    if (activeCourseTab === 'trad_only') visibleCourses = tradOnlyCourses;
    else if (activeCourseTab === 'unscheduled') visibleCourses = unscheduledCourses;
    else if (activeCourseTab === 'ztc') visibleCourses = ztcCourses;
    else if (activeCourseTab === 'lct') visibleCourses = lctCourses;

    // Sort courses: Traditional-only gaps first, then Not Scheduled, then LCT-only, then ZTC (or alphabetical within group)
    const tierOrder = { TRAD: 0, UNSCHEDULED: 1, LCT: 2, ZTC: 3 };
    visibleCourses = [...visibleCourses].sort((a, b) => {
      if (activeCourseTab === 'all') {
        const d = (tierOrder[a.bestCostTier] ?? 9) - (tierOrder[b.bestCostTier] ?? 9);
        if (d !== 0) return d;
      }
      return a.course.localeCompare(b.course);
    });

    const courseRowsHtml = visibleCourses.length === 0
      ? `<tr><td colspan="7" style="text-align:center; padding:24px; color:var(--text-muted);">No required courses match this filter tab.</td></tr>`
      : visibleCourses.map(c => {
          const isCourseSelected = selectedCourseNorm && selectedCourseNorm === c.course;
          let statusBadge = '';
          let rowClass = '';
          if (!c.isScheduled) {
            statusBadge = `<span class="ztc-status-badge status-unscheduled">Not Scheduled</span>`;
            rowClass = 'ztc-row-unscheduled';
          } else if (c.bestCostTier === 'TRAD') {
            statusBadge = `<span class="ztc-status-badge status-trad-gap">No ZTC / LCT (Trad Only)</span>`;
            rowClass = 'ztc-row-trad-gap';
          } else if (c.bestCostTier === 'LCT') {
            statusBadge = `<span class="ztc-status-badge status-lct">LCT Available (No ZTC)</span>`;
          } else {
            statusBadge = `<span class="ztc-status-badge status-ztc">ZTC Available</span>`;
          }

          const distBarHtml = c.isScheduled
            ? `<div class="ztc-stacked-bar" title="ZTC: ${Math.round(c.ztcPct)}% | LCT: ${Math.round(c.lctPct)}% | Traditional: ${Math.round(c.tradPct)}%">
                 ${c.ztcPct > 0 ? `<div class="ztc-bar-seg seg-ztc" style="width:${c.ztcPct.toFixed(1)}%"></div>` : ''}
                 ${c.lctPct > 0 ? `<div class="ztc-bar-seg seg-lct" style="width:${c.lctPct.toFixed(1)}%"></div>` : ''}
                 ${c.tradPct > 0 ? `<div class="ztc-bar-seg seg-trad" style="width:${c.tradPct.toFixed(1)}%"></div>` : ''}
               </div>`
            : `<div class="ztc-stacked-bar bar-empty" title="Not scheduled in current filter scope"></div>`;

          return `
            <tr class="ztc-course-row ${rowClass} ${isCourseSelected ? 'ztc-row-active' : ''}" data-course="${c.course}" data-scheduled="${c.isScheduled ? '1' : '0'}">
              <td>
                <div class="ztc-course-code">${c.course}</div>
                ${c.title ? `<div class="ztc-course-title">${c.title}</div>` : ''}
              </td>
              <td>${statusBadge}</td>
              <td style="text-align:center; font-weight:700; font-family:var(--font-mono);">${c.totalSections}</td>
              <td class="ztc-num-cell cell-ztc">
                ${c.isScheduled ? `<strong>${Math.round(c.ztcPct)}%</strong> <span class="ztc-frac">(${c.ztcCount}/${c.totalSections})</span>` : '<span class="ztc-muted">—</span>'}
              </td>
              <td class="ztc-num-cell cell-lct">
                ${c.isScheduled ? `<strong>${Math.round(c.lctPct)}%</strong> <span class="ztc-frac">(${c.lctCount}/${c.totalSections})</span>` : '<span class="ztc-muted">—</span>'}
              </td>
              <td class="ztc-num-cell cell-trad">
                ${c.isScheduled ? `<strong>${Math.round(c.tradPct)}%</strong> <span class="ztc-frac">(${c.tradCount}/${c.totalSections})</span>` : '<span class="ztc-muted">—</span>'}
              </td>
              <td style="min-width:120px;">${distBarHtml}</td>
            </tr>
          `;
        }).join('');

    detailPanel.innerHTML = `
      <div class="ztc-detail-header">
        <div>
          <div class="ztc-detail-eyebrow">
            <span class="ztc-prog-code-pill">${selectedProg.code}</span>
            <span class="ztc-degree-pill">${selectedProg.isAssociate ? 'Associate Degree' : 'Certificate'}</span>
            <span class="ztc-req-pill">${selectedProg.totalRequired} Required Classes · ${selectedProg.totalSections} Sections</span>
          </div>
          <h3 class="ztc-detail-title">${selectedProg.title}</h3>
        </div>
        <div class="ztc-detail-actions">
          ${selectedCourseNorm ? `<button type="button" class="btn btn-sm btn-outline" id="btn-ztc-clear-course">Showing ${selectedCourseNorm} in Grid &times;</button>` : ''}
          <button type="button" class="btn btn-sm btn-outline" id="btn-ztc-close-detail">Close Breakdown &times;</button>
        </div>
      </div>

      <div class="ztc-dual-summary-grid">
        <div class="ztc-summary-box">
          <div class="ztc-summary-box-title">Unique Required Classes (${selectedProg.totalRequired} Total)</div>
          <div class="ztc-summary-pills">
            <span class="ztc-metric-pill pill-ztc"><strong>${Math.round(selectedProg.uniqueZtcPct)}%</strong> ZTC (${selectedProg.uniqueZtcCount}/${selectedProg.totalRequired})</span>
            <span class="ztc-metric-pill pill-lct"><strong>${Math.round(selectedProg.uniqueLctBestPct)}%</strong> LCT Only (${selectedProg.uniqueLctBestCount}/${selectedProg.totalRequired})</span>
            <span class="ztc-metric-pill pill-trad"><strong>${Math.round(selectedProg.uniqueTradOnlyPct)}%</strong> Trad Only (${selectedProg.uniqueTradOnlyCount}/${selectedProg.totalRequired})</span>
            <span class="ztc-metric-pill pill-missing"><strong>${Math.round(selectedProg.unscheduledPct)}%</strong> Not Scheduled (${selectedProg.unscheduledCourseCount}/${selectedProg.totalRequired})</span>
          </div>
          <div class="ztc-stacked-bar ztc-stacked-bar-lg">
            ${selectedProg.uniqueZtcPct > 0 ? `<div class="ztc-bar-seg seg-ztc" style="width:${selectedProg.uniqueZtcPct.toFixed(1)}%" title="ZTC: ${selectedProg.uniqueZtcCount}/${selectedProg.totalRequired}"></div>` : ''}
            ${selectedProg.uniqueLctBestPct > 0 ? `<div class="ztc-bar-seg seg-lct" style="width:${selectedProg.uniqueLctBestPct.toFixed(1)}%" title="LCT Only: ${selectedProg.uniqueLctBestCount}/${selectedProg.totalRequired}"></div>` : ''}
            ${selectedProg.uniqueTradOnlyPct > 0 ? `<div class="ztc-bar-seg seg-trad" style="width:${selectedProg.uniqueTradOnlyPct.toFixed(1)}%" title="Traditional Only: ${selectedProg.uniqueTradOnlyCount}/${selectedProg.totalRequired}"></div>` : ''}
            ${selectedProg.unscheduledPct > 0 ? `<div class="ztc-bar-seg seg-missing" style="width:${selectedProg.unscheduledPct.toFixed(1)}%" title="Not Scheduled: ${selectedProg.unscheduledCourseCount}/${selectedProg.totalRequired}"></div>` : ''}
          </div>
        </div>

        <div class="ztc-summary-box">
          <div class="ztc-summary-box-title">All Scheduled Sections (${selectedProg.totalSections} Total)</div>
          <div class="ztc-summary-pills">
            <span class="ztc-metric-pill pill-ztc"><strong>${Math.round(selectedProg.secZtcPct)}%</strong> ZTC (${selectedProg.secZtcCount}/${selectedProg.totalSections})</span>
            <span class="ztc-metric-pill pill-lct"><strong>${Math.round(selectedProg.secLctPct)}%</strong> LCT (${selectedProg.secLctCount}/${selectedProg.totalSections})</span>
            <span class="ztc-metric-pill pill-trad"><strong>${Math.round(selectedProg.secTradPct)}%</strong> Traditional (${selectedProg.secTradCount}/${selectedProg.totalSections})</span>
          </div>
          <div class="ztc-stacked-bar ztc-stacked-bar-lg">
            ${selectedProg.secZtcPct > 0 ? `<div class="ztc-bar-seg seg-ztc" style="width:${selectedProg.secZtcPct.toFixed(1)}%" title="ZTC Sections: ${selectedProg.secZtcCount}/${selectedProg.totalSections}"></div>` : ''}
            ${selectedProg.secLctPct > 0 ? `<div class="ztc-bar-seg seg-lct" style="width:${selectedProg.secLctPct.toFixed(1)}%" title="LCT Sections: ${selectedProg.secLctCount}/${selectedProg.totalSections}"></div>` : ''}
            ${selectedProg.secTradPct > 0 ? `<div class="ztc-bar-seg seg-trad" style="width:${selectedProg.secTradPct.toFixed(1)}%" title="Traditional Sections: ${selectedProg.secTradCount}/${selectedProg.totalSections}"></div>` : ''}
          </div>
        </div>
      </div>

      <div class="ztc-course-tabs">
        <button type="button" class="ztc-tab-btn ${activeCourseTab === 'all' ? 'active' : ''}" data-ctab="all">
          All Required <span class="ztc-tab-count">${selectedProg.totalRequired}</span>
        </button>
        <button type="button" class="ztc-tab-btn tab-trad ${activeCourseTab === 'trad_only' ? 'active' : ''}" data-ctab="trad_only">
          No ZTC / LCT (Trad Only) <span class="ztc-tab-count">${tradOnlyCourses.length}</span>
        </button>
        <button type="button" class="ztc-tab-btn tab-missing ${activeCourseTab === 'unscheduled' ? 'active' : ''}" data-ctab="unscheduled">
          Not Scheduled <span class="ztc-tab-count">${unscheduledCourses.length}</span>
        </button>
        <button type="button" class="ztc-tab-btn tab-ztc ${activeCourseTab === 'ztc' ? 'active' : ''}" data-ctab="ztc">
          Has ZTC <span class="ztc-tab-count">${ztcCourses.length}</span>
        </button>
        <button type="button" class="ztc-tab-btn tab-lct ${activeCourseTab === 'lct' ? 'active' : ''}" data-ctab="lct">
          Has LCT <span class="ztc-tab-count">${lctCourses.length}</span>
        </button>
      </div>

      <div class="ztc-table-scroll">
        <table class="ztc-course-table">
          <thead>
            <tr>
              <th>Required Course</th>
              <th>Textbook Status</th>
              <th style="text-align:center;">Sections</th>
              <th>ZTC Offerings</th>
              <th>LCT Offerings</th>
              <th>Traditional Offerings</th>
              <th>Cost Split</th>
            </tr>
          </thead>
          <tbody>
            ${courseRowsHtml}
          </tbody>
        </table>
      </div>
      <div class="ztc-detail-hint">Tip: Click any scheduled course row to isolate its sections in the schedule grid below.</div>
    `;

    container.appendChild(detailPanel);

    detailPanel.querySelector('#btn-ztc-close-detail')?.addEventListener('click', () => {
      appState.ztcSelectedProgram = '';
      appState.ztcSelectedCourse = '';
      appState.ztcCourseTab = 'all';
      applyFiltersAndRender();
    });

    detailPanel.querySelector('#btn-ztc-clear-course')?.addEventListener('click', () => {
      appState.ztcSelectedCourse = '';
      applyFiltersAndRender();
    });

    detailPanel.querySelectorAll('.ztc-tab-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        appState.ztcCourseTab = btn.getAttribute('data-ctab');
        appState.ztcSelectedCourse = '';
        applyFiltersAndRender();
      });
    });

    detailPanel.querySelectorAll('.ztc-course-row[data-scheduled="1"]').forEach(row => {
      row.addEventListener('click', () => {
        const course = row.getAttribute('data-course');
        appState.ztcSelectedCourse = (appState.ztcSelectedCourse === course) ? '' : course;
        applyFiltersAndRender();
      });
    });
  }

  // 4. All-Programs Ranking Table Card
  const tableCard = document.createElement('div');
  tableCard.className = 'ztc-ranking-card';

  tableCard.innerHTML = `
    <div class="ztc-ranking-toolbar">
      <div class="ztc-ranking-title-wrap">
        <h3>Programs Ranked by ZTC Offerings</h3>
        <span class="ztc-ranking-legend">
          Click any program to inspect required courses, Traditional-only gaps, and unscheduled classes.
        </span>
      </div>
      <div class="ztc-ranking-controls">
        <input type="text" id="ztc-search-input" class="form-control ztc-search-input" placeholder="Search program or course..." value="${appState.ztcSearchQuery || ''}">
        <select id="ztc-degree-filter" class="form-select ztc-select">
          <option value="all" ${degreeFilter === 'all' ? 'selected' : ''}>All Programs</option>
          <option value="associate" ${degreeFilter === 'associate' ? 'selected' : ''}>Associate Degrees</option>
          <option value="certificate" ${degreeFilter === 'certificate' ? 'selected' : ''}>Certificates</option>
        </select>
        <select id="ztc-sort-select" class="form-select ztc-select">
          <option value="unique_ztc_desc" ${sortBy === 'unique_ztc_desc' ? 'selected' : ''}>Sort: ZTC % (Unique Classes) ↓</option>
          <option value="sec_ztc_desc" ${sortBy === 'sec_ztc_desc' ? 'selected' : ''}>Sort: ZTC % (Sections) ↓</option>
          <option value="lct_desc" ${sortBy === 'lct_desc' ? 'selected' : ''}>Sort: LCT % ↓</option>
          <option value="trad_desc" ${sortBy === 'trad_desc' ? 'selected' : ''}>Sort: Traditional % ↓</option>
          <option value="unscheduled_desc" ${sortBy === 'unscheduled_desc' ? 'selected' : ''}>Sort: Not Scheduled ↓</option>
          <option value="title_asc" ${sortBy === 'title_asc' ? 'selected' : ''}>Sort: Program Title A–Z</option>
        </select>
      </div>
    </div>

    <div class="ztc-table-scroll">
      <table class="ztc-ranking-table">
        <thead>
          <tr>
            <th>Program</th>
            <th class="col-ztc">ZTC (Zero Cost)</th>
            <th class="col-lct">LCT (Low Cost)</th>
            <th class="col-trad">Traditional / Unknown</th>
            <th class="col-missing">Not Scheduled</th>
            <th style="width:92px; text-align:right;">Details</th>
          </tr>
        </thead>
        <tbody id="ztc-ranking-tbody"></tbody>
      </table>
    </div>
  `;

  container.appendChild(tableCard);

  const tbody = tableCard.querySelector('#ztc-ranking-tbody');

  function renderRankingRows() {
    if (!tbody) return;
    const q = (appState.ztcSearchQuery || '').toLowerCase().trim();
    const deg = appState.ztcDegreeFilter || 'all';
    const currentSort = appState.ztcSortBy || 'unique_ztc_desc';
    const currentMetric = appState.ztcMetricMode || 'both';

    let list = analysis.programs.filter(p => {
      if (deg === 'associate' && !p.isAssociate) return false;
      if (deg === 'certificate' && p.isAssociate) return false;
      if (q) {
        const matchProg = p.title.toLowerCase().includes(q) || p.code.toLowerCase().includes(q) || p.id.toLowerCase().includes(q);
        const matchCourse = p.courses.some(c => c.course.toLowerCase().includes(q));
        if (!matchProg && !matchCourse) return false;
      }
      return true;
    });

    list = [...list].sort((a, b) => {
      if (currentSort === 'sec_ztc_desc') {
        if (Math.abs(b.secZtcPct - a.secZtcPct) > 0.01) return b.secZtcPct - a.secZtcPct;
        if (Math.abs(b.uniqueZtcPct - a.uniqueZtcPct) > 0.01) return b.uniqueZtcPct - a.uniqueZtcPct;
        return a.title.localeCompare(b.title);
      }
      if (currentSort === 'lct_desc') {
        const diff = currentMetric === 'sections' ? (b.secLctPct - a.secLctPct) : (b.uniqueLctBestPct - a.uniqueLctBestPct);
        if (Math.abs(diff) > 0.01) return diff;
        return b.uniqueLctAnyPct - a.uniqueLctAnyPct;
      }
      if (currentSort === 'trad_desc') {
        const diff = currentMetric === 'sections' ? (b.secTradPct - a.secTradPct) : (b.uniqueTradOnlyPct - a.uniqueTradOnlyPct);
        if (Math.abs(diff) > 0.01) return diff;
        return b.secTradPct - a.secTradPct;
      }
      if (currentSort === 'unscheduled_desc') {
        if (b.unscheduledCourseCount !== a.unscheduledCourseCount) return b.unscheduledCourseCount - a.unscheduledCourseCount;
        return b.unscheduledPct - a.unscheduledPct;
      }
      if (currentSort === 'title_asc') {
        return a.title.localeCompare(b.title);
      }
      // Default: unique_ztc_desc
      if (Math.abs(b.uniqueZtcPct - a.uniqueZtcPct) > 0.01) return b.uniqueZtcPct - a.uniqueZtcPct;
      if (Math.abs(b.secZtcPct - a.secZtcPct) > 0.01) return b.secZtcPct - a.secZtcPct;
      if (b.uniqueZtcCount !== a.uniqueZtcCount) return b.uniqueZtcCount - a.uniqueZtcCount;
      return a.title.localeCompare(b.title);
    });

    if (list.length === 0) {
      tbody.innerHTML = `<tr><td colspan="6" style="text-align:center; padding:28px; color:var(--text-muted);">No programs match the current search or filter criteria.</td></tr>`;
      return;
    }

    function renderCostCell(uniquePct, uniqueCount, totalReq, secPct, secCount, totalSecs, colorClass, uniqueTooltip) {
      const uPctRound = Math.round(uniquePct);
      const sPctRound = Math.round(secPct);
      const barPct = currentMetric === 'sections' ? secPct : uniquePct;

      if (currentMetric === 'unique') {
        return `
          <div class="ztc-cell-stack" title="${uniqueTooltip}">
            <div class="ztc-cell-primary ${colorClass}">
              <strong>${uPctRound}%</strong>
              <span class="ztc-cell-frac">${uniqueCount}/${totalReq} cls</span>
            </div>
            <div class="ztc-mini-track"><div class="ztc-mini-fill fill-${colorClass}" style="width:${Math.min(100, barPct).toFixed(1)}%"></div></div>
          </div>
        `;
      }
      if (currentMetric === 'sections') {
        return `
          <div class="ztc-cell-stack">
            <div class="ztc-cell-primary ${colorClass}">
              <strong>${totalSecs > 0 ? sPctRound + '%' : '—'}</strong>
              <span class="ztc-cell-frac">${secCount}/${totalSecs} sec</span>
            </div>
            <div class="ztc-mini-track"><div class="ztc-mini-fill fill-${colorClass}" style="width:${Math.min(100, barPct).toFixed(1)}%"></div></div>
          </div>
        `;
      }
      // 'both'
      return `
        <div class="ztc-cell-stack" title="${uniqueTooltip}">
          <div class="ztc-cell-primary ${colorClass}">
            <strong>${uPctRound}%</strong>
            <span class="ztc-cell-frac">${uniqueCount}/${totalReq} cls</span>
          </div>
          <div class="ztc-cell-secondary">
            <span>Sec: <strong>${totalSecs > 0 ? sPctRound + '%' : '—'}</strong> (${secCount}/${totalSecs})</span>
          </div>
          <div class="ztc-mini-track"><div class="ztc-mini-fill fill-${colorClass}" style="width:${Math.min(100, barPct).toFixed(1)}%"></div></div>
        </div>
      `;
    }

    tbody.innerHTML = list.map(p => {
      const isSelected = appState.ztcSelectedProgram === p.id;
      const lctTooltip = p.uniqueLctAnyCount !== p.uniqueLctBestCount
        ? `Unique classes with LCT (and no ZTC): ${p.uniqueLctBestCount}/${p.totalRequired}. Total classes with any LCT section: ${p.uniqueLctAnyCount}/${p.totalRequired}.`
        : `Unique classes with LCT (and no ZTC): ${p.uniqueLctBestCount}/${p.totalRequired}.`;

      return `
        <tr class="ztc-prog-row ${isSelected ? 'ztc-prog-row-selected' : ''}" data-progid="${p.id.replace(/"/g, '&quot;')}">
          <td>
            <div class="ztc-prog-name-wrap">
              <span class="ztc-prog-code-pill">${p.code}</span>
              <span class="ztc-prog-title">${p.title}</span>
            </div>
            <div class="ztc-prog-meta">
              <span>${p.isAssociate ? 'Associate' : 'Certificate'}</span>
              <span>·</span>
              <span>${p.scheduledCourseCount}/${p.totalRequired} classes scheduled</span>
              <span>·</span>
              <span>${p.totalSections} sections</span>
            </div>
          </td>
          <td>${renderCostCell(p.uniqueZtcPct, p.uniqueZtcCount, p.totalRequired, p.secZtcPct, p.secZtcCount, p.totalSections, 'ztc', `Unique required classes offering ≥1 ZTC section: ${p.uniqueZtcCount}/${p.totalRequired}`)}</td>
          <td>${renderCostCell(p.uniqueLctBestPct, p.uniqueLctBestCount, p.totalRequired, p.secLctPct, p.secLctCount, p.totalSections, 'lct', lctTooltip)}</td>
          <td>${renderCostCell(p.uniqueTradOnlyPct, p.uniqueTradOnlyCount, p.totalRequired, p.secTradPct, p.secTradCount, p.totalSections, 'trad', `Unique required classes offering ONLY Traditional sections (no ZTC or LCT): ${p.uniqueTradOnlyCount}/${p.totalRequired}`)}</td>
          <td>
            <div class="ztc-missing-cell ${p.unscheduledCourseCount > 0 ? 'has-missing' : 'no-missing'}">
              <strong>${p.unscheduledCourseCount}</strong> / ${p.totalRequired}
              <span class="ztc-cell-frac">(${Math.round(p.unscheduledPct)}%)</span>
            </div>
          </td>
          <td style="text-align:right;">
            <button type="button" class="btn-ztc-inspect">${isSelected ? 'Viewing' : 'Inspect →'}</button>
          </td>
        </tr>
      `;
    }).join('');

    tbody.querySelectorAll('.ztc-prog-row').forEach(row => {
      row.addEventListener('click', () => {
        const progId = row.getAttribute('data-progid');
        if (appState.ztcSelectedProgram === progId) {
          appState.ztcSelectedProgram = '';
          appState.ztcSelectedCourse = '';
        } else {
          appState.ztcSelectedProgram = progId;
          appState.ztcSelectedCourse = '';
          appState.ztcCourseTab = 'all';
        }
        applyFiltersAndRender();
        document.getElementById('ztc-detail-panel')?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      });
    });
  }

  renderRankingRows();

  // Wire search in-place (preserves input focus!)
  tableCard.querySelector('#ztc-search-input')?.addEventListener('input', (e) => {
    appState.ztcSearchQuery = e.target.value;
    renderRankingRows();
  });

  tableCard.querySelector('#ztc-degree-filter')?.addEventListener('change', (e) => {
    appState.ztcDegreeFilter = e.target.value;
    renderRankingRows();
  });

  tableCard.querySelector('#ztc-sort-select')?.addEventListener('change', (e) => {
    appState.ztcSortBy = e.target.value;
    renderRankingRows();
  });

  // 5. Bottom Grid View bar directly above the schedule grid
  container.appendChild(createDashboardGridViewBar('ztcSubLayout', 'ZTC / Textbook Cost Audit'));
}

/**
 * Creates an individual Schedule Tile DOM Element with dedicated Course Code row
 * preventing text smashing, and support for Stacked Classes & GE Badges
 */
function createScheduleTileElement(block, leftPercent, widthPercent, topPx, heightPx) {
  const tile = document.createElement('div');
  const typeLower = block.instructionType.toLowerCase();

  let typeClass = 'type-lec';
  let shortType = 'LEC';
  if (typeLower.includes('lab')) {
    typeClass = 'type-lab';
    shortType = 'LAB';
  } else if (typeLower.includes('lec') && typeLower.includes('lab')) {
    typeClass = 'type-combo';
    shortType = 'LEC/LAB';
  }

  tile.className = `schedule-tile ${typeClass}`;
  tile.style.top = `${topPx}px`;
  tile.style.height = `${heightPx}px`;
  tile.style.left = `calc(${leftPercent}% + 2px)`;
  tile.style.width = `calc(${widthPercent}% - 4px)`;

  if (block.isStacked) {
    tile.classList.add('is-stacked');
  }

  if (appState.isConflictMode && block.isConflict) {
    tile.classList.add('is-conflict');
  }

  const sec = block.parentSection;

  // GE Area Badge for GE Coverage View (and when GE area is available)
  let geTagHtml = '';
  if (sec.geAssociations && sec.geAssociations.length > 0) {
    let displayArea = '';
    if (appState.layoutMode === 'ge' && appState.geActivePattern) {
      const activeAreas = sec.gePatternAreaMap && sec.gePatternAreaMap[appState.geActivePattern];
      if (activeAreas && activeAreas.size > 0) {
        displayArea = Array.from(activeAreas)[0];
      }
    }
    if (!displayArea && sec.generalEdArea.length > 0) {
      displayArea = sec.generalEdArea[0];
    }
    if (displayArea) {
      const colorClass = getGeAreaBadgeClass(displayArea);
      geTagHtml = `<span class="tile-ge-tag ${colorClass}">Area ${displayArea}</span>`;
    }
  }

  // Evening indicator tag
  let eveningTagHtml = '';
  if (isEveningBlock(block)) {
    let eveLabel = '🌙 Evening';
    if (block.day === 6 || block.day === 7) eveLabel = '📅 Weekend';
    else if (block.day === 5) eveLabel = '⚡ Friday';
    eveningTagHtml = `<span class="tile-ge-tag ge-color-1c" style="background:#4338ca;">${eveLabel}</span>`;
  }

  // Fast-track indicator tag
  let ftTagHtml = '';
  const ftType = getFastTrackSessionType(sec);
  if (ftType === 'FT1') {
    ftTagHtml = `<span class="tile-ft-tag ft1-tag" title="Fast-Track 1 (First 8-Weeks)">⚡ FT1</span>`;
  } else if (ftType === 'FT2') {
    ftTagHtml = `<span class="tile-ft-tag ft2-tag" title="Fast-Track 2 (Second 8-Weeks)">⚡ FT2</span>`;
  }

  const stackedTagHtml = block.isStacked ? `<span class="tile-stacked-tag">🔗 Stacked</span>` : '';
  const conflictTagHtml = (appState.isConflictMode && block.isConflict) ? `<span class="tile-conflict-alert-tag">⚠ CONFLICT</span>` : '';

  tile.innerHTML = `
    <div class="tile-course-row">
      <span class="tile-course-code" title="${sec.course} (${sec.sectionName})">${sec.course}</span>
    </div>
    <div class="tile-badges-row">
      <span class="tile-type-badge">${shortType}</span>
      ${appState.layoutMode === 'ge' ? geTagHtml : ''}
      ${appState.layoutMode === 'evening' ? eveningTagHtml : ''}
      ${ftTagHtml}
      ${stackedTagHtml}
      ${conflictTagHtml}
    </div>
    <div class="tile-body">
      <span class="tile-sec-name" title="${sec.sectionName}">${sec.sectionName}</span>
      <span class="tile-faculty" title="${sec.facultyName || 'Staff'}">${sec.facultyName || 'Staff'}</span>
    </div>
    <div class="tile-footer">
      <span class="tile-time">${block.startTimeStr} - ${block.endTimeStr}</span>
      <span class="tile-room-badge" title="${block.building} ${block.room}">${block.building} ${block.room}</span>
    </div>
  `;

  tile.addEventListener('mouseenter', (e) => showPopover(e, block));
  tile.addEventListener('mousemove', (e) => positionPopover(e));
  tile.addEventListener('mouseleave', hidePopover);
  tile.addEventListener('click', () => showSectionModal(sec, block));

  return tile;
}

// --- 8. HOVER POPOVER TOOLTIP ---

const popoverEl = document.getElementById('schedule-popover');

/**
 * Displays rich interactive popover on hover for either schedule tiles or audit course chips
 */
function showPopover(event, target) {
  if (!popoverEl || !target) return;
  const isBlock = target.startMinutes !== undefined && target.parentSection !== undefined;
  const sec = isBlock ? target.parentSection : target;
  const block = isBlock ? target : (sec.scheduleBlocks && sec.scheduleBlocks.length > 0 ? sec.scheduleBlocks[0] : null);

  const traitsHtml = (sec.sectionTraits || []).map(t => `<span class="trait-tag">${t}</span>`).join('');

  // Stacked class banner
  let stackedAlertHtml = '';
  if (block && block.isStacked && block.stackedWith && block.stackedWith.length > 0) {
    const other = block.stackedWith[0];
    const facA = sec.facultyName || 'Staff';
    const facB = other.parentSection.facultyName || 'Staff';
    const isSameFac = normalizeFacultyName(facA) === normalizeFacultyName(facB);
    const prog = getSectionStackSubject(sec);
    const isFt = isSequentialFastTrackPair(block, other);

    let stackNote = '';
    if (isFt) {
      stackNote = `Fast-Track Sequential Session (${sec.calendarSession} & ${other.parentSection.calendarSession} - Non-overlapping dates)`;
    } else if (isSameFac) {
      stackNote = `Same Instructor: ${facA}`;
    } else {
      stackNote = `Cohort Stack: ${prog || 'Specialized Program'} (Instructors: ${facA} & ${facB})`;
    }

    stackedAlertHtml = `
      <div style="margin-top:8px; padding:6px 8px; background-color:var(--stacked-bg); border:1px solid var(--stacked-border); border-radius:6px; color:var(--stacked-text); font-size:11px; font-weight:600;">
        🔗 <strong>STACKED ${isFt ? 'SESSION' : 'CLASS'}</strong>: Cross-scheduled in ${block.building} ${block.room} with <strong>${other.parentSection.course}</strong> (${stackNote}).
      </div>
    `;
  }

  // Conflict warning banner
  let conflictAlertHtml = '';
  if (block && block.isConflict && block.conflictsWith && block.conflictsWith.length > 0) {
    const other = block.conflictsWith[0];
    conflictAlertHtml = `
      <div class="popover-conflict-warning">
        ⚠ <strong>ROOM CONFLICT</strong>: Overlaps with <strong>${other.parentSection.sectionName}</strong> (${other.startTimeStr} - ${other.endTimeStr}) in ${block.building} ${block.room}.
      </div>
    `;
  }

  const isFtContext = appState.layoutMode === 'fasttrack' || isFastTrackSection(sec);
  const candidateBlocks = (isFtContext && sec.scheduleBlocks)
    ? (sec.scheduleBlocks.filter(isPhysicalMeetingBlock).length > 0 ? sec.scheduleBlocks.filter(isPhysicalMeetingBlock) : sec.scheduleBlocks)
    : (sec.scheduleBlocks || []);

  const meetingTypeStr = block ? block.instructionType : (candidateBlocks.map(b => b.instructionType).join(', ') || 'Class Meeting');
  const timeDayStr = block && block.day ? `${DAY_MAP[block.day]?.name || ''}: ${block.startTimeStr} – ${block.endTimeStr}` : (candidateBlocks.map(b => `${(b.days || []).map(d => DAY_MAP[d]?.short || d).join('/')} ${b.startTimeStr}-${b.endTimeStr}`).join('; ') || 'TBA');
  const datesStr = formatSectionDateRange(isBlock ? block : null, candidateBlocks.length > 0 ? candidateBlocks : (sec.scheduleBlocks || []));
  const locationStr = block && block.building ? `${sec.location} – ${block.building} ${block.room}` : (candidateBlocks.length > 0 && candidateBlocks[0].building ? `${sec.location} – ${candidateBlocks[0].building} ${candidateBlocks[0].room}` : `${sec.location}`);

  const geInfo = formatSectionGeInfo(sec);

  const lowEnrolledAlertHtml = sec.isLowEnrolled ? `
    <div style="margin-top:8px; padding:6px 8px; background-color:#fef2f2; border:1px solid #fee2e2; border-radius:6px; color:#991b1b; font-size:11px; font-weight:600; display:flex; align-items:flex-start; gap:6px;">
      <span>⚠</span>
      <span><strong>LOW ENROLLED:</strong> ${getLowEnrolledReason(sec)}</span>
    </div>
  ` : '';

  const enrollmentRowsHtml = (sec.capacity > 0 || sec.activeStudents > 0 || (sec.activeWaitlist && sec.activeWaitlist > 0)) ? `
    <span class="popover-field-label">Enrollment:</span>
    <span class="popover-field-value"><strong>${sec.activeStudents}</strong> / ${sec.capacity} (${Math.round(sec.fillRate * 100)}% Fill)</span>

    ${(sec.activeWaitlist !== undefined && sec.activeWaitlist > 0) ? `
      <span class="popover-field-label">Waitlist:</span>
      <span class="popover-field-value" style="font-weight:700; color:#ea580c;">${sec.activeWaitlist} student${sec.activeWaitlist > 1 ? 's' : ''} ${sec.waitlistCapacity > 0 ? `(Cap: ${sec.waitlistCapacity})` : ''}</span>
    ` : ''}

    <span class="popover-field-label">Est. FTES:</span>
    <span class="popover-field-value">${sec.estimatedFtes.toFixed(2)} FTES ${sec.lostFtes > 0 ? `<span style="color:#d97706; font-size:10.5px;">(Lost: ${sec.lostFtes.toFixed(2)})</span>` : ''}</span>
  ` : '';

  popoverEl.innerHTML = `
    <div class="popover-header">
      <div class="popover-title-row">
        <span class="popover-course">${sec.course}</span>
        <span class="popover-id-pill">ID: ${sec.sectionUniqueId}</span>
      </div>
      ${sec.title ? `<div style="font-size:12px; font-weight:600; color:var(--chaffey-blue); margin-top:2px; line-height:1.25;">${sec.title}</div>` : ''}
      <div class="popover-sec-name">${sec.sectionName}</div>
    </div>
    <div class="popover-grid">
      ${sec.term ? `
        <span class="popover-field-label">Term:</span>
        <span class="popover-field-value" style="font-weight:700; color:var(--chaffey-red);">${sec.term}</span>
      ` : ''}
      <span class="popover-field-label">Subject:</span>
      <span class="popover-field-value">${sec.subject}</span>

      ${sec.acc ? `
        <span class="popover-field-label">ACC:</span>
        <span class="popover-field-value">${sec.acc}</span>
      ` : ''}

      <span class="popover-field-label">Faculty:</span>
      <span class="popover-field-value">${sec.facultyName || 'Staff'}</span>

      ${enrollmentRowsHtml}

      <span class="popover-field-label">Meeting:</span>
      <span class="popover-field-value">${meetingTypeStr}</span>

      <span class="popover-field-label">Time & Day:</span>
      <span class="popover-field-value">${timeDayStr}</span>

      <span class="popover-field-label">Dates:</span>
      <span class="popover-field-value">${escapeHtml(datesStr)}</span>

      <span class="popover-field-label">Location:</span>
      <span class="popover-field-value">${locationStr}</span>

      <span class="popover-field-label">Modality:</span>
      <span class="popover-field-value">${sec.modality || 'In-Person'} (${sec.calendarSession || 'Full-Term'})</span>

      <span class="popover-field-label">Day / Evening:</span>
      <span class="popover-field-value">${formatDayEveningLabel(sec.dayOrEvening)}</span>

      <span class="popover-field-label">Weeks:</span>
      <span class="popover-field-value">${sec.numberOfWeeks ? `${sec.numberOfWeeks} Weeks` : 'N/A'}</span>

      <span class="popover-field-label">GE Pattern:</span>
      <span class="popover-field-value">${geInfo.patternsFormatted}</span>

      <span class="popover-field-label">GE Area:</span>
      <span class="popover-field-value">${geInfo.combinedFormatted !== 'None' ? geInfo.combinedFormatted : 'None'}</span>
    </div>

    ${traitsHtml ? `
      <div class="popover-field-label" style="margin-top:6px;">Section Traits:</div>
      <div class="popover-traits-list">${traitsHtml}</div>
    ` : ''}

    ${lowEnrolledAlertHtml}
    ${stackedAlertHtml}
    ${conflictAlertHtml}
  `;

  popoverEl.style.display = 'block';
  positionPopover(event);
}

function positionPopover(event) {
  if (!popoverEl || popoverEl.style.display === 'none') return;
  const padding = 15;
  const popoverWidth = popoverEl.offsetWidth || 320;
  const popoverHeight = popoverEl.offsetHeight || 300;

  let x = event.clientX + padding;
  let y = event.clientY + padding;

  if (x + popoverWidth > window.innerWidth - padding) {
    x = event.clientX - popoverWidth - padding;
  }

  if (y + popoverHeight > window.innerHeight - padding) {
    y = event.clientY - popoverHeight - padding;
  }

  popoverEl.style.left = `${Math.max(padding, x)}px`;
  popoverEl.style.top = `${Math.max(padding, y)}px`;
}

function hidePopover() {
  if (popoverEl) popoverEl.style.display = 'none';
}

// --- 9. SECTION INSPECTOR MODAL ---

function showSectionModal(section, activeBlock) {
  const modal = document.getElementById('modal-details-backdrop');
  const modalSecId = document.getElementById('modal-sec-id');
  const modalSecName = document.getElementById('modal-sec-name');
  const modalBody = document.getElementById('modal-details-body');
  if (!modal || !modalBody) return;

  modalSecId.textContent = `SECTION UNIQUE ID: #${section.sectionUniqueId}`;
  modalSecName.textContent = section.title
    ? `${section.course} – ${section.title} (${section.sectionName})`
    : `${section.course} – ${section.sectionName}`;

  // For Fast-Track Coverage, ignore Scheduled Meeting Components or Parts that do not list days, times, locations, or hours,
  // and ignore components/parts listed as Online Lec; Canvas CANVAS (Online).
  const isFtMode = appState.layoutMode === 'fasttrack' || isFastTrackSection(section);
  const candidateBlocks = (isFtMode && section.scheduleBlocks)
    ? section.scheduleBlocks.filter(isPhysicalMeetingBlock)
    : (section.scheduleBlocks || []);
  const blocksToDisplay = (isFtMode && candidateBlocks.length > 0) ? candidateBlocks : (section.scheduleBlocks || []);

  const blocksHtml = blocksToDisplay.map((blk, idx) => {
    const daysStr = blk.days.map(d => DAY_MAP[d]?.name || d).join(', ');
    const blkDatesStr = formatSectionDateRange(blk, []);
    return `
      <div class="block-card">
        <div>
          <strong style="color:var(--text-primary); font-size:13px;">${blk.instructionType}</strong>
          <div style="color:var(--text-secondary); font-size:12px; margin-top:3px;">
            ${daysStr} &bull; ${blk.startTimeStr} – ${blk.endTimeStr}
          </div>
          ${blkDatesStr !== 'N/A' ? `
            <div style="color:var(--text-secondary); font-size:11.5px; margin-top:2px;">
              Dates: ${escapeHtml(blkDatesStr)}
            </div>
          ` : ''}
          <div style="color:var(--chaffey-blue); font-size:12px; font-weight:600; margin-top:2px;">
            Location: ${blk.building} ${blk.room} ${blk.buildingDesc ? `(${blk.buildingDesc})` : ''}
          </div>
        </div>
        <span class="badge" style="background:var(--chaffey-red); color:#fff; padding:3px 8px; border-radius:4px; font-size:11px;">
          Part ${idx + 1} of ${blocksToDisplay.length}
        </span>
      </div>
    `;
  }).join('');

  const traitsHtml = section.sectionTraits.map(t => `<span class="trait-tag">${t}</span>`).join('');

  const geInfo = formatSectionGeInfo(section);

  const lowEnrolledModalBanner = section.isLowEnrolled ? `
    <div style="margin-bottom:16px; padding:10px 14px; background-color:#fef2f2; border:1px solid #fecaca; border-left:4px solid #dc2626; border-radius:8px; color:#991b1b; font-size:12.5px; font-weight:600; display:flex; align-items:flex-start; gap:8px;">
      <span style="font-size:16px; line-height:1;">⚠</span>
      <div>
        <div style="font-weight:700; text-transform:uppercase; font-size:11px; letter-spacing:0.5px; color:#b91c1c;">Institutional Low Enrolled Alert</div>
        <div style="margin-top:2px;">${getLowEnrolledReason(section)}</div>
      </div>
    </div>
  ` : '';

  modalBody.innerHTML = `
    ${lowEnrolledModalBanner}
    <div style="display:grid; grid-template-columns:1fr 1fr; gap:12px; margin-bottom:16px;">
      ${section.term ? `
        <div>
          <div style="font-size:11px; color:var(--text-muted); font-weight:600;">ACADEMIC TERM</div>
          <div style="font-size:13px; font-weight:700; color:var(--chaffey-red);">${section.term}</div>
        </div>
      ` : ''}
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">SUBJECT & COURSE</div>
        <div style="font-size:13px; font-weight:600;">${section.subject} (${section.course})</div>
      </div>
      ${section.title ? `
        <div>
          <div style="font-size:11px; color:var(--text-muted); font-weight:600;">COURSE TITLE</div>
          <div style="font-size:13px; font-weight:600; color:var(--chaffey-blue);">${section.title}</div>
        </div>
      ` : ''}
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">INSTRUCTOR</div>
        <div style="font-size:13px; font-weight:600;">${section.facultyName || 'Staff'}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">CAMPUS LOCATION</div>
        <div style="font-size:13px; font-weight:600;">${section.location || 'N/A'}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">ACADEMIC COMMUNITY (ACC)</div>
        <div style="font-size:13px; font-weight:600;">${section.acc || 'N/A'}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">CALENDAR SESSION & WEEKS</div>
        <div style="font-size:13px; font-weight:600;">${section.calendarSession} (${section.numberOfWeeks} Weeks)</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">MODALITY</div>
        <div style="font-size:13px; font-weight:600;">${section.modality}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">ENROLLMENT & CAPACITY</div>
        <div style="font-size:13px; font-weight:600;">
          <strong>${section.activeStudents}</strong> / ${section.capacity} Seats (${Math.round(section.fillRate * 100)}% Fill)
        </div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">WAITLIST DEMAND</div>
        <div style="font-size:13px; font-weight:600; color:${(section.activeWaitlist || 0) > 0 ? '#ea580c' : 'var(--text-primary)'};">
          <strong>${section.activeWaitlist || 0}</strong> Students ${section.waitlistCapacity ? `(Cap: ${section.waitlistCapacity})` : ''}
        </div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">ESTIMATED FTES</div>
        <div style="font-size:13px; font-weight:600; color:#059669;">
          ${section.estimatedFtes.toFixed(2)} FTES
        </div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">LOST / UNFILLED FTES</div>
        <div style="font-size:13px; font-weight:600; color:${section.lostFtes >= 2.0 ? '#dc2626' : (section.lostFtes > 0 ? '#d97706' : 'var(--text-primary)')};">
          ${section.lostFtes.toFixed(2)} FTES (${section.unfilledSeats} unfilled seats)
        </div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">GENERAL ED PATTERN</div>
        <div style="font-size:13px; font-weight:600;">${geInfo.patternsFormatted}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">GENERAL ED AREA</div>
        <div style="font-size:13px; font-weight:600;">${geInfo.combinedFormatted !== 'None' ? geInfo.combinedFormatted : 'None'}</div>
      </div>
      <div>
        <div style="font-size:11px; color:var(--text-muted); font-weight:600;">DAY / EVENING</div>
        <div style="font-size:13px; font-weight:600;">${formatDayEveningLabel(section.dayOrEvening)}</div>
      </div>
    </div>

    <div style="margin-top:12px; border-top:1px solid var(--border-color); padding-top:12px;">
      <h4 style="font-size:12px; font-weight:700; color:var(--text-secondary); text-transform:uppercase; margin-bottom:8px;">
        Scheduled Meeting Components (${section.scheduleBlocks.length})
      </h4>
      <div class="blocks-list">
        ${blocksHtml}
      </div>
    </div>

    ${(() => {
      const applicableProgs = appState.courseToProgramsMap?.get(section.course);
      const progList = applicableProgs ? Array.from(applicableProgs).sort() : [];
      if (progList.length === 0) return '';
      return `
        <div style="margin-top:12px; border-top:1px solid var(--border-color); padding-top:12px;">
          <h4 style="font-size:12px; font-weight:700; color:var(--text-secondary); text-transform:uppercase; margin-bottom:6px;">
            Applicable Programs of Study (${progList.length})
          </h4>
          <div style="display:flex; flex-wrap:wrap; gap:6px; max-height:110px; overflow-y:auto; padding-right:4px;">
            ${progList.map(p => `<span class="pill-chip" style="font-size:11px; background:var(--bg-card); border:1px solid var(--border-color); border-radius:4px; padding:3px 8px; color:var(--text-primary);">${p}</span>`).join('')}
          </div>
        </div>
      `;
    })()}

    ${traitsHtml ? `
      <div style="margin-top:12px; border-top:1px solid var(--border-color); padding-top:12px;">
        <h4 style="font-size:12px; font-weight:700; color:var(--text-secondary); text-transform:uppercase; margin-bottom:6px;">
          Section Traits
        </h4>
        <div class="popover-traits-list">${traitsHtml}</div>
      </div>
    ` : ''}
  `;

  modal.style.display = 'flex';
}

function closeSectionModal() {
  const modal = document.getElementById('modal-details-backdrop');
  if (modal) modal.style.display = 'none';
}

// --- 10. CONFLICT CENTER MODAL ---

function openConflictCenterModal() {
  const modal = document.getElementById('modal-conflict-backdrop');
  const body = document.getElementById('modal-conflict-body');
  if (!modal || !body) return;

  if (appState.conflicts.length === 0) {
    body.innerHTML = `
      <div style="text-align:center; padding:30px; color:var(--text-muted);">
        <h3>No Room Conflicts Detected</h3>
        <p>There are no overlapping sections with different instructors in the same room on the same day.</p>
      </div>
    `;
  } else {
    body.innerHTML = appState.conflicts.map((c, idx) => {
      const dayName = DAY_MAP[c.day]?.name || c.day;
      const secA = c.blockA.parentSection;
      const secB = c.blockB.parentSection;

      return `
        <div class="conflict-item-card">
          <div class="conflict-item-header">
            <span>Conflict #${idx + 1}: ${c.building} ${c.room} on ${dayName}</span>
            <span>Overlap: ${formatMinutesToAmPm(c.overlapStart)} – ${formatMinutesToAmPm(c.overlapEnd)}</span>
          </div>
          <div class="conflict-parties">
            <div>
              <div style="font-size:11px; color:var(--chaffey-red); font-weight:700;">SECTION A (#${secA.sectionUniqueId})</div>
              <strong style="font-size:13px;">${secA.course} – ${secA.sectionName}</strong>
              <div style="color:var(--text-secondary); font-size:11.5px; margin-top:2px;">
                ${c.blockA.instructionType} &bull; ${c.blockA.startTimeStr} – ${c.blockA.endTimeStr}
              </div>
              <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">Instructor: ${secA.facultyName || 'Staff'}</div>
            </div>
            <div>
              <div style="font-size:11px; color:var(--chaffey-red); font-weight:700;">SECTION B (#${secB.sectionUniqueId})</div>
              <strong style="font-size:13px;">${secB.course} – ${secB.sectionName}</strong>
              <div style="color:var(--text-secondary); font-size:11.5px; margin-top:2px;">
                ${c.blockB.instructionType} &bull; ${c.blockB.startTimeStr} – ${c.blockB.endTimeStr}
              </div>
              <div style="font-size:11px; color:var(--text-muted); margin-top:2px;">Instructor: ${secB.facultyName || 'Staff'}</div>
            </div>
          </div>
        </div>
      `;
    }).join('');
  }

  modal.style.display = 'flex';
}

function closeConflictCenterModal() {
  const modal = document.getElementById('modal-conflict-backdrop');
  if (modal) modal.style.display = 'none';
}

// --- 11. FILE UPLOAD & SHEETJS INTEGRATION ---

function handleFileSelect(file) {
  if (!file) return;

  const fileNameLower = file.name.toLowerCase();
  const isProgramSummary = fileNameLower.includes('program') && (fileNameLower.endsWith('.csv') || fileNameLower.endsWith('.xlsx') || fileNameLower.endsWith('.xls'));

  showToast(`Parsing ${file.name}...`);

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array', raw: fileNameLower.endsWith('.csv') });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

      if (jsonRows.length === 0) {
        alert('The uploaded file contains no data rows.');
        hideToast();
        return;
      }

      if (isProgramSummary || (jsonRows[0] && ('Program Entity Title' in jsonRows[0] || 'Local Code' in jsonRows[0]))) {
        const progs = parseProgramSummaryRows(jsonRows);
        if (progs.length > 0) {
          applyProgramData(progs);
          showToast(`Successfully loaded ${progs.length} Programs of Study from ${file.name}`);
          setTimeout(hideToast, 2500);
          applyFiltersAndRender();
          return;
        }
      }

      processRawDataset(jsonRows);
      const uploadText = document.getElementById('btn-upload-text');
      if (uploadText) uploadText.textContent = 'Upload New File';
      showToast(`Successfully loaded ${jsonRows.length} rows from ${file.name}`);
      setTimeout(hideToast, 2500);
    } catch (err) {
      console.error('Error parsing file:', err);
      alert(`Failed to parse file: ${err.message}`);
      hideToast();
    }
  };

  reader.readAsArrayBuffer(file);
}

// --- 12. EXPORT & PRINT FUNCTIONALITY (PRINT/PDF, MULTI-PAGE PDF, FULL PNG, CSV) ---

function preparePrintHeader() {
  const printHeader = document.getElementById('print-doc-header');
  if (!printHeader) return;

  const viewLabels = {
    day: 'Day View Schedule Grid',
    room: 'Room View Schedule Matrix',
    ge: 'General Education Breadth & Campus Coverage Audit',
    evening: 'Evening & Weekend Offerings Audit',
    fasttrack: 'Fast-Track Sequential Offerings Audit',
    efficiency: 'Enrollment Efficiency & FTES Productivity Audit',
    program_coverage: 'Program Core Offerings & Student Schedule Completability Audit',
    waitlist: 'Waitlist Demand & Seat Capacity Expansion Audit'
  };

  const viewTitle = viewLabels[appState.layoutMode] || 'Academic Schedule Grid';
  const termStr = appState.filters.term || 'All Loaded Terms';
  const locationStr = appState.filters.location || 'District-Wide (All Campuses)';
  const totalSecs = appState.filteredSections ? appState.filteredSections.length : 0;
  const totalBlocks = appState.filteredBlocks ? appState.filteredBlocks.length : 0;
  const nowStr = new Date().toLocaleDateString('en-US', {
    weekday: 'short',
    year: 'numeric',
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });

  const activeFiltersDesc = [];
  if (appState.filters.building) activeFiltersDesc.push(`Building: ${appState.filters.building}`);
  if (appState.filters.room) activeFiltersDesc.push(`Room: ${appState.filters.room}`);
  if (appState.filters.subject.size > 0) activeFiltersDesc.push(`Subject: ${Array.from(appState.filters.subject).join(', ')}`);
  if (appState.filters.course.size > 0) activeFiltersDesc.push(`Course: ${Array.from(appState.filters.course).join(', ')}`);
  if (appState.layoutMode === 'ge' && appState.geActivePattern) activeFiltersDesc.push(`GE Pattern: ${appState.geActivePattern}`);
  if (appState.layoutMode === 'program_coverage' && appState.programCoverageSelectedProgram) activeFiltersDesc.push(`Program: ${appState.programCoverageSelectedProgram}`);

  const filtersSummary = activeFiltersDesc.length > 0 ? activeFiltersDesc.join(' | ') : 'All Offerings (Full Campus Scope)';

  printHeader.innerHTML = `
    <div class="print-header-top">
      <div class="print-brand">
        <div class="print-crest">CC</div>
        <div class="print-title-text">
          <h1>Chaffey College</h1>
          <h2>${viewTitle}</h2>
        </div>
      </div>
      <div style="text-align:right; font-size:11px; color:#475569; line-height:1.4;">
        <div><strong>Printed:</strong> ${nowStr}</div>
        <div><strong>Dataset:</strong> ${totalSecs} Sections &bull; ${totalBlocks} Scheduled Meetings</div>
      </div>
    </div>
    <div class="print-meta-row">
      <div class="print-meta-item"><strong>Academic Term:</strong> ${termStr}</div>
      <div class="print-meta-item"><strong>Location Scope:</strong> ${locationStr}</div>
      <div class="print-meta-item"><strong>Active Filters:</strong> ${filtersSummary}</div>
    </div>
  `;
}

function triggerPrint() {
  if (appState.sections.length === 0) {
    showToast('Please upload a schedule spreadsheet first.');
    setTimeout(hideToast, 2500);
    return;
  }
  preparePrintHeader();
  window.print();
}

async function exportAsPng() {
  if (appState.sections.length === 0) {
    showToast('Please upload a schedule spreadsheet first.');
    setTimeout(hideToast, 2500);
    return;
  }

  const gridViewport = document.getElementById('schedule-grid-viewport');
  if (!gridViewport) return;

  showToast('Generating full-resolution unclipped PNG export...');

  try {
    const isDark = document.body.getAttribute('data-theme') === 'dark';
    const fullScrollHeight = Math.max(gridViewport.scrollHeight, gridViewport.offsetHeight, 800);
    const fullScrollWidth = Math.max(gridViewport.scrollWidth, gridViewport.offsetWidth, 1200);

    const canvas = await html2canvas(gridViewport, {
      scale: 1.5,
      useCORS: true,
      logging: false,
      backgroundColor: isDark ? '#090d16' : '#ffffff',
      scrollX: 0,
      scrollY: 0,
      width: fullScrollWidth,
      height: fullScrollHeight,
      windowWidth: fullScrollWidth,
      windowHeight: fullScrollHeight,
      onclone: (clonedDoc) => {
        const clonedViewport = clonedDoc.getElementById('schedule-grid-viewport');
        if (clonedViewport) {
          clonedViewport.style.height = 'auto';
          clonedViewport.style.maxHeight = 'none';
          clonedViewport.style.overflow = 'visible';
          clonedViewport.style.position = 'static';
          clonedViewport.style.width = '100%';
        }
        const clonedWorkspace = clonedDoc.querySelector('.app-workspace');
        if (clonedWorkspace) {
          clonedWorkspace.style.height = 'auto';
          clonedWorkspace.style.maxHeight = 'none';
          clonedWorkspace.style.overflow = 'visible';
        }
        const clonedMain = clonedDoc.querySelector('.main-content');
        if (clonedMain) {
          clonedMain.style.height = 'auto';
          clonedMain.style.maxHeight = 'none';
          clonedMain.style.overflow = 'visible';
        }
        const clonedContainer = clonedDoc.querySelector('.app-container');
        if (clonedContainer) {
          clonedContainer.style.height = 'auto';
          clonedContainer.style.maxHeight = 'none';
          clonedContainer.style.overflow = 'visible';
        }
        clonedDoc.querySelectorAll('.grid-corner-cell, .grid-day-header').forEach(el => {
          el.style.position = 'static';
        });
      }
    });

    const viewName = appState.layoutMode.toUpperCase();
    const termSuffix = appState.filters.term ? `_${appState.filters.term.replace('/', '-')}` : '';
    const locSuffix = appState.filters.location ? `_${appState.filters.location.replace(/\s+/g, '_')}` : '';
    const dateStr = new Date().toISOString().slice(0, 10);

    const link = document.createElement('a');
    link.download = `Chaffey_Schedule_${viewName}${locSuffix}${termSuffix}_${dateStr}.png`;
    link.href = canvas.toDataURL('image/png');
    link.click();

    showToast('Full PNG downloaded successfully!');
    setTimeout(hideToast, 2000);
  } catch (err) {
    console.error('Error exporting PNG:', err);
    alert('Failed to generate PNG export.');
    hideToast();
  }
}

async function exportAsPdf() {
  if (appState.sections.length === 0) {
    showToast('Please upload a schedule spreadsheet first.');
    setTimeout(hideToast, 2500);
    return;
  }

  if (!window.jspdf) {
    alert('PDF export library (jsPDF) is not loaded.');
    return;
  }

  showToast('Preparing multi-page PDF document...');

  try {
    const isDark = document.body.getAttribute('data-theme') === 'dark';
    const bgCol = isDark ? '#090d16' : '#ffffff';
    const { jsPDF } = window.jspdf;

    const pdf = new jsPDF({
      orientation: 'landscape',
      unit: 'pt',
      format: 'a4'
    });

    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const margin = 24;
    const contentWidth = pageWidth - (margin * 2);
    const contentHeight = pageHeight - 52 - margin;

    function drawPdfHeader(doc, pageTitle, pageNum, totalPages) {
      doc.setFillColor(153, 0, 0); // Chaffey Red
      doc.rect(0, 0, pageWidth, 36, 'F');

      // 1. Left Title: "Academic Schedule Grid & Audit" (removed "CHAFFEY COLLEGE | " to prevent overlap)
      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      const leftTitle = 'Academic Schedule Grid & Audit';
      doc.text(leftTitle, margin, 23);
      const leftTitleWidth = doc.getTextWidth(leftTitle);

      // 2. Right Page Number
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(9);
      const pageStr = totalPages ? `Page ${pageNum} of ${totalPages}` : `Page ${pageNum}`;
      doc.text(pageStr, pageWidth - margin, 23, { align: 'right' });
      const pageStrWidth = doc.getTextWidth(pageStr);

      // 3. Middle / Scope Title: Cleanly bounded and centered between left title and right page number
      const leftBoundary = margin + leftTitleWidth + 16;
      const rightBoundary = pageWidth - margin - pageStrWidth - 16;
      const availableWidth = rightBoundary - leftBoundary;

      const rawTitleStr = pageTitle || [
        appState.filters.term || 'All Terms',
        appState.filters.location || 'All Campuses',
        `View: ${appState.layoutMode.toUpperCase()}`
      ].join(' | ');

      let titleStr = rawTitleStr;
      if (doc.getTextWidth(titleStr) > availableWidth) {
        while (titleStr.length > 3 && doc.getTextWidth(titleStr + '...') > availableWidth) {
          titleStr = titleStr.slice(0, -1);
        }
        titleStr += '...';
      }

      const centerX = (leftBoundary + rightBoundary) / 2;
      doc.text(titleStr, centerX, 23, { align: 'center' });
    }

    const mode = appState.layoutMode;
    let auditContainer = null;
    let auditTitle = '';

    if (mode === 'ge') {
      auditContainer = document.getElementById('ge-coverage-container');
      auditTitle = `GE Breadth Audit & Coverage (${appState.geActivePattern || 'CAL-GETC'}) - ${appState.filters.location || 'All Campuses'}`;
    } else if (mode === 'program_coverage') {
      auditContainer = document.getElementById('program-coverage-container');
      auditTitle = `Program Core Offerings & Schedule Completability - ${appState.programCoverageSelectedProgram || 'Selected Program'}`;
    } else if (mode === 'fasttrack') {
      auditContainer = document.getElementById('fasttrack-coverage-container');
      auditTitle = `Fast-Track Sequential Pairing Audit - ${appState.filters.location || 'All Campuses'}`;
    } else if (mode === 'evening') {
      auditContainer = document.getElementById('evening-coverage-container');
      auditTitle = `Evening & Weekend Coverage Audit - ${appState.filters.location || 'All Campuses'}`;
    } else if (mode === 'efficiency') {
      auditContainer = document.getElementById('efficiency-container');
      auditTitle = `Enrollment Efficiency & FTES Audit - ${appState.filters.location || 'All Campuses'}`;
    } else if (mode === 'waitlist') {
      auditContainer = document.getElementById('waitlist-coverage-container');
      auditTitle = `Waitlist Demand & Seat Capacity Audit - ${appState.filters.location || 'All Campuses'}`;
    } else if (mode === 'ztc') {
      auditContainer = document.getElementById('ztc-coverage-container');
      auditTitle = `Program Textbook Cost (ZTC / LCT / Traditional) Audit - ${appState.filters.location || 'All Campuses'}`;
    }

    const roomContainer = document.getElementById('room-matrix-stacked');
    const dayGridContainer = document.getElementById('schedule-grid');
    const isRoomModeActive = (mode === 'room') ||
      (mode === 'ge' && appState.geSubLayout === 'room') ||
      (mode === 'program_coverage' && appState.programCoverageSubLayout === 'room') ||
      (mode === 'fasttrack' && appState.fasttrackSubLayout === 'room') ||
      (mode === 'evening' && appState.eveningSubLayout === 'room') ||
      (mode === 'efficiency' && appState.efficiencySubLayout === 'room') ||
      (mode === 'waitlist' && appState.waitlistSubLayout === 'room') ||
      (mode === 'ztc' && appState.ztcSubLayout === 'room');

    const visibleRoomCards = isRoomModeActive && roomContainer && roomContainer.style.display !== 'none'
      ? Array.from(roomContainer.querySelectorAll('.room-matrix-card'))
      : [];

    let totalPagesEstimated = 0;
    if (auditContainer && auditContainer.style.display !== 'none') totalPagesEstimated += 1;
    if (visibleRoomCards.length > 0) {
      totalPagesEstimated += visibleRoomCards.length;
    } else if (dayGridContainer && dayGridContainer.style.display !== 'none') {
      totalPagesEstimated += 1;
    }
    if (totalPagesEstimated === 0) totalPagesEstimated = 1;

    let currentPage = 1;
    let isFirstPage = true;

    // 1. Render Audit Dashboard Container (Page 1) if in Coverage/Audit Mode
    if (auditContainer && auditContainer.style.display !== 'none') {
      showToast('Rendering Coverage & Audit page...');
      await new Promise(r => setTimeout(r, 20));

      const auditCanvas = await html2canvas(auditContainer, {
        scale: 1.5,
        useCORS: true,
        logging: false,
        backgroundColor: bgCol
      });

      const imgData = auditCanvas.toDataURL('image/png');
      drawPdfHeader(pdf, auditTitle, currentPage, totalPagesEstimated);

      const imgWidth = contentWidth;
      const imgHeight = (auditCanvas.height * contentWidth) / auditCanvas.width;

      if (imgHeight <= contentHeight) {
        pdf.addImage(imgData, 'PNG', margin, 44, imgWidth, imgHeight);
      } else {
        const scaledWidth = (auditCanvas.width * contentHeight) / auditCanvas.height;
        pdf.addImage(imgData, 'PNG', margin + (contentWidth - scaledWidth) / 2, 44, scaledWidth, contentHeight);
      }

      isFirstPage = false;
      currentPage++;
    }

    // 2. Render Room Cards (1 room per landscape page for crisp legibility and zero clipping)
    if (visibleRoomCards.length > 0) {
      for (let i = 0; i < visibleRoomCards.length; i++) {
        const card = visibleRoomCards[i];
        const roomCode = card.querySelector('.room-code-badge')?.textContent || `Room ${i + 1}`;
        const bldgDesc = card.querySelector('.room-bldg-desc')?.textContent || '';
        const roomTitle = `${roomCode} ${bldgDesc ? `(${bldgDesc})` : ''} - Schedule Grid`;

        showToast(`Rendering PDF: Room ${i + 1} of ${visibleRoomCards.length} (${roomCode})...`);
        await new Promise(r => setTimeout(r, 15));

        if (!isFirstPage) {
          pdf.addPage('a4', 'landscape');
        } else {
          isFirstPage = false;
        }

        drawPdfHeader(pdf, roomTitle, currentPage, totalPagesEstimated);

        const cardCanvas = await html2canvas(card, {
          scale: 1.5,
          useCORS: true,
          logging: false,
          backgroundColor: bgCol
        });

        const imgData = cardCanvas.toDataURL('image/png');
        const imgWidth = contentWidth;
        const imgHeight = (cardCanvas.height * contentWidth) / cardCanvas.width;

        if (imgHeight <= contentHeight) {
          pdf.addImage(imgData, 'PNG', margin, 44 + (contentHeight - imgHeight) / 2, imgWidth, imgHeight);
        } else {
          const scaledWidth = (cardCanvas.width * contentHeight) / cardCanvas.height;
          pdf.addImage(imgData, 'PNG', margin + (contentWidth - scaledWidth) / 2, 44, scaledWidth, contentHeight);
        }

        currentPage++;
      }
    } else if (dayGridContainer && dayGridContainer.style.display !== 'none') {
      // 3. Render Day Grid Container
      showToast('Rendering Day Schedule Grid page...');
      await new Promise(r => setTimeout(r, 20));

      if (!isFirstPage) {
        pdf.addPage('a4', 'landscape');
      }

      const dayTitle = `Day View Schedule Grid - ${appState.filters.location || 'All Campuses'} (${appState.filters.term || 'All Terms'})`;
      drawPdfHeader(pdf, dayTitle, currentPage, totalPagesEstimated);

      const dayCanvas = await html2canvas(dayGridContainer, {
        scale: 1.5,
        useCORS: true,
        logging: false,
        backgroundColor: bgCol
      });

      const imgData = dayCanvas.toDataURL('image/png');
      const imgWidth = contentWidth;
      const imgHeight = (dayCanvas.height * contentWidth) / dayCanvas.width;

      if (imgHeight <= contentHeight) {
        pdf.addImage(imgData, 'PNG', margin, 44, imgWidth, imgHeight);
      } else {
        const scaledWidth = (dayCanvas.width * contentHeight) / dayCanvas.height;
        pdf.addImage(imgData, 'PNG', margin + (contentWidth - scaledWidth) / 2, 44, scaledWidth, contentHeight);
      }
    }

    const viewName = appState.layoutMode.toUpperCase();
    const termSuffix = appState.filters.term ? `_${appState.filters.term.replace('/', '-')}` : '';
    const locSuffix = appState.filters.location ? `_${appState.filters.location.replace(/\s+/g, '_')}` : '';
    const dateStr = new Date().toISOString().slice(0, 10);

    pdf.save(`Chaffey_Schedule_${viewName}${locSuffix}${termSuffix}_${dateStr}.pdf`);
    showToast('Multi-page PDF downloaded successfully!');
    setTimeout(hideToast, 2500);
  } catch (err) {
    console.error('Error generating PDF:', err);
    alert(`Failed to generate PDF: ${err.message}`);
    hideToast();
  }
}

function exportAsCsv() {
  if (appState.sections.length === 0 || appState.filteredBlocks.length === 0) {
    showToast('Please upload a schedule spreadsheet first.');
    setTimeout(hideToast, 2500);
    return;
  }

  const headers = [
    'Section Unique ID', 'Term', 'Course', 'Course Title', 'Section Name', 'Subject', 'ACC', 'Faculty Name',
    'Location', 'Building', 'Room', 'Day', 'Start Time', 'End Time',
    'Capacity', 'Active Students', 'Active Waitlist', 'Waitlist Capacity', 'Fill Rate %', 'Estimated FTES', 'Lost FTES', 'Low Enrolled Alert',
    'Instruction Type', 'General Ed Pattern', 'General Ed Area', 'Applicable Programs', 'Section Traits',
    'Is Stacked', 'Is Conflict'
  ];

  const rows = appState.filteredBlocks.map(b => {
    const sec = b.parentSection;
    const geInfo = formatSectionGeInfo(sec);
    const fillPct = sec.capacity > 0 ? (sec.fillRate * 100).toFixed(1) + '%' : '0.0%';
    const progs = appState.courseToProgramsMap?.get(sec.course);
    const progsStr = progs && progs.size > 0 ? Array.from(progs).sort().join('; ') : 'None';
    return [
      `"${sec.sectionUniqueId}"`,
      `"${sec.term || ''}"`,
      `"${sec.course}"`,
      `"${sec.title || ''}"`,
      `"${sec.sectionName}"`,
      `"${sec.subject}"`,
      `"${sec.acc || ''}"`,
      `"${sec.facultyName}"`,
      `"${sec.location}"`,
      `"${b.building}"`,
      `"${b.room}"`,
      `"${DAY_MAP[b.day].name}"`,
      `"${b.startTimeStr}"`,
      `"${b.endTimeStr}"`,
      sec.capacity,
      sec.activeStudents,
      sec.activeWaitlist || 0,
      sec.waitlistCapacity || 0,
      `"${fillPct}"`,
      sec.estimatedFtes.toFixed(2),
      sec.lostFtes.toFixed(2),
      `"${sec.isLowEnrolled ? 'YES' : 'NO'}"`,
      `"${b.instructionType}"`,
      `"${geInfo.patternsFormatted}"`,
      `"${geInfo.combinedFormatted !== 'None' ? geInfo.combinedFormatted : 'None'}"`,
      `"${progsStr}"`,
      `"${sec.sectionTraitsRaw}"`,
      `"${b.isStacked ? 'YES' : 'NO'}"`,
      `"${b.isConflict ? 'YES' : 'NO'}"`
    ].join(',');
  });

  const csvContent = 'data:text/csv;charset=utf-8,' + [headers.join(','), ...rows].join('\n');
  const encodedUri = encodeURI(csvContent);
  const link = document.createElement('a');
  link.setAttribute('href', encodedUri);
  link.setAttribute('download', `Chaffey_Schedule_Filtered_${new Date().toISOString().slice(0, 10)}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

function updateLayoutButtonUI(activeMode) {
  document.querySelectorAll('[data-layout]').forEach(b => {
    b.classList.toggle('active', b.getAttribute('data-layout') === activeMode);
  });
}

function showToast(text) {
  const toast = document.getElementById('export-toast');
  const toastText = document.getElementById('export-toast-text');
  if (toast && toastText) {
    toastText.textContent = text;
    toast.style.display = 'flex';
  }
}

function hideToast() {
  const toast = document.getElementById('export-toast');
  if (toast) toast.style.display = 'none';
}

// --- 13. UI EVENT LISTENERS & INITIALIZATION ---

function setupEventListeners() {
  const fileInput = document.getElementById('file-upload-input');
  if (fileInput) {
    fileInput.addEventListener('change', (e) => {
      if (e.target.files && e.target.files[0]) {
        handleFileSelect(e.target.files[0]);
      }
    });
  }

  const overlay = document.getElementById('drag-drop-overlay');
  window.addEventListener('dragover', (e) => {
    e.preventDefault();
    if (overlay) overlay.classList.add('active');
  });

  window.addEventListener('dragleave', (e) => {
    if (e.relatedTarget === null && overlay) {
      overlay.classList.remove('active');
    }
  });

  window.addEventListener('drop', (e) => {
    e.preventDefault();
    if (overlay) overlay.classList.remove('active');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleFileSelect(e.dataTransfer.files[0]);
    }
  });

  // REQUIREMENT 3: When clicking View Room Conflicts, switch to Room View and clear all applicable filters (except term & location)
  const btnConflicts = document.getElementById('btn-toggle-conflicts');
  if (btnConflicts) {
    btnConflicts.addEventListener('click', () => {
      const willBeActive = !appState.isConflictMode;

      if (willBeActive) {
        appState.isConflictMode = true;

        // 1. Switch to Room View if not already selected
        appState.layoutMode = 'room';
        updateLayoutButtonUI('room');

        // 2. Clear all applicable filters EXCEPT term and location
        appState.filters.search = '';
        appState.filters.building = '';
        appState.filters.room = '';
        appState.filters.dayEvening.clear();
        appState.filters.geArea.clear();
        appState.filters.gePattern.clear();
        appState.filters.program.clear();
        appState.filters.acc.clear();
        appState.filters.subject.clear();
        appState.filters.course.clear();
        appState.filters.modality.clear();
        appState.filters.session.clear();
        appState.filters.traits.clear();

        appState.fasttrackActiveTab = 'all';
        appState.efficiencyActiveTab = 'all';
        appState.programCoverageActiveTab = 'chains';
        appState.programCoverageSelectedProgram = '';
        appState.programCoverageSelectedTerms = null;
        appState.programCoverageActivePathway = 'optimal';
        appState.programCoverageCatalogView = false;
        appState.programCoverageCatalogSearch = '';
        appState.programCoverageDegreeFilter = 'all';
        appState.programCoverageCatalogStatusFilter = 'all';
        appState.programCoverageCatalogSort = 'offering_desc';
        appState.waitlistActiveTab = 'all';
        appState.waitlistModalityFilter = 'all';
        appState.waitlistSearchQuery = '';

        const searchInput = document.getElementById('filter-search');
        if (searchInput) searchInput.value = '';
        const btnClearSearch = document.getElementById('btn-clear-search');
        if (btnClearSearch) btnClearSearch.style.display = 'none';

        const bldgSelect = document.getElementById('filter-building');
        if (bldgSelect) bldgSelect.value = '';
        const roomSelect = document.getElementById('filter-room');
        if (roomSelect) roomSelect.value = '';
        const programSearch = document.getElementById('filter-program-search');
        if (programSearch) programSearch.value = '';
        const subjectSearch = document.getElementById('filter-subject-search');
        if (subjectSearch) subjectSearch.value = '';
        const courseSearch = document.getElementById('filter-course-search');
        if (courseSearch) courseSearch.value = '';
        const traitsSearch = document.getElementById('filter-traits-search');
        if (traitsSearch) traitsSearch.value = '';

        [
          'list-ge-area', 'list-ge-pattern', 'list-acc', 'list-program', 'list-subject',
          'list-course', 'list-modality', 'list-session', 'list-day-evening', 'list-traits'
        ].forEach(id => {
          const el = document.getElementById(id);
          if (el) el._renderKey = null;
        });

        updateCascadingBuildingAndRoom();
        populateFilterControls();

        // Default to Isolate Conflicts Only
        appState.conflictsOnly = true;

        const switcher = document.getElementById('conflict-mode-switcher');
        if (switcher) switcher.style.display = 'inline-flex';
        document.getElementById('btn-conflict-isolate')?.classList.add('active');
        document.getElementById('btn-conflict-context')?.classList.remove('active');

        if (appState.conflicts.length === 0) {
          showToast('0 Room Conflicts found. (Stacked classes with matching instructors are not counted as conflicts).');
          setTimeout(hideToast, 3500);
        }
      } else {
        appState.isConflictMode = false;
        appState.conflictsOnly = false;
        const switcher = document.getElementById('conflict-mode-switcher');
        if (switcher) switcher.style.display = 'none';
      }

      btnConflicts.classList.toggle('active', appState.isConflictMode);
      btnConflicts.setAttribute('aria-pressed', String(appState.isConflictMode));
      updateConflictUI();
      applyFiltersAndRender();
    });
  }

  // Conflict sub-switcher options (Isolate Conflicts vs Show in Context)
  document.getElementById('btn-conflict-isolate')?.addEventListener('click', () => {
    appState.conflictsOnly = true;
    document.getElementById('btn-conflict-isolate')?.classList.add('active');
    document.getElementById('btn-conflict-context')?.classList.remove('active');
    applyFiltersAndRender();
  });

  document.getElementById('btn-conflict-context')?.addEventListener('click', () => {
    appState.conflictsOnly = false;
    document.getElementById('btn-conflict-context')?.classList.add('active');
    document.getElementById('btn-conflict-isolate')?.classList.remove('active');
    applyFiltersAndRender();
  });

  // Conflict Center Modal
  document.getElementById('btn-open-conflict-modal')?.addEventListener('click', openConflictCenterModal);
  document.getElementById('btn-close-conflict-modal')?.addEventListener('click', closeConflictCenterModal);

  // Export Dropdown
  const btnExportMenu = document.getElementById('btn-export-menu');
  const exportDropdown = document.getElementById('export-dropdown-menu');
  if (btnExportMenu && exportDropdown) {
    btnExportMenu.addEventListener('click', (e) => {
      e.stopPropagation();
      exportDropdown.classList.toggle('show');
    });

    document.addEventListener('click', () => {
      exportDropdown.classList.remove('show');
    });

    document.getElementById('btn-export-pdf')?.addEventListener('click', exportAsPdf);
    document.getElementById('btn-export-png')?.addEventListener('click', exportAsPng);
    document.getElementById('btn-export-csv')?.addEventListener('click', exportAsCsv);
  }

  // Register native print dialog listener (Ctrl+P or browser Print menu)
  window.addEventListener('beforeprint', preparePrintHeader);

  // Light / Dark Mode Toggle
  const btnThemeToggle = document.getElementById('btn-theme-toggle');
  const iconSun = document.getElementById('icon-theme-sun');
  const iconMoon = document.getElementById('icon-theme-moon');

  const savedTheme = localStorage.getItem('chaffey_schedule_theme') || 'light';
  setTheme(savedTheme);

  if (btnThemeToggle) {
    btnThemeToggle.addEventListener('click', () => {
      const current = document.body.getAttribute('data-theme') || 'light';
      const next = current === 'light' ? 'dark' : 'light';
      setTheme(next);
      localStorage.setItem('chaffey_schedule_theme', next);
    });
  }

  function setTheme(theme) {
    document.body.setAttribute('data-theme', theme);
    if (theme === 'dark') {
      if (iconSun) iconSun.style.display = 'none';
      if (iconMoon) iconMoon.style.display = 'block';
    } else {
      if (iconSun) iconSun.style.display = 'block';
      if (iconMoon) iconMoon.style.display = 'none';
    }
  }

  // Quick Search Input
  const searchInput = document.getElementById('filter-search');
  const btnClearSearch = document.getElementById('btn-clear-search');
  if (searchInput) {
    searchInput.addEventListener('input', (e) => {
      appState.filters.search = e.target.value;
      if (btnClearSearch) btnClearSearch.style.display = e.target.value ? 'block' : 'none';
      applyFiltersAndRender();
    });
  }
  if (btnClearSearch) {
    btnClearSearch.addEventListener('click', () => {
      searchInput.value = '';
      appState.filters.search = '';
      btnClearSearch.style.display = 'none';
      applyFiltersAndRender();
    });
  }

  // Academic Term Main Dropdown
  const termSelect = document.getElementById('filter-term');
  if (termSelect) {
    termSelect.addEventListener('change', (e) => {
      if (e.target.value === '__custom_terms__') return;
      appState.filters.term = e.target.value;
      appState.programCoverageSelectedTerms = null;
      termSelect._lastKey = null;
      populateFilterControls();
      applyFiltersAndRender();
    });
  }

  // Location Cascading Dropdown
  const locSelect = document.getElementById('filter-location');
  if (locSelect) {
    locSelect.addEventListener('change', (e) => {
      appState.filters.location = e.target.value;
      updateCascadingBuildingAndRoom();
      applyFiltersAndRender();
    });
  }

  // Building Cascading Dropdown
  const bldgSelect = document.getElementById('filter-building');
  if (bldgSelect) {
    bldgSelect.addEventListener('change', (e) => {
      appState.filters.building = e.target.value;
      updateCascadingBuildingAndRoom();
      applyFiltersAndRender();
    });
  }

  // Room Cascading Dropdown
  const roomSelect = document.getElementById('filter-room');
  if (roomSelect) {
    roomSelect.addEventListener('change', (e) => {
      appState.filters.room = e.target.value;
      applyFiltersAndRender();
    });
  }

  // Checkbox Search Inputs inside Accordions (Traits, Subject, Course, Program)
  wireCheckboxSearch('filter-traits-search', 'list-traits');
  wireCheckboxSearch('filter-subject-search', 'list-subject');
  wireCheckboxSearch('filter-course-search', 'list-course');
  wireCheckboxSearch('filter-program-search', 'list-program');

  // Accordion Header Toggles
  document.querySelectorAll('.accordion-header').forEach(header => {
    header.addEventListener('click', () => {
      const item = header.closest('.accordion-item');
      item.classList.toggle('open');
    });
  });

  // Reset All Filters Button
  document.getElementById('btn-reset-filters')?.addEventListener('click', resetAllFilters);
  document.getElementById('btn-clear-active-pills')?.addEventListener('click', resetAllFilters);

  // Day View Button Group
  const dayGroup = document.getElementById('btn-group-days');
  if (dayGroup) {
    dayGroup.querySelectorAll('.btn-toggle').forEach(btn => {
      btn.addEventListener('click', () => {
        dayGroup.querySelectorAll('.btn-toggle').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        const raw = btn.getAttribute('data-days');
        if (raw === 'weekend') {
          appState.daySpan = 'weekend';
        } else if (raw === 'active') {
          appState.daySpan = 'active';
        } else {
          appState.daySpan = parseInt(raw, 10);
        }
        dispatchViewRender();
      });
    });
  }

  // Layout View Button Groups (Views: Day, Room; Dashboards: GE, Evening, Fast-Track, Program, Efficiency)
  document.querySelectorAll('[data-layout]').forEach(btn => {
    btn.addEventListener('click', () => {
      const mode = btn.getAttribute('data-layout');
      appState.layoutMode = mode;
      updateLayoutButtonUI(mode);
      applyFiltersAndRender();
    });
  });

  // Sidebar Toggle
  document.getElementById('btn-toggle-sidebar')?.addEventListener('click', () => {
    document.getElementById('app-sidebar')?.classList.toggle('collapsed');
  });

  // Modal Close Buttons & Backdrop Clicks
  document.getElementById('btn-close-modal')?.addEventListener('click', closeSectionModal);
  document.getElementById('modal-details-backdrop')?.addEventListener('click', (e) => {
    if (e.target.id === 'modal-details-backdrop') closeSectionModal();
  });
  document.getElementById('modal-conflict-backdrop')?.addEventListener('click', (e) => {
    if (e.target.id === 'modal-conflict-backdrop') closeConflictCenterModal();
  });

  // Keyboard Shortcuts (Esc to close modals)
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeSectionModal();
      closeConflictCenterModal();
      hidePopover();
    }
  });
}

function wireCheckboxSearch(inputId, listContainerId) {
  const input = document.getElementById(inputId);
  if (!input) return;
  input.addEventListener('input', (e) => {
    const q = e.target.value.toLowerCase().trim();
    const container = document.getElementById(listContainerId);
    if (container) {
      const labels = container.querySelectorAll('.checkbox-label');
      labels.forEach(label => {
        const text = label.textContent.toLowerCase();
        label.style.display = (!q || text.includes(q)) ? 'flex' : 'none';
      });
      // Invalidate render cache so future populateFilterControls calls reflect the query
      container._renderKey = null;
    }
  });
}

function resetAllFilters() {
  appState.filters.search = '';
  appState.filters.location = '';
  appState.filters.building = '';
  appState.filters.room = '';
  appState.filters.dayEvening.clear();
  appState.filters.geArea.clear();
  appState.filters.gePattern.clear();
  appState.filters.program.clear();
  appState.filters.acc.clear();
  appState.filters.subject.clear();
  appState.filters.course.clear();
  appState.filters.modality.clear();
  appState.filters.session.clear();
  appState.filters.traits.clear();
  appState.fasttrackActiveTab = 'all';
  appState.efficiencyActiveTab = 'all';
  appState.programCoverageActiveTab = 'chains';
  appState.programCoverageSubLayout = 'room';
  appState.programCoverageSelectedProgram = '';
  appState.programCoverageSelectedTerms = null;
  appState.programCoverageActivePathway = 'optimal';
  appState.programCoverageMaxPerTerm = 0;
  appState.programCoverageTravelBuffer = 30;
  appState.programCoverageCatalogView = false;
  appState.programCoverageCatalogSearch = '';
  appState.programCoverageDegreeFilter = 'all';
  appState.programCoverageCatalogStatusFilter = 'all';
  appState.ztcSelectedProgram = '';
  appState.ztcSelectedCourse = '';
  appState.ztcCourseTab = 'all';
  appState.ztcSearchQuery = '';
  appState.ztcDegreeFilter = 'all';
  appState.programCoverageCatalogSort = 'offering_desc';
  appState.waitlistActiveTab = 'all';
  appState.waitlistModalityFilter = 'all';
  appState.waitlistSearchQuery = '';
  appState.waitlistSubLayout = 'room';

  // Reset term to earliest available term in dataset (default)
  const allDatasetTerms = sortTerms(Array.from(new Set(appState.sections.map(s => s.term).filter(Boolean))));
  appState.filters.term = allDatasetTerms.length > 0 ? allDatasetTerms[0] : '';
  const termSelect = document.getElementById('filter-term');
  if (termSelect) termSelect.value = appState.filters.term;

  const searchInput = document.getElementById('filter-search');
  if (searchInput) searchInput.value = '';

  const locSelect = document.getElementById('filter-location');
  if (locSelect) locSelect.value = '';

  const bldgSelect = document.getElementById('filter-building');
  if (bldgSelect) bldgSelect.value = '';

  const roomSelect = document.getElementById('filter-room');
  if (roomSelect) roomSelect.value = '';

  const programSearch = document.getElementById('filter-program-search');
  if (programSearch) programSearch.value = '';

  const subjectSearch = document.getElementById('filter-subject-search');
  if (subjectSearch) subjectSearch.value = '';

  const courseSearch = document.getElementById('filter-course-search');
  if (courseSearch) courseSearch.value = '';

  const traitsSearch = document.getElementById('filter-traits-search');
  if (traitsSearch) traitsSearch.value = '';

  // Invalidate render keys so all lists re-render freshly
  [
    'list-ge-area', 'list-ge-pattern', 'list-acc', 'list-program', 'list-subject',
    'list-course', 'list-modality', 'list-session', 'list-day-evening', 'list-traits'
  ].forEach(id => {
    const el = document.getElementById(id);
    if (el) el._renderKey = null;
  });

  populateFilterControls();
  applyFiltersAndRender();
}

// --- 14. BOOTSTRAP APPLICATION ---
window.addEventListener('DOMContentLoaded', () => {
  setupEventListeners();
  loadProgramSummaryData();
  processRawDataset([]);
});
