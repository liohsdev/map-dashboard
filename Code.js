// Name of the sheet containing the data
const SHEET_NAME = 'COMBINED_DATA';

// Column Indices (0-based) based on provided PRD
const COL_GRADE = 1;
const COL_BOY_READ_PCT = 2;
const COL_EOY_READ_PCT = 3;
const COL_BOY_MATH_PCT = 4;
const COL_EOY_MATH_PCT = 5;
const COL_BOY_READ_RIT = 6;
const COL_EOY_READ_RIT = 7;
const COL_BOY_MATH_RIT = 8;
const COL_EOY_MATH_RIT = 9;
const COL_SOURCE_YEAR = 10;
const COL_GENDER = 11;
const COL_MS_HS = 12;

/**
 * Serves the HTML file when the user accesses the Web App URL.
 */
function doGet() {
    return HtmlService.createTemplateFromFile('index')
        .evaluate()
        .setTitle('School MAP Scores Dashboard')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


function isValidNumber(val) {
  return val !== "" && val !== null && !isNaN(val);
}


/**
 * Fetches unique SOURCE_YEAR values for the dropdown.
 */
function getUniqueYears() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${SHEET_NAME}" not found.`);

    // Get all data from the sheet
    const data = sheet.getDataRange().getValues();
    // Remove header row
    data.shift();

    const years = new Set();
    data.forEach(row => {
        const year = row[COL_SOURCE_YEAR];
        if (year) years.add(year);
    });

    // Return sorted years
    return Array.from(years).sort();
}

/**
 * Main function to aggregate data for the selected year.
 */
function getDashboardData(selectedYear) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`Sheet "${SHEET_NAME}" not found.`);

    const data = sheet.getDataRange().getValues();
    // Remove header
    data.shift();

    // --- Structures to hold aggregations ---

    // Global Metrics
    const globalSums = {
        mathPct: {
            boy: 0,
            eoy: 0,
            countBoy: 0,
            countEoy: 0
        },
        readPct: {
            boy: 0,
            eoy: 0,
            countBoy: 0,
            countEoy: 0
        },
        mathRit: {
            boy: 0,
            eoy: 0,
            countBoy: 0,
            countEoy: 0
        },
        readRit: {
            boy: 0,
            eoy: 0,
            countBoy: 0,
            countEoy: 0
        }
    };

    // Grouped Data: Objects where keys are the Grade/Division/Gender labels
    const grades = {};
    const divisions = {};
    const gender = {};

    // Helper to initialize a group object if it doesn't exist
    function initGroup(obj) {
        return {
            mathPct: {
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            },
            readPct: {
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            },
            mathRit: {
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            },
            readRit: {
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            }
        };
    }

    // Helper to process a single value and add to accumulator
    function accumulate(value, targetObj, type, period) {
        // Check if value is a valid number
        if (value !== "" && value !== null && isValidNumber(value)) {
            const num = parseFloat(value);
            if (period === 'boy') {
                targetObj[type].boySum += num;
                targetObj[type].boyCount++;
            } else {
                targetObj[type].eoySum += num;
                targetObj[type].eoyCount++;
            }
        }
    }

    // Helper for Global metrics (simpler structure)
    function accumulateGlobal(value, targetObj, period) {
        if (value !== "" && value !== null && isValidNumber(value)) {
            const num = parseFloat(value);
            if (period === 'boy') {
                targetObj.boy += num;
                targetObj.countBoy++;
            } else {
                targetObj.eoy += num;
                targetObj.countEoy++;
            }
        }
    }

    // --- Iterate Data ---
    data.forEach(row => {
        if (row[COL_SOURCE_YEAR] !== selectedYear) return;

        const grade = row[COL_GRADE];
        const div = row[COL_MS_HS];
        const gen = row[COL_GENDER];

        // Extract raw values
        const boyReadPct = row[COL_BOY_READ_PCT];
        const eoyReadPct = row[COL_EOY_READ_PCT];
        const boyMathPct = row[COL_BOY_MATH_PCT];
        const eoyMathPct = row[COL_EOY_MATH_PCT];
        const boyReadRit = row[COL_BOY_READ_RIT];
        const eoyReadRit = row[COL_EOY_READ_RIT];
        const boyMathRit = row[COL_BOY_MATH_RIT];
        const eoyMathRit = row[COL_EOY_MATH_RIT];

        // 1. Accumulate Global Metrics
        accumulateGlobal(boyMathPct, globalSums.mathPct, 'boy');
        accumulateGlobal(eoyMathPct, globalSums.mathPct, 'eoy');
        accumulateGlobal(boyReadPct, globalSums.readPct, 'boy');
        accumulateGlobal(eoyReadPct, globalSums.readPct, 'eoy');
        accumulateGlobal(boyMathRit, globalSums.mathRit, 'boy');
        accumulateGlobal(eoyMathRit, globalSums.mathRit, 'eoy');
        accumulateGlobal(boyReadRit, globalSums.readRit, 'boy');
        accumulateGlobal(eoyReadRit, globalSums.readRit, 'eoy');

        // 2. Accumulate Groups

        // Initialize keys if missing
        if (!grades[grade]) grades[grade] = initGroup();
        if (!divisions[div]) divisions[div] = initGroup();
        if (!gender[gen]) gender[gen] = initGroup();

        const groupList = [grades[grade], divisions[div], gender[gen]];

        groupList.forEach(group => {
            accumulate(boyMathPct, group, 'mathPct', 'boy');
            accumulate(eoyMathPct, group, 'mathPct', 'eoy');

            accumulate(boyReadPct, group, 'readPct', 'boy');
            accumulate(eoyReadPct, group, 'readPct', 'eoy');

            accumulate(boyMathRit, group, 'mathRit', 'boy');
            accumulate(eoyMathRit, group, 'mathRit', 'eoy');

            accumulate(boyReadRit, group, 'readRit', 'boy');
            accumulate(eoyReadRit, group, 'readRit', 'eoy');
        });
    });

    // --- Calculate Averages & Format for Frontend ---

    function safeAvg(sum, count) {
        return count > 0 ? Math.round(sum / count) : 0; // Return 0 or null if no data
    }

    // Process Groups into Arrays (Labels, BOY array, EOY array)
    function formatGroupData(groupObj, sortLabels = false) {
        let labels = Object.keys(groupObj);

        // Sort logic: Numeric for grades, Alphabetical otherwise
        if (sortLabels) {
            labels.sort((a, b) => {
                // Try to sort numerically if possible (Grades 6, 7, 8...)
                const numA = parseInt(a.replace(/\D/g, '')); // remove non-digits
                const numB = parseInt(b.replace(/\D/g, ''));
                if (isValidNumber(numA) && isValidNumber(numB)) return numA - numB;
                return a.localeCompare(b);
            });
        } else {
            labels.sort();
        }

        const result = {
            labels: labels,
            mathPctBOY: [],
            mathPctEOY: [],
            readPctBOY: [],
            readPctEOY: [],
            mathRitBOY: [],
            mathRitEOY: [],
            readRitBOY: [],
            readRitEOY: []
        };

        labels.forEach(lbl => {
            const data = groupObj[lbl];
            result.mathPctBOY.push(safeAvg(data.mathPct.boySum, data.mathPct.boyCount));
            result.mathPctEOY.push(safeAvg(data.mathPct.eoySum, data.mathPct.eoyCount));

            result.readPctBOY.push(safeAvg(data.readPct.boySum, data.readPct.boyCount));
            result.readPctEOY.push(safeAvg(data.readPct.eoySum, data.readPct.eoyCount));

            result.mathRitBOY.push(safeAvg(data.mathRit.boySum, data.mathRit.boyCount));
            result.mathRitEOY.push(safeAvg(data.mathRit.eoySum, data.mathRit.eoyCount));

            result.readRitBOY.push(safeAvg(data.readRit.boySum, data.readRit.boyCount));
            result.readRitEOY.push(safeAvg(data.readRit.eoySum, data.readRit.eoyCount));
        });

        return result;
    }

    return {
        metrics: {
            mathPct: {
                boy: safeAvg(globalSums.mathPct.boy, globalSums.mathPct.countBoy),
                eoy: safeAvg(globalSums.mathPct.eoy, globalSums.mathPct.countEoy)
            },
            readPct: {
                boy: safeAvg(globalSums.readPct.boy, globalSums.readPct.countBoy),
                eoy: safeAvg(globalSums.readPct.eoy, globalSums.readPct.countEoy)
            },
            mathRit: {
                boy: safeAvg(globalSums.mathRit.boy, globalSums.mathRit.countBoy),
                eoy: safeAvg(globalSums.mathRit.eoy, globalSums.mathRit.countEoy)
            },
            readRit: {
                boy: safeAvg(globalSums.readRit.boy, globalSums.readRit.countBoy),
                eoy: safeAvg(globalSums.readRit.eoy, globalSums.readRit.countEoy)
            }
        },
        grades: formatGroupData(grades, true), // Sort grades numerically
        divisions: formatGroupData(divisions),
        gender: formatGroupData(gender)
    };
}



// --- Get All Years All Grades  All BOY AND EOY Single Graph ---

function getAllYearsAllGradesSingleGraph() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet not found');

    const data = sheet.getDataRange().getValues();
    data.shift(); // header remove

    const map = {};

    data.forEach(row => {
        const year = row[COL_SOURCE_YEAR];
        const grade = row[COL_GRADE];
        if (!year || !grade) return;

        const key = `${year}-G${grade}`;

        if (!map[key]) {
            map[key] = {
                year,
                grade,
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            };
        }

        const boyVal = row[COL_BOY_MATH_PCT];
        const eoyVal = row[COL_EOY_MATH_PCT];

        if (isValidNumber(boyVal)) {
            map[key].boySum += Number(boyVal);
            map[key].boyCount++;
        }
        if (isValidNumber(eoyVal)) {
            map[key].eoySum += Number(eoyVal);
            map[key].eoyCount++;
        }
    });

    const labels = [];
    const boyData = [];
    const eoyData = [];

    Object.values(map)
        .sort((a, b) =>
            a.year.toString().localeCompare(b.year.toString()) ||
            a.grade - b.grade
        )
        .forEach(i => {
            labels.push(`${i.year} - G${i.grade}`);
            boyData.push(i.boyCount ? Math.round(i.boySum / i.boyCount) : 0);
            eoyData.push(i.eoyCount ? Math.round(i.eoySum / i.eoyCount) : 0);

        });

    return {
        labels,
        boyData,
        eoyData
    };
}

function getAllYearsMathGraph() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const grade = r[1];
    if (!grade) return;

    if (!map[grade]) {
      map[grade] = { g: grade, bS: 0, bC: 0, eS: 0, eC: 0 };
    }

    if (isValidNumber(r[4])) { // BOY Math %
      map[grade].bS += Number(r[4]);
      map[grade].bC++;
    }

    if (isValidNumber(r[5])) { // EOY Math %
      map[grade].eS += Number(r[5]);
      map[grade].eC++;
    }
  });

  const labels = [], boyData = [], eoyData = [];

  Object.values(map)
    .sort((a, b) => a.g - b.g)
    .forEach(i => {
      labels.push('G' + i.g);
      boyData.push(i.bC ? Math.round(i.bS / i.bC) : 0);
      eoyData.push(i.eC ? Math.round(i.eS / i.eC) : 0);
    });

  return { labels, boyData, eoyData };
}


function getAllYearsReadingGraph() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const grade = r[1];
    if (!grade) return;

    if (!map[grade]) {
      map[grade] = { g: grade, bS: 0, bC: 0, eS: 0, eC: 0 };
    }

    if (isValidNumber(r[2])) { // BOY Reading %
      map[grade].bS += Number(r[2]);
      map[grade].bC++;
    }

    if (isValidNumber(r[3])) { // EOY Reading %
      map[grade].eS += Number(r[3]);
      map[grade].eC++;
    }
  });

  const labels = [], boyData = [], eoyData = [];

  Object.values(map)
    .sort((a, b) => a.g - b.g)
    .forEach(i => {
      labels.push('G' + i.g);
      boyData.push(i.bC ? Math.round(i.bS / i.bC) : 0);
      eoyData.push(i.eC ? Math.round(i.eS / i.eC) : 0);
    });

  return { labels, boyData, eoyData };
}




// --- Get All Years All Grades  All BOY Only Graph ---


function getAllYearsAllGradesOnlyBOY() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    data.shift();

    const map = {};

    data.forEach(row => {
        const year = row[COL_SOURCE_YEAR];
        const grade = row[COL_GRADE];
        if (!year || !grade) return;

        const key = `${year}-G${grade}`;

        if (!map[key]) {
            map[key] = {
                year,
                grade,
                sum: 0,
                count: 0
            };
        }

        const boyVal = row[COL_BOY_MATH_PCT];
        if (isValidNumber(boyVal)) {
            map[key].sum += Number(boyVal);
            map[key].count++;
        }
    });

    const labels = [];
    const dataArr = [];

    Object.values(map)
        .sort((a, b) =>
            a.year.toString().localeCompare(b.year.toString()) || a.grade - b.grade
        )
        .forEach(i => {
            labels.push(`${i.year} - G${i.grade}`);
            dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
        });

    return {
        labels,
        data: dataArr
    };
}

function getAllYearsAllGradesMathBOY() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    const grade = r[1];
    if (!year || !grade) return;

    const key = year + '-G' + grade;

    if (!map[key]) {
      map[key] = { y: year, g: grade, sum: 0, count: 0 };
    }

    const val = r[4]; // BOY Math %
    if (isValidNumber(val)) {
      map[key].sum += Number(val);
      map[key].count++;
    }
  });

  const labels = [];
  const dataArr = [];

  Object.values(map)
    .sort((a, b) => a.y - b.y || a.g - b.g)
    .forEach(i => {
      labels.push(i.y + ' - G' + i.g);
      dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
    });

  return { labels, data: dataArr };
}

function getAllYearsAllGradesReadingBOY() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    const grade = r[1];
    if (!year || !grade) return;

    const key = year + '-G' + grade;

    if (!map[key]) {
      map[key] = { y: year, g: grade, sum: 0, count: 0 };
    }

    const val = r[2]; // BOY Reading %
    if (isValidNumber(val)) {
      map[key].sum += Number(val);
      map[key].count++;
    }
  });

  const labels = [];
  const dataArr = [];

  Object.values(map)
    .sort((a, b) => a.y - b.y || a.g - b.g)
    .forEach(i => {
      labels.push(i.y + ' - G' + i.g);
      dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
    });

  return { labels, data: dataArr };
}


// --- Get All Years All Grades  All EOY Only Graph ---

function getAllYearsAllGradesOnlyEOY() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    data.shift();

    const map = {};

    data.forEach(row => {
        const year = row[COL_SOURCE_YEAR];
        const grade = row[COL_GRADE];
        if (!year || !grade) return;

        const key = `${year}-G${grade}`;

        if (!map[key]) {
            map[key] = {
                year,
                grade,
                sum: 0,
                count: 0
            };
        }

        const eoyVal = row[COL_EOY_MATH_PCT];
        if (isValidNumber(eoyVal)) {
            map[key].sum += Number(eoyVal);
            map[key].count++;
        }
    });

    const labels = [];
    const dataArr = [];

    Object.values(map)
        .sort((a, b) =>
            a.year.toString().localeCompare(b.year.toString()) || a.grade - b.grade
        )
        .forEach(i => {
            labels.push(`${i.year} - G${i.grade}`);
            dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
        });

    return {
        labels,
        data: dataArr
    };
}


function getAllYearsAllGradesMathEOY() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    const grade = r[1];
    if (!year || !grade) return;

    const key = year + '-G' + grade;

    if (!map[key]) {
      map[key] = { y: year, g: grade, sum: 0, count: 0 };
    }

    const val = r[5]; // EOY Math %
    if (isValidNumber(val)) {
      map[key].sum += Number(val);
      map[key].count++;
    }
  });

  const labels = [];
  const dataArr = [];

  Object.values(map)
    .sort((a, b) => a.y - b.y || a.g - b.g)
    .forEach(i => {
      labels.push(i.y + ' - G' + i.g);
      dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
    });

  return { labels, data: dataArr };
}

function getAllYearsAllGradesReadingEOY() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    const grade = r[1];
    if (!year || !grade) return;

    const key = year + '-G' + grade;

    if (!map[key]) {
      map[key] = { y: year, g: grade, sum: 0, count: 0 };
    }

    const val = r[3]; // EOY Reading %
    if (isValidNumber(val)) {
      map[key].sum += Number(val);
      map[key].count++;
    }
  });

  const labels = [];
  const dataArr = [];

  Object.values(map)
    .sort((a, b) => a.y - b.y || a.g - b.g)
    .forEach(i => {
      labels.push(i.y + ' - G' + i.g);
      dataArr.push(i.count ? Math.round(i.sum / i.count) : 0);
    });

  return { labels, data: dataArr };
}

function getGlobalMathAverages() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    if (!year) return;

    if (!map[year]) {
      map[year] = { bS:0, bC:0, eS:0, eC:0 };
    }

    if (isValidNumber(r[4])) { map[year].bS += +r[4]; map[year].bC++; }
    if (isValidNumber(r[5])) { map[year].eS += +r[5]; map[year].eC++; }
  });

  const labels=[], boyData=[], eoyData=[];

  Object.keys(map).sort().forEach(y=>{
    const d=map[y];
    labels.push(y);
    boyData.push(d.bC ? Math.round(d.bS/d.bC) : 0);
    eoyData.push(d.eC ? Math.round(d.eS/d.eC) : 0);
  });

  return { labels, boyData, eoyData };
}

function getGlobalReadingAverages() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('COMBINED_DATA');
  const data = sheet.getDataRange().getValues();
  data.shift();

  const map = {};

  data.forEach(r => {
    const year = r[10];
    if (!year) return;

    if (!map[year]) {
      map[year] = { bS:0, bC:0, eS:0, eC:0 };
    }

    if (isValidNumber(r[2])) { map[year].bS += +r[2]; map[year].bC++; }
    if (isValidNumber(r[3])) { map[year].eS += +r[3]; map[year].eC++; }
  });

  const labels=[], boyData=[], eoyData=[];

  Object.keys(map).sort().forEach(y=>{
    const d=map[y];
    labels.push(y);
    boyData.push(d.bC ? Math.round(d.bS/d.bC) : 0);
    eoyData.push(d.eC ? Math.round(d.eS/d.eC) : 0);
  });

  return { labels, boyData, eoyData };
}



// --- FILTERS ---
// --- Get Filtered Grade Data Graph ---

function getFilteredGradeData(grade, viewType) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  data.shift();

  const yearMap = {};

  data.forEach(row => {
    const yr = row[COL_SOURCE_YEAR];
    const grd = row[COL_GRADE];
    if (String(grd) !== String(grade)) return;

    if (!yearMap[yr]) {
      yearMap[yr] = {
        mathBoyS:0, mathBoyC:0, mathEoyS:0, mathEoyC:0,
        readBoyS:0, readBoyC:0, readEoyS:0, readEoyC:0
      };
    }

    // Math
    if (isValidNumber(row[COL_BOY_MATH_PCT])) {
      yearMap[yr].mathBoyS += Number(row[COL_BOY_MATH_PCT]);
      yearMap[yr].mathBoyC++;
    }

    if (isValidNumber(row[COL_EOY_MATH_PCT])) {
      yearMap[yr].mathEoyS += Number(row[COL_EOY_MATH_PCT]);
      yearMap[yr].mathEoyC++;
    }

    // Reading
    if (isValidNumber(row[COL_BOY_READ_PCT])) {
      yearMap[yr].readBoyS += Number(row[COL_BOY_READ_PCT]);
      yearMap[yr].readBoyC++;
    }

    if (isValidNumber(row[COL_EOY_READ_PCT])) {
      yearMap[yr].readEoyS += Number(row[COL_EOY_READ_PCT]);
      yearMap[yr].readEoyC++;
    }
  });

  const labels = [];
  const mathBoy = [], mathEoy = [];
  const readBoy = [], readEoy = [];

  Object.keys(yearMap).sort().forEach(y => {
    const d = yearMap[y];
    labels.push(y);

    mathBoy.push(d.mathBoyC ? Math.round(d.mathBoyS/d.mathBoyC) : 0);
    mathEoy.push(d.mathEoyC ? Math.round(d.mathEoyS/d.mathEoyC) : 0);

    readBoy.push(d.readBoyC ? Math.round(d.readBoyS/d.readBoyC) : 0);
    readEoy.push(d.readEoyC ? Math.round(d.readEoyS/d.readEoyC) : 0);
  });

  return {
    labels,
    mathBoy,
    mathEoy,
    readBoy,
    readEoy,
    viewType
  };
}


