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
        if (value !== "" && value !== null && !isNaN(value)) {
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
        if (value !== "" && value !== null && !isNaN(value)) {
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
        return count > 0 ? Number((sum / count).toFixed(1)) : 0; // Return 0 or null if no data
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
                if (!isNaN(numA) && !isNaN(numB)) return numA - numB;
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

        if (!isNaN(boyVal)) {
            map[key].boySum += Number(boyVal);
            map[key].boyCount++;
        }
        if (!isNaN(eoyVal)) {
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
            boyData.push(i.boyCount ? +(i.boySum / i.boyCount).toFixed(1) : 0);
            eoyData.push(i.eoyCount ? +(i.eoySum / i.eoyCount).toFixed(1) : 0);
        });

    return {
        labels,
        boyData,
        eoyData
    };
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
        if (!isNaN(boyVal)) {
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
            dataArr.push(i.count ? +(i.sum / i.count).toFixed(1) : 0);
        });

    return {
        labels,
        data: dataArr
    };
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
        if (!isNaN(eoyVal)) {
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
            dataArr.push(i.count ? +(i.sum / i.count).toFixed(1) : 0);
        });

    return {
        labels,
        data: dataArr
    };
}

// --- FILTERS ---
// --- Get Filtered Grade Data Graph ---

function getFilteredGradeData(grade, viewType) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    data.shift(); // header remove

    const yearMap = {};

    data.forEach(row => {
        const yr = row[COL_SOURCE_YEAR];
        const grd = row[COL_GRADE];

        if (String(grd) !== String(grade)) return;

        if (!yearMap[yr]) {
            yearMap[yr] = {
                boySum: 0,
                boyCount: 0,
                eoySum: 0,
                eoyCount: 0
            };
        }
        const boyVal = row[COL_BOY_MATH_PCT];
        const eoyVal = row[COL_EOY_MATH_PCT];

        if (!isNaN(boyVal)) {
            yearMap[yr].boySum += Number(boyVal);
            yearMap[yr].boyCount++;
        }
        if (!isNaN(eoyVal)) {
            yearMap[yr].eoySum += Number(eoyVal);
            yearMap[yr].eoyCount++;
        }
    });

    const labels = Object.keys(yearMap).sort();
    const boyData = [];
    const eoyData = [];

    labels.forEach(y => {
        const d = yearMap[y];
        boyData.push(d.boyCount ? +(d.boySum / d.boyCount).toFixed(1) : 0);
        eoyData.push(d.eoyCount ? +(d.eoySum / d.eoyCount).toFixed(1) : 0);
    });

    return {
        labels,
        boyData,
        eoyData,
        viewType
    };
}