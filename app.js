// State variables
let parsedResources = [];
let generatedScheduleData = null;

// DOM Elements
const howToUseBtn = document.getElementById('howToUseBtn');
const howToUseModal = document.getElementById('howToUseModal');
const closeBtn = document.querySelector('.close-btn');

const startDateInput = document.getElementById('startDate');
const endDateInput = document.getElementById('endDate');

const downloadTemplateBtn = document.getElementById('downloadTemplateBtn');
const excelUpload = document.getElementById('excelUpload');
const uploadStatus = document.getElementById('uploadStatus');
const generateScheduleBtn = document.getElementById('generateScheduleBtn');

const errorBox = document.getElementById('errorBox');
const successBox = document.getElementById('successBox');
const violationBox = document.getElementById('violationBox');
const violationList = document.getElementById('violationList');

const outputCard = document.getElementById('outputCard');
const scheduleTable = document.getElementById('scheduleTable');
const exportExcelBtn = document.getElementById('exportExcelBtn');

// Initialize Dates to next month
document.addEventListener('DOMContentLoaded', () => {
    const today = new Date();
    const nextMonth = new Date(today.getFullYear(), today.getMonth() + 1, 1);
    const endOfNextMonth = new Date(today.getFullYear(), today.getMonth() + 2, 0);
    
    startDateInput.value = formatDateToISO(nextMonth);
    endDateInput.value = formatDateToISO(endOfNextMonth);
});

// Format Date helper
function formatDateToISO(date) {
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const d = String(date.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
}

// Modal Toggle
howToUseBtn.addEventListener('click', () => {
    howToUseModal.style.display = 'flex';
});

closeBtn.addEventListener('click', () => {
    howToUseModal.style.display = 'none';
});

window.addEventListener('click', (e) => {
    if (e.target === howToUseModal) {
        howToUseModal.style.display = 'none';
    }
});

// Template Downloader
downloadTemplateBtn.addEventListener('click', () => {
    const headers = [['Resource_Name', 'Department_Mapped', 'Max_Hours_Allowed', 'Dates_Absent']];
    const exampleRow = ['Dr. Smith', 'Cardiology', 40, '03/08/2026, 10/08/2026'];
    const data = [...headers, exampleRow];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, "Scheduler_Inputs");
    
    XLSX.writeFile(wb, "Scheduler_Inputs_Template.xlsx");
});

// File Upload parsing & validation
excelUpload.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    hideNotifications();
    uploadStatus.innerText = "Parsing file...";
    generateScheduleBtn.disabled = true;

    const reader = new FileReader();
    reader.onload = function(evt) {
        try {
            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array' });

            // Check if sheet exists
            if (!workbook.SheetNames.includes("Scheduler_Inputs")) {
                showError("Uploaded Excel must contain a sheet named 'Scheduler_Inputs'. Please download the template for reference.");
                uploadStatus.innerText = "Error: Invalid sheet name.";
                return;
            }

            const ws = workbook.Sheets["Scheduler_Inputs"];
            const jsonData = XLSX.utils.sheet_to_json(ws, { header: 1 });

            if (jsonData.length === 0) {
                showError("The uploaded file is empty.");
                uploadStatus.innerText = "Error: Empty file.";
                return;
            }

            // Check headers
            const fileHeaders = jsonData[0];
            const expectedHeaders = ['Resource_Name', 'Department_Mapped', 'Max_Hours_Allowed', 'Dates_Absent'];
            
            for (let i = 0; i < expectedHeaders.length; i++) {
                if (!fileHeaders[i] || fileHeaders[i].toString().trim() !== expectedHeaders[i]) {
                    showError(`Header mismatch. Column ${i+1} must be '${expectedHeaders[i]}' but found '${fileHeaders[i] || 'Empty'}'`);
                    uploadStatus.innerText = "Error: Invalid headers.";
                    return;
                }
            }

            // Parse data rows
            const resources = [];
            for (let r = 1; r < jsonData.length; r++) {
                const row = jsonData[r];
                if (row.length === 0 || row.every(val => val === undefined || val === null || val === "")) {
                    continue; // Skip empty rows
                }

                const resourceName = row[0] ? row[0].toString().trim() : '';
                const deptMapped = row[1] ? row[1].toString().trim() : '';
                const maxHours = row[2];
                const datesAbsentStr = row[3] ? row[3].toString().trim() : '';

                if (!resourceName) {
                    showError(`Row ${r + 1}: 'Resource_Name' cannot be empty.`);
                    uploadStatus.innerText = `Error: Missing Resource_Name in Row ${r + 1}`;
                    return;
                }

                if (!deptMapped) {
                    showError(`Row ${r + 1}: 'Department_Mapped' cannot be empty.`);
                    uploadStatus.innerText = `Error: Missing Department_Mapped in Row ${r + 1}`;
                    return;
                }

                if (maxHours === undefined || maxHours === null || isNaN(maxHours) || Number(maxHours) < 0) {
                    showError(`Row ${r + 1}: 'Max_Hours_Allowed' must be a non-negative number. Found: '${maxHours}'`);
                    uploadStatus.innerText = `Error: Invalid Max_Hours_Allowed in Row ${r + 1}`;
                    return;
                }

                // Check Dates Absent format: list of DD/MM/YYYY
                const parsedAbsentDates = [];
                if (datesAbsentStr) {
                    const dateParts = datesAbsentStr.split(',');
                    const datePattern = /^\s*(\d{2})\/(\d{2})\/(\d{4})\s*$/;
                    for (const part of dateParts) {
                        const cleanPart = part.trim();
                        if (!cleanPart) continue;
                        
                        const match = cleanPart.match(datePattern);
                        if (!match) {
                            showError(`Row ${r + 1}: Date '${cleanPart}' in 'Dates_Absent' does not match the expected DD/MM/YYYY format.`);
                            uploadStatus.innerText = `Error: Invalid date format in Row ${r + 1}`;
                            return;
                        }
                        
                        const [_, dd, mm, yyyy] = match;
                        const dateObj = new Date(parseInt(yyyy), parseInt(mm) - 1, parseInt(dd));
                        if (isNaN(dateObj.getTime())) {
                            showError(`Row ${r + 1}: Date '${cleanPart}' is an invalid calendar date.`);
                            uploadStatus.innerText = `Error: Invalid calendar date in Row ${r + 1}`;
                            return;
                        }
                        parsedAbsentDates.push(dateObj);
                    }
                }

                resources.push({
                    name: resourceName,
                    department: deptMapped,
                    maxHours: Number(maxHours),
                    absentDates: parsedAbsentDates
                });
            }

            if (resources.length === 0) {
                showError("No valid rows of data were found below the header row.");
                uploadStatus.innerText = "Error: No data rows found.";
                return;
            }

            parsedResources = resources;
            uploadStatus.innerHTML = `✅ Successfully loaded <strong>${resources.length}</strong> resource mappings.`;
            generateScheduleBtn.disabled = false;

        } catch (err) {
            console.error(err);
            showError("Could not read the uploaded Excel file. Ensure it is a valid .xlsx or .xls file.");
            uploadStatus.innerText = "Error parsing file.";
        }
    };
    reader.readAsArrayBuffer(file);
});

// Run Scheduler Event
generateScheduleBtn.addEventListener('click', () => {
    hideNotifications();

    const startVal = startDateInput.value;
    const endVal = endDateInput.value;
    
    if (!startVal || !endVal) {
        showError("Please specify both Start Date and End Date.");
        return;
    }

    const start = new Date(startVal);
    const end = new Date(endVal);

    if (end < start) {
        showError("End Date must be on or after Start Date.");
        return;
    }

    // Read weekly off checkboxes
    const defaultAbsentCheckboxes = document.querySelectorAll('input[name="defaultAbsent"]:checked');
    const defaultAbsentDays = Array.from(defaultAbsentCheckboxes).map(cb => parseInt(cb.value));

    const dailyShiftHours = parseInt(document.getElementById('dailyHours').value);
    const minDeptHours = parseInt(document.getElementById('minDeptHours').value);
    const minResourceDays = parseInt(document.getElementById('minResourceDays').value);

    // Initialize scheduler
    const scheduler = new OptimalScheduler({
        resources: parsedResources,
        startDate: startVal,
        endDate: endVal,
        defaultAbsentDays,
        dailyShiftHours,
        minDeptHours,
        minResourceDays
    });

    const result = scheduler.solve();
    generatedScheduleData = {
        schedule: result.schedule,
        violations: result.violations,
        dates: scheduler.dates,
        resourceNames: scheduler.resourceNames,
        departments: scheduler.departments
    };

    // Render results
    renderScheduleTable(generatedScheduleData);

    if (result.violations.length > 0) {
        violationList.innerHTML = '';
        result.violations.forEach(v => {
            const li = document.createElement('li');
            li.innerText = v.message;
            violationList.appendChild(li);
        });
        violationBox.style.display = 'block';
    } else {
        successBox.style.display = 'block';
    }

    outputCard.style.display = 'block';
});

// Render the UI table grid
function renderScheduleTable(data) {
    const thead = scheduleTable.querySelector('thead');
    const tbody = scheduleTable.querySelector('tbody');

    thead.innerHTML = '';
    tbody.innerHTML = '';

    // Create header: Date | Day | Resource 1 | Resource 2 | ...
    const headerRow = document.createElement('tr');
    
    const thDate = document.createElement('th');
    thDate.innerText = 'Date';
    headerRow.appendChild(thDate);

    const thDay = document.createElement('th');
    thDay.innerText = 'Day of Week';
    headerRow.appendChild(thDay);

    data.resourceNames.forEach(name => {
        const th = document.createElement('th');
        th.innerText = name;
        headerRow.appendChild(th);
    });

    thead.appendChild(headerRow);

    // Create body rows
    const dayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    
    data.dates.forEach(d => {
        const dateStr = d.toISOString().split('T')[0];
        const row = document.createElement('tr');

        // Date cell
        const tdDate = document.createElement('td');
        tdDate.innerText = dateStr;
        row.appendChild(tdDate);

        // Day cell
        const tdDay = document.createElement('td');
        tdDay.innerText = dayNames[d.getDay()];
        row.appendChild(tdDay);

        // Resource cells
        data.resourceNames.forEach(name => {
            const td = document.createElement('td');
            const assignedDept = data.schedule[dateStr][name];
            
            if (assignedDept) {
                td.innerText = assignedDept;
                td.style.fontWeight = 'bold';
                td.style.color = 'var(--primary)';
            } else {
                td.innerText = '-';
                td.style.color = 'var(--text-muted)';
            }
            row.appendChild(td);
        });

        tbody.appendChild(row);
    });
}

// Export final schedule to .xlsx
exportExcelBtn.addEventListener('click', () => {
    if (!generatedScheduleData) return;

    const data = generatedScheduleData;
    const dayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

    // 1. Build the schedule grid sheet
    const scheduleRows = [];
    
    // Header
    const headers = ['Date', 'Day of Week', ...data.resourceNames];
    scheduleRows.push(headers);

    data.dates.forEach(d => {
        const dateStr = d.toISOString().split('T')[0];
        const row = [dateStr, dayNames[d.getDay()]];
        data.resourceNames.forEach(name => {
            row.push(data.schedule[dateStr][name] || '-');
        });
        scheduleRows.push(row);
    });

    const wb = XLSX.utils.book_new();
    const wsSchedule = XLSX.utils.aoa_to_sheet(scheduleRows);
    XLSX.utils.book_append_sheet(wb, wsSchedule, "Final_Schedule");

    // 2. Build the violations sheet (if any)
    const violationRows = [['Violation Type', 'Details / Description']];
    data.violations.forEach(v => {
        violationRows.push([v.type, v.message]);
    });
    const wsViolations = XLSX.utils.aoa_to_sheet(violationRows);
    XLSX.utils.book_append_sheet(wb, wsViolations, "Violations_Log");

    XLSX.writeFile(wb, "Finalized_Schedule.xlsx");
});

// UI Notification helpers
function showError(msg) {
    errorBox.innerText = msg;
    errorBox.style.display = 'block';
}

function hideNotifications() {
    errorBox.style.display = 'none';
    successBox.style.display = 'none';
    violationBox.style.display = 'none';
    outputCard.style.display = 'none';
}
