/**
 * Timetable Scheduler App UI and Excel Handler
 */

document.addEventListener('DOMContentLoaded', () => {
  // Initial demo/sandbox state
  let currentScheduler = null;
  let allSchedules = [];
  let selectedScheduleIndex = 0;

  // DOM Elements
  const btnDownloadTemplate = document.getElementById('btn-download-template');
  const fileUploadInput = document.getElementById('file-upload');
  const uploadErrorContainer = document.getElementById('upload-error');
  const uploadErrorText = document.getElementById('upload-error-text');
  
  const sectionConfiguration = document.getElementById('section-configuration');
  const sectionResults = document.getElementById('section-results');
  
  const btnHowToUse = document.getElementById('btn-how-to-use');
  const modalHowToUse = document.getElementById('modal-how-to-use');
  const modalClose = document.querySelector('.modal-close');

  const containerScheduleView = document.getElementById('schedule-view-container');
  const containerViolationsList = document.getElementById('violations-list');
  const alternateSchedulesContainer = document.getElementById('alternate-schedules');
  const statsContainer = document.getElementById('stats-summary');

  // How to Use Modal
  btnHowToUse.addEventListener('click', () => {
    modalHowToUse.classList.add('active');
  });
  modalClose.addEventListener('click', () => {
    modalHowToUse.classList.remove('active');
  });
  window.addEventListener('click', (e) => {
    if (e.target === modalHowToUse) {
      modalHowToUse.classList.remove('active');
    }
  });

  // Excel template downloader
  btnDownloadTemplate.addEventListener('click', () => {
    try {
      const wb = XLSX.utils.book_new();

      // 1. Config Sheet
      const configData = [
        ["Parameter", "Value", "Description"],
        ["Start Date", "2026-08-01", "Start date of the scheduling period (YYYY-MM-DD)"],
        ["End Date", "2026-08-07", "End date of the scheduling period (YYYY-MM-DD)"],
        ["Shift Duration Hours", 8, "Work hours for a single resource assignment day"],
        ["Default Absent Weekdays", "Saturday, Sunday", "Comma-separated list of weekdays (e.g. Saturday, Sunday)"]
      ];
      const wsConfig = XLSX.utils.aoa_to_sheet(configData);
      XLSX.utils.book_append_sheet(wb, wsConfig, "1_Configuration");

      // 2. Resources Sheet
      const resourcesData = [
        ["Resource ID", "Resource Name", "Min Hours Needed", "Max Hours Limit", "Specific Absent Dates"],
        ["DR_SMITH", "Dr. Smith", 16, 40, "2026-08-05, 2026-08-06"],
        ["DR_JONES", "Dr. Jones", 24, 48, ""],
        ["DR_TAYLOR", "Dr. Taylor", 8, 32, "2026-08-02"]
      ];
      const wsResources = XLSX.utils.aoa_to_sheet(resourcesData);
      XLSX.utils.book_append_sheet(wb, wsResources, "2_Resources");

      // 3. Departments Sheet
      const deptsData = [
        ["Dept ID", "Dept Name", "Min Total Hours Needed", "Max Total Hours Limit", "Min Days per Resource", "Max Days per Resource"],
        ["CARDIOLOGY", "Cardiology", 16, 40, 1, 5],
        ["PEDIATRICS", "Pediatrics", 16, 40, 1, 5],
        ["EMERGENCY", "Emergency", 24, 48, 1, 5]
      ];
      const wsDepts = XLSX.utils.aoa_to_sheet(deptsData);
      XLSX.utils.book_append_sheet(wb, wsDepts, "3_Departments");

      // 4. Mappings Sheet
      const mappingsData = [
        ["Resource ID", "Dept ID", "Is Feasible"],
        ["DR_SMITH", "CARDIOLOGY", "YES"],
        ["DR_SMITH", "PEDIATRICS", "NO"],
        ["DR_SMITH", "EMERGENCY", "YES"],
        ["DR_JONES", "CARDIOLOGY", "YES"],
        ["DR_JONES", "PEDIATRICS", "YES"],
        ["DR_JONES", "EMERGENCY", "NO"],
        ["DR_TAYLOR", "CARDIOLOGY", "NO"],
        ["DR_TAYLOR", "PEDIATRICS", "YES"],
        ["DR_TAYLOR", "EMERGENCY", "YES"]
      ];
      const wsMappings = XLSX.utils.aoa_to_sheet(mappingsData);
      XLSX.utils.book_append_sheet(wb, wsMappings, "4_Mappings");

      XLSX.writeFile(wb, "Timetable_Scheduler_Template.xlsx");
    } catch (err) {
      alert("Error generating Excel template: " + err.message);
    }
  });

  // Excel template uploader & validator
  fileUploadInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    uploadErrorContainer.classList.add('hidden');
    
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Parse sheets
        const parsedData = validateAndParseWorkbook(workbook);
        
        // Setup Scheduler
        currentScheduler = new TimetableScheduler(
          parsedData.resources,
          parsedData.departments,
          parsedData.mappings,
          parsedData.startDate,
          parsedData.endDate,
          parsedData.defaultAbsentDays,
          parsedData.shiftHours
        );

        generateSchedule();
      } catch (err) {
        showUploadError(err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  });

  function showUploadError(msg) {
    uploadErrorText.innerText = msg;
    uploadErrorContainer.classList.remove('hidden');
    fileUploadInput.value = ''; // reset file input
  }

  function validateAndParseWorkbook(wb) {
    // Check sheets exist
    const expectedSheets = ["1_Configuration", "2_Resources", "3_Departments", "4_Mappings"];
    expectedSheets.forEach(sheet => {
      if (!wb.SheetNames.includes(sheet)) {
        throw new Error(`Missing required sheet: "${sheet}". Please download and use the official template.`);
      }
    });

    // 1. Config Parsing
    const configSheet = wb.Sheets["1_Configuration"];
    const configRows = XLSX.utils.sheet_to_json(configSheet, { header: 1 });
    
    let startDate = "";
    let endDate = "";
    let shiftHours = 8;
    let defaultAbsentDays = [0, 6]; // Sun, Sat

    // Check header row
    if (!configRows[0] || configRows[0][0] !== "Parameter" || configRows[0][1] !== "Value") {
      throw new Error(`Sheet "1_Configuration" header mismatch. First row must be 'Parameter', 'Value', 'Description'.`);
    }

    for (let i = 1; i < configRows.length; i++) {
      const row = configRows[i];
      if (!row || row.length === 0) continue;
      const param = row[0];
      const val = row[1];

      if (param === "Start Date") {
        if (!val || isNaN(Date.parse(val))) throw new Error(`Row ${i + 1} of Configuration: 'Start Date' must be a valid date YYYY-MM-DD.`);
        startDate = val;
      } else if (param === "End Date") {
        if (!val || isNaN(Date.parse(val))) throw new Error(`Row ${i + 1} of Configuration: 'End Date' must be a valid date YYYY-MM-DD.`);
        endDate = val;
      } else if (param === "Shift Duration Hours") {
        const hrs = parseFloat(val);
        if (isNaN(hrs) || hrs <= 0) throw new Error(`Row ${i + 1} of Configuration: 'Shift Duration Hours' must be a positive number.`);
        shiftHours = hrs;
      } else if (param === "Default Absent Weekdays") {
        if (val) {
          const daysMap = { "sunday": 0, "monday": 1, "tuesday": 2, "wednesday": 3, "thursday": 4, "friday": 5, "saturday": 6 };
          defaultAbsentDays = val.split(',')
            .map(s => s.trim().toLowerCase())
            .filter(s => s in daysMap)
            .map(s => daysMap[s]);
        }
      }
    }

    if (!startDate || !endDate) throw new Error(`Configuration sheet is missing 'Start Date' or 'End Date'.`);
    if (new Date(startDate) > new Date(endDate)) throw new Error(`'Start Date' cannot be after 'End Date'.`);

    // 2. Resources Parsing
    const resSheet = wb.Sheets["2_Resources"];
    const resRows = XLSX.utils.sheet_to_json(resSheet, { header: 1 });
    const resources = [];

    // Header validation
    const expectedResHeaders = ["Resource ID", "Resource Name", "Min Hours Needed", "Max Hours Limit", "Specific Absent Dates"];
    for (let c = 0; c < expectedResHeaders.length; c++) {
      if (!resRows[0] || resRows[0][c] !== expectedResHeaders[c]) {
        throw new Error(`Sheet "2_Resources" column ${c + 1} header mismatch. Expected "${expectedResHeaders[c]}" but got "${resRows[0]?.[c]}".`);
      }
    }

    for (let i = 1; i < resRows.length; i++) {
      const row = resRows[i];
      if (!row || row.length === 0 || !row[0]) continue;

      const id = String(row[0]).trim();
      const name = String(row[1]).trim();
      const minHours = parseFloat(row[2]);
      const maxHours = parseFloat(row[3]);
      const absentStr = row[4] ? String(row[4]).trim() : "";

      if (!id) throw new Error(`Row ${i + 1} of Resources: 'Resource ID' cannot be empty.`);
      if (!name) throw new Error(`Row ${i + 1} of Resources: 'Resource Name' cannot be empty.`);
      if (isNaN(minHours) || minHours < 0) throw new Error(`Row ${i + 1} of Resources: 'Min Hours Needed' must be a non-negative number.`);
      if (isNaN(maxHours) || maxHours < minHours) throw new Error(`Row ${i + 1} of Resources: 'Max Hours Limit' must be a number greater than or equal to 'Min Hours Needed'.`);

      const absentDays = absentStr ? absentStr.split(',').map(s => s.trim()) : [];
      absentDays.forEach(dateStr => {
        if (isNaN(Date.parse(dateStr))) {
          throw new Error(`Row ${i + 1} of Resources: Specific absent date "${dateStr}" is not a valid date.`);
        }
      });

      resources.push({ id, name, minHours, maxHours, absentDays });
    }

    if (resources.length === 0) throw new Error(`No resources found in sheet "2_Resources".`);

    // 3. Departments Parsing
    const deptSheet = wb.Sheets["3_Departments"];
    const deptRows = XLSX.utils.sheet_to_json(deptSheet, { header: 1 });
    const departments = [];

    // Header validation
    const expectedDeptHeaders = ["Dept ID", "Dept Name", "Min Total Hours Needed", "Max Total Hours Limit", "Min Days per Resource", "Max Days per Resource"];
    for (let c = 0; c < expectedDeptHeaders.length; c++) {
      if (!deptRows[0] || deptRows[0][c] !== expectedDeptHeaders[c]) {
        throw new Error(`Sheet "3_Departments" column ${c + 1} header mismatch. Expected "${expectedDeptHeaders[c]}" but got "${deptRows[0]?.[c]}".`);
      }
    }

    for (let i = 1; i < deptRows.length; i++) {
      const row = deptRows[i];
      if (!row || row.length === 0 || !row[0]) continue;

      const id = String(row[0]).trim();
      const name = String(row[1]).trim();
      const minHours = parseFloat(row[2]);
      const maxHours = parseFloat(row[3]);
      const minDaysPerResource = parseInt(row[4], 10);
      const maxDaysPerResource = parseInt(row[5], 10);

      if (!id) throw new Error(`Row ${i + 1} of Departments: 'Dept ID' cannot be empty.`);
      if (!name) throw new Error(`Row ${i + 1} of Departments: 'Dept Name' cannot be empty.`);
      if (isNaN(minHours) || minHours < 0) throw new Error(`Row ${i + 1} of Departments: 'Min Total Hours Needed' must be a non-negative number.`);
      if (isNaN(maxHours) || maxHours < minHours) throw new Error(`Row ${i + 1} of Departments: 'Max Total Hours Limit' must be a number greater than or equal to 'Min Total Hours Needed'.`);
      if (isNaN(minDaysPerResource) || minDaysPerResource < 0) throw new Error(`Row ${i + 1} of Departments: 'Min Days per Resource' must be a non-negative integer.`);
      if (isNaN(maxDaysPerResource) || maxDaysPerResource < minDaysPerResource) {
        throw new Error(`Row ${i + 1} of Departments: 'Max Days per Resource' must be greater than or equal to 'Min Days per Resource'.`);
      }

      departments.push({ id, name, minHours, maxHours, minDaysPerResource, maxDaysPerResource });
    }

    if (departments.length === 0) throw new Error(`No departments found in sheet "3_Departments".`);

    // 4. Mappings Parsing
    const mapSheet = wb.Sheets["4_Mappings"];
    const mapRows = XLSX.utils.sheet_to_json(mapSheet, { header: 1 });
    const mappings = {};

    // Initialize mapping matrix
    resources.forEach(r => {
      mappings[r.id] = {};
      departments.forEach(d => {
        mappings[r.id][d.id] = false; // default infeasible unless declared YES
      });
    });

    // Header validation
    const expectedMapHeaders = ["Resource ID", "Dept ID", "Is Feasible"];
    for (let c = 0; c < expectedMapHeaders.length; c++) {
      if (!mapRows[0] || mapRows[0][c] !== expectedMapHeaders[c]) {
        throw new Error(`Sheet "4_Mappings" column ${c + 1} header mismatch. Expected "${expectedMapHeaders[c]}" but got "${mapRows[0]?.[c]}".`);
      }
    }

    for (let i = 1; i < mapRows.length; i++) {
      const row = mapRows[i];
      if (!row || row.length === 0 || !row[0]) continue;

      const rId = String(row[0]).trim();
      const dId = String(row[1]).trim();
      const feasibleStr = String(row[2]).trim().toUpperCase();

      if (!mappings[rId]) {
        throw new Error(`Row ${i + 1} of Mappings: Resource ID "${rId}" does not exist in the Resources sheet.`);
      }
      if (mappings[rId][dId] === undefined) {
        throw new Error(`Row ${i + 1} of Mappings: Department ID "${dId}" does not exist in the Departments sheet.`);
      }

      mappings[rId][dId] = (feasibleStr === "YES" || feasibleStr === "TRUE" || feasibleStr === "1");
    }

    return {
      startDate,
      endDate,
      shiftHours,
      defaultAbsentDays,
      resources,
      departments,
      mappings
    };
  }

  function generateSchedule() {
    if (!currentScheduler) return;

    // Show loading spinner
    const spinner = document.createElement('div');
    spinner.className = 'spinner';
    sectionResults.innerHTML = '';
    sectionResults.appendChild(spinner);
    sectionResults.classList.remove('hidden');

    setTimeout(() => {
      try {
        allSchedules = currentScheduler.solve();
        selectedScheduleIndex = 0;
        renderSchedules();
      } catch (err) {
        sectionResults.innerHTML = `<div class="error-card"><h3>Calculation Failed</h3><p>${err.message}</p></div>`;
      }
    }, 300);
  }

  function renderSchedules() {
    sectionResults.innerHTML = '';

    if (allSchedules.length === 0) {
      sectionResults.innerHTML = `
        <div class="empty-state-card">
          <svg width="48" height="48" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"></path></svg>
          <h3>No Feasible Schedules Generated</h3>
          <p>No valid assignment configuration could be generated. Please relax constraints and re-upload.</p>
        </div>
      `;
      return;
    }

    // Build Results View UI
    const container = document.createElement('div');
    container.className = 'results-grid';

    // Left side: Alternate Schedules and Schedule Info
    const panelLeft = document.createElement('div');
    panelLeft.className = 'results-left-panel';

    const infoCard = document.createElement('div');
    infoCard.className = 'card info-card';
    
    // Header
    const currentSol = allSchedules[selectedScheduleIndex];
    const isClean = currentSol.penalty === 0;

    infoCard.innerHTML = `
      <div class="card-header">
        <h3 class="card-title">Schedule Alternative ${selectedScheduleIndex + 1} of ${allSchedules.length}</h3>
        <span class="badge ${isClean ? 'badge-success' : 'badge-warning'}">
          ${isClean ? 'Perfect Match' : 'Contains Violations'}
        </span>
      </div>
      <p class="card-desc">Penalty Score: <strong>${currentSol.penalty}</strong></p>
    `;

    // Dropdown / Selector for alternates
    if (allSchedules.length > 1) {
      const selectBox = document.createElement('div');
      selectBox.className = 'form-group mt-3';
      selectBox.innerHTML = `
        <label for="select-alternate">Select Alternate Schedule</label>
        <select id="select-alternate" class="form-control">
          ${allSchedules.map((s, idx) => `<option value="${idx}" ${idx === selectedScheduleIndex ? 'selected' : ''}>Alternative ${idx + 1} (Score: ${s.penalty})</option>`).join('')}
        </select>
      `;
      infoCard.appendChild(selectBox);
      
      // Delay bind
      setTimeout(() => {
        document.getElementById('select-alternate').addEventListener('change', (e) => {
          selectedScheduleIndex = parseInt(e.target.value, 10);
          renderSchedules();
        });
      }, 0);
    }

    panelLeft.appendChild(infoCard);

    // Violations List Panel
    const violationsCard = document.createElement('div');
    violationsCard.className = 'card violations-card';
    violationsCard.innerHTML = `
      <div class="card-header">
        <h3 class="card-title">Violations Summary</h3>
      </div>
    `;

    if (currentSol.violations.length === 0) {
      violationsCard.innerHTML += `
        <div class="empty-violations">
          <svg width="24" height="24" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"></path></svg>
          <p>No constraint violations! Ideal schedule.</p>
        </div>
      `;
    } else {
      const list = document.createElement('ul');
      list.className = 'violations-list';
      currentSol.violations.forEach(v => {
        const item = document.createElement('li');
        item.className = `violation-item ${v.severity === 'hard' ? 'hard-violation' : 'soft-violation'}`;
        item.innerHTML = `
          <span class="violation-badge">${v.severity.toUpperCase()}</span>
          <div class="violation-content">
            <strong>${v.type}</strong>
            <p>${v.reason}</p>
          </div>
        `;
        list.appendChild(item);
      });
      violationsCard.appendChild(list);
    }
    panelLeft.appendChild(violationsCard);

    // Right side: Interactive Gantt/Table Schedule
    const panelRight = document.createElement('div');
    panelRight.className = 'results-right-panel card';
    
    // Render Schedule Table
    let tableHtml = `
      <div class="card-header">
        <h3 class="card-title">Workplace Schedule</h3>
      </div>
      <div class="table-container">
        <table class="schedule-table">
          <thead>
            <tr>
              <th>Date</th>
    `;
    
    currentScheduler.departments.forEach(d => {
      tableHtml += `<th>${d.name}</th>`;
    });
    tableHtml += `
            </tr>
          </thead>
          <tbody>
    `;

    currentScheduler.dates.forEach((dateStr, dayIdx) => {
      const isAbsentDefault = currentScheduler.isDayAbsentByDefault(dateStr);
      tableHtml += `<tr class="${isAbsentDefault ? 'row-weekend' : ''}">`;
      tableHtml += `<td class="col-date">${dateStr}</td>`;
      
      currentScheduler.departments.forEach(dept => {
        const rId = currentSol.assignments[dayIdx][dept.id];
        const resource = currentScheduler.resources.find(r => r.id === rId);
        const name = resource ? resource.name : '—';
        
        tableHtml += `<td><span class="cell-resource" title="${name}">${name}</span></td>`;
      });
      
      tableHtml += `</tr>`;
    });

    tableHtml += `
          </tbody>
        </table>
      </div>
    `;

    panelRight.innerHTML = tableHtml;

    container.appendChild(panelLeft);
    container.appendChild(panelRight);
    sectionResults.appendChild(container);
  }
});
