const SHEETS = {
  workload: {
    name: "Workload_Matrix_Template",
    title: "Activity 1: Workload Matrix Template",
    headers: [
      "Created Time",
      "Task Name",
      "Description",
      "Assigned Member",
      "Start Date",
      "Due Date",
      "Status",
      "Comments"
    ]
  },

  agenda: {
    name: "Meeting_Agenda_Template",
    title: "Activity 2: Meeting Agenda Template",
    headers: [
      "Created Time",
      "Meeting Title",
      "Date and Time",
      "Location / Platform",
      "Meeting Chairperson",
      "Attendees",
      "Agenda Items",
      "Time Allocation",
      "Notes"
    ]
  },

  minutes: {
    name: "Meeting_Minutes_Template",
    title: "Activity 3: Meeting Minutes Template",
    headers: [
      "Created Time",
      "Meeting Title",
      "Date and Time",
      "Attendees",
      "Agenda Items Discussed",
      "Key Decisions",
      "Action Items",
      "Person Responsible",
      "Deadline",
      "Next Meeting Date"
    ]
  }
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Object.keys(SHEETS).forEach(function(key) {
    const config = SHEETS[key];
    let sheet = ss.getSheetByName(config.name);

    if (!sheet) {
      sheet = ss.insertSheet(config.name);
    }

    setupSheet_(sheet, config, key);
  });
}

function setupSheet_(sheet, config, key) {
  const cols = config.headers.length;

  if (sheet.getMaxRows() < 60) {
    sheet.insertRowsAfter(sheet.getMaxRows(), 60 - sheet.getMaxRows());
  }

  sheet.getRange(1, 1, 1, cols).breakApart();
  sheet.getRange(1, 1, 1, cols).merge();
  sheet.getRange(1, 1).setValue(config.title);

  sheet.getRange(2, 1, 1, cols).setValues([config.headers]);

  beautifySheet_(sheet, config, key);
}

function beautifySheet_(sheet, config, key) {
  const cols = config.headers.length;
  const lastRow = Math.max(sheet.getLastRow(), 3);
  const maxRows = Math.max(sheet.getMaxRows(), 60);

  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(2);

  sheet.getRange(1, 1, maxRows, cols)
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle")
    .setWrap(true);

  sheet.getRange(1, 1, 1, cols)
    .setBackground("#0f172a")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setFontSize(16)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  sheet.setRowHeight(1, 46);

  sheet.getRange(2, 1, 1, cols)
    .setBackground("#1e293b")
    .setFontColor("#e5e7eb")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");

  sheet.setRowHeight(2, 36);

  if (lastRow >= 3) {
    sheet.getRange(3, 1, lastRow - 2, cols)
      .setFontColor("#111827")
      .setHorizontalAlignment("left")
      .setVerticalAlignment("middle")
      .setWrap(true);

    const backgrounds = [];

    for (let r = 3; r <= lastRow; r++) {
      const color = r % 2 === 0 ? "#f8fafc" : "#ffffff";
      backgrounds.push(Array(cols).fill(color));
    }

    sheet.getRange(3, 1, lastRow - 2, cols).setBackgrounds(backgrounds);
  }

  sheet.getRange(1, 1, lastRow, cols)
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      "#cbd5e1",
      SpreadsheetApp.BorderStyle.SOLID
    );

  const oldFilter = sheet.getFilter();

  if (oldFilter) {
    oldFilter.remove();
  }

  sheet.getRange(2, 1, Math.max(lastRow - 1, 1), cols).createFilter();

  if (key === "workload") {
    const widths = [170, 210, 340, 210, 145, 145, 170, 350];

    widths.forEach(function(width, index) {
      sheet.setColumnWidth(index + 1, width);
    });

    sheet.getRange(3, 1, maxRows - 2, 1).setNumberFormat("yyyy-mm-dd hh:mm");
    sheet.getRange(3, 5, maxRows - 2, 2).setNumberFormat("yyyy-mm-dd");

    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Not Started", "In Progress", "Completed"], true)
      .setAllowInvalid(false)
      .build();

    sheet.getRange(3, 7, maxRows - 2, 1).setDataValidation(statusRule);

    const statusRange = sheet.getRange(3, 7, maxRows - 2, 1);

    const rules = [
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo("Not Started")
        .setBackground("#fee2e2")
        .setFontColor("#991b1b")
        .setRanges([statusRange])
        .build(),

      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo("In Progress")
        .setBackground("#fef3c7")
        .setFontColor("#92400e")
        .setRanges([statusRange])
        .build(),

      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo("Completed")
        .setBackground("#dcfce7")
        .setFontColor("#166534")
        .setRanges([statusRange])
        .build()
    ];

    sheet.setConditionalFormatRules(rules);
  }

  if (key === "agenda") {
    const widths = [170, 260, 190, 250, 240, 330, 390, 190, 370];

    widths.forEach(function(width, index) {
      sheet.setColumnWidth(index + 1, width);
    });

    sheet.getRange(3, 1, maxRows - 2, 1).setNumberFormat("yyyy-mm-dd hh:mm");
    sheet.getRange(3, 3, maxRows - 2, 1).setNumberFormat("yyyy-mm-dd hh:mm");
  }

  if (key === "minutes") {
    const widths = [170, 260, 190, 330, 390, 390, 390, 250, 155, 200];

    widths.forEach(function(width, index) {
      sheet.setColumnWidth(index + 1, width);
    });

    sheet.getRange(3, 1, maxRows - 2, 1).setNumberFormat("yyyy-mm-dd hh:mm");
    sheet.getRange(3, 3, maxRows - 2, 1).setNumberFormat("yyyy-mm-dd hh:mm");
    sheet.getRange(3, 9, maxRows - 2, 2).setNumberFormat("yyyy-mm-dd");
  }
}

function doGet() {
  setup();

  return HtmlService
    .createHtmlOutput(getPage_())
    .setTitle("GCW Dashboard");
}

function saveData(sheetKey, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const config = SHEETS[sheetKey];

    if (!config) {
      throw new Error("Invalid template selected.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(config.name);

    if (!sheet) {
      sheet = ss.insertSheet(config.name);
      setupSheet_(sheet, config, sheetKey);
    }

    let row = [];

    if (sheetKey === "workload") {
      row = [
        new Date(),
        clean_(data.taskName),
        clean_(data.description),
        clean_(data.assignedMember),
        clean_(data.startDate),
        clean_(data.dueDate),
        clean_(data.status),
        clean_(data.comments)
      ];
    }

    if (sheetKey === "agenda") {
      row = [
        new Date(),
        clean_(data.meetingTitle),
        clean_(data.dateTime),
        clean_(data.location),
        clean_(data.chairperson),
        clean_(data.attendees),
        clean_(data.agendaItems),
        clean_(data.timeAllocation),
        clean_(data.notes)
      ];
    }

    if (sheetKey === "minutes") {
      row = [
        new Date(),
        clean_(data.meetingTitle),
        clean_(data.dateTime),
        clean_(data.attendees),
        clean_(data.agendaDiscussed),
        clean_(data.keyDecisions),
        clean_(data.actionItems),
        clean_(data.personResponsible),
        clean_(data.deadline),
        clean_(data.nextMeetingDate)
      ];
    }

    sheet.appendRow(row);
    beautifySheet_(sheet, config, sheetKey);

    return {
      ok: true,
      message: "Saved successfully to " + config.name
    };

  } catch (error) {
    return {
      ok: false,
      message: error.message
    };

  } finally {
    lock.releaseLock();
  }
}

function clean_(value) {
  return String(value || "").trim();
}

function getPage_() {
  return `
<!DOCTYPE html>
<html>
<head>
  <base target="_top">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>GCW Dashboard</title>

  <style>
    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      font-family: Inter, Arial, sans-serif;
      background:
        radial-gradient(circle at top left, rgba(37, 99, 235, 0.22), transparent 35%),
        radial-gradient(circle at bottom right, rgba(34, 197, 94, 0.14), transparent 30%),
        #070b14;
      color: #e5e7eb;
      min-height: 100vh;
    }

    .app {
      display: grid;
      grid-template-columns: 280px 1fr;
      min-height: 100vh;
    }

    .sidebar {
      background: rgba(15, 23, 42, 0.88);
      border-right: 1px solid rgba(148, 163, 184, 0.18);
      padding: 26px 20px;
      backdrop-filter: blur(14px);
    }

    .brand {
      margin-bottom: 30px;
    }

    .badge {
      display: inline-block;
      padding: 6px 10px;
      border-radius: 999px;
      background: rgba(37, 99, 235, 0.18);
      color: #93c5fd;
      border: 1px solid rgba(147, 197, 253, 0.25);
      font-size: 12px;
      font-weight: 800;
      letter-spacing: 0.5px;
      margin-bottom: 12px;
    }

    .brand h1 {
      margin: 0;
      font-size: 27px;
      line-height: 1.15;
      color: #ffffff;
    }

    .brand p {
      color: #94a3b8;
      line-height: 1.6;
      font-size: 14px;
      margin-top: 12px;
    }

    .nav-btn {
      width: 100%;
      border: 1px solid rgba(148, 163, 184, 0.14);
      background: rgba(30, 41, 59, 0.55);
      color: #cbd5e1;
      padding: 14px 15px;
      border-radius: 14px;
      cursor: pointer;
      text-align: left;
      font-weight: 800;
      margin-bottom: 12px;
      transition: 0.2s;
    }

    .nav-btn:hover {
      background: rgba(37, 99, 235, 0.20);
      border-color: rgba(96, 165, 250, 0.35);
      transform: translateX(4px);
    }

    .nav-btn.active {
      background: linear-gradient(135deg, #2563eb, #1d4ed8);
      color: white;
      border-color: rgba(147, 197, 253, 0.35);
      box-shadow: 0 14px 30px rgba(37, 99, 235, 0.25);
    }

    .side-note {
      margin-top: 28px;
      padding: 16px;
      border-radius: 16px;
      background: rgba(2, 6, 23, 0.55);
      border: 1px solid rgba(148, 163, 184, 0.13);
      color: #94a3b8;
      font-size: 13px;
      line-height: 1.6;
    }

    .main {
      padding: 32px;
    }

    .topbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      margin-bottom: 24px;
    }

    .topbar h2 {
      margin: 0;
      font-size: 29px;
      color: #ffffff;
    }

    .status-pill {
      padding: 9px 13px;
      border-radius: 999px;
      background: rgba(22, 163, 74, 0.14);
      color: #86efac;
      border: 1px solid rgba(134, 239, 172, 0.25);
      font-size: 13px;
      font-weight: 800;
      white-space: nowrap;
    }

    .card {
      display: none;
      max-width: 980px;
      background: rgba(15, 23, 42, 0.84);
      border: 1px solid rgba(148, 163, 184, 0.16);
      border-radius: 24px;
      box-shadow: 0 24px 70px rgba(0, 0, 0, 0.38);
      overflow: hidden;
      backdrop-filter: blur(18px);
    }

    .card.active {
      display: block;
    }

    .card-head {
      padding: 24px 26px;
      border-bottom: 1px solid rgba(148, 163, 184, 0.13);
      background:
        linear-gradient(135deg, rgba(37, 99, 235, 0.18), rgba(15, 23, 42, 0.35));
    }

    .card-head h3 {
      margin: 0;
      font-size: 23px;
      color: #ffffff;
    }

    .purpose {
      margin-top: 12px;
      color: #a5b4fc;
      line-height: 1.6;
      font-size: 14px;
    }

    form {
      padding: 26px;
    }

    label {
      display: block;
      margin: 15px 0 7px;
      color: #cbd5e1;
      font-weight: 800;
      font-size: 14px;
    }

    input, textarea, select {
      width: 100%;
      padding: 14px 14px;
      border-radius: 14px;
      border: 1px solid rgba(148, 163, 184, 0.18);
      background: rgba(2, 6, 23, 0.62);
      color: #e5e7eb;
      outline: none;
      font-size: 15px;
      transition: 0.2s;
    }

    input::placeholder,
    textarea::placeholder {
      color: #64748b;
    }

    input:focus,
    textarea:focus,
    select:focus {
      border-color: #60a5fa;
      box-shadow: 0 0 0 4px rgba(37, 99, 235, 0.18);
      background: rgba(2, 6, 23, 0.82);
    }

    textarea {
      min-height: 105px;
      resize: vertical;
    }

    select option {
      background: #0f172a;
      color: #e5e7eb;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 15px;
    }

    .save {
      width: 100%;
      margin-top: 24px;
      padding: 15px;
      border: none;
      border-radius: 15px;
      background: linear-gradient(135deg, #22c55e, #16a34a);
      color: white;
      font-size: 16px;
      font-weight: 900;
      cursor: pointer;
      transition: 0.2s;
      box-shadow: 0 16px 34px rgba(34, 197, 94, 0.18);
    }

    .save:hover {
      transform: translateY(-2px);
      box-shadow: 0 20px 45px rgba(34, 197, 94, 0.26);
    }

    .save:disabled {
      background: #334155;
      color: #94a3b8;
      cursor: not-allowed;
      transform: none;
      box-shadow: none;
    }

    .msg {
      margin-top: 16px;
      text-align: center;
      font-weight: 900;
      min-height: 24px;
    }

    .success {
      color: #4ade80;
    }

    .error {
      color: #f87171;
    }

    .terminal {
      margin-top: 22px;
      max-width: 980px;
      padding: 16px 18px;
      border-radius: 18px;
      background: rgba(2, 6, 23, 0.75);
      border: 1px solid rgba(148, 163, 184, 0.13);
      font-family: Consolas, monospace;
      color: #94a3b8;
      font-size: 13px;
      line-height: 1.7;
    }

    .green {
      color: #4ade80;
    }

    .blue {
      color: #60a5fa;
    }

    @media (max-width: 850px) {
      .app {
        grid-template-columns: 1fr;
      }

      .sidebar {
        border-right: none;
        border-bottom: 1px solid rgba(148, 163, 184, 0.18);
      }

      .main {
        padding: 22px;
      }

      .topbar {
        flex-direction: column;
        align-items: flex-start;
      }

      .grid {
        grid-template-columns: 1fr;
      }
    }
  </style>
</head>

<body>

  <div class="app">

    <aside class="sidebar">
      <div class="brand">
        <div class="badge">GCW SYSTEM</div>
        <h1>Coursework<br>Control Panel</h1>
        <p>
          GCW dashboard for managing workload, meeting agendas, meeting minutes,
          group tasks, responsibilities, and project progress.
        </p>
      </div>

      <button class="nav-btn active" onclick="showTab('workload', this)">01 — Workload Matrix</button>
      <button class="nav-btn" onclick="showTab('agenda', this)">02 — Meeting Agenda</button>
      <button class="nav-btn" onclick="showTab('minutes', this)">03 — Meeting Minutes</button>

      <div class="side-note">
        Data will be saved directly into separate Google Sheet tabs with professional formatting.
      </div>
    </aside>

    <main class="main">
      <div class="topbar">
        <h2>Template Dashboard</h2>
        <div class="status-pill">● Google Sheet Connected</div>
      </div>

      <div id="workload" class="card active">
        <div class="card-head">
          <h3>Activity 1: Workload Matrix Template</h3>
          <div class="purpose">
            Purpose: To divide tasks fairly among group members and track responsibilities.
          </div>
        </div>

        <form onsubmit="submitForm(event, 'workload', this)">
          <label>Task Name</label>
          <input name="taskName" type="text" placeholder="Example: Research project requirements" required>

          <label>Description</label>
          <textarea name="description" placeholder="Describe the task clearly"></textarea>

          <div class="grid">
            <div>
              <label>Assigned Member</label>
              <input name="assignedMember" type="text" placeholder="Member name" required>
            </div>

            <div>
              <label>Status</label>
              <select name="status" required>
                <option value="">Select Status</option>
                <option>Not Started</option>
                <option>In Progress</option>
                <option>Completed</option>
              </select>
            </div>

            <div>
              <label>Start Date</label>
              <input name="startDate" type="date">
            </div>

            <div>
              <label>Due Date</label>
              <input name="dueDate" type="date">
            </div>
          </div>

          <label>Comments</label>
          <textarea name="comments" placeholder="Add additional comments"></textarea>

          <button class="save" type="submit">Save to Workload Matrix</button>
          <div class="msg"></div>
        </form>
      </div>

      <div id="agenda" class="card">
        <div class="card-head">
          <h3>Activity 2: Meeting Agenda Template</h3>
          <div class="purpose">
            Purpose: To plan and organize meetings before they take place.
          </div>
        </div>

        <form onsubmit="submitForm(event, 'agenda', this)">
          <label>Meeting Title</label>
          <input name="meetingTitle" type="text" placeholder="Example: Week 1 Project Planning Meeting" required>

          <div class="grid">
            <div>
              <label>Date and Time</label>
              <input name="dateTime" type="datetime-local" required>
            </div>

            <div>
              <label>Location / Platform</label>
              <input name="location" type="text" placeholder="Classroom / Zoom / Google Meet">
            </div>
          </div>

          <label>Meeting Chairperson</label>
          <input name="chairperson" type="text" placeholder="Chairperson name">

          <label>Attendees</label>
          <textarea name="attendees" placeholder="List all attendees"></textarea>

          <label>Agenda Items</label>
          <textarea name="agendaItems" placeholder="List agenda items"></textarea>

          <label>Time Allocation</label>
          <input name="timeAllocation" type="text" placeholder="Example: 10 minutes per item">

          <label>Notes Section</label>
          <textarea name="notes" placeholder="Add meeting preparation notes"></textarea>

          <button class="save" type="submit">Save to Meeting Agenda</button>
          <div class="msg"></div>
        </form>
      </div>

      <div id="minutes" class="card">
        <div class="card-head">
          <h3>Activity 3: Meeting Minutes Template</h3>
          <div class="purpose">
            Purpose: To record discussions, decisions, and actions from meetings.
          </div>
        </div>

        <form onsubmit="submitForm(event, 'minutes', this)">
          <label>Meeting Title</label>
          <input name="meetingTitle" type="text" placeholder="Example: Week 1 Progress Review" required>

          <label>Date and Time</label>
          <input name="dateTime" type="datetime-local" required>

          <label>Attendees</label>
          <textarea name="attendees" placeholder="List attendees present"></textarea>

          <label>Agenda Items Discussed</label>
          <textarea name="agendaDiscussed" placeholder="Summarise discussed agenda items"></textarea>

          <label>Key Decisions</label>
          <textarea name="keyDecisions" placeholder="Record important decisions"></textarea>

          <label>Action Items</label>
          <textarea name="actionItems" placeholder="List agreed actions"></textarea>

          <div class="grid">
            <div>
              <label>Person Responsible</label>
              <input name="personResponsible" type="text" placeholder="Responsible person">
            </div>

            <div>
              <label>Deadline</label>
              <input name="deadline" type="datetime-local">
            </div>
          </div>

          <label>Next Meeting Date</label>
          <input name="nextMeetingDate" type="date">

          <button class="save" type="submit">Save to Meeting Minutes</button>
          <div class="msg"></div>
        </form>
      </div>

      <div class="terminal">
        <span class="green">system.ready</span> → <span class="blue">templates_loaded</span><br>
        <span class="green">database</span> → Google Sheets<br>
        <span class="green">mode</span> → Dev KESH Dashboard
      </div>

    </main>
  </div>

  <script>
    function showTab(tabId, btn) {
      document.querySelectorAll(".card").forEach(function(card) {
        card.classList.remove("active");
      });

      document.querySelectorAll(".nav-btn").forEach(function(button) {
        button.classList.remove("active");
      });

      document.getElementById(tabId).classList.add("active");
      btn.classList.add("active");
    }

    function submitForm(e, sheetKey, form) {
      e.preventDefault();

      const btn = form.querySelector("button.save");
      const msg = form.querySelector(".msg");

      btn.disabled = true;
      btn.textContent = "Saving...";
      msg.textContent = "";
      msg.className = "msg";

      const data = {};

      Array.from(form.elements).forEach(function(element) {
        if (element.name) {
          data[element.name] = element.value;
        }
      });

      google.script.run
        .withSuccessHandler(function(response) {
          btn.disabled = false;

          if (sheetKey === "workload") {
            btn.textContent = "Save to Workload Matrix";
          }

          if (sheetKey === "agenda") {
            btn.textContent = "Save to Meeting Agenda";
          }

          if (sheetKey === "minutes") {
            btn.textContent = "Save to Meeting Minutes";
          }

          if (response.ok) {
            msg.textContent = response.message;
            msg.className = "msg success";
            form.reset();
          } else {
            msg.textContent = response.message;
            msg.className = "msg error";
          }
        })
        .withFailureHandler(function(error) {
          btn.disabled = false;

          if (sheetKey === "workload") {
            btn.textContent = "Save to Workload Matrix";
          }

          if (sheetKey === "agenda") {
            btn.textContent = "Save to Meeting Agenda";
          }

          if (sheetKey === "minutes") {
            btn.textContent = "Save to Meeting Minutes";
          }

          msg.textContent = error.message;
          msg.className = "msg error";
        })
        .saveData(sheetKey, data);
    }
  </script>

</body>
</html>
`;
}