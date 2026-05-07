import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "/Users/ray/Documents/New project/outputs/linklogv2-backlog";

const backlog = [
  ["Data Setup & Access", "Folder-Based Data Loading", "Must Have", "As a Link Worker, I need to load client and interaction files from a shared folder so I can access current program data.", "Keeps the tool lightweight and compatible with existing SALC spreadsheet workflows.", "Setup"],
  ["Data Setup & Access", "CSV File Connection Status", "Must Have", "As a staff member, I need to know whether the client and interaction files loaded successfully so I can trust the dashboard data.", "Reduces confusion and prevents staff from working with missing or outdated data.", "Setup"],
  ["Data Setup & Access", "Save-to-Disk Confirmation", "Must Have", "As a Link Worker, I need to see whether my changes have saved so I know the record has been updated.", "Builds confidence in a file-based system.", "Setup"],
  ["Data Setup & Access", "Secure Shared Drive / SharePoint Storage", "Must Have", "As a SALC manager, I need the system stored in a secure location so participant data is protected.", "Supports privacy and PHIPA-aware workflows.", "Infrastructure"],
  ["Client Record Management", "Client Directory", "Must Have", "As a Link Worker, I need to view all participants in one directory so I can quickly find and manage client records.", "Replaces scattered spreadsheets and paper tracking.", "Workflow"],
  ["Client Record Management", "Search and Filters", "Must Have", "As a staff member, I need to search by name, ID, referral source, status, schedule, or progress so I can locate the right participant quickly.", "Reduces time spent hunting through files.", "Workflow"],
  ["Client Record Management", "Add New Client", "Must Have", "As a Link Worker, I need to add a new participant after referral intake so they can enter the follow-up workflow.", "Supports referral-to-client conversion.", "Workflow"],
  ["Client Record Management", "Editable Client Profile", "Must Have", "As a Link Worker, I need to update client details when needs, preferences, or status change.", "Keeps service records current and useful.", "Workflow"],
  ["Client Record Management", "Client Status Tracking", "Must Have", "As a Link Worker, I need to mark clients as active, discontinued, or graduated so the caseload reflects reality.", "Supports workflow clarity and reporting accuracy.", "Workflow"],
  ["Client Record Management", "Discontinue Reason Tracking", "Should Have", "As a manager, I need to know why participants discontinue so we can identify service gaps.", "Helps analyze drop-off and improve retention.", "Reporting"],
  ["Referral & Intake Tracking", "Referral Source Capture", "Must Have", "As a Link Worker, I need to record where a referral came from so OACAO can understand partner activity.", "Supports partner reporting and relationship management.", "Intake"],
  ["Referral & Intake Tracking", "Referral Reason Capture", "Must Have", "As a Link Worker, I need to record the reason for referral so I can understand the participant's needs.", "Guides intake, program matching, and reporting.", "Intake"],
  ["Referral & Intake Tracking", "Accessibility and Transportation Needs", "Must Have", "As a Link Worker, I need to record accessibility and transportation needs so first visits can be supported safely.", "Reduces first-visit failure risk.", "Intake"],
  ["Referral & Intake Tracking", "Hobbies and Preferences", "Should Have", "As a Link Worker, I need to record hobbies and call preferences so I can match clients to relevant programs and contact them appropriately.", "Makes the service more person-centred.", "Intake"],
  ["Follow-Up Workflow", "3-, 6-, and 12-Month Due Dates", "Must Have", "As a Link Worker, I need follow-up dates calculated from enrollment so I know when to check in.", "Reduces missed follow-ups.", "Workflow"],
  ["Follow-Up Workflow", "Priority Call List", "Must Have", "As a Link Worker, I need a daily list of overdue and upcoming calls so I know who needs attention first.", "Turns scattered follow-up work into a manageable queue.", "Workflow"],
  ["Follow-Up Workflow", "Call Schedule Labels", "Must Have", "As a staff member, I need labels like overdue, due this week, and on-track so I can triage my workload.", "Makes urgency visible.", "Workflow"],
  ["Follow-Up Workflow", "Progress Stage Tracking", "Should Have", "As a manager, I need to see whether clients are under 3 months, 3+ months, 6+ months, or 12+ months into the program.", "Helps track participant journey stage.", "Reporting"],
  ["Interaction Logging", "Log Call Modal", "Must Have", "As a Link Worker, I need to quickly log a call after each contact attempt.", "Encourages documentation at the moment of service.", "Workflow"],
  ["Interaction Logging", "Interaction Type Tracking", "Must Have", "As a Link Worker, I need to classify interactions as 3-month, 6-month, 12-month, or unscheduled.", "Supports follow-up history and reporting.", "Workflow"],
  ["Interaction Logging", "Call Outcome Tracking", "Must Have", "As a Link Worker, I need to record whether a call was completed, unanswered, voicemail, declined, or rescheduled.", "Makes contact attempts visible.", "Workflow"],
  ["Interaction Logging", "Staff Notes", "Must Have", "As a Link Worker, I need to record notes from the call so future staff understand the context.", "Preserves service memory.", "Workflow"],
  ["Interaction Logging", "Interaction Log Search and Filters", "Should Have", "As a staff member, I need to search past interactions by client, outcome, or type.", "Helps staff review history before contacting a participant.", "Workflow"],
  ["Dashboard & Notifications", "Dashboard Overview", "Must Have", "As a Link Worker, I need a dashboard summary so I can understand the day's workload at a glance.", "Makes the system useful as a daily operating tool.", "Dashboard"],
  ["Dashboard & Notifications", "Overdue Follow-Up Alert", "Must Have", "As a Link Worker, I need overdue follow-ups highlighted so clients do not fall through the cracks.", "Directly addresses missed follow-up risk.", "Dashboard"],
  ["Dashboard & Notifications", "Due This Week Alert", "Should Have", "As a Link Worker, I need to see upcoming follow-ups so I can plan my work before they become overdue.", "Supports proactive care coordination.", "Dashboard"],
  ["Dashboard & Notifications", "Recent Interaction Feed", "Should Have", "As a manager or Link Worker, I need to see recent activity so I can understand what work has been completed.", "Improves team awareness.", "Dashboard"],
  ["Reporting & Analysis", "Client Status Breakdown", "Must Have", "As a manager, I need to see active, discontinued, and graduated clients so I can understand caseload composition.", "Supports operational reporting.", "Reporting"],
  ["Reporting & Analysis", "Checkpoint Progress Report", "Must Have", "As OACAO or SALC staff, I need to see participant progress by follow-up stage.", "Shows movement through the social prescribing pathway.", "Reporting"],
  ["Reporting & Analysis", "Call Volume Chart", "Should Have", "As a manager, I need to see staff call activity over time.", "Helps understand workload and staffing demand.", "Reporting"],
  ["Reporting & Analysis", "Outcome Breakdown", "Should Have", "As a manager, I need to see completed calls, voicemails, no answers, declines, and reschedules.", "Shows contact effectiveness.", "Reporting"],
  ["Reporting & Analysis", "Aggregate Export", "Should Have", "As a manager, I need to export reporting data for OACAO, funders, or internal planning.", "Reduces manual report preparation.", "Reporting"],
  ["Reporting & Analysis", "Missing Data Warnings", "Could Have", "As a manager, I need the system to flag incomplete records before reporting.", "Improves data quality.", "Reporting"],
  ["Reporting & Analysis", "AI-Assisted Reporting Summary", "Could Have", "As a manager, I need AI to draft plain-language reporting insights from aggregate data.", "Reduces reporting burden while keeping staff in control.", "AI"],
  ["Training & Sustainability", "User Manual", "Must Have", "As a new staff member, I need clear instructions so I can use the tool without one-on-one technical support.", "Supports adoption and onboarding.", "Training"],
  ["Training & Sustainability", "Quick Reference Guide", "Should Have", "As a Link Worker, I need a short guide for daily tasks like loading data, logging calls, and editing clients.", "Reduces training friction.", "Training"],
  ["Training & Sustainability", "Shared Definitions Guide", "Should Have", "As OACAO, I need all sites to use the same definitions for statuses, outcomes, and follow-up stages.", "Makes cross-site reporting more reliable.", "Training"],
  ["Training & Sustainability", "Privacy and Data Handling Guidance", "Must Have", "As a SALC staff member, I need to know how to handle participant data appropriately.", "Protects participants and organizations.", "Training"],
  ["Training & Sustainability", "Onboarding Video or Walkthrough", "Could Have", "As a new Link Worker, I need a guided walkthrough so I can learn the tool quickly.", "Reduces reliance on informal training.", "Training"],
];

const mvp = [
  "Folder-based CSV loading",
  "Client directory",
  "Add/edit client profile",
  "3-, 6-, and 12-month follow-up tracking",
  "Priority call list",
  "Log call modal",
  "Interaction log",
  "Dashboard KPI cards",
  "Status and outcome tracking",
  "Basic reporting summaries",
].map((feature, i) => [i + 1, feature]);

const definitions = [
  ["Client Status", "Active", "Participant is currently in the service workflow."],
  ["Client Status", "Discontinued", "Participant has exited or paused support before completion."],
  ["Client Status", "Graduated", "Participant completed the expected follow-up pathway or is participating independently."],
  ["Call Outcome", "Completed", "Contact was made and the interaction was completed."],
  ["Call Outcome", "Left Voicemail", "Staff left a voicemail and may need to follow up."],
  ["Call Outcome", "No Answer", "Call attempt was not answered."],
  ["Call Outcome", "Declined", "Participant declined the interaction or service step."],
  ["Call Outcome", "Rescheduled", "Interaction was moved to a future date."],
  ["Progress Stage", "<3 months", "Participant is early in the pathway."],
  ["Progress Stage", "3+ months", "Participant has reached the first follow-up window."],
  ["Progress Stage", "6+ months", "Participant has reached the mid-point follow-up window."],
  ["Progress Stage", "12+ months", "Participant has reached the annual follow-up window."],
  ["Schedule Label", "Overdue", "Follow-up date has passed and needs attention."],
  ["Schedule Label", "Due This Week", "Follow-up is due in the next 7 days."],
  ["Schedule Label", "On-Track", "No immediate follow-up action is due."],
];

const workbook = Workbook.create();
const summary = workbook.worksheets.add("Summary");
const backlogSheet = workbook.worksheets.add("Backlog");
const mvpSheet = workbook.worksheets.add("MVP Priorities");
const defSheet = workbook.worksheets.add("Definitions");

function setVals(sheet, range, values) {
  sheet.getRange(range).values = values;
}

setVals(summary, "A1:F1", [["LinkLogv2 Service Backlog", "", "", "", "", ""]]);
setVals(summary, "A3:B8", [
  ["Purpose", "Future reference backlog for LinkLogv2 / SP-CMS service design and prototype refinement."],
  ["Total Features", backlog.length],
  ["Must Have", backlog.filter(r => r[2] === "Must Have").length],
  ["Should Have", backlog.filter(r => r[2] === "Should Have").length],
  ["Could Have", backlog.filter(r => r[2] === "Could Have").length],
  ["MVP Features", mvp.length],
]);
const epicCounts = [...new Map(backlog.map(r => [r[0], backlog.filter(x => x[0] === r[0]).length])).entries()];
setVals(summary, "A10:B10", [["Epic", "Feature Count"]]);
setVals(summary, `A11:B${10 + epicCounts.length}`, epicCounts);

const backlogHeaders = [["Epic", "Feature", "Priority", "User Story", "Service Value", "Category"]];
setVals(backlogSheet, "A1:F1", backlogHeaders);
setVals(backlogSheet, `A2:F${backlog.length + 1}`, backlog);

setVals(mvpSheet, "A1:B1", [["Rank", "MVP Feature"]]);
setVals(mvpSheet, `A2:B${mvp.length + 1}`, mvp);

setVals(defSheet, "A1:C1", [["Type", "Term", "Definition"]]);
setVals(defSheet, `A2:C${definitions.length + 1}`, definitions);

for (const sheet of [summary, backlogSheet, mvpSheet, defSheet]) {
  sheet.getRange("A1:Z1").format = { font: { bold: true, color: "#FFFFFF" }, fill: { color: "#0f1f38" } };
  sheet.getRange("A:Z").format = { font: { name: "Aptos", size: 10 }, alignment: { vertical: "top", wrapText: true } };
}

summary.getRange("A1:F1").merge();
summary.getRange("A1").format = { font: { bold: true, size: 18, color: "#FFFFFF" }, fill: { color: "#0f1f38" } };
summary.getRange("A3:A8").format = { font: { bold: true }, fill: { color: "#e8edf4" } };
summary.getRange("A10:B10").format = { font: { bold: true, color: "#FFFFFF" }, fill: { color: "#1a7a82" } };

await fs.mkdir(outputDir, { recursive: true });
const out = await SpreadsheetFile.exportXlsx(workbook);
await out.save(`${outputDir}/LinkLogv2_Service_Backlog.xlsx`);

const inspect = await workbook.inspect({
  kind: "table",
  range: "Backlog!A1:F8",
  include: "values",
  tableMaxRows: 8,
  tableMaxCols: 6,
});
console.log(inspect.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "formula error scan",
});
console.log(errors.ndjson);
