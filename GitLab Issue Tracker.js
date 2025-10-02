/**
 * @param {string} access Needed to ensure the script is accessible
 */
function doGet(e) {
  try {
    const now = new Date();
    return ContentService.createTextOutput(
      JSON.stringify({
        status: 'success',
        message: 'GitLab webhook service is running',
        timestamp: formatTimestamp(now, CONFIG.TIMEZONE),
      })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    const now = new Date();
    return ContentService.createTextOutput(
      JSON.stringify({
        status: 'error',
        message: error.message,
        timestamp: formatTimestamp(now, CONFIG.TIMEZONE),
      })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

const CONFIG = {
  SPREADSHEET: {
    ID: '15L6JLSmgAhF7Sg-Bkw-RGaGE8vEGAfq0sL9Id-YKJsA',
    SHEETS: {
      MAIN: 'perf',
      LOGS: 'Logs',
    },
  },
  TIMEZONE: 'Europe/Kyiv',
  STATUS: {
    DONE: 'done',
  },
  PRIORITY: {
    REGEX: /^p[1-8]$/i,
    DEFAULT: 'p5',
  },
  LABELS: {
    TRACKING: ['team2', 'team1'],
    PROGRESS: 'in-progress',
  },
  PROJECT_COORDINATOR: {
    TEAM2: 'kyrylo.mor',
    TEAM1: 'oleksii.ch',
  },
};

const spreadsheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET.ID);
const sheet = spreadsheet.getSheetByName(CONFIG.SPREADSHEET.SHEETS.MAIN);
/**
 * Main function for processing POST requests
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const data = JSON.parse(e.postData.contents);

    if (!data.object_attributes || !data.labels) {
      return HtmlService.createHtmlOutput('');
    }

    const hasTrackingLabel = data.labels.some(label =>
      CONFIG.LABELS.TRACKING.includes(label.title.toLowerCase())
    );

    if (!hasTrackingLabel) {
      return HtmlService.createHtmlOutput('');
    }

    processIssueEvent(data);

    return HtmlService.createHtmlOutput('');
  } catch (error) {
    return HtmlService.createHtmlOutput('');
  } finally {
    lock.releaseLock();
  }
}

function processIssueEvent(data) {
  const issue = data.object_attributes;
  const issueAction = issue.action;

  if (issueAction === 'close') {
    if (data.changes?.closed_at?.current && data.changes?.closed_at?.previous === null) {
      const closingTime = new Date(issue.closed_at).getTime();
      updateIssueInSheet(data, data.labels, closingTime);
    }
    return;
  }
}

function findPriorityLabel(labels) {
  const priority = labels.find(label => CONFIG.PRIORITY.REGEX.test(label.title));
  return priority?.title || '';
}

function formatTimestamp(date, timeZone) {
  return Utilities.formatDate(date, timeZone, "yyyy-MM-dd'T'HH:mm:ss.SSSXXX");
}

function formatClosedDate(timestamp, timeZone) {
  return Utilities.formatDate(new Date(timestamp), timeZone, 'M/d/yyyy H:mm:ss');
}

function determineProjectCoordinator(labels) {
  let pcValue = '';
  if (labels.some(label => label.title.toLowerCase() === CONFIG.LABELS.TRACKING[0].toLowerCase())) {
    pcValue = CONFIG.PROJECT_COORDINATOR.TEAM2;
  } else if (
    labels.some(label => label.title.toLowerCase() === CONFIG.LABELS.TRACKING[1].toLowerCase())
  ) {
    pcValue = CONFIG.PROJECT_COORDINATOR.TEAM1;
  }
  return pcValue;
}

function updateIssueInSheet(data, labels, closingTime) {
  try {
    const issueAttributes = data.object_attributes;
    if (!issueAttributes || !issueAttributes.iid) {
      throw new Error('Missing required issue attributes (iid)');
    }

    const pcValue = determineProjectCoordinator(labels);

    const record = [
      issueAttributes.title,
      issueAttributes.iid,
      data.assignees?.[0]?.username || '',
      '', // sv
      pcValue, // project coordinator
      findPriorityLabel(labels) || CONFIG.PRIORITY.DEFAULT,
      '', // difficulty
      '', // score
      '', // deadline
      formatClosedDate(closingTime, CONFIG.TIMEZONE),
    ];

    const newRow = sheet.appendRow(record).getLastRow();
    sheet
      .getRange(newRow, 2)
      .setRichTextValue(
        SpreadsheetApp.newRichTextValue()
          .setText(String(issueAttributes.iid))
          .setLinkUrl(issueAttributes.url)
          .build()
      );
  } catch (error) {}
}
