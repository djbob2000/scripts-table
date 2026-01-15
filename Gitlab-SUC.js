const CONFIG = {
    // Add GITLAB_TOKEN and SPREADSHEET_ID to the script properties in the script editor
    SPREADSHEET: {
        SHEETS: {
            SUC: "sc",
        },
    },
    TIMEZONE: "Europe/Kyiv",
    LABELS: {
        TRACKING: ["status-update-commit", "action-required"],
        TEAM: ["team1", "team2"],
    },
};

const spreadsheet = SpreadsheetApp.openById(getSpreadsheetId());
const sheet = spreadsheet.getSheetByName(CONFIG.SPREADSHEET.SHEETS.SUC);

function doGet(e) {
    try {
        return ContentService.createTextOutput(
            JSON.stringify({
                status: "success",
                message: "GitLab webhook service is running",
                timestamp: formatTimestamp(new Date()),
            }),
        ).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        return ContentService.createTextOutput(
            JSON.stringify({
                status: "error",
                message: error.message,
                timestamp: formatTimestamp(new Date()),
            }),
        ).setMimeType(ContentService.MimeType.JSON);
    }
}

function doPost(e) {
    // Добавляем вебхук в очередь вместо блокировки
    const scriptProperties = PropertiesService.getScriptProperties();
    const queue = JSON.parse(scriptProperties.getProperty("webhook_queue") || "[]");

    // Добавляем текущий вебхук в очередь с временной меткой
    queue.push({
        data: e.postData.contents,
        timestamp: new Date().getTime(),
    });
    scriptProperties.setProperty("webhook_queue", JSON.stringify(queue));

    // Запускаем обработку очереди (неблокирующий вызов)
    processWebhookQueue();

    return HtmlService.createHtmlOutput("Webhook queued");
}

function hasRequiredLabels(data) {
    const labelTitles = data.labels.map((label) => label.title.toLowerCase());
    return CONFIG.LABELS.TRACKING.some((t) => labelTitles.includes(t.toLowerCase()));
}

function processMREvent(data) {
    if (!sheet) return;

    if (data.object_attributes.action !== "update") {
        return;
    }

    if (!data.changes?.labels) {
        return;
    }

    const previousLabels = (data.changes.labels.previous || []).map((label) => label.title.toLowerCase());
    const currentLabels = (data.changes.labels.current || []).map((label) => label.title.toLowerCase());

    const trackingAdded = CONFIG.LABELS.TRACKING.some(
        (label) => !previousLabels.includes(label) && currentLabels.includes(label),
    );

    const teamAdded = CONFIG.LABELS.TEAM.some(
        (team) => !previousLabels.includes(team) && currentLabels.includes(team),
    );

    const shouldProcess = (trackingAdded || teamAdded) && hasRequiredLabels(data);

    if (!shouldProcess) {
        return;
    }

    const issueNumber = getIssueNumberFromSourceBranch(data);
    const issueUrl = `${data.project.web_url}/-/issues/${issueNumber}`;
    const formattedDate = formatTimestamp(new Date(data.object_attributes.updated_at));

    // Предварительная загрузка имен пользователей до блокировки
    const userIdsToPreload = [];
    if (data.assignees && data.assignees.length > 0) {
        userIdsToPreload.push(data.assignees[0].id);
    } else if (data.object_attributes.assignee_id) {
        userIdsToPreload.push(data.object_attributes.assignee_id);
    }

    // Предварительная проверка кэша для ускорения
    userIdsToPreload.forEach((userId) => {
        const properties = PropertiesService.getScriptProperties();
        if (!properties.getProperty(`user_${userId}`)) {
            // Если нет в кэше, предварительно загружаем
            getUserNameFromGitLab(userId);
        }
    });

    const issueData = getIssueDataFromGitLab(data.project.id, issueNumber);
    if (!issueData) {
        console.error("Could not fetch issue data for issue:", issueNumber);
    }

    const trackingLabel = getTrackingLabel(data);

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
        const lastRowData = sheet.getRange(lastRow, 1, 1, 6).getValues()[0];
        const lastRowIssueNumber = String(lastRowData[3]);
        const currentIssueNumber = String(issueNumber);

        if (lastRowIssueNumber === currentIssueNumber) {
            sheet.deleteRow(lastRow);
        }
    }
    appendNewRow(formattedDate, data, issueNumber, issueUrl, issueData, trackingLabel);
}

function appendNewRow(date, data, issueNumber, url, issueData, trackingLabel) {
    const row = sheet.getLastRow() + 1;
    const teamLabel = getTeamLabel(data);
    const mrAssignee = getMRAssignee(data);
    const displayIssueNumber = issueNumber === "No Issue" ? "No link" : issueNumber;
    sheet.appendRow([
        date,
        getAssigneeFromIssueData(issueData),
        mrAssignee,
        displayIssueNumber,
        trackingLabel,
        teamLabel,
    ]);
    sheet.getRange(row, 4).setRichTextValue(
        SpreadsheetApp.newRichTextValue()
            .setText(displayIssueNumber)
            .setLinkUrl(issueNumber === "No Issue" ? null : url)
            .build(),
    );
}

function getTrackingLabel(data) {
    const labelTitles = data.labels.map((label) => label.title);
    const matchingLabels = [];

    for (const trackingLabel of CONFIG.LABELS.TRACKING) {
        if (labelTitles.some((title) => title.toLowerCase() === trackingLabel.toLowerCase())) {
            matchingLabels.push(trackingLabel);
        }
    }

    return matchingLabels.length > 0 ? matchingLabels.join(", ") : "No tracking label";
}

function getTeamLabel(data) {
    const labelTitles = data.labels.map((label) => label.title.toLowerCase());
    return CONFIG.LABELS.TEAM.find((team) => labelTitles.includes(team.toLowerCase())) || "No team";
}

function getIssueDataFromGitLab(projectId, issueIid) {
    const gitlabApiUrl = `https://gitlab.com/api/v4/projects/${projectId}/issues/${issueIid}`;
    const personalAccessToken = getGitlabToken();

    try {
        const response = UrlFetchApp.fetch(gitlabApiUrl, {
            headers: {
                "PRIVATE-TOKEN": personalAccessToken,
            },
        });

        if (response.getResponseCode() === 200) {
            return JSON.parse(response.getContentText());
        } else {
            console.error(`GitLab API error (getIssueData): ${response.getResponseCode()}`);
            return null;
        }
    } catch (error) {
        console.error("Error fetching issue from GitLab:", error);
        return null;
    }
}

function getAssigneeFromIssueData(issueData) {
    if (issueData && issueData.assignee) {
        return getUserName(issueData.assignee.id);
    } else if (issueData && issueData.assignees && issueData.assignees.length > 0) {
        return getUserName(issueData.assignees[0].id);
    }
    return "Unassigned";
}

function getMRAssignee(data) {
    if (data.assignees && data.assignees.length > 0) {
        return getUserName(data.assignees[0].id);
    } else if (data.object_attributes.assignee_id) {
        return getUserName(data.object_attributes.assignee_id);
    }
    return "Unassigned";
}

function getUserName(userId) {
    const properties = PropertiesService.getScriptProperties();
    const cachedName = properties.getProperty(`user_${userId}`);

    if (cachedName) {
        return cachedName;
    }

    const userName = getUserNameFromGitLab(userId);
    if (userName && userName !== "Error" && userName !== "Unknown User") {
        properties.setProperty(`user_${userId}`, userName);
    }
    return userName;
}

function getUserNameFromGitLab(userId) {
    const gitlabApiUrl = "https://gitlab.com/api/v4/users/";
    const personalAccessToken = getGitlabToken();

    try {
        const response = UrlFetchApp.fetch(`${gitlabApiUrl}${userId}`, {
            headers: {
                "PRIVATE-TOKEN": personalAccessToken,
            },
        });

        if (response.getResponseCode() === 200) {
            const userData = JSON.parse(response.getContentText());
            return userData.username;
        } else {
            console.error(`GitLab API error (getUserName): ${response.getResponseCode()}`);
            return "Unknown User";
        }
    } catch (error) {
        console.error("Error fetching user from GitLab:", error);
        return "Error";
    }
}

function getIssueNumberFromSourceBranch(data) {
    const match = data.object_attributes.source_branch.match(/^(\d+)/);
    return match?.[1] || "No Issue"; // Returns 'No Issue' when no issue number is found in the branch name
}

function formatTimestamp(date) {
    return Utilities.formatDate(date, CONFIG.TIMEZONE, "M/d/yyyy HH:mm:ss");
}

function getSpreadsheetId() {
    return PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
}

function getGitlabToken() {
    return PropertiesService.getScriptProperties().getProperty("GITLAB_TOKEN");
}

function processWebhookQueue() {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) {
        return; // Уже обрабатывается другим экземпляром
    }

    try {
        const scriptProperties = PropertiesService.getScriptProperties();
        let queue = JSON.parse(scriptProperties.getProperty("webhook_queue") || "[]");

        if (queue.length === 0) return;

        // Берем самый старый вебхук из очереди
        const webhook = queue.shift();
        scriptProperties.setProperty("webhook_queue", JSON.stringify(queue));

        // Обрабатываем вебхук
        const data = JSON.parse(webhook.data);

        if (!data.object_attributes || !data.labels) {
            console.error("Invalid webhook payload in queue");
            return;
        }

        if (!hasRequiredLabels(data)) {
            console.log("Skipped - no required labels");
            return;
        }

        processMREvent(data);

        // Рекурсивно обрабатываем следующий вебхук если есть
        if (queue.length > 0) {
            processWebhookQueue();
        }
    } catch (error) {
        console.error("Queue processing error:", error);
    } finally {
        if (lock.hasLock()) {
            lock.releaseLock();
        }
    }
}
