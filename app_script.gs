function extractJiraData() {
    // Get spreadsheet pointer
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    // Add a new sheet
    spreadsheet.insertSheet();
    // Get total of current tabs
    let tabs = spreadsheet.getNumSheets();
    spreadsheet.moveActiveSheet(tabs);

    // The code below makes the first sheet active in the active spreadsheet
    let newSheet = spreadsheet.setActiveSheet(spreadsheet.getSheets()[tabs - 1]);

    // Get current date
    let today = new Date();
    let year = today.getFullYear();
    let month = today.getMonth() + 1;   // Months are zero indexed
    let day = today.getDate();

    // Returns the formatted date string
    let formattedDate = year + "-" + month + "-" + day;
    let sheetName = "Jira Data " + formattedDate;

    // Rename the sheet
    spreadsheet.renameActiveSheet(sheetName);

    // Add the required titles and set them bold
    newSheet.getRange(1,1).setValue('Summary');
    newSheet.getRange(1,2).setValue('Team');
    newSheet.getRange(1,3).setValue('DRI');
    newSheet.getRange(1,4).setValue('Delivery Status');
    newSheet.getRange(1,5).setValue('Launch Date + Status');

    newSheet.getRange(1,1).setFontWeight('bold');
    newSheet.getRange(1,2).setFontWeight('bold');
    newSheet.getRange(1,3).setFontWeight('bold');
    newSheet.getRange(1,4).setFontWeight('bold');
    newSheet.getRange(1,5).setFontWeight('bold');

    // Define you Jira API URL to fetch the data
    const jiraUrl = 'https://your-company.atlassian.net/rest/api/3/search/?jql=filter=XXXX'; // XXXX is the filter ID used to get the Jira data

    // Set up authentication headers if required
    const headers = {
        'Authorization': 'Basic ' + Utilities.base64Encode('your_username:your_API_KEY')
    };

    // Fetch data from Jira
    const response = UrlFetchApp.fetch(jiraUrl, { headers: headers });
    const jiraData = JSON.parse(response.getContentText());

    // Jira fields used here -- feel free to change to other fields
    // Business Impact -- customfield_11802
    // Team -- customfield_11666 - .value or .id
    // PM -- customfield_11744.displayName
    // TPM -- customfield_11782.displayName
    // SDM -- customfield_11747.displayName
    // Tech Lead -- customfield_11746.displayName
    // UX -- customfield_11750.displayName
    // status.id and status.name
    // Labels -- labels[]
    // Status Report -- customfield_11777
    // Path to Green -- customfield_11812
    // Overall Status -- customfield_11776.value and .id

    // Using customfield_11766.id to get each Overall Status option
    const overallStatusLaunched = 11243; // Launched
    const overallStatusBlocked = 11229; // Blocked
    const overallStatusAtRisk = 11227; // At Risk
    const overallStatusOnTrack = 11226; // On Track
    const overallStatusPaused = 11242; // Paused
    const overallStatusNotStarted = 11502; // Not Started

    // This section recursively works through the issues found and creates a new row with details for each one
    let issuesCount = jiraData.total;

    for (let iCtr = 0; iCtr < issuesCount; iCtr++) {
        let rowNumber = iCtr + 2;   // Start adding data from second row

        // Get Work Item info and create direct link
        let workItemKey = jiraData.issues[iCtr].key;
        let workItemUrl = 'https://your-company.atlassian.net/browse/' + workItemKey; 

        // Get Summary and Business Impact from Jira and put them together in one cell
        // Summary content should be changed from normal to bold
        let summary = jiraData.issues[iCtr].fields.summary || "";
        let businessImpact = jiraData.issues[iCtr].fields.customfield_11802 || "";

        let deliverablePlusImpact = SpreadsheetApp.newRichTextValue()
                                                    .setText(summary + "\n\n" + businessImpact)
                                                    .setTextStyle(0,
                                                                summary.length,
                                                                SpreadsheetApp.newTextStyle()
                                                                                .setBold(true)
                                                                                .build())
                                                    .setLinkUrl(0,
                                                                summary.length,
                                                                workItemUrl)
                                                    .build();

        // Add Summary to the sheet                                                   
        newSheet.getRange(rowNumber, 1)
                .setRichTextValue(deliverablePlusImpact)
                .setVerticalAlignment('top')
                .setWrap(true);

        // Get Team name -- Team is an array, but here we consider it as one team only
        let team = jiraData.issues[iCtr].fields.customfield_11666[0].value || "";
        // Add Team to the sheet
        newSheet.getRange(rowNumber, 2)
                .setValue(team)
                .setVerticalAlignment('top');

        // Get DRI assembled
        let pm = jiraData.issues[iCtr].fields.customfield_11744 && jiraData.issues[iCtr].fields.customfield_11744.length > 0 ? jiraData.issues[iCtr].fields.customfield_11744.displayName : "";
        let tpm = jiraData.issues[iCtr].fields.customfield_11782 && jiraData.issues[iCtr].fields.customfield_11782.length > 0 ? jiraData.issues[iCtr].fields.customfield_11782.displayName : "";
        let sdm = jiraData.issues[iCtr].fields.customfield_11747 && jiraData.issues[iCtr].fields.customfield_11747.length > 0 ? jiraData.issues[iCtr].fields.customfield_11747.displayName : "";
        let techLead = jiraData.issues[iCtr].fields.customfield_11746 && jiraData.issues[iCtr].fields.customfield_11746.length > 0 ? jiraData.issues[iCtr].fields.customfield_11746.displayName : "";
        let ux = jiraData.issues[iCtr].fields.customfield_11750 && jiraData.issues[iCtr].fields.customfield_11750.length > 0 ? jiraData.issues[iCtr].fields.customfield_11750.displayName : "";

        let dri = "PM: " + pm + "\n" +
                "SDM: " + sdm + "\n" +
                "Tech Lead: " + techLead + "\n" +
                "TPM: " + tpm + "\n" +
                "UX: " + ux;
        
        // Add DRI to the sheet
        newSheet.getRange(rowNumber, 3)
                .setValue(dri)
                .setVerticalAlignment('top');

        // Get status
        let status = jiraData.issues[iCtr].fields.status.name;
        // Add status to the sheet
        newSheet.getRange(rowNumber, 4)
                .setValue(status)
                .setVerticalAlignment('top');
        
        // Get Labels (dates in string format) + Status Report (text) + Path to Green (text) + Overall Status (color id)
        let statusReport = jiraData.issues[iCtr].fields.customfield_11777 || "";
        let pathToGreen = jiraData.issues[iCtr].fields.customfield_11812 || "";
        let overallStatus = jiraData.issues[iCtr].fields.customfield_11776 || "";
        let labels = jiraData.issues[iCtr].fields.labels || [];

        let sortedLabels = labels.sort(compareDates);

        if (sortedLabels && sortedLabels.length > 0) {
            const richTextBuilder = SpreadsheetApp.newRichTextValue();

            let fullText = sortedLabels.join('\n');
            fullText += "\n\nCurrent Status: " + statusReport;
            if (pathToGreen !== "") {
                fullText += "\n\nPath to Green: " + pathToGreen;
            }

            richTextBuilder.setText(fullText);

            // Put dates on bold and strikethrough -- expection is the last one
            let currentPosition = 0;
            sortedLabels.forEach((label, index) => {
                richTextBuilder.setTextStyle(currentPosition,
                                            currentPosition + label.length,
                                            SpreadsheetApp.newTextStyle().setBold(true).build());
                
                if (index < sortedLabels.length < 1) {
                    richTextBuilder.setTextStyle(currentPosition,
                                                currentPosition + label.length,
                                                SpreadsheetApp.newTextStyle().setBold(true).setStrikethrough(true).build());
                }

                currentPosition += label.length + 1;
            });

            // Put Current Status and Path to Green on bold
            let statusPosition = fullText.indexOf('Current Status:');
            if (statusPosition !== -1) {
                richTextBuilder.setTextStyle(statusPosition,
                                            statusPosition + 'Current Status:'.length,
                                            SpreadsheetApp.newTextStyle().setBold(true).build());
            }

            if (pathToGreen !== "") {
                let pathPosition = fullText.indexOf('Path to Green:');
                if (pathPosition !== -1) {
                    richTextBuilder.setTextStyle(pathPosition,
                                                pathPosition + 'Path to Green:'.length,
                                                SpreadsheetApp.newTextStyle().setBold(true).build());
                }
            }

            newSheet.getRange(rowNumber, 5)
                    .setRichTextValue(richTextBuilder.build())
                    .setVerticalAlignment('top')
                    .setWrap(true);
        }

        // Change background color of column 5 based on overallStatus
        let overallStatusColorId = Number("0"); // Set to zero if not set

        if (overallStatus)
            overallStatusColorId = Number(overallStatus.id);
        
        switch (overallStatusColorId) {
            case (overallStatusLaunched):   // Blue
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(159, 185, 232);
                break;
            case (overallStatusBlocked):   // Red
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(234, 153, 153);
                break;
            case (overallStatusAtRisk):   // Yellow
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(255, 229, 153);
                break;
            case (overallStatusOnTrack):   // Green
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(182, 215, 168);
                break;
            case (overallStatusPaused):   // Purple
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(180, 167, 214);
                break;
            case (overallStatusNotStarted):   // Grey
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(217, 217, 217);
                break;
            default:   // White (no color)
                newSheet.getRange(rowNumber, 5)
                        .setBackgroundRGB(255, 255, 255);
                break;
        }
    }

    // Auto resize all columns
    newSheet.autoResizeColumns(1, 1);
    newSheet.autoResizeColumns(1, 2);
    newSheet.autoResizeColumns(1, 3);
    newSheet.autoResizeColumns(1, 4);
    newSheet.autoResizeColumns(1, 5);

    // Change the font family to all text
    const range = newSheet.getRange(1, 1, newSheet.getLastRow(), 5);
    range.setFontFamily('Calibri');
    range.setWrap(true);    // Ensures the text wrap
}

// UTILS FUNCTIONS
// Regular Expressions to check MM-YYYY and Q#-YYYY formats
const monthFormat = /^(0[1-9]|1[0-2])-20\d{2}$/;
const quarterFormat = /^Q[1-4]-20\d{2}$/;

// Validate if the date is in one of the expected formats
function isValidDateFormat(dateStr) {
    if (!dateStr || typeof dateStr !== 'string') return false;
    return monthFormat.test(dateStr) || quarterFormat.test(dateStr);
}

// Get the month weight, which means convert Q# to a number between months
// e.g, Q1 is 0.5 to be before Jan (1), Q2 is 3.5 to be before April (4)
function getMonthWeight(period) {
    if (period.startsWith('Q')) {
        const quarter = parseInt(period[1]);

        return (quarter - 1) * 3 + 0.5;
    } else {
        return parseInt(period);
    }
}

// Returns a hash with year and weight
function convertToComparableDate(dateStr) {
    if (!isValidDateFormat(dateStr)) {
        return { year: 0, weight: -1 };
    }

    // Split into period and year
    const [period, year] = dateStr.split('-');
    const yearNum = parseInt(year);
    const weight = getMonthWeight(period);

    return { year: yearNum, weight: weight };
}

// Compare dates based on year and weight
function compareDates(a, b) {
    const dateA = convertToComparableDate(a);
    const dateB = convertToComparableDate(b);

    // Compare years first
    if (dateA.year !== dateB.year) {
        return dateA.year - dateB.year;
    }

    // If years are equal, compare months (using weight)
    return dateA.weight - dateB.weight;
}