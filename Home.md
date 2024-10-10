## Revoke External Access Script

This Google Apps Script helps in revoking external access to Google Drive files that have been shared for a specific number of days. The script processes all files in your Google Drive and revokes access based on the specified criteria.

### Workflow of the Script:
1. **Menu Setup**:
   - Adds a custom menu item "Revoke External Access" to the Google Sheets UI.
   - This allows you to manually trigger the script from the Google Sheets menu.

2. **Revoke External Access Function**:
   - **Initial Setup**: Defines constants for the number of days before access is revoked, batch size, and spreadsheet ID for logging.
   - **Date Calculation**: Calculates the `revokeDate` (current date minus the specified number of days).
   - **Spreadsheet Initialization**: Sets up the summary and detail sheets for logging results. Creates new sheets if they do not exist.
   - **File Processing**: 
     - Retrieves the last processed file ID to avoid reprocessing files.
     - Searches for files shared externally (visibility set to "anyoneCanFind" or "anyoneWithLink").
     - Processes files in batches, checking for permissions to revoke based on the permissions' last updated date.
   - **Permission Handling**: 
     - Checks permissions for each file and revokes permissions that were granted before the `revokeDate`.
     - Skips files where it does not have sufficient permissions and logs these cases.
   - **Final Logging**:
     - Gathers existing summary data and updates it with new values.
     - Writes the updated summary data to the summary sheet.
     - Appends details of files with no permissions to the detail sheet.

### How to Set Up and Execute the Script:

1. **Create a New Google Sheet**:
   - Open Google Sheets.
   - Create a new spreadsheet and give it a meaningful name (e.g., "Revoke Access Log").

2. **Open the Script Editor**:
   - In the Google Sheet, click on **Extensions > Apps Script**.

3. **Create the Script**:
   - In the Script Editor, replace the content of the default `Code.gs` file with the provided script.

4. **Paste the Script**:

   ```javascript
   function onOpen() {
     var ui = SpreadsheetApp.getUi();
     ui.createMenu('Revoke Access')
       .addItem('Revoke External Access', 'revokeExternalAccess')
       .addToUi();
   }

   function revokeExternalAccess() {
     const DAYS_TO_REVOKE = 14;
     const BATCH_SIZE = 1000;
     const SPREADSHEET_ID = '1SW9qV4i7_Q8-CAWzG17dIUxS1Sw9kC3tTmiUeUyQJdE';

     const currentDate = new Date();
     const revokeDate = new Date(currentDate.getTime() - (DAYS_TO_REVOKE * 24 * 60 * 60 * 1000));
     const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
     
     const formattedDate = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "dd-MM-yyyy");
     const summarySheetName = `Summary ${formattedDate}`;
     const detailSheetName = `Detail ${formattedDate}`;

     const summarySheet = getOrCreateSheet(ss, summarySheetName);
     const detailSheet = getOrCreateSheet(ss, detailSheetName);

     let totalFilesProcessed = 0;
     let totalPermissionsRevoked = 0;
     let totalFilesNoPermission = 0;
     let totalFilesSharedExternally = 0;
     let totalFilesSharedExternallyOverDays = 0;
     let errorList = [];
     let noPermissionFiles = [];

     const properties = PropertiesService.getUserProperties();
     const lastProcessedFileId = properties.getProperty('lastProcessedFileId');

     const files = DriveApp.searchFiles('visibility = "anyoneCanFind" or visibility = "anyoneWithLink"');

     let batchCounter = 1;
     let isLastProcessedFileSkipped = !lastProcessedFileId; // start processing if no file ID is stored
     
     while (files.hasNext()) {
       if (isFileProcessingComplete(files, BATCH_SIZE, batchCounter, lastProcessedFileId, errorList)) 
         break;
       Logger.log(`Starting batch ${batchCounter}`);
       
       let processedCount = 0;
       while (processedCount < BATCH_SIZE && files.hasNext()) {
         const file = files.next();
         const fileId = file.getId();
         totalFilesProcessed++;

         if (lastProcessedFileId && !isLastProcessedFileSkipped) {
           if (fileId === lastProcessedFileId) isLastProcessedFileSkipped = true; 
           continue; // skip till lastProcessedFileId has been found and processed
         }
         
         try {
           const permissions = Drive.Permissions.list(fileId, { supportsAllDrives: true });
           const permissionsToRevoke = getPermissionsToRevoke(permissions, revokeDate);

           if (permissionsToRevoke.length > 0) {
             Drive.Permissions.remove(fileId, permissionsToRevoke);
             totalPermissionsRevoked += permissionsToRevoke.length;
             totalFilesSharedExternallyOverDays++;
             Logger.log(`Revoked ${permissionsToRevoke.length} external permissions for file ${file.getName()}`);
           } else {
             totalFilesSharedExternally++;
           }

         } catch (e) {
           handleFileProcessingError(e, file, totalFilesNoPermission, noPermissionFiles, errorList);
         }

         properties.setProperty('lastProcessedFileId', fileId);
         processedCount++;
       }
       batchCounter++;
     }

     finalizeLogsAndCleanup(summarySheet, detailSheet, summaryData, noPermissionFiles, totalFilesProcessed, totalPermissionsRevoked, totalFilesNoPermission, 
       totalFilesSharedExternally, totalFilesSharedExternallyOverDays, errorList);
   }

   function getOrCreateSheet(ss, sheetName) {
     return ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
   }

   function getPermissionsToRevoke(permissions, revokeDate) {
     return permissions.items?.filter(permission => {
       const isExternal = ['reader', 'writer', 'commenter'].includes(permission.role) &&
         permission.emailAddress && !permission.emailAddress.endsWith('nei-ltd.com');
       const permissionDate = new Date(permission.lastUpdated);

       return isExternal && permissionDate < revokeDate;
     }).map(permission => permission.id) ?? [];
   }

   function handleFileProcessingError(e, file, totalFilesNoPermission, noPermissionFiles, errorList) {
     if (e.message.includes("File not found") || e.message.includes("failed with error")) {
       totalFilesNoPermission++;
       noPermissionFiles.push([file.getName(), file.getId(), file.getOwner().getEmail()]);
       Logger.log(`Skipping file due to insufficient permissions: ${file.getName()}`);
     } else {
       errorList.push(`File: ${file.getName()}, Error: ${e.message}`);
       Logger.log(`Error processing file ${file.getName()}: ${e.message}`);
     }
   }

   function isFileProcessingComplete(files, BATCH_SIZE, batchCounter, lastProcessedFileId, errorList) {
     if (!files.hasNext()) {
       errorList.push(`All files processed. Total batches: ${batchCounter}`);
       return true;
     }
     return false;
   }

   function finalizeLogsAndCleanup(summarySheet, detailSheet, summaryData, noPermissionFiles, 
     totalFilesProcessed, totalPermissionsRevoked, totalFilesNoPermission, 
     totalFilesSharedExternally, totalFilesSharedExternallyOverDays, errorList) {
     
     const existingSummary = getExistingSummary(summarySheet);
     
     const updatedSummary = {
       "Total Files Processed": (existingSummary["Total Files Processed"] || 0) + totalFilesProcessed,
       "Permissions Revoked": (existingSummary["Permissions Revoked"] || 0) + totalPermissionsRevoked,
       "Files No Permission": (existingSummary["Files No Permission"] || 0) + totalFilesNoPermission,
       "Total Files Shared Externally": (existingSummary["Total Files Shared Externally"] || 0) + totalFilesSharedExternally,
       "Total Files Shared Externally Over Days": (existingSummary["Total Files Shared Externally Over Days"] || 0) + totalFilesSharedExternallyOverDays,
       "Error List": (existingSummary["Error List"] || "") + "\n" + errorList.join("\n")
     };

     writeSummaryData(summarySheet, updatedSummary);
     writeDetailData(detailSheet, noPermissionFiles);
   }

   function getExistingSummary(summarySheet) {
     const summaryData = summarySheet.getDataRange().getValues();
     const existingSummary = {};

     if (summaryData.length > 1) {
       for (const row of summaryData.slice(1)) {
         existingSummary[row[0]] = row[1];
       }
     }

     return existingSummary;
   }

   function writeSummaryData(summarySheet, updatedSummary) {
     const summaryOutput = Object.entries(updatedSummary).map(([key, value]) => [key, value]);
     summarySheet.clearContents().getRange(1, 1, summaryOutput.length, 2).setValues(summaryOutput);
   }

   function writeDetailData(detailSheet, noPermissionFiles) {
     if (noPermissionFiles.length > 0) {
       detailSheet.getRange(detailSheet.getLastRow() + 1, 1, noPermissionFiles.length, 3).setValues(noPermissionFiles);
     }
   }
   ```

5. **Save the Script**:
   - Click on the disk icon or press **Ctrl + S** to save all your changes.

6. **Run the Initial Authorization**:
   - Click on the **Run** button (the play icon) in the Script Editor.
   - You will be prompted to authorize the script. Follow the instructions to grant the necessary permissions.

7. **Test the Script**:
   - Go back to your Google Sheet.
   - Click on **Revoke Access > Revoke External Access** to manually trigger the script and revoke external access based on the specified criteria.

### Periodic Execution (Optional):
If you want the script to run periodically to automatically revoke external access:

1. **Go to Triggers**:
   - Click on the clock icon in the left-side toolbar of the Script Editor or go to **Edit > Current Project's Triggers**.

2. **Add a New Trigger**:
   - Click on **+ Add Trigger**.
   - Choose `revokeExternalAccess` from the dropdown.
   - Set the event type to **Time-driven** and choose the desired frequency (e.g., daily).
   - Save the trigger.

---