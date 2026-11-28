const QS = {
  OWNER: "Zack9725",
  REPO: "Shipping",
  PATH: "data.csv",
  BRANCH: "main",
  SHEET: "Sheet1",
  COLS: 19
};

// ================================
// CUSTOM MENU
// ================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("QuickShip Sync")
    .addItem("Pull Latest Data", "pullLatestData")
    .addItem("Publish Changes", "publishChanges")
    .addItem("Check Sync Status", "checkSyncStatus")
    .addSeparator()
    .addItem("Configure GitHub Token", "configureToken")
    .addToUi();
}

// ================================
// CONFIGURATION
// ================================

function props() {
  return PropertiesService.getScriptProperties();
}

function configureToken() {
  const ui = SpreadsheetApp.getUi();

  const result = ui.prompt(
    "GitHub Token",
    "Enter your GitHub access token:",
    ui.ButtonSet.OK_CANCEL
  );

  if (result.getSelectedButton() !== ui.Button.OK) return;

  const token = result.getResponseText().trim();

  if (!token) {
    ui.alert("Token cannot be empty.");
    return;
  }

  props().setProperty("GITHUB_TOKEN", token);
  ui.alert("GitHub token saved.");
}

function getSheet() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(QS.SHEET);

  if (!sheet) {
    throw new Error("Sheet not found: " + QS.SHEET);
  }

  return sheet;
}

function apiUrl() {
  return "https://api.github.com/repos/" +
    QS.OWNER + "/" + QS.REPO +
    "/contents/" + QS.PATH;
}

function headers() {
  const token = props().getProperty("GITHUB_TOKEN");

  if (!token) {
    throw new Error("Configure GitHub Token first.");
  }

  return {
    Authorization: "Bearer " + token,
    Accept: "application/vnd.github+json",
    "X-GitHub-Api-Version": "2022-11-28"
  };
}

// ================================
// CSV UTILITIES
// ================================

function normalizeRows(rows) {
  const data = rows.map(function(row) {
    const result = row.slice(0, QS.COLS);

    while (result.length < QS.COLS) {
      result.push("");
    }

    return result.map(String);
  });

  while (
    data.length &&
    data[data.length - 1].every(function(cell) {
      return cell === "";
    })
  ) {
    data.pop();
  }

  return data;
}

function readLocalRows() {
  const sheet = getSheet();
  const lastRow = Math.max(sheet.getLastRow(), 1);

  return normalizeRows(
    sheet.getRange(1, 1, lastRow, QS.COLS)
      .getDisplayValues()
  );
}

function toCsv(rows) {
  return normalizeRows(rows).map(function(row) {
    return row.map(function(cell) {
      const value = String(cell);

      if (/[",\r\n]/.test(value)) {
        return '"' + value.replace(/"/g, '""') + '"';
      }

      return value;
    }).join(",");
  }).join("\n");
}

function parseCsv(csv) {
  const clean = csv.replace(/^\uFEFF/, "");

  if (!clean.trim()) return [];

  const rows = Utilities.parseCsv(clean);

  if (rows.some(function(row) {
    return row.length > QS.COLS;
  })) {
    throw new Error("Remote CSV exceeds 19 columns.");
  }

  return normalizeRows(rows);
}

function fingerprint(rows) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    toCsv(rows),
    Utilities.Charset.UTF_8
  );

  return Utilities.base64Encode(digest);
}

// ================================
// GITHUB READ
// ================================

function getRemoteData() {
  const response = UrlFetchApp.fetch(
    apiUrl() + "?ref=" + encodeURIComponent(QS.BRANCH),
    {
      headers: headers(),
      muteHttpExceptions: true
    }
  );

  if (response.getResponseCode() !== 200) {
    throw new Error(
      "GitHub read failed: HTTP " +
      response.getResponseCode()
    );
  }

  const result = JSON.parse(response.getContentText());

  if (result.encoding !== "base64" || !result.content) {
    throw new Error("Unsupported GitHub response.");
  }

  const csv = Utilities.newBlob(
    Utilities.base64Decode(
      result.content.replace(/\s/g, "")
    )
  ).getDataAsString("UTF-8");

  return {
    sha: result.sha,
    rows: parseCsv(csv)
  };
}

function saveSyncState(sha, rows) {
  props().setProperties({
    LAST_SYNC_SHA: sha,
    LAST_SYNC_HASH: fingerprint(rows),
    LAST_SYNC_TIME: new Date().toISOString()
  });
}

// ================================
// PULL: GITHUB → SHEETS
// ================================

function pullLatestData() {
  const ui = SpreadsheetApp.getUi();

  try {
    const localRows = readLocalRows();
    const localHash = fingerprint(localRows);
    const savedHash = props().getProperty("LAST_SYNC_HASH");
    const remote = getRemoteData();

    if (!remote.rows.length) {
      throw new Error("Remote CSV is empty. Pull cancelled.");
    }

    const hasLocalChanges =
      savedHash ? localHash !== savedHash : true;

    if (hasLocalChanges) {
      const confirm = ui.alert(
        "Overwrite local data?",
        "Sheets may contain unpublished changes.\n\n" +
        "Pulling will replace data in columns A:S.\n" +
        "Columns T onwards will not be touched.\n\n" +
        "Continue?",
        ui.ButtonSet.YES_NO
      );

      if (confirm !== ui.Button.YES) return;
    }

    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);

    try {
      // Recheck after confirmation.
      if (fingerprint(readLocalRows()) !== localHash) {
        throw new Error(
          "Local data changed during pull. Try again."
        );
      }

      const latest = getRemoteData();

      if (latest.sha !== remote.sha) {
        throw new Error(
          "GitHub changed during pull. Try again."
        );
      }

      const sheet = getSheet();
      const oldLength = localRows.length;
      const newLength = remote.rows.length;

      if (newLength > sheet.getMaxRows()) {
        sheet.insertRowsAfter(
          sheet.getMaxRows(),
          newLength - sheet.getMaxRows()
        );
      }

      // Preserve text values, including leading zeros.
      // Escape values that Sheets could interpret as formulas.
      const values = remote.rows.map(function(row) {
        return row.map(function(value) {
          return /^[=+@'-]/.test(value)
            ? "'" + value
            : value;
        });
      });

      const range = sheet.getRange(
        1, 1, newLength, QS.COLS
      );

      range.setNumberFormat("@");
      range.setValues(values);

      // Clear leftover rows within A:S only.
      if (oldLength > newLength) {
        sheet.getRange(
          newLength + 1,
          1,
          oldLength - newLength,
          QS.COLS
        ).clearContent();
      }

      SpreadsheetApp.flush();

      const actualRows = readLocalRows();

      if (
        fingerprint(actualRows) !==
        fingerprint(remote.rows)
      ) {
        throw new Error(
          "Pulled values differ from remote CSV. " +
          "Inspect Sheets before publishing."
        );
      }

      saveSyncState(remote.sha, actualRows);

    } finally {
      lock.releaseLock();
    }

    ui.alert(
      "Pull successful",
      remote.rows.length + " rows synchronized.\n" +
      "Sheets is now up to date.",
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert("Pull failed:\n" + error.message);
  }
}

// ================================
// PUBLISH: SHEETS → GITHUB
// ================================

function publishChanges() {
  const ui = SpreadsheetApp.getUi();

  try {
    const savedSha = props().getProperty("LAST_SYNC_SHA");
    const savedHash = props().getProperty("LAST_SYNC_HASH");

    if (!savedSha || !savedHash) {
      throw new Error("Pull Latest Data first.");
    }

    const localRows = readLocalRows();
    const localHash = fingerprint(localRows);
    const remote = getRemoteData();

    if (!localRows.length) {
      throw new Error("Local data is empty.");
    }

    // Never overwrite a newer GitHub version.
    if (remote.sha !== savedSha) {
      throw new Error(
        "GitHub contains newer data.\n\n" +
        "Publishing blocked to prevent data loss.\n" +
        "Back up local changes before pulling."
      );
    }

    if (localHash === savedHash) {
      ui.alert("No changes to publish.");
      return;
    }

    const confirm = ui.alert(
      "Publish changes?",
      "Publish current Sheets data to QuickShip?\n\n" +
      "Rows: " + localRows.length,
      ui.ButtonSet.YES_NO
    );

    if (confirm !== ui.Button.YES) return;

    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);

    try {
      if (
        props().getProperty("LAST_SYNC_SHA") !== savedSha ||
        props().getProperty("LAST_SYNC_HASH") !== savedHash
      ) {
        throw new Error("Sync state changed. Try again.");
      }

      if (fingerprint(readLocalRows()) !== localHash) {
        throw new Error(
          "Local data changed during publishing. Try again."
        );
      }

      const payload = {
        message: "QuickShip Sheets update " +
          new Date().toISOString(),

        content: Utilities.base64Encode(
          toCsv(localRows),
          Utilities.Charset.UTF_8
        ),

        branch: QS.BRANCH,

        // Use last synchronized SHA,
        // NOT the latest remote SHA.
        sha: savedSha
      };

      const response = UrlFetchApp.fetch(apiUrl(), {
        method: "put",
        contentType: "application/json",
        headers: headers(),
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const status = response.getResponseCode();

      if (status === 409 || status === 422) {
        throw new Error(
          "GitHub rejected the update.\n" +
          "Check Sync Status before retrying."
        );
      }

      if (status !== 200) {
        throw new Error(
          "GitHub publish failed: HTTP " + status
        );
      }

      const result = JSON.parse(response.getContentText());

      saveSyncState(result.content.sha, localRows);

    } finally {
      lock.releaseLock();
    }

    ui.alert(
      "Publish successful",
      "GitHub data.csv has been updated.",
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert("Publish failed:\n" + error.message);
  }
}

// ================================
// SYNC STATUS
// ================================

function checkSyncStatus() {
  const ui = SpreadsheetApp.getUi();

  try {
    const savedSha = props().getProperty("LAST_SYNC_SHA");
    const savedHash = props().getProperty("LAST_SYNC_HASH");

    if (!savedSha || !savedHash) {
      ui.alert("Not initialized. Pull Latest Data first.");
      return;
    }

    const localChanged =
      fingerprint(readLocalRows()) !== savedHash;

    const remoteChanged =
      getRemoteData().sha !== savedSha;

    let status;
    let message;

    if (localChanged && remoteChanged) {
      status = "🔴 Conflict";
      message =
        "Both Sheets and GitHub have changed.\n" +
        "Back up local changes before pulling.";

    } else if (localChanged) {
      status = "🟡 Local Changes";
      message = "Sheets contains unpublished changes.";

    } else if (remoteChanged) {
      status = "🔵 Remote Changes";
      message = "Pull Latest Data to update Sheets.";

    } else {
      status = "🟢 Synchronized";
      message = "Sheets and GitHub are synchronized.";
    }

    ui.alert(
      status,
      message + "\n\nLast sync:\n" +
      props().getProperty("LAST_SYNC_TIME"),
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert("Status check failed:\n" + error.message);
  }
}
