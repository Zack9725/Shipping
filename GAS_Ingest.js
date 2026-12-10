const QS = {
  OWNER: "Zack9725",
  REPO: "Shipping",
  PATH: "data.csv",
  BRANCH: "main",
  SHEET: "Sheet1",
  COLS: 19,
  WEIGHT_COLS: [3, 8, 13, 17],
  // PN cells (Carton = B, Pallet = G, Crate = L) get rich-text formatting
  // after every pull. Sizes are in points.
  PN: {
    COLS: [1, 6, 11],     // 0-based: B, G, L
    FIRST_ROW: 3,         // first data row in the sheet
    FOCUS_SIZE: 12,       // the 2-3 digit main number: always bold
    DUPE_SIZE: 11         // 3 digits before it: bold only when that main
                          // number is duplicated in the same table
  },
  COLORS: {
    ADDED: "#d9ead3",
    MODIFIED: "#ffe599",
    REMOVED: "#f4cccc"
  }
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
    .addItem("Format PN Cells", "formatPnCellsMenu")
    .addItem("Clear Change Highlights", "clearChangeHighlights")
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
// CELL COMPARISON
// ================================

function isWeightCell(row, col) {
  return row >= 2 && QS.WEIGHT_COLS.includes(col);
}

function isNumeric(value) {
  return String(value).trim() !== "" &&
    Number.isFinite(Number(value));
}

function valuesEqual(a, b, row, col) {
  if (a === b) return true;

  if (
    isWeightCell(row, col) &&
    isNumeric(a) &&
    isNumeric(b)
  ) {
    return Number(a) === Number(b);
  }

  return false;
}

function getCellValue(rows, row, col) {
  return rows[row]?.[col] ?? "";
}

function rowsEquivalent(a, b) {
  const totalRows = Math.max(a.length, b.length);

  for (let r = 0; r < totalRows; r++) {
    for (let c = 0; c < QS.COLS; c++) {
      if (!valuesEqual(
        getCellValue(a, r, c),
        getCellValue(b, r, c),
        r,
        c
      )) {
        return false;
      }
    }
  }

  return true;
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
// PN FORMATTING
// ================================

// Same PN template as the QuickShip Data Manager:
//   <prefix><segment>-<2-3 digit main number>-<variant>...
//   e.g. 853-151282-002-V-635, 02-346367-00-FG-635, 853-152588-006-DEV-635
const PN_TEMPLATE = /^(.*?)([^-]+)-(\d{2,3})(-[A-Za-z]+(?:-|$).*)$/i;

function pnParts(value) {
  return String(value).match(PN_TEMPLATE);
}

/**
 * Re-applies PN formatting to the Carton / Pallet / Crate PN columns:
 *   - the 2-3 digit main number            -> bold, FOCUS_SIZE
 *   - the 3 characters right before it     -> bold, DUPE_SIZE, but ONLY when
 *     that main number appears on more than one PN in the same table
 *   - everything else                      -> cell default (plain)
 * Cells that don't match the template are left exactly as they are.
 * Returns the number of PN cells formatted.
 */
function formatPnCells() {
  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow < QS.PN.FIRST_ROW) return 0;

  const rowCount = lastRow - QS.PN.FIRST_ROW + 1;

  const focusStyle = SpreadsheetApp.newTextStyle()
    .setBold(true)
    .setFontSize(QS.PN.FOCUS_SIZE)
    .build();

  const dupeStyle = SpreadsheetApp.newTextStyle()
    .setBold(true)
    .setFontSize(QS.PN.DUPE_SIZE)
    .build();

  let formatted = 0;

  QS.PN.COLS.forEach(function(col) {
    const range = sheet.getRange(
      QS.PN.FIRST_ROW, col + 1, rowCount, 1
    );

    const existing = range.getRichTextValues();
    const texts = range.getValues().map(function(row) {
      return String(row[0]);
    });

    // How many PNs in THIS table share each main number?
    const counts = {};

    texts.forEach(function(text) {
      const m = pnParts(text);
      if (!m) return;

      const key = Number(m[3]);
      counts[key] = (counts[key] || 0) + 1;
    });

    const output = texts.map(function(text, i) {
      const m = pnParts(text);

      if (!m) return [existing[i][0]];

      const segStart = m[1].length;
      const segEnd = segStart + m[2].length;
      const mainStart = segEnd + 1;               // skip the "-"
      const mainEnd = mainStart + m[3].length;

      const builder = SpreadsheetApp.newRichTextValue().setText(text);

      if (counts[Number(m[3])] > 1) {
        builder.setTextStyle(
          Math.max(segStart, segEnd - 3),
          segEnd,
          dupeStyle
        );
      }

      builder.setTextStyle(mainStart, mainEnd, focusStyle);

      formatted++;
      return [builder.build()];
    });

    range.setRichTextValues(output);
  });

  return formatted;
}

function formatPnCellsMenu() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getDocumentLock();

  try {
    lock.waitLock(10000);

    const count = formatPnCells();
    SpreadsheetApp.flush();

    ui.alert(count + " PN cells formatted.");

  } catch (error) {
    ui.alert("Format failed:\n" + error.message);

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// ================================
// CHANGE HIGHLIGHTS
// ================================

function highlightCell(cell, color) {
  const key = "QS_HIGHLIGHT_" + cell.getA1Notation();

  // Remember original background only once.
  if (props().getProperty(key) === null) {
    props().setProperty(
      key,
      cell.getBackground()
    );
  }

  cell.setBackground(color);
}

function clearChangeHighlights() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getDocumentLock();

  let count = 0;

  try {
    lock.waitLock(10000);

    const sheet = getSheet();
    const properties = props().getProperties();
    const prefix = "QS_HIGHLIGHT_";

    Object.keys(properties).forEach(function(key) {
      if (!key.startsWith(prefix)) return;

      const address = key.substring(prefix.length);

      sheet.getRange(address)
        .setBackground(properties[key]);

      props().deleteProperty(key);
      count++;
    });

    SpreadsheetApp.flush();

  } catch (error) {
    ui.alert(
      "Clear highlights failed:\n" + error.message
    );
    return;

  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }

  ui.alert(count + " cell highlights cleared.");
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
      throw new Error(
        "Remote CSV is empty. Pull cancelled."
      );
    }

    const identical = rowsEquivalent(
      localRows,
      remote.rows
    );

    if (
      !identical &&
      (!savedHash || localHash !== savedHash)
    ) {
      const confirm = ui.alert(
        "Unpublished local changes",
        "Pulling may replace unpublished changes in A:S.\n\n" +
        "Continue?",
        ui.ButtonSet.YES_NO
      );

      if (confirm !== ui.Button.YES) return;
    }

    const lock = LockService.getDocumentLock();
    lock.waitLock(10000);

    let added = 0;
    let modified = 0;
    let removed = 0;
    let formatted = 0;
    let formatError = "";

    try {
      if (fingerprint(readLocalRows()) !== localHash) {
        throw new Error(
          "Local data changed during pull. Try again."
        );
      }

      if (getRemoteData().sha !== remote.sha) {
        throw new Error(
          "GitHub changed during pull. Try again."
        );
      }

      if (identical) {
        saveSyncState(remote.sha, localRows);

      } else {
        const sheet = getSheet();

        const totalRows = Math.max(
          localRows.length,
          remote.rows.length
        );

        if (totalRows > sheet.getMaxRows()) {
          sheet.insertRowsAfter(
            sheet.getMaxRows(),
            totalRows - sheet.getMaxRows()
          );
        }

        for (let r = 0; r < totalRows; r++) {
          for (let c = 0; c < QS.COLS; c++) {

            const oldValue = getCellValue(
              localRows, r, c
            );

            const newValue = getCellValue(
              remote.rows, r, c
            );

            // Never touch unchanged cells.
            if (valuesEqual(
              oldValue, newValue, r, c
            )) {
              continue;
            }

            const cell = sheet.getRange(
              r + 1,
              c + 1
            );

            if (newValue === "") {
              cell.clearContent();

              highlightCell(
                cell,
                QS.COLORS.REMOVED
              );

              removed++;

            } else {
              if (
                isWeightCell(r, c) &&
                isNumeric(newValue)
              ) {
                // Respect existing numeric formatting.
                cell.setValue(Number(newValue));

              } else {
                // Preserve literal text and leading zeros.
                cell.setValue("'" + newValue);
              }

              if (oldValue === "") {
                highlightCell(
                  cell,
                  QS.COLORS.ADDED
                );

                added++;

              } else {
                highlightCell(
                  cell,
                  QS.COLORS.MODIFIED
                );

                modified++;
              }
            }
          }
        }

        SpreadsheetApp.flush();

        const actualRows = readLocalRows();

        // Verify imported data before saving sync state.
        if (!rowsEquivalent(actualRows, remote.rows)) {
          throw new Error(
            "Imported values differ from GitHub CSV.\n" +
            "Inspect Sheets before publishing."
          );
        }

        saveSyncState(remote.sha, actualRows);

        // Formatting only changes fonts, never values, so the sync state
        // above stays valid. A failure here must not fail the pull.
        try {
          formatted = formatPnCells();
        } catch (formatErr) {
          formatError = formatErr.message;
        }
      }

    } finally {
      lock.releaseLock();
    }

    if (identical) {
      ui.alert(
        "Already synchronized. No cells were modified."
      );
      return;
    }

    ui.alert(
      "Pull successful",
      "Added: " + added + " cells\n" +
      "Modified: " + modified + " cells\n" +
      "Removed: " + removed + " cells\n\n" +
      "Unchanged cells were not touched.\n" +
      (formatError
        ? "PN formatting failed: " + formatError
        : "PN formatting applied to " + formatted + " cells."),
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

    if (
      localHash === savedHash ||
      rowsEquivalent(localRows, remote.rows)
    ) {
      saveSyncState(remote.sha, localRows);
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
        throw new Error(
          "Sync state changed. Try again."
        );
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

        // Use last synchronized SHA.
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

      const result = JSON.parse(
        response.getContentText()
      );

      saveSyncState(
        result.content.sha,
        localRows
      );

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
      ui.alert(
        "Not initialized. Pull Latest Data first."
      );
      return;
    }

    const localRows = readLocalRows();
    const remote = getRemoteData();

    const localChanged =
      fingerprint(localRows) !== savedHash;

    const remoteChanged =
      remote.sha !== savedSha;

    let status;
    let message;

    if (rowsEquivalent(localRows, remote.rows)) {
      status = "🟢 Synchronized";
      message =
        "Sheets and GitHub contain equivalent data.";

    } else if (localChanged && remoteChanged) {
      status = "🔴 Conflict";
      message =
        "Both Sheets and GitHub have changed.\n" +
        "Back up local changes before pulling.";

    } else if (localChanged) {
      status = "🟡 Local Changes";
      message =
        "Sheets contains unpublished changes.";

    } else if (remoteChanged) {
      status = "🔵 Remote Changes";
      message =
        "Pull Latest Data to update Sheets.";

    } else {
      status = "🔴 Data Mismatch";
      message =
        "Inspect local and remote data before publishing.";
    }

    ui.alert(
      status,
      message + "\n\nLast sync:\n" +
      props().getProperty("LAST_SYNC_TIME"),
      ui.ButtonSet.OK
    );

  } catch (error) {
    ui.alert(
      "Status check failed:\n" + error.message
    );
  }
    }
