    function updatePlanForLexwareVoucher_(voucherId) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName("Lexware Umsatz Import");
      if (!sheet) throw new Error("❌ Sheet 'Lexware Umsatz Import' nicht gefunden");
      const rows = sheet.getDataRange().getValues().slice(1);
      const entries = [];
      rows.forEach((r, i) => {
        if (String(r[1] || "").trim() !== String(voucherId)) return;
        const type = String(r[2] || "").toLowerCase().trim();
        const date = r[5] ? new Date(r[5]) : null;
        if ((type !== "salesinvoice" && type !== "purchaseinvoice") ||
            !date || isNaN(date.getTime()) || date < new Date(2026, 0, 1)) return;
        const id = String(r[0] || "").trim();
        if (!id) throw new Error(`❌ Lexware Umsatz Import Zeile ${i + 2} hat keine Zeilen_ID`);
        const amount = parseFloat(String(r[14] || "0").replace(",", ".")) || 0;
        entries.push([
          String(r[13] || "") || String(r[7] || ""),
          String(r[17] || "").trim() || "Mietenkonto",
          Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd"),
          Number((type === "salesinvoice" ? Math.abs(amount) : -Math.abs(amount)).toFixed(2)),
          0, 0, 0, `lexware:${encodeURIComponent(id)}`, "LexwareImport", i + 2
        ]);
      });
      const prefix = `lexware:${encodeURIComponent(String(voucherId) + "_")}`;
      updatePlanEntries_(row => row[8] === "LexwareImport" && String(row[7]).indexOf(prefix) === 0, entries);
    }

    function validateLodgifyPlanChange_(current, updated) {
      const oldId = String(current.lodgify_booking_id || "").trim();
      const newId = String(updated.lodgify_booking_id || "").trim();
      if (!newId || /\s/.test(newId)) throw new Error("Lodgify-Buchungs-ID fehlt oder ist ungültig");
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Import");
      if (!sheet) throw new Error("❌ Sheet 'Import' nicht gefunden");
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss.getSheetByName("AlleBuchungenPlan") || !ss.getSheetByName("Kontostartwerte") ||
          !ss.getSheetByName("Import_Konto_Zuordnung")) {
        throw new Error("❌ Plan oder benötigtes Zuordnungsblatt nicht gefunden");
      }
      const item = {
        id: newId, guestName: updated.guest_name, checkIn: updated.checkin,
        bookingDate: updated.date, total: updated.gross_amount,
        channel: updated.channel, status: updated.status
      };
      const mapped = isConfirmedBooking_(item, true) ? mapLodgifyItemToImportRowDetailed_(item) : null;
      if (mapped && !mapped.row) {
        throw new Error("Lodgify-Buchung hat kein gültiges Datum");
      }
      if (newId !== oldId && sheet.getDataRange().getValues().slice(1).some(row =>
        lodgifyPlanBookingId_(row[4]) === newId
      )) throw new Error("Lodgify-Buchungs-ID ist bereits im Import vorhanden: " + newId);
      if (!mapped) return null;
      const date = new Date(mapped.row[3]);
      const key = buildDateTextKey(date, mapped.row[4]);
      let account = "";
      ss.getSheetByName("Import_Konto_Zuordnung").getDataRange().getValues().slice(1).forEach(row => {
        const assignmentDate = new Date(row[0]);
        if (row[0] && row[1] && row[2] && !isNaN(assignmentDate.getTime()) &&
            buildDateTextKey(assignmentDate, row[1]) === key) account = row[2];
      });
      if (!account) {
        const helpers = planDauerbelegeHelpers_();
        const recurring = helpers.findePassendesDauerbeleg(
          { Datum: date, Buchungstext: mapped.row[4] }, helpers.loadLexwareDauerbelege()
        );
        account = recurring ? recurring.Buchungskonto : "Mietenkonto";
      }
      return account;
    }

    function lodgifyPlanBookingId_(text) {
      const value = String(text || "").trim();
      return /^Lodgify\s/.test(value) ? value.split(/\s+/).pop() : "";
    }

    function updatePlanForLodgifyBooking_(current, updated, account) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName("Import");
      const oldId = String(current.lodgify_booking_id || "").trim();
      const item = {
        id: String(updated.lodgify_booking_id || "").trim(),
        guestName: updated.guest_name,
        checkIn: updated.checkin,
        bookingDate: updated.date,
        total: updated.gross_amount,
        channel: updated.channel,
        status: updated.status
      };
      const included = isConfirmedBooking_(item, true);
      const mapped = included ? mapLodgifyItemToImportRowDetailed_(item) : null;
      if (included && !mapped.row) throw new Error("Lodgify-Buchung hat kein gültiges Datum");
      const rows = sheet.getDataRange().getValues();
      const matching = [];
      rows.slice(1).forEach((row, i) => {
        if (lodgifyPlanBookingId_(row[4]) === oldId) {
          matching.push(i + 2);
        }
      });
      let sourceRow = matching.length ? matching[0] : sheet.getLastRow() + 1;
      matching.slice(included ? 1 : 0).reverse().forEach(row => sheet.deleteRow(row));
      const entries = [];
      if (included) {
        sheet.getRange(sourceRow, 1, 1, mapped.row.length).setValues([mapped.row]);
        const importRow = sheet.getRange(sourceRow, 1, 1, mapped.row.length).getValues()[0];
        const digest = Utilities.base64EncodeWebSafe(
          Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(importRow.slice(0, 11)))
        );
        const date = new Date(importRow[3]);
        entries.push([
          importRow[4], account, Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd"),
          Number(Number(importRow[10] || 0).toFixed(2)), 0, 0, 0,
          `import:${digest}:1`, "Import", sourceRow
        ]);
      }
      updatePlanEntries_(row =>
        row[8] === "Import" && lodgifyPlanBookingId_(row[0]) === oldId, entries);
    }

    function updatePlanEntries_(matches, entries) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName("AlleBuchungenPlan");
      const startSheet = ss.getSheetByName("Kontostartwerte");
      if (!sheet || !startSheet) throw new Error("❌ AlleBuchungenPlan oder Kontostartwerte nicht gefunden");
      const data = sheet.getDataRange().getValues();
      if (!data.length || data[0][7] !== "ID" || data[0][8] !== "Quelle") {
        throw new Error("❌ Ungültiger AlleBuchungenPlan: ID oder Quelle fehlt");
      }
      const oldRows = data.slice(1);
      const rows = [];
      let inserted = false;
      oldRows.forEach(row => {
        if (matches(row)) {
          if (!inserted) rows.push(...entries);
          inserted = true;
        } else {
          rows.push(row.slice());
        }
      });
      if (!inserted) rows.push(...entries);
      rows.forEach(row => {
        const date = new Date(row[2]);
        if (isNaN(date.getTime())) throw new Error("❌ Ungültiges Datum in AlleBuchungenPlan: " + row[2]);
      });
      rows.sort((a, b) => new Date(a[2]) - new Date(b[2]));
      const balances = {};
      startSheet.getDataRange().getValues().slice(1).forEach(row => {
        balances[row[0]] = parseFloat(row[1]);
      });
      const monthStart = {};
      let month = null;
      const number = value => {
        const n = Number(value);
        return isNaN(n) ? 0 : Number(n.toFixed(2));
      };
      rows.forEach(row => {
        const date = new Date(row[2]);
        const rowMonth = `${date.getFullYear()}-${date.getMonth()}`;
        if (rowMonth !== month) {
          month = rowMonth;
          for (const account in balances) monthStart[account] = balances[account];
        }
        const account = row[1];
        balances[account] = (balances[account] || 0) + Number(row[3]);
        row[4] = number(balances[account]);
        row[5] = number(monthStart[account]);
        row[6] = number(balances[account]);
      });
      rows.forEach((row, i) => {
        const previous = oldRows[i];
        if (!previous || row.some((value, col) => String(value) !== String(previous[col]))) {
          sheet.getRange(i + 2, 1, 1, 10).setValues([row.slice(0, 10)]);
        }
      });
      if (oldRows.length > rows.length) {
        sheet.getRange(rows.length + 2, 1, oldRows.length - rows.length, 10).clearContents();
      }
    }
function planDauerbelegeHelpers_() {
  function parseDateOrNull(value, fieldName) {
    if (!value) return null;
    const date = new Date(value);
    if (isNaN(date.getTime())) {
      throw new Error(`❌ Ungültiges Datum in Feld '${fieldName}': ${value}`);
    }
    return date;
  }

  function recurringIntervalMonths(interval) {
    const normalized = String(interval || "").toUpperCase();
    if (normalized === "MONTHLY") return 1;
    if (normalized === "QUARTERLY") return 3;
    if (normalized === "SEMIANNUALLY" || normalized === "HALF_YEARLY") return 6;
    if (normalized === "YEARLY" || normalized === "ANNUALLY") return 12;
    throw new Error(`❌ Nicht unterstütztes Dauerbeleg-Intervall: ${interval}`);
  }

  function resolveRecurringAccount(vendorNumber, category, kontoZuordnung) {
    const vendor = String(vendorNumber || "").trim();
    const categoryKey = String(category || "").trim().toLowerCase();
    if (vendor && categoryKey && kontoZuordnung.composite[vendor + "|" + categoryKey]) {
      return kontoZuordnung.composite[vendor + "|" + categoryKey];
    }
    if (vendor && kontoZuordnung.vendorOnly[vendor]) {
      return kontoZuordnung.vendorOnly[vendor];
    }
    if (categoryKey && kontoZuordnung.category[categoryKey]) {
      return kontoZuordnung.category[categoryKey];
    }
    return "Mietenkonto";
  }

  function findePassendesDauerbeleg(importBuchung, dauerbelege) {
    const kandidaten = dauerbelege.filter(dauerbeleg => {
      if (dauerbeleg.BuchungstextAbgleich !== importBuchung.Buchungstext) return false;
      if (dauerbeleg.Startdatum && importBuchung.Datum < dauerbeleg.Startdatum) return false;
      if (dauerbeleg.Enddatum && importBuchung.Datum > dauerbeleg.Enddatum) return false;

      const diffMonate =
        (importBuchung.Datum.getFullYear() - dauerbeleg.Startdatum.getFullYear()) * 12 +
        (importBuchung.Datum.getMonth() - dauerbeleg.Startdatum.getMonth());
      if (diffMonate < 0 || diffMonate % dauerbeleg.IntervallMonate !== 0) return false;

      const erwartetesDatum = new Date(dauerbeleg.Startdatum);
      erwartetesDatum.setMonth(
        dauerbeleg.Startdatum.getMonth() + diffMonate
      );
      const diffTage = Math.abs(
        (importBuchung.Datum - erwartetesDatum) / (1000 * 60 * 60 * 24)
      );
      return diffTage <= 3;
    });

    kandidaten.sort((a, b) => b.Startdatum - a.Startdatum);
    return kandidaten[0] || null;
  }

  function loadLexwareDauerbelege() {
    const kontoZuordnung = buildKontoZuordnungIndex_();
    const contactIdToVendorNumber = buildContactIdToVendorNumberIndex_();
    const dauerbelege = [];
    const pageSize = 100;
    let page = 0;
    let totalPages = 1;

    do {
      const result = lexwareGetRecurringTemplates_(page, pageSize);
      const body = result.body;
      if (!body || !Array.isArray(body.content)) {
        throw new Error(
          `❌ Unerwartete Antwort von Lexware-Dauerbelegen auf Seite ${page}: ${JSON.stringify(body)}`
        );
      }

      totalPages = body.totalPages !== undefined
        ? body.totalPages
        : (body.page && body.page.totalPages !== undefined ? body.page.totalPages : 1);

      body.content.forEach(templateSummary => {
        const templateId = String(templateSummary.id || "").trim();
        if (!templateId) return;

        const detail = lexwareGetRecurringTemplateDetail_(templateId).body || {};
        if (detail.archived) return;

        const settings = detail.recurringTemplateSettings || templateSummary.recurringTemplateSettings || {};
        const status = String(settings.executionStatus || "").toUpperCase();
        if (status === "PAUSED" || status === "INACTIVE" || status === "ARCHIVED") return;

        const startDate = parseDateOrNull(settings.startDate, `Dauerbeleg ${templateId}.startDate`);
        if (!startDate) {
          throw new Error(`❌ Dauerbeleg '${templateId}' hat kein Startdatum`);
        }
        const endDate = parseDateOrNull(settings.endDate, `Dauerbeleg ${templateId}.endDate`);
        const intervalMonths = recurringIntervalMonths(settings.executionInterval);
        const address = detail.address || templateSummary.address || {};
        const vendorNumber = address.contactId
          ? contactIdToVendorNumber[String(address.contactId).trim()] || ""
          : "";
        const lineItems = Array.isArray(detail.lineItems) && detail.lineItems.length
          ? detail.lineItems
          : [{
              name: detail.title || templateSummary.title || address.name || "Dauerbeleg",
              lineItemAmount: detail.totalPrice && detail.totalPrice.totalGrossAmount
            }];

        lineItems.forEach((item, index) => {
          const category = String(item.name || item.description || detail.title || address.name || "Dauerbeleg").trim();
          const amount = Number(
            item.lineItemAmount !== undefined
              ? item.lineItemAmount
              : (item.unitPrice && item.unitPrice.grossAmount !== undefined
                ? Number(item.unitPrice.grossAmount) * Number(item.quantity || 1)
                : 0)
          );
          if (!isFinite(amount) || amount === 0) {
            throw new Error(
              `❌ Dauerbeleg '${templateId}', Position ${index + 1} hat keinen gültigen Betrag`
            );
          }

          dauerbelege.push({
            ID: `${encodeURIComponent(templateId)}:${index + 1}`,
            Kostenart: category,
            BuchungstextAbgleich: category,
            Betrag: -Math.abs(Number(amount.toFixed(2))),
            Startdatum: startDate,
            Enddatum: endDate,
            IntervallMonate: intervalMonths,
            Buchungskonto: resolveRecurringAccount(vendorNumber, category, kontoZuordnung)
          });
        });
      });

      page++;
    } while (page < totalPages);

    Logger.log(`📌 Lexware-Dauerbelege geladen: ${dauerbelege.length} Position(en)`);
    return dauerbelege;
  }

  return { loadLexwareDauerbelege, findePassendesDauerbeleg };
}

function generateAlleBuchungenPlan() {
  function requireSheet(ss, name) {
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      throw new Error(`❌ Sheet '${name}' nicht gefunden`);
    }
    return sheet;
  }

  function ensureDate(value, fieldName) {
    const d = new Date(value);
    if (isNaN(d.getTime())) {
      throw new Error(`❌ Ungültiges Datum in Feld '${fieldName}': ${value}`);
    }
    return d;
  }

  function num(v) {
    const n = Number(v);
    return isNaN(n) ? 0 : Number(n.toFixed(2));
  }

  function loadRowsWithPlanIds(sheet) {
    const data = sheet.getDataRange().getValues();
    let idColumn = data[0].indexOf("Plan_ID");
    if (idColumn < 0) {
      idColumn = data[0].length;
      sheet.getRange(1, idColumn + 1).setValue("Plan_ID");
    }

    const seen = new Set();
    const ids = data.slice(1).map(row => {
      let id = String(row[idColumn] || "").trim();
      if (!id || seen.has(id)) id = Utilities.getUuid();
      seen.add(id);
      return [id];
    });
    if (ids.length) sheet.getRange(2, idColumn + 1, ids.length, 1).setValues(ids);
    return data.slice(1).map((row, i) => ({ row, id: ids[i][0], rowNumber: i + 2 }));
  }

  const { loadLexwareDauerbelege, findePassendesDauerbeleg } = planDauerbelegeHelpers_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error("❌ Kein aktives Spreadsheet verfügbar");
  }

  // Sheets
  const sheetImport = requireSheet(ss, "Import");
  const sheetImportZuordnung = requireSheet(ss, "Import_Konto_Zuordnung");
  const sheetManuelle = requireSheet(ss, "Manuelle_Buchungen");
  const sheetKontostart = requireSheet(ss, "Kontostartwerte");
  const sheetUmbuchungen = requireSheet(ss, "Umbuchungen");
  const sheetOutput = requireSheet(ss, "AlleBuchungenPlan");

  // -------------------------------
  // 1️⃣ Lexware-Dauerbelege laden
  const dauerbelege = loadLexwareDauerbelege();

  // -------------------------------
  // 2️⃣ Import-Zuordnungen
  const importZuordnungData = sheetImportZuordnung.getDataRange().getValues().slice(1);
  const importZuordnung = {};
  importZuordnungData.forEach(r => {
    if (!r[0] || !r[1] || !r[2]) return;
    const importZuordnungsDatum = new Date(r[0]);
    if (isNaN(importZuordnungsDatum.getTime())) return;
    const key = buildDateTextKey(importZuordnungsDatum, r[1]);
    importZuordnung[key] = r[2];
    Logger.log(`🔧 Importzuordnung geladen: ${key} → ${r[2]}`);
  });

  // -------------------------------
  // 3️⃣ Kontostartwerte
  const kontostartData = sheetKontostart.getDataRange().getValues().slice(1);
  const kontenStand = {};
  kontostartData.forEach(r => {
    kontenStand[r[0]] = parseFloat(r[1]);
    Logger.log(`💰 Kontostartwert: ${r[0]} = ${r[1]}`);
  });

  // -------------------------------
  // 4️⃣ Manuelle Buchungen
  const manuelleData = loadRowsWithPlanIds(sheetManuelle);
  const manuelleBuchungen = manuelleData.map(({ row: r, id, rowNumber }) => ({
    ID: `manual:${id}`,
    Quellzeile: rowNumber,
    Kostenart: r[0],
    Buchungstext: r[1],
    Buchungskonto: r[2],
    Datum: new Date(r[3]),
    Betrag: parseFloat(r[4])
  }));
  Logger.log(`📥 Manuelle Buchungen geladen: ${manuelleBuchungen.length}`);

  // -------------------------------
  // 5️⃣ Import Buchungen (KORRIGIERT & STABIL)
  const importData = sheetImport.getDataRange().getValues().slice(1);
  const importIdCounts = {};

  const importBuchungen = importData.map((r, i) => {
    const buchungstext = r[4];
    const datum = ensureDate(r[3], `Import.Datum Zeile ${i + 2}`);

    const soll = Number(r[9]);   // Soll (Ausgabe)
    const haben = Number(r[10]); // Haben (Einnahme)

    let betrag = 0;

    if (soll && soll !== 0) {
      betrag = -Math.abs(soll);
    } else if (haben && haben !== 0) {
      betrag = Math.abs(haben);
    }

    betrag = Number(betrag.toFixed(2));

    Logger.log(
      `📥 Import ${i + 2}: "${buchungstext}", Soll=${soll}, Haben=${haben}, Betrag=${betrag}`
    );

    // Der Import wird neu aufgebaut; identische Zeilen erhalten laufende Nummern.
    const digest = Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(r.slice(0, 11)))
    );
    importIdCounts[digest] = (importIdCounts[digest] || 0) + 1;
    return {
      ID: `import:${digest}:${importIdCounts[digest]}`,
      Quellzeile: i + 2,
      Buchungstext: buchungstext,
      Datum: datum,
      Betrag: betrag
    };
  });

  // -------------------------------
  // 5b️⃣ Lexware Umsatz Import (ab 2026) – eine Zeile pro Position mit vorberechnetem Konto
  const START_2026 = new Date(2026, 0, 1);
  let lexwareUmsaetze = [];

  const sheetLexwareUmsaetze = ss.getSheetByName("Lexware Umsatz Import");
  if (sheetLexwareUmsaetze) {
    const lexwareUmsaetzeData = sheetLexwareUmsaetze.getDataRange().getValues().slice(1);
    lexwareUmsaetzeData.forEach((r, i) => {
      // Spalten (0-basiert): A=Zeilen_ID, B=Beleg_ID, C=Belegtyp, D=Status,
      //   E=Belegnummer, F=Belegdatum, G=Fälligkeitsdatum, H=Kontakt,
      //   I=Lieferantennummer, J=Gesamtbetrag, K=Währung, L=Bemerkung, M=Position,
      //   N=Pos_Kategorie, O=Pos_Betrag_Brutto, P=Pos_MwSt_Satz,
      //   Q=Pos_MwSt_Betrag, R=Konto
      const belegtyp = String(r[2] || "").toLowerCase().trim();
      if (belegtyp !== "salesinvoice" && belegtyp !== "purchaseinvoice") return;

      const rawDatum = r[5];
      if (!rawDatum) return;
      const belegdatum = new Date(rawDatum);
      if (isNaN(belegdatum.getTime()) || belegdatum < START_2026) return;

      const kontakt   = String(r[7]  || "");
      const kategorie = String(r[13] || "");
      const posBetragStr = String(r[14] || "0").replace(",", ".");
      const posBetrag = parseFloat(posBetragStr) || 0;
      const konto = String(r[17] || "").trim() || "Mietenkonto";
      const zeilenId = String(r[0] || "").trim();
      if (!zeilenId) throw new Error(`❌ Lexware Umsatz Import Zeile ${i + 2} hat keine Zeilen_ID`);

      const kostenart = kategorie || kontakt;
      const betrag = belegtyp === "salesinvoice"
        ? Math.abs(posBetrag)
        : -Math.abs(posBetrag);

      lexwareUmsaetze.push({
        ID:            `lexware:${encodeURIComponent(zeilenId)}`,
        Quellzeile:    i + 2,
        Buchungstext:  kostenart,
        Datum:         belegdatum,
        Betrag:        Number(betrag.toFixed(2)),
        Buchungskonto: konto
      });

      Logger.log(
        `📦 Lexware Umsatz Import ${i + 2}: "${kostenart}", Typ=${belegtyp}, Betrag=${betrag}, Konto=${konto}`
      );
    });
    Logger.log(
      `📌 Lexware Umsatz Import geladen: ${lexwareUmsaetze.length}`
    );
  }

  // -------------------------------
  // 6️⃣ Umbuchungen
  const umbData = loadRowsWithPlanIds(sheetUmbuchungen);
  const umbuchungen = umbData.map(({ row: r, id, rowNumber }) => ({
    ID: `transfer:${id}`,
    Quellzeile: rowNumber,
    Datum: new Date(r[0]),
    Von: r[1],
    Nach: r[2],
    Betrag: parseFloat(r[3]),
    Text: r[4]
  }));
  Logger.log(`🔄 Umbuchungen geladen: ${umbuchungen.length}`);

  // -------------------------------
  // 7️⃣ Alle Buchungen zusammenbauen
  let alleBuchungen = [];

  // 7a️⃣ Import Buchungen verarbeiten
  importBuchungen.forEach(imp => {
    const buchungstextLower = String(imp.Buchungstext || "").toLowerCase();
    if (buchungstextLower.includes("saldovortrag")) {
      Logger.log(`❌ Fiktiver Saldovortrag ignoriert: ${imp.Buchungstext}`);
      return;
    }

    let konto = "Mietenkonto";

    // Dauerbeleg-Zuordnung als Ersatz für die frühere Fixkosten-Zuordnung.
    const dauerbeleg = findePassendesDauerbeleg(imp, dauerbelege);
    if (dauerbeleg) {
      konto = dauerbeleg.Buchungskonto;
      Logger.log(
        `🔁 Import → Dauerbeleg-Zuordnung: '${imp.Buchungstext}' → ${konto}`
      );
    }

    // Exakte Import-Zuordnung überschreibt den Dauerbeleg-Fallback.
    const key = buildDateTextKey(imp.Datum, imp.Buchungstext);
    if (importZuordnung[key]) {
      konto = importZuordnung[key];
      Logger.log(
        `📝 Exakte Import-Zuordnung überschreibt: '${imp.Buchungstext}' → ${konto}`
      );
    }

    alleBuchungen.push({
      ID: imp.ID,
      Quellzeile: imp.Quellzeile,
      Kostenart: imp.Buchungstext,
      Buchungskonto: konto,
      Datum: imp.Datum,
      Betrag: Number(imp.Betrag.toFixed(2)),
      Quelle: "Import"
    });
    Logger.log(`✅ Import-Buchung: ${imp.Buchungstext} ${imp.Betrag} → ${konto}`);
  });

  // 7b️⃣ Manuelle Buchungen hinzufügen
  manuelleBuchungen.forEach(m => {
    alleBuchungen.push({
      ID: m.ID,
      Quellzeile: m.Quellzeile,
      Kostenart: m.Kostenart,
      Buchungskonto: m.Buchungskonto,
      Datum: m.Datum,
      Betrag: Number(m.Betrag.toFixed(2)),
      Quelle: "Manuell"
    });
    Logger.log(`➕ Manuelle Buchung: ${m.Kostenart} ${m.Betrag} → ${m.Buchungskonto}`);
  });

  // 7c️⃣ Lexware Umsatz Import Buchungen (ab 2026) – Konto ist bereits vorberechnet
  lexwareUmsaetze.forEach(lx => {
    alleBuchungen.push({
      ID: lx.ID,
      Quellzeile: lx.Quellzeile,
      Kostenart: lx.Buchungstext,
      Buchungskonto: lx.Buchungskonto,
      Datum: lx.Datum,
      Betrag: lx.Betrag,
      Quelle: "LexwareImport"
    });
    Logger.log(`✅ Lexware-Buchung: ${lx.Buchungstext} ${lx.Betrag} → ${lx.Buchungskonto}`);
  });

  // 7d️⃣ Lexware-Dauerbelege forecasten
  const today = new Date();
  const forecastEnd = new Date(today.getFullYear() + 2, today.getMonth(), today.getDate());
  dauerbelege.forEach(dauerbeleg => {
    let d = new Date(dauerbeleg.Startdatum);
    while (d <= forecastEnd && (!dauerbeleg.Enddatum || d <= dauerbeleg.Enddatum)) {
      // Prüfen, ob schon ein Import existiert ±3 Tage
      let matchImport = alleBuchungen.find(a =>
        a.Kostenart === dauerbeleg.BuchungstextAbgleich &&
        Math.abs((a.Datum - d) / (1000 * 60 * 60 * 24)) <= 3
      );
      if (!matchImport) {
        alleBuchungen.push({
          ID: `recurring:${dauerbeleg.ID}:${Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd")}`,
          Quellzeile: dauerbeleg.ID, // Lexware-Template-ID und Positionsnummer
          Kostenart: dauerbeleg.Kostenart,
          Buchungskonto: dauerbeleg.Buchungskonto,
          Datum: new Date(d),
          Betrag: dauerbeleg.Betrag,
          Quelle: "LexwareDauerbeleg"
        });
        Logger.log(`📅 Dauerbeleg hinzugefügt: ${dauerbeleg.Kostenart} ${dauerbeleg.Betrag} → ${dauerbeleg.Buchungskonto} am ${Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd")}`);
      }

      // Intervall erhöhen
      d.setMonth(d.getMonth() + dauerbeleg.IntervallMonate);
    }
  });

  // 7e️⃣ Umbuchungen einfügen
  umbuchungen.forEach(u => {
    alleBuchungen.push({
      ID: `${u.ID}:von`,
      Quellzeile: u.Quellzeile,
      Kostenart: u.Text,
      Buchungskonto: u.Von,
      Datum: u.Datum,
      Betrag: -Number(u.Betrag.toFixed(2)),
      Quelle: "Umbuchung"
    });
    alleBuchungen.push({
      ID: `${u.ID}:nach`,
      Quellzeile: u.Quellzeile,
      Kostenart: u.Text,
      Buchungskonto: u.Nach,
      Datum: u.Datum,
      Betrag: Number(u.Betrag.toFixed(2)),
      Quelle: "Umbuchung"
    });
    Logger.log(`🔄 Umbuchung: ${u.Betrag} von ${u.Von} → ${u.Nach} am ${Utilities.formatDate(u.Datum, Session.getScriptTimeZone(), "yyyy-MM-dd")}`);
  });

  // -------------------------------
  // 8️⃣ Sortieren nach Datum
  alleBuchungen.sort((a, b) => a.Datum - b.Datum);

  // -------------------------------
  // 9️⃣ Kumuliert, Monatsstartwert, Monatsendwert berechnen
  const kontenKumuliert = { ...kontenStand };
  const kontenMonatStart = {};
  let currentMonth = null;
  const outputRows = [];
  const ids = new Set();

  alleBuchungen.forEach(b => {
    if (ids.has(b.ID)) throw new Error(`❌ Doppelte Plan-ID: ${b.ID}`);
    ids.add(b.ID);
    let m = `${b.Datum.getFullYear()}-${b.Datum.getMonth()}`;
    if (currentMonth !== m) {
      currentMonth = m;
      for (const k in kontenKumuliert) kontenMonatStart[k] = kontenKumuliert[k];
      Logger.log(`📆 Neuer Monat: ${m}, Monatsstartwerte: ${JSON.stringify(kontenMonatStart)}`);
    }

    kontenKumuliert[b.Buchungskonto] = (kontenKumuliert[b.Buchungskonto] || 0) + b.Betrag;

    outputRows.push([
      b.Kostenart,
      b.Buchungskonto,
      Utilities.formatDate(b.Datum, Session.getScriptTimeZone(), "yyyy-MM-dd"),
      num(b.Betrag),
      num(kontenKumuliert[b.Buchungskonto]),
      num(kontenMonatStart[b.Buchungskonto]),
      num(kontenKumuliert[b.Buchungskonto]),
      b.ID,
      b.Quelle,
      b.Quellzeile
    ]);

    Logger.log(`✅ Buchung geschrieben: ${b.Kostenart}, ${b.Buchungskonto}, ${b.Betrag}, Quelle: ${b.Quelle}`);
  });

  sheetOutput.clearContents();
  sheetOutput.appendRow(["Kostenart", "Buchungskonto", "Datum", "Betrag", "Kumuliert", "Monatsstartwert", "Monatsendwert", "ID", "Quelle", "Quellzeile"]);
  if (outputRows.length > 0) {
    sheetOutput
      .getRange(2, 1, outputRows.length, outputRows[0].length)
      .setValues(outputRows);
  }

  Logger.log("🎉 Alle Buchungen generiert!");
}
