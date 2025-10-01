/*
 * @OnlyCurrentDoc
 * @version 12.0.0 - Wersja ostateczna, kompletna i stabilna.
 */

// === Stałe Globalne ===
const SHEET_NAMES = {
  SETTINGS: "USTAWIENIA",
  VACATIONS: "URLOPY",
  SUMMARY: "PODSUMOWANIE",
  HISTORY_NORMAL: "HISTORIA",
  HISTORY_INDIVIDUAL: "HISTORIA INDYWIDUALNE",
  FOR_SOMEONE: "DLA KOGOŚ",
  TARGETS: ["POLSKA", "ZAGRANICA", "IMPORT"],
  SALES: "SPRZEDAŻ" // NOWA LINIA

};

const EMAIL_RECIPIENTS = "pawel.nowak@mikran.com"; // Można dodać więcej adresów po przecinku
const SETTINGS_COLS = { SUPPLIER: "DOSTAWCY", LOCATION: "LOKALIZACJA", PICKUP: "ODBIÓR", NOTES: "SPOSÓB", MAILS: "MAILE / STRONY", EXTRA: "DODATKOWE", STOCK: "ZAPAS", INTERVAL: "INTERWAL", STATS: "STATYSTYKI" }; // Dodano STATS
const COL_SETTINGS = { SUPPLIER: -1, LOCATION: -1, PICKUP: -1, NOTES: -1, MAILS: -1, EXTRA: -1, INTERVAL: -1, STOCK: -1, STATS: -1 }; // Dodano STATS
const COL_TARGET = { SUPPLIER: 0, PICKUP_MIKRAN: 1, PICKUP_PALLET: 2, NOTES: 3, EXTRA: 4, ORDER_DATE: 5, NEXT_DATE: 6, SHIFT_DATE: 7, STOCK: 8, VACATION_NOTE: 9 };
const COL_VACATIONS = { SUPPLIER: 0, START_DATE: 1, END_DATE: 2, LAST_ORDER_DATE: 3, STATUS: 4 };
const COL_SUMMARY = {
    LEFT_CHECKBOX: 0, LEFT_SUPPLIER: 1, LEFT_NOTES: 2, LEFT_SHIFT: 3, LEFT_STATUS: 4,
    RIGHT_CHECKBOX: 6, RIGHT_SUPPLIER: 7, RIGHT_NOTES: 8, RIGHT_SHIFT: 9, RIGHT_STATUS: 10,
    HELPER_ID: 12
};
const COL_HISTORY_NORMAL = { ACTION_DATE: 0, USER: 1, SUPPLIER: 2, ACTION: 3, NEXT_DATE: 4 };
const COL_HISTORY_INDIVIDUAL = {
    ACTION_DATE: 0, USER: 1, ORDER_TYPE: 2, SUPPLIER: 3, SYMBOL: 4,
    PRODUCTS: 5, QUANTITY: 6, FOR_WHOM: 7, STATUS: 8, DELIVERY_DATE: 9, ID: 10
};
const COL_FOR_SOMEONE = { DATE: 0, SUPPLIER: 1, SYMBOL: 2, PRODUCTS: 3, QUANTITY: 4, PERSON: 5, STATUS: 6, DELIVERED: 7, ID: 8 };
const COLORS = {
  EXPIRED: "#f5f5f5", TODAY: "#ffebee", TOMORROW: "#fffde7", THIS_WEEK: "#e3f2fd",
  FOR_SOMEONE: "#e8f5e9", FOR_SOMEONE_TEXT: "#1e8e3e",
  vacationWarning: "#fff3e0",
  HISTORY_NEW: "#fafafa", HISTORY_MAIN: "#e8f5e9", HISTORY_SIDE: "#e3f2fd",
  HISTORY_SHIFT: "#fff8e1", HISTORY_COMPLETED: "#f5f5f5", HISTORY_CANCELLED: "#eeeeee"
};

let scriptCache = { ss: null, settingsData: null, settingsDict: null, summaryColors: null, vacations: null, user: null };

// === Funkcje Główne (Menu i Triggery) ===

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // SPRAWDZENIE STATUSU SYSTEMU
  const systemStatus = getSystemStatus();
  const statusIcon = systemStatus.isHealthy ? "✅" : "⚠️";
  
  ui.createMenu(`${statusIcon} Narzędzia Zamówień`)
    .addItem('🔄 Synchronizuj Dane (USTAWIENIA → Arkusze)', 'confirmAndRunSyncData')
    .addItem('📊 Aktualizuj PODSUMOWANIE', 'updatePodsumowanieWithToast')
    .addSeparator()
    .addItem('⚡ Przetwórz zaznaczone zamówienia', 'processSelectedOrders')
    .addItem('📊 Dashboard & Status', 'showDashboard')
    .addSeparator()
    .addItem('👥 Dodaj zamówienie dla kogoś', 'showOrderForSomeoneDialog')
    .addItem('📦 Przetwórz dostarczone zamówienia', 'processDeliveredOrdersOnSchedule')
    .addItem('ℹ️ Pokaż dane dostawcy', 'showSupplierDetails')
    .addSeparator()
    .addItem('📈 Przelicz wszystkie statystyki dostaw', 'recalculateAllSupplierStats')
    .addItem('🏖️ Instrukcja - System Urlopowy', 'showVacationGuide')
    .addSeparator()
    .addItem('📧 Wyślij testowy raport tygodniowy', 'sendWeeklySummaryEmail')
    .addItem('📱 Wyślij status do sprzedawców', 'sendDailyStatusToSales')
    .addSeparator()
    .addItem('🔧 Ustawienia systemu', 'showSystemSettings')
    .addItem('📋 Status systemu', 'showSystemStatus')
    .addSeparator()
    .addToUi();
    
  setupFilters();
  resetScriptCache();
}


function setupFilters() {
    const ss = getActiveSs();
    const historyNormalSheet = ss.getSheetByName(SHEET_NAMES.HISTORY_NORMAL);
    if (historyNormalSheet && historyNormalSheet.getLastRow() > 1 && !historyNormalSheet.getFilter()) {
        historyNormalSheet.getRange("A1:E1").createFilter();
    }
    const historyIndividualSheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
     if (historyIndividualSheet && historyIndividualSheet.getLastRow() > 1 && !historyIndividualSheet.getFilter()) {
        historyIndividualSheet.getRange("A1:J1").createFilter();
    }
}

function onEdit(e) {
  if (!e || !e.range || !e.source) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const rowIndex = e.range.getRow();
  const colIndex = e.range.getColumn();

  if (SHEET_NAMES.TARGETS.includes(sheetName) && rowIndex >= 2) {
    if (colIndex === COL_TARGET.ORDER_DATE + 1 || colIndex === COL_TARGET.SHIFT_DATE + 1) {
      const cell = e.range;
      const dateValue = fromSerialToJSDate(cell.getValue());
      
      // POPRAWKA: Skrypt teraz tylko wstawia poprawną wartość daty.
      // Usunęliśmy polecenie .setNumberFormat(), aby uniknąć błędu.
      if (dateValue) {
        cell.setValue(dateValue);
      } else {
        cell.clearContent();
      }
      
      SpreadsheetApp.flush();
      recalcAndColorRow(sheet, rowIndex);
      updatePodsumowanie();
    }
    return;
  }

  if (sheetName === SHEET_NAMES.SUMMARY && rowIndex >= 3) {
    handleSummaryEdit(e);
  }
  
  // TRIGGER: Automatyczne przetwarzanie dostaw w arkuszu "DLA KOGOŚ"
  if (sheetName === SHEET_NAMES.FOR_SOMEONE && rowIndex >= 2) {
    const colIndex = e.range.getColumn();
    // COL_FOR_SOMEONE.DELIVERED = 7 (0-based), więc kolumna to 8 (1-based)
    if (colIndex === COL_FOR_SOMEONE.DELIVERED + 1) {
      // Sprawdź czy checkbox został zaznaczony
      if (e.value === true) {
        // Pokaż komunikat - przetwarzanie będzie przez regułę
        showSmartToast("⏰ Zaznaczono dostawę!\n📧 Zostanie przetworzona przez regułę co 15 minut\n🔄 Zaznacz więcej pozycji aby dodać je do zbiorczego maila", "info", 8);
      }
    }
  }
}


function handleSummaryEdit(e, isBulk = false) {
    const { range, value, oldValue } = e;
    if (value === oldValue || !value || value === "-") return;

    const sheet = range.getSheet();
    const rowIndex = range.getRow();
    const colIndex = range.getColumn();
    const ss = getActiveSs();
    const ui = SpreadsheetApp.getUi();
    
    const isLeftTable = colIndex <= COL_SUMMARY.LEFT_STATUS + 1;
    const shiftCol = isLeftTable ? COL_SUMMARY.LEFT_SHIFT + 1 : COL_SUMMARY.RIGHT_SHIFT + 1;
    const statusCol = isLeftTable ? COL_SUMMARY.LEFT_STATUS + 1 : COL_SUMMARY.RIGHT_STATUS + 1;
    const supplierCol = isLeftTable ? COL_SUMMARY.LEFT_SUPPLIER + 1 : COL_SUMMARY.RIGHT_SUPPLIER + 1;

    const supplierNameWithFlag = sheet.getRange(rowIndex, supplierCol).getValue();
    const supplier = supplierNameWithFlag.replace(/🇵🇱 |🇪🇺 |🌐 |🌍 |🚢 /g, '').trim();
    if (!supplier) return;

    // Ta część kodu pozostaje bez zmian, bo działała poprawnie.
    if (colIndex === shiftCol) {
        range.setValue(oldValue);
        const targetInfo = findSupplierRow(supplier, ss);
        if (!targetInfo) { ui.alert(`Dostawca "${supplier}" nie został znaleziony.`); return; }
        let newShiftDate, logActionText = "";
        if (value === "Ustaw datę ręcznie...") {
            const response = ui.prompt("Ustawianie daty przesunięcia", `Wprowadź nową datę dla "${supplier}" w formacie RRRR-MM-DD:`, ui.ButtonSet.OK_CANCEL);
            if (response.getSelectedButton() == ui.Button.OK) {
                const dateText = response.getResponseText();
                const parsedDate = new Date(dateText);
                if (!isNaN(parsedDate.getTime()) && dateText.match(/^\d{4}-\d{2}-\d{2}$/)) {
                    newShiftDate = parsedDate;
                    logActionText = `Ręcznie przesunięte`;
                } else {
                    ui.alert(`Wprowadzono nieprawidłowy format daty: "${dateText}". Proszę użyć formatu RRRR-MM-DD.`);
                    return;
                }
            } else { return; }
        } else {
            const weeksMatch = String(value).match(/(\d+)/);
            if (!weeksMatch) return;
            const weeks = parseInt(weeksMatch[1], 10);
            const targetRowValues = targetInfo.sheet.getRange(targetInfo.rowIndex, 1, 1, targetInfo.sheet.getLastColumn()).getValues()[0];
            let baseDate = fromSerialToJSDate(targetRowValues[COL_TARGET.NEXT_DATE]) || fromSerialToJSDate(targetRowValues[COL_TARGET.ORDER_DATE]) || new Date();
            newShiftDate = calculateNextOrderDate(baseDate, weeks);
            logActionText = `Przesunięte o ${weeks} tyg.`;
        }
        if (!newShiftDate) return;
        const vacationData = getVacationData();
        const supplierVacations = vacationData[supplier] || [];
        for (const vac of supplierVacations) {
            if (vac.start && vac.end && vac.lastOrder) {
                const cleanShiftDate = new Date(newShiftDate).setHours(0, 0, 0, 0);
                if (cleanShiftDate >= vac.start.setHours(0,0,0,0) && cleanShiftDate <= vac.end.setHours(0,0,0,0)) {
                    let correctedDate;
                    const sheetName = targetInfo.sheet.getName();
                    const targetRowValues = targetInfo.sheet.getRange(targetInfo.rowIndex, 1, 1, targetInfo.sheet.getLastColumn()).getValues()[0];
                    const currentVacationNote = targetRowValues[COL_TARGET.VACATION_NOTE];
                    if (currentVacationNote === 'OSTATNIE_ZAMOWIENIE') {
                        correctedDate = calculateNextOrderDate(vac.end, 1/7);
                    } else {
                        if (sheetName.toUpperCase() === "ZAGRANICA") { correctedDate = vac.lastOrder; } 
                        else { correctedDate = calculateNextOrderDate(vac.end, 1/7); }
                    }
                    const response = ui.alert('Konflikt z urlopem!', `Wybrana data (${formatDateToString(newShiftDate, "dd.MM.yyyy")}) koliduje z urlopem. Czy ustawić nowy, bezpieczny termin na ${formatDateToString(correctedDate, "dd.MM.yyyy")}?`, ui.ButtonSet.YES_NO);
                    if (response == ui.Button.YES) {
                        newShiftDate = correctedDate;
                        logActionText = `Przesunięte (korekta urlopowa)`;
                    } else { return; }
                }
            }
        }
        targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE + 1).setValue(newShiftDate);
        recalcAndColorRow(targetInfo.sheet, targetInfo.rowIndex);
        logNormalHistory(logActionText, supplier, { nextDate: newShiftDate });
        showToast(`Termin dla ${supplier} został przesunięty.`);
        SpreadsheetApp.flush(); 
        if (!isBulk) updatePodsumowanie();
        return;
    }
    
    if (colIndex === statusCol) {
      // ZMIANA: Przeniesiono zmienną `shouldRefresh` na początek tej sekcji
      let shouldRefresh = false;

        const isForSomeone = String(sheet.getRange(rowIndex, isLeftTable ? COL_SUMMARY.LEFT_SHIFT + 1 : COL_SUMMARY.RIGHT_SHIFT + 1).getValue()).trim() === "[DLA KOGOŚ]";
        if (isForSomeone) {
            const combinedIds = sheet.getRange(rowIndex, COL_SUMMARY.HELPER_ID + 1).getValue();
            if (!combinedIds) { ui.alert("Błąd: Brak ID zamówienia..."); return; }
            
            const orderIds = combinedIds.split(',');
            const upperValue = value.toUpperCase();
            
            const forSomeoneSheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
            const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
            
            const newForSomeoneEntries = [];

            orderIds.forEach(orderId => {
                if (!orderId) return;
                const historyRowIndex = findRowIndexById_(historySheet, orderId, COL_HISTORY_INDIVIDUAL.ID);
                if (historyRowIndex === -1) return;

                if (upperValue === "ANULOWANO") {
                    historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.STATUS + 1).setValue("Anulowane");
                    historySheet.getRange(historyRowIndex, 1, 1, historySheet.getLastColumn()).setBackground(COLORS.HISTORY_CANCELLED).setFontWeight("normal");
                  shouldRefresh = true; // ZMIANA
                } else if (upperValue === "GŁÓWNE" || upperValue === "POBOCZNE") {
                    let orderType = (upperValue === "GŁÓWNE") ? "Główne" : "Poboczne";
                    
                    const historyRange = historySheet.getRange(historyRowIndex, 1, 1, historySheet.getLastColumn());
                    historyRange.setBackground(orderType === "Główne" ? COLORS.HISTORY_MAIN : COLORS.HISTORY_SIDE).setFontWeight("normal");
                    historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.ORDER_TYPE + 1).setValue(orderType);
                    historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.STATUS + 1).setValue("Zamówione");
                    
                    const historyData = historyRange.getValues()[0];
                    newForSomeoneEntries.push([
                      historyData[COL_HISTORY_INDIVIDUAL.ACTION_DATE],
                      historyData[COL_HISTORY_INDIVIDUAL.SUPPLIER],
                      historyData[COL_HISTORY_INDIVIDUAL.SYMBOL],
                      historyData[COL_HISTORY_INDIVIDUAL.PRODUCTS],
                      historyData[COL_HISTORY_INDIVIDUAL.QUANTITY],
                      historyData[COL_HISTORY_INDIVIDUAL.FOR_WHOM],
                      "ZAMÓWIONE", false, orderId
                    ]);
                  shouldRefresh = true; // ZMIANA

                    if (upperValue === "GŁÓWNE") {
                        const targetInfo = findSupplierRow(supplier, ss);
                        if (targetInfo) {
                            targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.ORDER_DATE + 1).setValue(new Date());
                            targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE + 1).clearContent();
                            const { nextDate } = recalcAndColorRow(targetInfo.sheet, targetInfo.rowIndex);
                            const person = historyData[COL_HISTORY_INDIVIDUAL.FOR_WHOM];
                            logNormalHistory(`Zamówienie Główne (dla: ${person})`, supplier, { nextDate: nextDate });
                        }
                    }
                }
            });

            if (newForSomeoneEntries.length > 0) {
              const startRow = forSomeoneSheet.getLastRow() + 1;
              forSomeoneSheet.getRange(startRow, 1, newForSomeoneEntries.length, 9).setValues(newForSomeoneEntries);
              forSomeoneSheet.getRange(startRow, COL_FOR_SOMEONE.DELIVERED + 1, newForSomeoneEntries.length, 1).insertCheckboxes();
            }
            
            sortIndividualHistorySheet_();
            sortForSomeoneSheet_();
        } else if (value === "ZAMÓWIONE") {
            const targetInfo = findSupplierRow(supplier, ss);
            if (!targetInfo) { ui.alert(`Nie znaleziono dostawcy "${supplier}"`); range.setValue(oldValue); return; }
            const settingsDict = buildUstawieniaDictionary();
            const supplierSettings = settingsDict[supplier];
            const interval = supplierSettings ? supplierSettings.interval : null;
            if (!interval) { ui.alert(`Brak ustawionego interwału dla dostawcy "${supplier}".`); range.setValue(oldValue); return; }
            
            let finalDate = calculateNextOrderDate(new Date(), interval);
            let logActionText = "Zamówione";
            let wasCorrected = false;
            if (finalDate) {
                const vacationData = getVacationData();
                const supplierVacations = vacationData[supplier] || [];
                for (const vac of supplierVacations) {
                    if (vac.start && vac.end) {
                        const cleanNextDate = new Date(finalDate).setHours(0, 0, 0, 0);
                        if (cleanNextDate >= vac.start.setHours(0,0,0,0) && cleanNextDate <= vac.end.setHours(0,0,0,0)) {
                            const correctedDate = calculateNextOrderDate(vac.end, 1/7);
                            const promptMessage = `Data kolejnego zamówienia (${formatDateToString(finalDate, "dd.MM.yyyy")}) wypada w trakcie urlopu dostawcy ${supplier}.\n\nCzy chcesz automatycznie przesunąć termin na ${formatDateToString(correctedDate, "dd.MM.yyyy")}?`;
                            const response = ui.alert('Uwaga: Przyszły konflikt z urlopem!', promptMessage, ui.ButtonSet.YES_NO);
                            if (response == ui.Button.YES) {
                                finalDate = correctedDate;
                                logActionText = "Zamówione (korekta urlopowa)";
                                wasCorrected = true;
                            } else {
                                showToast("Operacja anulowana przez użytkownika.");
                                range.setValue(oldValue);
                                return;
                            }
                            break; 
                        }
                    }
                }
            }
            targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.ORDER_DATE + 1).setValue(new Date());
            if (wasCorrected) {
                targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE + 1).setValue(finalDate);
            } else {
                targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE + 1).clearContent();
            }
            recalcAndColorRow(targetInfo.sheet, targetInfo.rowIndex);
            logNormalHistory(logActionText, supplier, { nextDate: finalDate });
            showToast(`Zamówienie dla ${supplier} zostało przetworzone.`);
            shouldRefresh = true; // ZMIANA
        }

      // ZMIANA: Przeniesiono blok odświeżający na sam koniec, aby był wykonywany zawsze, gdy jest to potrzebne
      if (shouldRefresh && !isBulk) {
        SpreadsheetApp.flush();
        Utilities.sleep(1500); // Zwiększono pauzę do 1.5 sekundy dla pewności
        updatePodsumowanie();
      }
    }
}
// === Funkcje dla Panelu HTML ===
function showOrderForSomeoneDialog() {
  const suppliers = getSupplierListFromSettings();
  const salesPeople = getSalesPeople_(); // Pobierz listę sprzedawców

  let supplierOptionsHtml = suppliers.map(s => `<option value="${s.replace(/"/g, '&quot;')}">${s}</option>`).join('');
  let salesOptionsHtml = salesPeople.map(p => `<option value="${p.name.replace(/"/g, '&quot;')}">${p.name}</option>`).join('');

  const htmlContent = `
  <!DOCTYPE html><html><head><base target="_top">
  <style>
    *, *::before, *::after { box-sizing: border-box; }
    body { font-family: Roboto, Arial, sans-serif; margin: 0; padding: 16px; background-color: #f8f9fa; }
    h1 { margin: 0 0 16px; font-size: 20px; font-weight: 500; color: #202124;}
    #entries { max-height: 380px; overflow-y: auto; overflow-x: hidden; margin-bottom: 12px; }
    .entry-group { border: 1px solid #e0e0e0; border-radius: 8px; margin-bottom: 12px; background-color: #fff; }
    .entry-header { padding: 8px; background-color: #f5f5f5; border-bottom: 1px solid #e0e0e0; display: grid; grid-template-columns: 1.5fr 1.5fr; gap: 8px;}
    .product-entry { display: grid; grid-template-columns: 1.5fr 3fr 1fr 24px; gap: 8px; align-items: center; padding: 8px; border-top: 1px dashed #eee; }
    .entry-header select, .entry-header input, .product-entry input { width: 100%; padding: 8px 10px; border: 1px solid #ccc; border-radius: 4px; font-size: 14px; }
    .controls { text-align: right; margin-top: 16px; display:flex; justify-content: flex-end; gap: 10px;}
    button { padding: 9px 16px; border: none; border-radius: 4px; background: #1a73e8; color: white; cursor: pointer; font-size: 14px; font-weight: 500; transition: background-color 0.2s; }
    button:disabled { background-color: #f1f3f4; color: #bdc1c6; cursor: not-allowed; }
    button:hover:not(:disabled) { background: #185abc; }
    #add-product-btn { background-color: #e8f0fe; color: #1967d2; }
    #add-product-btn:hover:not(:disabled) { background: #d2e3fc; }
    #add-group-btn { background-color: #34a853; }
    #add-group-btn:hover:not(:disabled) { background-color: #2b8a43; }
    .delete-btn { background: transparent; border: none; color: #d93025; cursor: pointer; font-size: 22px; font-weight: bold; padding: 0; transition: color 0.2s; }
    .delete-btn:hover { color: #a50e0e; }
  </style>
  </head>
  <body>
    <div id="entries"></div>
    <div class="controls">
      <button id="add-product-btn" onclick="addProductToLastGroup()">+ Dodaj produkt (ta sama grupa)</button>
      <button id="add-group-btn" onclick="addNewGroup()">+ Nowe zamówienie (inna grupa)</button>
      <button id="submitBtn" onclick="submitAll()">Zatwierdź wszystkie</button>
    </div>
    <script>
      let groupCounter = 0;
      const supplierOptions = \`<option value="">-- Dostawca --</option>${supplierOptionsHtml}\`;
      const salesOptions = \`<option value="">-- Osoba --</option>${salesOptionsHtml}\`;
      
      window.onload = function() {
        if (supplierOptions.length > 50 && salesOptions.length > 50) {
          addNewGroup();
        } else {
          document.getElementById('entries').innerHTML = '<p style="text-align:center;color:#5f6368;">Błąd: Uzupełnij dane w arkuszach USTAWIENIA i SPRZEDAŻ.</p>';
          document.getElementById('submitBtn').disabled = true;
          document.getElementById('add-group-btn').disabled = true;
        }
        updateButtonStates();
      };

      function addNewGroup() {
        const container = document.getElementById('entries');
        groupCounter++;
        const groupDiv = document.createElement('div');
        groupDiv.className = 'entry-group';
        groupDiv.dataset.groupId = groupCounter;
        groupDiv.innerHTML = \`
          <div class="entry-header">
            <select class="supplier-select">\${supplierOptions}</select>
            <select class="person-select">\${salesOptions}</select>
          </div>
          <div class="products-container"></div>\`;
        container.appendChild(groupDiv);
        addProductToGroup(groupDiv.querySelector('.products-container'));
        updateButtonStates();
      }

      function addProductToLastGroup() {
        const lastGroup = document.querySelector('.entry-group:last-child .products-container');
        if (lastGroup) {
          addProductToGroup(lastGroup);
        }
      }

      function addProductToGroup(container) {
        const productDiv = document.createElement('div');
        productDiv.className = 'product-entry';
        productDiv.innerHTML = \`<input placeholder="Symbol" /><input placeholder="Produkty (opis)..." /><input placeholder="Ilość" /><button class="delete-btn" title="Usuń produkt" onclick="removeProduct(this)">&times;</button>\`;
        container.appendChild(productDiv);
      }

      function removeProduct(button) {
        const productEntry = button.parentElement;
        const productContainer = productEntry.parentElement;
        productEntry.remove();
        if (productContainer.children.length === 0) {
          productContainer.closest('.entry-group').remove();
        }
        updateButtonStates();
      }
      
      function updateButtonStates() {
        document.getElementById('add-product-btn').disabled = !document.querySelector('.entry-group');
      }

      function submitAll() {
        const submitBtn = document.getElementById('submitBtn');
        submitBtn.disabled = true;
        submitBtn.textContent = 'Przetwarzanie...';
        
        const entries = [];
        const groups = document.querySelectorAll('.entry-group');
        groups.forEach(group => {
          const supplier = group.querySelector('.supplier-select').value;
          const person = group.querySelector('.person-select').value;
          const products = group.querySelectorAll('.product-entry');
          
          products.forEach(p => {
            const symbol = p.querySelector('input[placeholder="Symbol"]').value.trim();
            const product = p.querySelector('input[placeholder*="Produkty"]').value.trim();
            const quantity = p.querySelector('input[placeholder*="Ilość"]').value.trim();
            if (supplier && person && product) {
              entries.push({supplier, person, symbol, product, quantity});
            }
          });
        });
        
        if (entries.length === 0) {
          alert('Uzupełnij przynajmniej jedną pozycję w całości (Dostawca, Osoba, Produkty).');
          submitBtn.disabled = false;
          submitBtn.textContent = 'Zatwierdź wszystkie';
          return;
        }

        google.script.run
          .withFailureHandler(err => {
             alert('Wystąpił błąd: ' + err.message);
             submitBtn.disabled = false;
             submitBtn.textContent = 'Zatwierdź wszystkie';
          })
          .withSuccessHandler(() => {
            google.script.run.updatePodsumowanieWithToast();
            google.script.host.close();
          })
          .batchAddGroupedOrdersForSomeone(entries);
      }
    </script>
  </body></html>`;
  const html = HtmlService.createHtmlOutput(htmlContent).setWidth(950).setHeight(550);
  SpreadsheetApp.getUi().showModalDialog(html, 'Dodaj zamówienie dla kogoś');
}
function getSupplierListFromSettings() {
  const settingsData = getSettingsData();
  if (!settingsData || settingsData.length < 2 || COL_SETTINGS.SUPPLIER === -1) { return []; }
  const suppliers = settingsData.slice(1).map(row => String(row[COL_SETTINGS.SUPPLIER] || '').trim()).filter(val => val);
  return [...new Set(suppliers)].sort();
}

// Zmień nazwę tej funkcji z `batchAddOrdersForSomeone` na `batchAddGroupedOrdersForSomeone`
/**
 * Zapisuje nowe, zgrupowane zamówienia "Dla Kogoś" do historii.
 * @param {Array} entries Tablica obiektów z danymi zamówień z panelu.
 */
function batchAddGroupedOrdersForSomeone(entries) {
  const ss = getActiveSs();
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  if (!historySheet) throw new Error("Brak arkusza HISTORIA INDYWIDUALNE!");

  const timestamp = new Date();
  const user = scriptCache.user || Session.getActiveUser().getEmail() || "nieznany";
  if (!scriptCache.user) scriptCache.user = user;
  
  const rowsToAdd_History = [];
  entries.forEach(e => {
    const orderId = Utilities.getUuid();
    rowsToAdd_History.push([ timestamp, user, "-", e.supplier, e.symbol || "-", e.product, e.quantity || "-", e.person, "Nowe", "-", orderId ]);
  });

  if (rowsToAdd_History.length > 0) {
    historySheet.insertRowsBefore(2, rowsToAdd_History.length);
    const historyRange = historySheet.getRange(2, 1, rowsToAdd_History.length, 11);
    historyRange.setValues(rowsToAdd_History).setFontSize(9).setBackground(COLORS.HISTORY_NEW).setFontColor("#434343").setFontWeight("normal");
  }
  
  sortIndividualHistorySheet_();
  showToast(`${entries.length} zamówień "Dla Kogoś" zostało dodanych.`);
  updatePodsumowanie();
}


function syncData() {
  const lock = LockService.getScriptLock();
  const properties = PropertiesService.getScriptProperties();
  
  if (!lock.tryLock(15000)) {
    SpreadsheetApp.getUi().alert("Skrypt jest zajęty", "Trwa inna operacja. Spróbuj ponownie za chwilę.", SpreadsheetApp.getUi().ButtonSet.OK);
    return;
  }
  
  try {
    properties.setProperty('SCRIPT_BUSY', 'true');
    SpreadsheetApp.getActiveSpreadsheet().toast("Rozpoczynam synchronizację danych...", "PROCES W TOKU", 10);
    
    resetScriptCache();
    const ss = getActiveSs();
    
    // WALIDACJA: Sprawdź czy arkusz USTAWIENIA istnieje
    const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (!settingsSheet) {
      throw new Error("Brak arkusza USTAWIENIA! Sprawdź czy arkusz istnieje.");
    }
    
    const settingsData = getSettingsData();
    if (!settingsData || settingsData.length < 2) { 
      throw new Error("Brak danych w arkuszu USTAWIENIA! Sprawdź czy dane są poprawnie wypełnione.");
    }
    
    // WALIDACJA: Sprawdź czy kolumny są poprawnie zdefiniowane
    if (COL_SETTINGS.SUPPLIER === -1 || COL_SETTINGS.LOCATION === -1) {
      throw new Error("Błąd konfiguracji kolumn! Uruchom ponownie synchronizację danych.");
    }
    
    const settingsDict = buildUstawieniaDictionary();

    const targetHeaders = ["DOSTAWCA", "KIEROWCA MIKRAN", "ZLEC ODBIÓR", "SPOSÓB", "DODATKOWE", "DATA ZAMÓWIENIA", "DATA KOLEJNEGO", "PRZESUNIĘCIE", "ZAPAS", "UWAGI URLOPOWE"];
    
    // PROGRESS TRACKING: Licznik arkuszy
    let processedSheets = 0;
    const totalSheets = SHEET_NAMES.TARGETS.length;
    
    SHEET_NAMES.TARGETS.forEach(sheetName => {
      processedSheets++;
      SpreadsheetApp.getActiveSpreadsheet().toast(
        `Przetwarzam arkusz ${sheetName} (${processedSheets}/${totalSheets})...`, 
        "PROCES W TOKU", 
        3
      );
      let targetSheet = ss.getSheetByName(sheetName);
      if (!targetSheet) { targetSheet = ss.insertSheet(sheetName); }

      // BACKUP: Zapisz istniejące dane przed zmianami
      const existingDataMap = new Map();
      const lastRowTarget = targetSheet.getLastRow();
      if (lastRowTarget > 1) {
        const existingValues = targetSheet.getRange(2, 1, lastRowTarget - 1, COL_TARGET.SHIFT_DATE + 1).getValues();
        existingValues.forEach(row => {
          const supplier = String(row[COL_TARGET.SUPPLIER] || "").trim();
          if (supplier) {
            existingDataMap.set(supplier, {
              orderDate: row[COL_TARGET.ORDER_DATE] || "",
              shiftDate: row[COL_TARGET.SHIFT_DATE] || "",
              // BACKUP: Zapisz więcej danych na wypadek błędu
              stock: row[COL_TARGET.STOCK] || "",
              vacationNote: row[COL_TARGET.VACATION_NOTE] || ""
            });
          }
        });
      }

      const newData = [];
      const validationErrors = [];
      
      for (let i = 1; i < settingsData.length; i++) {
        const settingRow = settingsData[i];
        const supplier = String(settingRow[COL_SETTINGS.SUPPLIER] || "").trim();
        const location = String(settingRow[COL_SETTINGS.LOCATION] || "").trim();
        
        // WALIDACJA: Sprawdź czy dostawca i lokalizacja są poprawne
        if (!supplier) {
          validationErrors.push(`Wiersz ${i + 1}: Brak nazwy dostawcy`);
          continue;
        }
        if (location.toUpperCase() !== sheetName.toUpperCase()) continue;

        const pickupInfo = String(settingRow[COL_SETTINGS.PICKUP] || "").toUpperCase();
        const notes = settingRow[COL_SETTINGS.NOTES] || "";
        const mails = settingRow[COL_SETTINGS.MAILS] || "";
        const extraInfo = settingRow[COL_SETTINGS.EXTRA] || "";
        const stockValue = settingRow[COL_SETTINGS.STOCK];
        
        // WALIDACJA: Sprawdź czy stock jest liczbą
        if (stockValue !== null && stockValue !== undefined && isNaN(Number(stockValue))) {
          validationErrors.push(`Dostawca ${supplier}: Nieprawidłowa wartość zapasu (${stockValue})`);
        }
        
        const isMikranDriver = pickupInfo.includes("KIEROWCA MIKRAN") ? "✔" : "";
        const isPalletPickup = pickupInfo.includes("ZLECAMY ODBIÓR") ? "✔" : "";
        const formattedNote = formatContactNote(notes, mails);
        const existing = existingDataMap.get(supplier) || { orderDate: "", shiftDate: "", stock: "", vacationNote: "" };

        newData.push([supplier, isMikranDriver, isPalletPickup, formattedNote, extraInfo, existing.orderDate, "", existing.shiftDate, stockValue, existing.vacationNote]);
      }
      
      // WALIDACJA: Pokaż błędy jeśli istnieją
      if (validationErrors.length > 0) {
        Logger.log(`Błędy walidacji w arkuszu ${sheetName}:`, validationErrors);
        // Nie przerywamy procesu, tylko logujemy błędy
      }
      
      targetSheet.getRange("1:1").clearContent().clearFormat();
      targetSheet.getRange(1, 1, 1, targetHeaders.length).setValues([targetHeaders]).setFontWeight("bold").setHorizontalAlignment("center");
      if (lastRowTarget > 1) {
        targetSheet.getRange(2, 1, targetSheet.getMaxRows() - 1, targetSheet.getMaxColumns()).clearContent().clearFormat();
      }
      
      if (newData.length > 0) {
        try {
          // BATCH OPERATIONS: Wszystkie operacje na raz dla lepszej wydajności
        const dataRange = targetSheet.getRange(2, 1, newData.length, newData[0].length);
          dataRange.setValues(newData);
          
          // BATCH FORMATTING: Formatowanie w jednej operacji
          dataRange.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID)
                 .setHorizontalAlignment("center")
                   .setFontColor("#434343");
        
          // BATCH RECALCULATION: Przelicz wszystkie wiersze na raz
        for (let i = 0; i < newData.length; i++) {
          recalcAndColorRow(targetSheet, i + 2, settingsDict);
        }

          // BATCH SORTING: Sortuj tylko dane (bez nagłówka)
          if (newData.length > 1) {
            targetSheet.getRange(2, 1, newData.length, targetSheet.getLastColumn()).sort(COL_TARGET.SUPPLIER + 1);
          }
          
          Logger.log(`Arkusz ${sheetName}: Dodano ${newData.length} wierszy`);
        } catch (error) {
          Logger.log(`Błąd podczas przetwarzania arkusza ${sheetName}:`, error);
          throw new Error(`Nie udało się zaktualizować arkusza ${sheetName}: ${error.message}`);
        }
      } else {
        Logger.log(`Arkusz ${sheetName}: Brak danych do przetworzenia`);
      }
    });
    updatePodsumowanie();
    showSmartToast("Synchronizacja zakończona. Operacje odblokowane.", "success", 7);
  } catch (error) {
    // ERROR HANDLING: Szczegółowe logowanie błędów
    Logger.log("BŁĄD SYNCHRONIZACJI:", error);
    Logger.log("Stack trace:", error.stack);
    
    // Pokaż użytkownikowi przyjazny komunikat
    const errorMessage = error.message || "Nieznany błąd podczas synchronizacji";
    SpreadsheetApp.getUi().alert(
      "Błąd synchronizacji", 
      `Wystąpił błąd: ${errorMessage}\n\nSprawdź logi w konsoli Google Apps Script dla szczegółów.`, 
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
    // Toast z informacją o błędzie
    showSmartToast(`Błąd synchronizacji: ${errorMessage}`, "error", 10);
  } finally {
    // CLEANUP: Zawsze zwolnij zasoby
    try {
    properties.deleteProperty('SCRIPT_BUSY');
    } catch (e) {
      Logger.log("Błąd podczas usuwania właściwości SCRIPT_BUSY:", e);
    }
    
    try {
    lock.releaseLock();
    } catch (e) {
      Logger.log("Błąd podczas zwalniania lock:", e);
    }
  }
}
function updatePodsumowanieWithToast() {
  updatePodsumowanie(true);
  showToast("Arkusz PODSUMOWANIE został odświeżony.", "Aktualizacja");
}

/**
 * ULEPSZONA funkcja potwierdzająca i uruchamiająca synchronizację danych
 * Z dodatkowymi zabezpieczeniami i informacjami dla użytkownika
 */
function confirmAndRunSyncData() {
  const ui = SpreadsheetApp.getUi();
  
  // SPRAWDZENIE: Czy skrypt nie jest już zajęty
  const properties = PropertiesService.getScriptProperties();
  if (properties.getProperty('SCRIPT_BUSY') === 'true') {
    ui.alert(
      "Skrypt jest zajęty", 
      "Trwa inna operacja. Spróbuj ponownie za chwilę.", 
      ui.ButtonSet.OK
    );
    return;
  }
  
  // SPRAWDZENIE: Czy arkusz USTAWIENIA istnieje
  const ss = getActiveSs();
  const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) {
    ui.alert(
      "Brak arkusza USTAWIENIA", 
      "Nie znaleziono arkusza USTAWIENIA. Sprawdź czy arkusz istnieje i spróbuj ponownie.", 
      ui.ButtonSet.OK
    );
    return;
  }
  
  // SPRAWDZENIE: Czy są dane do synchronizacji
  const settingsData = getSettingsData();
  if (!settingsData || settingsData.length < 2) {
    ui.alert(
      "Brak danych do synchronizacji", 
      "Arkusz USTAWIENIA jest pusty lub nie zawiera danych. Sprawdź dane i spróbuj ponownie.", 
      ui.ButtonSet.OK
    );
    return;
  }
  
  // POTWIERDZENIE: Szczegółowe informacje o operacji
  const response = ui.alert(
    "Potwierdzenie synchronizacji", 
    `Ta operacja zsynchronizuje dane z arkusza USTAWIENIA do arkuszy docelowych.\n\n` +
    `Znaleziono ${settingsData.length - 1} wierszy danych do przetworzenia.\n\n` +
    `Czy na pewno chcesz kontynuować?`, 
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    try {
      syncData();
    } catch (error) {
      Logger.log("Błąd w confirmAndRunSyncData:", error);
      ui.alert(
        "Błąd synchronizacji", 
        `Wystąpił błąd podczas synchronizacji: ${error.message}`, 
        ui.ButtonSet.OK
      );
    }
  }
}

function updatePodsumowanie(checkIntervals = false) {
  const startTime = new Date().getTime();
  Logger.log("=== updatePodsumowanie() - Start ===");
  
  // SPRAWDZENIE: Czy skrypt nie jest już zajęty
  const properties = PropertiesService.getScriptProperties();
  if (properties.getProperty('UPDATE_PODSUMOWANIE_BUSY') === 'true') {
    Logger.log("updatePodsumowanie już działa - pomijam");
    return;
  }
  
  try {
    properties.setProperty('UPDATE_PODSUMOWANIE_BUSY', 'true');
    
  resetScriptCache();
  const ss = getActiveSs();
  const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
  if (!summarySheet) return;

    // POKAŻ PROGRESS
    showSmartToast("🔄 Aktualizuję PODSUMOWANIE...", "progress", 2);
    
    // SPRAWDZENIE CZASU - jeśli przekracza 25s, przerwij
    const checkTime = () => {
      const currentTime = new Date().getTime();
      const elapsed = (currentTime - startTime) / 1000;
      if (elapsed > 25) {
        throw new Error(`Przekroczono limit czasu (${elapsed.toFixed(1)}s). Funkcja przerwana.`);
      }
    };
    
    // Sprawdź czas na początku
    checkTime();

  const colors = getSummaryColors();
  
  const timeZone = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd");
  const today = new Date(todayStr);

  const allTargetData = [];
  // CACHE: Użyj cache'owanego słownika ustawień
  const supplierLocations = buildUstawieniaDictionary();
  
  // Sprawdź czas po pobraniu danych
  checkTime();

  SHEET_NAMES.TARGETS.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return;
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, COL_TARGET.VACATION_NOTE + 1).getValues();
    data.forEach((row, index) => {
      const supplier = String(row[COL_TARGET.SUPPLIER] || "").trim();
      if (supplier) {
        let flag = '';
        if (sheetName === "POLSKA") flag = '🇵🇱 ';
        else if (sheetName === "ZAGRANICA") flag = '🌍 ';
        else if (sheetName === "IMPORT") flag = '🚢 ';
        
        allTargetData.push({
          supplier: supplier,
          flaggedSupplier: flag + supplier,
          nextDate: fromSerialToJSDate(row[COL_TARGET.NEXT_DATE]),
          vacationNote: row[COL_TARGET.VACATION_NOTE],
          sourceSheet: sheetName,
          sourceRow: index + 2
        });
      }
    });
  });

  let allLeftItems = allTargetData.map(item => ({ ...item, isForSomeone: false }));
  
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  if (historySheet && historySheet.getLastRow() > 1) {
    const historyData = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 11).getValues();
    const groupedOrders = {};

    historyData.forEach(row => {
      const status = String(row[COL_HISTORY_INDIVIDUAL.STATUS]).trim();
      if (status.toUpperCase() === "NOWE") {
        const supplier = String(row[COL_HISTORY_INDIVIDUAL.SUPPLIER]).trim();
        const person = String(row[COL_HISTORY_INDIVIDUAL.FOR_WHOM]).trim();
        const groupKey = `${supplier}|${person}`;

        if (!groupedOrders[groupKey]) {
          groupedOrders[groupKey] = { supplier: supplier, person: person, items: [] };
        }
        groupedOrders[groupKey].items.push({
          symbol: String(row[COL_HISTORY_INDIVIDUAL.SYMBOL] || "").trim(),
          products: String(row[COL_HISTORY_INDIVIDUAL.PRODUCTS]).trim(),
          quantity: String(row[COL_HISTORY_INDIVIDUAL.QUANTITY] || "b/d").trim(),
          id: String(row[COL_HISTORY_INDIVIDUAL.ID] || "").trim()
        });
      }
    });
    
    for (const groupKey in groupedOrders) {
      const group = groupedOrders[groupKey];
      const itemCount = group.items.length;
      const mainText = `Indywidualne: ${group.person} (${itemCount} ${itemCount === 1 ? 'produkt' : (itemCount > 1 && itemCount < 5 ? 'produkty' : 'produktów')})`;
      
      let hoverNote = group.items.slice(0, 10).map(item => {
        let productLine = `• ${item.products}`;
        if (item.symbol) productLine += ` (Symbol: ${item.symbol})`;
        productLine += ` - Ilość: ${item.quantity}`;
        return productLine;
      }).join('\n');

      if (itemCount > 10) hoverNote += `\n... i ${itemCount - 10} kolejnych pozycji.`;
      
      const allIds = group.items.map(item => item.id).join(',');
      let flag = '';
      const locInfo = supplierLocations[group.supplier];
      if (locInfo) {
        const loc = locInfo.location.toUpperCase();
        if (loc === "POLSKA") flag = '🇵🇱 ';
        else if (loc === "ZAGRANICA") flag = '🌍 ';
        else if (loc === "IMPORT") flag = '🚢 ';
      }

      allLeftItems.push({
        supplier: group.supplier, flaggedSupplier: flag + group.supplier,
        notes: hoverNote, displayText: mainText, shift: "[DLA KOGOŚ]",
        typ: "-", isForSomeone: true, id: allIds,
        nextDate: new Date(8640000000000000),
      });
    }
  }
  
  const ordersToDisplayLeft = allLeftItems.filter(item => {
    if (item.isForSomeone) return true;
    if (!item.nextDate) return false;
    const itemDateStr = Utilities.formatDate(item.nextDate, timeZone, "yyyy-MM-dd");
    return itemDateStr <= todayStr;
  }).sort((a, b) => a.nextDate - b.nextDate);
  
  // Sprawdź czas po filtrowaniu danych
  checkTime();

  const addedSuppliers = new Set(ordersToDisplayLeft.filter(o => !o.isForSomeone).map(o => o.supplier.toUpperCase()));
  
  const monday = new Date(today);
  monday.setDate(today.getDate() - ((today.getDay() + 6) % 7));
  const friday = new Date(monday);
  friday.setDate(monday.getDate() + 4);

  let ordersToDisplayRight = allTargetData.filter(item => {
    if (!item.nextDate || addedSuppliers.has(item.supplier.toUpperCase())) return false;
    const itemDate = new Date(Utilities.formatDate(item.nextDate, timeZone, "yyyy-MM-dd"));
    return itemDate > today && itemDate >= monday && itemDate <= friday;
  }).map(item => ({ ...item })).sort((a, b) => a.nextDate - b.nextDate);

  const rightTableHeaderCell = summarySheet.getRange("G1");
  const dayOfWeek = Utilities.formatDate(new Date(), timeZone, 'u');

  if (dayOfWeek == '5' && ordersToDisplayRight.length === 0) {
    rightTableHeaderCell.setValue("ZAMÓWIENIA (NASTĘPNY TYDZIEŃ)");
    const nextMonday = new Date(monday);
    nextMonday.setDate(monday.getDate() + 7);
    const nextFriday = new Date(friday);
    nextFriday.setDate(friday.getDate() + 7);
    
    ordersToDisplayRight = allTargetData.filter(item => {
      if (!item.nextDate || addedSuppliers.has(item.supplier.toUpperCase())) return false;
      const itemDate = new Date(Utilities.formatDate(item.nextDate, timeZone, "yyyy-MM-dd"));
      return itemDate >= nextMonday && itemDate <= nextFriday;
    }).map(item => ({ ...item })).sort((a, b) => a.nextDate - b.nextDate);
  } else {
    rightTableHeaderCell.setValue("ZAMÓWIENIA (TEN TYDZIEŃ)");
  }

  const startRow = 3;
  const lastRowLeft = getRealLastRow_(summarySheet, "B");
  const lastRowRight = getRealLastRow_(summarySheet, "H");
  const lastRow = Math.max(lastRowLeft, lastRowRight);
  
  if (lastRow >= startRow) {
    const numRowsToClear = Math.max(lastRow - startRow + 1, 1);
    const rangeToClear = summarySheet.getRange(startRow, 1, numRowsToClear, 14);
    rangeToClear.clear({contentsOnly: true, commentsOnly: true, validationsOnly: true});
    rangeToClear.setBackground(null); 
    rangeToClear.setBorder(false, false, false, false, false, false);
  }
  
  const getVacationMessage = (note, date) => {
      const dateString = date ? ` (${formatDateToString(date, "dd.MM")})` : '';
      switch(note) {
          case 'PRZESUNIETE_PO': return `Termin przesunięty (urlop)${dateString}`;
          case 'PRZYSPIESZONE_PRZED': return `Termin przyspieszony (urlop)${dateString}`;
          case 'OSTATNIE_ZAMOWIENIE': return `OSTATNIE ZAMÓWIENIE PRZED URLOPEM!${dateString}`;
          default: return '';
      }
  };

  if (ordersToDisplayLeft.length > 0) {
    // Sprawdź czas przed operacjami na arkuszu
    checkTime();
    
    const leftDataToSet = ordersToDisplayLeft.map(o => {
      let noteColumnValue = o.isForSomeone ? o.displayText : getVacationMessage(o.vacationNote, o.nextDate);
      if (!noteColumnValue && !o.isForSomeone && o.nextDate && new Date(Utilities.formatDate(o.nextDate, timeZone, "yyyy-MM-dd")) < today) {
          noteColumnValue = `PO TERMINIE (${formatDateToString(o.nextDate, "dd.MM")})`;
      }
      return [o.flaggedSupplier, noteColumnValue, o.shift || "-", o.typ || "-"];
    });
    
    // BATCH: Wstaw wszystkie dane jednocześnie
    summarySheet.getRange(startRow, 2, leftDataToSet.length, 4).setValues(leftDataToSet);

    // BATCH: Przygotuj wszystkie formatowania jednocześnie
    const leftFormatRange = summarySheet.getRange(startRow, COL_SUMMARY.LEFT_SUPPLIER + 1, leftDataToSet.length, 4);
    const leftBackgrounds = ordersToDisplayLeft.map(o => {
      const baseColor = o.isForSomeone ? colors.forSomeone : getRowColorForDate(o.nextDate);
      const rowColors = [baseColor, baseColor, baseColor, baseColor];
      if (o.vacationNote) { rowColors[1] = modifyHexColor_(baseColor, -20); }
      return rowColors;
    });
    
    // BATCH: Zastosuj wszystkie formatowania jednocześnie
    leftFormatRange.setBackgrounds(leftBackgrounds)
                  .setFontFamily("Roboto")
                  .setFontSize(8)
                  .setVerticalAlignment("middle")
                  .setHorizontalAlignment("center")
                  .setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID)
                  .setFontColor("#434343");
    
    // BATCH: Pogrubienie dostawców
    summarySheet.getRange(startRow, COL_SUMMARY.LEFT_SUPPLIER + 1, leftDataToSet.length, 1).setFontWeight("bold");

    // BATCH: Checkboxy
    const leftCheckboxRange = summarySheet.getRange(startRow, COL_SUMMARY.LEFT_CHECKBOX + 1, leftDataToSet.length, 1);
    leftCheckboxRange.insertCheckboxes();
    leftCheckboxRange.setBackground("#666666").setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);

    // BATCH: Przygotuj reguły walidacji
    const ruleShift = SpreadsheetApp.newDataValidation().requireValueInList(["-","1 tydzień","2 tygodnie","3 tygodnie","4 tygodnie","5 tygodni","6 tygodni","Ustaw datę ręcznie..."], true).build();
    const ruleForSomeone = SpreadsheetApp.newDataValidation().requireValueInList(["-","GŁÓWNE","POBOCZNE", "ANULOWANO"], true).build();
    const ruleTraditional = SpreadsheetApp.newDataValidation().requireValueInList(["-","ZAMÓWIONE"], true).build();

    // BATCH: Przygotuj zakresy do walidacji
    const forSomeoneItems = ordersToDisplayLeft.filter(o => o.isForSomeone);
    const regularItems = ordersToDisplayLeft.filter(o => !o.isForSomeone);
    
    // BATCH: Zastosuj walidacje dla "Dla Kogoś"
    if (forSomeoneItems.length > 0) {
      const forSomeoneIndices = forSomeoneItems.map((_, i) => startRow + ordersToDisplayLeft.findIndex(o => o.isForSomeone) + i);
      forSomeoneIndices.forEach(row => {
        summarySheet.getRange(row, COL_SUMMARY.LEFT_SHIFT + 1).setFontWeight("bold").setFontColor("#434343");
        summarySheet.getRange(row, COL_SUMMARY.LEFT_STATUS + 1).setDataValidation(ruleForSomeone);
      });
      
      // BATCH: Dodaj notatki
      forSomeoneItems.forEach((o, i) => {
        if (o.notes) {
          const row = startRow + ordersToDisplayLeft.findIndex(item => item === o);
          summarySheet.getRange(row, COL_SUMMARY.LEFT_NOTES + 1).setNote(o.notes);
        }
      });
    }
    
    // BATCH: Zastosuj walidacje dla zwykłych zamówień
    if (regularItems.length > 0) {
      const regularIndices = regularItems.map((_, i) => startRow + ordersToDisplayLeft.findIndex(o => !o.isForSomeone) + i);
      regularIndices.forEach(row => {
        summarySheet.getRange(row, COL_SUMMARY.LEFT_SHIFT + 1).setDataValidation(ruleShift);
        summarySheet.getRange(row, COL_SUMMARY.LEFT_STATUS + 1).setDataValidation(ruleTraditional);
    });
    }
  }

  if (ordersToDisplayRight.length > 0) {
    // Sprawdź czas przed operacjami na prawej stronie
    checkTime();
    
    const rightValues = ordersToDisplayRight.map(o => {
        const dayNames = ["Niedz", "Pon", "Wt", "Śr", "Czw", "Pt", "Sob"];
        const day = dayNames[o.nextDate.getDay()];
        let note = `${day} (${formatDateToString(o.nextDate, "dd.MM")})`;
        const vacationMsg = getVacationMessage(o.vacationNote, null).replace(/ \(.+\)/, '');
        if(vacationMsg) note = `${note} (${vacationMsg.replace(/Termin (przyspieszony|przesunięty) /g, '')})`;
        return [o.flaggedSupplier, note, "-", "-"];
    });
    summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_SUPPLIER + 1, rightValues.length, 4).setValues(rightValues);
    
    const rightFormatRange = summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_SUPPLIER + 1, rightValues.length, 4);
    const rightBackgrounds = ordersToDisplayRight.map(o => {
        const baseColor = getRowColorForDate(o.nextDate);
        const rowColors = [baseColor, baseColor, baseColor, baseColor];
        if (o.vacationNote) { rowColors[1] = modifyHexColor_(baseColor, -20); }
        return rowColors;
    });
    rightFormatRange.setBackgrounds(rightBackgrounds).setFontFamily("Roboto").setFontSize(8).setVerticalAlignment("middle").setHorizontalAlignment("center").setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID).setFontColor("#434343");
    
    summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_SUPPLIER + 1, rightValues.length, 1).setFontWeight("bold");

    const rightCheckboxRange = summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_CHECKBOX + 1, rightValues.length, 1);
    rightCheckboxRange.insertCheckboxes();
    rightCheckboxRange.setBackground("#666666").setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
    
    const ruleShiftRight = SpreadsheetApp.newDataValidation().requireValueInList(["-","1 tydzień","2 tygodnie","3 tygodnie","4 tygodnie","5 tygodni","6 tygodni","Ustaw datę ręcznie..."], true).build();
    const ruleStatusRight = SpreadsheetApp.newDataValidation().requireValueInList(["-","ZAMÓWIONE"], true).build();
    summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_SHIFT + 1, rightValues.length, 1).setDataValidation(ruleShiftRight);
    summarySheet.getRange(startRow, COL_SUMMARY.RIGHT_STATUS + 1, rightValues.length, 1).setDataValidation(ruleStatusRight);
  }

  const numSummaryRows = Math.max(ordersToDisplayLeft.length, ordersToDisplayRight.length);
  if (numSummaryRows > 0) {
      const combinedHelperData = [];
      for (let i = 0; i < numSummaryRows; i++) {
          const leftItem = ordersToDisplayLeft[i];
          const rightItem = ordersToDisplayRight[i];

          let colM = "";
          let colN = "";

          if (leftItem) {
              if (leftItem.isForSomeone) {
                  colM = leftItem.id;
              } else {
                  colN = `${leftItem.sourceSheet};${leftItem.sourceRow}`;
              }
          }

          if (rightItem && colN === "") {
              colN = `${rightItem.sourceSheet};${rightItem.sourceRow}`;
          }

          combinedHelperData.push([colM, colN]);
      }
      
      summarySheet.getRange(startRow, COL_SUMMARY.HELPER_ID + 1, combinedHelperData.length, 2).setValues(combinedHelperData);
  }
  
  } catch (error) {
    Logger.log("Błąd w updatePodsumowanie:", error);
    showSmartToast("❌ Błąd podczas aktualizacji PODSUMOWANIE", "error", 5);
  } finally {
    // ZWOLNIJ LOCK
    try {
      properties.deleteProperty('UPDATE_PODSUMOWANIE_BUSY');
    } catch (e) {
      Logger.log("Błąd podczas zwalniania lock:", e);
    }
    
    // LOGOWANIE CZASU WYKONANIA
    const endTime = new Date().getTime();
    const executionTime = (endTime - startTime) / 1000;
    Logger.log(`=== updatePodsumowanie() - Zakończone w ${executionTime.toFixed(2)}s ===`);
    
    // POKAŻ SUKCES Z CZASEM
    if (executionTime > 25) {
      showSmartToast(`⚠️ PODSUMOWANIE zaktualizowane w ${executionTime.toFixed(1)}s (wolno)`, "warning", 4);
    } else {
      showSmartToast(`✅ PODSUMOWANIE zaktualizowane w ${executionTime.toFixed(1)}s`, "success", 3);
    }
    
    // OPTYMALIZACJA: Przywróć automatyczne obliczenia
    // Uwaga: CalculationMode nie istnieje w GAS, więc pomijamy tę optymalizację
    // ss.setCalculationMode(SpreadsheetApp.CalculationMode.AUTOMATIC);
  }
}


function recalcAndColorRow(sheet, rowIndex, settingsDict) {
  // POPRAWKA: Na samym początku czyścimy pamięć podręczną. To gwarantuje,
  // że funkcja ZAWSZE operuje na najświeższych danych z arkuszy USTAWIENIA i URLOPY,
  // co ostatecznie rozwiązuje problem z brakiem kolorowania.
  resetScriptCache();

    settingsDict = settingsDict || buildUstawieniaDictionary();
    const vacationData = getVacationData();
    const colors = getSummaryColors();
    const range = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn());
    const rowValues = range.getValues()[0];
    const supplier = rowValues[COL_TARGET.SUPPLIER];

    if (!supplier) {
        range.setBackground(null).clearContent();
        return {};
    }

    let finalDate = null, vacationNote = null;
    const supplierSettings = settingsDict[supplier];
    const interval = supplierSettings ? supplierSettings.interval : null;
    const orderDateRaw = rowValues[COL_TARGET.ORDER_DATE];
    const baseDate = fromSerialToJSDate(orderDateRaw);

    let initialDate = fromSerialToJSDate(rowValues[COL_TARGET.SHIFT_DATE]) || 
                      (baseDate && interval > 0 ? 
                       calculateNextOrderDate(baseDate, interval) : null);

    if (initialDate) {
        const supplierVacations = vacationData[supplier] || [];
        let vacationOverride = false;
        
        for (const vac of supplierVacations) {
            if (vac.start && vac.end && vac.lastOrder) {
                const cleanInitialDate = new Date(initialDate).setHours(0, 0, 0, 0);
                if (cleanInitialDate >= vac.start.setHours(0,0,0,0) && cleanInitialDate <= vac.end.setHours(0,0,0,0) || (cleanInitialDate > vac.lastOrder.setHours(0,0,0,0) && cleanInitialDate < vac.start)) {
                    const sheetName = sheet.getName();
                    if (sheetName.toUpperCase() === "ZAGRANICA") {
                        const oneWeekInMillis = 7 * 24 * 60 * 60 * 1000;
                        if (baseDate && vac.lastOrder > baseDate && (vac.lastOrder.getTime() - baseDate.getTime() > oneWeekInMillis)) {
                            finalDate = vac.lastOrder;
                            vacationNote = 'PRZYSPIESZONE_PRZED';
                        } else {
                            finalDate = calculateNextOrderDate(vac.end, 1/7);
                            vacationNote = 'PRZESUNIETE_PO';
                        }
                    } else {
                        finalDate = calculateNextOrderDate(vac.end, 1/7);
                        vacationNote = 'PRZESUNIETE_PO';
                    }
                    vacationOverride = true;
                    break;
                }
            }
        }
        
        if (!vacationOverride) {
            finalDate = initialDate;
        }
    }

    if (finalDate && interval && !vacationNote) {
        const lookAheadDate = calculateNextOrderDate(new Date(finalDate), interval);
        const supplierVacations = vacationData[supplier] || [];
        for (const vac of supplierVacations) {
            if (vac.end && finalDate < vac.end && vac.lastOrder && lookAheadDate > vac.lastOrder) {
                vacationNote = 'OSTATNIE_ZAMOWIENIE';
                break;
            }
        }
    }
    
    const nextDateCell = sheet.getRange(rowIndex, COL_TARGET.NEXT_DATE + 1);
    if (finalDate instanceof Date && !isNaN(finalDate)) {
        nextDateCell.setValue(finalDate).setNumberFormat("yyyy-mm-dd");
    } else {
        nextDateCell.clearContent();
    }
    
    sheet.getRange(rowIndex, COL_TARGET.VACATION_NOTE + 1).setValue(vacationNote || "");
    
    const standardColor = getRowColorForDate(finalDate);
    const colorArray = new Array(sheet.getLastColumn()).fill(standardColor || null);
    
    if (vacationNote === 'PRZESUNIETE_PO' || vacationNote === 'PRZYSPIESZONE_PRZED') {
      colorArray[COL_TARGET.NEXT_DATE] = colors.vacationWarning;
    }

    if (vacationNote) {
        colorArray[COL_TARGET.VACATION_NOTE] = modifyHexColor_(standardColor || "#ffffff", -10);
    }

    range.setBackgrounds([colorArray]);
    return { nextDate: finalDate };
}
// === Funkcje Pomocnicze ===
// /**
//  * Uruchamiana cyklicznie funkcja, która przetwarza wszystkie zaznaczone
//  * checkboxy w arkuszu "DLA KOGOŚ". Grupuje dostawy per osoba, wysyła
//  * zbiorcze maile, aktualizuje statystyki i historię.
//  */
// function processDeliveredOrdersOnSchedule() {
//   const ss = getActiveSs();
//   const sheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
//   const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
//   const statsSheet = ss.getSheetByName("STATYSTYKI DOSTAW");

//   if (!sheet || sheet.getLastRow() < 2) {
//     Logger.log("Brak zamówień do przetworzenia, funkcja kończy działanie.");
//     return;
//   }
  
//   const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
//   const data = dataRange.getValues();
//   const salesPeople = getSalesPeople_();
  
//   const deliveriesByPerson = {};
//   const rowsToProcess = [];

//   // Krok 1: Znajdź i zgrupuj wszystkie zaznaczone dostawy
//   data.forEach((row, index) => {
//     const isDelivered = row[COL_FOR_SOMEONE.DELIVERED];
//     if (isDelivered === true) {
//       const personName = row[COL_FOR_SOMEONE.PERSON];
//       const supplierName = row[COL_FOR_SOMEONE.SUPPLIER];
//       const productInfo = row[COL_FOR_SOMEONE.PRODUCTS];
      
//       if (!deliveriesByPerson[personName]) {
//         const recipient = salesPeople.find(p => p.name === personName);
//         deliveriesByPerson[personName] = {
//           email: recipient ? recipient.email : null,
//           items: []
//         };
//       }
//       deliveriesByPerson[personName].items.push({ supplier: supplierName, product: productInfo });
//       rowsToProcess.push({ rowIndex: index + 2, rowData: row });
//     }
//   });

//   if (rowsToProcess.length === 0) {
//     Logger.log("Nie znaleziono zaznaczonych dostaw, funkcja kończy działanie.");
//     return;
//   }
  
//   Logger.log(`Znaleziono ${rowsToProcess.length} pozycji do przetworzenia.`);

//   // Krok 2: Wyślij zbiorcze e-maile
//   for (const personName in deliveriesByPerson) {
//     const personData = deliveriesByPerson[personName];
//     if (personData.email) {
//       let itemsHtml = personData.items.map(item => 
//         `<li style="padding: 5px 0;"><b>Dostawca:</b> ${item.supplier}<br><b>Produkt:</b> ${item.product}</li>`
//       ).join('');

//       const subject = `Twoje zamówienia są gotowe do odbioru! (${personData.items.length} pozycji)`;
//       const body = `
//         <div style="font-family: Arial, sans-serif; font-size: 14px;">
//           <p>Cześć ${personName.split(' ')[0]},</p>
//           <p>Dobra wiadomość! Poniższe zamówienia indywidualne są już na miejscu i gotowe do odbioru:</p>
//           <ul style="padding-left: 20px; border-left: 3px solid #1a73e8; background-color: #f8f9fa; list-style: none;">
//             ${itemsHtml}
//           </ul>
//           <p>Pozdrawiamy,<br>Dział Dostaw</p>
//         </div>`;
      
//       MailApp.sendEmail({ to: personData.email, subject: subject, htmlBody: body, name: "Asystent Zamówień" });
//     }
//   }

//   // Krok 3: Przetwórz każdy wiersz (statystyki, historia) i usuń go
//   for (let i = rowsToProcess.length - 1; i >= 0; i--) {
//     const item = rowsToProcess[i];
//     const orderId = item.rowData[COL_FOR_SOMEONE.ID];
//     const supplierName = item.rowData[COL_FOR_SOMEONE.SUPPLIER];
    
//     const historyRowIndex = findRowIndexById_(historySheet, orderId, COL_HISTORY_INDIVIDUAL.ID);
//     if (historyRowIndex !== -1) {
//       const deliveryDate = new Date();
//       historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.STATUS + 1).setValue("Zrealizowane");
//       historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.DELIVERY_DATE + 1).setValue(deliveryDate).setNumberFormat("yyyy-mm-dd");
      
//       const historyData = historySheet.getRange(historyRowIndex, 1, 1, historySheet.getLastColumn()).getValues()[0];
//       const orderDate = fromSerialToJSDate(historyData[COL_HISTORY_INDIVIDUAL.ACTION_DATE]);

//       if (supplierName && orderDate) {
//         const deliveryDays = Math.round((deliveryDate.getTime() - orderDate.getTime()) / (1000 * 60 * 60 * 24));
//         if (deliveryDays >= 0) {
//           updateSupplierStats_(statsSheet, supplierName, deliveryDays);
//         }
//       }
//     }
//     sheet.deleteRow(item.rowIndex);
//   }
  
//   sortForSomeoneSheet_();
//   updatePodsumowanie();
//   Logger.log(`Zakończono przetwarzanie ${rowsToProcess.length} pozycji.`);
// }


// --- NOWA FUNKCJA POMOCNICZA DO AKTUALIZACJI STATYSTYK ---
function updateSupplierStats_(statsSheet, supplierName, deliveryDays, orderType) {
  const supplierColumnValues = statsSheet.getRange("A2:A" + statsSheet.getLastRow()).getValues();
  let supplierRow = -1;
  // Pętla szuka istniejącego dostawcy
  for (let i = 0; i < supplierColumnValues.length; i++) {
    if (supplierColumnValues[i][0] == supplierName) {
      supplierRow = i + 2; // +2, bo zakres zaczyna się od wiersza 2
      break;
    }
  }

  const isMainOrder = (orderType === "Główne");

  if (supplierRow !== -1) { // Dostawca już istnieje w statystykach
    const sumCol = isMainOrder ? 2 : 5;
    const countCol = isMainOrder ? 3 : 6;
    const avgCol = isMainOrder ? 4 : 7;
    
     // Pobieramy obecne wartości, upewniając się, że są liczbami
     const sumValue = statsSheet.getRange(supplierRow, sumCol).getValue();
     const countValue = statsSheet.getRange(supplierRow, countCol).getValue();
     const currentSum = (sumValue !== null && sumValue !== undefined && !isNaN(sumValue)) ? Number(sumValue) : 0;
     const currentCount = (countValue !== null && countValue !== undefined && !isNaN(countValue)) ? Number(countValue) : 0;
    
    const newSum = currentSum + deliveryDays;
    const newCount = currentCount + 1;
    const newAvg = Math.round(newSum / newCount);

    statsSheet.getRange(supplierRow, sumCol).setValue(newSum);
    statsSheet.getRange(supplierRow, countCol).setValue(newCount);
    statsSheet.getRange(supplierRow, avgCol).setValue(newAvg);
    statsSheet.getRange(supplierRow, 8).setValue(new Date()); // Kolumna H - Ostatnia aktualizacja
  } else { // Nowy dostawca - to jest główna poprawka
    let newRowData;
    if (isMainOrder) {
      // Wypełniamy tylko sekcję GŁÓWNE, reszta jest pusta (null)
      newRowData = [supplierName, deliveryDays, 1, deliveryDays, null, null, null, new Date()];
    } else { // Zamówienie POBOCZNE
      // Wypełniamy tylko sekcję POBOCZNE, reszta jest pusta (null)
      newRowData = [supplierName, null, null, null, deliveryDays, 1, deliveryDays, new Date()];
    }
    statsSheet.appendRow(newRowData);
  }
}

function resetScriptCache() {
  scriptCache = { ss: null, settingsData: null, settingsDict: null, summaryColors: null, vacations: null, user: null };
}

function getActiveSs() {
  if (!scriptCache.ss) scriptCache.ss = SpreadsheetApp.getActiveSpreadsheet();
  return scriptCache.ss;
}

function getSummaryColors() {
    const ss = getActiveSs();
    const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
    if (!summarySheet) {
        Logger.log("Nie znaleziono arkusza PODSUMOWANIE, używam domyślnych kolorów.");
        return COLORS;
    }
    try {
        const backgrounds = summarySheet.getRange("P3:P7").getBackgrounds();
        const isValidColor = (color) => color && color.toLowerCase() !== '#ffffff';
        return {
            expired: isValidColor(backgrounds[0][0]) ? backgrounds[0][0] : COLORS.EXPIRED,
            today: isValidColor(backgrounds[1][0]) ? backgrounds[1][0] : COLORS.TODAY,
            tomorrow: isValidColor(backgrounds[2][0]) ? backgrounds[2][0] : COLORS.TOMORROW,
            thisWeek: isValidColor(backgrounds[3][0]) ? backgrounds[3][0] : COLORS.THIS_WEEK,
            forSomeone: isValidColor(backgrounds[4][0]) ? backgrounds[4][0] : COLORS.FOR_SOMEONE,
            forSomeoneText: COLORS.FOR_SOMEONE_TEXT,
            vacationWarning: COLORS.vacationWarning,
        };
    } catch (e) {
        Logger.log("Błąd pobierania kolorów z PODSUMOWANIA. Używam domyślnych. Błąd: " + e.message);
        return COLORS;
    }
}

function getVacationData() {
    if (!scriptCache.vacations) {
        const vacationSheet = getActiveSs().getSheetByName(SHEET_NAMES.VACATIONS);
        const vacationData = {};
        if (vacationSheet && vacationSheet.getLastRow() > 1) {
            const values = vacationSheet.getRange(2, 1, vacationSheet.getLastRow() - 1, 5).getValues();
            values.forEach(row => {
                const supplier = String(row[COL_VACATIONS.SUPPLIER]).trim();
                const status = String(row[COL_VACATIONS.STATUS]).trim().toLowerCase();
                if (supplier && status === 'aktywny') {
                    if (!vacationData[supplier]) { vacationData[supplier] = []; }
                    vacationData[supplier].push({
                        start: fromSerialToJSDate(row[COL_VACATIONS.START_DATE]),
                        end: fromSerialToJSDate(row[COL_VACATIONS.END_DATE]),
                        lastOrder: fromSerialToJSDate(row[COL_VACATIONS.LAST_ORDER_DATE])
                    });
                }
            });
        }
        scriptCache.vacations = vacationData;
    }
    return scriptCache.vacations;
}

function fromSerialToJSDate(serial) {
    if (serial instanceof Date && !isNaN(serial)) return serial;
    if (typeof serial !== 'number' || isNaN(serial) || serial <= 0) return null;
    const excelEpoch = new Date(1899, 11, 30);
    const millisecondsPerDay = 24 * 60 * 60 * 1000;
    const date = new Date(excelEpoch.getTime() + serial * millisecondsPerDay);
    if (date.getFullYear() < 1900) return null;
    return date;
}

function formatDateToString(date, format = "yyyy-MM-dd") {
    if (!(date instanceof Date) || isNaN(date.getTime())) return "";
    return Utilities.formatDate(date, Session.getScriptTimeZone(), format);
}

function getRowColorForDate(dateValue) {
    if (!dateValue || !(dateValue instanceof Date) || isNaN(dateValue.getTime())) return null;
    const colors = getSummaryColors();
    
    const timeZone = Session.getScriptTimeZone();
    const todayStr = Utilities.formatDate(new Date(), timeZone, "yyyy-MM-dd");
    const rowDateStr = Utilities.formatDate(dateValue, timeZone, "yyyy-MM-dd");

    if (rowDateStr < todayStr) return colors.expired;
    if (rowDateStr === todayStr) return colors.today;

    const today = new Date(todayStr); 
    const rowDate = new Date(rowDateStr);

    const diffDays = (rowDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24);
    if (diffDays === 1) return colors.tomorrow;

    const todayDayOfWeek = (today.getDay() + 6) % 7;
    const monday = new Date(today);
    monday.setDate(today.getDate() - todayDayOfWeek);
    const sunday = new Date(monday);
    sunday.setDate(monday.getDate() + 6);
    if (rowDate >= monday && rowDate <= sunday) {
        return colors.thisWeek;
    }
    return null;
}

function calculateNextOrderDate(baseDate, intervalWeeks) {
    if (!(baseDate instanceof Date) || isNaN(baseDate.getTime()) || typeof intervalWeeks !== 'number' || isNaN(intervalWeeks) || intervalWeeks < 0) { return null; }
    const nextDate = new Date(baseDate.getTime());
    nextDate.setDate(nextDate.getDate() + intervalWeeks * 7);
    if (nextDate.getDay() === 0) nextDate.setDate(nextDate.getDate() + 1);
    if (nextDate.getDay() === 6) nextDate.setDate(nextDate.getDate() + 2);
    return nextDate;
}

function getSettingsData() {
    if (!scriptCache.settingsData) {
        const settingsSheet = getActiveSs().getSheetByName(SHEET_NAMES.SETTINGS);
        if (!settingsSheet) return null;

        const lastRow = getRealLastRow_(settingsSheet, "A");
        const lastCol = getRealLastColumn_(settingsSheet, 1);
        const data = settingsSheet.getRange(1, 1, lastRow, lastCol).getValues();
        
        const headers = data[0].map(h => String(h).toUpperCase().trim());
        for (const key in SETTINGS_COLS) {
            COL_SETTINGS[key] = headers.indexOf(SETTINGS_COLS[key]);
        }
        scriptCache.settingsData = data;
    }
    return scriptCache.settingsData;
}

function buildUstawieniaDictionary() {
    if (!scriptCache.settingsDict) {
        const settingsData = getSettingsData();
        if (!settingsData || settingsData.length < 2) return {};
        const dict = {};
        for (let i = 1; i < settingsData.length; i++) {
            const row = settingsData[i];
            const supplier = String(row[COL_SETTINGS.SUPPLIER] || "").trim();
            if (!supplier) continue;
            let intervalInWeeks = null;
            const intervalValue = row[COL_SETTINGS.INTERVAL];
            if (typeof intervalValue === 'number' && intervalValue > 0) {
                intervalInWeeks = intervalValue;
            } else if (typeof intervalValue === 'string' && intervalValue.trim() !== '') {
                const lower = intervalValue.toLowerCase();
                const num = parseFloat(lower);
                if (lower.includes("miesiąc")) intervalInWeeks = num * 4.345;
                else if (lower.includes("kwartał")) intervalInWeeks = 13;
                else if (lower.includes("pół roku")) intervalInWeeks = 26;
                else if (lower.includes("rok")) intervalInWeeks = 52;
                else if (!isNaN(num) && num > 0) intervalInWeeks = num;
            }
            dict[supplier] = {
                interval: (intervalInWeeks && !isNaN(intervalInWeeks)) ? Math.round(intervalInWeeks) : null,
                location: String(row[COL_SETTINGS.LOCATION] || "").trim(),
                notes: String(row[COL_SETTINGS.NOTES] || "").trim(),
                mails: String(row[COL_SETTINGS.MAILS] || "").trim(),
                 statsMode: (() => {
                   const mode = String(row[COL_SETTINGS.STATS] || "ŁĄCZNIE").trim().toUpperCase();
                   return (mode === "OSOBNO" || mode === "ŁĄCZNIE") ? mode : "ŁĄCZNIE";
                 })()
            };
        }
        scriptCache.settingsDict = dict;
    }
    return scriptCache.settingsDict;
}


function findSupplierRow(supplierName, ss) {
    if (!supplierName) return null;
    const searchName = String(supplierName).trim().toUpperCase();
    for (const sheetName of SHEET_NAMES.TARGETS) {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) continue;
        const lastRow = sheet.getLastRow();
        if (lastRow < 2) continue;
        const supplierColumnValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < supplierColumnValues.length; i++) {
            if (String(supplierColumnValues[i][0]).trim().toUpperCase() === searchName) {
                return { sheet: sheet, rowIndex: i + 2, sheetName: sheetName };
            }
        }
    }
    return null;
}

function findRowIndexById_(sheet, idToFind, idColumnIndex) {
    if (!sheet || !idToFind) return -1;
    const idColumnValues = sheet.getRange(2, idColumnIndex + 1, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < idColumnValues.length; i++) {
        if (String(idColumnValues[i][0]).trim() === String(idToFind).trim()) {
            return i + 2;
        }
    }
    return -1;
}

function findSectionHeaderRow_(sheet, headerText) {
  const data = sheet.getRange("A1:A" + sheet.getLastRow()).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === headerText) {
      return i + 1;
    }
  }
  return -1;
}

function findForSomeoneRowById_(orderId) {
    const ss = getActiveSs();
    const sheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
    if (!sheet || !orderId) return null;
    const idColumn = sheet.getRange(1, COL_FOR_SOMEONE.ID + 1, sheet.getLastRow(), 1).getValues();
    for (let i = 1; i < idColumn.length; i++) {
        if (String(idColumn[i][0]).trim() === String(orderId).trim()) {
            return sheet.getRange(i + 1, 1, 1, sheet.getLastColumn()).getValues()[0];
        }
    }
    return null;
}

function deleteForSomeoneRowById_(orderId) {
  const ss = getActiveSs();
  const sheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  if (!sheet || !orderId) return;
  const idColumn = sheet.getRange(1, COL_FOR_SOMEONE.ID + 1, sheet.getLastRow(), 1).getValues();
  for (let i = idColumn.length - 1; i >= 1; i--) {
    if (String(idColumn[i][0]).trim() === String(orderId).trim()) {
      sheet.deleteRow(i + 1);
      return;
    }
  }
}

function formatContactNote(note, contact) {
    const upperNote = String(note || "").toUpperCase();
    const lowerContact = String(contact || "").toLowerCase().trim();
    if (upperNote.includes("MAILOWO") && lowerContact.includes("@")) {
        return `=HYPERLINK("mailto:${lowerContact}"; "MAILOWO")`;
    } else if (upperNote.includes("PRZEZ INTERNET") && lowerContact.startsWith("http")) {
        return `=HYPERLINK("${lowerContact}"; "INTERNETOWO")`;
    }
    return note;
}

function logNormalHistory(action, supplier, details = {}) {
  const historySheet = getActiveSs().getSheetByName(SHEET_NAMES.HISTORY_NORMAL);
  if (!historySheet) return;
  const timestamp = new Date();
  const user = scriptCache.user || Session.getActiveUser().getEmail() || "nieznany";
  if (!scriptCache.user) scriptCache.user = user;
  const newRowData = [ timestamp, user, supplier, action, details.nextDate ? formatDateToString(details.nextDate) : "-" ];
  historySheet.insertRowBefore(2);
  const newRowRange = historySheet.getRange(2, 1, 1, newRowData.length);
  newRowRange.setValues([newRowData]).setFontSize(9).setVerticalAlignment("middle");
  historySheet.setRowHeight(2, 27);
  let rowColor = COLORS.HISTORY_MAIN;
  if (action.toLowerCase().startsWith('przesunięte')) {
      rowColor = COLORS.HISTORY_SHIFT;
  }
  newRowRange.setBackground(rowColor);
}

function modifyHexColor_(hex, percent) {
  if (!hex || hex.length < 7) return hex;
  let r = parseInt(hex.slice(1, 3), 16), g = parseInt(hex.slice(3, 5), 16), b = parseInt(hex.slice(5, 7), 16);
  const amount = Math.round(2.55 * percent);
  r = Math.max(0, Math.min(255, r + amount));
  g = Math.max(0, Math.min(255, g + amount));
  b = Math.max(0, Math.min(255, b + amount));
  const toHex = n => n.toString(16).padStart(2, '0');
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}

function showToast(message, title = "Informacja", timeout = 4) {
    SpreadsheetApp.getActiveSpreadsheet().toast(message, title, timeout);
}

/**
 * ULEPSZONA funkcja toast z automatycznym typem i ikonami
 */
function showSmartToast(message, type = "info", timeout = 4) {
  const icons = {
    success: "✅",
    error: "❌", 
    warning: "⚠️",
    info: "ℹ️",
    progress: "🔄",
    complete: "🎯"
  };
  
  const titles = {
    success: "SUKCES",
    error: "BŁĄD",
    warning: "UWAGA", 
    info: "INFORMACJA",
    progress: "W TOKU",
    complete: "GOTOWE"
  };
  
  const icon = icons[type] || icons.info;
  const title = titles[type] || "INFORMACJA";
  
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `${icon} ${message}`, 
    title, 
    timeout
  );
}

/**
 * Pokazuje progress bar w toast
 */
function showProgressToast(message, current, total, timeout = 10) {
  const percentage = Math.round((current / total) * 100);
  const progressBar = "█".repeat(Math.floor(percentage / 5)) + "░".repeat(20 - Math.floor(percentage / 5));
  
  showSmartToast(
    `${message}\n${progressBar} ${percentage}% (${current}/${total})`,
    "progress",
    timeout
  );
}
function showSupplierDetails() {
  const ui = SpreadsheetApp.getUi();
  const ss = getActiveSs();
  const range = ss.getActiveSheet().getActiveRange();

  if (!range) {
    ui.alert("Zaznacz komórkę z nazwą dostawcy.");
    return;
  }
  
  // Odczytujemy pełną wartość z komórki, RAZEM z ikonką
  const fullCellValue = String(range.getValue());
  const cleanSupplierName = fullCellValue.replace(/🇵🇱 |🇪🇺 |🌐 |🌍 |🚢 /g, '').trim();

  if (!cleanSupplierName) {
    ui.alert("Zaznaczona komórka jest pusta.");
    return;
  }

  // Krok 1: Pobieranie podstawowych danych z arkusza USTAWIENIA (działa tak jak wcześniej)
  const settingsData = getSettingsData();
  if (!settingsData || settingsData.length < 2) {
    ui.alert("Brak danych w arkuszu USTAWIENIA.");
    return;
  }

  const headers = settingsData[0];
  let settingsRowData = null;
  for (let i = 1; i < settingsData.length; i++) {
    if (String(settingsData[i][COL_SETTINGS.SUPPLIER] || "").trim().toUpperCase() === cleanSupplierName.toUpperCase()) {
      settingsRowData = settingsData[i];
      break;
    }
  }

  if (!settingsRowData) {
    ui.alert(`Nie znaleziono dostawcy "${cleanSupplierName}" w USTAWIENIACH.`);
    return;
  }

  // --- NOWA LOGIKA OPARTA NA IKONKACH ---
  let lastOrderDate = "-";
  let nextOrderDate = "-";

  // Krok 2: Ustalenie właściwego arkusza na podstawie ikonki
  let targetSheetName = null;
  if (fullCellValue.startsWith('🇵🇱')) {
    targetSheetName = SHEET_NAMES.TARGETS[0]; // "POLSKA"
  } else if (fullCellValue.startsWith('🌍')) {
    targetSheetName = SHEET_NAMES.TARGETS[1]; // "ZAGRANICA"
  } else if (fullCellValue.startsWith('🚢')) {
    targetSheetName = SHEET_NAMES.TARGETS[2]; // "IMPORT"
  }

  // Krok 3: Jeśli arkusz został rozpoznany, szukaj dat tylko w nim
  if (targetSheetName) {
    const targetSheet = ss.getSheetByName(targetSheetName);
    if (targetSheet) {
      const supplierColumnValues = targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < supplierColumnValues.length; i++) {
        // Szukamy dopasowania po czystej nazwie
        if (String(supplierColumnValues[i][0]).trim().toUpperCase() === cleanSupplierName.toUpperCase()) {
          const rowIndex = i + 2;
          const targetRowData = targetSheet.getRange(rowIndex, 1, 1, targetSheet.getLastColumn()).getValues()[0];
          
          const lastDateRaw = targetRowData[COL_TARGET.ORDER_DATE];
          const nextDateRaw = targetRowData[COL_TARGET.NEXT_DATE];

          if (lastDateRaw) {
            const jsLastDate = fromSerialToJSDate(lastDateRaw);
            if (jsLastDate) lastOrderDate = formatDateToString(jsLastDate, "yyyy-MM-dd");
          }
          if (nextDateRaw) {
            const jsNextDate = fromSerialToJSDate(nextDateRaw);
            if (jsNextDate) nextOrderDate = formatDateToString(jsNextDate, "yyyy-MM-dd");
          }
          break; // Przerywamy pętlę, bo znaleźliśmy dostawcę
        }
      }
    }
  }
  // --- KONIEC NOWEJ LOGIKI ---

  // Krok 4: Budowanie i wyświetlanie okna (bez zmian)
  let html = `<div style="font-family:Roboto,Arial,sans-serif;font-size:13px;"><table style="border-collapse:collapse;min-width:350px;"><tbody>`;
  for (let i = 0; i < headers.length; i++) {
    html += `<tr><td style="border:1px solid #bbb;padding:5px 12px;background:#f5f5f5;font-weight:bold;">${headers[i]}</td><td style="border:1px solid #bbb;padding:5px 12px;">${settingsRowData[i] != null ? settingsRowData[i] : ""}</td></tr>`;
  }

  html += '<tr><td style="border:1px solid #bbb;padding:5px 12px;background:#e3f2fd;font-weight:bold;">Data ostatniego zamówienia</td><td style="border:1px solid #bbb;padding:5px 12px;">' + lastOrderDate + '</td></tr>';
  html += '<tr><td style="border:1px solid #bbb;padding:5px 12px;background:#e3f2fd;font-weight:bold;">Data następnego zamówienia</td><td style="border:1px solid #bbb;padding:5px 12px;">' + nextOrderDate + '</td></tr>';

  html += `</tbody></table></div>`;

  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(440).setHeight(38 + (headers.length + 2) * 34), `Dane dostawcy: ${cleanSupplierName}`);
}
function processSelectedOrders() {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) {
      showToast("Trwa inna operacja. Spróbuj ponownie za chwilę.", "Skrypt jest zajęty", 10);
      return;
    }
    try {
        const ss = getActiveSs();
        const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
        if (!summarySheet) return;

        const lastRow = summarySheet.getLastRow();
        if (lastRow < 3) {
            showToast("Brak zamówień do przetworzenia.");
            return;
        }

        const rangeData = summarySheet.getRange(3, 1, lastRow - 2, COL_SUMMARY.HELPER_ID + 1).getValues();
        const standardOrders = [];
        const forSomeoneOrders = [];

        for (let i = 0; i < rangeData.length; i++) {
            const row = i + 3;
            const rowData = rangeData[i];
            
            if (rowData[COL_SUMMARY.LEFT_CHECKBOX] === true) {
                const supplier = rowData[COL_SUMMARY.LEFT_SUPPLIER].replace(/🇵🇱 |🇪🇺 |🌐 |🌍 |🚢 /g, '').trim();
                const isForSomeone = String(rowData[COL_SUMMARY.LEFT_SHIFT]).trim() === "[DLA KOGOŚ]";
                const order = { rowIndex: row, supplier: supplier, isLeftTable: true };
                if (isForSomeone) forSomeoneOrders.push(order);
                else standardOrders.push(order);
            }
            if (rowData[COL_SUMMARY.RIGHT_CHECKBOX] === true) {
                const supplier = rowData[COL_SUMMARY.RIGHT_SUPPLIER].replace(/🇵🇱 |🇪🇺 |🌐 |🌍 |🚢 /g, '').trim();
                const order = { rowIndex: row, supplier: supplier, isLeftTable: false };
                standardOrders.push(order);
            }
        }

        if (standardOrders.length === 0 && forSomeoneOrders.length === 0) {
            showToast("Nie zaznaczono żadnych zamówień.");
            return;
        }

        let forSomeoneOrderType = null;
        if (forSomeoneOrders.length > 0) {
            const ui = SpreadsheetApp.getUi();
            const prompt = 'Zaznaczono zamówienia indywidualne. Jak chcesz je przetworzyć?\n\n"Tak" = GŁÓWNE\n"Nie" = POBOCZNE';
            const response = ui.alert("Wybierz typ zamówienia indywidualnego", prompt, ui.ButtonSet.YES_NO_CANCEL);

            if (response === ui.Button.YES) { forSomeoneOrderType = "GŁÓWNE"; }
            else if (response === ui.Button.NO) { forSomeoneOrderType = "POBOCZNE"; }
            else { showToast("Operacja masowa anulowana."); return; }
        }

        let processedCount = 0;
        
        standardOrders.forEach(order => {
            const statusCol = order.isLeftTable ? COL_SUMMARY.LEFT_STATUS + 1 : COL_SUMMARY.RIGHT_STATUS + 1;
            const event = { range: summarySheet.getRange(order.rowIndex, statusCol), value: "ZAMÓWIONE", oldValue: "-" };
            handleSummaryEdit(event, true);
            processedCount++;
        });

        if (forSomeoneOrderType) {
            forSomeoneOrders.forEach(order => {
                const statusCol = COL_SUMMARY.LEFT_STATUS + 1;
                const event = { range: summarySheet.getRange(order.rowIndex, statusCol), value: forSomeoneOrderType, oldValue: "-" };
                handleSummaryEdit(event, true);
                processedCount++;
            });
        }

        if (processedCount > 0) {
            updatePodsumowanie();
            showToast(`Przetworzono ${processedCount} zaznaczonych zamówień.`);
        }
    } finally {
        lock.releaseLock();
    }
}

/**
 * Wyświetla okno z prośbą o potwierdzenie przed uruchomieniem pełnej synchronizacji.
 */
function confirmAndRunSyncData() {
  const ui = SpreadsheetApp.getUi();
  const message = "Ta operacja całkowicie przebuduje arkusze POLSKA, ZAGRANICA i IMPORT na podstawie danych z USTAWIENIEŃ.\n\n" +
                  "Proces może potrwać kilkanaście sekund, a w tym czasie inne operacje (jak składanie zamówień) będą zablokowane.\n\n" +
                  "Czy na pewno chcesz kontynuować?";
  const response = ui.alert("Potwierdzenie synchronizacji", message, ui.ButtonSet.OK_CANCEL);

  if (response == ui.Button.OK) {
    syncData();
  } else {
    showToast("Synchronizacja anulowana przez użytkownika.");
  }
}
/**
 * Sortuje arkusz HISTORIA INDYWIDUALNE według statusu, a następnie daty.
 */
function sortIndividualHistorySheet_() {
  const sheet = getActiveSs().getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  if (!sheet || sheet.getLastRow() < 3) return; // Nie sortuj, jeśli nie ma co najmniej dwóch wpisów

  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
  range.sort([
    { column: COL_HISTORY_INDIVIDUAL.STATUS + 1, ascending: true }, // "Nowe", "Zamówione", "Zrealizowane"
    { column: COL_HISTORY_INDIVIDUAL.ACTION_DATE + 1, ascending: false } // Najnowsze na górze w ramach statusu
  ]);
  showToast("Historia indywidualna została posortowana.");
}
/**
 * Sortuje arkusz DLA KOGOŚ według dostawcy i osoby, a następnie go formatuje.
 */
function sortForSomeoneSheet_() {
  const sheet = getActiveSs().getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  if (!sheet || sheet.getLastRow() < 2) return;

  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
  
  range.sort([
    { column: COL_FOR_SOMEONE.SUPPLIER + 1, ascending: true },
    { column: COL_FOR_SOMEONE.PERSON + 1, ascending: true }
  ]);
  
  // Zastosuj formatowanie po posortowaniu
  formatForSomeoneSheet_(); 
  
  // Pogrubienie kolumn B (Dostawca) i F (Osoba) dla całego arkusza
  sheet.getRange("B2:B").setFontWeight("bold");
  sheet.getRange("F2:F").setFontWeight("bold");

  showToast(`Arkusz "${SHEET_NAMES.FOR_SOMEONE}" został posortowany i sformatowany.`);
}
/**
 * Stosuje naprzemiennie predefiniowane kolory tła dla grup dostawców.
 */
function formatForSomeoneSheet_() {
  const sheet = getActiveSs().getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  if (!sheet || sheet.getLastRow() < 2) return;

  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
  const values = range.getValues();
  const newBackgrounds = [];
  
  const pastelColors = ["#fce8e6", "#fef7e0", "#e6f4ea", "#e8f0fe", "#f3e8fd", "#e0f2f1"];
  let colorIndex = 0;
  let lastSupplier = "";
  let currentColor = "#ffffff";

  // Ustal kolor startowy na podstawie pierwszego dostawcy z listy
  if (values.length > 0 && values[0][COL_FOR_SOMEONE.SUPPLIER]) {
    lastSupplier = values[0][COL_FOR_SOMEONE.SUPPLIER];
    currentColor = pastelColors[colorIndex];
  }

  values.forEach(row => {
    const supplier = row[COL_FOR_SOMEONE.SUPPLIER];
    if (supplier) {
      if (supplier !== lastSupplier) {
        // Zmień kolor dla nowego dostawcy
        colorIndex = (colorIndex + 1) % pastelColors.length;
        currentColor = pastelColors[colorIndex];
        lastSupplier = supplier;
      }
      newBackgrounds.push(new Array(range.getNumColumns()).fill(currentColor));
    } else {
      // Dla pustych wierszy zostaw białe tło
      newBackgrounds.push(new Array(range.getNumColumns()).fill("#ffffff"));
    }
  });

  if (newBackgrounds.length > 0) {
    range.setBackgrounds(newBackgrounds);
  }
}
function showVacationGuide() {
  const htmlContent = `
  <!DOCTYPE html><html><head><base target="_top">
  <style> body { font-family: Roboto, Arial, sans-serif; line-height: 1.6; padding: 10px 25px; color: #333; } h2 { color: #1a73e8; font-size: 18px; border-bottom: 2px solid #f1f1f1; padding-bottom: 10px;} h3 { color: #333; font-size: 15px; margin-top: 20px; } p, li { font-size: 14px; } code { background-color: #f1f1f1; padding: 2px 5px; border-radius: 4px; font-family: "Consolas", "Courier New", monospace; border: 1px solid #ddd; } strong { color: #000; } ul { list-style-type: disc; padding-left: 20px; } .example { background-color: #fafafa; border-left: 3px solid #1a73e8; padding: 10px; margin: 10px 0; } </style>
  </head>
  <body>
    <h2>Instrukcja Obsługi Systemu Urlopowego 🏖️</h2>
    <p>System automatycznie zarządza terminami zamówień w okresach, gdy Twoi dostawcy mają urlop, aby uniknąć zamawiania towaru do zamkniętej firmy.</p>
    <h3>1. Konfiguracja w arkuszu "URLOPY"</h3>
    <p>Wszystkie dane o urlopach wprowadzasz w arkuszu <strong>URLOPY</strong>. Aby urlop był brany pod uwagę, w kolumnie <code>STATUS</code> musi być wybrana opcja <strong>"Aktywny"</strong>.</p>
    <p class="example"><strong>Ważne:</strong> Po dodaniu nowego urlopu zawsze uruchom z menu <code>Narzędzia Zamówień -> Synchronizuj Dane</code>, aby system uwzględnił zmiany.</p>
    <h3>2. Jak system reaguje na konflikty?</h3>
    <p>Gdy obliczony termin zamówienia koliduje z urlopem, system reaguje na jeden z dwóch sposobów:</p>
    <ul>
      <li><strong>Dostawcy z "POLSKI" / "IMPORT":</strong> Termin jest automatycznie <strong>przesuwany na dzień po</strong> powrocie dostawcy.</li>
      <li><strong>Dostawcy z "ZAGRANICY":</strong> Termin jest automatycznie <strong>przyspieszany (cofany)</strong> do daty z kolumny <code>ZAMÓWIENIE NAJPÓŹNIEJ DO</code>.</li>
    </ul>
    <h3>3. Powiadomienia w "Podsumowaniu"</h3>
    <p>O każdej zmianie system poinformuje Cię w kolumnie "MOJE UWAGI", podświetlając ją na specjalny, przyciemniony kolor. Możliwe komunikaty to:</p>
    <ul>
      <li><code>OSTATNIE ZAMÓWIENIE PRZED URLOPEM!</code></li>
      <li><code>Termin przyspieszony (urlop)</code></li>
      <li><code>Termin przesunięty (urlop)</code></li>
    </ul>
    <h3>4. Ręczne Przesunięcia</h3>
    <p>Jeśli sam spróbujesz przesunąć zamówienie na datę, która koliduje z urlopem, pojawi się okno <strong>"Konflikt z urlopem!"</strong>, które zapyta Cię o zgodę na automatyczną korektę terminu.</p>
  </body></html>
  `;
  const html = HtmlService.createHtmlOutput(htmlContent).setWidth(700).setHeight(550);
  SpreadsheetApp.getUi().showModalDialog(html, 'Jak działa System Urlopowy?');
}
/**
 * Generuje i wysyła cotygodniowy, rozbudowany raport mailowy z podsumowaniem zamówień.
 */
function sendWeeklySummaryEmail() {
  if (!EMAIL_RECIPIENTS || EMAIL_RECIPIENTS === "filip.naskret@mikran.com, aleksandra.stupczynska@mikran.com, pawel.nowak@mikran.com") {
    Logger.log("Brak zdefiniowanych odbiorców email. Przerwano wysyłanie raportu.");
    return;
  }

  const ss = getActiveSs();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // --- Definicje zakresów dat ---
  const dayOfWeek = (today.getDay() + 6) % 7; // Poniedziałek = 0, Niedziela = 6
  const currentMonday = new Date(today);
  currentMonday.setDate(today.getDate() - dayOfWeek);
  const currentSunday = new Date(currentMonday);
  currentSunday.setDate(currentMonday.getDate() + 6);
  
  const prevMonday = new Date(currentMonday);
  prevMonday.setDate(currentMonday.getDate() - 7);
  const prevSunday = new Date(currentSunday);
  prevSunday.setDate(currentSunday.getDate() - 7);
  prevSunday.setHours(23, 59, 59, 999); // Upewnij się, że obejmuje cały dzień

  // --- 1. Zbieranie danych o wszystkich zamówieniach (standardowych i indywidualnych) ---
  const allTargetData = [];
  SHEET_NAMES.TARGETS.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return;
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, COL_TARGET.VACATION_NOTE + 1).getValues();
    data.forEach(row => {
      const supplier = String(row[COL_TARGET.SUPPLIER] || "").trim();
      const nextDate = fromSerialToJSDate(row[COL_TARGET.NEXT_DATE]);
      if (supplier && nextDate) {
        let flag = '';
        if (sheetName === "POLSKA") flag = '🇵🇱 ';
        else if (sheetName === "ZAGRANICA") flag = '🌍 ';
        else if (sheetName === "IMPORT") flag = '🚢 ';
        allTargetData.push({
          supplier: flag + supplier, date: nextDate,
          vacationNote: row[COL_TARGET.VACATION_NOTE]
        });
      }
    });
  });

  // --- 2. Analiza danych historycznych i bieżących ---
  const historyIndividualSheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  const historyNormalSheet = ss.getSheetByName(SHEET_NAMES.HISTORY_NORMAL);
  
  let openIndividualOrders = [];
  let uniqueSalesPeople = new Set();
  let newLastWeek = 0;
  let completedLastWeek = 0;

  if (historyIndividualSheet && historyIndividualSheet.getLastRow() > 1) {
    const individualData = historyIndividualSheet.getRange(2, 1, historyIndividualSheet.getLastRow() - 1, 11).getValues();
    individualData.forEach(row => {
      const status = String(row[COL_HISTORY_INDIVIDUAL.STATUS]).trim();
      const creationDate = fromSerialToJSDate(row[COL_HISTORY_INDIVIDUAL.ACTION_DATE]);
      const deliveryDate = fromSerialToJSDate(row[COL_HISTORY_INDIVIDUAL.DELIVERY_DATE]);

      if (status.toUpperCase() === "NOWE") {
        const supplier = String(row[COL_HISTORY_INDIVIDUAL.SUPPLIER]).trim();
        const person = String(row[COL_HISTORY_INDIVIDUAL.FOR_WHOM]).trim();
        openIndividualOrders.push({
          supplier: supplier, person: person,
          item: `- ${row[COL_HISTORY_INDIVIDUAL.PRODUCTS]} (${row[COL_HISTORY_INDIVIDUAL.QUANTITY] || 'b.d.'})`
        });
        uniqueSalesPeople.add(person);
      }
      if (creationDate >= prevMonday && creationDate <= prevSunday) {
        newLastWeek++;
      }
      if (deliveryDate && deliveryDate >= prevMonday && deliveryDate <= prevSunday) {
        completedLastWeek++;
      }
    });
  }

  let standardOrdersProcessedLastWeek = 0;
  if (historyNormalSheet && historyNormalSheet.getLastRow() > 1) {
    const normalData = historyNormalSheet.getRange(2, 1, historyNormalSheet.getLastRow() - 1, 4).getValues();
    normalData.forEach(row => {
      const actionDate = fromSerialToJSDate(row[COL_HISTORY_NORMAL.ACTION_DATE]);
      if (actionDate >= prevMonday && actionDate <= prevSunday) {
        const action = String(row[COL_HISTORY_NORMAL.ACTION]).toLowerCase();
        if (action.includes("zamówione")) {
            standardOrdersProcessedLastWeek++;
        }
      }
    });
  }

  // --- 3. Filtrowanie i sortowanie danych do raportu ---
  const overdueOrders = allTargetData.filter(o => o.date < today).sort((a, b) => a.date - b.date);
  const thisWeekOrders = allTargetData.filter(o => o.date >= currentMonday && o.date <= currentSunday).sort((a, b) => a.date - b.date);

  // Grupowanie otwartych zamówień "Dla Kogoś"
  const forSomeoneGroups = {};
  openIndividualOrders.forEach(order => {
    const key = `${order.supplier}|${order.person}`;
    if (!forSomeoneGroups[key]) {
      forSomeoneGroups[key] = { supplier: order.supplier, person: order.person, items: [] };
    }
    forSomeoneGroups[key].items.push(order.item);
  });

  // --- 4. Budowanie treści HTML maila ---
  const subject = `Podsumowanie zamówień na tydzień (${formatDateToString(currentMonday, "dd.MM")} - ${formatDateToString(currentSunday, "dd.MM")})`;
  let body = `<div style="font-family: Roboto, Arial, sans-serif; font-size: 14px; color: #333;">
      <h2>Podsumowanie zamówień na nadchodzący tydzień</h2>`;

  // Sekcja: Kluczowe statystyki
  body += `<div style="background-color:#f8f9fa; border:1px solid #e8eaed; padding:12px; border-radius:8px; margin-bottom:20px;">
              <h4 style="margin:0 0 10px 0; font-size:13px; color:#5f6368;">STATYSTYKI NA TEN TYDZIEŃ</h4>
              <ul style="margin:0; padding-left:20px; font-size:14px;">
                <li>Zaplanowane zamówienia standardowe: <b>${thisWeekOrders.length}</b></li>
                <li>Otwarte pozycje "Dla Kogoś": <b>${openIndividualOrders.length}</b></li>
                <li>Liczba handlowców z otwartymi zgłoszeniami: <b>${uniqueSalesPeople.size}</b></li>
              </ul>
           </div>`;

  // Sekcja: Zamówienia po terminie (tylko jeśli istnieją)
  if (overdueOrders.length > 0) {
    body += `<div style="border:2px solid #d93025; background-color:#fce8e6; padding:12px; border-radius:8px; margin-bottom:20px;">
              <h3 style="margin:0 0 10px 0; color:#c5221f;">PILNE: Zamówienia po terminie</h3><ul style="list-style-type: none; padding-left: 0; margin:0;">`;
    overdueOrders.forEach(order => {
      body += `<li style="padding: 5px 0;">- ${order.supplier} (planowana data: ${formatDateToString(order.date, "dd.MM.yyyy")})</li>`;
    });
    body += `</ul></div>`;
  }

  if (thisWeekOrders.length > 0) {
    body += `<h3>Zamówienia do zrealizowania w tym tygodniu:</h3><ul style="list-style-type: none; padding-left: 0;">`;
    const dayNames = ["Niedz", "Pon", "Wt", "Śr", "Czw", "Pt", "Sob"];
    thisWeekOrders.forEach(order => {
      let vacationText = '';
      if (order.vacationNote === 'OSTATNIE_ZAMOWIENIE') vacationText = ' <strong style="color: #c9302c;">- OSTATNIE ZAMÓWIENIE PRZED URLOPEM!</strong>';
      body += `<li style="padding: 5px 0;">(${dayNames[order.date.getDay()]} ${formatDateToString(order.date, "dd.MM")}) - ${order.supplier}${vacationText}</li>`;
    });
    body += `</ul>`;
  } else {
    body += `<p>Brak zaplanowanych standardowych zamówień na ten tydzień.</p>`;
  }

  const forSomeoneGroupsKeys = Object.keys(forSomeoneGroups);
  if (forSomeoneGroupsKeys.length > 0) {
    body += `<hr style="border: 1px solid #f1f1f1; margin-top: 20px;"><h3>Otwarte zamówienia indywidualne ("Dla Kogoś"):</h3>`;
    forSomeoneGroupsKeys.sort().forEach(key => {
        const group = forSomeoneGroups[key];
        body += `<div style="margin-bottom: 15px;">`;
        body += `<p style="margin-bottom: 5px;"><b>${group.supplier}</b> dla: ${group.person}</p>`;
        body += `<ul style="margin-top: 0; padding-left: 20px; font-size: 13px; color: #555;">`;
        group.items.forEach(item => { body += `<li>${item}</li>`; });
        body += `</ul></div>`;
    });
  }
  
  // Sekcja: Podsumowanie ubiegłego tygodnia
  body += `<hr style="border: 1px solid #f1f1f1; margin-top: 20px;">
           <div style="background-color:#f8f9fa; border:1px solid #e8eaed; padding:12px; border-radius:8px; margin-top:20px;">
              <h4 style="margin:0 0 10px 0; font-size:13px; color:#5f6368;">PODSUMOWANIE UBIEGŁEGO TYGODNIA (${formatDateToString(prevMonday, "dd.MM")} - ${formatDateToString(prevSunday, "dd.MM")})</h4>
              <ul style="margin:0; padding-left:20px; font-size:14px;">
                <li>Zrealizowano zamówień standardowych: <b>${standardOrdersProcessedLastWeek}</b></li>
                <li>Dodano nowych zgłoszeń "Dla Kogoś": <b>${newLastWeek}</b></li>
                <li>Zakończono zamówień "Dla Kogoś" (dostarczone): <b>${completedLastWeek}</b></li>
              </ul>
           </div>`;

  body += `<p style="text-align: center; margin-top: 25px;">
        <a href="${ss.getUrl()}" style="background-color: #1a73e8; color: white; padding: 12px 20px; text-decoration: none; border-radius: 5px;">&gt;&gt; Otwórz arkusz zamówień &lt;&lt;</a>
      </p></div>`;

  MailApp.sendEmail({
    to: EMAIL_RECIPIENTS, subject: subject,
    htmlBody: body, name: "Asystent Zamówień"
  });

  Logger.log("Wysłano rozbudowany, cotygodniowy raport mailowy.");
}



/**
 * Pobiera listę sprzedawców i ich emaili z arkusza SPRZEDAŻ.
 * @returns {Array} Tablica obiektów [{name: 'Imię', email: 'email@...'}]
 */
function getSalesPeople_() {
  if (!scriptCache.salesPeople) {
    const sheet = getActiveSs().getSheetByName(SHEET_NAMES.SALES);
    if (!sheet || sheet.getLastRow() < 2) {
      scriptCache.salesPeople = [];
      return [];
    }
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    const people = data.map(row => ({ name: String(row[0]).trim(), email: String(row[1]).trim() }))
                       .filter(p => p.name && p.email);
    scriptCache.salesPeople = people;
  }
  return scriptCache.salesPeople;
}

/**
 * Generuje i wysyła spójne, estetyczne raporty mailowe do sprzedawców.
 * Inteligentnie dobiera średni czas dostawy oraz dodaje etykietę o typie zamówienia
 * dla każdej pozycji z osobna.
 */
function sendDailyStatusToSales() {
  const today = new Date();
  const dayOfWeek = Utilities.formatDate(today, Session.getScriptTimeZone(), 'u'); 
  if (dayOfWeek == '6' || dayOfWeek == '7') {
    Logger.log("Jest weekend - wstrzymano wysyłanie codziennych statusów do handlowców.");
    return;
  }

  if (!EMAIL_RECIPIENTS || EMAIL_RECIPIENTS === "WPISZ_TUTAJ_SWÓJ_ADRES_EMAIL") {
    Logger.log("Brak zdefiniowanych odbiorców email. Przerwano wysyłanie raportu.");
    return;
  }

  const ss = getActiveSs();
  const salesPeople = getSalesPeople_();
  if (!salesPeople || salesPeople.length === 0) {
    Logger.log("Brak zdefiniowanych sprzedawców w arkuszu SPRZEDAŻ. Przerwano wysyłanie raportów.");
    return;
  }
  
  const settingsDict = buildUstawieniaDictionary();
  const statsSheet = ss.getSheetByName("STATYSTYKI DOSTAW");
  const deliveryStats = {};
  if (statsSheet && statsSheet.getLastRow() > 1) {
    const statsData = statsSheet.getRange(2, 1, statsSheet.getLastRow() - 1, 7).getValues();
    statsData.forEach(row => {
      const supplier = row[0];
      if (supplier) {
        deliveryStats[supplier] = {
          sumG: row[1], countG: row[2], avgG: row[3],
          sumP: row[4], countP: row[5], avgP: row[6]
        };
      }
    });
  }

  const pendingOrders = {};
  const forSomeoneSheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  if (forSomeoneSheet && forSomeoneSheet.getLastRow() > 1) {
    const data = forSomeoneSheet.getRange(2, 1, forSomeoneSheet.getLastRow() - 1, 9).getValues();
    data.forEach(row => {
      const person = String(row[COL_FOR_SOMEONE.PERSON]).trim();
      const supplier = String(row[COL_FOR_SOMEONE.SUPPLIER]).trim();
      const orderId = String(row[COL_FOR_SOMEONE.ID]).trim();

      let orderType = 'Poboczne';
      const historyRowIndex = findRowIndexById_(historySheet, orderId, COL_HISTORY_INDIVIDUAL.ID);
      if (historyRowIndex !== -1) {
        orderType = historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.ORDER_TYPE + 1).getValue() || 'Poboczne';
      }

      if (!pendingOrders[person]) pendingOrders[person] = {};
      if (!pendingOrders[person][supplier]) pendingOrders[person][supplier] = [];
      
      const creationDate = fromSerialToJSDate(row[COL_FOR_SOMEONE.DATE]);
      let itemDesc = `${row[COL_FOR_SOMEONE.PRODUCTS]}`;
      const symbol = String(row[COL_FOR_SOMEONE.SYMBOL] || '');
      if (symbol && symbol.trim() !== '-') itemDesc += ` (Symbol: <b>${symbol}</b>)`;
      itemDesc += ` - Ilość: ${row[COL_FOR_SOMEONE.QUANTITY] || 'b.d.'}`;
      
      pendingOrders[person][supplier].push({ date: creationDate, desc: itemDesc, type: orderType });
    });
  }

  const newRequests = {};
  if (historySheet && historySheet.getLastRow() > 1) {
    const data = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 11).getValues();
    data.forEach(row => {
      const status = String(row[COL_HISTORY_INDIVIDUAL.STATUS]).trim();
      if (status === "Nowe") {
        const person = String(row[COL_HISTORY_INDIVIDUAL.FOR_WHOM]).trim();
        const supplier = String(row[COL_HISTORY_INDIVIDUAL.SUPPLIER]).trim();
        if (!newRequests[person]) newRequests[person] = {};
        if (!newRequests[person][supplier]) newRequests[person][supplier] = [];
        
        let itemDesc = `${row[COL_HISTORY_INDIVIDUAL.PRODUCTS]}`;
        const symbol = String(row[COL_HISTORY_INDIVIDUAL.SYMBOL] || '');
        if (symbol && symbol.trim() !== '-') itemDesc += ` (Symbol: <b>${symbol}</b>)`;
        itemDesc += ` - Ilość: ${row[COL_HISTORY_INDIVIDUAL.QUANTITY] || 'b.d.'}`;
        newRequests[person][supplier].push({ desc: itemDesc });
      }
    });
  }

  const upcomingMainOrders = {};
  const endOfDay = new Date(today);
  endOfDay.setHours(23, 59, 59, 999);
  const monday = new Date(today);
  monday.setDate(today.getDate() - ((today.getDay() + 6) % 7));
  const friday = new Date(monday);
  friday.setDate(monday.getDate() + 4);

  SHEET_NAMES.TARGETS.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return;
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, COL_TARGET.NEXT_DATE + 1).getValues();
    data.forEach(row => {
      const supplier = String(row[COL_TARGET.SUPPLIER]).trim();
      const nextDate = fromSerialToJSDate(row[COL_TARGET.NEXT_DATE]);
      if (supplier && nextDate && nextDate.getTime() > endOfDay.getTime() && nextDate <= friday) {
        upcomingMainOrders[supplier] = `w tym tygodniu (${formatDateToString(nextDate, "dd.MM")})`;
      }
    });
  });

  salesPeople.forEach(person => {
    // Sprawdź opóźnione zamówienia - DLA KAŻDEJ OSOBY OSOBNO
    const delayedOrders = [];
    const pending = pendingOrders[person.name] || {};
    const newReqs = newRequests[person.name] || {};
    const pendingSuppliers = Object.keys(pending);
    const newSuppliers = Object.keys(newReqs);

    if (pendingSuppliers.length === 0 && newSuppliers.length === 0) return;
    
    // Oblicz statystyki osobiste
    const totalPending = pendingSuppliers.reduce((sum, supplier) => sum + pending[supplier].length, 0);
    const totalNew = newSuppliers.reduce((sum, supplier) => sum + newReqs[supplier].length, 0);
    const totalOrders = totalPending + totalNew;
    
    let body = `
      <!DOCTYPE html>
      <html>
      <head>
        <style>
          body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif; font-size: 16px; color: #3d4043; line-height: 1.6; background-color: #f5f7f9; margin: 0; padding: 20px; }
          .wrapper { max-width: 800px; margin: 0 auto; background-color: #ffffff; border: 1px solid #e5e7eb; border-radius: 8px; }
          .header { text-align: center; padding: 25px; border-bottom: 1px solid #e5e7eb;}
          .header h2 { font-size: 24px; color: #111111; margin: 0; font-weight: 600; }
          .content { padding: 10px 30px 30px 30px; }
          
          .stats-summary { display: flex; justify-content: center; align-items: center; margin: 20px 0; padding: 20px; background-color: #f8f9fa; border-radius: 8px; border: 1px solid #e5e7eb; gap: 50px; }
          .stat-item { text-align: center; flex: 0 0 auto; width: 140px; }
          .stat-number { display: block; font-size: 32px; font-weight: 700; color: #1054b1; margin-bottom: 6px; }
          .stat-label { font-size: 13px; color: #5f6368; font-weight: 500; text-transform: uppercase; letter-spacing: 0.5px; }
          
          .card { margin-top: 25px; }
          .card-title { font-size: 18px; font-weight: 600; color: #1054b1; margin: 0 0 20px 0; padding-bottom: 10px; border-bottom: 1px solid #e5e7eb;}
          .supplier-block { margin-bottom: 25px; }
          .supplier-name { font-weight: 600; font-size: 16px; margin: 0 0 10px 0; }
          ul { list-style: none; padding-left: 0; margin: 0; }
          li { padding: 12px 15px; border-radius: 6px; background-color: #f8f9fa; margin-bottom: 6px; }
          .eta { font-size: 13px; color: #1e8e3e; display: block; margin-top: 6px; font-style: normal; font-weight: 500;}
          .eta.delayed { color: #d32f2f; }
          .eta.soon { color: #1e8e3e; font-weight: 600; }
          .info-box { margin-top: 25px; padding: 15px; background-color: #f8f9fa; border: 1px solid #e8eaed; border-radius: 8px; font-size: 14px; }
          .footer { margin-top: 30px; text-align: center; font-size: 12px; color: #999999; padding: 20px; border-top: 1px solid #e5e5e5; }
          
          .alert { margin: 15px 0; padding: 12px 16px; border-radius: 6px; font-size: 14px; font-weight: 500; }
          .alert.warning { background-color: #fff3cd; border: 1px solid #ffeaa7; color: #856404; }
          .alert.info { background-color: #d1ecf1; border: 1px solid #bee5eb; color: #0c5460; }
        </style>
      </head>
      <body>
        <div class="wrapper">
          <div class="header"><h2>Status Twoich Zamówień</h2></div>
          <div class="content">
            <p>Cześć ${person.name.split(' ')[0]},</p>
            <p>Poniżej znajduje się aktualne podsumowanie Twoich zamówień indywidualnych:</p>
            
            <div class="stats-summary">
              <div class="stat-item">
                <span class="stat-number">${totalOrders}</span>
                <span class="stat-label">Wszystkie zamówienia</span>
              </div>
              <div class="stat-item">
                <span class="stat-number">${totalPending}</span>
                <span class="stat-label">W drodze</span>
              </div>
              <div class="stat-item">
                <span class="stat-number">${totalNew}</span>
                <span class="stat-label">Oczekujące</span>
              </div>
            </div>
            
            <div class="card">
              <h3 class="card-title">Zamówione (w drodze)</h3>`;
    
    if (pendingSuppliers.length > 0) {
      pendingSuppliers.forEach(supplier => {
        body += `<div class="supplier-block"><p class="supplier-name">${supplier}</p><ul>`;
        pending[supplier].forEach(item => {
          let etaHtml = '';
          const supplierSettings = settingsDict[supplier];
          const supplierStats = deliveryStats[supplier];
          
          if (item.date && supplierSettings && supplierStats) {
            let avgDays = null;
            if (supplierSettings.statsMode === 'OSOBNO') {
              const itemType = String(item.type || '').trim();
              if (itemType === 'Główne') {
                if (supplierStats.avgG && supplierStats.avgG > 0) avgDays = supplierStats.avgG;
              } else {
                // Dla 'Poboczne' i wszystkich innych przypadków
                if (supplierStats.avgP && supplierStats.avgP > 0) avgDays = supplierStats.avgP;
              }
            } else {
              const totalSum = (supplierStats.sumG || 0) + (supplierStats.sumP || 0);
              const totalCount = (supplierStats.countG || 0) + (supplierStats.countP || 0);
              if (totalCount > 0) avgDays = Math.round(totalSum / totalCount);
            }

            if (avgDays !== null) {
              // Oblicz datę ETA uwzględniając dni robocze
              const etaDate = calculateBusinessDate(item.date, avgDays);
            const dayNames = ["niedziela", "poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota"];
              
              // Sprawdź czy zamówienie jest opóźnione - UWZGLĘDNIJ WEEKENDY
              const daysSinceOrder = Math.round((today.getTime() - item.date.getTime()) / (1000 * 60 * 60 * 24));
              const businessDaysSinceOrder = calculateBusinessDays(item.date, today);
              const isDelayed = businessDaysSinceOrder > avgDays;
              
              if (isDelayed) {
                const daysOverdue = businessDaysSinceOrder - avgDays;
                delayedOrders.push({ supplier, item: item.desc, daysOverdue: daysOverdue });
                etaHtml = `<span class="eta delayed">⚠️ Opóźnione o ${daysOverdue} dni roboczych (planowane: ${dayNames[etaDate.getDay()]}, ${formatDateToString(etaDate, "dd.MM.yyyy")})</span>`;
              } else if (businessDaysSinceOrder >= avgDays - 1) {
                etaHtml = `<span class="eta soon">⏰ Dostawa wkrótce: <b>${dayNames[etaDate.getDay()]}, ${formatDateToString(etaDate, "dd.MM.yyyy")}</b></span>`;
              } else {
            etaHtml = `<span class="eta">› Przewidywana dostawa: <b>${dayNames[etaDate.getDay()]}, ${formatDateToString(etaDate, "dd.MM.yyyy")}</b></span>`;
              }
            }
          }
          body += `<li>${item.desc}${etaHtml}</li>`;
        });
        body += `</ul></div>`;
      });
    } else {
      body += `<p style="color:#5f6368;"><i>Brak pozycji w tej kategorii.</i></p>`;
    }
    body += `</div><div class="card">
              <h3 class="card-title">Oczekujące na zamówienie</h3>`;

    if (newSuppliers.length > 0) {
      newSuppliers.forEach(supplier => {
        body += `<div class="supplier-block"><p class="supplier-name">${supplier}</p><ul>`;
        newReqs[supplier].forEach(item => {
          body += `<li>${item.desc}</li>`;
        });
        body += `</ul></div>`;
      });
    } else {
       body += `<p style="color:#5f6368;"><i>Brak pozycji w tej kategorii.</i></p>`;
    }
    body += `</div>`;

    // Dodaj alerty o opóźnieniach
    if (delayedOrders.length > 0) {
      body += `<div class="alerts">`;
      delayedOrders.forEach(delayed => {
        body += `<div class="alert warning">⚠️ <strong>${delayed.supplier}</strong> - ${delayed.item} (opóźnione o ${delayed.daysOverdue} dni)</div>`;
      });
      body += `</div>`;
    }

    const relevantUpcomingOrders = newSuppliers.filter(supplier => upcomingMainOrders[supplier]);
    if (relevantUpcomingOrders.length > 0) {
      body += `<div class="card">
                <h3 class="card-title">Informacje Dodatkowe</h3>
                <div class="card-content" style="padding-top:0;">
                  <div class="info-box">
                    <p style="margin:0;">› Zamówienie główne u dostawcy <b>${relevantUpcomingOrders.join(', ')}</b> jest planowane ${upcomingMainOrders[relevantUpcomingOrders[0]]}.</p>
                  </div>
                </div>
              </div>`;
    }

    body += `</div>
          <div class="footer">W razie pytań lub potrzeby modyfikacji w pozycjach <i>Oczekujących</i>, prosimy o kontakt z działem dostaw.</div>
        </div>
      </body>
      </html>`;

    MailApp.sendEmail({ to: person.email, subject: "Codzienny Status Twoich Zamówień Indywidualnych", htmlBody: body, name: "Mikran - Asystent Zamówień" });
  });
  
  showToast("Raporty dla sprzedawców zostały wysłane.", "Sukces");
}

/**
 * FUNKCJA TESTOWA - Symuluje różne scenariusze dostaw dla testowania
 * Użyj tej funkcji żeby przetestować "wkrótce" i progress bary
 */
function testDeliveryScenarios() {
  const today = new Date();
  
  // Symuluj różne scenariusze
  const testScenarios = [
    {
      name: "Test - Dostawa wkrótce",
      daysAgo: 4, // 4 dni temu
      avgDays: 5, // średnio 5 dni
      expected: "wkrótce" // powinno pokazać "wkrótce"
    },
    {
      name: "Test - Opóźnione",
      daysAgo: 8, // 8 dni temu  
      avgDays: 5, // średnio 5 dni
      expected: "opóźnione" // powinno pokazać "opóźnione"
    },
    {
      name: "Test - Normalne",
      daysAgo: 2, // 2 dni temu
      avgDays: 5, // średnio 5 dni  
      expected: "normalne" // powinno pokazać normalną datę
    }
  ];
  
  console.log("=== TESTY SCENARIUSZY DOSTAW ===");
  testScenarios.forEach(scenario => {
    const orderDate = new Date(today);
    orderDate.setDate(today.getDate() - scenario.daysAgo);
    
    const etaDate = new Date(orderDate);
    etaDate.setDate(orderDate.getDate() + scenario.avgDays);
    
    const daysSinceOrder = Math.round((today.getTime() - orderDate.getTime()) / (1000 * 60 * 60 * 24));
    const isDelayed = daysSinceOrder > scenario.avgDays;
    const isSoon = daysSinceOrder >= scenario.avgDays - 1;
    
    console.log(`\n${scenario.name}:`);
    console.log(`- Zamówione: ${orderDate.toLocaleDateString()}`);
    console.log(`- Dni temu: ${daysSinceOrder}`);
    console.log(`- Średnio: ${scenario.avgDays} dni`);
    console.log(`- Planowana dostawa: ${etaDate.toLocaleDateString()}`);
    console.log(`- Status: ${isDelayed ? 'OPÓŹNIONE' : isSoon ? 'WKRÓTCE' : 'NORMALNE'}`);
    console.log(`- Oczekiwany: ${scenario.expected}`);
  });
  
  console.log("\n=== INSTRUKCJA TESTOWANIA ===");
  console.log("1. Uruchom funkcję sendDailyStatusToSales()");
  console.log("2. Sprawdź czy w mailach pojawiają się odpowiednie statusy");
  console.log("3. Jeśli nie ma historii, dodaj testowe dane do arkusza FOR_SOMEONE");
  console.log("4. Ustaw daty zamówień zgodnie z testowymi scenariuszami powyżej");
}

/**
 * Zapisuje nowe, zgrupowane zamówienia "Dla Kogoś" do historii.
 * @param {Array} entries Tablica obiektów z danymi zamówień z panelu.
 */
function batchAddGroupedOrdersForSomeone(entries) {
  const ss = getActiveSs();
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  if (!historySheet) throw new Error("Brak arkusza HISTORIA INDYWIDUALNE!");

  const timestamp = new Date();
  const user = scriptCache.user || Session.getActiveUser().getEmail() || "nieznany";
  if (!scriptCache.user) scriptCache.user = user;
  
  const rowsToAdd_History = [];
  entries.forEach(e => {
    const orderId = Utilities.getUuid();
    rowsToAdd_History.push([ timestamp, user, "-", e.supplier, e.symbol || "-", e.product, e.quantity || "-", e.person, "Nowe", "-", orderId ]);
  });

  if (rowsToAdd_History.length > 0) {
    historySheet.insertRowsBefore(2, rowsToAdd_History.length);
    const historyRange = historySheet.getRange(2, 1, rowsToAdd_History.length, 11);
    historyRange.setValues(rowsToAdd_History).setFontSize(9).setBackground(COLORS.HISTORY_NEW).setFontColor("#434343").setFontWeight("normal");
  }
  
  sortIndividualHistorySheet_();
  showToast(`${entries.length} zamówień "Dla Kogoś" zostało dodanych.`);
  // POPRAWKA: Poniższa linia została usunięta, aby uniknąć podwójnego przeładowania.
  // updatePodsumowanie(); 
}
function showSupplierDetails() {
  const ui = SpreadsheetApp.getUi();
  const ss = getActiveSs();
  const range = ss.getActiveSheet().getActiveRange();

  if (!range) {
    ui.alert("Zaznacz komórkę z nazwą dostawcy.");
    return;
  }
  
  const fullCellValue = String(range.getValue());
  const cleanSupplierName = fullCellValue.replace(/🇵🇱 |🇪🇺 |🌐 |🌍 |🚢 /g, '').trim();

  if (!cleanSupplierName) {
    ui.alert("Zaznaczona komórka jest pusta.");
    return;
  }

  const settingsData = getSettingsData();
  if (!settingsData || settingsData.length < 2) {
    ui.alert("Brak danych w arkuszu USTAWIENIA.");
    return;
  }

  const headers = settingsData[0];
  let settingsRowData = null;
  for (let i = 1; i < settingsData.length; i++) {
    if (String(settingsData[i][COL_SETTINGS.SUPPLIER] || "").trim().toUpperCase() === cleanSupplierName.toUpperCase()) {
      settingsRowData = settingsData[i];
      break;
    }
  }

  if (!settingsRowData) {
    ui.alert(`Nie znaleziono dostawcy "${cleanSupplierName}" w USTAWIENIACH.`);
    return;
  }

  let lastOrderDate = "-";
  let nextOrderDate = "-";
  let targetSheetName = null;

  if (fullCellValue.startsWith('🇵🇱')) targetSheetName = SHEET_NAMES.TARGETS[0];
  else if (fullCellValue.startsWith('🌍')) targetSheetName = SHEET_NAMES.TARGETS[1];
  else if (fullCellValue.startsWith('🚢')) targetSheetName = SHEET_NAMES.TARGETS[2];

  if (targetSheetName) {
    const targetSheet = ss.getSheetByName(targetSheetName);
    if (targetSheet) {
      const supplierColumnValues = targetSheet.getRange(2, 1, targetSheet.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < supplierColumnValues.length; i++) {
        if (String(supplierColumnValues[i][0]).trim().toUpperCase() === cleanSupplierName.toUpperCase()) {
          const rowIndex = i + 2;
          const targetRowData = targetSheet.getRange(rowIndex, 1, 1, targetSheet.getLastColumn()).getValues()[0];
          
          const lastDateRaw = targetRowData[COL_TARGET.ORDER_DATE];
          const nextDateRaw = targetRowData[COL_TARGET.NEXT_DATE];

          if (lastDateRaw) {
            const jsLastDate = fromSerialToJSDate(lastDateRaw);
            if (jsLastDate) lastOrderDate = formatDateToString(jsLastDate, "yyyy-MM-dd");
          }
          if (nextDateRaw) {
            const jsNextDate = fromSerialToJSDate(nextDateRaw);
            if (jsNextDate) nextOrderDate = formatDateToString(jsNextDate, "yyyy-MM-dd");
          }
          break;
        }
      }
    }
  }

  let html = `
  <!DOCTYPE html>
  <html>
    <head>
      <base target="_top">
      <style>
        /* ZMIANA: Usunięto margines i tło, aby karta wypełniła całe okno */
        html, body {
          font-family: 'Roboto', Arial, sans-serif;
          margin: 0;
          padding: 0;
          color: #3c4043;
        }
        .card {
          background-color: white;
          /* ZMIANA: Usunięto zaokrąglenia i cień, bo karta jest teraz całym oknem */
          border-radius: 0; 
          box-shadow: none;
          height: 100vh; /* Wypełnienie całej wysokości */
        }
        .header {
          background-color: #4285F4;
          color: white;
          padding: 16px 20px;
        }
        .header h2 {
          margin: 0;
          font-size: 20px;
          font-weight: 500;
        }
        .content {
          padding: 0;
        }
        .section {
          padding: 16px 20px;
        }
        .section:not(:last-child) {
          border-bottom: 1px solid #e8eaed;
        }
        .section h4 {
          margin: 0 0 12px 0;
          font-size: 12px;
          font-weight: 500;
          color: #5f6368;
          text-transform: uppercase;
          letter-spacing: 0.5px;
        }
        ul { list-style: none; padding: 0; margin: 0; font-size: 14px; }
        li {
          display: flex;
          justify-content: space-between;
          align-items: center;
          padding: 10px 0;
        }
        li:not(:last-child) { border-bottom: 1px solid #f1f3f4; }
        .label {
          color: #5f6368;
          font-weight: 500;
          padding-right: 16px;
        }
        .value { text-align: right; word-break: break-word; }
      </style>
    </head>
    <body>
      <div class="card">
        <div class="header">
          <h2>${cleanSupplierName}</h2>
        </div>
        <div class="content">
          <div class="section">
            <h4>Dane Główne (z Ustawień)</h4>
            <ul>`;

  headers.forEach((header, i) => {
    const value = settingsRowData[i] != null ? settingsRowData[i] : "";
    if (value) {
      html += `<li><span class="label">${header}</span><span class="value">${value}</span></li>`;
    }
  });

  html += `     </ul>
          </div>
          <div class="section">
            <h4>Status Zamówień</h4>
            <ul>
              <li><span class="label">Data ostatniego zamówienia</span><span class="value">${lastOrderDate}</span></li>
              <li><span class="label">Data następnego zamówienia</span><span class="value">${nextOrderDate}</span></li>
            </ul>
          </div>
        </div>
      </div>
    </body>
  </html>`;
  
  const numItems = headers.filter((h, i) => settingsRowData[i] != null && settingsRowData[i] !== "").length;
  const dialogHeight = 160 + (numItems * 38);

  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(dialogHeight), `Dane dostawcy`);
}
/**
 * Całkowicie przelicza statystyki czasów dostaw na podstawie wszystkich
 * zrealizowanych zamówień w arkuszu HISTORIA INDYWIDUALNE.
 * 
 * UWAGA: Statystyki liczone są w dniach roboczych (pomijają weekendy)
 * dla spójności z raportami mailowymi.
 */
function recalculateAllSupplierStats() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert("Potwierdzenie operacji", "Ta operacja całkowicie wyczyści i przeliczy od nowa statystyki czasów dostaw. Czy na pewno chcesz kontynuować?", ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) { showToast("Operacja anulowana."); return; }
  
  const ss = getActiveSs();
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  const statsSheet = ss.getSheetByName("STATYSTYKI DOSTAW");
  if (!historySheet || !statsSheet) { ui.alert("Błąd: Brak wymaganych arkuszy."); return; }
  
  showToast("Rozpoczynam przeliczanie statystyk...", "W TOKU", 10);
  if (statsSheet.getLastRow() > 1) { statsSheet.getRange(2, 1, statsSheet.getLastRow() - 1, 8).clearContent(); }

  const historyData = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, historySheet.getLastColumn()).getValues();
  const stats = {};

  historyData.forEach(row => {
    const status = String(row[COL_HISTORY_INDIVIDUAL.STATUS]).trim();
    if (status === "Zrealizowane") {
      const supplier = String(row[COL_HISTORY_INDIVIDUAL.SUPPLIER]).trim();
      const orderType = String(row[COL_HISTORY_INDIVIDUAL.ORDER_TYPE]).trim() || "Poboczne";
      const orderDate = fromSerialToJSDate(row[COL_HISTORY_INDIVIDUAL.ACTION_DATE]);
      const deliveryDate = fromSerialToJSDate(row[COL_HISTORY_INDIVIDUAL.DELIVERY_DATE]);

      if (supplier && orderDate && deliveryDate) {
        // UŻYJ DNI ROBOCZYCH - spójność z mailami
        const deliveryDays = calculateBusinessDays(orderDate, deliveryDate);
        if (deliveryDays >= 0) {
          if (!stats[supplier]) {
            stats[supplier] = { Główne: { sum: 0, count: 0 }, Poboczne: { sum: 0, count: 0 } };
          }
          stats[supplier][orderType].sum += deliveryDays;
          stats[supplier][orderType].count++;
        }
      }
    }
  });

  const newStatsData = [];
  for (const supplierName in stats) {
    const s = stats[supplierName];
    const avgGlowne = s.Główne.count > 0 ? Math.round(s.Główne.sum / s.Główne.count) : null;
    const avgPoboczne = s.Poboczne.count > 0 ? Math.round(s.Poboczne.sum / s.Poboczne.count) : null;
    
    // Poprawiono, aby wstawiać null zamiast 0 dla pustych wartości
    const sumG = s.Główne.count > 0 ? s.Główne.sum : null;
    const countG = s.Główne.count > 0 ? s.Główne.count : null;
    const sumP = s.Poboczne.count > 0 ? s.Poboczne.sum : null;
    const countP = s.Poboczne.count > 0 ? s.Poboczne.count : null;
    
    newStatsData.push([supplierName, sumG, countG, avgGlowne, sumP, countP, avgPoboczne, new Date()]);
  }

  if (newStatsData.length > 0) {
     statsSheet.getRange(2, 1, newStatsData.length, 8).setValues(newStatsData);
     // Sortuj tylko dane (bez nagłówka)
     if (newStatsData.length > 1) {
       statsSheet.getRange(2, 1, newStatsData.length, 8).sort(1);
     }
   }
  
  showToast(`Statystyki dla ${newStatsData.length} dostawców zostały przeliczone (dni robocze).`, "SUKCES", 7);
}


/**
 * FUNKCJA DO REGUŁ CO 15 MINUT
 * Przetwarza wszystkie zaznaczone checkboxy w arkuszu "DLA KOGOŚ".
 * Grupuje dostawy per osoba i dostawca, wysyła zbiorcze maile,
 * aktualizuje statystyki (uwzględniając typ zamówienia) i historię.
 * 
 * USTAWIENIE REGUŁY:
 * 1. Otwórz arkusz "DLA KOGOŚ"
 * 2. Rozszerzenia → Reguły → Dodaj regułę
 * 3. Wybierz: "Gdy zaznaczono pole wyboru" w kolumnie "Dostarczone"
 * 4. Wybierz: "Uruchom funkcję" → processDeliveredOrdersOnSchedule
 * 5. Zapisz regułę
 */
function processDeliveredOrdersOnSchedule() {
  const ss = getActiveSs();
  const sheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY_INDIVIDUAL);
  const statsSheet = ss.getSheetByName("STATYSTYKI DOSTAW");

  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log("Brak zamówień do przetworzenia, funkcja kończy działanie.");
    return;
  }
  
  const dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
  const data = dataRange.getValues();
  const salesPeople = getSalesPeople_();
  
  const deliveriesByPerson = {};
  const rowsToProcess = [];
  
  data.forEach((row, index) => {
    if (row[COL_FOR_SOMEONE.DELIVERED] === true) {
      // Sprawdź czy pozycja nie została już przetworzona (ma oznaczenie "PRZETWORZONE")
      const processedFlag = String(row[COL_FOR_SOMEONE.PRODUCTS] || '').includes('PRZETWORZONE');
      if (!processedFlag) {
      rowsToProcess.push({ rowIndex: index + 2, rowData: row });
      }
    }
  });

  if (rowsToProcess.length === 0) {
    Logger.log("Nie znaleziono zaznaczonych dostaw, funkcja kończy działanie.");
    return;
  }
  
  Logger.log(`Znaleziono ${rowsToProcess.length} pozycji do przetworzenia.`);
  
  const statsUpdateBatch = {};

  rowsToProcess.forEach(item => {
    const personName = item.rowData[COL_FOR_SOMEONE.PERSON];
    const supplierName = item.rowData[COL_FOR_SOMEONE.SUPPLIER];
    const productInfo = item.rowData[COL_FOR_SOMEONE.PRODUCTS];
    const orderId = item.rowData[COL_FOR_SOMEONE.ID];
    const symbol = String(item.rowData[COL_FOR_SOMEONE.SYMBOL] || '');
    
    // Grupowanie dla maili
    if (!deliveriesByPerson[personName]) {
      const recipient = salesPeople.find(p => p.name === personName);
      deliveriesByPerson[personName] = { email: recipient ? recipient.email : null, itemsBySupplier: {}, itemCount: 0 };
    }
    if (!deliveriesByPerson[personName].itemsBySupplier[supplierName]) {
      deliveriesByPerson[personName].itemsBySupplier[supplierName] = [];
    }
    deliveriesByPerson[personName].itemsBySupplier[supplierName].push({ product: productInfo, symbol: symbol });
    deliveriesByPerson[personName].itemCount++;
    
    // Grupowanie dla statystyk (tylko jedna dostawa per dostawca w danym cyklu)
    if (!statsUpdateBatch[supplierName]) {
      const historyRowIndex = findRowIndexById_(historySheet, orderId, COL_HISTORY_INDIVIDUAL.ID);
      if (historyRowIndex !== -1) {
        const historyData = historySheet.getRange(historyRowIndex, 1, 1, historySheet.getLastColumn()).getValues()[0];
        const orderDate = fromSerialToJSDate(historyData[COL_HISTORY_INDIVIDUAL.ACTION_DATE]);
        // Pobieramy typ zamówienia (Główne/Poboczne) z historii
        const orderType = String(historyData[COL_HISTORY_INDIVIDUAL.ORDER_TYPE] || "Poboczne").trim();
        if (orderDate && orderType) {
          // UŻYJ DNI ROBOCZYCH - spójność z mailami
          const deliveryDays = calculateBusinessDays(orderDate, new Date());
          if (deliveryDays >= 0) {
            statsUpdateBatch[supplierName] = { days: deliveryDays, type: orderType };
          }
        }
      }
    }
  });

  // Krok 2: Oznacz pozycje jako przetworzone PRZED wysłaniem maili
  rowsToProcess.forEach(item => {
    const currentProducts = String(item.rowData[COL_FOR_SOMEONE.PRODUCTS] || '');
    const markedProducts = currentProducts + ' [PRZETWORZONE]';
    sheet.getRange(item.rowIndex, COL_FOR_SOMEONE.PRODUCTS + 1).setValue(markedProducts);
  });

  // Krok 3: Wyślij zbiorcze e-maile
  for (const personName in deliveriesByPerson) {
    const personData = deliveriesByPerson[personName];
    if (personData.email) {
      let itemsHtml = '';
      for (const supplier in personData.itemsBySupplier) {
        itemsHtml += `<p style="margin: 12px 0 5px 0;"><b>Dostawca: ${supplier}</b></p>`;
        itemsHtml += `<ul style="margin-top: 0; padding-left: 25px; font-size: 14px;">`;
        personData.itemsBySupplier[supplier].forEach(item => {
          let itemText = item.product;
          if (item.symbol && item.symbol.trim() !== "-") {
            itemText += ` Symbol - <b>${item.symbol}</b>`;
          }
          itemsHtml += `<li>${itemText}</li>`;
        });
        itemsHtml += `</ul>`;
      }

      const itemCount = personData.itemCount;
      const subjectNoun = itemCount === 1 ? "Twój zamówiony produkt właśnie trafił" : "Twoje zamówione produkty właśnie trafiły";
      const positionWord = getPolishPlural(itemCount, 'pozycja', 'pozycje', 'pozycji');
      const subject = `${subjectNoun} na nasz magazyn! (${itemCount} ${positionWord})`;
      const textNoun = itemCount === 1 ? "Twój produkt poniżej jest" : "Twoje poniższe produkty są";

      const body = `
        <div style="font-family: Arial, sans-serif; font-size: 14px;">
          <p>Cześć ${personName.split(' ')[0]},</p>
          <p>Mamy dla Ciebie dobrą wiadomość! ${textNoun} już na miejscu:</p>
          <div style="padding-left: 10px; border-left: 3px solid #1a73e8; background-color: #f8f9fa;">
            ${itemsHtml}
          </div>
          <p>Pozdrawiamy,<br><b>Dział Dostaw</b></p>
        </div>`;
      
      MailApp.sendEmail({ to: personData.email, subject: subject, htmlBody: body, name: "Mikran - Asystent Zamówień" });
    }
  }

  // Krok 4: Zaktualizuj statystyki (teraz tylko raz per dostawca, z uwzględnieniem typu)
  for (const supplierName in statsUpdateBatch) {
    const stat = statsUpdateBatch[supplierName];
    updateSupplierStats_(statsSheet, supplierName, stat.days, stat.type);
  }

  // Krok 5: Zaktualizuj historię i usuń wiersze
  for (let i = rowsToProcess.length - 1; i >= 0; i--) {
    const item = rowsToProcess[i];
    const orderId = item.rowData[COL_FOR_SOMEONE.ID];
    
    const historyRowIndex = findRowIndexById_(historySheet, orderId, COL_HISTORY_INDIVIDUAL.ID);
    if (historyRowIndex !== -1) {
      const historyRowRange = historySheet.getRange(historyRowIndex, 1, 1, historySheet.getLastColumn());
      historyRowRange.setBackground(COLORS.HISTORY_COMPLETED).setFontWeight("normal");
      historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.STATUS + 1).setValue("Zrealizowane");
      historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.DELIVERY_DATE + 1).setValue(new Date()).setNumberFormat("yyyy-mm-dd");
      historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.SUPPLIER + 1).setFontWeight("bold");
      historySheet.getRange(historyRowIndex, COL_HISTORY_INDIVIDUAL.FOR_WHOM + 1).setFontWeight("bold");
    }
    sheet.deleteRow(item.rowIndex);
  }
  
  SpreadsheetApp.flush();
  sortForSomeoneSheet_();
  updatePodsumowanie();
  Logger.log(`Zakończono przetwarzanie ${rowsToProcess.length} pozycji.`);
}
/**
 * Zwraca poprawną polską formę rzeczownika w zależności od liczby.
 * @param {number} count Liczba.
 * @param {string} singular Forma dla 1 (np. 'pozycja').
 * @param {string} plural Forma dla 2,3,4 (np. 'pozycje').
 * @param {string} genitivePlural Forma dla 5+ (np. 'pozycji').
 * @returns {string} Poprawna forma rzeczownika.
 */
function getPolishPlural(count, singular, plural, genitivePlural) {
    if (count === 1) {
        return singular;
    }
    const lastDigit = count % 10;
    const lastTwoDigits = count % 100;
    if (lastDigit >= 2 && lastDigit <= 4 && (lastTwoDigits < 12 || lastTwoDigits > 14)) {
        return plural;
    }
    return genitivePlural;
}
/**
 * Znajduje ostatni wiersz z danymi w określonej kolumnie, ignorując puste komórki.
 * @param {Sheet} sheet Arkusz do sprawdzenia.
 * @param {string} columnToCheck Litera kolumny do sprawdzenia (np. "B").
 * @returns {number} Numer ostatniego wiersza z danymi.
 */
function getRealLastRow_(sheet, columnToCheck) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 1;
  
  const values = sheet.getRange(columnToCheck + "1:" + columnToCheck + lastRow).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (String(values[i][0]).trim() !== "") {
      return i + 1;
    }
  }
  return 1;
}

/**
 * Znajduje ostatnią kolumnę z danymi w określonym wierszu.
 */
function getRealLastColumn_(sheet, rowToCheck) {
  const values = sheet.getRange(rowToCheck + ":" + rowToCheck).getValues()[0];
  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i] !== "") {
      return i + 1;
    }
  }
  return 1;
}

/**
 * FUNKCJA POMOCNICZA: Sprawdza czy są zaznaczone dostawy i przetwarza je
 * Można uruchomić ręcznie lub przez trigger
 */
function checkAndProcessDeliveries() {
  const ss = getActiveSs();
  const sheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  if (!sheet || sheet.getLastRow() < 2) return;
  
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const hasDeliveries = data.some(row => row[COL_FOR_SOMEONE.DELIVERED] === true);
  
  if (hasDeliveries) {
    Logger.log("Znaleziono zaznaczone dostawy - przetwarzam...");
    processDeliveredOrdersOnSchedule();
  } else {
    Logger.log("Brak zaznaczonych dostaw do przetworzenia.");
  }
}

/**
 * ZOPTYMALIZOWANA funkcja obliczająca liczbę dni roboczych między dwoma datami
 * Używa matematyki zamiast pętli dla znacznie lepszej wydajności
 * @param {Date} startDate Data początkowa
 * @param {Date} endDate Data końcowa
 * @returns {number} Liczba dni roboczych
 */
function calculateBusinessDays(startDate, endDate) {
  if (!startDate || !endDate) return 0;
  
  const start = new Date(startDate);
  const end = new Date(endDate);
  
  // Ustaw na początek dnia
  start.setHours(0, 0, 0, 0);
  end.setHours(0, 0, 0, 0);
  
  if (start >= end) return 0;
  
  // OPTYMALIZACJA: Użyj matematyki zamiast pętli
  const timeDiff = end.getTime() - start.getTime();
  const daysDiff = Math.floor(timeDiff / (1000 * 60 * 60 * 24));
  
  if (daysDiff <= 0) return 0;
  
  // Oblicz pełne tygodnie i pozostałe dni
  const fullWeeks = Math.floor(daysDiff / 7);
  const remainingDays = daysDiff % 7;
  
  // Każdy pełny tydzień ma 5 dni roboczych
  let businessDays = fullWeeks * 5;
  
  // Oblicz dni robocze w pozostałych dniach
  const startDayOfWeek = start.getDay();
  for (let i = 0; i < remainingDays; i++) {
    const dayOfWeek = (startDayOfWeek + i) % 7;
    // 1-5 to poniedziałek-piątek (dni robocze)
    if (dayOfWeek >= 1 && dayOfWeek <= 5) {
      businessDays++;
    }
  }
  
  return businessDays;
}

/**
 * ZOPTYMALIZOWANA funkcja obliczająca datę po dodaniu dni roboczych
 * Używa matematyki zamiast pętli dla znacznie lepszej wydajności
 * @param {Date} startDate Data początkowa
 * @param {number} businessDays Liczba dni roboczych do dodania
 * @returns {Date} Data po dodaniu dni roboczych
 */
function calculateBusinessDate(startDate, businessDays) {
  if (!startDate || businessDays <= 0) return startDate;
  
  const result = new Date(startDate);
  
  // OPTYMALIZACJA: Użyj matematyki zamiast pętli
  const fullWeeks = Math.floor(businessDays / 5);
  const remainingBusinessDays = businessDays % 5;
  
  // Dodaj pełne tygodnie (7 dni kalendarzowych = 5 dni roboczych)
  result.setDate(result.getDate() + fullWeeks * 7);
  
  // Dodaj pozostałe dni robocze
  let addedDays = 0;
  while (addedDays < remainingBusinessDays) {
    result.setDate(result.getDate() + 1);
    const dayOfWeek = result.getDay();
    // 1-5 to poniedziałek-piątek (dni robocze)
    if (dayOfWeek >= 1 && dayOfWeek <= 5) {
      addedDays++;
    }
  }
  
  return result;
}

/**
 * Sprawdza status systemu i zwraca informacje o zdrowiu
 * @returns {Object} Status systemu
 */
function getSystemStatus() {
  const ss = getActiveSs();
  const issues = [];
  
  // Sprawdź czy wszystkie wymagane arkusze istnieją
  const requiredSheets = [
    SHEET_NAMES.SETTINGS,
    SHEET_NAMES.VACATIONS,
    SHEET_NAMES.SUMMARY,
    SHEET_NAMES.HISTORY_NORMAL,
    SHEET_NAMES.HISTORY_INDIVIDUAL,
    SHEET_NAMES.FOR_SOMEONE,
    "STATYSTYKI DOSTAW"
  ];
  
  requiredSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      issues.push(`Brak arkusza: ${sheetName}`);
    }
  });
  
  // Sprawdź czy arkusz USTAWIENIA ma dane
  const settingsData = getSettingsData();
  if (!settingsData || settingsData.length < 2) {
    issues.push("Brak danych w arkuszu USTAWIENIA");
  }
  
  // Sprawdź czy są zdefiniowani sprzedawcy
  const salesPeople = getSalesPeople_();
  if (!salesPeople || salesPeople.length === 0) {
    issues.push("Brak zdefiniowanych sprzedawców");
  }
  
  return {
    isHealthy: issues.length === 0,
    issues: issues,
    lastCheck: new Date()
  };
}

/**
 * Pokazuje status systemu w oknie dialogowym
 */
function showSystemStatus() {
  const status = getSystemStatus();
  const ui = SpreadsheetApp.getUi();
  
  let message = `Status systemu: ${status.isHealthy ? "✅ ZDROWY" : "⚠️ PROBLEMY"}\n\n`;
  
  if (status.isHealthy) {
    message += "Wszystkie komponenty działają poprawnie!\n\n";
    message += "✅ Wszystkie arkusze istnieją\n";
    message += "✅ Dane w USTAWIENIA są dostępne\n";
    message += "✅ Sprzedawcy są zdefiniowani\n";
    message += "✅ System gotowy do pracy";
  } else {
    message += "Znaleziono następujące problemy:\n\n";
    status.issues.forEach((issue, index) => {
      message += `${index + 1}. ${issue}\n`;
    });
    message += "\nNapraw te problemy aby system działał poprawnie.";
  }
  
  message += `\n\nOstatnie sprawdzenie: ${status.lastCheck.toLocaleString()}`;
  
  ui.alert("Status Systemu", message, ui.ButtonSet.OK);
}

/**
 * Pokazuje ustawienia systemu w oknie dialogowym
 */
function showSystemSettings() {
  const ui = SpreadsheetApp.getUi();
  const ss = getActiveSs();
  
  // Pobierz informacje o systemie
  const settingsData = getSettingsData();
  const salesPeople = getSalesPeople_();
  const vacationData = getVacationData();
  
  let message = "🔧 USTAWIENIA SYSTEMU\n\n";
  
  // Informacje o danych
  message += `📊 Dane w USTAWIENIA: ${settingsData ? settingsData.length - 1 : 0} wierszy\n`;
  message += `👥 Zdefiniowani sprzedawcy: ${salesPeople ? salesPeople.length : 0}\n`;
  message += `🏖️ Aktywne urlopy: ${Object.keys(vacationData).length}\n\n`;
  
  // Informacje o arkuszu
  message += `📋 Arkusze docelowe: ${SHEET_NAMES.TARGETS.join(", ")}\n`;
  message += `📧 Odbiorcy email: ${EMAIL_RECIPIENTS}\n\n`;
  
  // Informacje o cache
  message += `💾 Cache: ${Object.keys(scriptCache).length} elementów\n`;
  message += `🔄 Ostatnia aktualizacja: ${new Date().toLocaleString()}\n\n`;
  
  message += "Aby zresetować cache, uruchom ponownie synchronizację danych.";
  
  ui.alert("Ustawienia Systemu", message, ui.ButtonSet.OK);
}


/**
 * ULEPSZONA funkcja - pokazuje dashboard z kluczowymi metrykami i statusem systemu
 */
function showDashboard() {
  const ui = SpreadsheetApp.getUi();
  const ss = getActiveSs();
  
  // Pobierz status systemu
  const status = getSystemStatus();
  
  // Pobierz kluczowe metryki
  const settingsData = getSettingsData();
  const salesPeople = getSalesPeople_();
  const vacationData = getVacationData();
  
  // Policz aktywne zamówienia
  let activeOrders = 0;
  SHEET_NAMES.TARGETS.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (sheet && sheet.getLastRow() > 1) {
      activeOrders += sheet.getLastRow() - 1;
    }
  });
  
  // Policz otwarte zamówienia "Dla Kogoś"
  const forSomeoneSheet = ss.getSheetByName(SHEET_NAMES.FOR_SOMEONE);
  let openForSomeone = 0;
  if (forSomeoneSheet && forSomeoneSheet.getLastRow() > 1) {
    const data = forSomeoneSheet.getRange(2, 1, forSomeoneSheet.getLastRow() - 1, 9).getValues();
    openForSomeone = data.filter(row => row[COL_FOR_SOMEONE.DELIVERED] !== true).length;
  }
  
  // Policz dostarczone zamówienia "Dla Kogoś"
  let deliveredForSomeone = 0;
  if (forSomeoneSheet && forSomeoneSheet.getLastRow() > 1) {
    const data = forSomeoneSheet.getRange(2, 1, forSomeoneSheet.getLastRow() - 1, 9).getValues();
    deliveredForSomeone = data.filter(row => row[COL_FOR_SOMEONE.DELIVERED] === true).length;
  }
  
  let message = "📊 DASHBOARD & STATUS SYSTEMU\n\n";
  
  // STATUS SYSTEMU
  message += `🔍 STATUS: ${status.isHealthy ? "✅ ZDROWY" : "⚠️ PROBLEMY"}\n`;
  if (!status.isHealthy) {
    message += `\n❌ Znalezione problemy:\n`;
    status.issues.forEach((issue, index) => {
      message += `   ${index + 1}. ${issue}\n`;
    });
    message += `\n`;
  }
  
  // METRYKI SYSTEMU
  message += `📊 METRYKI:\n`;
  message += `   📋 Aktywne zamówienia: ${activeOrders}\n`;
  message += `   👥 Otwarte "Dla Kogoś": ${openForSomeone}\n`;
  message += `   ✅ Dostarczone "Dla Kogoś": ${deliveredForSomeone}\n`;
  message += `   🏢 Dostawcy: ${settingsData ? settingsData.length - 1 : 0}\n`;
  message += `   👤 Sprzedawcy: ${salesPeople ? salesPeople.length : 0}\n`;
  message += `   🏖️ Aktywne urlopy: ${Object.keys(vacationData).length}\n\n`;
  
  // INFORMACJE TECHNICZNE
  message += `🔧 INFORMACJE TECHNICZNE:\n`;
  message += `   💾 Cache: ${Object.keys(scriptCache).length} elementów\n`;
  message += `   📧 Odbiorcy email: ${EMAIL_RECIPIENTS}\n`;
  message += `   📋 Arkusze docelowe: ${SHEET_NAMES.TARGETS.join(", ")}\n\n`;
  
  // OSTATNIA AKTUALIZACJA
  message += `🕒 Ostatnia aktualizacja: ${new Date().toLocaleString()}`;
  
  ui.alert("Dashboard & Status", message, ui.ButtonSet.OK);
}

