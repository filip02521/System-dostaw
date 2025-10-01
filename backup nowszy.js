// /**
//  * @OnlyCurrentDoc // Ogranicza zakres działania skryptu do bieżącego arkusza.
//  */

// // === Stałe Globalne ===
// const SHEET_NAMES = {
//   SETTINGS: "USTAWIENIA",
//   SUMMARY: "PODSUMOWANIE",
//   HISTORY: "HISTORIA",
//   TARGETS: ["POLSKA", "ZAGRANICA", "IMPORT"],
// };

// const SETTINGS_COLS = {
//   SUPPLIER: "DOSTAWCY",        // Kol A
//   LOCATION: "LOKALIZACJA",     // Kol B
//   PICKUP: "ODBIÓR",            // Kol C
//   NOTES: "SPOSÓB",             // Kol D
//   MAILS: "MAILE / STRONY",     // Kol E
//   EXTRA: "DODATKOWE",          // Kol F
//   STOCK: "ZAPAS",              // Kol G
//   INTERVAL: "INTERWAL",        // Kol H
// };

// const COL_SETTINGS = { SUPPLIER: -1, LOCATION: -1, PICKUP: -1, NOTES: -1, MAILS: -1, EXTRA: -1, INTERVAL: -1, STOCK: -1, };

// const COL_TARGET = {
//   SUPPLIER: 0, PICKUP_MIKRAN: 1, PICKUP_PALLET: 2, NOTES: 3, EXTRA: 4,
//   ORDER_DATE: 5, NEXT_DATE: 6, SHIFT_DATE: 7, STOCK: 8,
// };

// const COL_SUMMARY = {
//   LEFT_SUPPLIER: 0, LEFT_NOTES: 1, LEFT_SHIFT: 2, LEFT_STATUS: 3,
//   RIGHT_SUPPLIER: 5, RIGHT_NOTES: 6, RIGHT_NEXT_DATE: 7, RIGHT_WHO: 8, RIGHT_STATUS: 9, RIGHT_CANCEL: 10, RIGHT_ID: 11,
// };

// const COL_HISTORY = {
//   TIMESTAMP: 0, SUPPLIER: 1, NOTES: 2, ORDER_DATE: 3, NEXT_DATE: 4, STATUS: 5, ID: 6,
// };

// const COLORS = {
//   EXPIRED: "#cccccc",
//   TODAY: "#ff0000",
//   TOMORROW: "#ffcfcf",
//   THIS_WEEK: "#e7f4ff",
// };

// // === Cache Skryptu ===
// let scriptCache = {
//   ss: null,
//   settingsData: null,
//   settingsDict: null,
//   summaryColors: null,
//   settingsSheet: null,
// };

// /**
//  * Pobiera aktywny arkusz kalkulacyjny (z cache).
//  */
// function getActiveSs() {
//   if (!scriptCache.ss) {
//     scriptCache.ss = SpreadsheetApp.getActiveSpreadsheet();
//   }
//   return scriptCache.ss;
// }

// /**
//  * Pobiera arkusz USTAWIENIA (z cache).
//  */
// function getSettingsSheet() {
//   if (!scriptCache.settingsSheet) {
//     const ss = getActiveSs();
//     scriptCache.settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
//     if (!scriptCache.settingsSheet) {
//       Logger.log(`BŁĄD: Nie znaleziono arkusza ${SHEET_NAMES.SETTINGS}.`);
//     }
//   }
//   return scriptCache.settingsSheet;
// }

// /**
//  * Resetuje cache skryptu.
//  */
// function resetScriptCache() {
//   scriptCache = { ss: null, settingsData: null, settingsDict: null, summaryColors: null, settingsSheet: null, };
// }

// /**
//  * Konwertuje numer seryjny daty na obiekt Date JavaScript.
//  */
// function fromSerialToJSDate(serial) {
//   if (typeof serial !== 'number' || isNaN(serial) || serial <= 0) return null;
//   const excelEpoch = new Date(1899, 11, 30);
//   const millisecondsPerDay = 24 * 60 * 60 * 1000;
//   const timezoneOffsetEpoch = excelEpoch.getTimezoneOffset() * 60 * 1000;
//   const excelEpochUTC = excelEpoch.getTime() - timezoneOffsetEpoch;
//   const targetMillisecondsUTC = excelEpochUTC + serial * millisecondsPerDay;
//   const date = new Date(targetMillisecondsUTC);
//   const timezoneOffsetDate = date.getTimezoneOffset() * 60 * 1000;
//   const correctedDate = new Date(date.getTime() + timezoneOffsetDate);
//   if (correctedDate.getFullYear() < 1900) return null;
//   return correctedDate;
// }

// /**
//  * Pobiera kolory statusu z arkusza PODSUMOWANIE: N3-N6 (z tła komórek!).
//  * N3: Przeterminowane, N4: Dzisiaj, N5: Jutro, N6: Ten tydzień
//  */
// function getSummaryColors() {
//   if (scriptCache.summaryColors && scriptCache.summaryColors.today) {
//     return scriptCache.summaryColors;
//   }
//   const ss = getActiveSs();
//   const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
//   let colorsToCache = { ...COLORS };
//   if (!summarySheet) {
//     Logger.log(`OSTRZEŻENIE: Nie znaleziono arkusza ${SHEET_NAMES.SUMMARY}. Używam domyślnych kolorów.`);
//   } else {
//     try {
//       const colorValues = summarySheet.getRange("N3:N6").getBackgrounds();
//       colorsToCache = {
//         expired: colorValues[0]?.[0] || COLORS.EXPIRED,
//         today: colorValues[1]?.[0] || COLORS.TODAY,
//         tomorrow: colorValues[2]?.[0] || COLORS.TOMORROW,
//         thisWeek: colorValues[3]?.[0] || COLORS.THIS_WEEK,
//       };
//     } catch (e) {
//       Logger.log(`BŁĄD podczas pobierania kolorów z tła N3:N6: ${e}. Używam domyślnych.`);
//     }
//   }
//   scriptCache.summaryColors = colorsToCache;
//   return scriptCache.summaryColors;
// }

// /**
//  * Określa kolor tła wiersza na podstawie daty.
//  */
// function getRowColorForDate(dateValue) {
//   if (!dateValue) return null;
//   let parsedDate;
//   if (dateValue instanceof Date && !isNaN(dateValue.getTime())) parsedDate = dateValue;
//   else if (typeof dateValue === 'number') parsedDate = fromSerialToJSDate(dateValue);
//   else {
//     const potentialDate = new Date(dateValue);
//     if (!isNaN(potentialDate.getTime()) && potentialDate.getFullYear() > 1900) parsedDate = potentialDate;
//   }
//   if (!parsedDate || isNaN(parsedDate.getTime())) return null;
//   const colors = getSummaryColors();
//   if (!colors || typeof colors.today !== 'string') return null;
//   const now = new Date();
//   const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
//   const rowDate = new Date(parsedDate.getFullYear(), parsedDate.getMonth(), parsedDate.getDate());
//   const diffDays = (rowDate.getTime() - today.getTime()) / (1000 * 60 * 60 * 24);

//   let resultColor = null;
//   if (diffDays < 0) resultColor = colors.expired;
//   else if (diffDays === 0) resultColor = colors.today;
//   else if (diffDays === 1) resultColor = colors.tomorrow;
//   else {
//     const todayDayOfWeek = today.getDay();
//     const daysSinceMonday = (todayDayOfWeek === 0) ? 6 : (todayDayOfWeek - 1);
//     const mondayOfCurrentWeek = new Date(today);
//     mondayOfCurrentWeek.setDate(today.getDate() - daysSinceMonday);
//     const sundayOfCurrentWeek = new Date(today);
//     sundayOfCurrentWeek.setDate(today.getDate() + (7 - todayDayOfWeek) % 7);

//     if (rowDate.getTime() >= mondayOfCurrentWeek.getTime() && rowDate.getTime() <= sundayOfCurrentWeek.getTime()) {
//       resultColor = colors.thisWeek;
//     }
//   }
//   if (resultColor && (typeof resultColor !== 'string' || !resultColor.startsWith('#'))) resultColor = null;
//   return resultColor;
// }

// /**
//  * Pobiera dane z arkusza USTAWIENIA.
//  */
// function getSettingsData() {
//   if (!scriptCache.settingsData) {
//     const settingsSheet = getSettingsSheet();
//     if (!settingsSheet) return null;
//     const data = settingsSheet.getDataRange().getValues();
//     if (data.length < 2) {
//       Logger.log(`OSTRZEŻENIE: Brak danych w arkuszu ${SHEET_NAMES.SETTINGS}.`);
//       scriptCache.settingsData = [];
//       return [];
//     }
//     const headers = data[0].map(h => String(h).toUpperCase().trim());
//     COL_SETTINGS.SUPPLIER = headers.indexOf(SETTINGS_COLS.SUPPLIER);
//     COL_SETTINGS.LOCATION = headers.indexOf(SETTINGS_COLS.LOCATION);
//     COL_SETTINGS.PICKUP = headers.indexOf(SETTINGS_COLS.PICKUP);
//     COL_SETTINGS.NOTES = headers.indexOf(SETTINGS_COLS.NOTES);
//     COL_SETTINGS.MAILS = headers.indexOf(SETTINGS_COLS.MAILS);
//     COL_SETTINGS.EXTRA = headers.indexOf(SETTINGS_COLS.EXTRA);
//     COL_SETTINGS.INTERVAL = headers.indexOf(SETTINGS_COLS.INTERVAL);
//     COL_SETTINGS.STOCK = headers.indexOf(SETTINGS_COLS.STOCK);
//     const requiredCols = [
//       { name: SETTINGS_COLS.SUPPLIER, index: COL_SETTINGS.SUPPLIER },
//       { name: SETTINGS_COLS.LOCATION, index: COL_SETTINGS.LOCATION },
//       { name: SETTINGS_COLS.NOTES, index: COL_SETTINGS.NOTES },
//       { name: SETTINGS_COLS.MAILS, index: COL_SETTINGS.MAILS },
//       { name: SETTINGS_COLS.INTERVAL, index: COL_SETTINGS.INTERVAL },
//       { name: SETTINGS_COLS.STOCK, index: COL_SETTINGS.STOCK }
//     ];
//     const missingCols = requiredCols.filter(col => col.index === -1);
//     if (missingCols.length > 0) {
//       const missingNames = missingCols.map(col => col.name).join(", ");
//       Logger.log(`BŁĄD: Brak wymaganych kolumn (${missingNames}) w ${SHEET_NAMES.SETTINGS}.`);
//       SpreadsheetApp.getUi().alert(`BŁĄD: Brak wymaganych kolumn (${missingNames}) w ${SHEET_NAMES.SETTINGS}.`);
//       return null;
//     }
//     scriptCache.settingsData = data;
//   }
//   return scriptCache.settingsData;
// }

// /**
//  * Tworzy słownik ustawień dostawców, interpretując interwały tekstowe.
//  * Dodano obsługę "5 miesięcy".
//  */
// function buildUstawieniaDictionary() {
//   if (!scriptCache.settingsDict) {
//     const settingsData = getSettingsData();
//     if (!settingsData || settingsData.length < 2 || COL_SETTINGS.SUPPLIER === -1 || COL_SETTINGS.INTERVAL === -1 || COL_SETTINGS.NOTES === -1 || COL_SETTINGS.MAILS === -1) {
//       Logger.log("buildUstawieniaDictionary: Brak danych lub wymaganych indeksów.");
//       return {};
//     }
//     const dict = {};
//     for (let i = 1; i < settingsData.length; i++) {
//       const row = settingsData[i];
//       const supplier = String(row[COL_SETTINGS.SUPPLIER] || "").trim();
//       if (!supplier) continue;
//       const intervalValue = row[COL_SETTINGS.INTERVAL];
//       let intervalInWeeks = null;
//       if (typeof intervalValue === 'number' && !isNaN(intervalValue) && intervalValue >= 0) {
//         intervalInWeeks = intervalValue;
//       } else if (typeof intervalValue === 'string' && intervalValue.trim() !== '') {
//         const intervalStrLower = intervalValue.trim().toLowerCase();
//         switch (intervalStrLower) {
//           case "1 miesiąc": intervalInWeeks = 4; break;
//           case "2 miesiące": intervalInWeeks = 8; break;
//           case "3 miesiące": intervalInWeeks = 12; break;
//           case "4 miesiące": intervalInWeeks = 16; break;
//           case "5 miesięcy": intervalInWeeks = 20; break;
//           case "pół roku": intervalInWeeks = 26; break;
//           case "rok": intervalInWeeks = 52; break;
//           default:
//             const parsedNum = parseInt(intervalValue);
//             if (!isNaN(parsedNum) && parsedNum >= 0) {
//               intervalInWeeks = parsedNum;
//               Logger.log(`INFO: Interwał '${intervalValue}' dla '${supplier}' zinterpretowano jako ${parsedNum} tygodni.`);
//             } else {
//               Logger.log(`OSTRZEŻENIE: Nierozpoznany interwał tekstowy ('${intervalValue}') dla dostawcy '${supplier}'.`);
//             }
//             break;
//         }
//       } else if (intervalValue) {
//         Logger.log(`OSTRZEŻENIE: Nieprawidłowa wartość interwału ('${intervalValue}', typ: ${typeof intervalValue}) dla dostawcy '${supplier}'.`);
//       }
//       dict[supplier] = {
//         interval: intervalInWeeks,
//         location: String(row[COL_SETTINGS.LOCATION] || "").trim(),
//         pickup: String(row[COL_SETTINGS.PICKUP] || "").trim(),
//         notes: String(row[COL_SETTINGS.NOTES] || "").trim(),
//         mails: String(row[COL_SETTINGS.MAILS] || "").trim(),
//         extra: String(row[COL_SETTINGS.EXTRA] || "").trim(),
//         stock: row[COL_SETTINGS.STOCK] !== undefined ? row[COL_SETTINGS.STOCK] : "",
//       };
//     }
//     scriptCache.settingsDict = dict;
//   }
//   return scriptCache.settingsDict;
// }

// /**
//  * Oblicza datę następnego zamówienia.
//  */
// function calculateNextOrderDate(baseDate, intervalWeeks) {
//   if (!(baseDate instanceof Date) || isNaN(baseDate.getTime()) || typeof intervalWeeks !== 'number' || isNaN(intervalWeeks) || intervalWeeks < 0) {
//     return null;
//   }
//   const nextDate = new Date(baseDate.getTime());
//   nextDate.setDate(nextDate.getDate() + intervalWeeks * 7);
//   while (nextDate.getDay() === 0 || nextDate.getDay() === 6) {
//     nextDate.setDate(nextDate.getDate() + 1);
//   }
//   return nextDate;
// }

// /**
//  * Formatuje datę do stringa "yyyy-MM-dd".
//  */
// function formatDateToString(date) {
//   if (!(date instanceof Date) || isNaN(date.getTime())) return "";
//   try {
//     return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
//   } catch (e) {
//     Logger.log(`Błąd formatowania daty ${date}: ${e}`);
//     return "";
//   }
// }
// /**
//  * Przelicza datę i koloruje wiersz w arkuszu docelowym.
//  * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet Arkusz docelowy.
//  * @param {number} rowIndex Indeks wiersza (1-based).
//  * @param {Object} [settingsDict] Opcjonalny słownik ustawień.
//  * @returns {{nextDate: Date|null, color: string|null}} Obliczona data i kolor.
//  */
// function recalcAndColorRow(sheet, rowIndex, settingsDict) {
//   const minColsToRead = COL_TARGET.STOCK + 1;
//   const maxCols = Math.max(minColsToRead, sheet.getLastColumn());
//   const range = sheet.getRange(rowIndex, 1, 1, maxCols);
//   const rowValues = range.getValues()[0];

//   const supplier = rowValues[COL_TARGET.SUPPLIER];
//    if (!supplier) {
//        range.setBackground(null);
//        return { nextDate: null, color: null };
//    }

//   const orderDateRaw = rowValues[COL_TARGET.ORDER_DATE]; // F
//   const shiftDateRaw = rowValues[COL_TARGET.SHIFT_DATE]; // H (PRZESUNIĘCIE)

//   const settings = settingsDict || buildUstawieniaDictionary(); // Pobierze ustawienia z nową logiką interwału
//   const supplierSettings = settings[supplier];
//   const interval = supplierSettings ? supplierSettings.interval : null; // Interwał jest już w tygodniach
//   let calculatedDate = null;
//   let effectiveDateSource = null;

//   // 1. Sprawdź Przesunięcie (H)
//   if (shiftDateRaw) {
//       let parsedShiftDate = null;
//       if (shiftDateRaw instanceof Date && !isNaN(shiftDateRaw.getTime())) {
//           parsedShiftDate = shiftDateRaw;
//       } else if (typeof shiftDateRaw === 'number') {
//           parsedShiftDate = fromSerialToJSDate(shiftDateRaw);
//       } else {
//           const d = new Date(shiftDateRaw);
//           if (!isNaN(d.getTime()) && d.getFullYear() > 1900) parsedShiftDate = d;
//       }
//       if (parsedShiftDate) {
//           calculatedDate = parsedShiftDate;
//           effectiveDateSource = 'H';
//       } else if (shiftDateRaw) {
//           Logger.log(`OSTRZEŻENIE: Nieudane parsowanie daty Przesunięcia (H) '${shiftDateRaw}' w wierszu ${rowIndex}.`);
//       }
//   }

//   // 2. Jeśli brak Przesunięcia, oblicz z F + Interwał (w tygodniach)
//   if (!calculatedDate && orderDateRaw && interval !== null && interval >= 0) {
//       let baseDate = null;
//        if (orderDateRaw instanceof Date && !isNaN(orderDateRaw.getTime())) {
//           baseDate = orderDateRaw;
//       } else if (typeof orderDateRaw === 'number') {
//            baseDate = fromSerialToJSDate(orderDateRaw);
//       } else {
//            const d = new Date(orderDateRaw);
//            if (!isNaN(d.getTime()) && d.getFullYear() > 1900) baseDate = d;
//       }
//       if (baseDate) {
//           calculatedDate = calculateNextOrderDate(baseDate, interval); // Użyj interwału w tygodniach
//           if (calculatedDate) effectiveDateSource = 'F';
//           else Logger.log(`OSTRZEŻENIE: calculateNextOrderDate zwróciło null dla F=${baseDate}, interval=${interval} tygodni`);
//       } else if (orderDateRaw) {
//           Logger.log(`OSTRZEŻENIE: Nieudane parsowanie daty F '${orderDateRaw}' w wierszu ${rowIndex}.`);
//       }
//   } else if (!calculatedDate && orderDateRaw && interval === null) {
//        // Ostrzeżenie o braku interwału jest już w buildUstawieniaDictionary
//   }

//   const nextDateString = calculatedDate ? formatDateToString(calculatedDate) : "";
//   const cellG = sheet.getRange(rowIndex, COL_TARGET.NEXT_DATE + 1);
//   const currentColGValueRaw = cellG.getValue();
//   let currentColGValueFormatted = "";
//    if (currentColGValueRaw instanceof Date && !isNaN(currentColGValueRaw.getTime())) {
//        currentColGValueFormatted = formatDateToString(currentColGValueRaw);
//    } else if (currentColGValueRaw) {
//        currentColGValueFormatted = String(currentColGValueRaw);
//    }

//   if (currentColGValueFormatted !== nextDateString) {
//       try {
//         cellG.setValue(nextDateString || null);
//       } catch (e) {
//          Logger.log(`BŁĄD KRYTYCZNY: Ustawianie G${rowIndex} na '${nextDateString}': ${e} \n ${e.stack}`);
//          throw new Error(`Failed to set value in cell G${rowIndex}: ${e.message}`);
//       }
//   }

//   const dateForColoring = calculatedDate;
//   const color = getRowColorForDate(dateForColoring);
//   try {
//       if (color && typeof color === 'string' && color.startsWith('#')) {
//         range.setBackground(color);
//         Logger.log(`recalcAndColorRow - Zastosowano tło: ${color} dla ${range.getA1Notation()}`);
//       } else {
//           range.setBackground(null);
//           if (color !== null) {
//              Logger.log(`OSTRZEŻENIE: recalcAndColorRow - Nieprawidłowy kolor '${color}'.`);
//           }
//       }
//   } catch (bgError) {
//       Logger.log(`OSTRZEŻENIE: Nie można ustawić tła dla wiersza ${rowIndex}. Błąd: ${bgError}`);
//   }
//   return { nextDate: calculatedDate, color: color };
// }

// /**
//  * Sprawdza, czy data jest dzisiejsza.
//  * @param {Date|string|number|null} val Wartość do sprawdzenia.
//  * @returns {boolean} True, jeśli data jest dzisiejsza.
//  */
// function isToday(val) {
//   if (!val) return false;
//   let d;
//   if (val instanceof Date && !isNaN(val.getTime())) {
//     d = val;
//   } else if (typeof val === 'number') {
//     d = fromSerialToJSDate(val);
//   } else {
//     const potentialDate = new Date(val);
//      if (!isNaN(potentialDate.getTime()) && potentialDate.getFullYear() > 1900) {
//          d = potentialDate;
//      }
//   }

//   if (!d || isNaN(d.getTime())) {
//       Logger.log(`isToday: Nie udało się sparsować wartości '${val}'`);
//       return false;
//   }

//   const now = new Date();
//   const isSameDay = d.getDate() === now.getDate() &&
//                     d.getMonth() === now.getMonth() &&
//                     d.getFullYear() === now.getFullYear();
//   return isSameDay;
// }

// /**
//  * Formatuje uwagę kontaktową.
//  * @param {string} note Uwaga.
//  * @param {string} contact Dane kontaktowe.
//  * @returns {string} Sformatowana uwaga.
//  */
// function formatContactNote(note, contact) {
//     const upperNote = String(note || "").toUpperCase();
//     const lowerContact = String(contact || "").toLowerCase().trim();
//     let result = note;

//     if (upperNote.includes("MAILOWO") && lowerContact.includes("@")) {
//         result = `=HYPERLINK("mailto:${lowerContact}"; "MAILOWO")`;
//     } else if (upperNote.includes("PRZEZ INTERNET") && lowerContact.startsWith("http")) {
//         result = `=HYPERLINK("${lowerContact}"; "INTERNETOWO")`;
//     } else if (upperNote.includes("TELEFONICZNIE")) {
//         result = `Tel.: ${contact}`;
//     }
//     return result;
// }

// /**
//  * Synchronizuje dane z USTAWIENIA do arkuszy docelowych.
//  */
// function syncData() {
//   Logger.log("=== syncData() - Start ===");
//   resetScriptCache();
//   const ss = getActiveSs();
//   const settingsData = getSettingsData();
//   const settingsDict = buildUstawieniaDictionary(); // Użyje nowej logiki interwałów

//   if (!settingsData || !settingsDict || Object.keys(settingsDict).length === 0) {
//     Logger.log("syncData() - Brak danych ustawień. Przerywam.");
//     return;
//   }

//   const targetHeaders = ["DOSTAWCA", "KIEROWCA MIKRAN", "ZLEC ODBIÓR", "SPOSÓB", "DODATKOWE", "DATA ZAMÓWIENIA", "DATA KOLEJNEGO", "PRZESUNIĘCIE", "ZAPAS"];
//   const expectedColCount = targetHeaders.length;

//   SHEET_NAMES.TARGETS.forEach(sheetName => {
//     Logger.log(`syncData: Przetwarzanie arkusza: ${sheetName}`);
//     let targetSheet = ss.getSheetByName(sheetName);

//     if (!targetSheet) {
//       try {
//         targetSheet = ss.insertSheet(sheetName);
//         targetSheet.getRange(1, 1, 1, expectedColCount).setValues([targetHeaders]).setFontWeight("bold");
//         Logger.log(`Utworzono arkusz: ${sheetName}.`);
//       } catch (e) {
//         Logger.log(`BŁĄD: Nie można utworzyć arkusza ${sheetName}: ${e}. Pomijam.`);
//         return;
//       }
//     } else {
//         try {
//             targetSheet.getRange(1, 1, 1, expectedColCount).setValues([targetHeaders]).setFontWeight("bold");
//             Logger.log(`Wymuszono nagłówki A-I w ${sheetName}.`);
//         } catch (headerError) {
//              Logger.log(`BŁĄD podczas ustawiania nagłówków w ${sheetName}: ${headerError}`);
//         }
//     }

//     const filter = targetSheet.getFilter();
//     if (filter) {
//       try { filter.remove(); } catch (e) { Logger.log(`OSTRZEŻENIE: Nie można usunąć filtra w ${sheetName}: ${e}`); }
//     }

//     const existingDataMap = new Map();
//     const lastRowTarget = targetSheet.getLastRow();
//     let lastColTarget = targetSheet.getLastColumn();
//     lastColTarget = Math.max(lastColTarget, expectedColCount);

//     if (lastRowTarget > 1) {
//         const existingValues = targetSheet.getRange(2, 1, lastRowTarget - 1, lastColTarget).getValues();
//         existingValues.forEach((row) => {
//             const supplier = String(row[COL_TARGET.SUPPLIER] || "").trim();
//             if (supplier) {
//                  existingDataMap.set(supplier, {
//                     orderDate: row[COL_TARGET.ORDER_DATE] || "",
//                     shiftDate: row[COL_TARGET.SHIFT_DATE] || "",
//                     extraCols: row.slice(expectedColCount)
//                  });
//             }
//         });
//     }

//     const newData = [];
//     let maxColsNeeded = expectedColCount;

//     for (let i = 1; i < settingsData.length; i++) {
//       const settingRow = settingsData[i];
//       const supplier = String(settingRow[COL_SETTINGS.SUPPLIER] || "").trim();
//       const location = String(settingRow[COL_SETTINGS.LOCATION] || "").trim();

//       if (!supplier || !location || location !== sheetName) continue;

//       const pickupInfo = String(settingRow[COL_SETTINGS.PICKUP] || "").toUpperCase();
//       const notes = settingRow[COL_SETTINGS.NOTES] || "";
//       const mails = settingRow[COL_SETTINGS.MAILS] || "";
//       const extraInfo = settingRow[COL_SETTINGS.EXTRA] || "";
//       const stockValue = settingRow[COL_SETTINGS.STOCK];

//       const isMikranDriver = pickupInfo.includes("KIEROWCA MIKRAN") ? "✔️" : "";
//       const isPalletPickup = pickupInfo.includes("ZLECAMY ODBIÓR") ? "✔️" : "";
//       const formattedNote = formatContactNote(notes, mails);
//       const existing = existingDataMap.get(supplier) || { orderDate: "", shiftDate: "", extraCols: [] };

//       const newRow = [
//         supplier, isMikranDriver, isPalletPickup, formattedNote, extraInfo,
//         existing.orderDate, "", existing.shiftDate, stockValue
//       ];
//       newRow.push(...(existing.extraCols || []));
//       maxColsNeeded = Math.max(maxColsNeeded, newRow.length);
//       newData.push(newRow);
//     }
//     Logger.log(`syncData: Przygotowano ${newData.length} wierszy dla ${sheetName}.`);

//     const paddedNewData = newData.map(row => {
//         while (row.length < maxColsNeeded) row.push("");
//         return row;
//     });

//     if (lastRowTarget > 1) {
//         try {
//             targetSheet.getRange(2, 1, lastRowTarget - 1, lastColTarget).clear({ contentsOnly: false, formatOnly: false, validations: false });
//             Logger.log(`syncData: Wyczyszczono zakres w ${sheetName}.`);
//         } catch (e) {
//              Logger.log(`BŁĄD podczas czyszczenia ${sheetName}: ${e}.`);
//         }
//     }

//     if (paddedNewData.length > 0) {
//       const dataRange = targetSheet.getRange(2, 1, paddedNewData.length, maxColsNeeded);
//       try {
//           dataRange.setValues(paddedNewData);
//           Logger.log(`Wstawiono ${paddedNewData.length} wierszy do ${sheetName}.`);

//           for (let i = 0; i < paddedNewData.length; i++) {
//               const noteValue = paddedNewData[i][COL_TARGET.NOTES];
//               if (typeof noteValue === 'string' && noteValue.startsWith('=')) {
//                   try {
//                       targetSheet.getRange(i + 2, COL_TARGET.NOTES + 1).setFormula(noteValue);
//                   } catch (formulaError) {
//                       Logger.log(`OSTRZEŻENIE: Nie można ustawić formuły D${i + 2} w ${sheetName}: ${formulaError}`);
//                   }
//               }
//           }
//           Logger.log(`syncData: Ustawiono formuły w D dla ${sheetName}.`);

//           try {
//               targetSheet.getRange(2, COL_TARGET.STOCK + 1, paddedNewData.length, 1).setNumberFormat("@");
//           } catch (formatError) {
//                Logger.log(`OSTRZEŻENIE: Nie ustawiono formatu dla ZAPAS (I) w ${sheetName}: ${formatError}`);
//           }

//           for (let i = 0; i < paddedNewData.length; i++) {
//               try {
//                 recalcAndColorRow(targetSheet, i + 2, settingsDict); // Użyje nowej logiki interwałów
//               } catch (err) {
//                   Logger.log(`BŁĄD (syncData) recalcAndColorRow dla ${i + 2} w ${sheetName}: ${err}`);
//               }
//           }
//           Logger.log(`Zakończono przeliczanie i kolorowanie w ${sheetName}.`);

//           const applyRange = targetSheet.getRange(1, 1, paddedNewData.length + 1, maxColsNeeded);
//           try {
//               applyRange.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID)
//                         .setFontFamily("Roboto").setFontSize(8).setVerticalAlignment("middle");
//                targetSheet.getRange(1, 1, 1, expectedColCount).setFontWeight("bold");
//                if (paddedNewData.length > 0) {
//                    targetSheet.getRange(2, 1, paddedNewData.length, maxColsNeeded).setFontWeight("normal");
//                    targetSheet.getRange(2, COL_TARGET.PICKUP_MIKRAN + 1, paddedNewData.length, 1).setHorizontalAlignment("center");
//                    targetSheet.getRange(2, COL_TARGET.PICKUP_PALLET + 1, paddedNewData.length, 1).setHorizontalAlignment("center");
//                    targetSheet.getRange(2, COL_TARGET.STOCK + 1, paddedNewData.length, 1).setHorizontalAlignment("center");
//                }
//                Logger.log(`Zastosowano formatowanie w ${sheetName}.`);
//           } catch (formatError) {
//               Logger.log(`OSTRZEŻENIE: Błąd formatowania w ${sheetName}: ${formatError}`);
//           }

//       } catch (setValuesError) {
//            Logger.log(`BŁĄD KRYTYCZNY: setValues w ${sheetName}: ${setValuesError}`);
//            SpreadsheetApp.getUi().alert(`Błąd zapisu danych do ${sheetName}.`);
//            return;
//       }
//     } else {
//        Logger.log(`Brak danych do wstawienia dla ${sheetName}.`);
//         if (targetSheet.getLastRow() === 1) {
//              targetSheet.getRange(1, 1, 1, expectedColCount).setFontWeight("bold").setFontFamily("Roboto").setFontSize(8).setVerticalAlignment("middle");
//         }
//     }

//     if (targetSheet.getLastRow() > 0) {
//         try {
//             targetSheet.getRange(1, 1, targetSheet.getLastRow(), maxColsNeeded).createFilter();
//         } catch(filterError) {
//             Logger.log(`OSTRZEŻENIE: Nie utworzono filtra w ${sheetName}: ${filterError}`);
//         }
//     }
//   });
//   Logger.log("=== syncData() - Koniec ===");
// }
// // Funkcja pomocnicza do formatowania dnia tygodnia i daty
// function formatDayAndDate(date) {
//   if (!(date instanceof Date) || isNaN(date.getTime())) return "";
//   const days = ["Niedziela", "Poniedziałek", "Wtorek", "Środa", "Czwartek", "Piątek", "Sobota"];
//   const dayName = days[date.getDay()];
//   const dd = String(date.getDate()).padStart(2, '0');
//   const mm = String(date.getMonth() + 1).padStart(2, '0');
//   return `${dayName} (${dd}.${mm})`;
// }

// function addOrdersForSomeoneToPodsumowanie() {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("DLA KOGOŚ");
//   const podsumowanie = ss.getSheetByName("PODSUMOWANIE");
//   if (!sheet || !podsumowanie) return;
//   const data = sheet.getDataRange().getValues();
//   if (data.length < 2) return;
//   const startRowSummary = 3;
//   let wiersz = startRowSummary + podsumowanie.getLastRow() - 1;

//   for (let i = 1; i < data.length; i++) {
//     const row = data[i];
//     const status = row[4];
//     const odebrane = row[5];
//     if (status === "NOWE" && !odebrane) {
//       // Dodaj do podsumowania: np. kolumna A – Dostawca, kolumna B – "Dla: Imię, produkty"
//       const supplier = row[1];
//       const products = row[2];
//       const person = row[3];
//       // Możesz wstawić jako nowy wiersz w lewej tabeli podsumowania:
//       podsumowanie.appendRow([supplier, `Dla: ${person}\n${products}`, "-", "-"]);
//       // Opcjonalnie: Możesz oznaczyć, że wpis został przeniesiony
//       // sheet.getRange(i+1, 5).setValue("PRZENIESIONO"); // Lub inny status
//     }
//   }
// }
// function updatePodsumowanie() {
//   Logger.log("=== updatePodsumowanie() - Start ===");
//   resetScriptCache();
//   const ss = getActiveSs();
//   const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
//   if (!summarySheet) {
//     Logger.log(`BŁĄD: Nie znaleziono arkusza ${SHEET_NAMES.SUMMARY}.`);
//     SpreadsheetApp.getUi().alert(`BŁĄD: Nie znaleziono arkusza ${SHEET_NAMES.SUMMARY}.`);
//     return;
//   }

//   const summaryColors = getSummaryColors();
//   const overdueSummaryColor = summaryColors.expired;
//   const ordersToDisplay = [];
//   const addedSuppliers = new Set();
//   const now = new Date();
//   const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());

//   // --- ZBIERAMY DOSTAWCÓW DO LEWEJ TABELI ---
//   SHEET_NAMES.TARGETS.forEach(sheetName => {
//     const sheet = ss.getSheetByName(sheetName);
//     if (!sheet) return;
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return;
//     const cols = Math.max(COL_TARGET.NEXT_DATE + 1, sheet.getLastColumn());
//     const data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
//     data.forEach((r, i) => {
//       const sup = String(r[COL_TARGET.SUPPLIER] || "").trim();
//       const rawNext = r[COL_TARGET.NEXT_DATE];
//       if (!sup || addedSuppliers.has(sup.toUpperCase()) || !rawNext) return;
//       let d = rawNext instanceof Date
//             ? rawNext
//             : (typeof rawNext === 'number'
//                 ? fromSerialToJSDate(rawNext)
//                 : new Date(rawNext));
//       if (isNaN(d.getTime())) return;
//       const dayOnly = new Date(d.getFullYear(), d.getMonth(), d.getDate());
//       const isDue = dayOnly.getTime() <= today.getTime();
//       const isOverdue = dayOnly.getTime() < today.getTime();
//       if (!isDue) return;
//       const note = isOverdue
//         ? `PO TERMINIE (${Utilities.formatDate(d, Session.getScriptTimeZone(), "dd.MM")})`
//         : "";
//       ordersToDisplay.push({
//         supplier: sup,
//         notes: note,
//         shift: "-",
//         typ: "-",
//         isOverdue: isOverdue
//       });
//       addedSuppliers.add(sup.toUpperCase());
//     });
//   });

//   // --- DODAJEMY ZAMÓWIENIA „DLA KOGOŚ” ---
//   const fs = ss.getSheetByName("DLA KOGOŚ");
//   if (fs) {
//     const data = fs.getDataRange().getValues();
//     for (let i = 1; i < data.length; i++) {
//       const [date, sup, products, person, status, taken] = data[i];
//       if (status === "NOWE" && !taken) {
//         ordersToDisplay.push({
//           supplier: sup,
//           notes: person,            // tylko imię w kolumnie Uwagi
//           shift: "[DLA KOGOŚ]",     // stały tekst w kol C
//           typ: "-",                 // kol D domyślnie "-"
//           isOverdue: false
//         });
//       }
//     }
//   }

//   // --- SORTOWANIE: przeterminowane → dzisiaj → „dla kogoś” na końcu ---
//   ordersToDisplay.sort((a, b) => {
//     if (a.isOverdue !== b.isOverdue) return a.isOverdue ? -1 : 1;
//     if (a.shift === "[DLA KOGOŚ]" && b.shift !== "[DLA KOGOŚ]") return 1;
//     if (b.shift === "[DLA KOGOŚ]" && a.shift !== "[DLA KOGOŚ]") return -1;
//     return 0;
//   });

//   // --- BUDOWANIE PRAWEJ TABELI (TEN TYDZIEŃ) ---
//   const suppliersForWeek = [];
//   const leftSet = new Set(ordersToDisplay.map(o => o.supplier.toUpperCase()));
//   SHEET_NAMES.TARGETS.forEach(sheetName => {
//     const sheet = ss.getSheetByName(sheetName);
//     if (!sheet) return;
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return;
//     const cols = Math.max(COL_TARGET.NEXT_DATE + 1, sheet.getLastColumn());
//     const data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
//     data.forEach(r => {
//       const sup = String(r[COL_TARGET.SUPPLIER] || "").trim();
//       if (!sup || leftSet.has(sup.toUpperCase())) return;
//       let d = r[COL_TARGET.NEXT_DATE] instanceof Date
//             ? r[COL_TARGET.NEXT_DATE]
//             : (typeof r[COL_TARGET.NEXT_DATE] === 'number'
//                 ? fromSerialToJSDate(r[COL_TARGET.NEXT_DATE])
//                 : new Date(r[COL_TARGET.NEXT_DATE]));
//       if (isNaN(d.getTime())) return;
//       const dayStart = new Date(today);
//       const dayEnd = new Date(today); dayEnd.setHours(23,59,59,999);
//       const monday = new Date(today); monday.setDate(today.getDate() - ((today.getDay()+6)%7));
//       const friday = new Date(monday); friday.setDate(monday.getDate()+4);
//       if (d > dayEnd && d >= monday && d <= friday) {
//         const names = ["Niedziela","Poniedziałek","Wtorek","Środa","Czwartek","Piątek"];
//         const lbl = `${names[d.getDay()]} (${Utilities.formatDate(d, Session.getScriptTimeZone(), "dd.MM")})`;
//         suppliersForWeek.push({ supplier: sup, plannedFor: lbl, shift: "-", status: "-" });
//       }
//     });
//   });
//   const orderMap = { "Poniedziałek":1, "Wtorek":2, "Środa":3, "Czwartek":4, "Piątek":5 };
//   const finalRight = suppliersForWeek
//     .map(o => {
//       const m = o.plannedFor.match(/^([^\s]+)/);
//       return [o.supplier, o.plannedFor, o.shift, o.status, orderMap[m ? m[1] : ""] || 99];
//     })
//     .sort((a,b) => a[4] - b[4])
//     .map(r => r.slice(0,4));

//   // --- CZYSZCZENIE PODSUMOWANIA ---
//   const start = 3;
//   const last = summarySheet.getLastRow();
//   const rows = last >= start ? last - start + 1 : 0;
//   if (rows > 0) {
//     summarySheet.getRange(start,1,rows,4).clearContent().clearFormat().clearDataValidations();
//     summarySheet.getRange(start,6,rows,4).clearContent().clearFormat();
//     summarySheet.getRange(start,8, summarySheet.getMaxRows()-start+1,2).clearDataValidations();
//   }

//   // --- WYPEŁNIANIE LEWEJ TABELI ---
//   if (ordersToDisplay.length) {
//     const left = ordersToDisplay.map(o => [o.supplier,o.notes,o.shift,o.typ]);
//     const rngLeft = summarySheet.getRange(start,1,left.length,4)
//       .setValues(left)
//       .setFontFamily("Roboto").setFontSize(8)
//       .setVerticalAlignment("middle").setHorizontalAlignment("center")
//       .setBorder(true,true,true,true,true,true,"#000000",SpreadsheetApp.BorderStyle.SOLID);
//     left.forEach((_, i) => {
//       const rowIdx = start + i;
//       summarySheet.setRowHeight(rowIdx,27);
//       if (ordersToDisplay[i].isOverdue) {
//         summarySheet.getRange(rowIdx,1,1,4).setBackground(overdueSummaryColor);
//       } else if (ordersToDisplay[i].shift === "[DLA KOGOŚ]") {
//         summarySheet.getRange(rowIdx,1,1,4).setBackground("#e3ebf7");
//       } else {
//         summarySheet.getRange(rowIdx,1,1,4).setBackground(null);
//       }
//     });

//     // --- WALIDACJE INDYWIDUALNIE PER WIERSZ ---
//     const ruleTyp = SpreadsheetApp.newDataValidation()
//       .requireValueInList(["-","GŁÓWNE","POBOCZNE"], true)
//       .setAllowInvalid(false).build();

//     for (let i = 0; i < ordersToDisplay.length; i++) {
//       const row = start + i;
//       if (ordersToDisplay[i].shift === "[DLA KOGOŚ]") {
//         // tylko tekst, bez walidacji
//         summarySheet.getRange(row,3)
//           .setValue("[DLA KOGOŚ]")
//           .clearDataValidations();
//         summarySheet.getRange(row,4)
//           .setValue("-")
//           .setDataValidation(ruleTyp);
//       } else {
//         // normalny dropdown przesunięć
//         const ruleShift = SpreadsheetApp.newDataValidation()
//           .requireValueInList(
//             ["-","1 TYDZIEŃ","2 TYGODNIE","3 TYGODNIE","4 TYGODNIE","5 TYGODNI","6 TYGODNI"],
//             true
//           ).setAllowInvalid(false).build();
//         summarySheet.getRange(row,3).setDataValidation(ruleShift);
//         summarySheet.getRange(row,4).setDataValidation(ruleTyp);
//       }
//     }
//   }

//   // --- WYPEŁNIANIE PRAWEJ TABELI ---
//   if (finalRight.length) {
//     const rngRight = summarySheet.getRange(start,6,finalRight.length,4)
//       .setValues(finalRight)
//       .setFontFamily("Roboto").setFontSize(8)
//       .setVerticalAlignment("middle").setHorizontalAlignment("center")
//       .setBorder(true,true,true,true,true,true,"#000000",SpreadsheetApp.BorderStyle.SOLID);
//     finalRight.forEach((_,i) => summarySheet.setRowHeight(start+i,27));
//     const ruleShiftR = SpreadsheetApp.newDataValidation()
//       .requireValueInList(["-","1 TYDZIEŃ","2 TYGODNIE","3 TYGODNIE","4 TYGODNIE","5 TYGODNI","6 TYGODNI"], true)
//       .setAllowInvalid(false).build();
//     summarySheet.getRange(start,8,finalRight.length,1).setDataValidation(ruleShiftR);
//     const ruleStatR = SpreadsheetApp.newDataValidation()
//       .requireValueInList(["-","ZAMÓWIONE"], true)
//       .setAllowInvalid(false).build();
//     summarySheet.getRange(start,9,finalRight.length,1).setDataValidation(ruleStatR);
//     finalRight.forEach((o,i) => {
//       const m = o[1].match(/\((\d{2})\.(\d{2})\)/);
//       if (m) {
//         const day = parseInt(m[1],10), month = parseInt(m[2],10)-1;
//         const c = getRowColorForDate(new Date(today.getFullYear(),month,day));
//         summarySheet.getRange(start+i,6,1,4).setBackground(c||null);
//       }
//     });
//   }

//   Logger.log("=== updatePodsumowanie() - Koniec ===");
// }










// /**
//  * Znajduje wiersz dostawcy w USTAWIENIACH.
//  * @param {string} supplierName Nazwa dostawcy.
//  * @param {Array<Array<any>>} [settingsData] Dane z USTAWIENIA.
//  * @returns {number} Indeks wiersza (1-based) lub -1.
//  */
// function findSettingsRowIndex(supplierName, settingsData) {
//     if (!supplierName) return -1;
//     const data = settingsData || getSettingsData();
//     if (!data || data.length < 2 || COL_SETTINGS.SUPPLIER === -1) return -1;
//     const searchName = String(supplierName).trim().toUpperCase();
//     for (let i = 1; i < data.length; i++) {
//         if (String(data[i][COL_SETTINGS.SUPPLIER]).trim().toUpperCase() === searchName) {
//             return i + 1;
//         }
//     }
//     return -1;
// }

// /**
//  * Znajduje wiersz i arkusz docelowy dla dostawcy.
//  * @param {string} supplierName Nazwa dostawcy.
//  * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss Arkusz.
//  * @returns {{sheet: GoogleAppsScript.Spreadsheet.Sheet, rowIndex: number, sheetName: string}|null} Info lub null.
//  */
// function findSupplierRow(supplierName, ss) {
//     if (!supplierName) return null;
//     const searchName = String(supplierName).trim().toUpperCase();
//     for (const sheetName of SHEET_NAMES.TARGETS) {
//         const sheet = ss.getSheetByName(sheetName);
//         if (!sheet) continue;
//         const lastRow = sheet.getLastRow();
//         if (lastRow < 2) continue;
//         const supplierColumnValues = sheet.getRange(2, COL_TARGET.SUPPLIER + 1, lastRow - 1, 1).getValues();
//         for (let i = 0; i < supplierColumnValues.length; i++) {
//             if (String(supplierColumnValues[i][0]).trim().toUpperCase() === searchName) {
//                 return { sheet: sheet, rowIndex: i + 2, sheetName: sheetName };
//             }
//         }
//     }
//     return null;
// }


// /**
//  * Główna funkcja obsługująca zdarzenie edycji.
//  * @param {GoogleAppsScript.Events.SheetsOnEdit} e Obiekt zdarzenia.
//  */
// function onEdit(e) {
//   if (!e || !e.range || !e.source) return;

//   resetScriptCache();
//   const ss = e.source;
//   const sheet = e.range.getSheet();
//   const sheetName = sheet.getName();
//   const rowIndex = e.range.getRow();
//   const colIndex = e.range.getColumn();
//   const newValue = e.value;
//   const oldValue = e.oldValue;

//   // Docelowe arkusze (POLSKA, ZAGRANICA, IMPORT) – od razu liczenie dat i kolorowanie po edycji F/H
//   if (SHEET_NAMES.TARGETS.includes(sheetName) && rowIndex >= 2) {
//     if ([COL_TARGET.ORDER_DATE + 1, COL_TARGET.SHIFT_DATE + 1].includes(colIndex)) {
//       if (colIndex === COL_TARGET.ORDER_DATE + 1 && typeof newValue === 'number' && newValue > 0) {
//         const convertedDate = fromSerialToJSDate(newValue);
//         if (convertedDate) {
//           e.range.setValue(convertedDate).setNumberFormat("yyyy-mm-dd");
//         } else {
//           Logger.log(`OSTRZEŻENIE: Nieudana konwersja ${newValue} na datę w F${rowIndex}.`);
//           return;
//         }
//       }
//       SpreadsheetApp.flush();
//       recalcAndColorRow(sheet, rowIndex);
//       return;
//     }
//     if (colIndex === COL_TARGET.STOCK + 1) {
//       SpreadsheetApp.getUi().alert('Zmiana ZAPAS tylko w "USTAWIENIA". Cofnięto.');
//       try { e.range.setValue(oldValue); } catch (revertError) {}
//       return;
//     }
//     if (colIndex >= COL_TARGET.SUPPLIER + 1 && colIndex <= COL_TARGET.EXTRA + 1) {
//       SpreadsheetApp.getActiveSpreadsheet().toast(
//         `Zmiany w tej kolumnie zostaną nadpisane.`, 'Info', 5
//       );
//       return;
//     }
//   }

//   // USTAWIENIA – tylko info o potrzebie synchronizacji
//   if (sheetName === SHEET_NAMES.SETTINGS && rowIndex >= 2) {
//     const editedColIndex = colIndex - 1;
//     const keyColumns = [
//       COL_SETTINGS.LOCATION, COL_SETTINGS.INTERVAL, COL_SETTINGS.STOCK,
//       COL_SETTINGS.SUPPLIER, COL_SETTINGS.PICKUP, COL_SETTINGS.NOTES,
//       COL_SETTINGS.MAILS, COL_SETTINGS.EXTRA
//     ];
//     if (keyColumns.includes(editedColIndex)) {
//       SpreadsheetApp.getActiveSpreadsheet().toast(
//         'Zmodyfikowano ustawienia. Uruchom synchronizację z menu.', 'Zmiana w USTAWIENIACH', 10
//       );
//     }
//     return;
//   }

//   // PODSUMOWANIE – teraz NIE realizujemy natychmiastowo ani SHIFT, ani ZAMÓWIONE
//   if (sheetName === SHEET_NAMES.SUMMARY && rowIndex >= 3) {
//     SpreadsheetApp.getActiveSpreadsheet().toast(
//       'Zmiany w przesunięciu lub statusie zamówienia zostaną przetworzone automatycznie o 23:00.',
//       'Automatyczna realizacja', 7
//     );
//     return;
//   }
// }


// /**
//  * Obsługa zdarzenia zmiany struktury arkusza.
//  * @param {GoogleAppsScript.Events.SheetsOnChange} e Obiekt zdarzenia.
//  */
// function onChangeHandler(e) {
//   Logger.log(`onChangeHandler: ChangeType='${e.changeType}'`);
//   if (e.changeType === 'REMOVE_ROW') {
//        SpreadsheetApp.getActiveSpreadsheet().toast('Wykryto usunięcie wiersza. Rozważ synchronizację.', 'Zmiana Struktury', 10);
//   }
// }

// /**
//  * Zapisuje wpis do arkusza HISTORIA: [data zamówienia, dostawca, data kolejnego, status]
//  * @param {Date|string} orderDate Data zamówienia
//  * @param {string} supplier Nazwa dostawcy
//  * @param {Date|string|null} nextDate Data kolejnego zamówienia (lub null)
//  * @param {string} status Status wpisu ("ZREALIZOWANE" lub "PRZESUNIĘTE")
//  */
// function logHistorySimple(orderDate, supplier, nextDate, status) {
//   const ss = getActiveSs();
//   const historySheet = ss.getSheetByName(SHEET_NAMES.HISTORY);
//   if (!historySheet) {
//     Logger.log("Brak arkusza HISTORIA!");
//     return;
//   }

//   // Parsowanie i formatowanie dat
//   let orderDateStr = "";
//   if (orderDate instanceof Date && !isNaN(orderDate.getTime())) {
//     orderDateStr = Utilities.formatDate(orderDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
//   } else if (typeof orderDate === "string" && orderDate.length >= 8) {
//     orderDateStr = orderDate;
//   }

//   let nextDateStr = "";
//   if (nextDate instanceof Date && !isNaN(nextDate.getTime())) {
//     nextDateStr = Utilities.formatDate(nextDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
//   } else if (typeof nextDate === "string" && nextDate.length >= 8) {
//     nextDateStr = nextDate;
//   }

//   // Uzupełniamy wiersz
//   const newRow = [orderDateStr, supplier || "", nextDateStr, status || ""];
//   historySheet.appendRow(newRow);
// }

// function processDailyOrders() {
//   Logger.log("=== processDailyOrders() - Start ===");
//   resetScriptCache();
//   const ss = getActiveSs();
//   const summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
//   if (!summarySheet) {
//     Logger.log("Brak arkusza PODSUMOWANIE!");
//     return;
//   }

//   const startRow = 3;
//   const lastRow = summarySheet.getLastRow();
//   if (lastRow < startRow) {
//     Logger.log("Brak pozycji do obsłużenia.");
//     return;
//   }

//   // Pobranie lewego bloku (A–D)
//   const leftData = summarySheet.getRange(startRow, 1, lastRow - startRow + 1, 4).getValues();
//   const settingsDict = buildUstawieniaDictionary();
//   const today = new Date();
//   const todayStr = formatDateToString(today);

//   for (let i = 0; i < leftData.length; i++) {
//     let [supplier, notes, shift, typ] = leftData[i].map(v => (v||"").toString().trim());
//     if (!supplier) continue;

//     // 1) Zamówienia „dla kogoś” (POBOCZNE + shift "[DLA KOGOŚ]")
//     if (typ === "POBOCZNE" && shift === "[DLA KOGOŚ]") {
//       const fs = ss.getSheetByName("DLA KOGOŚ");
//       if (fs) {
//         const data = fs.getDataRange().getValues();
//         for (let j = 1; j < data.length; j++) {
//           const [dateEntry, sup, products, person, status, taken] = data[j];
//           if (sup.toString().trim() === supplier
//               && person.toString().trim() === notes
//               && status === "NOWE"
//               && !taken) {
//             // 1. zmień status w arkuszu DLA KOGOŚ
//             fs.getRange(j+1, 5).setValue("ZAMÓWIONE");
//             ustawCheckBoxDlaWierszaDlaKogos(fs, j+1, 6);
//             // 2. dodaj do historii
//             addSimpleOrderForSomeoneHistory(dateEntry, sup, products, person, "ZAMÓWIONE");
//             break;
//           }
//         }
//       }
//       // 3. usuń z PODSUMOWANIA
//       summarySheet.getRange(startRow + i, 1, 1, 4).clearContent();
//       continue;
//     }

//     // 2) Przesunięcie GŁÓWNE (typ "GŁÓWNE")
//     if (typ === "GŁÓWNE" && shift && shift !== "-") {
//       const m = shift.match(/(\d+)/);
//       if (m) {
//         const weeks = parseInt(m[1],10);
//         const targetInfo = findSupplierRow(supplier, ss);
//         if (targetInfo) {
//           const vals = targetInfo.sheet
//             .getRange(targetInfo.rowIndex, 1, 1,
//               Math.max(COL_TARGET.NEXT_DATE+1, targetInfo.sheet.getLastColumn())
//             ).getValues()[0];
//           let base = null;
//           if (vals[COL_TARGET.NEXT_DATE]) base = vals[COL_TARGET.NEXT_DATE] instanceof Date
//               ? vals[COL_TARGET.NEXT_DATE]
//               : fromSerialToJSDate(vals[COL_TARGET.NEXT_DATE]);
//           else if (vals[COL_TARGET.ORDER_DATE]) base = vals[COL_TARGET.ORDER_DATE] instanceof Date
//               ? vals[COL_TARGET.ORDER_DATE]
//               : fromSerialToJSDate(vals[COL_TARGET.ORDER_DATE]);
//           if (base) {
//             const newDate = calculateNextOrderDate(base, weeks);
//             if (newDate) {
//               const str = formatDateToString(newDate);
//               targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE+1).setValue(str);
//               recalcAndColorRow(targetInfo.sheet, targetInfo.rowIndex, settingsDict);
//               addSimpleHistoryEntry(todayStr, supplier, str, `PRZESUNIĘTE (${weeks})`);
//             }
//           }
//         }
//       }
//     }

//     // 3) GŁÓWNE zamówienie (typ "GŁÓWNE" i shift "-" lub niezależnie)
//     if (typ === "GŁÓWNE") {
//       const targetInfo = findSupplierRow(supplier, ss);
//       if (targetInfo) {
//         // F = DZIŚ
//         targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.ORDER_DATE+1).setValue(todayStr);
//         // H = wyczyść
//         targetInfo.sheet.getRange(targetInfo.rowIndex, COL_TARGET.SHIFT_DATE+1).clearContent();
//         // G = NEXT
//         const interval = settingsDict[supplier]?.interval;
//         let next = null;
//         if (interval != null) {
//           next = calculateNextOrderDate(today, interval);
//           if (next) {
//             targetInfo.sheet
//               .getRange(targetInfo.rowIndex, COL_TARGET.NEXT_DATE+1)
//               .setValue(formatDateToString(next));
//           }
//         }
//         recalcAndColorRow(targetInfo.sheet, targetInfo.rowIndex, settingsDict);
//         addSimpleHistoryEntry(todayStr, supplier,
//           next ? formatDateToString(next) : "", "ZREALIZOWANE");
//       }
//     }

//     // po obsłudze usuń wiersz z podsumowania
//     summarySheet.getRange(startRow + i, 1, 1, 4).clearContent();
//   }

//   // odświeżenie podsumowania
//   updatePodsumowanie();
//   if (typeof stylizePodsumowanie === "function") stylizePodsumowanie();
//   Logger.log("=== processDailyOrders() - Koniec ===");
// }


// // Dodaje wpis do historii (lewa/prawa tabela)
// function addSimpleHistoryEntry(dataZamowienia, dostawca, dataKolejnego, status) {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("HISTORIA");
//   if (!sheet) return;
//   let lastRow = sheet.getLastRow();
//   let insertRow = 2;
//   if (lastRow >= 2) {
//     const colA = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
//     for (let i = 0; i < colA.length; i++) {
//       if (!colA[i][0]) {
//         insertRow = i + 2;
//         break;
//       }
//       insertRow = lastRow + 1;
//     }
//   }
//   sheet.getRange(insertRow, 1, 1, 4).setValues([[dataZamowienia, dostawca, dataKolejnego, status]]);
// }

// // Dodaje wpis do historii „dla kogoś” (prawa tabela w arkuszu HISTORIA)
// function addSimpleOrderForSomeoneHistory(dataWpisu, dostawca, produkty, osoba, status) {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("HISTORIA");
//   if (!sheet) return;
//   let lastRow = sheet.getLastRow();
//   let insertRow = 2;
//   if (lastRow >= 2) {
//     const colF = sheet.getRange(2, 6, lastRow - 1, 1).getValues();
//     for (let i = 0; i < colF.length; i++) {
//       if (!colF[i][0]) {
//         insertRow = i + 2;
//         break;
//       }
//       insertRow = lastRow + 1;
//     }
//   }
//   sheet.getRange(insertRow, 6, 1, 5).setValues([[dataWpisu, dostawca, produkty, osoba, status]]);
// }

// // Dodaje checkbox do kolumny ODEBRANE (kol. 6)
// function ustawCheckBoxDlaWierszaDlaKogos(sheet, row, col) {
//   const cell = sheet.getRange(row, col);
//   const rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
//   cell.setDataValidation(rule);
//   cell.setValue(false);
// }




// /**
//  * Cykliczne odświeżanie danych.
//  */
// function scheduledRefresh() {
//   Logger.log("=== scheduledRefresh() Triggered ===");
//   resetScriptCache();
//   const ss = getActiveSs();
//   const settingsDict = buildUstawieniaDictionary(); // Użyje nowej logiki interwałów
//   if (!settingsDict || Object.keys(settingsDict).length === 0) {
//       Logger.log("scheduledRefresh: Brak ustawień.");
//       return;
//   }
//   SHEET_NAMES.TARGETS.forEach(sheetName => {
//     const sheet = ss.getSheetByName(sheetName);
//     if (!sheet) { Logger.log(`scheduledRefresh: Pomijam ${sheetName}.`); return; }
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) { Logger.log(`scheduledRefresh: Brak danych w ${sheetName}.`); return; }
//     Logger.log(`scheduledRefresh: Odświeżam ${sheetName}...`);
//     for (let i = 2; i <= lastRow; i++) {
//       try {
//         recalcAndColorRow(sheet, i, settingsDict); // Użyje nowej logiki interwałów
//       } catch (err) {
//           Logger.log(`BŁĄD (scheduledRefresh) wiersz ${i} w ${sheetName}: ${err}`);
//       }
//     }
//     Logger.log(`scheduledRefresh: Zakończono ${sheetName}.`);
//   });
//   updatePodsumowanie();
//   Logger.log("=== scheduledRefresh() Done ===");
// }

// /**
//  * Dodaje niestandardowe menu.
//  */
// /**
//  * Wyświetla okienko z danymi dostawcy z arkusza USTAWIENIA (dla zaznaczonej komórki).
//  */
// function showSupplierDetails() {
//   resetScriptCache();
//   const ss = getActiveSs();
//   const sheet = ss.getActiveSheet();
//   const range = sheet.getActiveRange();
//   if (!range) {
//     SpreadsheetApp.getUi().alert("Zaznacz komórkę z nazwą dostawcy.");
//     return;
//   }
//   const cellValue = String(range.getValue()).trim();
//   if (!cellValue) {
//     SpreadsheetApp.getUi().alert("Zaznaczona komórka jest pusta.");
//     return;
//   }

//   // Pobieramy dane z USTAWIENIA
//   const settingsData = getSettingsData();
//   if (!settingsData || settingsData.length < 2) {
//     SpreadsheetApp.getUi().alert("Brak danych w arkuszu USTAWIENIA.");
//     return;
//   }
//   const headers = settingsData[0];
//   let row = null;
//   for (let i = 1; i < settingsData.length; i++) {
//     if (String(settingsData[i][COL_SETTINGS.SUPPLIER] || "").trim().toUpperCase() === cellValue.toUpperCase()) {
//       row = settingsData[i];
//       break;
//     }
//   }
//   if (!row) {
//     SpreadsheetApp.getUi().alert(`Nie znaleziono dostawcy "${cellValue}" w USTAWIENIA.`);
//     return;
//   }

//   // Identyfikujemy kolumnę maila
//   const mailColIdx = COL_SETTINGS.MAILS;
//   const mailVal = mailColIdx >= 0 ? String(row[mailColIdx] || "").trim() : "";

//   // Tworzymy HTML z przyciskiem do kopiowania maila jeśli jest adres
//   let html = `
//     <div style="font-family:Roboto,Arial,sans-serif; font-size:13px;">
//       <table style="border-collapse:collapse;min-width:350px;">
//         <tbody>
//   `;
//   for (let i = 0; i < headers.length; i++) {
//     html += `
//       <tr>
//         <td style="border:1px solid #bbb;padding:5px 12px;background:#f5f5f5;font-weight:bold;min-width:110px;">${headers[i]}</td>
//         <td style="border:1px solid #bbb;padding:5px 12px;background:#fff;">
//           ${(i === mailColIdx && mailVal)
//             ? `<span id="mailVal" style="font-weight:bold;">${mailVal}</span>
//                <button style="margin-left:10px;padding:2px 12px;font-size:12px;">Kopiuj e-mail</button>`
//             : (row[i] != null ? row[i] : "")}
//         </td>
//       </tr>
//     `;
//   }
//   SpreadsheetApp.getUi().showModalDialog(
//     HtmlService.createHtmlOutput(html).setWidth(440).setHeight(38 + headers.length*34),
//     `Dane dostawcy: ${cellValue}`
//   );
// }

// function showOrderForSomeoneDialog() {
//   const html = HtmlService
//     .createHtmlOutputFromFile('OrderForSomeoneDialog')
//     .setWidth(800)   // szerokość okna
//     .setHeight(600)  // wysokość okna
//     .setSandboxMode(HtmlService.SandboxMode.IFRAME);
//   SpreadsheetApp.getUi().showModalDialog(html, 'Dodaj zamówienia dla kogoś');
// }

// /**
//  * Batch-dodaje zamówienia dla kogoś do arkusza i odświeża podsumowanie.
//  * entries — tablica obiektów {supplier, products, person}.
//  */
// function batchAddOrdersForSomeone(entries) {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("DLA KOGOŚ");
//   if (!sheet) throw new Error("Brak arkusza 'DLA KOGOŚ'");
//   const today = new Date();
//   const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
//   entries.forEach(e => {
//     sheet.appendRow([todayStr, e.supplier, e.products, e.person, "NOWE", false]);
//   });
//   // Opcjonalnie od razu odświeżamy podsumowanie
//   processDailyOrders();
// }

// function addOrderForSomeone(dostawca, produkty, osoba) {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("DLA KOGOŚ");
//   if (!sheet) {
//     SpreadsheetApp.getUi().alert("Brak arkusza 'DLA KOGOŚ'.");
//     return;
//   }
//   const now = new Date();
//   const dataWpisu = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");
//   // [Data wpisu, Dostawca, Produkty, Osoba, Status, Odebrane]
//   sheet.appendRow([dataWpisu, dostawca, produkty, osoba, "NOWE", false]);
// }
// function clearDeliveredOrdersForSomeone() {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("DLA KOGOŚ");
//   if (!sheet) return;
//   const data = sheet.getDataRange().getValues();
//   const toDelete = [];
//   for (let i = data.length - 1; i >= 1; i--) {
//     if (data[i][5] === true || data[i][5] === "TRUE" || String(data[i][5]).toUpperCase() === "TAK") {
//       sheet.deleteRow(i + 1);
//     }
//   }
// }


// // Ta funkcja będzie wywoływana z HTML, pobiera listę dostawców:
// function getSupplierListFromSettings() {
//   const settingsData = getSettingsData();
//   const suppliers = [];
//   if (settingsData && settingsData.length > 1 && COL_SETTINGS.SUPPLIER !== -1) {
//     for (let i = 1; i < settingsData.length; i++) {
//       const val = (settingsData[i][COL_SETTINGS.SUPPLIER] || '').toString().trim();
//       if (val) suppliers.push(val);
//     }
//   }
//   return suppliers;
// }

// // Funkcja obsługująca zapis zamówienia
// function saveOrderForSomeone(supplier, products, person) {
//   const ss = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = ss.getSheetByName("DLA KOGOŚ");
//   if (!sheet) return;
//   const data = [formatDateToString(new Date()), supplier, products, person, "NOWE", ""];
//   sheet.appendRow(data);
// }

// function onOpen() {
//   SpreadsheetApp.getUi()
//     .createMenu('Aktualizowanie danych')
//       .addItem('Dodaj zamówienie dla kogoś', 'showOrderForSomeoneDialog')
//         .addSeparator()
//       .addItem('Synchronizuj Dane (USTAWIENIA -> Docelowe)', 'syncData')
//       .addItem('Aktualizuj PODSUMOWANIE', 'processDailyOrders')
//         .addSeparator()
//       .addItem('Odśwież Wszystko (Daty, Kolory, Podsumowanie)', 'scheduledRefresh')
//       .addToUi();

//   SpreadsheetApp.getUi()
//     .createMenu('Dostawcy')
//       .addItem('Pokaż dane dostawcy (szybko)', 'showSupplierDetails')
//       .addToUi();

//   resetScriptCache();
//   Logger.log("Menu 'Narzędzia Zamówień' oraz 'Skróty Dostawcy' dodane.");
// }