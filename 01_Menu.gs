function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Calendario 2027')
    .addItem('Crea o apri scheda evento', 'apriScheda27')
    .addItem('Genera documento con istruzioni', 'creaDocumento27')
    .addToUi();
}

function apriScheda27() {
  const ss = SpreadsheetApp.getActive();
  const calendar = ss.getSheetByName('Calendario');
  const row = calendar.getActiveCell().getRow();
  if (ss.getActiveSheet() !== calendar && ss.getActiveSheet().getName() !== 'Calendario') {
    throw Error('Seleziona un evento nel calendario');
  }
  if (row < 2 || !calendar.getRange(row, 2).getValue()) {
    throw Error('Seleziona una riga con data');
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const cell = calendar.getRange(row, 1);
    if (!cell.getValue()) cell.setValue('E27-' + Utilities.getUuid().slice(0, 8));
    const id = cell.getDisplayValue();
    const tab = kind => ss.getSheetByName(id + ' · ' + kind);
    const ref = kind => "'" + tab(kind).getName() + "'!";

    for (const kind of ['Spese', 'Attività', 'Partecipanti', 'Documenti']) {
      if (tab(kind)) continue;
      const sheet = ss.insertSheet(id + ' · ' + kind, {
        template: ss.getSheetByName('Modello · ' + kind)
      });
      if (kind === 'Spese') {
        sheet.getRange('K1').setValue(id);
        sheet.getRange('H1').setFormula('=INDEX(Calendario!M:M;MATCH(K1;Calendario!A:A;0))');
        sheet.getRange('D8:I8').clearContent();
      }
      if (kind === 'Attività') {
        const profile = activityProfileForEventV14_({ TIPO: calendar.getRange(row, 5).getValue() });
        const rules = activityConfigForProfileV14_(profile);
        if (rules.length) {
          sheet.getRange(2, 1, rules.length, 2).setValues(rules.map(rule => [rule.objectiveName, rule.task]));
        }
        sheet.getRange('H2:H').setDataValidation(
          SpreadsheetApp.newDataValidation().requireValueInList(['Pagamento', 'Fattura']).build()
        );
      }
      if (kind === 'Documenti') {
        sheet.getRange('A2').setDataValidation(
          SpreadsheetApp.newDataValidation().requireValueInList(DOCUMENT_TEMPLATES.map(template => template.label)).build()
        );
      }
    }

    const activities = ref('Attività');
    const expenses = ref('Spese');
    calendar.getRange(row, 14).setFormula(
      '=HYPERLINK("#gid=' + tab('Attività').getSheetId() +
      '";IFERROR(TEXTJOIN(CHAR(10);TRUE;MAP(UNIQUE(FILTER(' + activities + 'A2:A;' +
      activities + 'A2:A<>""));LAMBDA(o;o&" "&COUNTIFS(' + activities + 'A2:A;o;' +
      activities + 'D2:D;TRUE)&"/"&COUNTIF(' + activities + 'A2:A;o))));"Apri scheda"))'
    ).setWrap(true);
    calendar.getRange(row, 15).setFormula(
      '="Pagato "&TEXT(' + expenses + 'B1;"0.00 €")&CHAR(10)&"Da pagare "&TEXT(' +
      expenses + 'D1;"0.00 €")&CHAR(10)&"Totale "&TEXT(' + expenses + 'F1;"0.00 €")'
    ).setWrap(true);
    ss.setActiveSheet(tab('Attività'));
  } finally {
    lock.releaseLock();
  }
}

function creaDocumento27() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getActiveSheet();
  const [id, kind] = sheet.getName().split(' · ');
  if (kind !== 'Documenti' || id === 'Modello') throw Error('Apri Documenti dell’evento');

  const spec = DOCUMENT_TEMPLATES.find(template => template.label === sheet.getRange('A2').getValue());
  if (!spec) throw Error('Scegli il modello in A2');

  const event = findCalendarEventById_(id).event;
  const replacements = buildEventDocumentReplacements_(id, event, spec.key);
  const participants = ss.getSheetByName(id + ' · Partecipanti').getDataRange().getDisplayValues().slice(1);
  const athletes = participants.filter(row => (row[0] || row[1]) && (!row[4] || normalize_(row[4]) === 'ATLETA'));
  replacements['lista atleti'] = athletes.map(row => [row[0], row[1], row[3]].filter(Boolean).join(' ')).join('\n');
  replacements['numero atleti'] = String(athletes.length);
  if (spec.key === 'OSPITALITA') replacements.N = String(athletes.length);

  const note = sheet.getRange('B2').getDisplayValue().trim();
  replacements.istruzioni = note;
  const folder = getOrCreateFolderByNameV2_(DriveApp.getFolderById('1F3snYli2-YRyw46_kH-z5xHjQX00cfq6'), id);
  const name = uniqueDocumentName_(folder, buildGeneratedDocumentName_(spec.key, event, replacements));
  const file = DriveApp.getFileById(spec.id).makeCopy(name, folder);
  fillGoogleDocPlaceholdersV2_(file.getId(), replacements);

  const doc = DocumentApp.openById(file.getId());
  if (note && !doc.getBody().getText().includes(note)) doc.getBody().appendParagraph(note);
  doc.saveAndClose();

  sheet.appendRow([file.getName(), new Date(), file.getUrl()]);
  registerGeneratedDocument_(id, spec, file, file.getName());
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const [id, kind] = sheet.getName().split(' · ');
  if (id === 'Calendario') return calendarEdit27(e);
  if (id === 'Modello' || !['Spese', 'Attività'].includes(kind)) return;

  const ss = e.source;
  const expenses = ss.getSheetByName(id + ' · Spese');
  if (!expenses) return;
  if (kind === 'Spese' && e.range.getA1Notation() === 'H4' && e.value === 'TRUE') {
    registra27(ss, expenses, id);
  }

  const tasks = ss.getSheetByName(id + ' · Attività');
  if (!tasks) return;
  SpreadsheetApp.flush();
  const practices = expenses.getRange(8, 1, Math.max(1, expenses.getLastRow() - 7), 9).getValues();
  tasks.getDataRange().getValues().slice(1).forEach((task, index) => {
    const type = normalize_(task[7]);
    if (!task[6] || !['PAGAMENTO', 'FATTURA'].includes(type)) return;
    const practice = practices.find(row => String(row[0]) === String(task[6]));
    const done = !!practice && (type === 'FATTURA' ? practice[7] === true : practice[3] > 0 && practice[4] === 0);
    if (task[3] !== done) tasks.getRange(index + 2, 4).setValue(done);
  });
}

function registra27(ss, expenses, id) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const [type, reference, amount, description, mode, date, commitment, ready] = expenses.getRange('A4:H4').getValues()[0];
    if (!ready) return;
    const quote = type === 'Preventivo';
    if ((!quote && type !== 'Pagamento') || typeof amount !== 'number' || amount <= 0 ||
        !String(description).trim() || (!quote && !mode)) {
      throw Error('Controlla tipo, importo, descrizione e modalità.');
    }

    const rows = expenses.getRange(8, 1, Math.max(1, expenses.getLastRow() - 7), 1)
      .getValues().flat().filter(String).map(Number);
    if (quote && reference !== '') throw Error('Lascia libero il numero per un nuovo preventivo.');
    if (reference !== '' && !rows.includes(Number(reference))) throw Error('Numero pratica inesistente.');
    const number = reference === '' ? Math.max(0, ...rows) + 1 : Number(reference);

    if (reference === '') {
      const row = rows.length ? expenses.getLastRow() + 1 : 8;
      ss.getSheetByName('Modello · Spese').getRange('D8:I8').copyTo(expenses.getRange(row, 4, 1, 6));
      expenses.getRange(row, 1, 1, 3).setValues([[number, description, quote ? amount : '']]);
      expenses.getRange(row, 8).insertCheckboxes();
      expenses.getRange('B4').setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(rows.concat(number).map(String), true).build()
      );
    }
    if (!quote) {
      ss.getSheetByName('_PAGAMENTI_2027').appendRow([id, number, amount, mode, description, date || new Date(), commitment]);
    }

    expenses.getRange('A4:F4').clearContent();
    expenses.getRange('G4').setFormula('=H1');
    ss.toast('Registrata pratica n. ' + number);
  } catch (error) {
    ss.toast(error.message);
  } finally {
    expenses.getRange('H4').uncheck();
    lock.releaseLock();
  }
}

function calendarEdit27(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== APP.SHEETS.CALENDAR || e.range.getRow() < 2) return;
  const map = headerMap_(sheet);
  const editedCol = e.range.getColumn();
  const row = e.range.getRow();

  const autoGrowCols = [
    map[APP.CALENDAR_HEADERS.EVENT],
    map[APP.CALENDAR_HEADERS.NOTES]
  ].filter(Boolean);
  if (autoGrowCols.includes(editedCol)) {
    e.range.setWrap(true).setVerticalAlignment('top');
    sheet.autoResizeRows(row, e.range.getNumRows());
    return;
  }

  if (editedCol !== map[APP.CALENDAR_HEADERS.TYPE] && editedCol !== map[APP.CALENDAR_HEADERS.CLASS]) return;

  const commitmentCell = sheet.getRange(row, map[APP.CALENDAR_HEADERS.COMMITMENT]);
  if (String(commitmentCell.getDisplayValue() || '').trim()) return;

  const type = normalize_(sheet.getRange(row, map[APP.CALENDAR_HEADERS.TYPE]).getDisplayValue());
  const cls = normalize_(sheet.getRange(row, map[APP.CALENDAR_HEADERS.CLASS]).getDisplayValue());
  if (!type || !cls) return;

  const code = resolveCommitmentCode_(type, cls);
  if (code) commitmentCell.setNumberFormat('@').setValue(String(code));
}

function resolveCommitmentCode_(type, cls) {
  const rows = sh_(APP.SHEETS.COMMITMENT_CONFIG).getDataRange().getDisplayValues();
  const typeAliases = [normalize_(type)];
  if (typeAliases[0].indexOf('REGATA INT.') === 0) typeAliases.push('REGATA');
  if (typeAliases[0] === 'STAGE') typeAliases.push('ALLENAMENTO');

  for (let i = 1; i < rows.length; i++) {
    const rType = normalize_(rows[i][0]);
    const rClass = normalize_(rows[i][1]);
    const code = String(rows[i][2] || '').trim();
    if (!code) continue;
    if (typeAliases.includes(rType) && (rClass === cls || rClass === '*' || !rClass)) return code;
  }
  return '';
}
