const FORM_TITLE = 'Suivi Absences';

const SHEETS_PROG = { S1: 'Programme S1', S3: 'Programme S3', S5: 'Programme S5' };
const SHEETS_ETU  = { S1: 'Etudiants S1', S3: 'Etudiants S3', S5: 'Etudiants S5' };

const Q_DATE = 'Date du cours *';
const Q_TIME = 'Créneau horaire *';
const Q_SEM  = 'Semestre *';
const Q_OBS  = 'Observations (optionnel)';

const ALT_PROF_TITLE   = 'Enseignant (texte)';
const ALT_COURS_TITLE  = 'Cours (texte)';
const ALT_ABSENTS_TEXT = 'Absents (texte, noms séparés par des virgules)';
const ALT_TIME_TITLE   = 'Créneau horaire (texte)';

const TIME_SLOTS = ['08:00–10:00', '10:00–12:00', '14:00–16:00', '16:00–18:00'];

const CAP_LIST = 200;
const CAP_CHECKBOX = 400;
const MAX_LABEL_LEN = 120;

// Force a brand-new clean form this time. Set to false once it’s working.
const FORCE_NEW_FORM = true;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(' Gestion Absences')
    .addItem(' Créer / Mettre à jour le formulaire', 'createAbsenceForm')
    .addToUi();
}

function createAbsenceForm() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ctxBySem = getValidatedData_(ss);
    const form = getOrCreateFormByTitle_(FORM_TITLE);
    form.setTitle(FORM_TITLE).setDescription('* Champs obligatoires');
    deleteAllItems_(form);
    addFormItems_(form, ctxBySem);
    ensureOnSubmitTrigger_(form);
    showSuccessDialog(form.getPublishedUrl());
  } catch (err) {
    showCustomError(err);
  }
}

function getValidatedData_(ss) {
  const bySem = {
    S1: { teachers: [], courses: [], students: [] },
    S3: { teachers: [], courses: [], students: [] },
    S5: { teachers: [], courses: [], students: [] }
  };

  ['S1','S3','S5'].forEach(sem => {
    const sh = ss.getSheetByName(SHEETS_PROG[sem]);
    if (!sh) throw new Error(`Feuille "${SHEETS_PROG[sem]}" introuvable.`);
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return;

    const header = values[0].map(h => String(h).trim().toLowerCase());
    const iJour  = header.indexOf('jour');
    const iHeure = header.indexOf('heure');
    const iCours = header.indexOf('cours');
    const iProf  = header.indexOf('enseignant');
    if (iJour === -1 || iHeure === -1 || iCours === -1 || iProf === -1) {
      throw new Error(`Entêtes attendues dans "${SHEETS_PROG[sem]}": Jour, Heure, Cours, Enseignant.`);
    }

    const rows = values.slice(1).filter(r =>
      String(r[iJour] ?? '').trim()  !== '' &&
      String(r[iHeure] ?? '').trim() !== '' &&
      String(r[iCours] ?? '').trim() !== ''
    );

    const teachersRaw = rows.map(r => String(r[iProf] ?? '').trim()).filter(v => v !== '');
    const coursesRaw  = rows.map(r => stripPeriodFromCourse_(String(r[iCours] ?? '').trim())).filter(v => v !== '');

    const teachers = dedupeKeepFirstByKey_(teachersRaw, normalizeKey_);
    const courses  = dedupeKeepFirstByKey_(coursesRaw,  normalizeKey_);

    bySem[sem].teachers = sanitizeLabels_(teachers);
    bySem[sem].courses  = sanitizeLabels_(courses);
  });

  ['S1','S3','S5'].forEach(sem => {
    const sh = ss.getSheetByName(SHEETS_ETU[sem]);
    if (!sh) throw new Error(`Feuille "${SHEETS_ETU[sem]}" introuvable.`);
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return;

    const headers = values[0].map(h => String(h || '').trim());
    const lower   = headers.map(h => h.toLowerCase());
    const iFull   = lower.indexOf('nom complet');
    const iNom    = iFull === -1 ? lower.indexOf('nom') : -1;
    const iPre    = iFull === -1 ? (lower.indexOf('prenom') !== -1 ? lower.indexOf('prenom') : lower.indexOf('prénom')) : -1;

    let list = [];
    if (iFull !== -1) {
      list = values.slice(1).map(r => r[iFull]);
    } else if (iNom !== -1 && iPre !== -1) {
      list = values.slice(1).map(r => `${r[iNom] || ''} ${r[iPre] || ''}`);
    } else {
      list = values.slice(1).map(r => r[0]);
    }

    const students = dedupeKeepFirstByKey_(list, normalizeKey_);
    bySem[sem].students = sanitizeLabels_(students);
  });

  return bySem;
}

function addFormItems_(form, ctxBySem) {
  form.addDateItem().setTitle(Q_DATE).setRequired(true).setHelpText('JJ/MM/AAAA');

  // Safe dropdown for time slots (fallback to text if needed)
  createFixedListOrText_(form, Q_TIME, true, TIME_SLOTS, {
    type: 'list',
    altTextTitle: ALT_TIME_TITLE
  });

  const semItem = form.addMultipleChoiceItem().setTitle(Q_SEM).setRequired(true);

  const sections = {};
  ['S1','S3','S5'].forEach(sem => {
    sections[sem] = form.addPageBreakItem().setTitle(`Saisie ${sem}`);

    createListOrText_(form, 'Enseignant', false, ctxBySem[sem].teachers, {
      placeholder: '▼ Choisir...',
      emptyFallback: '— Non renseigné —',
      type: 'list',
      altTextTitle: ALT_PROF_TITLE
    });

    createListOrText_(form, 'Cours', true, ctxBySem[sem].courses, {
      placeholder: '▼ Choisir...',
      emptyFallback: '— Aucun cours trouvé —',
      requiredIfData: true,
      type: 'list',
      altTextTitle: ALT_COURS_TITLE
    });

    createCheckboxOrText_(form, 'Cocher les absents', ctxBySem[sem].students, {
      emptyFallback: '— Aucune liste —',
      altTextTitle: ALT_ABSENTS_TEXT
    });
  });

  semItem.setChoices([
    semItem.createChoice('S1', sections.S1),
    semItem.createChoice('S3', sections.S3),
    semItem.createChoice('S5', sections.S5),
  ]);

  const sectionFinal = form.addPageBreakItem().setTitle('Observations & envoi');
  form.addParagraphTextItem().setTitle(Q_OBS).setHelpText('Commentaires, retards, justificatifs…').setRequired(false);

  sections.S1.setGoToPage(sectionFinal);
  sections.S3.setGoToPage(sectionFinal);
  sections.S5.setGoToPage(sectionFinal);
}

function onFormSubmit(e) {
  const nv = e && e.namedValues ? e.namedValues : {};

  const date = (nv[Q_DATE] || [''])[0];
  const time = (nv[Q_TIME] || [''])[0] || (nv[ALT_TIME_TITLE] || [''])[0] || '';
  const sem  = (nv[Q_SEM]  || [''])[0];

  let cours = getFirstAnswered_(nv, 'Cours');
  if (!cours) cours = (nv[ALT_COURS_TITLE] || [''])[0] || '';

  let prof = getFirstAnswered_(nv, 'Enseignant');
  if (!prof) prof = (nv[ALT_PROF_TITLE] || [''])[0] || '';

  let absRaw = getFirstAnswered_(nv, 'Cocher les absents');
  if (!absRaw) absRaw = (nv[ALT_ABSENTS_TEXT] || [''])[0] || '';
  const absents = absRaw ? String(absRaw).split(/\s*,\s*/).filter(Boolean).join(', ') : '';

  const obs = (nv[Q_OBS] || [''])[0];

  const sh = getOrCreateSheet_('Absences',
    ['Horodatage', 'Date du cours', 'Créneau', 'Semestre', 'Cours', 'Enseignant', 'Absents', 'Observations']);
  sh.appendRow([new Date(), date, time, sem, cours, prof, absents, obs]);
}

/* ---------- helpers ---------- */

function unique_(arr) {
  const seen = Object.create(null);
  const out = [];
  (arr || []).forEach(v => {
    const s = String(v == null ? '' : v);
    if (!seen[s]) { seen[s] = true; out.push(s); }
  });
  return out;
}

function sanitizeLabels_(arr) {
  return unique_(arr)
    .map(v => String(v).replace(/\r?\n/g, ' '))
    .map(v => v.replace(/\s+/g, ' ').trim())
    .filter(v => v !== '')
    .map(v => v.substring(0, MAX_LABEL_LEN))
    .sort();
}

function setChoiceValuesSafe_(item, values, options) {
  const opts = options || {};
  let list = sanitizeLabels_(values);
  const cap = (opts.type === 'checkbox') ? CAP_CHECKBOX : CAP_LIST;
  if (list.length > cap) list = list.slice(0, cap);
  if (opts.placeholder) list = [opts.placeholder, ...list];
  if (list.length === 0) list = [opts.emptyFallback || '— Aucun élément —'];
  list = list.map(String);
  item.setChoiceValues(list);
  if (opts.requiredIfData && list.length <= 1) item.setRequired(false);
}

function createListOrText_(form, title, required, values, options) {
  const opts = options || {};
  try {
    const it = form.addListItem().setTitle(title).setRequired(required);
    setChoiceValuesSafe_(it, values, opts);
  } catch (e) {
    form.addTextItem()
      .setTitle(opts.altTextTitle || (title + ' (texte)'))
      .setHelpText('Tapez la valeur')
      .setRequired(required);
  }
}

function createFixedListOrText_(form, title, required, fixedValues, options) {
  // Same as createListOrText_, but values are fixed array we control.
  return createListOrText_(form, title, required, fixedValues, options);
}

function createCheckboxOrText_(form, title, values, options) {
  const opts = options || {};
  try {
    const it = form.addCheckboxItem()
      .setTitle(title)
      .setHelpText('Ne cochez que les étudiants absents')
      .showOtherOption(false);
    setChoiceValuesSafe_(it, values, { ...opts, type: 'checkbox' });
  } catch (e) {
    form.addParagraphTextItem()
      .setTitle(opts.altTextTitle || (title + ' (texte)'))
      .setHelpText('Saisissez les noms séparés par des virgules')
      .setRequired(false);
  }
}

function getFirstAnswered_(namedValues, baseTitle) {
  const key = baseTitle.toLowerCase();
  for (const k in namedValues) {
    if (!k) continue;
    if (String(k).toLowerCase().indexOf(key) === 0) {
      const v = (namedValues[k] || [''])[0];
      if (v && String(v).trim() !== '') return v;
    }
  }
  return '';
}

function getOrCreateFormByTitle_(title) {
  if (FORCE_NEW_FORM) return FormApp.create(title + ' (nouveau)');
  const files = DriveApp.searchFiles(`title = "${title}" and mimeType = "application/vnd.google-apps.form"`);
  if (files.hasNext()) return FormApp.openById(files.next().getId());
  return FormApp.create(title);
}

function deleteAllItems_(form) {
  const items = form.getItems();
  for (let i = items.length - 1; i >= 0; i--) form.deleteItem(items[i]);
}

function ensureOnSubmitTrigger_(form) {
  const triggers = ScriptApp.getProjectTriggers();
  const exists = triggers.some(t => t.getHandlerFunction && t.getHandlerFunction() === 'onFormSubmit');
  if (!exists) ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();
}

function getOrCreateSheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (header && header.length) sh.getRange(1,1,1,header.length).setValues([header]);
  } else if (sh.getLastRow() === 0 && header && header.length) {
    sh.getRange(1,1,1,header.length).setValues([header]);
  }
  return sh;
}

function normalizeKey_(s) {
  try {
    return String(s || '')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, ' ')
      .trim()
      .toLowerCase();
  } catch (e) {
    return String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();
  }
}

function dedupeKeepFirstByKey_(arr, keyFn) {
  const seen = Object.create(null);
  const out = [];
  (arr || []).forEach(v => {
    const key = keyFn(v);
    if (key && !seen[key]) { seen[key] = true; out.push(String(v)); }
  });
  return out;
}

function stripPeriodFromCourse_(s) {
  if (!s) return '';
  let t = String(s).replace(/\s*S\(\s*[\d,\-\s]+\s*\)\s*$/i, '');
  t = t.replace(/\s*S\(\s*[\d,\-\s]+\s*\)\s*/ig, ' ');
  return t.replace(/\s+/g, ' ').trim();
}

function showSuccessDialog(url) {
  const html = HtmlService.createHtmlOutput(
    `<div style="font-family:Arial;padding:20px;text-align:center;">
       <h2 style="color:#1a73e8;">Formulaire créé / mis à jour</h2>
       <p><a href="${url}" target="_blank" style="color:#1a73e8;">Ouvrir le formulaire</a></p>
     </div>`
  ).setWidth(380).setHeight(160);
  SpreadsheetApp.getUi().showModalDialog(html, 'Succès');
}

function showCustomError(error) {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Erreur de configuration',
` Erreur lors de la création du formulaire:

${error.message}

Vérifiez:
• Programme S1/S3/S5 : colonnes Jour, Heure, Cours, Enseignant
• Etudiants S1/S3/S5 : "Nom complet" ou "NOM" + "PRENOM"`, ui.ButtonSet.OK);
}
