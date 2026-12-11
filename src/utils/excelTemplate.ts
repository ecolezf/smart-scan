import ExcelJS from 'exceljs';
import { XlsxPatcher, type CellWrite } from './xlsxPatch.ts';
import {
  computeMention,
  computeObservationBasis,
  detectDefaultObservationSourceColId,
  detectPreferredObservationLang,
  type ExcelColumnInfo,
  type ExcelExistingRow,
  type ExcelTemplateMapping,
  type ExcelWorksheetSummary,
  type GradeSheetData,
  type LoadedExcelTemplate,
  type StudentRow,
} from '../types/gradeSheet.ts';

const MAX_XLSX_BYTES = 20 * 1024 * 1024;
const MAX_WORKSHEETS = 50;
const MAX_SCAN_ROWS = 2500;
const MAX_SCAN_COLS = 100;

function neutralizeSpreadsheetFormula(raw: string, stripTsvSeparators = false): string {
  let cleaned = stripTsvSeparators
    ? raw.replace(/[\t\r\n]+/g, ' ').trim()
    : raw.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '');
  if (/^[\t\r\n ]*[=+\-@]/.test(cleaned)) {
    cleaned = `'${cleaned}`;
  }
  return cleaned;
}

function colNumToLetter(colNum: number): string {
  let letter = '';
  let num = colNum;
  while (num > 0) {
    const mod = (num - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    num = Math.floor((num - 1) / 26);
  }
  return letter;
}

function readCellText(cell: ExcelJS.Cell): string {
  let val = cell.value;
  if ((val === null || val === undefined) && cell.isMerged && cell.master && cell.master !== cell) {
    val = cell.master.value;
  }
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (val instanceof Date) {
    return val.toLocaleDateString('fr-FR');
  }
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((part) => part.text).join('').trim();
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
  }
  return '';
}

function isFormulaCell(cell: ExcelJS.Cell): boolean {
  const val = cell.value;
  return Boolean(val && typeof val === 'object' && ('formula' in val || 'sharedFormula' in val));
}

function normalizeForMatch(str: string): string {
  return str
    .toLowerCase()
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)))
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '') // strip Arabic diacritics & tatweel
    .replace(/[أإآٱ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const HEADER_KEYWORDS = [
  'nom',
  'prenom',
  'eleve',
  'etudiant',
  'stagiaire',
  'matricule',
  'massar',
  'code',
  'note',
  'devoir',
  'examen',
  'interro',
  'controle',
  'moyenne',
  'observation',
  'appreciation',
  'tp',
  'cc',
  'n°',
  'الاسم',
  'النسب',
  'اللقب',
  'التلميذ',
  'المتعلم',
  'الطالب',
  'مسار',
  'الرقم',
  'النقطة',
  'نقطة',
  'الفرض',
  'فرض',
  'مراقبة',
  'امتحان',
  'اختبار',
  'المعدل',
  'ملاحظة',
  'ملاحظات',
  'التقدير',
];

function detectHeaderRowIndex(worksheet: ExcelJS.Worksheet): number {
  const maxScanRow = Math.min(worksheet.rowCount || 20, 30);
  const maxCol = Math.min(worksheet.columnCount || 20, 40);

  let bestRow = 1;
  let bestScore = -1;

  for (let r = 1; r <= maxScanRow; r++) {
    const row = worksheet.getRow(r);
    let nonEmptyTextCount = 0;
    let keywordHits = 0;
    // Un titre fusionné sur plusieurs colonnes se relit dans chaque colonne : on ignore les
    // cellules fusionnées secondaires et on ne compte que des textes distincts.
    const seenTexts = new Set<string>();

    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      if (cell.isMerged && cell.master && cell.master.address !== cell.address) continue;
      const txt = readCellText(cell);
      if (!txt) continue;
      const norm = normalizeForMatch(txt);
      if (seenTexts.has(norm)) continue;
      seenTexts.add(norm);
      if (!/^\d+([.,]\d+)?$/.test(txt)) {
        nonEmptyTextCount++;
      }
      if (HEADER_KEYWORDS.some((kw) => norm.includes(normalizeForMatch(kw)))) {
        keywordHits++;
      }
    }

    const score = keywordHits * 4 + nonEmptyTextCount;
    if (score > bestScore && nonEmptyTextCount >= 2) {
      bestScore = score;
      bestRow = r;
    }
  }

  return bestRow;
}

function isPersonalMetadataHeader(headerLabel: string): boolean {
  const norm = normalizeForMatch(headerLabel);
  if (!norm) return false;
  const keywords = [
    'naissance',
    'naiss',
    'ddn',
    'ne le',
    'nee le',
    'birth',
    'dob',
    'date',
    'تاريخ',
    'ازدياد',
    'ميلاد',
    'الازدياد',
    'الميلاد',
    'lieu',
    'مكان',
    'sexe',
    'genre',
    'جنس',
    'النوع',
    'adresse',
    'عنوان',
    'telephone',
    'tel',
    'هاتف',
    'age',
    'السن',
    'عمر',
  ];
  return keywords.some((kw) => norm.includes(normalizeForMatch(kw)));
}

function isCalculatedOrSummaryHeader(headerLabel: string): boolean {
  const norm = normalizeForMatch(headerLabel);
  if (!norm) return false;
  const keywords = ['moyenne', 'rang', 'total', 'المعدل', 'الرتب', 'المجموع'];
  return keywords.some((kw) => norm.includes(normalizeForMatch(kw)));
}

function looksLikeDateColumn(sampleValues: string[]): boolean {
  if (sampleValues.length === 0) return false;
  const datePattern = /^(\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4}|\d{4}[/.-]\d{1,2}[/.-]\d{1,2})$/;
  return sampleValues.some((s) => datePattern.test(s.trim()));
}

export function extractWorksheetSummary(
  worksheet: ExcelJS.Worksheet,
  overrideHeaderRow?: number,
  overrideStartDataRow?: number
): ExcelWorksheetSummary {
  const rowCount = Math.min(worksheet.rowCount || 0, MAX_SCAN_ROWS);
  const colCount = Math.min(Math.max(worksheet.columnCount || 0, 1), MAX_SCAN_COLS);
  const headerRowIndex = Math.min(overrideHeaderRow ?? detectHeaderRowIndex(worksheet), Math.max(1, rowCount || 1));
  const startDataRowIndex = Math.max(headerRowIndex + 1, overrideStartDataRow ?? headerRowIndex + 1);

  const headerRow = worksheet.getRow(headerRowIndex);
  const columns: ExcelColumnInfo[] = [];

  for (let c = 1; c <= colCount; c++) {
    const headerText = readCellText(headerRow.getCell(c));
    const sampleValues: string[] = [];
    let hasFormulas = false;
    let nonEmptyDataCount = 0;
    let scannedDataRows = 0;

    for (let r = startDataRowIndex; r <= rowCount; r++) {
      const cell = worksheet.getRow(r).getCell(c);
      if (isFormulaCell(cell)) {
        hasFormulas = true;
      }
      const txt = readCellText(cell);
      if (r <= startDataRowIndex + 25) {
        scannedDataRows++;
      }
      if (txt) {
        nonEmptyDataCount++;
        if (sampleValues.length < 3) {
          sampleValues.push(txt);
        }
      }
    }

    const totalDataRows = Math.max(rowCount - startDataRowIndex + 1, scannedDataRows, 1);
    const isExcludedFromGrades =
      isPersonalMetadataHeader(headerText) ||
      isCalculatedOrSummaryHeader(headerText) ||
      looksLikeDateColumn(sampleValues);
    const isEmpty =
      !hasFormulas &&
      !isExcludedFromGrades &&
      nonEmptyDataCount <= Math.floor(totalDataRows * 0.15);

    if (headerText || sampleValues.length > 0 || hasFormulas) {
      columns.push({
        colIndex: c,
        colLetter: colNumToLetter(c),
        headerLabel: headerText || `Colonne ${colNumToLetter(c)}`,
        sampleValues,
        hasFormulas,
        isEmpty,
      });
    }
  }

  const existingRows: ExcelExistingRow[] = [];
  for (let r = startDataRowIndex; r <= rowCount; r++) {
    const row = worksheet.getRow(r);
    const cells: Record<number, string> = {};
    let hasContent = false;
    for (const col of columns) {
      const txt = readCellText(row.getCell(col.colIndex));
      if (txt) {
        cells[col.colIndex] = txt;
        hasContent = true;
      }
    }
    if (hasContent) {
      existingRows.push({ rowIndex: r, cells });
    }
  }

  return {
    name: worksheet.name,
    rowCount,
    colCount,
    headerRowIndex,
    startDataRowIndex,
    columns,
    existingRows,
  };
}

export async function inspectExcelTemplate(
  buffer: ArrayBuffer,
  fileName: string
): Promise<LoadedExcelTemplate> {
  if (buffer.byteLength <= 0 || buffer.byteLength > MAX_XLSX_BYTES) {
    throw new Error('La taille du fichier Excel dépasse la limite autorisée (20 Mo).');
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  if (!workbook.worksheets || workbook.worksheets.length === 0) {
    throw new Error('Ce fichier Excel ne contient aucune feuille exploitable.');
  }

  const sheets = workbook.worksheets
    .slice(0, MAX_WORKSHEETS)
    .map((ws) => extractWorksheetSummary(ws));

  return {
    fileName,
    buffer,
    sheets,
  };
}

export async function reanalyzeExcelSheetRows(
  buffer: ArrayBuffer,
  sheetName: string,
  headerRowIndex: number,
  startDataRowIndex: number
): Promise<ExcelWorksheetSummary> {
  if (buffer.byteLength <= 0 || buffer.byteLength > MAX_XLSX_BYTES) {
    throw new Error('La taille du fichier Excel dépasse la limite autorisée (20 Mo).');
  }
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);
  const ws = workbook.getWorksheet(sheetName);
  if (!ws) {
    throw new Error(`Feuille « ${sheetName} » introuvable.`);
  }
  return extractWorksheetSummary(ws, headerRowIndex, startDataRowIndex);
}

export function autoSuggestMapping(
  sheet: ExcelWorksheetSummary,
  gradeData: GradeSheetData
): ExcelTemplateMapping {
  let numeroCol: number | null = null;
  let matriculeCol: number | null = null;
  let nomCol: number | null = null;
  let prenomCol: number | null = null;
  let fullNameCol: number | null = null;
  let observationCol: number | null = null;

  const usedCols = new Set<number>();

  for (const col of sheet.columns) {
    const norm = normalizeForMatch(col.headerLabel);
    if (!norm) continue;

    if (
      numeroCol === null &&
      (norm === 'n' ||
        norm === 'no' ||
        norm === 'num' ||
        norm === 'numero' ||
        col.headerLabel.includes('N°') ||
        norm === 'رت' ||
        norm === 'الرقم' ||
        norm.includes('الرقم الترتيبي') ||
        norm.includes('رقم الترتيب'))
    ) {
      numeroCol = col.colIndex;
      usedCols.add(col.colIndex);
    } else if (
      matriculeCol === null &&
      (norm.includes('matricule') ||
        norm.includes('massar') ||
        norm.split(' ').includes('cne') ||
        norm.split(' ').includes('ine') ||
        norm === 'code' ||
        norm === 'id' ||
        norm.includes('مسار') ||
        norm.includes('الوطني') ||
        norm.includes('رمز التلميذ') ||
        norm.includes('رقم التسجيل'))
    ) {
      matriculeCol = col.colIndex;
      usedCols.add(col.colIndex);
    } else if (
      fullNameCol === null &&
      ((norm.split(' ').some((w) => w === 'nom' || w === 'noms') &&
        norm.split(' ').some((w) => w === 'prenom' || w === 'prenoms')) ||
        norm.includes('nom complet') ||
        norm === 'eleve' ||
        norm === 'eleves' ||
        norm === 'etudiant' ||
        norm === 'stagiaire' ||
        norm === 'apprenant' ||
        (norm.includes('الاسم') && (norm.includes('النسب') || norm.includes('اللقب') || norm.includes('الكامل'))) ||
        norm === 'التلميذ' ||
        norm === 'التلاميذ' ||
        norm === 'المتعلم' ||
        norm === 'الطالب')
    ) {
      fullNameCol = col.colIndex;
      usedCols.add(col.colIndex);
    } else if (
      nomCol === null &&
      (norm === 'nom' ||
        norm === 'noms' ||
        norm.includes('nom de famille') ||
        norm === 'النسب' ||
        norm === 'اللقب' ||
        norm.includes('الاسم العايلي'))
    ) {
      nomCol = col.colIndex;
      usedCols.add(col.colIndex);
    } else if (
      prenomCol === null &&
      (norm === 'prenom' ||
        norm === 'prenoms' ||
        norm === 'الاسم' ||
        norm.includes('الاسم الشخصي'))
    ) {
      prenomCol = col.colIndex;
      usedCols.add(col.colIndex);
    } else if (
      observationCol === null &&
      !col.hasFormulas &&
      (norm.includes('observation') ||
        norm === 'obs' ||
        norm.includes('appreciat') ||
        norm.includes('mention') ||
        norm.includes('remarque') ||
        norm.includes('commentaire') ||
        norm.includes('ملاحظ') ||
        norm.includes('تقدير') ||
        norm.includes('ميز') ||
        norm.includes('قرار'))
    ) {
      observationCol = col.colIndex;
      usedCols.add(col.colIndex);
    }
  }

  // If a column was simply labeled "Nom" and there's no "Prénom" column, check if existing rows look like full names ("ALAMI Sara" or "سارة العلمي")
  if (nomCol !== null && prenomCol === null && fullNameCol === null) {
    const sample = sheet.existingRows
      .slice(0, 5)
      .map((r) => r.cells[nomCol!] || '')
      .filter(Boolean);
    const looksLikeFullNames = sample.some((s) => s.trim().includes(' '));
    if (looksLikeFullNames || gradeData.students.some((s) => s.prenom.trim().length > 0)) {
      fullNameCol = nomCol;
      nomCol = null;
    }
  }

  // Match extracted grade columns to Excel columns (skip formula, date/personal metadata, and summary columns, prioritize EMPTY columns!)
  const gradeMappings: Record<string, number | null> = {};
  const availableGradeCols = sheet.columns.filter(
    (c) =>
      !usedCols.has(c.colIndex) &&
      !c.hasFormulas &&
      !isPersonalMetadataHeader(c.headerLabel) &&
      !isCalculatedOrSummaryHeader(c.headerLabel) &&
      !looksLikeDateColumn(c.sampleValues)
  );

  // Sort empty columns first so scanned notes target empty columns by priority
  const sortedCandidates = [...availableGradeCols].sort(
    (a, b) => Number(b.isEmpty) - Number(a.isEmpty)
  );

  const assignedGradeCols = new Set<number>();

  // Pass 1: exact / fuzzy label match (preferring empty columns)
  for (const gCol of gradeData.columns) {
    if (isPersonalMetadataHeader(gCol.label)) {
      gradeMappings[gCol.id] = null;
      continue;
    }
    const gNorm = normalizeForMatch(gCol.label);
    const match = sortedCandidates.find((ec) => {
      if (assignedGradeCols.has(ec.colIndex)) return false;
      const eNorm = normalizeForMatch(ec.headerLabel);
      if (!eNorm || !gNorm) return false;
      return eNorm === gNorm || eNorm.includes(gNorm) || gNorm.includes(eNorm);
    });
    if (match) {
      gradeMappings[gCol.id] = match.colIndex;
      assignedGradeCols.add(match.colIndex);
    }
  }

  // Pass 2: fallback sequentially to remaining EMPTY columns first, then keyword note columns
  for (const gCol of gradeData.columns) {
    if (isPersonalMetadataHeader(gCol.label)) {
      gradeMappings[gCol.id] = null;
      continue;
    }
    if (gradeMappings[gCol.id]) continue;
    const emptyFallback = sortedCandidates.find(
      (ec) => !assignedGradeCols.has(ec.colIndex) && ec.isEmpty
    );
    if (emptyFallback) {
      gradeMappings[gCol.id] = emptyFallback.colIndex;
      assignedGradeCols.add(emptyFallback.colIndex);
      continue;
    }

    const fallback = sortedCandidates.find((ec) => {
      if (assignedGradeCols.has(ec.colIndex)) return false;
      const eNorm = normalizeForMatch(ec.headerLabel);
      return (
        eNorm.includes('note') ||
        eNorm.includes('devoir') ||
        eNorm.includes('interro') ||
        eNorm.includes('exam') ||
        eNorm.includes('cc') ||
        eNorm.includes('tp') ||
        eNorm.includes('eval') ||
        eNorm.includes('controle') ||
        eNorm.includes('نقط') ||
        eNorm.includes('فرض') ||
        eNorm.includes('مراقب') ||
        eNorm.includes('امتحان') ||
        eNorm.includes('اختبار') ||
        gradeData.columns.length === 1
      );
    });
    if (fallback) {
      gradeMappings[gCol.id] = fallback.colIndex;
      assignedGradeCols.add(fallback.colIndex);
    } else {
      gradeMappings[gCol.id] = null;
    }
  }

  // Determine whether template already has student names in the mapped name/matricule columns
  const nameCheckCol = fullNameCol ?? nomCol ?? matriculeCol;
  const hasExistingNames =
    nameCheckCol !== null &&
    sheet.existingRows.some((r) => (r.cells[nameCheckCol] || '').trim().length > 1);

  const obsHeaderLabel =
    observationCol !== null
      ? sheet.columns.find((c) => c.colIndex === observationCol)?.headerLabel
      : undefined;
  const preferredObsLang = detectPreferredObservationLang(gradeData, 'fr', obsHeaderLabel);

  const mappedExcelHeaders: Record<string, string> = {};
  for (const [gColId, exColIdx] of Object.entries(gradeMappings)) {
    if (exColIdx !== null) {
      const header = sheet.columns.find((c) => c.colIndex === exColIdx)?.headerLabel;
      if (header) mappedExcelHeaders[gColId] = header;
    }
  }
  const observationSourceColId =
    gradeData.metadata.observationSourceColId !== undefined
      ? gradeData.metadata.observationSourceColId
      : detectDefaultObservationSourceColId(gradeData.columns, mappedExcelHeaders);

  return {
    sheetName: sheet.name,
    headerRowIndex: sheet.headerRowIndex,
    startDataRowIndex: sheet.startDataRowIndex,
    writeMode: hasExistingNames ? 'match_existing' : 'fill_sequential',
    appendUnmatched: false,
    onlyFillEmptyCells: true,
    pasteOnlyGrades: hasExistingNames,
    numeroCol,
    matriculeCol,
    nomCol,
    prenomCol,
    fullNameCol,
    observationCol,
    observationLang: preferredObsLang,
    autoFillObservations: true,
    observationSourceColId,
    gradeMappings,
  };
}

export interface StudentRowMatchResult {
  studentId: string;
  matchedExcelRowIndex: number | null;
  matchedExcelDisplayName: string;
  matchScore: number;
}

function tokenOverlapScore(a: string, b: string): number {
  const normA = normalizeForMatch(a);
  const normB = normalizeForMatch(b);
  if (!normA || !normB) return 0;
  if (normA === normB) return 1;

  const tokensA = normA.split(' ').filter(Boolean);
  const tokensB = normB.split(' ').filter(Boolean);
  if (tokensA.length === 0 || tokensB.length === 0) return 0;

  // Check reversed order (e.g., "ALAMI Sara" vs "Sara ALAMI")
  if ([...tokensA].sort().join(' ') === [...tokensB].sort().join(' ')) {
    return 0.98;
  }

  let matches = 0;
  for (const tA of tokensA) {
    if (tokensB.some((tB) => tB === tA || (tA.length >= 4 && tB.startsWith(tA)) || (tB.length >= 4 && tA.startsWith(tB)))) {
      matches++;
    }
  }

  return matches / Math.max(tokensA.length, tokensB.length);
}

export function getExcelRowDisplayName(
  row: ExcelExistingRow,
  mapping: ExcelTemplateMapping
): string {
  const parts: string[] = [];
  if (mapping.matriculeCol && row.cells[mapping.matriculeCol]) {
    parts.push(`[${row.cells[mapping.matriculeCol]}]`);
  }
  if (mapping.fullNameCol && row.cells[mapping.fullNameCol]) {
    parts.push(row.cells[mapping.fullNameCol]);
  } else {
    if (mapping.nomCol && row.cells[mapping.nomCol]) parts.push(row.cells[mapping.nomCol]);
    if (mapping.prenomCol && row.cells[mapping.prenomCol]) parts.push(row.cells[mapping.prenomCol]);
  }
  return parts.join(' ').trim() || `Ligne ${row.rowIndex}`;
}

export function computeStudentMatches(
  sheet: ExcelWorksheetSummary,
  mapping: ExcelTemplateMapping,
  students: StudentRow[]
): Record<string, StudentRowMatchResult> {
  const results: Record<string, StudentRowMatchResult> = {};
  const usedRows = new Set<number>();

  for (const st of students) {
    const stFull = `${st.nom} ${st.prenom}`.trim();
    const stMat = normalizeForMatch(st.matricule);

    let bestRow: ExcelExistingRow | null = null;
    let bestScore = 0;

    for (const exRow of sheet.existingRows) {
      if (usedRows.has(exRow.rowIndex)) continue;

      if (stMat && mapping.matriculeCol) {
        const exMat = normalizeForMatch(exRow.cells[mapping.matriculeCol] || '');
        if (exMat && exMat === stMat) {
          bestRow = exRow;
          bestScore = 1;
          break;
        }
      }

      // On compare avec TOUTES les colonnes de nom détectées (nom, prénom, nom complet),
      // pour ne pas dépendre d'une détection partielle des en-têtes.
      const nameCols = Array.from(
        new Set(
          [mapping.fullNameCol, mapping.nomCol, mapping.prenomCol].filter(
            (c): c is number => typeof c === 'number' && c > 0
          )
        )
      );
      const exFull = Array.from(
        new Set(nameCols.map((c) => (exRow.cells[c] || '').trim()).filter(Boolean))
      ).join(' ');

      const score = tokenOverlapScore(stFull, exFull);
      if (score > bestScore) {
        bestScore = score;
        bestRow = exRow;
      }
    }

    if (bestRow && bestScore >= 0.5) {
      usedRows.add(bestRow.rowIndex);
      results[st.id] = {
        studentId: st.id,
        matchedExcelRowIndex: bestRow.rowIndex,
        matchedExcelDisplayName: getExcelRowDisplayName(bestRow, mapping),
        matchScore: bestScore,
      };
    } else {
      results[st.id] = {
        studentId: st.id,
        matchedExcelRowIndex: null,
        matchedExcelDisplayName: '',
        matchScore: 0,
      };
    }
  }

  return results;
}

export function findBestMatchingSheet(
  sheets: ExcelWorksheetSummary[],
  gradeData: GradeSheetData
): {
  sheet: ExcelWorksheetSummary;
  mapping: ExcelTemplateMapping;
  matchedCount: number;
} {
  let bestSheet = sheets[0];
  let bestMapping = autoSuggestMapping(bestSheet, gradeData);
  let bestMatchedCount = 0;
  let bestScore = -1;

  const classNorm = normalizeForMatch(gradeData.metadata.classe || '');
  const subjectNorm = normalizeForMatch(gradeData.metadata.matiere || '');

  for (const sheet of sheets) {
    const mapping = autoSuggestMapping(sheet, gradeData);
    const matches = computeStudentMatches(sheet, mapping, gradeData.students);
    const matchedCount = Object.values(matches).filter(
      (m) => m.matchedExcelRowIndex !== null
    ).length;

    const sheetNorm = normalizeForMatch(sheet.name);
    let score = matchedCount * 10;
    if (classNorm && sheetNorm && (sheetNorm.includes(classNorm) || classNorm.includes(sheetNorm))) {
      score += 15;
    }
    if (subjectNorm && sheetNorm && (sheetNorm.includes(subjectNorm) || subjectNorm.includes(sheetNorm))) {
      score += 5;
    }

    if (score > bestScore) {
      bestScore = score;
      bestSheet = sheet;
      bestMapping = mapping;
      bestMatchedCount = matchedCount;
    }
  }

  return {
    sheet: bestSheet,
    mapping: bestMapping,
    matchedCount: bestMatchedCount,
  };
}

/**
 * Calcule la liste des cellules à écrire (sans rien modifier) : uniquement les
 * notes, les observations et — pour les lignes ajoutées — les noms.
 */
function planJobWrites(
  lastRowNumber: number,
  mapping: ExcelTemplateMapping,
  gradeData: GradeSheetData,
  matches: Record<string, { matchedExcelRowIndex: number | null }>,
  manualOverrides: Record<string, number | null>
): { writes: CellWrite[]; writtenCount: number } {
  const writes: CellWrite[] = [];
  const writeCell = (
    rowNum: number,
    col: number,
    value: string | number | null,
    onlyIfEmpty = false
  ) => {
    if (value === null || value === '') return;
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) return;
      writes.push({ row: rowNum, col, value, onlyIfEmpty });
    } else {
      writes.push({ row: rowNum, col, value: neutralizeSpreadsheetFormula(value), onlyIfEmpty });
    }
  };

  let nextAppendRow = Math.max(
    mapping.startDataRowIndex,
    (lastRowNumber > 0 ? lastRowNumber : mapping.startDataRowIndex - 1) + 1
  );

  // In fill_sequential mode, start cleanly at startDataRowIndex
  let seqRow = mapping.startDataRowIndex;
  let writtenCount = 0;

  for (const student of gradeData.students) {
    let targetRowNum: number | null = null;

    if (mapping.writeMode === 'fill_sequential') {
      targetRowNum = seqRow++;
    } else {
      const override = manualOverrides[student.id];
      if (override !== undefined) {
        targetRowNum = override;
      } else {
        targetRowNum = matches[student.id]?.matchedExcelRowIndex ?? null;
      }

      if (targetRowNum === null && mapping.appendUnmatched) {
        targetRowNum = nextAppendRow++;
      }
    }

    if (targetRowNum === null) continue;

    const rowNum = targetRowNum;
    writtenCount++;

    // In match_existing mode on an existing row, don't overwrite the template's official student names unless appending a new row!
    const isAppendedRow =
      mapping.writeMode === 'fill_sequential' ||
      (matches[student.id]?.matchedExcelRowIndex === null && manualOverrides[student.id] === undefined);

    if (isAppendedRow && !mapping.pasteOnlyGrades) {
      if (mapping.numeroCol) writeCell(rowNum, mapping.numeroCol, student.numero, mapping.onlyFillEmptyCells);
      if (mapping.matriculeCol && student.matricule) {
        writeCell(rowNum, mapping.matriculeCol, student.matricule, mapping.onlyFillEmptyCells);
      }
      if (mapping.fullNameCol) {
        writeCell(
          rowNum,
          mapping.fullNameCol,
          `${student.nom.toUpperCase()} ${student.prenom}`.trim(),
          mapping.onlyFillEmptyCells
        );
      } else {
        if (mapping.nomCol) writeCell(rowNum, mapping.nomCol, student.nom.toUpperCase(), mapping.onlyFillEmptyCells);
        if (mapping.prenomCol) writeCell(rowNum, mapping.prenomCol, student.prenom, mapping.onlyFillEmptyCells);
      }
    }

    // Paste grades into mapped empty Excel columns
    for (const col of gradeData.columns) {
      const targetColIdx = mapping.gradeMappings[col.id];
      if (!targetColIdx) continue;
      const entry = student.scores[col.id];
      if (!entry) continue;

      if (entry.value !== null && !Number.isNaN(entry.value)) {
        writeCell(rowNum, targetColIdx, entry.value, mapping.onlyFillEmptyCells);
      } else if (entry.rawText.trim()) {
        writeCell(rowNum, targetColIdx, entry.rawText.trim(), mapping.onlyFillEmptyCells);
      }
    }

    if (mapping.observationCol) {
      let obsToWrite = student.observation.trim();
      if (!obsToWrite && mapping.autoFillObservations !== false) {
        const defaultScale =
          gradeData.metadata.baremeParDefaut > 0 ? gradeData.metadata.baremeParDefaut : 10;
        const obsSourceColId =
          mapping.observationSourceColId !== undefined
            ? mapping.observationSourceColId
            : gradeData.metadata.observationSourceColId !== undefined
            ? gradeData.metadata.observationSourceColId
            : detectDefaultObservationSourceColId(gradeData.columns);
        const basis = computeObservationBasis(
          student,
          gradeData.columns,
          defaultScale,
          obsSourceColId
        );
        if (basis.value !== null) {
          obsToWrite = computeMention(
            basis.value,
            basis.scale,
            mapping.observationLang ?? 'ar'
          );
        }
      }
      if (obsToWrite) {
        writeCell(
          rowNum,
          mapping.observationCol,
          obsToWrite,
          mapping.onlyFillEmptyCells
        );
      }
    }
  }

  return { writes, writtenCount };
}

export async function injectMultipleSheetsIntoExcelWorkbook(
  originalBuffer: ArrayBuffer,
  jobs: Array<{
    sheetName: string;
    mapping: ExcelTemplateMapping;
    gradeData: GradeSheetData;
    matches: Record<string, { matchedExcelRowIndex: number | null }>;
    manualOverrides: Record<string, number | null>;
  }>
): Promise<{
  blob: Blob;
  totalWrittenCount: number;
  sheetsFilled: string[];
  skippedFormulaCells: number;
}> {
  if (originalBuffer.byteLength <= 0 || originalBuffer.byteLength > MAX_XLSX_BYTES) {
    throw new Error('La taille du fichier Excel dépasse la limite autorisée (20 Mo).');
  }
  // Le fichier d'origine n'est jamais rechargé/réécrit par une bibliothèque Excel :
  // on ne modifie que les cellules visées (voir xlsxPatch.ts).
  const patcher = await XlsxPatcher.open(originalBuffer);

  let totalWrittenCount = 0;
  const sheetsFilled: string[] = [];

  for (const job of jobs) {
    const lastRow = await patcher.getLastRow(job.sheetName);
    const { writes, writtenCount } = planJobWrites(
      lastRow,
      job.mapping,
      job.gradeData,
      job.matches,
      job.manualOverrides
    );
    await patcher.applyWrites(job.sheetName, writes);
    totalWrittenCount += writtenCount;
    sheetsFilled.push(job.sheetName);
  }

  const blob = await patcher.toBlob();
  return {
    blob,
    totalWrittenCount,
    sheetsFilled,
    skippedFormulaCells: patcher.skippedFormulaCells,
  };
}

export async function injectGradesIntoExcelTemplate(
  originalBuffer: ArrayBuffer,
  mapping: ExcelTemplateMapping,
  gradeData: GradeSheetData,
  matches: Record<string, StudentRowMatchResult>,
  manualOverrides: Record<string, number | null>
): Promise<{ blob: Blob; outputFileName: string; writtenCount: number }> {
  const { blob, totalWrittenCount } = await injectMultipleSheetsIntoExcelWorkbook(
    originalBuffer,
    [
      {
        sheetName: mapping.sheetName,
        mapping,
        gradeData,
        matches,
        manualOverrides,
      },
    ]
  );

  return {
    blob,
    outputFileName: '',
    writtenCount: totalWrittenCount,
  };
}

export function buildTsvColumnsForPaste(gradeData: GradeSheetData, onlyGrades = false): string {
  const lines: string[] = [];
  for (const s of gradeData.students) {
    const gradeCells = gradeData.columns.map((c) => {
      const entry = s.scores[c.id];
      if (entry && entry.value !== null && !Number.isNaN(entry.value)) {
        return entry.value.toFixed(2).replace('.', ',');
      }
      return entry?.rawText ? neutralizeSpreadsheetFormula(entry.rawText, true) : '';
    });

    if (onlyGrades) {
      lines.push(gradeCells.join('\t'));
    } else {
      const row: string[] = [
        String(s.numero),
        neutralizeSpreadsheetFormula(s.nom.toUpperCase(), true),
        neutralizeSpreadsheetFormula(s.prenom, true),
        ...gradeCells,
      ];
      if (s.observation.trim()) {
        row.push(neutralizeSpreadsheetFormula(s.observation.trim(), true));
      }
      lines.push(row.join('\t'));
    }
  }
  return lines.join('\n');
}
