import type {
  ExcelWorksheetSummary,
  GradeSheetData,
  StudentRow,
} from '../types/gradeSheet.ts';
import { autoSuggestMapping, computeStudentMatches } from './excelTemplate.ts';

export interface StudentSheetSuggestion {
  /** Feuille où l'élève a été retrouvé, ou null si aucune correspondance. */
  sheetName: string | null;
  /** Score de correspondance du nom (0 à 1). */
  score: number;
}

/**
 * Pour chaque élève scanné, cherche la feuille du classeur où son nom figure
 * (liste d'élèves déjà présente dans l'Excel) et retient la meilleure.
 */
export function planDistribution(
  sheets: ExcelWorksheetSummary[],
  data: GradeSheetData
): Record<string, StudentSheetSuggestion> {
  const result: Record<string, StudentSheetSuggestion> = {};
  for (const st of data.students) result[st.id] = { sheetName: null, score: 0 };

  for (const sheet of sheets) {
    if (sheet.existingRows.length === 0) continue;
    const mapping = autoSuggestMapping(sheet, data);
    const matches = computeStudentMatches(sheet, mapping, data.students);
    for (const st of data.students) {
      const m = matches[st.id];
      if (m && m.matchedExcelRowIndex !== null && m.matchScore > result[st.id].score) {
        result[st.id] = { sheetName: sheet.name, score: m.matchScore };
      }
    }
  }
  return result;
}

export function countDistinctSheets(plan: Record<string, StudentSheetSuggestion>): number {
  return new Set(
    Object.values(plan)
      .map((p) => p.sheetName)
      .filter((n): n is string => n !== null)
  ).size;
}

function studentKey(s: StudentRow): string {
  return `${s.nom}|${s.prenom}`.toLowerCase().replace(/\s+/g, ' ').trim();
}

/** Construit les données d'une feuille à partir de sa part d'élèves (renumérotés). */
export function buildSheetShare(
  source: GradeSheetData,
  students: StudentRow[],
  existing?: GradeSheetData | null
): GradeSheetData {
  let merged = students;
  if (existing && existing.students.length > 0) {
    // Un élève rescanné remplace son ancienne ligne ; les autres sont conservés.
    const incoming = new Set(students.map(studentKey));
    merged = [...existing.students.filter((s) => !incoming.has(studentKey(s))), ...students];
  }
  return {
    ...source,
    students: merged.map((s, i) => ({ ...s, numero: i + 1 })),
  };
}
