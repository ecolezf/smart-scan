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

  // Repli : si des élèves n'ont été retrouvés nulle part (feuilles sans liste de noms),
  // on utilise la classe lue sur la photo (ex. « 1AM2 ») pour viser la feuille du même nom.
  const compact = (v: string) => v.toLowerCase().replace(/[^\p{L}\p{N}]+/gu, '');
  const classe = compact(data.metadata?.classe ?? '');
  if (classe.length >= 2) {
    const bySheet = sheets.find((sh) => {
      const n = compact(sh.name);
      return n.length >= 2 && (n === classe || classe.includes(n) || n.includes(classe));
    });
    if (bySheet) {
      for (const st of data.students) {
        if (!result[st.id].sheetName) result[st.id] = { sheetName: bySheet.name, score: 0.1 };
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
