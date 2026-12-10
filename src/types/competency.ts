export type CompetencyLevel = 'acquired' | 'partial' | 'not_acquired' | 'absent' | 'other';

export interface CompetencyIndicator {
  id: string;
  label: string;
}

export interface CompetencyCell {
  /** Valeur telle qu'écrite sur la feuille (+, -, ±, A, B, نعم, م, ...) */
  value: string;
  level: CompetencyLevel;
  uncertain: boolean;
}

export interface CompetencyStudent {
  id: string;
  numero: number;
  nom: string;
  prenom: string;
  cells: Record<string, CompetencyCell>;
  observation: string;
  confidence: 'haute' | 'moyenne' | 'basse';
}

export interface CompetencyMetadata {
  titre: string;
  etablissement: string;
  classe: string;
  matiere: string;
  periode: string;
  professeur: string;
}

export interface CompetencySheetData {
  metadata: CompetencyMetadata;
  indicators: CompetencyIndicator[];
  students: CompetencyStudent[];
  notesExtraction?: string;
}

export const COMPETENCY_LEVELS: CompetencyLevel[] = [
  'acquired',
  'partial',
  'not_acquired',
  'absent',
  'other',
];

export const DEFAULT_SYMBOL_BY_LEVEL: Record<CompetencyLevel, string> = {
  acquired: '+',
  partial: '±',
  not_acquired: '-',
  absent: 'غ',
  other: '',
};
