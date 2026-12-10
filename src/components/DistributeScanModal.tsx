import React, { useMemo } from 'react';
import { CheckCircle2, HelpCircle, Shuffle, X } from 'lucide-react';
import type { Lang } from '../i18n/translations.ts';
import type { StudentRow } from '../types/gradeSheet.ts';
import type { StudentSheetSuggestion } from '../utils/distributeScan.ts';

const TXT = {
  fr: {
    title: 'Répartir le scan sur les feuilles',
    sub: 'Un seul scan : chaque élève est envoyé vers la feuille du classeur où son nom figure. Vérifiez puis validez.',
    student: 'Élève',
    sheet: 'Feuille',
    keep: 'Rester dans la feuille actuelle',
    found: 'trouvé',
    notFound: 'non trouvé',
    confirm: 'Répartir',
    cancel: 'Annuler',
    summary: (n: number, s: number) => `${n} élèves → ${s} feuille(s)`,
    unmatched: (n: number) => `${n} élève(s) non reconnu(s) : choisissez leur feuille ci-dessous.`,
  },
  ar: {
    title: 'توزيع المسح على الأوراق',
    sub: 'مسح واحد: يُرسل كل تلميذ إلى الورقة التي يظهر فيها اسمه. تحقق ثم أكّد.',
    student: 'التلميذ',
    sheet: 'الورقة',
    keep: 'البقاء في الورقة الحالية',
    found: 'موجود',
    notFound: 'غير موجود',
    confirm: 'توزيع',
    cancel: 'إلغاء',
    summary: (n: number, s: number) => `${n} تلميذ ← ${s} ورقة`,
    unmatched: (n: number) => `${n} تلميذ غير معروف: اختر ورقتهم أدناه.`,
  },
  en: {
    title: 'Distribute the scan across sheets',
    sub: 'One scan: each student is sent to the sheet where their name appears. Review, then confirm.',
    student: 'Student',
    sheet: 'Sheet',
    keep: 'Stay in the current sheet',
    found: 'found',
    notFound: 'not found',
    confirm: 'Distribute',
    cancel: 'Cancel',
    summary: (n: number, s: number) => `${n} students → ${s} sheet(s)`,
    unmatched: (n: number) => `${n} unrecognized student(s): pick their sheet below.`,
  },
} as const;

interface Props {
  lang: Lang;
  sheetNames: string[];
  students: StudentRow[];
  suggestions: Record<string, StudentSheetSuggestion>;
  assignments: Record<string, string | null>;
  onChangeAssignment: (studentId: string, sheetName: string | null) => void;
  onConfirm: () => void;
  onClose: () => void;
}

export const DistributeScanModal: React.FC<Props> = ({
  lang,
  sheetNames,
  students,
  suggestions,
  assignments,
  onChangeAssignment,
  onConfirm,
  onClose,
}) => {
  const t = TXT[lang];

  const counts = useMemo(() => {
    const c: Record<string, number> = {};
    for (const s of students) {
      const n = assignments[s.id];
      if (n) c[n] = (c[n] ?? 0) + 1;
    }
    return c;
  }, [students, assignments]);

  const unmatchedCount = students.filter((s) => !suggestions[s.id]?.sheetName).length;
  const sorted = [...students].sort(
    (a, b) =>
      Number(Boolean(suggestions[a.id]?.sheetName)) - Number(Boolean(suggestions[b.id]?.sheetName))
  );

  return (
    <div
      dir={lang === 'ar' ? 'rtl' : 'ltr'}
      role="dialog"
      aria-modal="true"
      className="fixed inset-0 z-50 flex items-center justify-center p-3 bg-slate-950/60"
    >
      <div className="w-full max-w-3xl max-h-[90vh] flex flex-col rounded-2xl bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 shadow-xl">
        <div className="flex items-start gap-3 p-5 border-b border-slate-200 dark:border-slate-800">
          <div className="p-2.5 rounded-xl bg-emerald-100 text-emerald-800 dark:bg-emerald-950/50 dark:text-emerald-300">
            <Shuffle className="w-5 h-5" />
          </div>
          <div className="flex-1">
            <h2 className="text-lg font-bold">{t.title}</h2>
            <p className="text-sm text-slate-600 dark:text-slate-400">{t.sub}</p>
          </div>
          <button type="button" onClick={onClose} aria-label={t.cancel} className="p-1.5 text-slate-500 hover:text-slate-900 dark:hover:text-slate-100 cursor-pointer">
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="px-5 pt-4 space-y-2">
          <p className="text-sm font-medium">
            {t.summary(Object.values(counts).reduce((a, b) => a + b, 0), Object.keys(counts).length)}
          </p>
          <div className="flex flex-wrap gap-1.5">
            {sheetNames.map((n) =>
              counts[n] ? (
                <span key={n} className="px-2.5 py-1 rounded-full text-xs font-medium bg-emerald-100 text-emerald-900 dark:bg-emerald-950/50 dark:text-emerald-200">
                  {n} · {counts[n]}
                </span>
              ) : null
            )}
          </div>
          {unmatchedCount > 0 && (
            <p className="text-xs text-amber-700 dark:text-amber-300">{t.unmatched(unmatchedCount)}</p>
          )}
        </div>

        <div className="flex-1 overflow-y-auto px-5 py-3">
          <table className="w-full text-sm">
            <thead className="text-xs text-slate-500 dark:text-slate-400">
              <tr>
                <th className="text-start py-1.5 font-medium">{t.student}</th>
                <th className="text-start py-1.5 font-medium">{t.sheet}</th>
              </tr>
            </thead>
            <tbody>
              {sorted.map((s) => {
                const found = Boolean(suggestions[s.id]?.sheetName);
                return (
                  <tr key={s.id} className="border-t border-slate-100 dark:border-slate-800">
                    <td className="py-1.5 pe-3">
                      <span className="inline-flex items-center gap-1.5">
                        {found ? (
                          <CheckCircle2 className="w-4 h-4 text-emerald-600" aria-label={t.found} />
                        ) : (
                          <HelpCircle className="w-4 h-4 text-amber-500" aria-label={t.notFound} />
                        )}
                        {`${s.nom} ${s.prenom}`.trim() || '—'}
                      </span>
                    </td>
                    <td className="py-1">
                      <select
                        value={assignments[s.id] ?? ''}
                        onChange={(e) => onChangeAssignment(s.id, e.target.value || null)}
                        className="w-full min-h-[38px] px-2 text-sm rounded-lg border border-slate-200 dark:border-slate-700 bg-slate-50 dark:bg-slate-800"
                      >
                        <option value="">{t.keep}</option>
                        {sheetNames.map((n) => (
                          <option key={n} value={n}>
                            {n}
                          </option>
                        ))}
                      </select>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        <div className="flex justify-end gap-2 p-4 border-t border-slate-200 dark:border-slate-800">
          <button type="button" onClick={onClose} className="px-4 py-2 rounded-lg text-sm font-medium bg-slate-200 hover:bg-slate-300 dark:bg-slate-800 dark:hover:bg-slate-700 cursor-pointer">
            {t.cancel}
          </button>
          <button type="button" onClick={onConfirm} className="px-4 py-2 rounded-lg text-sm font-semibold text-white bg-emerald-700 hover:bg-emerald-800 cursor-pointer">
            {t.confirm}
          </button>
        </div>
      </div>
    </div>
  );
};
