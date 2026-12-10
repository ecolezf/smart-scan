import React from 'react';
import { Check, FileSpreadsheet, Shuffle } from 'lucide-react';
import type { Lang } from '../i18n/translations.ts';

export interface SheetTabInfo {
  name: string;
  /** Nombre d'élèves scannés dans l'espace de travail de cet onglet (0 = rien). */
  scannedCount: number;
  /** Feuille déjà validée/enregistrée pour l'injection. */
  done: boolean;
}

interface SheetTabsProps {
  lang: Lang;
  tabs: SheetTabInfo[];
  activeName: string | null;
  onSelect: (name: string) => void;
  /** Si fourni, affiche le bouton « répartir le scan sur les feuilles ». */
  onDistribute?: () => void;
}

const TXT = {
  fr: { title: 'Feuilles du classeur — traitez-les une par une', distribute: 'Répartir le scan sur les feuilles', done: 'enregistrée', empty: 'à scanner', students: 'élèves' },
  ar: { title: 'أوراق الملف — عالج كل ورقة على حدة', distribute: 'توزيع المسح على الأوراق', done: 'تم الحفظ', empty: 'للمسح', students: 'تلميذ' },
  en: { title: 'Workbook sheets — process them one at a time', distribute: 'Distribute scan across sheets', done: 'saved', empty: 'to scan', students: 'students' },
} as const;

export const SheetTabs: React.FC<SheetTabsProps> = ({ lang, tabs, activeName, onSelect, onDistribute }) => {
  const t = TXT[lang];
  if (tabs.length < 2) return null;

  return (
    <div
      dir={lang === 'ar' ? 'rtl' : 'ltr'}
      className="border-b border-slate-200 dark:border-slate-800 bg-slate-100/70 dark:bg-slate-900/60"
    >
      <div className="max-w-[1440px] mx-auto px-4 sm:px-6 pt-2">
        <div className="flex items-center justify-between gap-3 mb-1.5">
          <p className="flex items-center gap-1.5 text-[11px] font-medium text-slate-500 dark:text-slate-400">
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            {t.title}
          </p>
          {onDistribute && (
            <button
              type="button"
              onClick={onDistribute}
              className="shrink-0 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 cursor-pointer"
            >
              <Shuffle className="w-3.5 h-3.5" aria-hidden="true" />
              {t.distribute}
            </button>
          )}
        </div>
        <div role="tablist" className="flex gap-1 overflow-x-auto pb-0 -mb-px">
          {tabs.map((tab) => {
            const isActive = tab.name === activeName;
            const status = tab.done
              ? t.done
              : tab.scannedCount > 0
              ? `${tab.scannedCount} ${t.students}`
              : t.empty;
            return (
              <button
                key={tab.name}
                type="button"
                role="tab"
                aria-selected={isActive}
                onClick={() => onSelect(tab.name)}
                className={`shrink-0 min-h-[44px] max-w-[220px] px-4 py-1.5 rounded-t-lg border border-b-0 text-start transition-colors cursor-pointer ${
                  isActive
                    ? 'bg-white dark:bg-slate-950 border-slate-200 dark:border-slate-700 text-slate-900 dark:text-slate-100'
                    : 'bg-slate-200/60 dark:bg-slate-800/60 border-transparent text-slate-600 dark:text-slate-400 hover:bg-slate-200 dark:hover:bg-slate-800'
                }`}
              >
                <span className="flex items-center gap-1.5 text-sm font-semibold truncate">
                  {tab.done && <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0" aria-hidden="true" />}
                  <span className="truncate">{tab.name}</span>
                </span>
                <span
                  className={`block text-[11px] ${
                    tab.done
                      ? 'text-emerald-700 dark:text-emerald-400'
                      : tab.scannedCount > 0
                      ? 'text-sky-700 dark:text-sky-400'
                      : 'text-slate-400 dark:text-slate-500'
                  }`}
                >
                  {status}
                </span>
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
};
