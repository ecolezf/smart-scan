import React, { useRef, useState } from 'react';
import { ClipboardCheck, Download, Copy, Loader2, Plus, Trash2, Upload, Camera } from 'lucide-react';
import type { Lang } from '../i18n/translations.ts';
import { getApiUrl } from '../utils/apiConfig.ts';
import { getDeviceAuthHeaders, notifyIfLicenseRejected } from '../utils/licenseClient.ts';
import {
  COMPETENCY_LEVELS,
  DEFAULT_SYMBOL_BY_LEVEL,
  type CompetencyCell,
  type CompetencyLevel,
  type CompetencySheetData,
  type CompetencyStudent,
} from '../types/competency.ts';

const TXT = {
  fr: {
    title: 'Approche par compétences (المقاربة بالكفاءات)',
    sub: 'Scannez une grille d’évaluation par compétences : élèves (nom, prénom) × indicateurs.',
    upload: 'Importer une photo',
    camera: 'Prendre une photo',
    addPage: 'Ajouter une page (même tableau)',
    analyzing: 'Analyse en cours…',
    nom: 'Nom',
    prenom: 'Prénom',
    obs: 'Observation',
    addRow: 'Ajouter un élève',
    copy: 'Copier (Excel)',
    copied: 'Copié ✓',
    export: 'Exporter .xlsx',
    reset: 'Nouveau scan',
    hint: 'Cliquez sur une case pour changer le niveau (acquis → en cours → non acquis → absent).',
    legend: { acquired: 'Acquis', partial: 'En cours', not_acquired: 'Non acquis', absent: 'Absent', other: 'Vide' },
    err: 'Échec de l’analyse. Réessayez avec une photo plus nette.',
    students: 'élèves',
  },
  ar: {
    title: 'المقاربة بالكفاءات',
    sub: 'امسح شبكة التقويم بالكفاءات: التلاميذ (اللقب، الاسم) × المؤشرات.',
    upload: 'استيراد صورة',
    camera: 'التقاط صورة',
    addPage: 'إضافة صفحة (نفس الجدول)',
    analyzing: 'جارٍ التحليل…',
    nom: 'اللقب',
    prenom: 'الاسم',
    obs: 'ملاحظة',
    addRow: 'إضافة تلميذ',
    copy: 'نسخ (Excel)',
    copied: 'تم النسخ ✓',
    export: 'تصدير .xlsx',
    reset: 'مسح جديد',
    hint: 'انقر على الخانة لتغيير المستوى (متحكم ← قيد الاكتساب ← غير متحكم ← غائب).',
    legend: { acquired: 'متحكم', partial: 'قيد الاكتساب', not_acquired: 'غير متحكم', absent: 'غائب', other: 'فارغ' },
    err: 'فشل التحليل. أعد المحاولة بصورة أوضح.',
    students: 'تلميذ',
  },
  en: {
    title: 'Competency-based approach (المقاربة بالكفاءات)',
    sub: 'Scan a competency evaluation grid: students (last name, first name) × indicators.',
    upload: 'Upload a photo',
    camera: 'Take a photo',
    addPage: 'Add a page (same table)',
    analyzing: 'Analyzing…',
    nom: 'Last name',
    prenom: 'First name',
    obs: 'Remark',
    addRow: 'Add student',
    copy: 'Copy (Excel)',
    copied: 'Copied ✓',
    export: 'Export .xlsx',
    reset: 'New scan',
    hint: 'Click a cell to change the level (acquired → in progress → not acquired → absent).',
    legend: { acquired: 'Acquired', partial: 'In progress', not_acquired: 'Not acquired', absent: 'Absent', other: 'Empty' },
    err: 'Analysis failed. Try again with a clearer photo.',
    students: 'students',
  },
} as const;

const LEVEL_CLASS: Record<CompetencyLevel, string> = {
  acquired: 'bg-emerald-100 text-emerald-900 dark:bg-emerald-950/50 dark:text-emerald-200',
  partial: 'bg-amber-100 text-amber-900 dark:bg-amber-950/50 dark:text-amber-200',
  not_acquired: 'bg-rose-100 text-rose-900 dark:bg-rose-950/50 dark:text-rose-200',
  absent: 'bg-slate-200 text-slate-700 dark:bg-slate-800 dark:text-slate-300',
  other: 'bg-white text-slate-400 dark:bg-slate-900 dark:text-slate-500',
};

const CYCLE: CompetencyLevel[] = ['acquired', 'partial', 'not_acquired', 'absent', 'other'];

async function fileToDataUrl(file: File, maxSide = 2200): Promise<string> {
  const raw = await new Promise<string>((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(new Error('read'));
    r.readAsDataURL(file);
  });
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const i = new Image();
    i.onload = () => resolve(i);
    i.onerror = () => reject(new Error('image'));
    i.src = raw;
  });
  const ratio = Math.min(1, maxSide / Math.max(img.width, img.height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(img.width * ratio);
  canvas.height = Math.round(img.height * ratio);
  const ctx = canvas.getContext('2d');
  if (!ctx) return raw;
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
  return canvas.toDataURL('image/jpeg', 0.9);
}

function cellText(cell: CompetencyCell | undefined): string {
  if (!cell) return '';
  return cell.value || DEFAULT_SYMBOL_BY_LEVEL[cell.level];
}

interface Props {
  lang: Lang;
}

export function CompetencyScan({ lang }: Props) {
  const t = TXT[lang];
  const isRtl = lang === 'ar';
  const fileRef = useRef<HTMLInputElement>(null);
  const camRef = useRef<HTMLInputElement>(null);
  const appendRef = useRef(false);

  const [data, setData] = useState<CompetencySheetData | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);

  const analyze = async (file: File, append: boolean) => {
    setBusy(true);
    setError(null);
    try {
      const dataUrl = await fileToDataUrl(file);
      const res = await fetch(getApiUrl('/api/extract-competencies'), {
        method: 'POST',
        headers: await getDeviceAuthHeaders(true),
        credentials: 'include',
        body: JSON.stringify({
          imageBase64: dataUrl,
          mimeType: 'image/jpeg',
          uiLang: lang,
          existingIndicators: append && data ? data.indicators.map((i) => i.label) : undefined,
        }),
      });
      const payload = (await res.json().catch(() => ({}))) as CompetencySheetData & {
        error?: string;
        code?: string;
      };
      if (!res.ok) {
        notifyIfLicenseRejected(res.status, payload.code);
        throw new Error(payload.error || t.err);
      }
      if (append && data) {
        const start = data.students.length;
        setData({
          ...data,
          students: [
            ...data.students,
            ...payload.students.map((s, i) => ({ ...s, numero: start + i + 1 })),
          ],
        });
      } else {
        setData(payload);
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : t.err);
    } finally {
      setBusy(false);
    }
  };

  const onPick = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (file) void analyze(file, appendRef.current);
  };

  const pick = (append: boolean, camera = false) => {
    appendRef.current = append;
    (camera ? camRef : fileRef).current?.click();
  };

  const updateStudent = (id: string, patch: Partial<CompetencyStudent>) =>
    setData((d) =>
      d ? { ...d, students: d.students.map((s) => (s.id === id ? { ...s, ...patch } : s)) } : d
    );

  const cycleCell = (stu: CompetencyStudent, indId: string) => {
    const cur = stu.cells[indId]?.level ?? 'other';
    const next = CYCLE[(CYCLE.indexOf(cur) + 1) % CYCLE.length];
    updateStudent(stu.id, {
      cells: {
        ...stu.cells,
        [indId]: { value: DEFAULT_SYMBOL_BY_LEVEL[next], level: next, uncertain: false },
      },
    });
  };

  const addRow = () =>
    setData((d) => {
      if (!d) return d;
      const cells: Record<string, CompetencyCell> = {};
      d.indicators.forEach((i) => (cells[i.id] = { value: '', level: 'other', uncertain: false }));
      return {
        ...d,
        students: [
          ...d.students,
          {
            id: `stu_${Date.now().toString(36)}`,
            numero: d.students.length + 1,
            nom: '',
            prenom: '',
            cells,
            observation: '',
            confidence: 'haute',
          },
        ],
      };
    });

  const removeRow = (id: string) =>
    setData((d) =>
      d
        ? {
            ...d,
            students: d.students.filter((s) => s.id !== id).map((s, i) => ({ ...s, numero: i + 1 })),
          }
        : d
    );

  const headerRow = (d: CompetencySheetData) => [
    '#',
    t.nom,
    t.prenom,
    ...d.indicators.map((i) => i.label),
    t.obs,
  ];
  const bodyRows = (d: CompetencySheetData) =>
    d.students.map((s) => [
      String(s.numero),
      s.nom,
      s.prenom,
      ...d.indicators.map((i) => cellText(s.cells[i.id])),
      s.observation,
    ]);

  const copyTsv = async () => {
    if (!data) return;
    const tsv = [headerRow(data), ...bodyRows(data)]
      .map((r) => r.map((c) => c.replace(/[\t\r\n]+/g, ' ')).join('\t'))
      .join('\n');
    try {
      await navigator.clipboard.writeText(tsv);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setError(t.err);
    }
  };

  const exportXlsx = async () => {
    if (!data) return;
    const ExcelJS = (await import('exceljs')).default;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Compétences', {
      views: [{ rightToLeft: isRtl, state: 'frozen', xSplit: 3, ySplit: 1 }],
    });
    ws.addRow(headerRow(data));
    bodyRows(data).forEach((r) => ws.addRow(r));
    ws.getRow(1).font = { bold: true };
    ws.getRow(1).alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
    ws.getColumn(1).width = 5;
    ws.getColumn(2).width = 22;
    ws.getColumn(3).width = 22;
    data.indicators.forEach((_, i) => {
      ws.getColumn(4 + i).width = 14;
      ws.getColumn(4 + i).alignment = { horizontal: 'center' };
    });
    const fills: Record<CompetencyLevel, string> = {
      acquired: 'FFD1FAE5',
      partial: 'FFFEF3C7',
      not_acquired: 'FFFFE4E6',
      absent: 'FFE2E8F0',
      other: 'FFFFFFFF',
    };
    data.students.forEach((s, r) =>
      data.indicators.forEach((ind, c) => {
        const lvl = s.cells[ind.id]?.level ?? 'other';
        ws.getCell(r + 2, 4 + c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: fills[lvl] },
        };
      })
    );
    const buf = await wb.xlsx.writeBuffer();
    const url = URL.createObjectURL(
      new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
    );
    const a = document.createElement('a');
    a.href = url;
    a.download = `competences_${data.metadata.classe || 'classe'}.xlsx`.replace(/[\\/:*?"<>|\s]+/g, '_');
    a.click();
    URL.revokeObjectURL(url);
  };

  const btn =
    'inline-flex items-center gap-2 px-3.5 py-2 rounded-lg text-sm font-medium transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed';

  return (
    <div dir={isRtl ? 'rtl' : 'ltr'} className="max-w-[1440px] mx-auto px-4 sm:px-6 py-6 space-y-5">
      <div className="flex items-start gap-3">
        <div className="p-2.5 rounded-xl bg-emerald-100 text-emerald-800 dark:bg-emerald-950/50 dark:text-emerald-300">
          <ClipboardCheck className="w-6 h-6" />
        </div>
        <div>
          <h1 className="text-xl font-bold">{t.title}</h1>
          <p className="text-sm text-slate-600 dark:text-slate-400">{t.sub}</p>
        </div>
      </div>

      <input ref={fileRef} type="file" accept="image/*" className="hidden" onChange={onPick} />
      <input ref={camRef} type="file" accept="image/*" capture="environment" className="hidden" onChange={onPick} />

      <div className="flex flex-wrap gap-2">
        {!data ? (
          <>
            <button type="button" disabled={busy} onClick={() => pick(false)} className={`${btn} bg-emerald-700 text-white hover:bg-emerald-800`}>
              <Upload className="w-4 h-4" /> {t.upload}
            </button>
            <button type="button" disabled={busy} onClick={() => pick(false, true)} className={`${btn} bg-slate-200 hover:bg-slate-300 dark:bg-slate-800 dark:hover:bg-slate-700`}>
              <Camera className="w-4 h-4" /> {t.camera}
            </button>
          </>
        ) : (
          <>
            <button type="button" disabled={busy} onClick={() => pick(true)} className={`${btn} bg-emerald-700 text-white hover:bg-emerald-800`}>
              <Plus className="w-4 h-4" /> {t.addPage}
            </button>
            <button type="button" onClick={copyTsv} className={`${btn} bg-slate-200 hover:bg-slate-300 dark:bg-slate-800 dark:hover:bg-slate-700`}>
              <Copy className="w-4 h-4" /> {copied ? t.copied : t.copy}
            </button>
            <button type="button" onClick={exportXlsx} className={`${btn} bg-slate-200 hover:bg-slate-300 dark:bg-slate-800 dark:hover:bg-slate-700`}>
              <Download className="w-4 h-4" /> {t.export}
            </button>
            <button type="button" onClick={() => setData(null)} className={`${btn} text-rose-700 hover:bg-rose-50 dark:text-rose-300 dark:hover:bg-rose-950/40`}>
              <Trash2 className="w-4 h-4" /> {t.reset}
            </button>
          </>
        )}
        {busy && (
          <span className="inline-flex items-center gap-2 text-sm text-slate-600 dark:text-slate-400">
            <Loader2 className="w-4 h-4 animate-spin" /> {t.analyzing}
          </span>
        )}
      </div>

      {error && (
        <div role="alert" className="p-3.5 rounded-lg bg-red-50 border border-red-200 text-sm text-red-800 dark:bg-red-950/50 dark:border-red-800 dark:text-red-200">
          {error}
        </div>
      )}

      {data && (
        <>
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-sm text-slate-600 dark:text-slate-400">
            {[data.metadata.etablissement, data.metadata.classe, data.metadata.matiere, data.metadata.periode, data.metadata.professeur]
              .filter(Boolean)
              .map((v, i) => (
                <span key={i} className="font-medium text-slate-800 dark:text-slate-200">{v}</span>
              ))}
            <span>· {data.students.length} {t.students}</span>
          </div>

          <div className="flex flex-wrap gap-2 text-xs">
            {COMPETENCY_LEVELS.map((lvl) => (
              <span key={lvl} className={`px-2 py-1 rounded-md border border-slate-300 dark:border-slate-700 ${LEVEL_CLASS[lvl]}`}>
                {DEFAULT_SYMBOL_BY_LEVEL[lvl] || '·'} {t.legend[lvl]}
              </span>
            ))}
          </div>
          <p className="text-xs text-slate-500 dark:text-slate-400">{t.hint}</p>

          <div className="overflow-x-auto rounded-xl border border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
            <table className="min-w-full text-sm border-collapse">
              <thead className="bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-200">
                <tr>
                  <th className="px-2 py-2 w-10">#</th>
                  <th className="px-2 py-2 text-start min-w-[150px]">{t.nom}</th>
                  <th className="px-2 py-2 text-start min-w-[150px]">{t.prenom}</th>
                  {data.indicators.map((ind) => (
                    <th key={ind.id} className="px-2 py-2 text-center min-w-[84px] max-w-[160px] font-medium text-xs">
                      {ind.label}
                    </th>
                  ))}
                  <th className="px-2 py-2 text-start min-w-[140px]">{t.obs}</th>
                  <th className="w-10" />
                </tr>
              </thead>
              <tbody>
                {data.students.map((s) => (
                  <tr key={s.id} className="border-t border-slate-200 dark:border-slate-800">
                    <td className="px-2 py-1 text-center text-slate-500">{s.numero}</td>
                    <td className="px-1 py-1">
                      <input
                        value={s.nom}
                        onChange={(e) => updateStudent(s.id, { nom: e.target.value })}
                        className="w-full bg-transparent px-1.5 py-1 rounded focus:outline-2 focus:outline-emerald-600"
                      />
                    </td>
                    <td className="px-1 py-1">
                      <input
                        value={s.prenom}
                        onChange={(e) => updateStudent(s.id, { prenom: e.target.value })}
                        className="w-full bg-transparent px-1.5 py-1 rounded focus:outline-2 focus:outline-emerald-600"
                      />
                    </td>
                    {data.indicators.map((ind) => {
                      const cell = s.cells[ind.id];
                      const lvl = cell?.level ?? 'other';
                      return (
                        <td key={ind.id} className="p-0.5">
                          <button
                            type="button"
                            onClick={() => cycleCell(s, ind.id)}
                            title={t.legend[lvl]}
                            className={`w-full h-9 rounded font-bold cursor-pointer ${LEVEL_CLASS[lvl]} ${
                              cell?.uncertain ? 'ring-2 ring-amber-500' : ''
                            }`}
                          >
                            {cellText(cell) || '·'}
                          </button>
                        </td>
                      );
                    })}
                    <td className="px-1 py-1">
                      <input
                        value={s.observation}
                        onChange={(e) => updateStudent(s.id, { observation: e.target.value })}
                        className="w-full bg-transparent px-1.5 py-1 rounded focus:outline-2 focus:outline-emerald-600"
                      />
                    </td>
                    <td className="px-1">
                      <button type="button" onClick={() => removeRow(s.id)} className="p-1.5 text-slate-400 hover:text-rose-600 cursor-pointer" aria-label="delete">
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <button type="button" onClick={addRow} className={`${btn} bg-slate-200 hover:bg-slate-300 dark:bg-slate-800 dark:hover:bg-slate-700`}>
            <Plus className="w-4 h-4" /> {t.addRow}
          </button>

          {data.notesExtraction && (
            <p className="text-xs text-slate-500 dark:text-slate-400">{data.notesExtraction}</p>
          )}
        </>
      )}
    </div>
  );
}
