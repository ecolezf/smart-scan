/**
 * Écriture « chirurgicale » dans un fichier .xlsx.
 *
 * Contrairement à une relecture/réécriture complète du classeur, on ne modifie
 * ici que le XML des cellules ciblées : tout le reste du fichier (styles,
 * mises en forme conditionnelles, validations, formules, images, paramètres
 * d'impression, protection, noms définis…) reste octet pour octet identique.
 */
import JSZip from 'jszip';

export interface CellWrite {
  row: number;
  col: number;
  value: string | number;
  /** N'écrit que si la cellule est vide. */
  onlyIfEmpty: boolean;
}

interface Edit {
  start: number;
  end: number;
  text: string;
  order?: number;
}

function decodeXml(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeXml(s: string): string {
  return s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getAttr(attrs: string, name: string): string | null {
  const m = new RegExp(`(?:^|\\s)${name.replace(':', '\\:')}="([^"]*)"`).exec(attrs);
  return m ? m[1] : null;
}

function colToIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function indexToCol(index: number): string {
  let n = index;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function applyEdits(text: string, edits: Edit[]): string {
  // On applique de la fin vers le début pour que les positions restent valides.
  // À position égale : d'abord les remplacements (plage non vide), puis les insertions
  // par ordre décroissant, pour que les insertions finissent dans l'ordre croissant.
  const sorted = [...edits].sort(
    (a, b) => b.start - a.start || b.end - a.end || (b.order ?? 0) - (a.order ?? 0)
  );
  let out = text;
  for (const e of sorted) out = out.slice(0, e.start) + e.text + out.slice(e.end);
  return out;
}

function cellHasFormula(body: string): boolean {
  return /<f\b/.test(body);
}

function cellHasValue(body: string): boolean {
  return (
    /<v>[^<]*[^<\s][^<]*<\/v>/.test(body) || /<t\b[^>]*>[^<]*[^<\s][^<]*<\/t>/.test(body)
  );
}

function buildNewCell(col: number, row: number, style: string | null, value: string | number): string {
  const ref = `${indexToCol(col)}${row}`;
  const s = style ? ` s="${style}"` : '';
  if (typeof value === 'number') return `<c r="${ref}"${s}><v>${value}</v></c>`;
  return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
}

interface SheetState {
  path: string;
  xml: string;
}

export class XlsxPatcher {
  private zip: JSZip;
  private sheetPaths = new Map<string, string>();
  private sheets = new Map<string, SheetState>();
  skippedFormulaCells = 0;

  private constructor(zip: JSZip) {
    this.zip = zip;
  }

  static async open(buffer: ArrayBuffer): Promise<XlsxPatcher> {
    const zip = await JSZip.loadAsync(buffer);
    const patcher = new XlsxPatcher(zip);
    await patcher.indexSheets();
    return patcher;
  }

  private async indexSheets(): Promise<void> {
    const wb = await this.zip.file('xl/workbook.xml')?.async('string');
    const rels = await this.zip.file('xl/_rels/workbook.xml.rels')?.async('string');
    if (!wb || !rels) throw new Error('Fichier Excel invalide (workbook introuvable).');

    const targets = new Map<string, string>();
    for (const m of rels.matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
      const id = getAttr(m[1], 'Id');
      const target = getAttr(m[1], 'Target');
      if (id && target) {
        const clean = target.replace(/^\.\//, '');
        targets.set(id, clean.startsWith('/') ? clean.slice(1) : `xl/${clean}`);
      }
    }
    for (const m of wb.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
      const name = getAttr(m[1], 'name');
      const rid = getAttr(m[1], 'r:id');
      const path = rid ? targets.get(rid) : undefined;
      if (name && path) this.sheetPaths.set(decodeXml(name), path);
    }
  }

  private async load(sheetName: string): Promise<SheetState> {
    const cached = this.sheets.get(sheetName);
    if (cached) return cached;
    const path = this.sheetPaths.get(sheetName);
    if (!path) throw new Error(`La feuille « ${sheetName} » est introuvable dans le fichier Excel.`);
    const xml = await this.zip.file(path)?.async('string');
    if (xml === undefined) throw new Error(`La feuille « ${sheetName} » est illisible.`);
    if (!/<sheetData\b/.test(xml)) throw new Error(`Format de la feuille « ${sheetName} » non pris en charge.`);
    const state = { path, xml };
    this.sheets.set(sheetName, state);
    return state;
  }

  private static parseRows(xml: string) {
    const open = /<sheetData\b[^>]*>/.exec(xml)!;
    const selfClosing = open[0].endsWith('/>');
    const innerStart = open.index + open[0].length;
    const innerEnd = selfClosing ? innerStart : xml.indexOf('</sheetData>', innerStart);
    const rows: Array<{ num: number; start: number; end: number }> = [];
    if (!selfClosing) {
      const inner = xml.slice(innerStart, innerEnd);
      for (const m of inner.matchAll(/<row\b[^>]*?\/>|<row\b[^>]*>[\s\S]*?<\/row>/g)) {
        const r = getAttr(/^<row\b([^>]*)/.exec(m[0])![1], 'r');
        if (r) rows.push({ num: Number(r), start: innerStart + m.index!, end: innerStart + m.index! + m[0].length });
      }
    }
    return { open, selfClosing, innerStart, innerEnd, rows };
  }

  /** Numéro de la dernière ligne existante dans la feuille (0 si vide). */
  async getLastRow(sheetName: string): Promise<number> {
    const { xml } = await this.load(sheetName);
    const { rows } = XlsxPatcher.parseRows(xml);
    return rows.reduce((max, r) => Math.max(max, r.num), 0);
  }

  private static colStyleResolver(xml: string): (col: number) => string | null {
    const cols: Array<{ min: number; max: number; style: string }> = [];
    const block = /<cols>([\s\S]*?)<\/cols>/.exec(xml);
    if (block) {
      for (const m of block[1].matchAll(/<col\b([^>]*?)\/?>/g)) {
        const min = Number(getAttr(m[1], 'min'));
        const max = Number(getAttr(m[1], 'max'));
        const style = getAttr(m[1], 'style');
        if (style && min && max) cols.push({ min, max, style });
      }
    }
    return (col) => cols.find((c) => col >= c.min && col <= c.max)?.style ?? null;
  }

  async applyWrites(sheetName: string, writes: CellWrite[]): Promise<void> {
    if (writes.length === 0) return;
    const state = await this.load(sheetName);
    const xml = state.xml;
    const colStyle = XlsxPatcher.colStyleResolver(xml);
    const { open, selfClosing, innerStart, innerEnd, rows } = XlsxPatcher.parseRows(xml);

    const byRow = new Map<number, Map<number, CellWrite>>();
    for (const w of writes) {
      if (!byRow.has(w.row)) byRow.set(w.row, new Map());
      byRow.get(w.row)!.set(w.col, w);
    }

    const edits: Edit[] = [];
    let maxRow = 0;
    let maxCol = 0;

    for (const [rowNum, colMap] of [...byRow.entries()].sort((a, b) => a[0] - b[0])) {
      const existing = rows.find((r) => r.num === rowNum);
      const cellWrites = [...colMap.values()].sort((a, b) => a.col - b.col);

      if (!existing) {
        let cellsXml = '';
        for (const w of cellWrites) {
          cellsXml += buildNewCell(w.col, rowNum, colStyle(w.col), w.value);
          maxCol = Math.max(maxCol, w.col);
        }
        maxRow = Math.max(maxRow, rowNum);
        const next = rows.find((r) => r.num > rowNum);
        const pos = next ? next.start : innerEnd;
        edits.push({ start: pos, end: pos, text: `<row r="${rowNum}">${cellsXml}</row>`, order: rowNum });
        continue;
      }

      const rowXml = xml.slice(existing.start, existing.end);
      const head = /^<row\b([^>]*?)(\/?)>/.exec(rowXml)!;
      const rowAttrs = head[1];
      const isSelf = head[2] === '/';
      const rowStyle =
        getAttr(rowAttrs, 'customFormat') === '1' || getAttr(rowAttrs, 'customFormat') === 'true'
          ? getAttr(rowAttrs, 's')
          : null;
      const inner = isSelf ? '' : rowXml.slice(head[0].length, rowXml.length - '</row>'.length);

      const cells: Array<{ col: number; start: number; end: number; attrs: string; body: string }> = [];
      for (const m of inner.matchAll(/<c\b([^>]*?)\/>|<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
        const attrs = m[1] ?? m[2] ?? '';
        const ref = getAttr(attrs, 'r');
        const letters = ref ? /^[A-Za-z]+/.exec(ref)?.[0] : null;
        if (!letters) continue;
        cells.push({
          col: colToIndex(letters),
          start: m.index!,
          end: m.index! + m[0].length,
          attrs,
          body: m[3] ?? '',
        });
      }

      const innerEdits: Edit[] = [];
      let wroteAny = false;
      for (const w of cellWrites) {
        const cell = cells.find((c) => c.col === w.col);
        if (cell) {
          if (cellHasFormula(cell.body)) {
            this.skippedFormulaCells++;
            continue;
          }
          if (w.onlyIfEmpty && cellHasValue(cell.body)) continue;
          const keptAttrs = cell.attrs.replace(/\s+t="[^"]*"/, '');
          const text =
            typeof w.value === 'number'
              ? `<c${keptAttrs}><v>${w.value}</v></c>`
              : `<c${keptAttrs} t="inlineStr"><is><t xml:space="preserve">${escapeXml(w.value)}</t></is></c>`;
          innerEdits.push({ start: cell.start, end: cell.end, text });
        } else {
          const nextCell = cells.find((c) => c.col > w.col);
          let pos: number;
          if (nextCell) pos = nextCell.start;
          else if (cells.length > 0) pos = cells[cells.length - 1].end;
          else {
            const ext = inner.indexOf('<extLst');
            pos = ext >= 0 ? ext : inner.length;
          }
          innerEdits.push({
            start: pos,
            end: pos,
            text: buildNewCell(w.col, rowNum, rowStyle ?? colStyle(w.col), w.value),
            order: w.col,
          });
        }
        wroteAny = true;
        maxCol = Math.max(maxCol, w.col);
      }
      if (!wroteAny) continue;
      maxRow = Math.max(maxRow, rowNum);

      const newInner = applyEdits(inner, innerEdits);
      // L'attribut « spans » n'est qu'une aide d'optimisation : on le retire sur les lignes modifiées.
      const newAttrs = rowAttrs.replace(/\s+spans="[^"]*"/, '');
      edits.push({
        start: existing.start,
        end: existing.end,
        text: `<row${newAttrs}>${newInner}</row>`,
      });
    }

    let out: string;
    if (selfClosing) {
      const newRows = edits
        .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
        .map((e) => e.text)
        .join('');
      out = xml.slice(0, open.index) + open[0].replace(/\s*\/>$/, '>') + newRows + '</sheetData>' + xml.slice(innerStart);
    } else {
      out = applyEdits(xml, edits);
    }

    // Étend l'étiquette « dimension » seulement si on écrit au-delà de la zone connue.
    const dim = /<dimension\s+ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*\/>/.exec(out);
    if (dim && maxRow > 0) {
      const endCol = dim[3] ? colToIndex(dim[3]) : colToIndex(dim[1]);
      const endRow = dim[4] ? Number(dim[4]) : Number(dim[2]);
      const newEndCol = Math.max(endCol, maxCol);
      const newEndRow = Math.max(endRow, maxRow);
      if (newEndCol !== endCol || newEndRow !== endRow) {
        out = out.replace(
          dim[0],
          `<dimension ref="${dim[1]}${dim[2]}:${indexToCol(newEndCol)}${newEndRow}"/>`
        );
      }
    }

    state.xml = out;
  }

  async toBlob(): Promise<Blob> {
    for (const state of this.sheets.values()) {
      this.zip.file(state.path, state.xml);
    }
    const buf = await this.zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
    return new Blob([buf], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }
}
