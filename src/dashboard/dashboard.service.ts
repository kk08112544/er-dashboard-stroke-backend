import {
  Injectable,
  Logger,
  NotFoundException,
  OnModuleInit,
  ServiceUnavailableException,
} from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { google, sheets_v4 } from 'googleapis';
import ExcelJS from 'exceljs'; // ESM: ต้องเป็น default import
import { existsSync, promises as fs, statSync } from 'node:fs';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';
import { SearchDto } from './dto/search-dashboard.dto.js';

/* ════════════════════════════════════════════════
   Types
   ════════════════════════════════════════════════ */

export type Cell = string | number | boolean | null | undefined;

export interface CacheEntry<T> {
  data: T;
  fetchedAt: number;
}

export interface Target {
  operator: '>=' | '<=' | '>' | '<' | '=';
  value: number;
  label: string;
}

/** 1 แถวในชีต ตามรหัสในคอลัมน์ "ที่" เช่น 1, 1.1, 1.2 */
export interface SheetRow {
  code: string;
  name: string;
  target: Target | null;
  /** key = เดือน 1-12 */
  values: Map<number, number | null>;
  fileTotal: number | null;
}

/**
 * ตัวชี้วัด — สร้างจากโครงสร้างรหัสแถวในชีต (ไม่ hard code)
 *  - percent: แถวหลักที่มีแถวย่อย → ตัวตั้ง = x.1, ตัวหาร = x.2 (ถ้าไม่มี ใช้แถวที่ชื่อมีคำว่า "ทั้งหมด")
 *  - count:   แถวหลักที่ไม่มีแถวย่อย → ผลรวมของแถวนั้น
 */
export interface IndicatorDef {
  code: string;
  name: string;
  type: 'percent' | 'count';
  target: Target | null;
  numeratorCode?: string;
  denominatorCode?: string;
  /** ค่าร้อยละที่ชีตบันทึกไว้ (แปลงเป็น 0-100) */
  sheetPercent: Map<number, number | null>;
}

export interface YearSheet {
  sheetName: string;
  /** ปีงบ พ.ศ. */
  fiscalYear: number;
  title: string;
  hospital: string | null;
  /** เดือนที่มีคอลัมน์ในชีต เรียงตามปีงบ */
  months: number[];
  rows: SheetRow[];
  indicators: IndicatorDef[];
  warnings: string[];
}

export interface FiscalContext {
  /** ปีงบ พ.ศ. */
  fiscalYear: number;
  targetMonth: number | null;
}

export interface IndicatorValue {
  code: string;
  name: string;
  type: 'percent' | 'count';
  unit: '%' | 'ราย';
  target: Target | null;
  numerator: number | null;
  denominator: number | null;
  value: number | null;
  gap: number | null;
  status: 'pass' | 'fail' | 'no-target' | 'no-data';
}

/* ════════════════════════════════════════════════
   Constants (ปฏิทินปีงบ — ไม่ใช่ข้อมูล)
   ════════════════════════════════════════════════ */

const FISCAL_MONTH_ORDER = [10, 11, 12, 1, 2, 3, 4, 5, 6, 7, 8, 9] as const;
const THAI_MONTHS: Record<number, { short: string; full: string }> = {
  1: { short: 'ม.ค.', full: 'มกราคม' },
  2: { short: 'ก.พ.', full: 'กุมภาพันธ์' },
  3: { short: 'มี.ค.', full: 'มีนาคม' },
  4: { short: 'เม.ย.', full: 'เมษายน' },
  5: { short: 'พ.ค.', full: 'พฤษภาคม' },
  6: { short: 'มิ.ย.', full: 'มิถุนายน' },
  7: { short: 'ก.ค.', full: 'กรกฎาคม' },
  8: { short: 'ส.ค.', full: 'สิงหาคม' },
  9: { short: 'ก.ย.', full: 'กันยายน' },
  10: { short: 'ต.ค.', full: 'ตุลาคม' },
  11: { short: 'พ.ย.', full: 'พฤศจิกายน' },
  12: { short: 'ธ.ค.', full: 'ธันวาคม' },
};
const HEADER_PATTERNS = {
  CODE: /^ที่$|ลำดับ|รหัส/,
  NAME: /ตัวชี้วัด|รายการ/,
  TARGET: /เป้า/,
  TOTAL: /^รวม/,
} as const;
const CACHE_TTL_MS = 2 * 60 * 1000;
const BE_OFFSET = 543;

/* ════════════════════════════════════════════════
   Helper: คำนวณสูตร Excel แบบปลอดภัย
   ════════════════════════════════════════════════ */

/**
 * คำนวณนิพจน์เลขคณิต (+ - * / วงเล็บ ทศนิยม เครื่องหมายลบนำหน้า)
 * โดยไม่ใช้ eval / Function — คืน null ถ้านิพจน์ผิดรูปแบบหรือหารด้วยศูนย์
 */
function evalArithmetic(expr: string): number | null {
  const s = expr.replace(/\s+/g, '');
  let i = 0;

  const parseNumber = (): number => {
    const m = /^(\d+\.?\d*|\.\d+)/.exec(s.slice(i));
    if (!m) throw new Error(`คาดว่าจะเป็นตัวเลขที่ตำแหน่ง ${i}`);
    i += m[0].length;
    return Number(m[0]);
  };

  // factor := ('+' | '-') factor | '(' expr ')' | number
  const parseFactor = (): number => {
    const c = s[i];
    if (c === '+') { i++; return parseFactor(); }
    if (c === '-') { i++; return -parseFactor(); }
    if (c === '(') {
      i++;
      const v = parseExpr();
      if (s[i] !== ')') throw new Error('วงเล็บไม่ครบ');
      i++;
      return v;
    }
    return parseNumber();
  };

  // term := factor (('*' | '/') factor)*
  const parseTerm = (): number => {
    let v = parseFactor();
    while (s[i] === '*' || s[i] === '/') {
      const op = s[i++];
      const r = parseFactor();
      v = op === '*' ? v * r : v / r;
    }
    return v;
  };

  // expr := term (('+' | '-') term)*
  const parseExpr = (): number => {
    let v = parseTerm();
    while (s[i] === '+' || s[i] === '-') {
      const op = s[i++];
      const r = parseTerm();
      v = op === '+' ? v + r : v - r;
    }
    return v;
  };

  try {
    if (!s) return null;
    const result = parseExpr();
    if (i !== s.length) return null; // มีตัวอักษรเหลือ เช่น "2)3"
    return Number.isFinite(result) ? result + 0 : null; // + 0 แปลง -0 เป็น 0
  } catch {
    return null;
  }
}

/* ════════════════════════════════════════════════
   Service
   ════════════════════════════════════════════════ */

@Injectable()
export class DashboardService implements OnModuleInit {
  private sheets: sheets_v4.Sheets;
  private spreadsheetId: string;

  private readonly cache = new Map<string, CacheEntry<unknown>>();
  private readonly logger = new Logger(DashboardService.name);
  private source: 'google' | 'excel' | null = null;
  private excelFile = '';
  private excelBook?: Map<string, Cell[][]>;
  private excelMtime = 0;

  constructor(private readonly configService: ConfigService) {}

  /* ──────────────────────────────────────────────
     Initialization
     ────────────────────────────────────────────── */

  async onModuleInit(): Promise<void> {
    const clientEmail = this.configService.get<string>('CLIENT_EMAIL');
    const privateKey = this.configService
      .get<string>('PRIVATE_KEY')
      ?.replace(/^"|"$/g, '') // เผื่อใส่เครื่องหมายคำพูดมาใน .env
      .replace(/\\n/g, '\n');
    // ใช้ Spreadsheet แยกของ Stroke ถ้ามี ไม่งั้นใช้ตัวเดียวกับระบบเดิม
    const spreadsheetId =
      this.configService.get<string>('STROKE_SPREADSHEET_ID') ??
      this.configService.get<string>('GOOGLE_SPREADSHEET_ID');

    // ── แบบที่ 1: Google Sheets (ตั้งค่าครบ) ──
    if (clientEmail && privateKey && spreadsheetId) {
      const auth = new google.auth.JWT({
        email: clientEmail,
        key: privateKey,
        scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'],
      });
      this.sheets = google.sheets({ version: 'v4', auth });
      this.spreadsheetId = spreadsheetId;
      this.source = 'google';
      this.logger.log(`แหล่งข้อมูล: Google Sheets (${spreadsheetId})`);
      return;
    }

    // ── แบบที่ 2: ไฟล์ Excel (EXCEL_FILE) ──
    const excelRel =
      this.configService.get<string>('EXCEL_FILE')?.trim() ||
      'data/source/stroke-2569.xlsx';
    // หาไฟล์หลายที่: โฟลเดอร์ที่รันคำสั่ง และโฟลเดอร์โปรเจกต์ (นับจากตำแหน่งไฟล์นี้)
    // จึงรันจากโฟลเดอร์ไหนก็เจอ รวมถึงบน Vercel
    const here = path.dirname(fileURLToPath(import.meta.url)); // .../src|dist/dashboard
    const candidates = [
      ...new Set([
        path.resolve(excelRel),
        path.resolve(here, '../..', excelRel), // dist/dashboard → root
        path.resolve(here, '../../..', excelRel), // dist/src/dashboard → root
      ]),
    ];
    const excelFile = candidates.find((p) => existsSync(p));
    if (excelFile) {
      this.excelFile = excelFile;
      this.source = 'excel';
      this.logger.log(`แหล่งข้อมูล: ไฟล์ Excel ${excelFile}`);
      return;
    }

    this.logger.error(
      `ไม่มีแหล่งข้อมูล: ตั้งค่า CLIENT_EMAIL + PRIVATE_KEY + GOOGLE_SPREADSHEET_ID (Google Sheets) ` +
        `หรือ EXCEL_FILE ให้ชี้ไฟล์ที่มีอยู่ (หาที่: ${candidates.join(' | ')})`,
    );
  }

  private async ensureInitialized(): Promise<void> {
    if (!this.source) await this.onModuleInit();
    if (!this.source) {
      throw new ServiceUnavailableException(
        'ไม่มีแหล่งข้อมูล: ตั้งค่า Google Sheets (CLIENT_EMAIL, PRIVATE_KEY, GOOGLE_SPREADSHEET_ID) หรือ EXCEL_FILE ใน .env',
      );
    }
  }

  /* ──────────────────────────────────────────────
     Cache Layer
     ────────────────────────────────────────────── */

  private async cached<T>(key: string, load: () => Promise<T>): Promise<T> {
    const hit = this.cache.get(key) as CacheEntry<T> | undefined;
    if (hit && Date.now() - hit.fetchedAt < CACHE_TTL_MS) {
      this.logger.debug(`Cache hit: "${key}"`);
      return hit.data;
    }
    this.logger.log(`Fetching (${this.source}): "${key}"`);
    const data = await load();
    this.cache.set(key, { data, fetchedAt: Date.now() });
    return data;
  }

  /** ชื่อชีตทั้งหมด — ชีตที่ชื่อมีปี (เช่น "2569") ถือเป็นชีตปีงบ */
  private async getSheetTitles(): Promise<string[]> {
    if (this.source === 'excel') return [...(await this.getExcelBook()).keys()];
    return this.cached('__titles__', async () => {
      const res = await this.sheets.spreadsheets.get({
        spreadsheetId: this.spreadsheetId,
        fields: 'sheets.properties.title',
      });
      const titles =
        res.data.sheets?.map((s) => s.properties?.title ?? '') ?? [];
      this.logger.log(`Sheet ทั้งหมด: ${JSON.stringify(titles)}`);
      return titles;
    });
  }

  private async getSheetData(sheetName: string): Promise<Cell[][]> {
    if (this.source === 'excel')
      return (await this.getExcelBook()).get(sheetName) ?? [];
    return this.cached(sheetName, async () => {
      const res = await this.sheets.spreadsheets.values.get({
        spreadsheetId: this.spreadsheetId,
        range: `'${sheetName.replace(/'/g, "''")}'`,
        valueRenderOption: 'UNFORMATTED_VALUE', // ได้ตัวเลขจริง และผลลัพธ์สูตรที่ Google คำนวณแล้ว
      });
      return (res.data.values as Cell[][]) ?? [];
    });
  }

  /* ──────────────────────────────────────────────
     Excel Source (อ่านใหม่อัตโนมัติเมื่อไฟล์ถูกแก้)
     ────────────────────────────────────────────── */

  private async getExcelBook(): Promise<Map<string, Cell[][]>> {
    const mtime = statSync(this.excelFile).mtimeMs;
    if (this.excelBook && mtime === this.excelMtime) return this.excelBook;

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(
      (await fs.readFile(this.excelFile)) as unknown as ArrayBuffer,
    );
    const book = new Map<string, Cell[][]>();
    wb.eachSheet((ws) => {
      const rows: Cell[][] = [];
      for (let r = 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        const arr: Cell[] = [];
        for (let c = 1; c <= row.cellCount; c++)
          arr.push(this.excelValue(ws, row.getCell(c)));
        rows.push(arr);
      }
      book.set(ws.name, rows);
    });
    this.excelBook = book;
    this.excelMtime = mtime;
    this.logger.log(`โหลดไฟล์ Excel: ${JSON.stringify([...book.keys()])}`);
    return book;
  }

  /** ค่าในเซลล์ Excel — สูตรที่ไม่มีผลลัพธ์บันทึกไว้จะคำนวณเอง (อ้างอิงเซลล์ + - * / เท่านั้น) */
  private excelValue(
    ws: ExcelJS.Worksheet,
    cell: ExcelJS.Cell,
    depth = 0,
  ): Cell {
    const v = cell.value as any;
    if (v == null) return null;
    if (v instanceof Date) return v.toISOString();
    if (typeof v !== 'object') return v;
    if ('richText' in v)
      return v.richText.map((t: { text: string }) => t.text).join('');
    if ('result' in v && v.result != null && typeof v.result !== 'object')
      return v.result;
    if (
      typeof v.formula === 'string' &&
      depth < 20 &&
      !v.formula.includes('!')
    ) {
      const expr = v.formula.replace(
        /\$?([A-Z]{1,3})\$?(\d+)/g,
        (_m: string, col: string, row: string) => {
          const n = Number(
            this.excelValue(ws, ws.getCell(`${col}${row}`), depth + 1),
          );
          return `(${Number.isFinite(n) ? n : 0})`;
        },
      );
      if (/^[\d+\-*/().\s]+$/.test(expr)) return evalArithmetic(expr);
    }
    if ('text' in v) return v.text;
    return null;
  }

  /** โหลดและแปลงทุกชีตปีงบ */
  private async getYearSheets(): Promise<YearSheet[]> {
    await this.ensureInitialized();
    const titles = await this.getSheetTitles();
    const years: YearSheet[] = [];
    for (const name of titles) {
      const rows = await this.getSheetData(name);
      const parsed = this.parseSheet(name, rows);
      if (parsed) years.push(parsed);
    }
    return years.sort((a, b) => a.fiscalYear - b.fiscalYear);
  }

  /* ──────────────────────────────────────────────
     Sheet Parser (อ่านโครงสร้างจากหัวตาราง)
     ────────────────────────────────────────────── */

  private parseSheet(sheetName: string, data: Cell[][]): YearSheet | null {
    const title = this.str(data[0]?.[0]);
    const yearMatch = sheetName.match(/(\d{4})/) ?? title.match(/(\d{4})/);
    if (!yearMatch) return null; // ไม่ใช่ชีตปีงบ
    const fiscalYear = this.toBE(Number(yearMatch[1]));
    const warnings: string[] = [];

    // ── หาแถวหัวตาราง: แถวแรกที่มีชื่อเดือน ≥ 3 คอลัมน์ ──
    let headerIdx = -1;
    const monthCols = new Map<number, number>(); // month → column index
    for (let r = 0; r < Math.min(data.length, 30) && headerIdx === -1; r++) {
      const found = new Map<number, number>();
      (data[r] ?? []).forEach((cell, c) => {
        const m = this.findMonth(cell);
        if (m && !found.has(m)) found.set(m, c);
      });
      if (found.size >= 3) {
        headerIdx = r;
        found.forEach((c, m) => monthCols.set(m, c));
      }
    }
    if (headerIdx === -1) return null;

    const header = (data[headerIdx] ?? []).map((h) => this.str(h));
    const colOf = (re: RegExp) => header.findIndex((h) => re.test(h));
    const codeCol =
      colOf(HEADER_PATTERNS.CODE) === -1 ? 0 : colOf(HEADER_PATTERNS.CODE);
    const nameCol =
      colOf(HEADER_PATTERNS.NAME) === -1
        ? codeCol + 1
        : colOf(HEADER_PATTERNS.NAME);
    const targetCol = colOf(HEADER_PATTERNS.TARGET);
    const totalCol = colOf(HEADER_PATTERNS.TOTAL);
    const hospital = header[nameCol]?.match(/(รพ.*)$/)?.[1].trim() ?? null;

    // ── แถวข้อมูล ──
    const rows: SheetRow[] = [];
    for (const raw of data.slice(headerIdx + 1)) {
      const code = this.toCode(raw?.[codeCol]);
      if (!code) continue;
      const values = new Map<number, number | null>();
      monthCols.forEach((c, m) => values.set(m, this.toNumber(raw[c])));
      rows.push({
        code,
        name: this.str(raw[nameCol]),
        target: targetCol === -1 ? null : this.parseTarget(raw[targetCol]),
        values,
        fileTotal: totalCol === -1 ? null : this.toNumber(raw[totalCol]),
      });
    }

    const months = FISCAL_MONTH_ORDER.filter((m) => monthCols.has(m));
    const indicators = this.buildIndicators(rows, months, fiscalYear, warnings);

    // ── ตรวจคอลัมน์ "รวม" ──
    const used = new Set(
      indicators.flatMap((i) => [i.numeratorCode, i.denominatorCode]),
    );
    for (const row of rows) {
      if (!used.has(row.code) || row.fileTotal == null) continue;
      const sum = this.sum(row, months);
      if (sum != null && Math.abs(sum - row.fileTotal) > 0.001)
        warnings.push(
          `ปี ${fiscalYear} แถว ${row.code}: ผลรวมรายเดือน (${sum}) ≠ คอลัมน์รวม (${row.fileTotal})`,
        );
    }

    return {
      sheetName,
      fiscalYear,
      title,
      hospital,
      months: [...months],
      rows,
      indicators,
      warnings,
    };
  }

  private buildIndicators(
    rows: SheetRow[],
    months: readonly number[],
    year: number,
    warnings: string[],
  ): IndicatorDef[] {
    const byCode = new Map(rows.map((r) => [r.code, r]));
    const totalRow = rows.find(
      (r) => r.code.includes('.') && /ทั้งหมด/.test(r.name),
    );

    return rows
      .filter((r) => !r.code.includes('.'))
      .map((top): IndicatorDef => {
        const hasChildren = rows.some((r) => r.code.startsWith(`${top.code}.`));
        const num = byCode.get(`${top.code}.1`);
        const den = byCode.get(`${top.code}.2`) ?? totalRow;
        const sheetPercent = new Map<number, number | null>();

        if (!hasChildren || !num || !den) {
          return {
            code: top.code,
            name: top.name,
            type: 'count',
            target: top.target,
            sheetPercent,
          };
        }

        months.forEach((m) =>
          sheetPercent.set(m, this.normalizePercent(top.values.get(m))),
        );

        // ตรวจว่าสูตรที่เดาได้ตรงกับร้อยละที่ชีตบันทึกไว้
        const mismatch = months.filter((m) => {
          const n = num.values.get(m),
            d = den.values.get(m),
            f = sheetPercent.get(m);
          return (
            n != null && d && f != null && Math.abs((n / d) * 100 - f) > 0.6
          );
        });
        if (mismatch.length)
          warnings.push(
            `ปี ${year} ตัวชี้วัด ${top.code}: แถว ${num.code}/${den.code} ไม่ตรงกับร้อยละในชีต เดือน ${mismatch.join(', ')}`,
          );

        return {
          code: top.code,
          name: top.name,
          type: 'percent',
          target: top.target,
          numeratorCode: num.code,
          denominatorCode: den.code,
          sheetPercent,
        };
      });
  }

  /* ──────────────────────────────────────────────
     Shared Helpers
     ────────────────────────────────────────────── */

  /** สร้าง fiscal context จาก DTO — ปีงบเป็น พ.ศ. เสมอ */
  private buildFiscalContext(dto: SearchDto): FiscalContext {
    const now = new Date();
    const currentFiscalYearCE =
      now.getMonth() + 1 >= 10 ? now.getFullYear() + 1 : now.getFullYear();
    return {
      fiscalYear: this.toBE(Number(dto.financialYear) || currentFiscalYearCE),
      targetMonth: dto.month ? Number(dto.month) : null,
    };
  }

  /** หาชีตตามปีงบ — ไม่ระบุปีและไม่มีชีตปีปัจจุบัน → ใช้ปีล่าสุดที่มีข้อมูล */
  private async resolve(
    dto: SearchDto,
  ): Promise<{ sheet: YearSheet; months: number[]; ctx: FiscalContext }> {
    const years = await this.getYearSheets();
    const ctx = this.buildFiscalContext(dto);

    let sheet = years.find((y) => y.fiscalYear === ctx.fiscalYear);
    // ไม่ระบุปี: ถ้าชีตปีปัจจุบันไม่มี หรือมีแต่ยังไม่กรอกจำนวนราย → ใช้ปีล่าสุดที่มีข้อมูล
    const sheetEmpty = sheet && !sheet.months.some((m) => this.hasData(sheet!, m));
    if ((!sheet || sheetEmpty) && !dto.financialYear) {
      sheet =
        [...years]
          .reverse()
          .find((y) => y.months.some((m) => this.hasData(y, m))) ??
        sheet ??
        years[years.length - 1];
      if (sheet) ctx.fiscalYear = sheet.fiscalYear;
    }
    if (!sheet) {
      throw new NotFoundException(
        `ไม่พบชีตปีงบประมาณ ${ctx.fiscalYear} (มี ${years.map((y) => y.fiscalYear).join(', ') || '-'})`,
      );
    }

    const months = sheet.months.filter((m) =>
      this.matchesMonth(m, ctx.targetMonth),
    );
    if (!months.length)
      throw new NotFoundException(
        `ชีต "${sheet.sheetName}" ไม่มีคอลัมน์เดือน ${ctx.targetMonth}`,
      );
    return { sheet, months, ctx };
  }

  /** ตรวจว่าเดือนตรงกับที่ต้องการหรือไม่ (null = ทุกเดือน) */
  private matchesMonth(month: number, targetMonth: number | null): boolean {
    return targetMonth === null || month === targetMonth;
  }

  /** เดือนนั้นมีข้อมูล = มีค่าตัวหารของตัวชี้วัดร้อยละอย่างน้อยหนึ่งตัว */
  private hasData(sheet: YearSheet, month: number): boolean {
    return sheet.indicators.some(
      (d) =>
        d.denominatorCode &&
        this.row(sheet, d.denominatorCode)?.values.get(month) != null,
    );
  }

  private row(sheet: YearSheet, code: string): SheetRow | undefined {
    return sheet.rows.find((r) => r.code === code);
  }

  private sum(
    row: SheetRow | undefined,
    months: readonly number[],
  ): number | null {
    if (!row) return null;
    const vals = months
      .map((m) => row.values.get(m))
      .filter((v): v is number => v != null);
    return vals.length ? vals.reduce((a, b) => a + b, 0) : null;
  }

  private evaluate(
    sheet: YearSheet,
    d: IndicatorDef,
    months: readonly number[],
  ): IndicatorValue {
    let numerator: number | null = null;
    let denominator: number | null = null;
    let value: number | null;

    if (d.type === 'percent') {
      numerator = this.sum(this.row(sheet, d.numeratorCode!), months);
      denominator = this.sum(this.row(sheet, d.denominatorCode!), months);
      value =
        numerator == null || !denominator
          ? null
          : this.round2((numerator / denominator) * 100);
    } else {
      value = this.sum(this.row(sheet, d.code), months);
    }

    return this.toIndicatorValue(d, numerator, denominator, value);
  }

  /** ประกอบผลตัวชี้วัด + สถานะเทียบเป้า */
  private toIndicatorValue(
    d: IndicatorDef,
    numerator: number | null,
    denominator: number | null,
    value: number | null,
  ): IndicatorValue {
    let status: IndicatorValue['status'];
    if (value == null) status = 'no-data';
    else if (!d.target) status = 'no-target';
    else status = this.compare(value, d.target) ? 'pass' : 'fail';

    return {
      code: d.code,
      name: d.name,
      type: d.type,
      unit: d.type === 'percent' ? '%' : 'ราย',
      target: d.target,
      numerator,
      denominator,
      value,
      gap:
        value != null && d.target ? this.round2(value - d.target.value) : null,
      status,
    };
  }

  private compare(v: number, t: Target): boolean {
    switch (t.operator) {
      case '>':
        return v > t.value;
      case '<':
        return v < t.value;
      case '<=':
        return v <= t.value;
      case '=':
        return v === t.value;
      default:
        return v >= t.value;
    }
  }

  private monthInfo(sheet: YearSheet, month: number) {
    const yearBE = month >= 10 ? sheet.fiscalYear - 1 : sheet.fiscalYear;
    return {
      month,
      label: THAI_MONTHS[month].short,
      fullLabel: THAI_MONTHS[month].full,
      yearBE,
      yearMonth: `${yearBE - BE_OFFSET}-${String(month).padStart(2, '0')}`,
    };
  }

  private yearInfo(sheet: YearSheet, ctx: FiscalContext) {
    return {
      fiscalYear: sheet.fiscalYear,
      fiscalYearCE: sheet.fiscalYear - BE_OFFSET,
      month: ctx.targetMonth,
      sheetName: sheet.sheetName,
      title: sheet.title,
      hospital: sheet.hospital,
    };
  }

  /** "≥70%" / ">= 70" / "100%" / 1 / 0.7 → Target */
  private parseTarget(v: Cell): Target | null {
    if (v == null || v === '') return null;
    const s = String(v).trim();
    const m = s.match(/(≥|>=|≤|<=|>|<|=)?\s*(-?[\d.]+)\s*(%)?/);
    if (!m) return null;
    let value = Number(m[2]);
    if (!Number.isFinite(value)) return null;
    if (!m[3] && Math.abs(value) <= 1) value *= 100; // 1 = 100%, 0.7 = 70%
    const opMap: Record<string, Target['operator']> = {
      '≥': '>=',
      '>=': '>=',
      '≤': '<=',
      '<=': '<=',
      '>': '>',
      '<': '<',
      '=': '=',
    };
    const operator = opMap[m[1] ?? ''] ?? '>=';
    const symbol = { '>=': '≥', '<=': '≤', '>': '>', '<': '<', '=': '=' }[
      operator
    ];
    return {
      operator,
      value: this.round2(value),
      label: `${symbol}${this.round2(value)}%`,
    };
  }

  /** ร้อยละในชีตอาจเป็น 0.3333 หรือ 33.33 → 0-100 */
  private normalizePercent(v: number | null | undefined): number | null {
    if (v == null) return null;
    return this.round2(Math.abs(v) <= 1 ? v * 100 : v);
  }

  private findMonth(cell: Cell): number | null {
    const n = this.str(cell).replace(/[.\s]/g, '');
    if (!n) return null;
    for (const [m, t] of Object.entries(THAI_MONTHS)) {
      if (t.short.replace(/\./g, '') === n || t.full === n) return Number(m);
    }
    return null;
  }

  /** ปี ค.ศ. → พ.ศ. (ถ้าเป็น พ.ศ. อยู่แล้วคืนค่าเดิม) */
  private toBE(year: number): number {
    return year < 2400 ? year + BE_OFFSET : year;
  }

  private toCode(v: Cell): string | null {
    if (typeof v === 'number') return String(v);
    const s = this.str(v);
    return /^\d+(\.\d+)*$/.test(s) ? s : null;
  }

  /** Parse ตัวเลข (รองรับ comma และ %) — ว่าง = null */
  private toNumber(raw: Cell): number | null {
    if (raw == null || raw === '') return null;
    if (typeof raw === 'number') return raw;
    const val = parseFloat(String(raw).replace(/[,%\s]/g, ''));
    return isNaN(val) ? null : val;
  }

  private str(v: Cell): string {
    return v == null ? '' : String(v).trim();
  }

  private round2(n: number): number {
    return Math.round(n * 100) / 100;
  }

  /* ──────────────────────────────────────────────
     API Methods
     ────────────────────────────────────────────── */

  /** ปีงบประมาณที่มีในชีต พร้อมเดือนที่มีข้อมูล */
  async findFiscalYears() {
    const years = await this.getYearSheets();
    return years.map((y) => ({
      fiscalYear: y.fiscalYear,
      fiscalYearCE: y.fiscalYear - BE_OFFSET,
      sheetName: y.sheetName,
      title: y.title,
      monthsWithData: y.months.filter((m) => this.hasData(y, m)),
      indicators: y.indicators.map((i) => ({
        code: i.code,
        name: i.name,
        type: i.type,
      })),
      warnings: y.warnings,
    }));
  }

  /**
   * ภาพรวมทั้งหมด สำหรับการ์ดด้านบน — ไม่มีเงื่อนไข (ไม่กรองปีงบ / เดือน)
   * รวมทุกชีตปีงบที่มีข้อมูล: ตัวตั้ง/ตัวหารรวมกันก่อนแล้วค่อยคิดร้อยละ
   */
  async findOverview() {
    const years = await this.getYearSheets();
    const withData = years.filter((y) => y.months.some((m) => this.hasData(y, m)));

    // รวมตัวชี้วัดตามรหัส (ใช้ชื่อ/เป้าจากปีล่าสุด)
    const acc = new Map<
      string,
      { def: IndicatorDef; num: number | null; den: number | null; val: number | null }
    >();
    const add = (a: number | null, b: number | null) =>
      a == null ? b : b == null ? a : a + b;

    for (const y of withData) {
      for (const d of y.indicators) {
        const e = this.evaluate(y, d, y.months);
        const cur = acc.get(d.code);
        acc.set(d.code, {
          def: d,
          num: add(cur?.num ?? null, e.numerator),
          den: add(cur?.den ?? null, e.denominator),
          val: d.type === 'count' ? add(cur?.val ?? null, e.value) : null,
        });
      }
    }

    const indicators = [...acc.values()].map(({ def, num, den, val }) =>
      this.toIndicatorValue(
        def,
        num,
        den,
        def.type === 'percent'
          ? num == null || !den
            ? null
            : this.round2((num / den) * 100)
          : val,
      ),
    );

    return {
      fiscalYears: withData.map((y) => y.fiscalYear),
      monthsWithData: withData.reduce(
        (n, y) => n + y.months.filter((m) => this.hasData(y, m)).length,
        0,
      ),
      totalMonths: withData.reduce((n, y) => n + y.months.length, 0),
      indicators,
    };
  }

  /** KPI cards: ตัวชี้วัดทุกตัว รวมตามปีงบ / เดือนที่เลือก */
  async findSummary(dto: SearchDto) {
    const { sheet, months, ctx } = await this.resolve(dto);
    return {
      ...this.yearInfo(sheet, ctx),
      monthsWithData: months.filter((m) => this.hasData(sheet, m)).length,
      indicators: sheet.indicators.map((d) => this.evaluate(sheet, d, months)),
    };
  }

  /** ค่าตัวชี้วัดรายเดือน เรียงตามปีงบ (ต.ค. → ก.ย.) */
  async findMonthlyIndicator(dto: SearchDto) {
    const { sheet, months, ctx } = await this.resolve(dto);
    return {
      ...this.yearInfo(sheet, ctx),
      indicators: sheet.indicators.map((d) => ({
        code: d.code,
        name: d.name,
        type: d.type,
        target: d.target,
      })),
      months: months.map((m) => ({
        ...this.monthInfo(sheet, m),
        hasData: this.hasData(sheet, m),
        values: Object.fromEntries(
          sheet.indicators.map((d) => [
            d.code,
            this.evaluate(sheet, d, [m]).value,
          ]),
        ),
      })),
    };
  }

  /** จำนวนรายรายเดือนของทุกแถวในชีต */
  async findMonthlyCount(dto: SearchDto) {
    const { sheet, months, ctx } = await this.resolve(dto);
    const countRows = sheet.rows.filter(
      (r) =>
        r.code.includes('.') ||
        sheet.indicators.some((i) => i.code === r.code && i.type === 'count'),
    );
    return {
      ...this.yearInfo(sheet, ctx),
      rows: countRows.map((r) => ({
        code: r.code,
        name: r.name,
        total: this.sum(r, months),
        months: months.map((m) => ({
          month: m,
          label: THAI_MONTHS[m].short,
          value: r.values.get(m) ?? null,
        })),
      })),
    };
  }

  /** ตัวชี้วัดรายตัว: ค่ารวม + รายเดือน + ค่าร้อยละที่ชีตบันทึกไว้ (ไว้เทียบ) */
  async findIndicator(code: string, dto: SearchDto) {
    const { sheet, months, ctx } = await this.resolve(dto);
    const d = sheet.indicators.find((i) => i.code === code);
    if (!d)
      throw new NotFoundException(
        `ไม่พบตัวชี้วัด ${code} (มี ${sheet.indicators.map((i) => i.code).join(', ')})`,
      );

    return {
      ...this.yearInfo(sheet, ctx),
      ...this.evaluate(sheet, d, months),
      formula:
        d.type === 'percent'
          ? `แถว ${d.numeratorCode} / แถว ${d.denominatorCode} × 100`
          : `ผลรวมแถว ${d.code}`,
      numeratorName: d.numeratorCode
        ? this.row(sheet, d.numeratorCode)?.name
        : undefined,
      denominatorName: d.denominatorCode
        ? this.row(sheet, d.denominatorCode)?.name
        : undefined,
      months: months.map((m) => ({
        ...this.monthInfo(sheet, m),
        ...this.evaluate(sheet, d, [m]),
        sheetValue: d.sheetPercent.get(m) ?? null,
      })),
    };
  }
}