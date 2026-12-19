import {
  colLetterToIndex,
  coordToAddress,
  findMergeContaining,
  isCoordInRange,
  isMergeOrigin,
  iterateRangeCoords,
  normalizeRange,
  parseRangeAddress,
  rangeToAddress,
  rangesOverlap,
  vbaColorToCss,
} from '../spreadsheet/addressing';
import { recalculateSheets } from '../spreadsheet/formulaEngine';
import {
  CellData,
  CellRange,
  CellStyle,
  ExecutionLogEntry,
  ExecutionResult,
  HorizontalAlign,
  SheetData,
  VbaModule,
  VerticalAlign,
} from '../types/workbook';
import { tokenizeVbaLine, VbaToken } from './lexer';
import { lintVbaCode } from './linter';

interface RangeRef {
  kind: 'range';
  sheetName: string;
  range: CellRange;
}

interface SheetRef {
  kind: 'sheet';
  sheetName: string;
}

interface SubProxy {
  kind: 'proxy';
  target: RangeRef;
  subName: 'interior' | 'font' | 'borders';
}

interface ErrRef {
  kind: 'err';
}

interface ModuleRef {
  kind: 'module';
  moduleKey: string;
  displayName: string;
}

interface VarSlot {
  value: VbaValue;
  isConst: boolean;
  visibility: 'public' | 'private';
  displayName: string;
}

type VbaValue =
  | string
  | number
  | boolean
  | null
  | undefined
  | RangeRef
  | SheetRef
  | SubProxy
  | ErrRef
  | ModuleRef
  | VbaValue[];

interface ProcedureDef {
  name: string;
  displayName: string;
  kind: 'sub' | 'function';
  visibility: 'public' | 'private';
  moduleKey: string;
  moduleName: string;
  moduleDisplayName: string;
  lines: ExecLine[];
  params: string[];
  startLine: number; // index in lines[]
  endLine: number;
  headerLineNum: number; // 1-based inclusive
  endLineNum: number; // 1-based inclusive
}

interface ParsedModule {
  key: string;
  name: string; // e.g. Module1.bas
  displayName: string; // e.g. Module1
  lines: ExecLine[];
  procedures: Map<string, ProcedureDef>;
  subList: ProcedureDef[];
  moduleVars: Map<string, VarSlot>;
}

export interface VbaSubRange {
  name: string;
  displayName: string;
  startLineNum: number; // 1-based inclusive (Sub ... line)
  endLineNum: number; // 1-based inclusive (End Sub line)
}

class VbaRuntimeError extends Error {
  constructor(
    message: string,
    public line: number,
    public errNumber?: number,
    public source?: string,
    public moduleKey?: string,
    public moduleName?: string
  ) {
    super(message);
  }
}

class ExitSignal {
  constructor(public kind: 'sub' | 'function' | 'for' | 'do') {}
}

class ErrorGoToSignal {
  constructor(public label: string) {}
}

class ResumeSignal {
  constructor(
    public mode: 'current' | 'next' | 'label',
    public label?: string,
    public lineNum = 1
  ) {}
}

interface ProcErrorState {
  mode: 'default' | 'resume_next' | 'goto';
  label?: string;
  inHandler: boolean;
  lastErrorLineIdx: number;
  lastErrorNextIdx: number;
}

interface ExecLine {
  lineNum: number;
  tokens: VbaToken[];
}

export interface RunMacroInput {
  code: string;
  sheets: SheetData[];
  activeSheetId: string;
  selectedRange: CellRange;
  cursorLine?: number;
  modules?: VbaModule[];
  activeModuleId?: string;
}

export interface RunMacroOutput {
  sheets: SheetData[];
  activeSheetId: string;
  selectedRange: CellRange;
  result: ExecutionResult;
}

const MAX_STEPS = 50000;

function normalizeModuleKey(name: string): string {
  return name.trim().replace(/\.(bas|cls|frm)$/i, '').toLowerCase();
}

function getModuleDisplayName(name: string): string {
  return name.trim().replace(/\.(bas|cls|frm)$/i, '') || 'Module1';
}

function parseDeclVarEntries(
  tokens: VbaToken[]
): Array<{ name: string; displayName: string; initTokens: VbaToken[] | null }> {
  // Strip leading Dim / Public / Private / Global / Const
  let startIdx = 1;
  if (
    tokens[0] &&
    ['public', 'private', 'global'].includes(tokens[0].value.toLowerCase()) &&
    tokens[1]?.value.toLowerCase() === 'const'
  ) {
    startIdx = 2;
  }

  const entries: Array<{ name: string; displayName: string; initTokens: VbaToken[] | null }> = [];
  let segStart = startIdx;
  let depth = 0;

  for (let i = startIdx; i <= tokens.length; i++) {
    const isEnd = i === tokens.length;
    if (!isEnd) {
      if (tokens[i].value === '(') depth++;
      else if (tokens[i].value === ')') depth--;
    }
    if (isEnd || (tokens[i].value === ',' && depth === 0)) {
      const slice = tokens.slice(segStart, i);
      if (slice.length > 0 && slice[0].value !== '.') {
        const varTok = slice[0];
        const eqIdx = findTopLevelToken(slice, '=');
        entries.push({
          name: varTok.value.toLowerCase(),
          displayName: varTok.value,
          initTokens: eqIdx !== -1 ? slice.slice(eqIdx + 1) : null,
        });
      }
      segStart = i + 1;
    }
  }
  return entries;
}

export function extractSubProcedures(code: string): VbaSubRange[] {
  const rawLines = code.split('\n');
  const subs: VbaSubRange[] = [];
  let activeSub: VbaSubRange | null = null;
  let insideFunc = false;

  for (let i = 0; i < rawLines.length; i++) {
    const lineNum = i + 1;
    const tokens = tokenizeVbaLine(rawLines[i], lineNum).filter(
      (t) => t.type !== 'whitespace' && t.type !== 'comment'
    );
    if (tokens.length === 0) continue;

    const w0 = tokens[0].value.toLowerCase();
    const w1 = tokens[1]?.value.toLowerCase() ?? '';
    const isDecl =
      w0 === 'sub' ||
      w0 === 'function' ||
      ((w0 === 'public' || w0 === 'private') && (w1 === 'sub' || w1 === 'function'));

    if (isDecl) {
      const idx = w0 === 'public' || w0 === 'private' ? 1 : 0;
      const kind = tokens[idx].value.toLowerCase();
      const nameTok = tokens[idx + 1];
      if (activeSub) {
        activeSub.endLineNum = Math.max(activeSub.startLineNum, lineNum - 1);
        subs.push(activeSub);
        activeSub = null;
      }
      if (kind === 'sub' && nameTok) {
        insideFunc = false;
        activeSub = {
          name: nameTok.value.toLowerCase(),
          displayName: nameTok.value,
          startLineNum: lineNum,
          endLineNum: rawLines.length,
        };
      } else if (kind === 'function') {
        insideFunc = true;
      }
      continue;
    }

    if (w0 === 'end' && w1 === 'sub' && activeSub) {
      activeSub.endLineNum = lineNum;
      subs.push(activeSub);
      activeSub = null;
      continue;
    }

    if (w0 === 'end' && w1 === 'function' && insideFunc) {
      insideFunc = false;
    }
  }

  if (activeSub) {
    subs.push(activeSub);
  }

  return subs;
}

export function executeVbaMacro(input: RunMacroInput): RunMacroOutput {
  const startTime = performance.now();

  // Deep clone sheets so failed runs don't corrupt state unless desired; actually VBA commits until error,
  // but cloning cleanly prevents React mutation bugs
  let sheets: SheetData[] = input.sheets.map((s) => ({
    ...s,
    colWidths: { ...s.colWidths },
    merges: (s.merges ?? []).map((m) => ({
      start: { ...m.start },
      end: { ...m.end },
    })),
    cells: Object.fromEntries(
      Object.entries(s.cells).map(([k, v]) => [
        k,
        { ...v, style: v.style ? { ...v.style } : undefined },
      ])
    ),
  }));

  let activeSheetId = input.activeSheetId;
  let selectedRange: CellRange = {
    start: { ...input.selectedRange.start },
    end: { ...input.selectedRange.end },
  };

  // 1. Run static linter first
  const diagnostics = lintVbaCode(input.code);
  const firstError = diagnostics.find((d) => d.severity === 'error');
  if (firstError) {
    return {
      sheets: input.sheets,
      activeSheetId: input.activeSheetId,
      selectedRange: input.selectedRange,
      result: {
        status: 'error',
        headline: `Syntax error on line ${firstError.line}`,
        detail: firstError.message,
        durationMs: Math.round(performance.now() - startTime),
        logs: [
          {
            id: `err-${Date.now()}`,
            type: 'error',
            line: firstError.line,
            message: `Line ${firstError.line}: ${firstError.message}`,
          },
        ],
        changedCellsCount: 0,
        errorLine: firstError.line,
      },
    };
  }

  // 2. Parse all modules (active module + sibling .bas modules for cross-module calls & globals)
  const sourceModules: Array<{ id: string; name: string; code: string; isActive: boolean }> =
    input.modules && input.modules.length > 0
      ? input.modules.map((m) => {
          const isActive = input.activeModuleId
            ? m.id === input.activeModuleId
            : m.id === input.modules![0].id;
          return {
            id: m.id,
            name: m.name,
            code: isActive ? input.code : m.code,
            isActive,
          };
        })
      : [{ id: 'mod-1', name: 'Module1.bas', code: input.code, isActive: true }];

  const modulesByKey = new Map<string, ParsedModule>();
  const publicVars = new Map<string, VarSlot>();
  const pendingConstInits: Array<{
    mod: ParsedModule;
    slot: VarSlot;
    initTokens: VbaToken[];
    lineNum: number;
  }> = [];

  for (const src of sourceModules) {
    const rawLines = src.code.split('\n');
    const modLines: ExecLine[] = rawLines.map((raw, idx) => ({
      lineNum: idx + 1,
      tokens: tokenizeVbaLine(raw, idx + 1).filter(
        (t) => t.type !== 'whitespace' && t.type !== 'comment'
      ),
    }));

    const modKey = normalizeModuleKey(src.name);
    const modDisplayName = getModuleDisplayName(src.name);
    const mod: ParsedModule = {
      key: modKey,
      name: src.name,
      displayName: modDisplayName,
      lines: modLines,
      procedures: new Map(),
      subList: [],
      moduleVars: new Map(),
    };

    let currentProc: ProcedureDef | null = null;

    for (let i = 0; i < modLines.length; i++) {
      const toks = modLines[i].tokens;
      if (toks.length === 0) continue;
      const w0 = toks[0].value.toLowerCase();
      const w1 = toks[1]?.value.toLowerCase() ?? '';

      const isDecl =
        w0 === 'sub' ||
        w0 === 'function' ||
        ((w0 === 'public' || w0 === 'private') && (w1 === 'sub' || w1 === 'function'));

      if (isDecl) {
        const visibility: 'public' | 'private' = w0 === 'private' ? 'private' : 'public';
        const idx = w0 === 'public' || w0 === 'private' ? 1 : 0;
        const kind = toks[idx].value.toLowerCase() as 'sub' | 'function';
        const nameTok = toks[idx + 1];
        if (!nameTok) {
          if (src.isActive) {
            return makeErrorResult(input, startTime, modLines[i].lineNum, `Expected procedure name after ${kind}.`);
          }
          continue;
        }
        const params: string[] = [];
        const openIdx = toks.findIndex((t) => t.value === '(');
        const closeIdx = toks.findIndex((t) => t.value === ')');
        if (openIdx !== -1 && closeIdx > openIdx + 1) {
          let p = openIdx + 1;
          while (p < closeIdx) {
            const val = toks[p].value.toLowerCase();
            if (val === 'byval' || val === 'byref') {
              p++;
              continue;
            }
            if (toks[p].type === 'ident' || toks[p].type === 'keyword') {
              params.push(toks[p].value.toLowerCase());
              while (p < closeIdx && toks[p].value !== ',') p++;
            }
            p++;
          }
        }
        currentProc = {
          name: nameTok.value.toLowerCase(),
          displayName: nameTok.value,
          kind,
          visibility,
          moduleKey: modKey,
          moduleName: src.name,
          moduleDisplayName: modDisplayName,
          lines: modLines,
          params,
          startLine: i + 1,
          endLine: modLines.length - 1,
          headerLineNum: modLines[i].lineNum,
          endLineNum: modLines[modLines.length - 1]?.lineNum ?? modLines[i].lineNum,
        };
        if (kind === 'sub') {
          mod.subList.push(currentProc);
        }
        mod.procedures.set(currentProc.name, currentProc);
        continue;
      }

      if (currentProc && w0 === 'end' && (w1 === 'sub' || w1 === 'function')) {
        currentProc.endLine = i - 1;
        currentProc.endLineNum = modLines[i].lineNum;
        currentProc = null;
        continue;
      }

      // Module-level variable & constant declarations (outside Sub / Function)
      if (!currentProc) {
        const isConst =
          w0 === 'const' ||
          ((w0 === 'public' || w0 === 'private' || w0 === 'global') && w1 === 'const');
        const isVarDecl =
          isConst || w0 === 'public' || w0 === 'global' || w0 === 'private' || w0 === 'dim';
        if (isVarDecl) {
          const visibility: 'public' | 'private' =
            w0 === 'public' || w0 === 'global' ? 'public' : 'private';
          const entries = parseDeclVarEntries(toks);
          for (const entry of entries) {
            const slot: VarSlot = {
              value: null,
              isConst,
              visibility,
              displayName: entry.displayName,
            };
            mod.moduleVars.set(entry.name, slot);
            if (visibility === 'public' && !publicVars.has(entry.name)) {
              publicVars.set(entry.name, slot);
            }
            if (entry.initTokens && entry.initTokens.length > 0) {
              pendingConstInits.push({
                mod,
                slot,
                initTokens: entry.initTokens,
                lineNum: modLines[i].lineNum,
              });
            }
          }
        }
      }
    }

    modulesByKey.set(modKey, mod);
  }

  const activeMod =
    sourceModules
      .filter((s) => s.isActive)
      .map((s) => modulesByKey.get(normalizeModuleKey(s.name)))[0] ??
    modulesByKey.values().next().value!;

  const subList = activeMod.subList;

  if (subList.length === 0) {
    return makeErrorResult(
      input,
      startTime,
      1,
      'No runnable Sub procedure found. Wrap your code in Sub MyMacro() ... End Sub.'
    );
  }

  let targetSub: ProcedureDef;
  if (subList.length === 1) {
    targetSub = subList[0];
  } else {
    const cursorLine = input.cursorLine;
    const matched =
      cursorLine !== undefined
        ? subList.find((s) => cursorLine >= s.headerLineNum && cursorLine <= s.endLineNum)
        : undefined;

    if (!matched) {
      return {
        sheets: input.sheets,
        activeSheetId: input.activeSheetId,
        selectedRange: input.selectedRange,
        result: {
          status: 'warning',
          headline: '請將游標放在要執行的 Sub 裡',
          detail: `此模組共有 ${subList.length} 個 Sub（${subList.map((s) => s.displayName).join('、')}），請先將游標停在其中一個 Sub ... End Sub 區塊內再按下啟動。`,
          durationMs: 0,
          logs: [],
          changedCellsCount: 0,
        },
      };
    }
    targetSub = matched;
  }

  const logs: ExecutionLogEntry[] = [];
  const changedCells = new Set<string>();
  let stepCount = 0;
  let currentModuleKey = activeMod.key;

  const resolveProcedure = (name: string, callerModKey: string): ProcedureDef | null => {
    const lower = name.toLowerCase();
    const localMod = modulesByKey.get(callerModKey);
    const localHit = localMod?.procedures.get(lower);
    if (localHit) return localHit;

    let privateMatch: ProcedureDef | null = null;
    for (const mod of modulesByKey.values()) {
      if (mod.key === callerModKey) continue;
      const found = mod.procedures.get(lower);
      if (found) {
        if (found.visibility === 'public') return found;
        privateMatch = found;
      }
    }
    if (privateMatch) {
      throw new VbaRuntimeError(
        `Cannot call Private ${privateMatch.kind === 'sub' ? 'Sub' : 'Function'} "${privateMatch.displayName}" in ${privateMatch.moduleDisplayName}.`,
        1
      );
    }
    return null;
  };

  const resolveVarSlot = (name: string, modKey: string): VarSlot | null => {
    const mod = modulesByKey.get(modKey);
    const localModSlot = mod?.moduleVars.get(name);
    if (localModSlot) return localModSlot;
    return publicVars.get(name) ?? null;
  };

  const readVar = (name: string, env: Map<string, VbaValue>): VbaValue => {
    if (env.has(name)) return env.get(name);
    const slot = resolveVarSlot(name, currentModuleKey);
    if (slot) return slot.value;
    return null;
  };

  const writeVar = (
    name: string,
    val: VbaValue,
    env: Map<string, VbaValue>,
    lineNum: number
  ) => {
    if (env.has(name)) {
      env.set(name, val);
      return;
    }
    const slot = resolveVarSlot(name, currentModuleKey);
    if (slot) {
      if (slot.isConst) {
        throw new VbaRuntimeError(`Assignment to constant "${slot.displayName}" not permitted.`, lineNum);
      }
      slot.value = val;
      return;
    }
    env.set(name, val);
  };

  const errState = {
    number: 0,
    description: '',
    source: 'VBAProject',
  };

  const clearErr = () => {
    errState.number = 0;
    errState.description = '';
    errState.source = 'VBAProject';
  };

  const mapRuntimeErrorNumber = (msg: string): number => {
    const lower = msg.toLowerCase();
    if (lower.includes('division by zero')) return 11;
    if (lower.includes('subscript out of range')) return 9;
    if (lower.includes('type mismatch')) return 13;
    if (lower.includes('object required')) return 424;
    if (lower.includes('resume without error')) return 20;
    if (lower.includes('label not defined') || lower.includes('is not defined')) return 35;
    return 1004;
  };

  const setErr = (err: VbaRuntimeError, fallbackSource: string) => {
    errState.number = err.errNumber ?? mapRuntimeErrorNumber(err.message);
    errState.description = err.message;
    errState.source = err.source ?? fallbackSource;
  };

  const getActiveSheet = (): SheetData => {
    return sheets.find((s) => s.id === activeSheetId) ?? sheets[0];
  };

  const getSheetByNameOrIndex = (arg: VbaValue, lineNum: number): SheetData => {
    if (typeof arg === 'number') {
      const idx = Math.floor(arg) - 1;
      if (idx < 0 || idx >= sheets.length) {
        throw new VbaRuntimeError(`Subscript out of range: Sheets(${arg}) does not exist.`, lineNum);
      }
      return sheets[idx];
    }
    const name = String(arg ?? '').trim();
    const found = sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
    if (!found) {
      throw new VbaRuntimeError(`Subscript out of range: Sheet "${name}" not found.`, lineNum);
    }
    return found;
  };

  const ensureSheetSize = (sheet: SheetData, row: number, col: number) => {
    if (row > sheet.rows) sheet.rows = Math.min(200, row);
    if (col > sheet.cols) sheet.cols = Math.min(52, col);
  };

  const readCell = (sheetName: string, row: number, col: number): CellData | undefined => {
    const sheet = sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
    if (!sheet) return undefined;
    const addr = coordToAddress({ row, col });
    return sheet.cells[addr];
  };

  const writeCell = (
    sheetName: string,
    row: number,
    col: number,
    updater: (prev: CellData) => CellData
  ) => {
    const sheet = sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
    if (!sheet) return;
    ensureSheetSize(sheet, row, col);
    const addr = coordToAddress({ row, col });
    const prev: CellData = sheet.cells[addr] ?? { value: null };
    sheet.cells[addr] = updater({
      ...prev,
      style: prev.style ? { ...prev.style } : undefined,
    });
    changedCells.add(`${sheet.name}!${addr}`);
  };

  const resolveRangeValue = (ref: RangeRef): VbaValue => {
    const cell = readCell(ref.sheetName, ref.range.start.row, ref.range.start.col);
    return cell?.value ?? null;
  };

  const coercePrimitive = (val: VbaValue): string | number | boolean | null => {
    if (val && typeof val === 'object' && !Array.isArray(val) && val.kind === 'range') {
      const cell = readCell(val.sheetName, val.range.start.row, val.range.start.col);
      return cell?.value ?? null;
    }
    if (val === undefined) return null;
    if (Array.isArray(val) || (val && typeof val === 'object')) return String(val);
    return val;
  };

  const toNumber = (val: VbaValue): number => {
    const prim = coercePrimitive(val);
    if (typeof prim === 'number') return prim;
    if (typeof prim === 'boolean') return prim ? 1 : 0;
    if (typeof prim === 'string') {
      const cleaned = prim.replace(/[$,]/g, '').trim();
      if (!cleaned) return 0;
      const n = Number(cleaned);
      return Number.isFinite(n) ? n : 0;
    }
    return 0;
  };

  const toStr = (val: VbaValue): string => {
    const prim = coercePrimitive(val);
    if (prim === null || prim === undefined) return '';
    return String(prim);
  };

  const toBool = (val: VbaValue): boolean => {
    const prim = coercePrimitive(val);
    return Boolean(prim);
  };

  const getProperty = (
    target: VbaValue,
    prop: string,
    args: VbaValue[] | null,
    lineNum: number
  ): VbaValue => {
    const p = prop.toLowerCase();

    // Debug.Print is handled as statement; WorksheetFunction
    if (target && typeof target === 'object' && !Array.isArray(target)) {
      if (target.kind === 'err') {
        if (p === 'number') return errState.number;
        if (p === 'description') return errState.description;
        if (p === 'source') return errState.source;
        if (p === 'clear') {
          clearErr();
          return null;
        }
        if (p === 'raise') {
          const raiseNum = Math.trunc(toNumber(args?.[0] ?? 1004));
          const raiseSrc =
            args?.[1] !== undefined && args?.[1] !== null && toStr(args[1]) !== ''
              ? toStr(args[1])
              : 'VBAProject';
          const raiseDesc =
            args?.[2] !== undefined && args?.[2] !== null && toStr(args[2]) !== ''
              ? toStr(args[2])
              : `Run-time error '${raiseNum}'`;
          throw new VbaRuntimeError(raiseDesc, lineNum, raiseNum, raiseSrc);
        }
      }

      if (target.kind === 'module') {
        const mod = modulesByKey.get(target.moduleKey);
        if (!mod) {
          throw new VbaRuntimeError(`Module "${target.displayName}" not found.`, lineNum);
        }
        const proc = mod.procedures.get(p);
        if (proc) {
          if (proc.visibility === 'private' && proc.moduleKey !== currentModuleKey) {
            throw new VbaRuntimeError(
              `Cannot call Private ${proc.kind === 'sub' ? 'Sub' : 'Function'} "${proc.displayName}" in ${mod.displayName}.`,
              lineNum
            );
          }
          return runProcedure(proc, args ?? []);
        }
        const slot = mod.moduleVars.get(p);
        if (slot) {
          if (slot.visibility === 'private' && mod.key !== currentModuleKey) {
            throw new VbaRuntimeError(
              `Variable "${slot.displayName}" is Private in ${mod.displayName}.`,
              lineNum
            );
          }
          return slot.value;
        }
        throw new VbaRuntimeError(
          `Member "${prop}" not found in module "${mod.displayName}".`,
          lineNum
        );
      }

      if (target.kind === 'sheet') {
        const sheet = getSheetByNameOrIndex(target.sheetName, lineNum);
        if (p === 'range') {
          return buildRangeFromArgs(sheet.name, args ?? [], lineNum);
        }
        if (p === 'cells') {
          return buildCellsFromArgs(sheet, args ?? [], lineNum);
        }
        if (p === 'rows') {
          const r = args && args.length > 0 ? Math.max(1, Math.floor(toNumber(args[0]))) : 1;
          return {
            kind: 'range',
            sheetName: sheet.name,
            range: { start: { row: r, col: 1 }, end: { row: r, col: sheet.cols } },
          };
        }
        if (p === 'columns') {
          const c = args && args.length > 0 ? resolveColArg(args[0], lineNum) : 1;
          return {
            kind: 'range',
            sheetName: sheet.name,
            range: { start: { row: 1, col: c }, end: { row: sheet.rows, col: c } },
          };
        }
        if (p === 'name') return sheet.name;
        if (p === 'activate' || p === 'select') {
          activeSheetId = sheet.id;
          return null;
        }
      }

      if (target.kind === 'range') {
        if (p === 'value' || p === 'value2' || p === 'text') {
          return resolveRangeValue(target);
        }
        if (p === 'formula') {
          const cell = readCell(target.sheetName, target.range.start.row, target.range.start.col);
          return cell?.formula ?? cell?.value ?? '';
        }
        if (p === 'numberformat') {
          const cell = readCell(target.sheetName, target.range.start.row, target.range.start.col);
          return cell?.style?.numberFormat ?? 'General';
        }
        if (p === 'interior') return { kind: 'proxy', target, subName: 'interior' };
        if (p === 'font') return { kind: 'proxy', target, subName: 'font' };
        if (p === 'borders') return { kind: 'proxy', target, subName: 'borders' };
        if (p === 'row') return target.range.start.row;
        if (p === 'column') return target.range.start.col;
        if (p === 'address') return rangeToAddress(target.range);
        if (p === 'count') {
          const norm = normalizeRange(target.range);
          return (norm.end.row - norm.start.row + 1) * (norm.end.col - norm.start.col + 1);
        }
        if (p === 'offset') {
          const rOff = Math.trunc(toNumber(args?.[0] ?? 0));
          const cOff = Math.trunc(toNumber(args?.[1] ?? 0));
          const nr: CellRange = {
            start: {
              row: Math.max(1, target.range.start.row + rOff),
              col: Math.max(1, target.range.start.col + cOff),
            },
            end: {
              row: Math.max(1, target.range.end.row + rOff),
              col: Math.max(1, target.range.end.col + cOff),
            },
          };
          return { kind: 'range', sheetName: target.sheetName, range: nr };
        }
        if (p === 'resize') {
          const rSize = Math.max(1, Math.trunc(toNumber(args?.[0] ?? 1)));
          const cSize = Math.max(1, Math.trunc(toNumber(args?.[1] ?? 1)));
          return {
            kind: 'range',
            sheetName: target.sheetName,
            range: {
              start: { ...target.range.start },
              end: {
                row: target.range.start.row + rSize - 1,
                col: target.range.start.col + cSize - 1,
              },
            },
          };
        }
        if (p === 'cells') {
          const r = Math.max(1, Math.trunc(toNumber(args?.[0] ?? 1)));
          const c = Math.max(1, Math.trunc(toNumber(args?.[1] ?? 1)));
          const absRow = target.range.start.row + r - 1;
          const absCol = target.range.start.col + c - 1;
          return {
            kind: 'range',
            sheetName: target.sheetName,
            range: { start: { row: absRow, col: absCol }, end: { row: absRow, col: absCol } },
          };
        }
        if (p === 'end') {
          const dir = String(args?.[0] ?? 'xldown').toLowerCase();
          const sheet = getSheetByNameOrIndex(target.sheetName, lineNum);
          let r = target.range.start.row;
          let c = target.range.start.col;
          const hasVal = (rr: number, cc: number) => {
            const cell = sheet.cells[coordToAddress({ row: rr, col: cc })];
            return cell !== undefined && cell.value !== null && cell.value !== '';
          };
          if (dir === 'xlup' || dir === '-4162') {
            let scan = Math.min(r, sheet.rows);
            while (scan > 1 && !hasVal(scan, c)) scan--;
            r = scan;
          } else if (dir === 'xldown' || dir === '-4121') {
            let scan = r;
            while (scan < sheet.rows && hasVal(scan + 1, c)) scan++;
            r = scan;
          } else if (dir === 'xltoleft' || dir === '-4159') {
            let scan = Math.min(c, sheet.cols);
            while (scan > 1 && !hasVal(r, scan)) scan--;
            c = scan;
          } else if (dir === 'xltoright' || dir === '-4161') {
            let scan = c;
            while (scan < sheet.cols && hasVal(r, scan + 1)) scan++;
            c = scan;
          }
          return {
            kind: 'range',
            sheetName: target.sheetName,
            range: { start: { row: r, col: c }, end: { row: r, col: c } },
          };
        }
        if (p === 'merge') {
          const across = Boolean(coercePrimitive(args?.[0]));
          mergeRange(target, across);
          return null;
        }
        if (p === 'unmerge') {
          unmergeRange(target);
          return null;
        }
        if (p === 'mergecells') {
          const sheet = getSheetByNameOrIndex(target.sheetName, lineNum);
          const coords = iterateRangeCoords(target.range);
          const matchingMerges = coords.map((c) => findMergeContaining(sheet.merges, c));
          if (matchingMerges.every((m) => !m)) return false;
          const firstMerge = matchingMerges[0];
          if (
            firstMerge &&
            matchingMerges.every(
              (m) =>
                m &&
                m.start.row === firstMerge.start.row &&
                m.start.col === firstMerge.start.col &&
                m.end.row === firstMerge.end.row &&
                m.end.col === firstMerge.end.col
            )
          ) {
            return true;
          }
          return null;
        }
        if (p === 'mergearea') {
          const sheet = getSheetByNameOrIndex(target.sheetName, lineNum);
          const merge = findMergeContaining(sheet.merges, target.range.start);
          return {
            kind: 'range',
            sheetName: target.sheetName,
            range: merge
              ? { start: { ...merge.start }, end: { ...merge.end } }
              : { start: { ...target.range.start }, end: { ...target.range.start } },
          };
        }
        if (p === 'clear' || p === 'clearcontents' || p === 'clearformats') {
          applyRangeMethod(target, p);
          return null;
        }
        if (p === 'select') {
          const targetSheet = getSheetByNameOrIndex(target.sheetName, lineNum);
          activeSheetId = targetSheet.id;
          selectedRange = normalizeRange(target.range);
          return null;
        }
      }

      if (target.kind === 'proxy') {
        if (target.subName === 'interior' && p === 'color') {
          const cell = readCell(target.target.sheetName, target.target.range.start.row, target.target.range.start.col);
          return cell?.style?.backgroundColor ?? null;
        }
        if (target.subName === 'font') {
          const cell = readCell(target.target.sheetName, target.target.range.start.row, target.target.range.start.col);
          if (p === 'color') return cell?.style?.color ?? null;
          if (p === 'bold') return Boolean(cell?.style?.bold);
          if (p === 'italic') return Boolean(cell?.style?.italic);
          if (p === 'underline') return Boolean(cell?.style?.underline);
          if (p === 'size') return cell?.style?.fontSize ?? 11;
          if (p === 'name') return cell?.style?.fontFamily ?? 'Calibri';
        }
      }
    }

    if (target === '__SHEETS_COLLECTION__') {
      if (p === 'add') {
        let idx = sheets.length + 1;
        let newName = `Sheet${idx}`;
        while (sheets.some((s) => s.name.toLowerCase() === newName.toLowerCase())) {
          idx++;
          newName = `Sheet${idx}`;
        }
        const newSheet: SheetData = {
          id: `sheet-${Date.now()}-${sheets.length + 1}`,
          name: newName,
          rows: 15,
          cols: 7,
          cells: {},
          colWidths: { 1: 102, 2: 76, 3: 84, 4: 74, 5: 74, 6: 74, 7: 74 },
          merges: [],
        };
        sheets.push(newSheet);
        activeSheetId = newSheet.id;
        return { kind: 'sheet', sheetName: newSheet.name };
      }
      if (p === 'count') {
        return sheets.length;
      }
    }

    throw new VbaRuntimeError(`Unsupported property or method ".${prop}".`, lineNum);
  };

  const mergeSingleBox = (sheet: SheetData, box: CellRange) => {
    const norm = normalizeRange(box);
    ensureSheetSize(sheet, norm.end.row, norm.end.col);
    sheet.merges = (sheet.merges ?? []).filter((m) => !rangesOverlap(m, norm));
    if (norm.start.row === norm.end.row && norm.start.col === norm.end.col) {
      return;
    }
    const coords = iterateRangeCoords(norm);
    for (const c of coords) {
      if (!isMergeOrigin(norm, c)) {
        writeCell(sheet.name, c.row, c.col, (prev) => ({
          ...prev,
          value: null,
          formula: undefined,
        }));
      } else {
        changedCells.add(`${sheet.name}!${coordToAddress(c)}`);
      }
    }
    sheet.merges.push(norm);
  };

  const mergeRange = (target: RangeRef, across: boolean) => {
    const sheet = sheets.find((s) => s.name.toLowerCase() === target.sheetName.toLowerCase());
    if (!sheet) return;
    const norm = normalizeRange(target.range);
    if (across) {
      for (let r = norm.start.row; r <= norm.end.row; r++) {
        mergeSingleBox(sheet, {
          start: { row: r, col: norm.start.col },
          end: { row: r, col: norm.end.col },
        });
      }
    } else {
      mergeSingleBox(sheet, norm);
    }
    sheets = recalculateSheets(sheets);
  };

  const unmergeRange = (target: RangeRef) => {
    const sheet = sheets.find((s) => s.name.toLowerCase() === target.sheetName.toLowerCase());
    if (!sheet || !sheet.merges?.length) return;
    const norm = normalizeRange(target.range);
    const removed = sheet.merges.filter((m) => rangesOverlap(m, norm));
    if (removed.length === 0) return;
    sheet.merges = sheet.merges.filter((m) => !rangesOverlap(m, norm));
    for (const m of removed) {
      changedCells.add(`${sheet.name}!${coordToAddress(m.start)}`);
    }
  };

  const applyRangeMethod = (target: RangeRef, method: string) => {
    const coords = iterateRangeCoords(target.range);
    for (const c of coords) {
      writeCell(target.sheetName, c.row, c.col, (prev) => {
        if (method === 'clear') return { value: null };
        if (method === 'clearcontents') return { ...prev, value: null, formula: undefined };
        if (method === 'clearformats') return { value: prev.value, formula: prev.formula };
        return prev;
      });
    }
    if (method === 'clear' || method === 'clearformats') {
      unmergeRange(target);
    }
  };

  const setProperty = (
    target: VbaValue,
    propPath: string[],
    value: VbaValue,
    lineNum: number
  ) => {
    if (!target || typeof target !== 'object' || Array.isArray(target)) {
      throw new VbaRuntimeError(`Object required when assigning ".${propPath.join('.')}".`, lineNum);
    }

    let rangeTarget: RangeRef | null = null;
    let normalizedPath = propPath.map((s) => s.toLowerCase());

    if (target.kind === 'err') {
      const errProp = normalizedPath.join('.');
      if (errProp === 'number') {
        errState.number = Math.trunc(toNumber(value));
        return;
      }
      if (errProp === 'description') {
        errState.description = toStr(value);
        return;
      }
      if (errProp === 'source') {
        errState.source = toStr(value);
        return;
      }
      throw new VbaRuntimeError(`Cannot assign ".${propPath.join('.')}" on Err.`, lineNum);
    }

    if (target.kind === 'module') {
      const mod = modulesByKey.get(target.moduleKey);
      if (!mod) {
        throw new VbaRuntimeError(`Module "${target.displayName}" not found.`, lineNum);
      }
      const varKey = normalizedPath.join('.');
      const slot = mod.moduleVars.get(varKey);
      if (!slot) {
        throw new VbaRuntimeError(
          `Variable "${propPath.join('.')}" not found in module "${mod.displayName}".`,
          lineNum
        );
      }
      if (slot.visibility === 'private' && mod.key !== currentModuleKey) {
        throw new VbaRuntimeError(
          `Variable "${slot.displayName}" is Private in ${mod.displayName}.`,
          lineNum
        );
      }
      if (slot.isConst) {
        throw new VbaRuntimeError(
          `Assignment to constant "${slot.displayName}" not permitted.`,
          lineNum
        );
      }
      slot.value = value;
      return;
    }

    if (target.kind === 'sheet') {
      const sheet = getSheetByNameOrIndex(target.sheetName, lineNum);
      const sheetProp = propPath.map((s) => s.toLowerCase()).join('.');
      if (sheetProp === 'name') {
        const nextName = String(coercePrimitive(value) ?? '').trim();
        if (!nextName) {
          throw new VbaRuntimeError('Worksheet name cannot be empty.', lineNum);
        }
        const conflict = sheets.find(
          (s) => s.id !== sheet.id && s.name.toLowerCase() === nextName.toLowerCase()
        );
        if (conflict) {
          throw new VbaRuntimeError(`Worksheet "${nextName}" already exists.`, lineNum);
        }
        sheet.name = nextName;
        return;
      }
      throw new VbaRuntimeError(`Cannot assign ".${propPath.join('.')}" on Worksheet.`, lineNum);
    }

    if (target.kind === 'range') {
      rangeTarget = target;
    } else if (target.kind === 'proxy') {
      rangeTarget = target.target;
      normalizedPath = [target.subName, ...normalizedPath];
    }

    if (!rangeTarget) {
      throw new VbaRuntimeError(`Cannot assign ".${propPath.join('.')}" on this object.`, lineNum);
    }

    const joined = normalizedPath.join('.');
    const prim = coercePrimitive(value);

    if (joined === 'mergecells') {
      if (toBool(prim)) {
        mergeRange(rangeTarget, false);
      } else {
        unmergeRange(rangeTarget);
      }
      return;
    }

    const sheetObj = sheets.find(
      (sh) => sh.name.toLowerCase() === rangeTarget!.sheetName.toLowerCase()
    );
    const rawCoords = iterateRangeCoords(rangeTarget.range);
    const isValueAssign = joined === 'value' || joined === 'value2' || joined === 'formula';

    // When writing Value/Formula into merged cells, target the merge origin cell once
    const coords = (() => {
      if (!sheetObj?.merges?.length) return rawCoords;
      const seen = new Set<string>();
      const out: typeof rawCoords = [];
      for (const c of rawCoords) {
        const merge = findMergeContaining(sheetObj.merges, c);
        const eff = merge && isValueAssign ? merge.start : c;
        const key = `${eff.row},${eff.col}`;
        if (!seen.has(key)) {
          seen.add(key);
          out.push(eff);
        }
        if (!isValueAssign && merge && !isMergeOrigin(merge, c)) {
          const originKey = `${merge.start.row},${merge.start.col}`;
          if (!seen.has(originKey)) {
            seen.add(originKey);
            out.push(merge.start);
          }
        }
      }
      return out;
    })();

    for (const coord of coords) {
      writeCell(rangeTarget.sheetName, coord.row, coord.col, (prev) => {
        const nextStyle: CellStyle = { ...(prev.style ?? {}) };
        if (joined === 'value' || joined === 'value2') {
          if (typeof prim === 'string' && prim.startsWith('=')) {
            return { ...prev, formula: prim, value: prim, style: nextStyle };
          }
          return { ...prev, value: prim, formula: undefined, style: nextStyle };
        }
        if (joined === 'formula') {
          const f = prim === null ? '' : String(prim);
          return {
            ...prev,
            formula: f.startsWith('=') ? f : `=${f}`,
            value: f,
            style: nextStyle,
          };
        }
        if (joined === 'numberformat') {
          nextStyle.numberFormat = prim ? String(prim) : 'General';
          return { ...prev, style: nextStyle };
        }
        if (joined === 'interior.color' || joined === 'interior.colorindex') {
          nextStyle.backgroundColor = vbaColorToCss(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.color' || joined === 'font.colorindex') {
          nextStyle.color = vbaColorToCss(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.bold') {
          nextStyle.bold = Boolean(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.italic') {
          nextStyle.italic = Boolean(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.underline') {
          nextStyle.underline = Boolean(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.size') {
          const sz = Number(prim);
          if (Number.isFinite(sz) && sz >= 6 && sz <= 48) {
            nextStyle.fontSize = sz;
          }
          return { ...prev, style: nextStyle };
        }
        if (joined === 'font.name') {
          nextStyle.fontFamily = prim ? String(prim) : 'Calibri';
          return { ...prev, style: nextStyle };
        }
        if (joined === 'horizontalalignment') {
          const s = String(prim ?? '').toLowerCase();
          let align: HorizontalAlign = 'left';
          if (s === 'xlcenter' || s === 'center' || s === '-4108') align = 'center';
          else if (s === 'xlright' || s === 'right' || s === '-4152') align = 'right';
          nextStyle.horizontalAlign = align;
          return { ...prev, style: nextStyle };
        }
        if (joined === 'verticalalignment') {
          const s = String(prim ?? '').toLowerCase();
          let vAlign: VerticalAlign = 'middle';
          if (s === 'xltop' || s === 'top' || s === '-4160') vAlign = 'top';
          else if (s === 'xlbottom' || s === 'bottom' || s === '-4107') vAlign = 'bottom';
          nextStyle.verticalAlign = vAlign;
          return { ...prev, style: nextStyle };
        }
        if (joined === 'wraptext') {
          nextStyle.wrapText = Boolean(prim);
          return { ...prev, style: nextStyle };
        }
        if (joined === 'borders.linestyle') {
          const s = String(prim ?? '').toLowerCase();
          nextStyle.borderStyle = s === 'xlnone' || s === '-4142' || s === '0' ? 'none' : 'thin';
          return { ...prev, style: nextStyle };
        }
        if (joined === 'borders.color') {
          nextStyle.borderColor = vbaColorToCss(prim);
          nextStyle.borderStyle = nextStyle.borderStyle ?? 'thin';
          return { ...prev, style: nextStyle };
        }
        if (joined === 'columnwidth') {
          const w = Number(prim);
          if (sheetObj && Number.isFinite(w) && w > 0) {
            sheetObj.colWidths[coord.col] = Math.max(48, Math.min(320, Math.round(w * 8)));
          }
          return prev;
        }
        throw new VbaRuntimeError(`Unsupported property assignment ".${propPath.join('.')}".`, lineNum);
      });
    }

    // Immediately recalculate formulas if any value or formula changed
    if (isValueAssign) {
      sheets = recalculateSheets(sheets);
    }
  };

  const resolveColArg = (arg: VbaValue, lineNum: number): number => {
    if (typeof arg === 'number') return Math.max(1, Math.trunc(arg));
    const s = String(arg ?? '').trim();
    const num = Number(s);
    if (s !== '' && Number.isFinite(num)) return Math.max(1, Math.trunc(num));
    const idx = colLetterToIndex(s);
    if (idx < 1) {
      throw new VbaRuntimeError(`Invalid column reference "${s}".`, lineNum);
    }
    return idx;
  };

  const buildRangeFromArgs = (sheetName: string, args: VbaValue[], lineNum: number): RangeRef => {
    if (args.length === 1) {
      const addrStr = String(coercePrimitive(args[0]) ?? '').trim();
      const parsed = parseRangeAddress(addrStr);
      if (!parsed) {
        throw new VbaRuntimeError(`Method 'Range' failed: invalid address "${addrStr}".`, lineNum);
      }
      return { kind: 'range', sheetName, range: parsed };
    }
    if (args.length === 2) {
      const r1 = args[0];
      const r2 = args[1];
      const addr1 =
        r1 && typeof r1 === 'object' && !Array.isArray(r1) && r1.kind === 'range'
          ? r1.range.start
          : parseRangeAddress(String(coercePrimitive(r1) ?? ''))?.start;
      const addr2 =
        r2 && typeof r2 === 'object' && !Array.isArray(r2) && r2.kind === 'range'
          ? r2.range.end
          : parseRangeAddress(String(coercePrimitive(r2) ?? ''))?.end;
      if (!addr1 || !addr2) {
        throw new VbaRuntimeError(`Invalid Range(cell1, cell2) arguments.`, lineNum);
      }
      return {
        kind: 'range',
        sheetName,
        range: normalizeRange({ start: addr1, end: addr2 }),
      };
    }
    throw new VbaRuntimeError(`Range() expects 1 or 2 arguments.`, lineNum);
  };

  const buildCellsFromArgs = (sheet: SheetData, args: VbaValue[], lineNum: number): RangeRef => {
    if (args.length === 0) {
      return {
        kind: 'range',
        sheetName: sheet.name,
        range: { start: { row: 1, col: 1 }, end: { row: sheet.rows, col: sheet.cols } },
      };
    }
    if (args.length !== 2) {
      throw new VbaRuntimeError(`Cells(row, col) expects 2 arguments.`, lineNum);
    }
    const row = Math.trunc(toNumber(args[0]));
    const col = resolveColArg(coercePrimitive(args[1]), lineNum);
    if (row < 1 || col < 1) {
      throw new VbaRuntimeError(`Application-defined error: Cells(${row}, ${col}) row and column must be >= 1.`, lineNum);
    }
    return {
      kind: 'range',
      sheetName: sheet.name,
      range: { start: { row, col }, end: { row, col } },
    };
  };

  const evalBuiltinCall = (
    name: string,
    args: VbaValue[],
    lineNum: number
  ): VbaValue => {
    const fn = name.toLowerCase();
    switch (fn) {
      case 'range':
        return buildRangeFromArgs(getActiveSheet().name, args, lineNum);
      case 'cells':
        return buildCellsFromArgs(getActiveSheet(), args, lineNum);
      case 'sheets':
      case 'worksheets': {
        const sh = getSheetByNameOrIndex(coercePrimitive(args[0]), lineNum);
        return { kind: 'sheet', sheetName: sh.name };
      }
      case 'rows': {
        if (args.length === 0) {
          return {
            kind: 'range',
            sheetName: getActiveSheet().name,
            range: { start: { row: 1, col: 1 }, end: { row: getActiveSheet().rows, col: 1 } },
          };
        }
        const r = Math.max(1, Math.trunc(toNumber(args[0])));
        const sh = getActiveSheet();
        return {
          kind: 'range',
          sheetName: sh.name,
          range: { start: { row: r, col: 1 }, end: { row: r, col: sh.cols } },
        };
      }
      case 'columns': {
        const c = args.length > 0 ? resolveColArg(coercePrimitive(args[0]), lineNum) : 1;
        const sh = getActiveSheet();
        return {
          kind: 'range',
          sheetName: sh.name,
          range: { start: { row: 1, col: c }, end: { row: sh.rows, col: c } },
        };
      }
      case 'rgb': {
        const r = Math.max(0, Math.min(255, Math.trunc(toNumber(args[0] ?? 0))));
        const g = Math.max(0, Math.min(255, Math.trunc(toNumber(args[1] ?? 0))));
        const b = Math.max(0, Math.min(255, Math.trunc(toNumber(args[2] ?? 0))));
        return r + g * 256 + b * 65536;
      }
      case 'msgbox': {
        const msg = toStr(args[0] ?? '');
        logs.push({
          id: `msg-${logs.length}-${Date.now()}`,
          type: 'msgbox',
          line: lineNum,
          message: msg,
        });
        return 1;
      }
      case 'len':
        return toStr(args[0]).length;
      case 'left':
        return toStr(args[0]).slice(0, Math.max(0, Math.trunc(toNumber(args[1] ?? 0))));
      case 'right': {
        const s = toStr(args[0]);
        const n = Math.max(0, Math.trunc(toNumber(args[1] ?? 0)));
        return n === 0 ? '' : s.slice(-n);
      }
      case 'mid': {
        const s = toStr(args[0]);
        const start = Math.max(1, Math.trunc(toNumber(args[1] ?? 1))) - 1;
        const len = args[2] !== undefined ? Math.max(0, Math.trunc(toNumber(args[2]))) : undefined;
        return len !== undefined ? s.slice(start, start + len) : s.slice(start);
      }
      case 'trim':
        return toStr(args[0]).trim();
      case 'ltrim':
        return toStr(args[0]).replace(/^\s+/, '');
      case 'rtrim':
        return toStr(args[0]).replace(/\s+$/, '');
      case 'ucase':
        return toStr(args[0]).toUpperCase();
      case 'lcase':
        return toStr(args[0]).toLowerCase();
      case 'replace': {
        const s = toStr(args[0]);
        const find = toStr(args[1]);
        const rep = toStr(args[2]);
        return find ? s.split(find).join(rep) : s;
      }
      case 'instr': {
        const hasStart = args.length >= 3;
        const start = hasStart ? Math.max(1, Math.trunc(toNumber(args[0]))) : 1;
        const haystack = toStr(hasStart ? args[1] : args[0]);
        const needle = toStr(hasStart ? args[2] : args[1]);
        const idx = haystack.indexOf(needle, start - 1);
        return idx === -1 ? 0 : idx + 1;
      }
      case 'split':
        return toStr(args[0]).split(args[1] !== undefined ? toStr(args[1]) : ' ');
      case 'join':
        return Array.isArray(args[0])
          ? args[0].map((v) => toStr(v)).join(args[1] !== undefined ? toStr(args[1]) : ' ')
          : toStr(args[0]);
      case 'cstr':
        return toStr(args[0]);
      case 'cint':
      case 'clng':
        return Math.round(toNumber(args[0]));
      case 'cdbl':
      case 'val':
        return toNumber(args[0]);
      case 'int':
        return Math.floor(toNumber(args[0]));
      case 'round': {
        const n = toNumber(args[0]);
        const d = Math.trunc(toNumber(args[1] ?? 0));
        const f = Math.pow(10, d);
        return Math.round(n * f) / f;
      }
      case 'abs':
        return Math.abs(toNumber(args[0]));
      case 'sqr':
        return Math.sqrt(Math.max(0, toNumber(args[0])));
      case 'isnumeric': {
        const p = coercePrimitive(args[0]);
        if (typeof p === 'number') return Number.isFinite(p);
        if (typeof p === 'string') return p.trim() !== '' && Number.isFinite(Number(p));
        return false;
      }
      case 'isempty': {
        const p = coercePrimitive(args[0]);
        return p === null || p === undefined || p === '';
      }
      case 'iif':
        return toBool(args[0]) ? args[1] : args[2];
      case 'format': {
        const val = coercePrimitive(args[0]);
        const fmt = toStr(args[1]);
        if (typeof val === 'number' && fmt.includes('%')) {
          return `${(val * 100).toFixed(1)}%`;
        }
        if (typeof val === 'number' && fmt.includes('$')) {
          return `$${val.toLocaleString('en-US')}`;
        }
        return toStr(val);
      }
      case 'now':
        return new Date().toLocaleString();
      case 'date':
        return new Date().toLocaleDateString();
      case 'year':
        return new Date().getFullYear();
      case 'month':
        return new Date().getMonth() + 1;
      case 'day':
        return new Date().getDate();
      default:
        return undefined;
    }
  };

  const evalWorksheetFunction = (fnName: string, args: VbaValue[], lineNum: number): number => {
    const nums: number[] = [];
    for (const a of args) {
      if (a && typeof a === 'object' && !Array.isArray(a) && a.kind === 'range') {
        const coords = iterateRangeCoords(a.range);
        for (const c of coords) {
          const cell = readCell(a.sheetName, c.row, c.col);
          if (cell && cell.value !== null && cell.value !== '' && typeof cell.value !== 'boolean') {
            const n = Number(cell.value);
            if (Number.isFinite(n)) nums.push(n);
          }
        }
      } else {
        const n = Number(coercePrimitive(a));
        if (Number.isFinite(n)) nums.push(n);
      }
    }

    switch (fnName.toLowerCase()) {
      case 'sum':
        return nums.reduce((acc, n) => acc + n, 0);
      case 'average':
        return nums.length ? nums.reduce((acc, n) => acc + n, 0) / nums.length : 0;
      case 'count':
        return nums.length;
      case 'min':
        return nums.length ? Math.min(...nums) : 0;
      case 'max':
        return nums.length ? Math.max(...nums) : 0;
      case 'round': {
        const n = toNumber(args[0]);
        const d = Math.trunc(toNumber(args[1] ?? 0));
        const f = Math.pow(10, d);
        return Math.round(n * f) / f;
      }
      default:
        throw new VbaRuntimeError(`Unsupported WorksheetFunction.${fnName}.`, lineNum);
    }
  };

  class ExprEvaluator {
    private pos = 0;

    constructor(
      private tokens: VbaToken[],
      private lineNum: number,
      private env: Map<string, VbaValue>,
      private withStack: VbaValue[],
      private allowTrailingArgs = false
    ) {}

    peek(offset = 0): VbaToken | undefined {
      return this.tokens[this.pos + offset];
    }

    consume(): VbaToken | undefined {
      return this.tokens[this.pos++];
    }

    parseExpression(): VbaValue {
      return this.parseOr();
    }

    private parseOr(): VbaValue {
      let left = this.parseAnd();
      while (this.peek()?.value.toLowerCase() === 'or') {
        this.consume();
        const right = this.parseAnd();
        left = toBool(left) || toBool(right);
      }
      return left;
    }

    private parseAnd(): VbaValue {
      let left = this.parseNot();
      while (this.peek()?.value.toLowerCase() === 'and') {
        this.consume();
        const right = this.parseNot();
        left = toBool(left) && toBool(right);
      }
      return left;
    }

    private parseNot(): VbaValue {
      if (this.peek()?.value.toLowerCase() === 'not') {
        this.consume();
        return !toBool(this.parseNot());
      }
      return this.parseComparison();
    }

    private parseComparison(): VbaValue {
      let left = this.parseConcat();
      while (true) {
        const tok = this.peek();
        if (tok && ['=', '<>', '<', '<=', '>', '>='].includes(tok.value)) {
          this.consume();
          const right = this.parseConcat();
          left = compareVba(coercePrimitive(left), coercePrimitive(right), tok.value);
        } else {
          break;
        }
      }
      return left;
    }

    private parseConcat(): VbaValue {
      let left = this.parseAddSub();
      while (this.peek()?.value === '&') {
        this.consume();
        const right = this.parseAddSub();
        left = `${toStr(left)}${toStr(right)}`;
      }
      return left;
    }

    private parseAddSub(): VbaValue {
      let left = this.parseMod();
      while (this.peek()?.value === '+' || this.peek()?.value === '-') {
        const op = this.consume()!.value;
        const right = this.parseMod();
        const lPrim = coercePrimitive(left);
        const rPrim = coercePrimitive(right);
        if (op === '+' && (typeof lPrim === 'string' || typeof rPrim === 'string')) {
          const lNum = Number(lPrim);
          const rNum = Number(rPrim);
          if (Number.isFinite(lNum) && Number.isFinite(rNum) && lPrim !== '' && rPrim !== '') {
            left = lNum + rNum;
          } else {
            left = `${toStr(lPrim)}${toStr(rPrim)}`;
          }
        } else {
          left = op === '+' ? toNumber(lPrim) + toNumber(rPrim) : toNumber(lPrim) - toNumber(rPrim);
        }
      }
      return left;
    }

    private parseMod(): VbaValue {
      let left = this.parseMulDiv();
      while (this.peek()?.value.toLowerCase() === 'mod') {
        this.consume();
        const right = this.parseMulDiv();
        const d = toNumber(right);
        if (d === 0) throw new VbaRuntimeError('Division by zero.', this.lineNum);
        left = toNumber(left) % d;
      }
      return left;
    }

    private parseMulDiv(): VbaValue {
      let left = this.parsePower();
      while (this.peek()?.value === '*' || this.peek()?.value === '/' || this.peek()?.value === '\\') {
        const op = this.consume()!.value;
        const right = this.parsePower();
        const l = toNumber(left);
        const r = toNumber(right);
        if ((op === '/' || op === '\\') && r === 0) {
          throw new VbaRuntimeError('Division by zero.', this.lineNum);
        }
        if (op === '*') left = l * r;
        else if (op === '/') left = l / r;
        else left = Math.trunc(l / r);
      }
      return left;
    }

    private parsePower(): VbaValue {
      let left = this.parseUnary();
      while (this.peek()?.value === '^') {
        this.consume();
        const right = this.parseUnary();
        left = Math.pow(toNumber(left), toNumber(right));
      }
      return left;
    }

    private parseUnary(): VbaValue {
      const tok = this.peek();
      if (tok?.value === '-' || tok?.value === '+') {
        this.consume();
        const val = toNumber(this.parseUnary());
        return tok.value === '-' ? -val : val;
      }
      return this.parsePostfix();
    }

    private parsePostfix(): VbaValue {
      let val = this.parsePrimary();
      while (this.peek()?.value === '.') {
        this.consume();
        const memberTok = this.consume();
        if (!memberTok) {
          throw new VbaRuntimeError('Expected property or method name after ".".', this.lineNum);
        }
        let args: VbaValue[] | null = null;
        if (this.peek()?.value === '(') {
          args = this.parseArgList();
        } else if (
          this.allowTrailingArgs &&
          memberTok.value.toLowerCase() === 'merge' &&
          this.peek() &&
          this.peek()!.value !== '.'
        ) {
          if (this.peek()?.value.toLowerCase() === 'across' && this.peek(1)?.value === ':=') {
            this.consume();
            this.consume();
          }
          args = [this.parseExpression()];
        }
        // Handle Application.WorksheetFunction or WorksheetFunction.<Fn>
        if (val === '__APPLICATION__' && memberTok.value.toLowerCase() === 'worksheetfunction') {
          val = '__WORKSHEETFUNCTION__';
          continue;
        }
        if (val === '__WORKSHEETFUNCTION__') {
          val = evalWorksheetFunction(memberTok.value, args ?? [], this.lineNum);
          continue;
        }
        val = getProperty(val, memberTok.value, args, this.lineNum);
      }
      return val;
    }

    private parseArgList(): VbaValue[] {
      this.consume(); // '('
      const args: VbaValue[] = [];
      if (this.peek()?.value !== ')') {
        while (this.pos < this.tokens.length) {
          if (this.peek()?.value === ',') {
            args.push(null);
            this.consume();
            continue;
          }
          if (this.peek()?.value.toLowerCase() === 'across' && this.peek(1)?.value === ':=') {
            this.consume();
            this.consume();
          }
          args.push(this.parseExpression());
          if (this.peek()?.value === ',') {
            this.consume();
          } else {
            break;
          }
        }
      }
      if (this.peek()?.value === ')') {
        this.consume();
      }
      return args;
    }

    private parsePrimary(): VbaValue {
      const tok = this.peek();
      if (!tok) return null;

      if (tok.type === 'number') {
        this.consume();
        return parseFloat(tok.value);
      }
      if (tok.type === 'string') {
        this.consume();
        return tok.value.slice(1, -1).replace(/""/g, '"');
      }
      if (tok.value === '(') {
        this.consume();
        const val = this.parseExpression();
        if (this.peek()?.value === ')') this.consume();
        return val;
      }
      if (tok.value === '.') {
        if (this.withStack.length === 0) {
          throw new VbaRuntimeError('Invalid "." reference outside of a With block.', this.lineNum);
        }
        return this.withStack[this.withStack.length - 1];
      }

      this.consume();
      const lower = tok.value.toLowerCase();

      // Constants
      if (lower === 'true') return true;
      if (lower === 'false') return false;
      if (lower === 'nothing' || lower === 'empty' || lower === 'null') return null;
      if (lower === 'vbcrlf' || lower === 'vbnewline') return '\n';
      if (lower === 'vbtab') return '\t';
      if (lower === 'vbobjecterror') return -2147221504;
      if (
        [
          'vbred',
          'vbgreen',
          'vbblue',
          'vbyellow',
          'vbwhite',
          'vbblack',
          'vbcyan',
          'vbmagenta',
          'xlleft',
          'xlcenter',
          'xlright',
          'xltop',
          'xlbottom',
          'xlup',
          'xldown',
          'xltoleft',
          'xltoright',
          'xlnone',
          'xlcontinuous',
        ].includes(lower)
      ) {
        return lower;
      }

      if (lower === 'err') {
        return { kind: 'err' };
      }
      if (lower === 'activesheet') {
        return { kind: 'sheet', sheetName: getActiveSheet().name };
      }
      if (lower === 'thisworkbook' || lower === 'activeworkbook') {
        return { kind: 'sheet', sheetName: getActiveSheet().name };
      }
      if (lower === 'activecell' || lower === 'selection') {
        return {
          kind: 'range',
          sheetName: getActiveSheet().name,
          range: normalizeRange(selectedRange),
        };
      }
      if (lower === 'application') return '__APPLICATION__';
      if (lower === 'worksheetfunction') return '__WORKSHEETFUNCTION__';

      // Call or array indexing
      if (this.peek()?.value === '(') {
        const args = this.parseArgList();
        const userProc = resolveProcedure(lower, currentModuleKey);
        if (userProc) {
          return runProcedure(userProc, args);
        }
        const envVal = readVar(lower, this.env);
        if (Array.isArray(envVal)) {
          const idx = Math.trunc(toNumber(args[0] ?? 0));
          return envVal[idx] ?? null;
        }
        const builtinRes = evalBuiltinCall(lower, args, this.lineNum);
        if (builtinRes !== undefined) return builtinRes;
        throw new VbaRuntimeError(`Sub or Function "${tok.value}" is not defined.`, this.lineNum);
      }

      if (lower === 'sheets' || lower === 'worksheets') {
        return '__SHEETS_COLLECTION__';
      }

      if (lower === 'rows' || lower === 'columns') {
        return evalBuiltinCall(lower, [], this.lineNum);
      }

      const modTarget = modulesByKey.get(lower);
      if (modTarget && this.peek()?.value === '.') {
        return {
          kind: 'module',
          moduleKey: modTarget.key,
          displayName: modTarget.displayName,
        };
      }

      return readVar(lower, this.env);
    }
  }

  const evalExpr = (
    tokens: VbaToken[],
    lineNum: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[],
    allowTrailingArgs = false
  ): VbaValue => {
    if (tokens.length === 0) return null;
    const evaluator = new ExprEvaluator(tokens, lineNum, env, withStack, allowTrailingArgs);
    return evaluator.parseExpression();
  };

  // Resolve assignment LHS: either variable name or target object + property path
  const executeAssignment = (
    lhsTokens: VbaToken[],
    rhsTokens: VbaToken[],
    lineNum: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[]
  ) => {
    const val = evalExpr(rhsTokens, lineNum, env, withStack);

    // Simple variable: x = expr (updates local, module-level, or global variable)
    if (lhsTokens.length === 1 && lhsTokens[0].value !== '.') {
      const varName = lhsTokens[0].value.toLowerCase();
      writeVar(varName, val, env, lineNum);
      return;
    }

    // Split LHS at property chain after last expression or inside With
    // Find dot chains at top level (parenDepth === 0)
    const dotPositions: number[] = [];
    let depth = 0;
    for (let i = 0; i < lhsTokens.length; i++) {
      if (lhsTokens[i].value === '(') depth++;
      else if (lhsTokens[i].value === ')') depth--;
      else if (lhsTokens[i].value === '.' && depth === 0) {
        dotPositions.push(i);
      }
    }

    if (dotPositions.length === 0) {
      throw new VbaRuntimeError('Invalid assignment target.', lineNum);
    }

    // If starts with '.', base is top of withStack
    if (dotPositions[0] === 0) {
      if (withStack.length === 0) {
        throw new VbaRuntimeError('Invalid "." assignment outside With block.', lineNum);
      }
      let base: VbaValue = withStack[withStack.length - 1];
      // Walk intermediate method/range calls like .Cells(1,1).Value or .Interior.Color
      const segments = splitByDotsAtTopLevel(lhsTokens.slice(1));
      let idx = 0;
      while (idx < segments.length - 1) {
        const seg = segments[idx];
        const segName = seg[0]?.value.toLowerCase() ?? '';
        if (['interior', 'font', 'borders'].includes(segName)) {
          break;
        }
        const args =
          seg.length > 1 && seg[1].value === '('
            ? evalArgTokens(seg.slice(2, -1), lineNum, env, withStack)
            : null;
        base = getProperty(base, seg[0].value, args, lineNum);
        idx++;
      }
      const propPath = segments.slice(idx).map((s) => s[0].value);
      setProperty(base, propPath, val, lineNum);
      return;
    }

    // Otherwise evaluate base before first property that isn't Sheets/Range/Cells/Offset/etc.
    const segments = splitByDotsAtTopLevel(lhsTokens);
    const firstMod =
      segments.length >= 2 && segments[0].length === 1
        ? modulesByKey.get(segments[0][0].value.toLowerCase())
        : undefined;
    let base: VbaValue = firstMod
      ? { kind: 'module', moduleKey: firstMod.key, displayName: firstMod.displayName }
      : evalExpr(segments[0], lineNum, env, withStack);
    let idx = 1;
    while (idx < segments.length - 1) {
      const seg = segments[idx];
      const segName = seg[0]?.value.toLowerCase() ?? '';
      if (['interior', 'font', 'borders'].includes(segName)) {
        break;
      }
      const args =
        seg.length > 1 && seg[1].value === '('
          ? evalArgTokens(seg.slice(2, -1), lineNum, env, withStack)
          : null;
      base = getProperty(base, seg[0].value, args, lineNum);
      idx++;
    }
    const propPath = segments.slice(idx).map((s) => s[0].value);
    setProperty(base, propPath, val, lineNum);
  };

  const evalArgTokens = (
    tokens: VbaToken[],
    lineNum: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[]
  ): VbaValue[] => {
    const args: VbaValue[] = [];
    let start = 0;
    let depth = 0;
    for (let i = 0; i <= tokens.length; i++) {
      if (i === tokens.length || (tokens[i].value === ',' && depth === 0)) {
        const slice = tokens.slice(start, i);
        if (slice.length > 0) {
          args.push(evalExpr(slice, lineNum, env, withStack));
        }
        start = i + 1;
      } else if (tokens[i].value === '(') depth++;
      else if (tokens[i].value === ')') depth--;
    }
    return args;
  };

  const isLabelPrefix = (tokens: VbaToken[], modKey: string): boolean => {
    if (tokens.length < 2 || tokens[1].value !== ':') return false;
    const t0 = tokens[0];
    if (t0.type !== 'ident' && t0.type !== 'keyword' && t0.type !== 'builtin') return false;
    const w0 = t0.value.toLowerCase();
    const nonLabels = new Set([
      'exit',
      'debug',
      'msgbox',
      'next',
      'loop',
      'else',
      'endif',
      'resume',
      'end',
    ]);
    if (nonLabels.has(w0)) return false;
    const mod = modulesByKey.get(modKey);
    if (mod?.procedures.has(w0)) return false;
    return !resolveProcedureSafe(w0, modKey);
  };

  const resolveProcedureSafe = (name: string, modKey: string): boolean => {
    try {
      return resolveProcedure(name, modKey) !== null;
    } catch {
      return false;
    }
  };

  const collectProcedureLabels = (proc: ProcedureDef): Map<string, number> => {
    const labelMap = new Map<string, number>();
    let depth = 0;
    for (let i = proc.startLine; i <= proc.endLine; i++) {
      const toks = proc.lines[i].tokens;
      if (toks.length === 0) continue;
      const w0 = toks[0].value.toLowerCase();
      const w1 = toks[1]?.value.toLowerCase() ?? '';

      if (depth === 0 && isLabelPrefix(toks, proc.moduleKey)) {
        labelMap.set(w0, i);
      }

      if (w0 === 'with' || w0 === 'for' || w0 === 'do' || (w0 === 'select' && w1 === 'case')) {
        depth++;
      } else if (w0 === 'if') {
        const thenIdx = toks.findIndex((t) => t.value.toLowerCase() === 'then');
        if (thenIdx === toks.length - 1) depth++;
      } else if (
        w0 === 'next' ||
        w0 === 'loop' ||
        w0 === 'endif' ||
        (w0 === 'end' && (w1 === 'with' || w1 === 'if' || w1 === 'select'))
      ) {
        depth = Math.max(0, depth - 1);
      }
    }
    return labelMap;
  };

  const runProcedure = (proc: ProcedureDef, args: VbaValue[]): VbaValue => {
    const prevModuleKey = currentModuleKey;
    currentModuleKey = proc.moduleKey;
    const env = new Map<string, VbaValue>();
    proc.params.forEach((p, idx) => {
      env.set(p, args[idx] ?? null);
    });
    if (proc.kind === 'function') {
      env.set(proc.name, null);
    }

    const withStack: VbaValue[] = [];
    const labels = collectProcedureLabels(proc);
    const errCtx: ProcErrorState = {
      mode: 'default',
      inHandler: false,
      lastErrorLineIdx: -1,
      lastErrorNextIdx: -1,
    };
    const procSourceName =
      proc.moduleKey === activeMod.key
        ? proc.displayName
        : `${proc.moduleDisplayName}.${proc.displayName}`;

    try {
      let startExecIdx = proc.startLine;
      while (startExecIdx <= proc.endLine) {
        try {
          executeBlock(
            proc.lines,
            startExecIdx,
            proc.endLine,
            env,
            withStack,
            errCtx,
            procSourceName,
            proc.moduleKey,
            proc.moduleName,
            0
          );
          break;
        } catch (sig) {
          if (sig instanceof ErrorGoToSignal) {
            const targetIdx = labels.get(sig.label);
            if (targetIdx === undefined) {
              const errLine =
                errCtx.lastErrorLineIdx >= 0
                  ? proc.lines[errCtx.lastErrorLineIdx].lineNum
                  : proc.headerLineNum;
              throw new VbaRuntimeError(
                `Label not defined: "${sig.label}".`,
                errLine,
                35,
                procSourceName,
                proc.moduleKey,
                proc.moduleName
              );
            }
            startExecIdx = targetIdx;
            continue;
          }
          if (sig instanceof ResumeSignal) {
            if (!errCtx.inHandler && errCtx.lastErrorLineIdx < 0) {
              throw new VbaRuntimeError(
                'Resume without error.',
                sig.lineNum,
                20,
                procSourceName,
                proc.moduleKey,
                proc.moduleName
              );
            }
            errCtx.inHandler = false;
            clearErr();
            if (sig.mode === 'current') {
              startExecIdx = Math.max(proc.startLine, errCtx.lastErrorLineIdx);
            } else if (sig.mode === 'next') {
              startExecIdx =
                errCtx.lastErrorNextIdx >= 0
                  ? errCtx.lastErrorNextIdx
                  : errCtx.lastErrorLineIdx + 1;
            } else if (sig.mode === 'label' && sig.label) {
              const targetIdx = labels.get(sig.label);
              if (targetIdx === undefined) {
                throw new VbaRuntimeError(
                  `Label not defined: "${sig.label}".`,
                  sig.lineNum,
                  35,
                  procSourceName,
                  proc.moduleKey,
                  proc.moduleName
                );
              }
              startExecIdx = targetIdx;
            }
            continue;
          }
          if (sig instanceof ExitSignal && (sig.kind === 'sub' || sig.kind === 'function')) {
            break;
          }
          throw sig;
        }
      }
    } finally {
      currentModuleKey = prevModuleKey;
    }

    return proc.kind === 'function' ? env.get(proc.name) : null;
  };

  const executeBlock = (
    procLines: ExecLine[],
    startIdx: number,
    endIdx: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[],
    errCtx: ProcErrorState,
    procName: string,
    modKey: string,
    modName: string,
    blockDepth: number
  ) => {
    let i = startIdx;
    while (i <= endIdx) {
      stepCount++;
      if (stepCount > MAX_STEPS) {
        throw new VbaRuntimeError(
          `Execution halted after ${MAX_STEPS.toLocaleString()} steps to prevent an infinite loop.`,
          procLines[i].lineNum,
          undefined,
          procName,
          modKey,
          modName
        );
      }

      const rawLineTokens = procLines[i].tokens;
      const lineNum = procLines[i].lineNum;
      if (rawLineTokens.length === 0) {
        i++;
        continue;
      }

      // Skip leading label prefix ("ErrHandler:") if present
      const tokens = isLabelPrefix(rawLineTokens, modKey) ? rawLineTokens.slice(2) : rawLineTokens;
      if (tokens.length === 0) {
        i++;
        continue;
      }

      const w0 = tokens[0].value.toLowerCase();
      const w1 = tokens[1]?.value.toLowerCase() ?? '';
      let nextAfterStmt = i + 1;

      try {
        // Dim / Const / Option
        if (w0 === 'option') {
          i++;
          continue;
        }
        if (w0 === 'dim' || w0 === 'const') {
          const entries = parseDeclVarEntries(tokens);
          for (const entry of entries) {
            if (entry.initTokens && entry.initTokens.length > 0) {
              env.set(entry.name, evalExpr(entry.initTokens, lineNum, env, withStack));
            } else if (!env.has(entry.name)) {
              env.set(entry.name, null);
            }
          }
          i++;
          continue;
        }

        // Exit statements
        if (w0 === 'exit') {
          if (w1 === 'for') throw new ExitSignal('for');
          if (w1 === 'do') throw new ExitSignal('do');
          if (w1 === 'sub') throw new ExitSignal('sub');
          if (w1 === 'function') throw new ExitSignal('function');
        }

        // With ... End With
        if (w0 === 'with') {
          const endWithIdx = findMatchingEnd(procLines, i, endIdx, 'with', ['end', 'with']);
          nextAfterStmt = endWithIdx + 1;
          const targetObj = evalExpr(tokens.slice(1), lineNum, env, withStack);
          withStack.push(targetObj);
          try {
            executeBlock(procLines, i + 1, endWithIdx - 1, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
          } finally {
            withStack.pop();
          }
          i = endWithIdx + 1;
          continue;
        }

        // For Each ... In ... Next
        if (w0 === 'for' && w1 === 'each') {
          const nextIdx = findMatchingForNext(procLines, i, endIdx);
          nextAfterStmt = nextIdx + 1;
          const inIdx = tokens.findIndex((t) => t.value.toLowerCase() === 'in');
          const varName = tokens[2]?.value.toLowerCase();
          const collectionVal = evalExpr(tokens.slice(inIdx + 1), lineNum, env, withStack);

          let items: VbaValue[] = [];
          if (
            collectionVal &&
            typeof collectionVal === 'object' &&
            !Array.isArray(collectionVal) &&
            collectionVal.kind === 'range'
          ) {
            items = iterateRangeCoords(collectionVal.range).map((c) => ({
              kind: 'range',
              sheetName: collectionVal.sheetName,
              range: { start: c, end: c },
            }));
          } else if (Array.isArray(collectionVal)) {
            items = collectionVal;
          }

          for (const item of items) {
            env.set(varName, item);
            try {
              executeBlock(procLines, i + 1, nextIdx - 1, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
            } catch (sig) {
              if (sig instanceof ExitSignal && sig.kind === 'for') break;
              throw sig;
            }
          }
          i = nextIdx + 1;
          continue;
        }

        // For i = start To end [Step step] ... Next
        if (w0 === 'for') {
          const nextIdx = findMatchingForNext(procLines, i, endIdx);
          nextAfterStmt = nextIdx + 1;
          const eqIdx = tokens.findIndex((t) => t.value === '=');
          const toIdx = tokens.findIndex((t) => t.value.toLowerCase() === 'to');
          const stepIdx = tokens.findIndex((t) => t.value.toLowerCase() === 'step');
          const varName = tokens[1].value.toLowerCase();

          const startVal = toNumber(evalExpr(tokens.slice(eqIdx + 1, toIdx), lineNum, env, withStack));
          const endVal = toNumber(
            evalExpr(tokens.slice(toIdx + 1, stepIdx !== -1 ? stepIdx : tokens.length), lineNum, env, withStack)
          );
          const stepVal =
            stepIdx !== -1
              ? toNumber(evalExpr(tokens.slice(stepIdx + 1), lineNum, env, withStack))
              : 1;

          if (stepVal === 0) {
            throw new VbaRuntimeError('For loop Step cannot be 0.', lineNum);
          }

          for (
            let counter = startVal;
            stepVal > 0 ? counter <= endVal : counter >= endVal;
            counter += stepVal
          ) {
            writeVar(varName, counter, env, lineNum);
            try {
              executeBlock(procLines, i + 1, nextIdx - 1, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
            } catch (sig) {
              if (sig instanceof ExitSignal && sig.kind === 'for') break;
              throw sig;
            }
          }
          i = nextIdx + 1;
          continue;
        }

        // Do [While|Until cond] ... Loop [While|Until cond]
        if (w0 === 'do') {
          const loopIdx = findMatchingDoLoop(procLines, i, endIdx);
          nextAfterStmt = loopIdx + 1;
          const loopTokens = procLines[loopIdx].tokens;
          const hasPreCond = w1 === 'while' || w1 === 'until';
          const l1 = loopTokens[1]?.value.toLowerCase() ?? '';
          const hasPostCond = l1 === 'while' || l1 === 'until';

          while (true) {
            if (hasPreCond) {
              const cond = toBool(evalExpr(tokens.slice(2), lineNum, env, withStack));
              if (w1 === 'while' && !cond) break;
              if (w1 === 'until' && cond) break;
            }
            try {
              executeBlock(procLines, i + 1, loopIdx - 1, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
            } catch (sig) {
              if (sig instanceof ExitSignal && sig.kind === 'do') break;
              throw sig;
            }
            if (hasPostCond) {
              const cond = toBool(evalExpr(loopTokens.slice(2), procLines[loopIdx].lineNum, env, withStack));
              if (l1 === 'while' && !cond) break;
              if (l1 === 'until' && cond) break;
            }
          }
          i = loopIdx + 1;
          continue;
        }

        // If ... Then
        if (w0 === 'if') {
          const thenIdx = tokens.findIndex((t) => t.value.toLowerCase() === 'then');
          // Single-line If
          if (thenIdx !== -1 && thenIdx < tokens.length - 1) {
            const cond = toBool(evalExpr(tokens.slice(1, thenIdx), lineNum, env, withStack));
            const elseIdx = findTopLevelKeyword(tokens, 'else', thenIdx + 1);
            if (cond) {
              const stmtTokens = elseIdx !== -1 ? tokens.slice(thenIdx + 1, elseIdx) : tokens.slice(thenIdx + 1);
              executeSingleStatement(stmtTokens, lineNum, env, withStack, errCtx);
            } else if (elseIdx !== -1) {
              executeSingleStatement(tokens.slice(elseIdx + 1), lineNum, env, withStack, errCtx);
            }
            i++;
            continue;
          }

          // Multi-line If
          const branches = parseIfBranches(procLines, i, endIdx);
          nextAfterStmt = branches.endIfIdx + 1;
          let executed = false;
          for (const br of branches.cases) {
            const cond =
              br.condTokens === null
                ? true
                : toBool(evalExpr(br.condTokens, procLines[br.headerLineIdx].lineNum, env, withStack));
            if (cond && !executed) {
              executeBlock(procLines, br.bodyStart, br.bodyEnd, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
              executed = true;
              break;
            }
          }
          i = branches.endIfIdx + 1;
          continue;
        }

        // Select Case ... End Select
        if (w0 === 'select' && w1 === 'case') {
          const endSelectIdx = findMatchingEnd(procLines, i, endIdx, 'select', ['end', 'select']);
          nextAfterStmt = endSelectIdx + 1;
          const testVal = coercePrimitive(evalExpr(tokens.slice(2), lineNum, env, withStack));
          const cases = parseSelectCases(procLines, i, endSelectIdx);
          for (const c of cases) {
            if (c.isElse) {
              executeBlock(procLines, c.bodyStart, c.bodyEnd, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
              break;
            }
            const matched = c.matchExprs.some((exprToks) => {
              const val = coercePrimitive(evalExpr(exprToks, procLines[c.headerIdx].lineNum, env, withStack));
              return compareVba(testVal, val, '=');
            });
            if (matched) {
              executeBlock(procLines, c.bodyStart, c.bodyEnd, env, withStack, errCtx, procName, modKey, modName, blockDepth + 1);
              break;
            }
          }
          i = endSelectIdx + 1;
          continue;
        }

        // Normal statement(s), optionally split by ':'
        executeSingleStatement(tokens, lineNum, env, withStack, errCtx);
        i++;
      } catch (err) {
        if (
          err instanceof ExitSignal ||
          err instanceof ErrorGoToSignal ||
          err instanceof ResumeSignal
        ) {
          throw err;
        }
        const runtimeErr =
          err instanceof VbaRuntimeError
            ? new VbaRuntimeError(
                err.message,
                err.line,
                err.errNumber,
                err.source ?? procName,
                err.moduleKey ?? modKey,
                err.moduleName ?? modName
              )
            : new VbaRuntimeError(
                err instanceof Error ? err.message : 'Unexpected runtime error.',
                lineNum,
                undefined,
                procName,
                modKey,
                modName
              );
        if (errCtx.mode === 'resume_next') {
          setErr(runtimeErr, procName);
          i = nextAfterStmt;
          continue;
        }
        if (errCtx.mode === 'goto' && !errCtx.inHandler && errCtx.label) {
          if (blockDepth > 0) {
            throw runtimeErr;
          }
          setErr(runtimeErr, procName);
          errCtx.inHandler = true;
          errCtx.lastErrorLineIdx = i;
          errCtx.lastErrorNextIdx = nextAfterStmt;
          throw new ErrorGoToSignal(errCtx.label);
        }
        throw runtimeErr;
      }
    }
  };

  const evalRaiseArgs = (
    tokens: VbaToken[],
    lineNum: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[]
  ): VbaValue[] => {
    const args: VbaValue[] = [];
    let start = 0;
    let depth = 0;
    for (let i = 0; i <= tokens.length; i++) {
      if (i === tokens.length || (tokens[i].value === ',' && depth === 0)) {
        const slice = tokens.slice(start, i);
        args.push(slice.length > 0 ? evalExpr(slice, lineNum, env, withStack) : null);
        start = i + 1;
      } else if (tokens[i].value === '(') depth++;
      else if (tokens[i].value === ')') depth--;
    }
    return args;
  };

  const executeSingleStatement = (
    tokens: VbaToken[],
    lineNum: number,
    env: Map<string, VbaValue>,
    withStack: VbaValue[],
    errCtx: ProcErrorState
  ) => {
    if (tokens.length === 0) return;

    // Split on top-level ':'
    const colIdx = findTopLevelToken(tokens, ':');
    if (colIdx !== -1) {
      executeSingleStatement(tokens.slice(0, colIdx), lineNum, env, withStack, errCtx);
      executeSingleStatement(tokens.slice(colIdx + 1), lineNum, env, withStack, errCtx);
      return;
    }

    const w0 = tokens[0].value.toLowerCase();
    const w1 = tokens[1]?.value.toLowerCase() ?? '';
    const w2 = tokens[2]?.value.toLowerCase() ?? '';

    // On Error Resume Next | On Error GoTo 0 | On Error GoTo -1 | On Error GoTo Label
    if (w0 === 'on' && w1 === 'error') {
      if (w2 === 'resume' && tokens[3]?.value.toLowerCase() === 'next') {
        errCtx.mode = 'resume_next';
        errCtx.label = undefined;
        errCtx.inHandler = false;
        clearErr();
        return;
      }
      if (w2 === 'goto') {
        const targetTok = tokens[3];
        if (!targetTok) {
          throw new VbaRuntimeError('Expected label, 0, or -1 after "On Error GoTo".', lineNum);
        }
        if (targetTok.value === '0') {
          errCtx.mode = 'default';
          errCtx.label = undefined;
          errCtx.inHandler = false;
          clearErr();
          return;
        }
        if (targetTok.value === '-' && tokens[4]?.value === '1') {
          errCtx.inHandler = false;
          clearErr();
          return;
        }
        errCtx.mode = 'goto';
        errCtx.label = targetTok.value.toLowerCase();
        errCtx.inHandler = false;
        clearErr();
        return;
      }
      throw new VbaRuntimeError('Unsupported On Error syntax. Use "On Error Resume Next" or "On Error GoTo <Label|0|-1>".', lineNum);
    }

    // Resume | Resume Next | Resume <Label>
    if (w0 === 'resume') {
      if (tokens.length === 1) {
        throw new ResumeSignal('current', undefined, lineNum);
      }
      if (w1 === 'next') {
        throw new ResumeSignal('next', undefined, lineNum);
      }
      throw new ResumeSignal('label', w1, lineNum);
    }

    // Err.Raise num, [source], [description] (statement form without parens)
    if (w0 === 'err' && tokens[1]?.value === '.' && w2 === 'raise' && tokens[3]?.value !== '(') {
      const args = evalRaiseArgs(tokens.slice(3), lineNum, env, withStack);
      const raiseNum = Math.trunc(toNumber(args[0] ?? 1004));
      const raiseSrc =
        args[1] !== undefined && args[1] !== null && toStr(args[1]) !== ''
          ? toStr(args[1])
          : 'VBAProject';
      const raiseDesc =
        args[2] !== undefined && args[2] !== null && toStr(args[2]) !== ''
          ? toStr(args[2])
          : `Run-time error '${raiseNum}'`;
      throw new VbaRuntimeError(raiseDesc, lineNum, raiseNum, raiseSrc);
    }

    // Debug.Print ...
    if (w0 === 'debug' && tokens[1]?.value === '.' && w2 === 'print') {
      const val = evalExpr(tokens.slice(3), lineNum, env, withStack);
      logs.push({
        id: `print-${logs.length}-${Date.now()}`,
        type: 'print',
        line: lineNum,
        message: toStr(val),
      });
      return;
    }

    // MsgBox "text" (without parens)
    if (w0 === 'msgbox' && tokens[1]?.value !== '(') {
      const commaIdx = findTopLevelToken(tokens, ',');
      const exprSlice = commaIdx !== -1 ? tokens.slice(1, commaIdx) : tokens.slice(1);
      const val = evalExpr(exprSlice, lineNum, env, withStack);
      logs.push({
        id: `msg-${logs.length}-${Date.now()}`,
        type: 'msgbox',
        line: lineNum,
        message: toStr(val),
      });
      return;
    }

    // Set x = expr / Let x = expr
    const cleanTokens = w0 === 'set' || w0 === 'let' ? tokens.slice(1) : tokens;

    // Assignment: LHS = RHS (top-level '=')
    const eqIdx = findTopLevelToken(cleanTokens, '=');
    if (eqIdx !== -1) {
      executeAssignment(
        cleanTokens.slice(0, eqIdx),
        cleanTokens.slice(eqIdx + 1),
        lineNum,
        env,
        withStack
      );
      return;
    }

    // Call [ModuleName.]SubName arg1, arg2
    const stmtToks = w0 === 'call' ? tokens.slice(1) : tokens;
    const firstKey = stmtToks[0]?.value.toLowerCase();

    // Qualified cross-module call: Module2.HelperSub ... or Call Module2.HelperSub(a, b)
    if (stmtToks.length >= 3 && stmtToks[1]?.value === '.' && modulesByKey.has(firstKey)) {
      const targetMod = modulesByKey.get(firstKey)!;
      const targetProcName = stmtToks[2].value.toLowerCase();
      const targetProc = targetMod.procedures.get(targetProcName);
      if (!targetProc) {
        throw new VbaRuntimeError(
          `Sub or Function "${stmtToks[2].value}" not found in module "${targetMod.displayName}".`,
          lineNum
        );
      }
      if (targetProc.visibility === 'private' && targetProc.moduleKey !== currentModuleKey) {
        throw new VbaRuntimeError(
          `Cannot call Private ${targetProc.kind === 'sub' ? 'Sub' : 'Function'} "${targetProc.displayName}" in ${targetMod.displayName}.`,
          lineNum
        );
      }
      const argSlice =
        stmtToks[3]?.value === '(' ? stmtToks.slice(4, -1) : stmtToks.slice(3);
      const args = evalArgTokens(argSlice, lineNum, env, withStack);
      runProcedure(targetProc, args);
      return;
    }

    const userProc = resolveProcedure(firstKey, currentModuleKey);
    if (userProc) {
      const argSlice =
        stmtToks[1]?.value === '(' ? stmtToks.slice(2, -1) : stmtToks.slice(1);
      const args = evalArgTokens(argSlice, lineNum, env, withStack);
      runProcedure(userProc, args);
      return;
    }

    // Expression call (e.g. Range("A1:C1").Merge, Err.Clear, .ClearContents or .Select)
    evalExpr(stmtToks, lineNum, env, withStack, true);
  };

  try {
    // Initialize module-level / global Const expressions before running targetSub
    for (const init of pendingConstInits) {
      const prevMod = currentModuleKey;
      currentModuleKey = init.mod.key;
      try {
        init.slot.value = evalExpr(init.initTokens, init.lineNum, new Map(), []);
      } finally {
        currentModuleKey = prevMod;
      }
    }

    runProcedure(targetSub, []);
    sheets = recalculateSheets(sheets);

    const durationMs = Math.max(1, Math.round(performance.now() - startTime));
    return {
      sheets,
      activeSheetId,
      selectedRange,
      result: {
        status: 'success',
        headline: `${targetSub.displayName} ran successfully`,
        detail:
          changedCells.size > 0
            ? `Your spreadsheet is up to date (${changedCells.size} cell${changedCells.size === 1 ? '' : 's'} updated).`
            : 'Your spreadsheet is up to date.',
        durationMs,
        logs,
        changedCellsCount: changedCells.size,
        executedSubName: targetSub.displayName,
      },
    };
  } catch (err) {
    const runtimeErr =
      err instanceof VbaRuntimeError
        ? err
        : new VbaRuntimeError(err instanceof Error ? err.message : 'Unexpected runtime error.', 1);

    const isOtherMod = Boolean(runtimeErr.moduleKey && runtimeErr.moduleKey !== activeMod.key);
    const displayMsg =
      isOtherMod && runtimeErr.moduleName
        ? `[${runtimeErr.moduleName}] ${runtimeErr.message}`
        : runtimeErr.message;

    return makeErrorResult(
      input,
      startTime,
      isOtherMod ? 1 : runtimeErr.line,
      displayMsg,
      logs
    );
  }
}

function makeErrorResult(
  input: RunMacroInput,
  startTime: number,
  line: number,
  message: string,
  priorLogs: ExecutionLogEntry[] = []
): RunMacroOutput {
  return {
    sheets: input.sheets,
    activeSheetId: input.activeSheetId,
    selectedRange: input.selectedRange,
    result: {
      status: 'error',
      headline: `Error on line ${line}`,
      detail: message,
      durationMs: Math.max(1, Math.round(performance.now() - startTime)),
      logs: [
        ...priorLogs,
        {
          id: `err-${Date.now()}`,
          type: 'error',
          line,
          message: `Line ${line}: ${message}`,
        },
      ],
      changedCellsCount: 0,
      errorLine: line,
    },
  };
}

function findTopLevelToken(tokens: VbaToken[], target: string): number {
  let depth = 0;
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i].value === '(') depth++;
    else if (tokens[i].value === ')') depth--;
    else if (depth === 0 && tokens[i].value === target) return i;
  }
  return -1;
}

function findTopLevelKeyword(tokens: VbaToken[], kw: string, fromIdx = 0): number {
  let depth = 0;
  for (let i = fromIdx; i < tokens.length; i++) {
    if (tokens[i].value === '(') depth++;
    else if (tokens[i].value === ')') depth--;
    else if (depth === 0 && tokens[i].value.toLowerCase() === kw) return i;
  }
  return -1;
}

function splitByDotsAtTopLevel(tokens: VbaToken[]): VbaToken[][] {
  const parts: VbaToken[][] = [];
  let start = 0;
  let depth = 0;
  for (let i = 0; i <= tokens.length; i++) {
    if (i === tokens.length || (tokens[i].value === '.' && depth === 0)) {
      parts.push(tokens.slice(start, i));
      start = i + 1;
    } else if (tokens[i].value === '(') depth++;
    else if (tokens[i].value === ')') depth--;
  }
  return parts;
}

function findMatchingEnd(
  lines: ExecLine[],
  startIdx: number,
  maxIdx: number,
  openWord: string,
  closePair: [string, string]
): number {
  let depth = 1;
  for (let i = startIdx + 1; i <= maxIdx; i++) {
    const toks = lines[i].tokens;
    if (toks.length === 0) continue;
    const w0 = toks[0].value.toLowerCase();
    const w1 = toks[1]?.value.toLowerCase() ?? '';
    if (w0 === openWord) depth++;
    else if (w0 === closePair[0] && w1 === closePair[1]) {
      depth--;
      if (depth === 0) return i;
    }
  }
  throw new VbaRuntimeError(
    `Missing "${closePair[0]} ${closePair[1]}" for block on line ${lines[startIdx].lineNum}.`,
    lines[startIdx].lineNum
  );
}

function findMatchingForNext(lines: ExecLine[], startIdx: number, maxIdx: number): number {
  let depth = 1;
  for (let i = startIdx + 1; i <= maxIdx; i++) {
    const toks = lines[i].tokens;
    if (toks.length === 0) continue;
    const w0 = toks[0].value.toLowerCase();
    if (w0 === 'for') depth++;
    else if (w0 === 'next') {
      depth--;
      if (depth === 0) return i;
    }
  }
  throw new VbaRuntimeError(`Missing "Next" for For loop on line ${lines[startIdx].lineNum}.`, lines[startIdx].lineNum);
}

function findMatchingDoLoop(lines: ExecLine[], startIdx: number, maxIdx: number): number {
  let depth = 1;
  for (let i = startIdx + 1; i <= maxIdx; i++) {
    const toks = lines[i].tokens;
    if (toks.length === 0) continue;
    const w0 = toks[0].value.toLowerCase();
    if (w0 === 'do') depth++;
    else if (w0 === 'loop') {
      depth--;
      if (depth === 0) return i;
    }
  }
  throw new VbaRuntimeError(`Missing "Loop" for Do loop on line ${lines[startIdx].lineNum}.`, lines[startIdx].lineNum);
}

function parseIfBranches(lines: ExecLine[], startIdx: number, maxIdx: number) {
  let depth = 1;
  let curHeader = startIdx;
  let curCond: VbaToken[] | null = lines[startIdx].tokens.slice(
    1,
    lines[startIdx].tokens.findIndex((t) => t.value.toLowerCase() === 'then')
  );
  const cases: Array<{
    headerLineIdx: number;
    condTokens: VbaToken[] | null;
    bodyStart: number;
    bodyEnd: number;
  }> = [];

  for (let i = startIdx + 1; i <= maxIdx; i++) {
    const toks = lines[i].tokens;
    if (toks.length === 0) continue;
    const w0 = toks[0].value.toLowerCase();
    const w1 = toks[1]?.value.toLowerCase() ?? '';

    if (w0 === 'if') {
      const thenIdx = toks.findIndex((t) => t.value.toLowerCase() === 'then');
      if (thenIdx === toks.length - 1) depth++;
    } else if ((w0 === 'end' && w1 === 'if') || w0 === 'endif') {
      depth--;
      if (depth === 0) {
        cases.push({
          headerLineIdx: curHeader,
          condTokens: curCond,
          bodyStart: curHeader + 1,
          bodyEnd: i - 1,
        });
        return { cases, endIfIdx: i };
      }
    } else if (depth === 1 && w0 === 'elseif') {
      cases.push({
        headerLineIdx: curHeader,
        condTokens: curCond,
        bodyStart: curHeader + 1,
        bodyEnd: i - 1,
      });
      curHeader = i;
      const thenIdx = toks.findIndex((t) => t.value.toLowerCase() === 'then');
      curCond = toks.slice(1, thenIdx);
    } else if (depth === 1 && w0 === 'else') {
      cases.push({
        headerLineIdx: curHeader,
        condTokens: curCond,
        bodyStart: curHeader + 1,
        bodyEnd: i - 1,
      });
      curHeader = i;
      curCond = null;
    }
  }

  throw new VbaRuntimeError(`Missing "End If" for If block on line ${lines[startIdx].lineNum}.`, lines[startIdx].lineNum);
}

function parseSelectCases(lines: ExecLine[], startIdx: number, endSelectIdx: number) {
  const cases: Array<{
    headerIdx: number;
    isElse: boolean;
    matchExprs: VbaToken[][];
    bodyStart: number;
    bodyEnd: number;
  }> = [];

  let depth = 1;
  let current: {
    headerIdx: number;
    isElse: boolean;
    matchExprs: VbaToken[][];
  } | null = null;

  for (let i = startIdx + 1; i < endSelectIdx; i++) {
    const toks = lines[i].tokens;
    if (toks.length === 0) continue;
    const w0 = toks[0].value.toLowerCase();
    const w1 = toks[1]?.value.toLowerCase() ?? '';

    if (w0 === 'select' && w1 === 'case') depth++;
    else if (w0 === 'end' && w1 === 'select') depth--;
    else if (depth === 1 && w0 === 'case') {
      if (current) {
        cases.push({
          ...current,
          bodyStart: current.headerIdx + 1,
          bodyEnd: i - 1,
        });
      }
      if (w1 === 'else') {
        current = { headerIdx: i, isElse: true, matchExprs: [] };
      } else {
        const exprParts: VbaToken[][] = [];
        let start = 1;
        let pDepth = 0;
        for (let k = 1; k <= toks.length; k++) {
          if (k === toks.length || (toks[k].value === ',' && pDepth === 0)) {
            exprParts.push(toks.slice(start, k));
            start = k + 1;
          } else if (toks[k].value === '(') pDepth++;
          else if (toks[k].value === ')') pDepth--;
        }
        current = { headerIdx: i, isElse: false, matchExprs: exprParts };
      }
    }
  }

  if (current) {
    cases.push({
      ...current,
      bodyStart: current.headerIdx + 1,
      bodyEnd: endSelectIdx - 1,
    });
  }

  return cases;
}

function compareVba(a: string | number | boolean | null, b: string | number | boolean | null, op: string): boolean {
  const numA = typeof a === 'number' ? a : Number(a);
  const numB = typeof b === 'number' ? b : Number(b);
  const bothNum =
    a !== null &&
    b !== null &&
    a !== '' &&
    b !== '' &&
    typeof a !== 'boolean' &&
    typeof b !== 'boolean' &&
    Number.isFinite(numA) &&
    Number.isFinite(numB);

  const l = bothNum ? numA : String(a ?? '').toLowerCase();
  const r = bothNum ? numB : String(b ?? '').toLowerCase();

  switch (op) {
    case '=':
      return l === r;
    case '<>':
      return l !== r;
    case '<':
      return l < r;
    case '<=':
      return l <= r;
    case '>':
      return l > r;
    case '>=':
      return l >= r;
    default:
      return false;
  }
}
