const STORAGE_KEY = 'field_inspection_report_v1';
const JSON_EXPORT_SCHEMA = 'pea_field_inspection_report';
const JSON_EXPORT_VERSION = 1;
const SHEETS_WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbwnUmKEVzsb6UMoEb80a4j0Zsp9r1A51bCqUWpRHQ2I1vGFeoPKbo6z6IFyQdB7_PVU/exec';
const PDFJS_CDN_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
const PDFJS_WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

const SUPPORTED_UNITS = ['μΩ', 'mΩ', 'Ω', 'kΩ', 'MΩ', 'GΩ'];
const TR_SUPPORTED_UNITS = ['µΩ', 'Ω', 'kΩ', 'MΩ', 'GΩ', 'TΩ'];
const UNIT_TOKEN_PATTERN = '(?:μ\\s*Ω|µ\\s*Ω|u\\s*Ω|m\\s*Ω|k\\s*Ω|M\\s*Ω|G\\s*Ω|T\\s*Ω|Ω|kOhm|MOhm|GOhm|TOhm|Ohm)';

const CAP_SHEET_START_ROW = 30; // แถวแรกของ Step ในชีต Cap1 คือแถวที่ 30 (C30, F30, ...)

// ค่าเริ่มต้นของตารางหัวข้อที่ 1/2: Circuit Breaker Contact Resistance (หน้า 2)
// คงค่า Test Current (100 A) และ Time (60 s) ตามมาตรฐานการทดสอบ โดยไม่ใส่ Remark อัตโนมัติทับค่าว่างจากชีต
const DEFAULT_CB_CONTACT_FIELDS = {
  cb_c1_a: '100',
  cb_c1_t: '60',
  cb_c1_r: '',
  cb_c1_rem: '',
  cb_c2_a: '100',
  cb_c2_t: '60',
  cb_c2_r: '',
  cb_c2_rem: '',
  cb_c3_a: '100',
  cb_c3_t: '60',
  cb_c3_r: '',
  cb_c3_rem: ''
};

// ค่าพื้นฐานของตาราง Power Cable Insulation Resistance Measurement (หน้า 3)
const DEFAULT_CABLE_POINT_FIELDS = {
  cab_r1_c1: 'Phase A to G',
  cab_r2_c1: 'Phase B to G',
  cab_r3_c1: 'Phase C to G'
};

// ค่าเริ่มต้นส่วน Responsibility ให้แสดงเป็นค่าว่างทุกหน้า (Tested by / Checked by / Witnessed by)
const RESPONSIBILITY_PREFIXES = ['p1', 'p2', 'p3', 'tr1', 'tr2'];
const DEFAULT_RESPONSIBILITY_FIELDS = RESPONSIBILITY_PREFIXES.reduce((acc, prefix) => {
  acc[`${prefix}_t_comp`] = '';
  acc[`${prefix}_c_comp`] = '';
  acc[`${prefix}_w_comp`] = '';
  acc[`${prefix}_t_name`] = '';
  acc[`${prefix}_c_name`] = '';
  acc[`${prefix}_w_name`] = '';
  acc[`${prefix}_t_date`] = '';
  acc[`${prefix}_c_date`] = '';
  acc[`${prefix}_w_date`] = '';
  return acc;
}, {});

// ค่าพื้นฐานช่อง Remark และค่ามาตรฐานของหน้า 4-5 (TR) ให้ตรงกับชีต TR2
// ไม่กำหนดค่า Test Voltage (tr_ins_v1, tr_ins_v2, tr_ins_v3) อัตโนมัติ เพื่อให้กรอกเองแยกอิสระต่อแถว
const DEFAULT_TR_REMARK_FIELDS = {
  // หัวข้อ 1: Visual Inspection เว้นช่อง Remark ว่างไว้ให้กรอกข้อมูลเพิ่มเติมเอง
  tr_rem1: '',
  tr_rem2: '',
  tr_rem3: '',
  tr_rem4: '',
  tr_rem5: '',
  tr_rem6: '',
  tr_rem7: '',
  tr_rem8: '',
  // หัวข้อ 2: Insulation Resistance Measurement (เว้น tr_ins_v1..3 ให้กรอกเอง)
  tr_ins_v1: '',
  tr_ins_v2: '',
  tr_ins_v3: '',
  tr_ins_rem: 'Should be > 1 GΩ',
  // หัวข้อ 3: Earthing Resistance Measurement
  tr_earth_rem: 'RE Should be < 5 Ω',
  // หัวข้อ 4: Oil Insulation Testing
  tr_oil_rem: 'Should be > 32 kV/2.5mm.'
};

const TR_INS_VOLTAGE_FIELDS = ['tr_ins_v1', 'tr_ins_v2', 'tr_ins_v3'];

let trOilMerged = false;
let sheetSetSnapshots = { '1': null, '2': null };
let activeSheetSetKey = '1';

function normalizeSheetSetKey(rawSet) {
  const s = String(rawSet || '1').trim().toLowerCase();
  return (s === '2' || s.endsWith('2')) ? '2' : '1';
}

// ทำความสะอาดค่าที่ดึงจาก Google Sheets: ป้องกันค่า Boolean (TRUE/FALSE) หลุดเข้าช่องข้อความ และลบโคลอนซ้ำ (::)
function sanitizeGoogleSheetText(val) {
  if (val === null || val === undefined || typeof val === 'boolean') return '';
  const str = String(val).trim();
  if (!str) return '';
  if (/^(?:true|false)$/i.test(str)) return '';
  return str.replace(/::+/g, ':').trim();
}

// กรองค่าหน่วยที่ติดมาจากคอลัมน์หน่วยในชีต (เช่น Hz, V, A) ออกจากช่องกรอกค่าของ Power Factor Controller
const PFC_UNIT_ONLY_FIELDS = ['pfc_freq', 'pfc_volt', 'pfc_ct'];
function sanitizePfcFieldValue(fieldKey, val) {
  const cleaned = sanitizeGoogleSheetText(val);
  if (!cleaned) return '';
  if (PFC_UNIT_ONLY_FIELDS.includes(fieldKey) && /^(?:Hz|V|A|kVar|Ohm|µF\/Phase|μF\/Phase)$/i.test(cleaned)) {
    return '';
  }
  return cleaned;
}

function applyDefaultCbContactValues(preserveExistingResult = true) {
  Object.entries(DEFAULT_CB_CONTACT_FIELDS).forEach(([key, defaultVal]) => {
    const el = document.querySelector(`[data-field="${key}"]`);
    if (!el) return;
    if (key.endsWith('_r') || key.endsWith('_rem')) {
      if (!preserveExistingResult) el.value = '';
    } else {
      if (preserveExistingResult && String(el.value || '').trim() !== '') return;
      el.value = defaultVal;
    }
  });
}

function applyDefaultCablePointValues(preserveExisting = true) {
  Object.entries(DEFAULT_CABLE_POINT_FIELDS).forEach(([key, defaultVal]) => {
    const el = document.querySelector(`[data-field="${key}"]`);
    if (!el) return;
    if (preserveExisting && String(el.value || '').trim() !== '') return;
    el.value = defaultVal;
  });
}

function applyDefaultResponsibilityValues(preserveExisting = true) {
  Object.entries(DEFAULT_RESPONSIBILITY_FIELDS).forEach(([key, defaultVal]) => {
    const el = document.querySelector(`[data-field="${key}"]`);
    if (!el) return;
    if (preserveExisting && String(el.value || '').trim() !== '') return;
    el.value = defaultVal;
  });
}

function applyDefaultTrStaticValues(preserveExisting = true, clearTestVoltages = false) {
  Object.entries(DEFAULT_TR_REMARK_FIELDS).forEach(([key, defaultVal]) => {
    const el = document.querySelector(`[data-field="${key}"]`);
    if (!el) return;
    if (TR_INS_VOLTAGE_FIELDS.includes(key)) {
      if (clearTestVoltages) {
        el.value = '';
      } else if (!preserveExisting) {
        el.value = '';
      }
      return;
    }
    if (preserveExisting && String(el.value || '').trim() !== '') return;
    el.value = defaultVal;
  });
  document.querySelectorAll('#page-4 select.ins-unit-select').forEach(sel => {
    if (preserveExisting && sel.value) return;
    const fieldName = sel.dataset.field || '';
    sel.value = fieldName.startsWith('tr_earth_') ? 'Ω' : 'GΩ';
  });
}

function getDefaultStepExpectedFormula(rowIndex) {
  const sheetRow = CAP_SHEET_START_ROW + rowIndex;
  return `=IF(C${sheetRow}<>"",$D$16*3/2,"")`;
}

function createDefaultCapRow(index, stepLabel = '') {
  return {
    step: stepLabel,
    ab: '',
    bc: '',
    ca: '',
    expectedCap: '',
    expectedFormula: getDefaultStepExpectedFormula(index),
    mccbPass: false,
    mccbFail: false,
    magPass: false,
    magFail: false,
    remark: ''
  };
}

// ข้อมูลตั้งต้นตาราง Capacitance Measurement (หน้า 1) — แยกอิสระแต่ละ Step พร้อมสูตรของแต่ละแถว
const DEFAULT_CAP_ROWS = [
  createDefaultCapRow(0, '1.'),
  createDefaultCapRow(1, '2.'),
  createDefaultCapRow(2, '3.'),
  createDefaultCapRow(3, '4.'),
  createDefaultCapRow(4, ''),
  createDefaultCapRow(5, '')
];

let capRowsData = JSON.parse(JSON.stringify(DEFAULT_CAP_ROWS));
let expectedCapValue = '';
let lastExtractedPdfPages = null;
let pendingPdfApplyPayload = null;

// ================= REMARK AUTO-RESIZE (SCREEN ONLY) =================
function autoResizeRemarkTextareas() {
  const textareas = document.querySelectorAll('textarea.remark-auto-textarea, textarea.tr-merged-remark, textarea.tr-oil-merged-textarea');
  textareas.forEach(ta => {
    const minH = ta.classList.contains('tr-oil-merged-textarea')
      ? 120
      : (ta.classList.contains('tr-merged-remark') ? 54 : 20);
    ta.style.height = 'auto';
    const nextHeight = Math.max(minH, ta.scrollHeight || 0);
    ta.style.height = `${nextHeight}px`;
  });
}

// ================= CAPACITOR & SUMMARY FORMULA ENGINE (GOOGLE SHEETS COMPATIBLE, NO EVAL) =================
const DEFAULT_CAP_FORMULAS = {
  cap_curr: '=(D10*1000)/(SQRT(3)*D13)/SQRT(3)',
  cap_react: '=D13/D14',
  cap_cap: '=(D10*1000)/(3*(D13^2)*2*PI()*D12)/0.000001',
  cap_max_lim: '=$D$16*1.5*1.1',
  cap_min_lim: '=$D$16*1.5*0.95'
};

const FORMULA_FIELD_META = {
  cap_curr: { cell: 'D14', label: 'Rated normal current (A)' },
  cap_react: { cell: 'D15', label: 'Capacitive Reactance (Ohm)' },
  cap_cap: { cell: 'D16', label: 'Rated Capacitance (µF/Phase)' },
  cap_max_lim: { cell: 'D43', label: 'ขอบเขตด้านบน +10% (MicroFarad)' },
  cap_min_lim: { cell: 'F43', label: 'ขอบเขตด้านล่าง -5% (MicroFarad)' }
};

let capFormulas = { ...DEFAULT_CAP_FORMULAS };
let activeFormulaField = null;

function parseNumericInput(val) {
  if (val === null || val === undefined) return NaN;
  const cleaned = String(val).replace(/,/g, '').trim();
  if (!cleaned) return NaN;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : NaN;
}

function splitTopLevelCommas(str) {
  const args = [];
  let depth = 0;
  let inSingle = false;
  let inDouble = false;
  let cur = '';

  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    const prev = i > 0 ? str[i - 1] : '';
    if (ch === "'" && !inDouble && prev !== '\\') {
      inSingle = !inSingle;
      cur += ch;
    } else if (ch === '"' && !inSingle && prev !== '\\') {
      inDouble = !inDouble;
      cur += ch;
    } else if (!inSingle && !inDouble) {
      if (ch === '(') {
        depth++;
        cur += ch;
      } else if (ch === ')') {
        depth = Math.max(0, depth - 1);
        cur += ch;
      } else if (ch === ',' && depth === 0) {
        args.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    } else {
      cur += ch;
    }
  }
  if (cur.trim() !== '' || args.length > 0) {
    args.push(cur.trim());
  }
  return args;
}

function findMatchingParen(str, openParenIdx) {
  let depth = 0;
  let inSingle = false;
  let inDouble = false;

  for (let i = openParenIdx; i < str.length; i++) {
    const ch = str[i];
    const prev = i > 0 ? str[i - 1] : '';
    if (ch === "'" && !inDouble && prev !== '\\') inSingle = !inSingle;
    else if (ch === '"' && !inSingle && prev !== '\\') inDouble = !inDouble;
    else if (!inSingle && !inDouble) {
      if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) return i;
      }
    }
  }
  return -1;
}

function unquoteSheetLiteral(token) {
  const t = String(token || '').trim();
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1);
  }
  return t;
}

function evalIfCondition(condExpr, vars) {
  const trimmed = String(condExpr || '').trim();
  const cmpMatch = trimmed.match(/^(.+?)\s*(<>|!=|<=|>=|=|<|>)\s*(.+)$/);
  if (cmpMatch) {
    const leftRaw = unquoteSheetLiteral(cmpMatch[1].trim());
    const op = cmpMatch[2];
    const rightRaw = unquoteSheetLiteral(cmpMatch[3].trim());

    const leftVal = resolveConditionOperand(leftRaw, vars);
    const rightVal = resolveConditionOperand(rightRaw, vars);

    const leftNum = Number(leftVal);
    const rightNum = Number(rightVal);
    const bothNumeric = leftVal !== '' && rightVal !== '' && Number.isFinite(leftNum) && Number.isFinite(rightNum);

    switch (op) {
      case '<>':
      case '!=':
        return bothNumeric ? leftNum !== rightNum : String(leftVal) !== String(rightVal);
      case '=':
        return bothNumeric ? leftNum === rightNum : String(leftVal) === String(rightVal);
      case '<=':
        return bothNumeric ? leftNum <= rightNum : String(leftVal) <= String(rightVal);
      case '>=':
        return bothNumeric ? leftNum >= rightNum : String(leftVal) >= String(rightVal);
      case '<':
        return bothNumeric ? leftNum < rightNum : String(leftVal) < String(rightVal);
      case '>':
        return bothNumeric ? leftNum > rightNum : String(leftVal) > String(rightVal);
      default:
        return false;
    }
  }
  const num = Number(evaluateMathExpression(trimmed, vars));
  return Boolean(num);
}

function resolveConditionOperand(rawOperand, vars) {
  if (rawOperand === '') return '';
  if (Object.prototype.hasOwnProperty.call(vars, rawOperand)) {
    const v = vars[rawOperand];
    return v === undefined || v === null || Number.isNaN(v) ? '' : v;
  }
  const upperKey = Object.keys(vars).find(k => k.toLowerCase() === rawOperand.toLowerCase());
  if (upperKey) {
    const v = vars[upperKey];
    return v === undefined || v === null || Number.isNaN(v) ? '' : v;
  }
  return rawOperand;
}

function tokenizeMathFormula(expr) {
  const tokens = [];
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];

    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    if (/[0-9.]/.test(ch)) {
      const numMatch = expr.slice(i).match(/^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/);
      if (!numMatch) {
        throw new Error(`รูปแบบตัวเลขไม่ถูกต้องใกล้ตำแหน่งที่ ${i + 1}`);
      }
      const numVal = Number(numMatch[0]);
      if (!Number.isFinite(numVal)) {
        throw new Error(`ตัวเลขไม่ถูกต้อง: ${numMatch[0]}`);
      }
      tokens.push({ type: 'NUMBER', value: numVal });
      i += numMatch[0].length;
      continue;
    }

    if (/[a-zA-Z_]/.test(ch)) {
      const idMatch = expr.slice(i).match(/^[a-zA-Z_][a-zA-Z0-9_]*/);
      tokens.push({ type: 'IDENT', value: idMatch[0] });
      i += idMatch[0].length;
      continue;
    }

    if (ch === '(') {
      tokens.push({ type: 'LPAREN', value: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'RPAREN', value: ')' });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'COMMA', value: ',' });
      i++;
      continue;
    }
    if (['+', '-', '*', '/', '^'].includes(ch)) {
      tokens.push({ type: 'OP', value: ch });
      i++;
      continue;
    }

    throw new Error(`พบอักขระที่ไม่รองรับในสูตร: "${ch}"`);
  }

  return tokens;
}

function evaluateMathExpression(exprStr, vars) {
  let expr = String(exprStr || '').trim();
  if (!expr) return null;

  expr = expr.replace(/\$/g, '');

  const normalizedVars = new Map();
  Object.keys(vars || {}).forEach(key => {
    const cleanKey = key.replace(/\$/g, '').toUpperCase();
    normalizedVars.set(cleanKey, vars[key]);
  });

  const tokens = tokenizeMathFormula(expr);
  if (!tokens.length) return null;

  let pos = 0;
  let hasMissingVariable = false;

  const peek = () => tokens[pos] || null;
  const consume = () => tokens[pos++] || null;

  function parseExpression() {
    let left = parseTerm();
    while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
      const op = consume().value;
      const right = parseTerm();
      if (hasMissingVariable || left === null || right === null) {
        hasMissingVariable = true;
        left = null;
      } else {
        left = op === '+' ? left + right : left - right;
      }
    }
    return left;
  }

  function parseTerm() {
    let left = parsePower();
    while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
      const op = consume().value;
      const right = parsePower();
      if (hasMissingVariable || left === null || right === null) {
        hasMissingVariable = true;
        left = null;
      } else if (op === '/') {
        if (right === 0) return null;
        left = left / right;
      } else {
        left = left * right;
      }
    }
    return left;
  }

  function parsePower() {
    let base = parseUnary();
    if (peek() && peek().type === 'OP' && peek().value === '^') {
      consume();
      const exp = parsePower();
      if (hasMissingVariable || base === null || exp === null) {
        hasMissingVariable = true;
        return null;
      }
      return Math.pow(base, exp);
    }
    return base;
  }

  function parseUnary() {
    if (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
      const op = consume().value;
      const val = parseUnary();
      if (hasMissingVariable || val === null) {
        hasMissingVariable = true;
        return null;
      }
      return op === '-' ? -val : val;
    }
    return parsePrimary();
  }

  function parsePrimary() {
    const tok = peek();
    if (!tok) {
      throw new Error('นิพจน์ในสูตรไม่สมบูรณ์');
    }

    if (tok.type === 'NUMBER') {
      consume();
      return tok.value;
    }

    if (tok.type === 'LPAREN') {
      consume();
      const val = parseExpression();
      const closeTok = consume();
      if (!closeTok || closeTok.type !== 'RPAREN') {
        throw new Error('วงเล็บปิด ")" ไม่ครบถ้วน');
      }
      return val;
    }

    if (tok.type === 'IDENT') {
      const ident = consume().value.toUpperCase();

      if (peek() && peek().type === 'LPAREN') {
        consume();
        const args = [];
        if (peek() && peek().type !== 'RPAREN') {
          args.push(parseExpression());
          while (peek() && peek().type === 'COMMA') {
            consume();
            args.push(parseExpression());
          }
        }
        const closeTok = consume();
        if (!closeTok || closeTok.type !== 'RPAREN') {
          throw new Error(`วงเล็บปิดของฟังก์ชัน ${ident} ไม่ครบถ้วน`);
        }

        if (ident === 'PI') {
          if (args.length !== 0) throw new Error('ฟังก์ชัน PI() ไม่รับอาร์กิวเมนต์');
          return Math.PI;
        }
        if (ident === 'SQRT') {
          if (args.length !== 1) throw new Error('ฟังก์ชัน SQRT() ต้องมีค่าภายใน 1 ค่า');
          if (hasMissingVariable || args[0] === null) {
            hasMissingVariable = true;
            return null;
          }
          if (args[0] < 0) throw new Error('ไม่สามารถหาค่ารากที่สองของจำนวนติดลบได้');
          return Math.sqrt(args[0]);
        }
        if (ident === 'ABS') {
          if (args.length !== 1) throw new Error('ฟังก์ชัน ABS() ต้องมีค่าภายใน 1 ค่า');
          if (hasMissingVariable || args[0] === null) {
            hasMissingVariable = true;
            return null;
          }
          return Math.abs(args[0]);
        }
        if (ident === 'ROUND') {
          if (args.length < 1 || args.length > 2) throw new Error('ฟังก์ชัน ROUND() รับ 1 หรือ 2 อาร์กิวเมนต์');
          if (hasMissingVariable || args[0] === null) {
            hasMissingVariable = true;
            return null;
          }
          const digits = args.length === 2 && args[1] !== null ? Math.trunc(args[1]) : 0;
          const factor = Math.pow(10, digits);
          return Math.round(args[0] * factor) / factor;
        }

        throw new Error(`ไม่รองรับฟังก์ชัน "${ident}"`);
      }

      if (!normalizedVars.has(ident)) {
        throw new Error(`ไม่รู้จักตัวแปรหรือเซลล์ "${ident}"`);
      }
      const rawVal = normalizedVars.get(ident);
      if (rawVal === '' || rawVal === undefined || rawVal === null || !Number.isFinite(Number(rawVal))) {
        hasMissingVariable = true;
        return null;
      }
      return Number(rawVal);
    }

    throw new Error(`พบโทเค็นที่ไม่ถูกต้องในสูตร: "${tok.value}"`);
  }

  const result = parseExpression();
  if (pos < tokens.length) {
    throw new Error(`พบอักขระส่วนเกินในสูตร: "${tokens[pos].value}"`);
  }
  if (hasMissingVariable || result === null || typeof result !== 'number' || !Number.isFinite(result)) {
    return null;
  }
  return result;
}

function evaluateSheetFormula(formulaStr, vars) {
  let expr = String(formulaStr || '').trim();
  if (!expr) return { isBlank: true, value: null, text: null };
  if (expr.startsWith('=')) expr = expr.slice(1).trim();
  if (!expr) return { isBlank: true, value: null, text: null };

  const ifMatch = expr.match(/^IF\s*\(/i);
  if (ifMatch) {
    const openIdx = expr.indexOf('(');
    const closeIdx = findMatchingParen(expr, openIdx);
    if (closeIdx === -1) {
      throw new Error('วงเล็บของฟังก์ชัน IF ไม่ครบถ้วน');
    }
    const trailing = expr.slice(closeIdx + 1).trim();
    if (trailing !== '') {
      throw new Error(`พบข้อความส่วนเกินหลังฟังก์ชัน IF: "${trailing}"`);
    }
    const innerArgs = splitTopLevelCommas(expr.slice(openIdx + 1, closeIdx));
    if (innerArgs.length < 2 || innerArgs.length > 3) {
      throw new Error('จำนวนอาร์กิวเมนต์ของ IF ไม่ถูกต้อง');
    }
    const condOk = evalIfCondition(innerArgs[0], vars);
    const chosenBranch = condOk ? innerArgs[1] : (innerArgs[2] ?? '""');
    const unquoted = unquoteSheetLiteral(chosenBranch);
    if (unquoted === '' && (chosenBranch === '""' || chosenBranch === "''")) {
      return { isBlank: true, value: null, text: '' };
    }
    if ((chosenBranch.startsWith('"') && chosenBranch.endsWith('"')) || (chosenBranch.startsWith("'") && chosenBranch.endsWith("'"))) {
      const asNum = Number(unquoted);
      if (unquoted !== '' && Number.isFinite(asNum)) {
        return { isBlank: false, value: asNum, text: null };
      }
      return { isBlank: false, value: null, text: unquoted };
    }
    const numRes = evaluateMathExpression(chosenBranch, vars);
    if (numRes === null) return { isBlank: true, value: null, text: '' };
    return { isBlank: false, value: numRes, text: null };
  }

  const numRes = evaluateMathExpression(expr, vars);
  if (numRes === null) return { isBlank: true, value: null, text: '' };
  return { isBlank: false, value: numRes, text: null };
}

function formatExpectedStepNumber(num) {
  if (typeof num !== 'number' || !Number.isFinite(num)) return '';
  return num.toFixed(2);
}

function updateFormulaPreviews() {
  Object.keys(DEFAULT_CAP_FORMULAS).forEach(field => {
    const previewEl = document.getElementById(`formulaPreview_${field}`);
    const meta = FORMULA_FIELD_META[field];
    if (previewEl && meta) {
      const fStr = capFormulas[field] || DEFAULT_CAP_FORMULAS[field];
      if (field === 'cap_max_lim') {
        previewEl.textContent = `${meta.cell} (+10%): ${fStr}`;
      } else if (field === 'cap_min_lim') {
        previewEl.textContent = `${meta.cell} (-5%): ${fStr}`;
      } else {
        previewEl.textContent = `${meta.cell}: ${fStr}`;
      }
    }
  });
}

function getBaseCapacitorVars() {
  const d10 = parseNumericInput(document.querySelector('[data-field="cap_rated"]')?.value);
  const d12 = parseNumericInput(document.querySelector('[data-field="cap_freq"]')?.value);
  const d13 = parseNumericInput(document.querySelector('[data-field="cap_volt"]')?.value);
  const d16Raw = parseNumericInput(document.querySelector('[data-field="cap_cap"]')?.value);

  return {
    D10: d10,
    $D$10: d10,
    cap_rated: d10,
    D12: d12,
    $D$12: d12,
    cap_freq: d12,
    D13: d13,
    $D$13: d13,
    cap_volt: d13,
    D14: NaN,
    $D$14: NaN,
    cap_curr: NaN,
    D16: d16Raw,
    $D$16: d16Raw,
    cap_cap: d16Raw
  };
}

function recalculateStepExpectedCaps(baseVars) {
  const vars = { ...baseVars };
  let domChanged = false;

  capRowsData.forEach((row, idx) => {
    const sheetRow = CAP_SHEET_START_ROW + idx;
    const formulaStr = row.expectedFormula || getDefaultStepExpectedFormula(idx);
    row.expectedFormula = formulaStr;

    const abVal = parseNumericInput(row.ab);
    const bcVal = parseNumericInput(row.bc);
    const caVal = parseNumericInput(row.ca);

    const rowVars = {
      ...vars,
      [`A${sheetRow}`]: row.step || '',
      [`$A$${sheetRow}`]: row.step || '',
      [`B${sheetRow}`]: abVal,
      [`$B$${sheetRow}`]: abVal,
      [`C${sheetRow}`]: bcVal,
      [`$C$${sheetRow}`]: bcVal,
      [`D${sheetRow}`]: caVal,
      [`$D$${sheetRow}`]: caVal,
      step: row.step || '',
      ab: abVal,
      bc: bcVal,
      ca: caVal
    };

    try {
      const evalRes = evaluateSheetFormula(formulaStr, rowVars);
      let nextExpected = '';
      if (evalRes.isBlank) {
        nextExpected = '';
      } else if (typeof evalRes.value === 'number' && Number.isFinite(evalRes.value)) {
        nextExpected = formatExpectedStepNumber(evalRes.value);
      } else if (evalRes.text !== null) {
        nextExpected = evalRes.text;
      }

      if (row.expectedCap !== nextExpected) {
        row.expectedCap = nextExpected;
        domChanged = true;
        const inputEl = document.querySelector(`[data-step-exp-idx="${idx}"]`);
        if (inputEl) inputEl.value = nextExpected;
      }
    } catch (err) {
      console.warn(`Step ${idx + 1} expected formula error:`, err);
    }
  });

  return domChanged;
}

function recalculateCapacitorFormulas(shouldSave = false) {
  updateFormulaPreviews();

  const vars = getBaseCapacitorVars();

  const order = ['cap_curr', 'cap_react', 'cap_cap'];
  order.forEach(field => {
    const inputEl = document.querySelector(`[data-field="${field}"]`);
    if (!inputEl) return;

    try {
      const res = evaluateSheetFormula(capFormulas[field], vars);
      if (!res.isBlank && typeof res.value === 'number' && Number.isFinite(res.value)) {
        const formatted = res.value.toFixed(2);
        inputEl.value = formatted;
        if (field === 'cap_curr') {
          vars.D14 = res.value;
          vars.$D$14 = res.value;
          vars.cap_curr = res.value;
        } else if (field === 'cap_cap') {
          vars.D16 = res.value;
          vars.$D$16 = res.value;
          vars.cap_cap = res.value;
        }
      } else if (capFormulas[field] && capFormulas[field].trim()) {
        inputEl.value = '';
      }
    } catch (err) {
      console.warn(`Formula error in ${field}:`, err);
    }
  });

  recalculateStepExpectedCaps(vars);

  ['cap_max_lim', 'cap_min_lim'].forEach(field => {
    const inputEl = document.querySelector(`[data-field="${field}"]`);
    if (!inputEl) return;
    try {
      const formulaToEval = capFormulas[field] || DEFAULT_CAP_FORMULAS[field];
      const res = evaluateSheetFormula(formulaToEval, vars);
      if (!res.isBlank && typeof res.value === 'number' && Number.isFinite(res.value)) {
        inputEl.value = res.value.toFixed(2);
      } else {
        inputEl.value = '';
      }
    } catch (err) {
      console.warn(`Summary formula error in ${field}:`, err);
      inputEl.value = 'ERR';
    }
  });

  if (shouldSave) saveToStorage();
}

// ================= TR (TRANSFORMER TEST) HELPERS & AUTO CALCULATIONS =================
const UNIT_TO_OHM_FACTOR = {
  'µΩ': 1e-6,
  'μΩ': 1e-6,
  'mΩ': 1e-3,
  'Ω': 1,
  'kΩ': 1e3,
  'MΩ': 1e6,
  'GΩ': 1e9,
  'TΩ': 1e12
};

function syncTransformerMetaFields(fieldKey, val) {
  const pairs = {
    tr_customer: 'tr2_customer',
    tr2_customer: 'tr_customer',
    tr_location: 'tr2_location',
    tr2_location: 'tr_location',
    tr_site: 'tr2_site',
    tr2_site: 'tr_site',
    tr_device: 'tr2_device',
    tr2_device: 'tr_device'
  };
  const twin = pairs[fieldKey];
  if (!twin) return;
  const twinEl = document.querySelector(`[data-field="${twin}"]`);
  if (twinEl && twinEl.value !== val) {
    twinEl.value = val;
  }
}

function toggleTrOilMerge() {
  applyTrOilMergeState(!trOilMerged, true);
}

function applyTrOilMergeState(isMerged, shouldSave = true) {
  trOilMerged = Boolean(isMerged);
  const btn = document.getElementById('btnToggleOilMerge');
  const cell1 = document.getElementById('trOilMeasCell1');
  if (!cell1) return;

  if (trOilMerged) {
    const vals = [];
    for (let s = 1; s <= 6; s++) {
      const inp = document.querySelector(`[data-field="tr_oil_bd${s}"]`);
      const v = inp ? String(inp.value || '').trim() : '';
      if (v) vals.push(v);
    }
    const mergedText = vals.join(' / ');

    for (let s = 2; s <= 6; s++) {
      const c = document.getElementById(`trOilMeasCell${s}`);
      if (c) c.style.display = 'none';
    }
    cell1.setAttribute('rowspan', '6');
    cell1.style.verticalAlign = 'middle';
    cell1.innerHTML = `<input class="table-input center bold-val" data-field="tr_oil_bd1" value="${escapeHtmlAttr(mergedText)}" placeholder="กรอกค่าที่รวมช่อง">`;

    if (btn) {
      btn.textContent = 'แยกช่อง (Split)';
      btn.classList.add('active-merge');
    }
  } else {
    const currentInput = cell1.querySelector('[data-field="tr_oil_bd1"]');
    const rawVal = currentInput ? String(currentInput.value || '') : '';
    const splitVals = rawVal.includes('/')
      ? rawVal.split('/').map(x => x.trim())
      : [rawVal, '', '', '', '', ''];

    cell1.removeAttribute('rowspan');
    cell1.style.verticalAlign = '';

    for (let s = 1; s <= 6; s++) {
      const c = document.getElementById(`trOilMeasCell${s}`);
      if (!c) continue;
      const existingInp = c.querySelector(`[data-field="tr_oil_bd${s}"]`);
      const prevVal = s === 1 ? (splitVals[0] || '') : (existingInp ? existingInp.value : (splitVals[s - 1] || ''));
      c.style.display = '';
      c.innerHTML = `<input class="table-input center bold-val" data-field="tr_oil_bd${s}" value="${escapeHtmlAttr(prevVal)}">`;
    }

    if (btn) {
      btn.textContent = 'รวมช่อง (Merge)';
      btn.classList.remove('active-merge');
    }
  }

  recalculateTrDerivedValues();
  if (shouldSave) saveToStorage();
}

function escapeHtmlAttr(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function recalculateTrDerivedValues() {
  for (let row = 1; row <= 3; row++) {
    const val1mEl = document.querySelector(`[data-field="tr_ins_1m_${row}"]`);
    const unit1mEl = document.querySelector(`[data-field="tr_ins_u1_${row}"]`);
    const val10mEl = document.querySelector(`[data-field="tr_ins_10m_${row}"]`);
    const unit10mEl = document.querySelector(`[data-field="tr_ins_u10_${row}"]`);
    const piEl = document.querySelector(`[data-field="tr_ins_pi_${row}"]`);
    if (!val1mEl || !val10mEl || !piEl) continue;

    const n1 = parseNumericInput(val1mEl.value);
    const n10 = parseNumericInput(val10mEl.value);
    if (Number.isFinite(n1) && n1 > 0 && Number.isFinite(n10)) {
      const f1 = UNIT_TO_OHM_FACTOR[unit1mEl?.value || 'GΩ'] || 1e9;
      const f10 = UNIT_TO_OHM_FACTOR[unit10mEl?.value || 'GΩ'] || 1e9;
      const pi = (n10 * f10) / (n1 * f1);
      if (Number.isFinite(pi)) {
        piEl.value = pi.toFixed(2);
      }
    }
  }

  const bdValues = [];
  if (trOilMerged) {
    const bd1El = document.querySelector('[data-field="tr_oil_bd1"]');
    const raw = bd1El ? String(bd1El.value || '') : '';
    raw.split(/[/,\s]+/).forEach(token => {
      const v = parseNumericInput(token);
      if (Number.isFinite(v)) bdValues.push(v);
    });
  } else {
    for (let s = 1; s <= 6; s++) {
      const bdEl = document.querySelector(`[data-field="tr_oil_bd${s}"]`);
      if (!bdEl) continue;
      const v = parseNumericInput(bdEl.value);
      if (Number.isFinite(v)) bdValues.push(v);
    }
  }

  const avgEl = document.querySelector('[data-field="tr_oil_avg"]');
  if (avgEl && bdValues.length > 0) {
    const sum = bdValues.reduce((acc, cur) => acc + cur, 0);
    avgEl.value = (sum / bdValues.length).toFixed(2);
  }
}

function openFormulaModal(fieldOrStepKey) {
  activeFormulaField = fieldOrStepKey;
  const modal = document.getElementById('formulaEditorModal');
  const titleEl = document.getElementById('formulaModalTitle');
  const inputEl = document.getElementById('formulaModalInput');
  if (!modal || !inputEl) return;

  if (String(fieldOrStepKey).startsWith('step_exp:')) {
    const idx = parseInt(String(fieldOrStepKey).split(':')[1], 10);
    const sheetRow = CAP_SHEET_START_ROW + idx;
    const row = capRowsData[idx] || createDefaultCapRow(idx);
    if (titleEl) {
      titleEl.textContent = `แก้ไขสูตร Expected Capacitance — Step ${idx + 1} (แถวที่ ${sheetRow})`;
    }
    inputEl.value = row.expectedFormula || getDefaultStepExpectedFormula(idx);
  } else {
    const meta = FORMULA_FIELD_META[fieldOrStepKey];
    if (titleEl && meta) {
      titleEl.textContent = `แก้ไขสูตรคำนวณ — ${meta.cell} : ${meta.label}`;
    }
    inputEl.value = capFormulas[fieldOrStepKey] || DEFAULT_CAP_FORMULAS[fieldOrStepKey] || '';
  }

  modal.style.display = 'flex';
  inputEl.focus();
}

function closeFormulaModal() {
  const modal = document.getElementById('formulaEditorModal');
  if (modal) modal.style.display = 'none';
  activeFormulaField = null;
}

function resetSingleFormulaDefault() {
  if (!activeFormulaField) return;
  const inputEl = document.getElementById('formulaModalInput');
  if (!inputEl) return;

  if (String(activeFormulaField).startsWith('step_exp:')) {
    const idx = parseInt(String(activeFormulaField).split(':')[1], 10);
    inputEl.value = getDefaultStepExpectedFormula(idx);
  } else {
    inputEl.value = DEFAULT_CAP_FORMULAS[activeFormulaField] || '';
  }
}

function saveFormulaFromModal() {
  if (!activeFormulaField) return;
  const inputEl = document.getElementById('formulaModalInput');
  const rawFormula = (inputEl?.value || '').trim();

  if (!rawFormula) {
    alert('กรุณากรอกสูตรคำนวณ (เช่น =$D$16*1.5*1.1 หรือ =IF(C30<>"",$D$16*3/2,""))');
    return;
  }

  const testVars = {
    D10: 30, $D$10: 30, cap_rated: 30,
    D12: 50, $D$12: 50, cap_freq: 50,
    D13: 400, $D$13: 400, cap_volt: 400,
    D14: 25, $D$14: 25, cap_curr: 25,
    D16: 331.57, $D$16: 331.57, cap_cap: 331.57,
    C30: 97.5, $C$30: 97.5, bc: 97.5,
    B30: 97.5, $B$30: 97.5, ab: 97.5,
    D30: 99.7, $D$30: 99.7, ca: 99.7
  };

  try {
    const checkResult = evaluateSheetFormula(rawFormula, testVars);
    if (!checkResult.isBlank && checkResult.value === null && checkResult.text === null) {
      throw new Error('ไม่สามารถคำนวณผลลัพธ์จากสูตรนี้ได้');
    }
  } catch (err) {
    alert('สูตรไม่ถูกต้อง: ' + err.message);
    return;
  }

  const normalizedFormula = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;

  if (String(activeFormulaField).startsWith('step_exp:')) {
    const idx = parseInt(String(activeFormulaField).split(':')[1], 10);
    if (capRowsData[idx]) {
      capRowsData[idx].expectedFormula = normalizedFormula;
    }
  } else {
    capFormulas[activeFormulaField] = normalizedFormula;
  }

  closeFormulaModal();
  recalculateCapacitorFormulas(true);
}

// ================= INITIALIZATION =================
document.addEventListener('DOMContentLoaded', () => {
  initEditableHeadings();
  renderCapTable();
  loadFromStorage();
  applyDefaultCbContactValues(true);
  applyDefaultCablePointValues(true);
  applyDefaultResponsibilityValues(true);
  applyDefaultTrStaticValues(true, false);
  applyTrOilMergeState(trOilMerged, false);
  recalculateCapacitorFormulas(false);
  updateFormulaPreviews();
  autoResizeRemarkTextareas();
  bindEvents();
});

function initEditableHeadings() {
  const toggle = document.getElementById('toggleEditMode');
  if (!toggle) return;
  const applyEditState = () => {
    const isEditable = toggle.checked;
    document.body.classList.toggle('edit-headings-active', isEditable);
    document.querySelectorAll('.editable').forEach(el => {
      el.contentEditable = isEditable ? 'true' : 'false';
    });
  };
  applyEditState();
  toggle.addEventListener('change', applyEditState);
}

function renderCapTable() {
  const tbody = document.getElementById('capTableBody');
  if (!tbody) return;
  tbody.innerHTML = '';

  capRowsData.forEach((row, idx) => {
    if (!row.expectedFormula) {
      row.expectedFormula = getDefaultStepExpectedFormula(idx);
    }
    const sheetRow = CAP_SHEET_START_ROW + idx;
    const tr = document.createElement('tr');

    tr.innerHTML = `
      <td><input class="table-input center" value="${escapeHtmlAttr(row.step ?? '')}" oninput="updateCapRow(${idx}, 'step', this.value)"></td>
      <td><input class="table-input center" value="${escapeHtmlAttr(row.ab ?? '')}" oninput="updateCapRow(${idx}, 'ab', this.value)"></td>
      <td><input class="table-input center" value="${escapeHtmlAttr(row.bc ?? '')}" oninput="updateCapRow(${idx}, 'bc', this.value)"></td>
      <td><input class="table-input center" value="${escapeHtmlAttr(row.ca ?? '')}" oninput="updateCapRow(${idx}, 'ca', this.value)"></td>
      <td>
        <div class="step-exp-cell">
          <input class="table-input center step-exp-input" data-step-exp-idx="${idx}" value="${escapeHtmlAttr(row.expectedCap ?? '')}" title="แถวชีตที่ ${sheetRow} | สูตร: ${escapeHtmlAttr(row.expectedFormula)}" oninput="updateCapRowExpectedManual(${idx}, this.value)">
          <button type="button" class="fx-mini-btn no-print" onclick="openFormulaModal('step_exp:${idx}')" title="ดู/แก้ไขสูตร Expected Capacitance แถวที่ ${sheetRow} (${escapeHtmlAttr(row.expectedFormula)})">fx</button>
        </div>
      </td>
      <td class="center"><input type="checkbox" class="styled-check" ${row.mccbPass ? 'checked' : ''} onchange="updateCapRow(${idx}, 'mccbPass', this.checked)"></td>
      <td class="center"><input type="checkbox" class="styled-check" ${row.mccbFail ? 'checked' : ''} onchange="updateCapRow(${idx}, 'mccbFail', this.checked)"></td>
      <td class="center"><input type="checkbox" class="styled-check" ${row.magPass ? 'checked' : ''} onchange="updateCapRow(${idx}, 'magPass', this.checked)"></td>
      <td class="center"><input type="checkbox" class="styled-check" ${row.magFail ? 'checked' : ''} onchange="updateCapRow(${idx}, 'magFail', this.checked)"></td>
      <td><input class="table-input center" value="${escapeHtmlAttr(sanitizeGoogleSheetText(row.remark ?? ''))}" oninput="updateCapRow(${idx}, 'remark', this.value)"></td>
      <td class="center no-print"><button class="del-row-btn" onclick="deleteCapRow(${idx})">×</button></td>
    `;
    tbody.appendChild(tr);
  });

  recalculateStepExpectedCaps(getBaseCapacitorVars());
}

function updateCapRow(index, key, val) {
  if (!capRowsData[index]) return;
  capRowsData[index][key] = val;
  if (key === 'ab' || key === 'bc' || key === 'ca' || key === 'step') {
    recalculateStepExpectedCaps(getBaseCapacitorVars());
  }
  saveToStorage();
}

function updateCapRowExpectedManual(index, val) {
  if (!capRowsData[index]) return;
  capRowsData[index].expectedCap = val;
  saveToStorage();
}

function updateExpectedCap(val) {
  expectedCapValue = val;
  saveToStorage();
}

function addCapRow() {
  const newIndex = capRowsData.length;
  const newRow = createDefaultCapRow(newIndex, `${newIndex + 1}.`);
  capRowsData.push(newRow);
  renderCapTable();
  recalculateCapacitorFormulas(true);
}

function deleteCapRow(index) {
  if (capRowsData.length <= 1) return;
  capRowsData.splice(index, 1);
  capRowsData.forEach((row, idx) => {
    const oldSheetRow = CAP_SHEET_START_ROW + (idx >= index ? idx + 1 : idx);
    const newSheetRow = CAP_SHEET_START_ROW + idx;
    if (row.expectedFormula) {
      row.expectedFormula = row.expectedFormula.replace(
        new RegExp(`(\\$?[A-Z]+\\$?)${oldSheetRow}\\b`, 'gi'),
        (match, colPart) => {
          if (/^D$/i.test(colPart.replace(/\$/g, ''))) return match;
          return `${colPart}${newSheetRow}`;
        }
      );
    } else {
      row.expectedFormula = getDefaultStepExpectedFormula(idx);
    }
  });
  renderCapTable();
  recalculateCapacitorFormulas(true);
}

function addSimpleRow(tbodyId, defaults = ['', '', '', 'MΩ']) {
  const tbody = document.getElementById(tbodyId);
  if (!tbody) return;
  const rowIdx = tbody.children.length + 1;
  const selectedUnit = normalizeUnitToken(defaults[3] || 'MΩ') || 'MΩ';
  const units = Array.from(new Set([...SUPPORTED_UNITS, selectedUnit]));
  const optionsHtml = units
    .map(u => `<option value="${u}" ${u === selectedUnit ? 'selected' : ''}>${u}</option>`)
    .join('');

  const tr = document.createElement('tr');
  tr.innerHTML = `
    <td><input class="table-input center" data-field="cab_r${rowIdx}_c1" value="${escapeHtmlAttr(defaults[0] || '')}"></td>
    <td><input class="table-input center" data-field="cab_r${rowIdx}_c2" value="${escapeHtmlAttr(defaults[1] || '')}"></td>
    <td class="ins-split-cell">
      <input class="table-input center bold-val ins-val-input" data-field="cab_r${rowIdx}_c3" value="${escapeHtmlAttr(defaults[2] || '')}">
      <select class="ins-unit-select" data-field="cab_u${rowIdx}">${optionsHtml}</select>
    </td>
    <td class="center no-print"><button class="del-row-btn" onclick="removeRow(this)">×</button></td>
  `;
  tbody.appendChild(tr);
  saveToStorage();
}

function removeRow(btn) {
  const tr = btn.closest('tr');
  if (tr && tr.parentElement.children.length > 1) {
    tr.remove();
    saveToStorage();
  }
}

function toggleSectionVisibility(btn) {
  const section = btn.closest('.section-block');
  section.classList.toggle('hidden-section');
  btn.textContent = section.classList.contains('hidden-section') ? 'แสดงหัวข้อ' : 'ซ่อนหัวข้อ';
}

// ================= PDF IMPORT, CHECKBOX SCANNER & PARSER =================
function ensurePdfJsLoaded() {
  return new Promise((resolve, reject) => {
    if (window.pdfjsLib) {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
      resolve(window.pdfjsLib);
      return;
    }
    const existing = document.querySelector('script[data-pdfjs-loader="true"]');
    if (existing) {
      existing.addEventListener('load', () => {
        if (window.pdfjsLib) {
          window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
          resolve(window.pdfjsLib);
        } else {
          reject(new Error('โหลด PDF.js ไม่สำเร็จ'));
        }
      });
      existing.addEventListener('error', () => reject(new Error('ไม่สามารถโหลดไลบรารีอ่าน PDF ได้')));
      return;
    }

    const script = document.createElement('script');
    script.src = PDFJS_CDN_URL;
    script.async = true;
    script.dataset.pdfjsLoader = 'true';
    script.onload = () => {
      if (window.pdfjsLib) {
        window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
        resolve(window.pdfjsLib);
      } else {
        reject(new Error('ไม่พบ pdfjsLib หลังโหลดสคริปต์'));
      }
    };
    script.onerror = () => reject(new Error('ไม่สามารถโหลด PDF.js จาก CDN ได้'));
    document.head.appendChild(script);
  });
}

function fixThaiWords(str) {
  return String(str || '')
    .replace(/ไฟฟ\s*า/g, 'ไฟฟ้า')
    .replace(/ฟ(?:\s|[^\u0E00-\u0E7F]){0,4}วส์/g, 'ฟิวส์')
    .replace(/ฟ\s*ิ\s*วส์/g, 'ฟิวส์')
    .replace(/นํา(?=\s*แข็งหลอด|\s|$)/g, 'น้ำ')
    .replace(/น้ำ\s+แข็งหลอด/g, 'น้ำแข็งหลอด')
    .replace(/เอ\s*\.\s*เจ/g, 'เอ.เจ')
    .replace(/เส(?:\s|[^\u0E00-\u0E7F]){0,4}มสภาพ/g, 'เสื่อมสภาพ')
    .replace(/เส\s*ื\s*่อ\s*มสภาพ/g, 'เสื่อมสภาพ')
    .replace(/บัสบัาร์/g, 'บัสบาร์');
}

function cleanThaiSpacing(text) {
  let s = fixThaiWords(String(text || ''));
  for (let i = 0; i < 8; i++) {
    s = s
      .replace(/([ก-ฮ])\s+([ก-ฮ])/g, '$1$2')
      .replace(/([ก-ฮ])\s+([\u0E30-\u0E3A\u0E45\u0E47-\u0E4E])/g, '$1$2')
      .replace(/([\u0E30-\u0E3A\u0E45\u0E47-\u0E4E])\s+([ก-ฮ\u0E30-\u0E3A\u0E45\u0E47-\u0E4E])/g, '$1$2')
      .replace(/([เแโใไ])\s+([ก-ฮ])/g, '$1$2');
  }
  s = fixThaiWords(s).replace(/[\u2010-\u2015\u2212]/g, '-');
  return s.replace(/\s{2,}/g, ' ').trim();
}

function normalizeUnitToken(rawUnit) {
  const compact = cleanThaiSpacing(String(rawUnit || ''))
    .replace(/\s+/g, '')
    .replace(/ohm$/i, 'Ω');

  if (!compact) return '';
  if (/^(?:μ|µ|u)Ω$/i.test(compact)) return 'μΩ';
  if (/^mΩ$/i.test(compact)) return 'mΩ';
  if (/^kΩ$/i.test(compact)) return 'kΩ';
  if (/^MΩ$/i.test(compact)) return 'MΩ';
  if (/^GΩ$/i.test(compact)) return 'GΩ';
  if (/^TΩ$/i.test(compact)) return 'TΩ';
  if (/^Ω$/i.test(compact)) return 'Ω';

  return compact;
}

function normalizeTrUnitToken(rawUnit) {
  const u = normalizeUnitToken(rawUnit);
  if (u === 'μΩ' || u === 'µΩ') return 'µΩ';
  if (TR_SUPPORTED_UNITS.includes(u)) return u;
  return u;
}

function groupItemsIntoLines(items, yTolerance = 4) {
  const sorted = [...items].sort((a, b) => {
    const dy = Math.abs(b.y - a.y);
    if (dy > yTolerance) return b.y - a.y;
    return a.x - b.x;
  });

  const lines = [];
  let current = [];
  let lastY = null;

  sorted.forEach(it => {
    if (lastY === null || Math.abs(it.y - lastY) <= yTolerance) {
      current.push(it);
    } else {
      current.sort((a, b) => a.x - b.x);
      lines.push({
        y: lastY,
        items: current,
        text: cleanThaiSpacing(current.map(x => x.str).join(' '))
      });
      current = [it];
    }
    lastY = it.y;
  });

  if (current.length) {
    current.sort((a, b) => a.x - b.x);
    lines.push({
      y: lastY,
      items: current,
      text: cleanThaiSpacing(current.map(x => x.str).join(' '))
    });
  }

  return lines.filter(l => l.text);
}

function splitLineByGap(lineItems, gapThreshold = 24) {
  if (!lineItems || !lineItems.length) return [];
  const sorted = [...lineItems].sort((a, b) => a.x - b.x);
  const chunks = [];
  let cur = [sorted[0]];

  for (let i = 1; i < sorted.length; i++) {
    const prev = sorted[i - 1];
    const curr = sorted[i];
    const prevApproxEnd = prev.x + (prev.width || prev.str.length * 4.2);
    if ((curr.x - prevApproxEnd) > gapThreshold) {
      chunks.push(cleanThaiSpacing(cur.map(x => x.str).join(' ')));
      cur = [curr];
    } else {
      cur.push(curr);
    }
  }
  if (cur.length) {
    chunks.push(cleanThaiSpacing(cur.map(x => x.str).join(' ')));
  }
  return chunks.filter(Boolean);
}

function getCheckboxFillRatioAtPdfCoord(ctx, canvasWidth, canvasHeight, pdfX, pdfY, pdfWidth, pdfHeight, boxHalfPx = 6) {
  const cx = Math.round((pdfX / pdfWidth) * canvasWidth);
  const cy = Math.round(((pdfHeight - pdfY) / pdfHeight) * canvasHeight);

  const x0 = Math.max(0, cx - boxHalfPx);
  const y0 = Math.max(0, cy - boxHalfPx);
  const x1 = Math.min(canvasWidth - 1, cx + boxHalfPx);
  const y1 = Math.min(canvasHeight - 1, cy + boxHalfPx);
  const w = x1 - x0 + 1;
  const h = y1 - y0 + 1;
  if (w <= 4 || h <= 4) return 0;

  const imgData = ctx.getImageData(x0, y0, w, h).data;
  let darkPixels = 0;
  let totalPixels = 0;

  const pad = Math.max(2, Math.floor(boxHalfPx * 0.25));
  for (let yy = pad; yy < h - pad; yy++) {
    for (let xx = pad; xx < w - pad; xx++) {
      const idx = (yy * w + xx) * 4;
      const r = imgData[idx];
      const g = imgData[idx + 1];
      const b = imgData[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      totalPixels++;
      if (lum < 170) darkPixels++;
    }
  }
  if (!totalPixels) return 0;
  return darkPixels / totalPixels;
}

function isCheckboxMarkedAtPdfCoord(ctx, canvasWidth, canvasHeight, pdfX, pdfY, pdfWidth, pdfHeight, boxHalfPx = 6) {
  return getCheckboxFillRatioAtPdfCoord(ctx, canvasWidth, canvasHeight, pdfX, pdfY, pdfWidth, pdfHeight, boxHalfPx) >= 0.16;
}

function getMaxCheckboxFillAround(ctx, canvasW, canvasH, targetPdfX, targetPdfY, pdfW, pdfH, searchX = 4, searchY = 2) {
  let maxRatio = 0;
  for (let dy = -searchY; dy <= searchY; dy += 2) {
    for (let dx = -searchX; dx <= searchX; dx += 2) {
      const ratio = getCheckboxFillRatioAtPdfCoord(ctx, canvasW, canvasH, targetPdfX + dx, targetPdfY + dy, pdfW, pdfH, 6);
      if (ratio > maxRatio) maxRatio = ratio;
    }
  }
  return maxRatio;
}

function scanCheckboxAround(ctx, canvasW, canvasH, targetPdfX, targetPdfY, pdfW, pdfH, searchX = 4, searchY = 2) {
  return getMaxCheckboxFillAround(ctx, canvasW, canvasH, targetPdfX, targetPdfY, pdfW, pdfH, searchX, searchY) >= 0.16;
}

function detectCheckboxesOnPage({ pageNum, allLines, ctx, canvasW, canvasH, pdfW, pdfH }) {
  const result = {
    p1Visual: {},
    p1CapStatus: { pass: false, cond: false, fail: false },
    p1CapRows: {},
    p2Visual: {},
    hasTrVisual: false,
    trVisual: {},
    hasTrInsStatus: false,
    trInsStatus: { pass: false, fail: false },
    hasTrEarthStatus: false,
    trEarthStatus: { pass: false, cond: false, fail: false },
    hasTrOilStatus: false,
    trOilStatus: { pass: false, fail: false }
  };

  const isCapPage = allLines.some(l => /Switching\s+Capacitor\s+Bank/i.test(l.text)) || pageNum === 1;
  const isMdbPage2 = allLines.some(l => /Circuit\s+Breaker\s+Contact\s+Resistance/i.test(l.text)) || pageNum === 2;
  const isTrPage = allLines.some(l => /Distribution\s+Transformer/i.test(l.text));

  if (isCapPage) {
    const checkedHeaderLine = allLines.find(l => /Inspection\s+Item/i.test(l.text) && /Checked/i.test(l.text));
    let checkedColX = pdfW * 0.835;
    if (checkedHeaderLine) {
      const chkItem = checkedHeaderLine.items.find(it => /Checked/i.test(it.str));
      if (chkItem) checkedColX = chkItem.x + (chkItem.width || 30) * 0.5;
    }

    const visTargets = [
      { key: 'p1_v1', re: /^1\.\s*Cleaning\s+and\s+tightening/i },
      { key: 'p1_v2', re: /^2\.\s*Power\s+factor\s+controller\s+check/i },
      { key: 'p1_v2a', re: /^Auto\s+Mode/i },
      { key: 'p1_v2b', re: /^Manual\s+Mode/i },
      { key: 'p1_v3', re: /^3\.\s*Magnetic\s+operation\s+check/i },
      { key: 'p1_v4', re: /^4\.\s*Fuse\s+check/i }
    ];

    visTargets.forEach(t => {
      const line = allLines.find(l => t.re.test(l.text));
      if (line) {
        result.p1Visual[t.key] = scanCheckboxAround(ctx, canvasW, canvasH, checkedColX, line.y + 3, pdfW, pdfH, 10, 3);
      }
    });

    const capSecLine = allLines.find(l => /2\.\s*CAPACITANCE\s+MEASUREMENT/i.test(l.text));
    if (capSecLine) {
      const passItems = capSecLine.items.filter(it => /^Pass$/i.test(it.str));
      const condItem = capSecLine.items.find(it => /Condition/i.test(it.str));
      const failItem = capSecLine.items.find(it => /^Fail$/i.test(it.str));

      if (passItems[0]) {
        const xLeft = passItems[0].x - 10;
        result.p1CapStatus.pass = scanCheckboxAround(ctx, canvasW, canvasH, xLeft, capSecLine.y + 3, pdfW, pdfH, 4, 2);
      }
      if (condItem || passItems[1]) {
        const baseItem = condItem || passItems[1];
        const xLeft = baseItem.x - 10;
        result.p1CapStatus.cond = scanCheckboxAround(ctx, canvasW, canvasH, xLeft, capSecLine.y + 3, pdfW, pdfH, 4, 2);
      }
      if (failItem) {
        const xLeft = failItem.x - 10;
        result.p1CapStatus.fail = scanCheckboxAround(ctx, canvasW, canvasH, xLeft, capSecLine.y + 3, pdfW, pdfH, 4, 2);
      }
    }

    let colXs = null;
    const pfHeaderLine = allLines.find(l => {
      const pfMatches = l.items.filter(it => /^(?:Pass|Fail)$/i.test(it.str));
      return pfMatches.length >= 4 && !/CAPACITANCE\s+MEASUREMENT/i.test(l.text);
    });

    if (pfHeaderLine) {
      const pfItems = pfHeaderLine.items
        .filter(it => /^(?:Pass|Fail)$/i.test(it.str))
        .sort((a, b) => a.x - b.x);
      if (pfItems.length >= 4) {
        colXs = pfItems.slice(0, 4).map(it => it.x + (it.width || 14) * 0.5);
      }
    }

    const footerCapLine = allLines.find(l => /Capacitance\s+of\s+Capacitor\s+Should\s+be/i.test(l.text));

    const activeDataStepLines = allLines.filter(l => {
      if (capSecLine && l.y >= capSecLine.y - 6) return false;
      if (footerCapLine && l.y <= footerCapLine.y + 6) return false;
      const flat = cleanThaiSpacing(l.items.map(it => it.str).join(' '));
      const mStep = flat.match(/^([1-9][0-9]?)\.\s*(.*)$/);
      if (!mStep) return false;
      const rest = (mStep[2] || '').trim();
      return /[0-9]+(?:\.[0-9]+)?|[^\s]/.test(rest);
    });

    if (colXs) {
      activeDataStepLines.forEach(l => {
        const flat = cleanThaiSpacing(l.items.map(it => it.str).join(' '));
        const mStep = flat.match(/^([1-9][0-9]?)\./);
        if (!mStep) return;
        const stepNum = parseInt(mStep[1], 10);
        if (stepNum < 1 || stepNum > 20) return;

        const mccbPassScore = getMaxCheckboxFillAround(ctx, canvasW, canvasH, colXs[0], l.y + 2, pdfW, pdfH, 4, 2);
        const mccbFailScore = getMaxCheckboxFillAround(ctx, canvasW, canvasH, colXs[1], l.y + 2, pdfW, pdfH, 4, 2);
        const magPassScore = getMaxCheckboxFillAround(ctx, canvasW, canvasH, colXs[2], l.y + 2, pdfW, pdfH, 4, 2);
        const magFailScore = getMaxCheckboxFillAround(ctx, canvasW, canvasH, colXs[3], l.y + 2, pdfW, pdfH, 4, 2);

        const th = 0.16;
        let mccbPass = mccbPassScore >= th;
        let mccbFail = mccbFailScore >= th;
        if (mccbPass && mccbFail) {
          if (mccbPassScore >= mccbFailScore * 1.15) mccbFail = false;
          else mccbPass = false;
        }

        let magPass = magPassScore >= th;
        let magFail = magFailScore >= th;
        if (magPass && magFail) {
          if (magPassScore >= magFailScore * 1.15) magFail = false;
          else magPass = false;
        }

        result.p1CapRows[stepNum] = { mccbPass, mccbFail, magPass, magFail };
      });
    }
  }

  if (isMdbPage2) {
    const mdbVisHeader = allLines.find(l => /Inspection\s+Item/i.test(l.text) && /Checked/i.test(l.text));
    let mdbCheckedX = pdfW * 0.545;
    if (mdbVisHeader) {
      const chkItem = mdbVisHeader.items.find(it => /Checked/i.test(it.str));
      if (chkItem) mdbCheckedX = chkItem.x + (chkItem.width || 30) * 0.5;
    }

    const mdbVisTargets = [
      { key: 'p3_chk1', re: /^1\.\s*Cleaning\s+and\s+tightening/i },
      { key: 'p3_chk2', re: /^2\.\s*Metering\s+check/i },
      { key: 'p3_chk3', re: /^3\.\s*Wiring\s+control\s+connecting\s+check/i },
      { key: 'p3_chk4', re: /^4\.\s*General\s+condition\s+check/i },
      { key: 'p3_chk5', re: /^5\.\s*Busbar\s+check/i },
      { key: 'p3_chk6', re: /^6\.\s*Cable\s+check/i },
      { key: 'p3_chk7', re: /^7\.\s*Pilot\s+Lamp/i }
    ];

    mdbVisTargets.forEach(t => {
      const line = allLines.find(l => t.re.test(l.text));
      if (line) {
        result.p2Visual[t.key] = scanCheckboxAround(ctx, canvasW, canvasH, mdbCheckedX, line.y + 3, pdfW, pdfH, 10, 3);
      }
    });
  }

  if (isTrPage) {
    const trVisHeader = allLines.find(l => /Inspection\s+Item/i.test(l.text) && /Checked/i.test(l.text));
    if (trVisHeader) {
      result.hasTrVisual = true;
      const chkItem = trVisHeader.items.find(it => /Checked/i.test(it.str));
      const trCheckedX = chkItem ? chkItem.x + (chkItem.width || 30) * 0.5 : pdfW * 0.50;

      const trVisTargets = [
        { key: 'tr_chk1', re: /^1\.\s*Cleaning\s+and\s+tightening/i },
        { key: 'tr_chk2', re: /^2\.\s*Bushing\s+undamaged/i },
        { key: 'tr_chk3', re: /^3\.\s*Connection\s+check/i },
        { key: 'tr_chk4', re: /^4\.\s*Oil\s+level\s+check/i },
        { key: 'tr_chk5', re: /^5\.\s*Oil\s+drain\s+valve\s+check/i },
        { key: 'tr_chk6', re: /^6\.\s*Dehydrating\s+breather/i },
        { key: 'tr_chk7', re: /^7\.\s*High\s+voltage\s+fuse/i },
        { key: 'tr_chk8', re: /^8\.\s*Low\s+voltage\s+fuse/i }
      ];

      trVisTargets.forEach(t => {
        const line = allLines.find(l => t.re.test(l.text));
        if (line) {
          const xCandidates = [trCheckedX, pdfW * 0.48, pdfW * 0.50, pdfW * 0.53, pdfW * 0.56];
          result.trVisual[t.key] = xCandidates.some(cx =>
            scanCheckboxAround(ctx, canvasW, canvasH, cx, line.y + 3, pdfW, pdfH, 10, 3)
          );
        }
      });
    }

    const scanStatusNearSection = (sectionRegex, stopRegex) => {
      const secIdx = allLines.findIndex(l => sectionRegex.test(l.text));
      if (secIdx === -1) return { foundSection: false, pass: false, cond: false, fail: false };

      let passScore = 0;
      let condScore = 0;
      let failScore = 0;

      for (let i = secIdx; i < Math.min(allLines.length, secIdx + 3); i++) {
        const l = allLines[i];
        if (i > secIdx && stopRegex && stopRegex.test(l.text)) break;
        const passItem = l.items.find(it => /^Pass$/i.test(it.str));
        const condItem = l.items.find(it => /Condition/i.test(it.str));
        const failItem = l.items.find(it => /^Fail$/i.test(it.str));

        if (passItem) {
          const s = getMaxCheckboxFillAround(ctx, canvasW, canvasH, passItem.x - 10, l.y + 3, pdfW, pdfH, 4, 2);
          if (s > passScore) passScore = s;
        }
        if (condItem) {
          const s = getMaxCheckboxFillAround(ctx, canvasW, canvasH, condItem.x - 10, l.y + 3, pdfW, pdfH, 4, 2);
          if (s > condScore) condScore = s;
        }
        if (failItem) {
          const s = getMaxCheckboxFillAround(ctx, canvasW, canvasH, failItem.x - 10, l.y + 3, pdfW, pdfH, 4, 2);
          if (s > failScore) failScore = s;
        }
      }

      const threshold = 0.16;
      let passMarked = passScore >= threshold;
      const condMarked = condScore >= threshold;
      let failMarked = failScore >= threshold;

      if (passMarked && failMarked) {
        if (passScore >= failScore * 1.15) {
          failMarked = false;
        } else if (failScore >= passScore * 1.15) {
          passMarked = false;
        } else {
          failMarked = false;
        }
      }

      return { foundSection: true, pass: passMarked, cond: condMarked, fail: failMarked };
    };

    const insSt = scanStatusNearSection(/2\.\s*Insulation\s+Resistance\s+Measurement/i, /^Test\s+connection/i);
    if (insSt.foundSection) {
      result.hasTrInsStatus = true;
      result.trInsStatus = { pass: insSt.pass, fail: insSt.fail };
    }

    const earthSt = scanStatusNearSection(/3\.\s*Earthing\s+Resistance\s+Measurement/i, /^Testing\s+Point/i);
    if (earthSt.foundSection) {
      result.hasTrEarthStatus = true;
      result.trEarthStatus = { pass: earthSt.pass, cond: earthSt.cond, fail: earthSt.fail };
    }

    const oilSt = scanStatusNearSection(/4\.\s*Oil\s+Insulation\s+Testing/i, /^Test\s*$/i);
    if (oilSt.foundSection) {
      result.hasTrOilStatus = true;
      result.trOilStatus = { pass: oilSt.pass, fail: oilSt.fail };
    }
  }

  return result;
}

async function extractDataFromPdfFile(file) {
  const pdfjsLib = await ensurePdfJsLoaded();
  const arrayBuffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

  const pageBlocks = [];
  const pagesStructured = [];

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    const page = await pdf.getPage(pageNum);
    const viewport = page.getViewport({ scale: 1.0 });
    const content = await page.getTextContent();

    const renderScale = 2.0;
    const renderViewport = page.getViewport({ scale: renderScale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(renderViewport.width);
    canvas.height = Math.round(renderViewport.height);
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: renderViewport }).promise;

    const items = content.items
      .filter(it => it && typeof it.str === 'string' && it.str.trim() !== '')
      .map(it => ({
        str: it.str.trim(),
        x: Array.isArray(it.transform) ? it.transform[4] : 0,
        y: Array.isArray(it.transform) ? it.transform[5] : 0,
        width: typeof it.width === 'number' ? it.width : 0
      }));

    const allLines = groupItemsIntoLines(items, 4);
    const midX = viewport.width * 0.50;
    const topThresholdY = viewport.height * 0.65;

    const topLeftLines = groupItemsIntoLines(items.filter(it => it.y >= topThresholdY && it.x < midX));
    const topRightLines = groupItemsIntoLines(items.filter(it => it.y >= topThresholdY && it.x >= midX));
    const bodyLines = groupItemsIntoLines(items.filter(it => it.y < topThresholdY));

    const formattedBody = [];
    bodyLines.forEach(l => {
      const parts = splitLineByGap(l.items, 24);
      if (parts.length > 1) {
        formattedBody.push(parts.join('  |  '));
      } else {
        formattedBody.push(l.text);
      }
    });

    const pageText =
      `--- หน้า ${pageNum} ---\n` +
      [
        ...topLeftLines.map(l => `[L] ${l.text}`),
        ...topRightLines.map(l => `[R] ${l.text}`),
        ...formattedBody
      ].join('\n');

    pageBlocks.push(pageText);

    const detectedChecks = detectCheckboxesOnPage({
      pageNum,
      allLines,
      ctx,
      canvasW: canvas.width,
      canvasH: canvas.height,
      pdfW: viewport.width,
      pdfH: viewport.height
    });

    pagesStructured.push({
      pageNum,
      text: pageText,
      allLines,
      detectedChecks
    });
  }

  return {
    numPages: pdf.numPages,
    fullText: pageBlocks.join('\n\n'),
    pagesStructured
  };
}

function setFieldValueByName(fieldName, value) {
  if (value === undefined || value === null) return false;
  const el = document.querySelector(`[data-field="${fieldName}"]`);
  if (!el) return false;

  if (el.type === 'checkbox') {
    el.checked = Boolean(value);
    return true;
  }

  const cleaned = cleanThaiSpacing(sanitizePfcFieldValue(fieldName, value));
  if (!cleaned) return false;

  if (el.tagName === 'SELECT') {
    const isTrUnit = fieldName.startsWith('tr_');
    const normalizedTarget = (isTrUnit ? normalizeTrUnitToken(cleaned) : normalizeUnitToken(cleaned)) || cleaned;
    const norm = normalizedTarget.replace(/\s+/g, '').toLowerCase();

    let matchedOpt = Array.from(el.options).find(opt => {
      const optNorm = (isTrUnit ? normalizeTrUnitToken(opt.value) : normalizeUnitToken(opt.value) || opt.value).replace(/\s+/g, '').toLowerCase();
      const textNorm = (isTrUnit ? normalizeTrUnitToken(opt.text) : normalizeUnitToken(opt.text) || opt.text).replace(/\s+/g, '').toLowerCase();
      return optNorm === norm || textNorm === norm;
    });

    if (!matchedOpt && normalizedTarget) {
      matchedOpt = document.createElement('option');
      matchedOpt.value = normalizedTarget;
      matchedOpt.textContent = normalizedTarget;
      el.appendChild(matchedOpt);
    }

    if (matchedOpt) {
      el.value = matchedOpt.value;
      el.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    }
    return false;
  }

  el.value = cleaned;
  syncTransformerMetaFields(fieldName, cleaned);
  return true;
}

function cleanExtractedValue(val) {
  return cleanThaiSpacing(
    String(val || '')
      .replace(/\s+(?:Location|PEA\s*Site|Site|Device\s*No\.?|Customer|Responsibility)\b.*$/i, '')
      .replace(/^[:\-]\s*/, '')
      .replace(/\s*[:\-]\s*$/, '')
  );
}

function isPureLabelOrHeader(str) {
  return /^(?:Customer|Location|PEA\s*Site|Site|Device\s*No\.?|Manufacture|Type|Rated|Year\s+of\s+manufacture|Rated\s+frequency|Rated\s+voltage|Rated\s+normal\s+current|Capacitive\s+Reactance|Rated\s+Capacitance|Serial\s*no\.?|CT\s*Ratio|PF\s*setting|Name|Date|Company|Signature|Remark|Standard|หมายเหตุ|Responsibility|Tested\s*by|Test\s*by|Checked\s*by|Witnessed\s*by|Checked)$/i.test(String(str || '').trim());
}

function normalizePageLines(pageText) {
  const rawLines = String(pageText || '')
    .split(/\r?\n/)
    .map(l => cleanThaiSpacing(l.replace(/^\[[LR]\]\s*/, '')))
    .filter(Boolean);

  const lines = [];
  rawLines.forEach(l => {
    if (l.includes('  |  ')) {
      l.split('  |  ').forEach(seg => {
        const s = cleanThaiSpacing(seg);
        if (s) lines.push(s);
      });
    } else {
      lines.push(l);
    }
  });
  return { rawLines, lines };
}

function tokenizePageLines(rawLines) {
  const tokens = [];
  const combinedRe = new RegExp(`^(-|[0-9]+(?:[.,][0-9]+)?)\\s*(${UNIT_TOKEN_PATTERN})$`, 'i');
  const standaloneUnitRe = new RegExp(`^${UNIT_TOKEN_PATTERN}$`, 'i');

  rawLines.forEach(rLine => {
    const parts = String(rLine || '')
      .split(/\s*\|\s*|\s{2,}/)
      .map(s => cleanThaiSpacing(s))
      .filter(Boolean);

    parts.forEach(p => {
      const mCombined = p.match(combinedRe);
      if (mCombined) {
        tokens.push(mCombined[1].replace(/,/g, ''));
        tokens.push(normalizeUnitToken(mCombined[2]));
      } else if (standaloneUnitRe.test(p)) {
        tokens.push(normalizeUnitToken(p));
      } else {
        tokens.push(p);
      }
    });
  });

  return tokens;
}

function findValueAndUnitInTokens(tokens, phaseRegex, skipFirstNumberIf500 = false) {
  const unitRe = new RegExp(`^${UNIT_TOKEN_PATTERN}$`, 'i');

  for (let i = 0; i < tokens.length; i++) {
    const t = cleanThaiSpacing(tokens[i]);
    if (phaseRegex.test(t) && !/^[1-9][0-9]?\./.test(t)) {
      let numVal = '';
      let unitVal = '';
      for (let j = i + 1; j < Math.min(tokens.length, i + 10); j++) {
        const cand = cleanThaiSpacing(tokens[j]);
        if (/^(?:Phase\s*[ABC]|A\s*-\s*[a-zA-Z]|B\s*-\s*[a-zA-Z]|C\s*-\s*[a-zA-Z]|Standard|หมายเหตุ|Note|Responsibility|Test\s*by|Checked\s*by)/i.test(cand)) {
          break;
        }
        if (!numVal && /^(-|[0-9]+(?:[.,][0-9]+)?)$/.test(cand)) {
          const normNum = cand.replace(/,/g, '');
          if (skipFirstNumberIf500 && normNum === '500') continue;
          numVal = normNum;
        } else if (numVal && !unitVal && unitRe.test(cand)) {
          unitVal = normalizeUnitToken(cand);
          break;
        }
      }
      if (numVal) return { val: numVal, unit: unitVal || 'MΩ' };
    }
  }
  return null;
}

function extractCbOffMeasurements(rawLines) {
  const startIdx = rawLines.findIndex(l =>
    /CB\s*Status\s*:\s*OFF/i.test(l) ||
    /3\.\s*Circuit\s*Breaker\s*Insulation/i.test(l)
  );
  const endIdx = rawLines.findIndex((l, idx) =>
    idx > (startIdx > -1 ? startIdx : 0) &&
    /^4\.\s*Main\s*Distribution\s*Board/i.test(l)
  );

  const sliceLines = startIdx !== -1
    ? rawLines.slice(startIdx, endIdx !== -1 ? endIdx : rawLines.length)
    : rawLines;

  const numPattern = '-|[0-9]{1,3}(?:,[0-9]{3})*(?:\\.[0-9]+)?|[0-9]+(?:\\.[0-9]+)?';
  const unitRe = new RegExp(`^${UNIT_TOKEN_PATTERN}$`, 'i');
  const combinedRe = new RegExp(`^(${numPattern})\\s*(${UNIT_TOKEN_PATTERN})$`, 'i');
  const numOnlyRe = new RegExp(`^(?:${numPattern})$`);

  const phases = [
    { re: /^A\s*-\s*a$/i, fieldVal: 'off_v1', fieldUnit: 'off_u1', label: 'CB OFF A-a' },
    { re: /^B\s*-\s*b$/i, fieldVal: 'off_v2', fieldUnit: 'off_u2', label: 'CB OFF B-b' },
    { re: /^C\s*-\s*c$/i, fieldVal: 'off_v3', fieldUnit: 'off_u3', label: 'CB OFF C-c' }
  ];

  const rowResults = phases.map(() => null);

  sliceLines.forEach(rLine => {
    if (/100\s*[-–—]\s*1000/.test(rLine)) return;
    const cols = String(rLine || '')
      .split(/\s*\|\s*|\s{2,}/)
      .map(s => cleanThaiSpacing(s))
      .filter(Boolean);

    phases.forEach((p, pIdx) => {
      if (rowResults[pIdx]) return;
      const phaseIdx = cols.findIndex(c => p.re.test(c));
      if (phaseIdx === -1) return;

      const rightCols = cols.slice(phaseIdx + 1);
      for (let i = 0; i < rightCols.length; i++) {
        const cur = rightCols[i];
        const mComb = cur.match(combinedRe);
        if (mComb) {
          rowResults[pIdx] = {
            val: mComb[1],
            unit: normalizeUnitToken(mComb[2]) || 'MΩ'
          };
          break;
        }
        if (numOnlyRe.test(cur)) {
          const next = rightCols[i + 1] || '';
          const mNextComb = next.match(combinedRe);
          if (mNextComb && !numOnlyRe.test(mNextComb[1])) {
            rowResults[pIdx] = {
              val: cur,
              unit: normalizeUnitToken(mNextComb[2]) || 'MΩ'
            };
            break;
          }
          rowResults[pIdx] = {
            val: cur,
            unit: unitRe.test(next) ? normalizeUnitToken(next) : 'MΩ'
          };
          break;
        }
      }
    });
  });

  const tokens = tokenizePageLines(sliceLines);
  return phases.map((p, idx) => ({
    ...p,
    result: rowResults[idx] || findValueAndUnitInTokens(tokens, p.re, false)
  }));
}

function extractPage1TechnicalData(allLines, lines, rawLines, matched) {
  const techMappings = [
    { label: 'Capacitor Rated (kVar)', field: 'cap_rated', re: /^Rated\s+([0-9.,]+)\s*kVar/i },
    { label: 'Rated Frequency (Hz)', field: 'cap_freq', re: /^Rated\s+frequency\s+([0-9.,]+)\s*Hz/i },
    { label: 'Rated Voltage (V)', field: 'cap_volt', re: /^Rated\s+voltage\s+([0-9.,]+)\s*V/i },
    { label: 'Rated Normal Current (A)', field: 'cap_curr', re: /^Rated\s+normal\s+current\s+([0-9.,]+)\s*A/i },
    { label: 'Capacitive Reactance (Ohm)', field: 'cap_react', re: /^Capacitive\s+Reactance\s+([0-9.,]+)\s*Ohm/i },
    { label: 'Rated Capacitance (µF/Phase)', field: 'cap_cap', re: /^Rated\s+Capacitance\s+([0-9.,]+)\s*(?:μ|µ)F/i },
    { label: 'Year of manufacture', field: 'cap_year', re: /^Year\s+of\s+manufacture\s+(.+)$/i },
    { label: 'PFC Serial no.', field: 'pfc_sn', re: /^Serial\s*no\.?\s+(.+)$/i },
    { label: 'CT Ratio', field: 'pfc_ct', re: /^CT\s*Ratio\s+(.+)$/i },
    { label: 'PF setting', field: 'pfc_pf', re: /^PF\s*setting\s+(.+)$/i }
  ];

  techMappings.forEach(item => {
    const val = extractLabelFromLines(lines, [item.re], false);
    if (val && setFieldValueByName(item.field, val)) {
      matched.push({ label: item.label, value: val });
    }
  });

  if (Array.isArray(allLines) && allLines.length) {
    const cleanFieldVal = (str) =>
      cleanThaiSpacing(String(str || '').replace(/^[.\-–—_]+|[.\-–—_]+$/g, '')).trim();

    const getItemsNearY = (yCenter, yTol = 6, xMin = 0, xMax = 9999) =>
      allLines
        .filter(l => Math.abs(l.y - yCenter) <= yTol)
        .flatMap(l => l.items)
        .filter(it => it.x >= xMin && it.x <= xMax)
        .sort((a, b) => a.x - b.x);

    const joinItemsText = (arr) => cleanFieldVal(arr.map(it => it.str).join(' '));

    const capHdr = allLines.find(l => /\bCAPACITOR\b/i.test(l.text));
    const magHdr = allLines.find(l => /\bMAGNETIC\b/i.test(l.text));
    const pfcHdr = allLines.find(l => /POWER\s+FACTOR\s+CONTROLLER/i.test(l.text));

    const capHdrItem = capHdr ? capHdr.items.find(it => /CAPACITOR/i.test(it.str)) : null;
    const magHdrItem = magHdr ? magHdr.items.find(it => /MAGNETIC/i.test(it.str)) : null;
    const pfcHdrItem = pfcHdr ? pfcHdr.items.find(it => /POWER/i.test(it.str)) : null;

    const capXMin = capHdrItem ? capHdrItem.x - 15 : 0;
    const magXMin = magHdrItem ? magHdrItem.x - 15 : 220;
    const pfcXMin = pfcHdrItem ? pfcHdrItem.x - 15 : 380;

    const capMfgLine = allLines.find(l =>
      l.items.some(it => it.x >= capXMin && it.x < magXMin + 20 && /^Manufacture$/i.test(it.str))
    );
    if (capMfgLine) {
      const mfgItem = capMfgLine.items.find(it => it.x >= capXMin && it.x < magXMin + 20 && /^Manufacture$/i.test(it.str));
      if (mfgItem) {
        const rightOfMfg = getItemsNearY(capMfgLine.y, 4, mfgItem.x + (mfgItem.width || 35), magXMin + 15);
        const nextMfgIdx = rightOfMfg.findIndex(it => /^Manufacture$/i.test(it.str));
        const valStr = cleanFieldVal(
          (nextMfgIdx !== -1 ? rightOfMfg.slice(0, nextMfgIdx) : rightOfMfg)
            .map(it => it.str)
            .join(' ')
        );
        if (valStr && !/^Type$/i.test(valStr) && setFieldValueByName('cap_mfg', valStr)) {
          matched.push({ label: 'Capacitor Manufacture', value: valStr });
        }
      }
    }

    const capRatedLine = allLines.find(l =>
      l.items.some(it => it.x >= capXMin && it.x < magXMin && /^Rated$/i.test(it.str))
    );
    const capMaxY = capMfgLine ? capMfgLine.y - 1 : 9999;
    const capMinY = capRatedLine ? capRatedLine.y + 1 : 0;

    const capTypeLines = allLines
      .filter(l =>
        l.y <= capMaxY &&
        l.y >= capMinY &&
        l.items.some(it => it.x >= capXMin && it.x < magXMin + 30)
      )
      .sort((a, b) => b.y - a.y);

    let capTypeVal = '';
    for (const cLine of capTypeLines) {
      const rowItems = [...cLine.items].sort((a, b) => a.x - b.x);
      const firstTypeIdx = rowItems.findIndex(it => it.x >= capXMin && it.x < magXMin + 25 && /^Type$/i.test(cleanFieldVal(it.str)));

      if (firstTypeIdx !== -1) {
        const afterFirstType = rowItems.slice(firstTypeIdx + 1);
        const secondTypeIdx = afterFirstType.findIndex(it => /^Type$/i.test(cleanFieldVal(it.str)));
        const candidateSlice = secondTypeIdx !== -1
          ? afterFirstType.slice(0, secondTypeIdx)
          : afterFirstType.filter(it => it.x < pfcXMin - 10);

        const afterType = cleanFieldVal(candidateSlice.map(it => it.str).join(' '));
        if (afterType && !/^Rated$/i.test(afterType)) {
          capTypeVal = afterType;
          break;
        }
      } else {
        const zoneItems = rowItems.filter(it => it.x >= capXMin && it.x < magXMin - 5);
        const rawCandidate = cleanFieldVal(zoneItems.map(it => it.str).join(' '));
        if (
          rawCandidate &&
          !/^(?:Year(?:\s+of\s+manufacture)?|Rated(?:\s+frequency|\s+voltage|\s+normal\s+current)?)$/i.test(rawCandidate)
        ) {
          capTypeVal = rawCandidate;
          break;
        }
      }
    }

    if (capTypeVal && setFieldValueByName('cap_type', capTypeVal)) {
      matched.push({ label: 'Capacitor Type', value: capTypeVal });
    }

    const magMfgLine = allLines.find(l =>
      l.items.some(it => it.x >= magXMin && it.x < pfcXMin && /^Manufacture$/i.test(it.str))
    );
    if (magMfgLine) {
      const mfgItem = magMfgLine.items.find(it => it.x >= magXMin && it.x < pfcXMin && /^Manufacture$/i.test(it.str));
      if (mfgItem) {
        const valStr = joinItemsText(
          getItemsNearY(magMfgLine.y, 4, mfgItem.x + (mfgItem.width || 35), pfcXMin - 5)
        );
        if (valStr && !/^Type$/i.test(valStr) && setFieldValueByName('mag_mfg', valStr)) {
          matched.push({ label: 'Magnetic Manufacture', value: valStr });
        }
      }
    }

    const magTypeLine = allLines.find(l =>
      l.items.some(it => it.x >= magXMin && it.x < pfcXMin && /^Type$/i.test(it.str))
    );
    if (magTypeLine) {
      const typeItem = magTypeLine.items.find(it => it.x >= magXMin && it.x < pfcXMin && /^Type$/i.test(it.str));
      if (typeItem) {
        const valStr = joinItemsText(
          getItemsNearY(magTypeLine.y, 4, typeItem.x + (typeItem.width || 20), pfcXMin - 5)
        );
        if (valStr && setFieldValueByName('mag_type', valStr)) {
          matched.push({ label: 'Magnetic Type', value: valStr });
        }
      }
    }

    const mccbHdr = allLines.find(l =>
      l.items.some(it => it.x >= magXMin && it.x < pfcXMin && /\bMCCB\b/i.test(it.str))
    );
    const mccbStartY = mccbHdr ? mccbHdr.y + 4 : 9999;

    const mccbMfgLine = allLines.find(l =>
      l.y <= mccbStartY &&
      l.items.some(it => it.x >= magXMin && it.x < pfcXMin && /^Manufacture$/i.test(it.str))
    );
    if (mccbMfgLine) {
      const mfgItem = mccbMfgLine.items.find(it => it.x >= magXMin && it.x < pfcXMin && /^Manufacture$/i.test(it.str));
      if (mfgItem) {
        const valStr = joinItemsText(
          getItemsNearY(mccbMfgLine.y, 4, mfgItem.x + (mfgItem.width || 35), pfcXMin - 5)
        );
        if (valStr && setFieldValueByName('mccb_mfg', valStr)) {
          matched.push({ label: 'MCCB Manufacture', value: valStr });
        }
      }
    }

    const mccbTypeLine = allLines.find(l =>
      l.y <= mccbStartY &&
      l.items.some(it => it.x >= magXMin && it.x < pfcXMin && /^Type$/i.test(it.str))
    );
    if (mccbTypeLine) {
      const typeItem = mccbTypeLine.items.find(it => it.x >= magXMin && it.x < pfcXMin && /^Type$/i.test(it.str));
      if (typeItem) {
        const valStr = joinItemsText(
          getItemsNearY(mccbTypeLine.y, 4, typeItem.x + (typeItem.width || 20), pfcXMin - 5)
        );
        if (valStr && setFieldValueByName('mccb_type', valStr)) {
          matched.push({ label: 'MCCB Type', value: valStr });
        }
      }
    }

    const pfcMfgLine = allLines.find(l =>
      l.items.some(it => it.x >= pfcXMin && /^Manufacture$/i.test(it.str))
    );
    if (pfcMfgLine) {
      const mfgItem = pfcMfgLine.items.find(it => it.x >= pfcXMin && /^Manufacture$/i.test(it.str));
      if (mfgItem) {
        const valStr = joinItemsText(
          getItemsNearY(pfcMfgLine.y, 4, mfgItem.x + (mfgItem.width || 35), 9999)
        );
        if (valStr && setFieldValueByName('pfc_mfg', valStr)) {
          matched.push({ label: 'PFC Manufacture', value: valStr });
        }
      }
    }

    const pfcTypeLine = allLines.find(l =>
      l.items.some(it => it.x >= pfcXMin && /^Type$/i.test(it.str))
    );
    if (pfcTypeLine) {
      const typeItem = pfcTypeLine.items.find(it => it.x >= pfcXMin && /^Type$/i.test(it.str));
      if (typeItem) {
        const valStr = joinItemsText(
          getItemsNearY(pfcTypeLine.y, 4, typeItem.x + (typeItem.width || 20), 9999)
        );
        if (valStr && setFieldValueByName('pfc_type', valStr)) {
          matched.push({ label: 'PFC Type', value: valStr });
        }
      }
    }

    const reactLine = allLines.find(l => /Capacitive\s+Reactance/i.test(l.text));
    if (reactLine) {
      const mReact = reactLine.text.match(/Capacitive\s+Reactance\s+([0-9.,]+)/i);
      if (mReact && mReact[1] && setFieldValueByName('cap_react', mReact[1])) {
        matched.push({ label: 'Capacitive Reactance (Ohm)', value: mReact[1] });
      }
    }

    const capValLine = allLines.find(l => /Rated\s+Capacitance/i.test(l.text));
    if (capValLine) {
      const mCap = capValLine.text.match(/Rated\s+Capacitance\s+([0-9.,]+)/i);
      if (mCap && mCap[1] && setFieldValueByName('cap_cap', mCap[1])) {
        matched.push({ label: 'Rated Capacitance (µF/Phase)', value: mCap[1] });
      }
    }
  }

  if (!document.querySelector('[data-field="cap_type"]')?.value) {
    for (const rLine of rawLines) {
      const flat = cleanThaiSpacing(rLine.replace(/\s*\|\s*/g, ' '));
      const mCapType = flat.match(/^Type\s+([A-Za-z0-9._-]+(?:\s+[A-Za-z0-9._-]+)*?)\s+Type\b/i);
      if (mCapType && mCapType[1] && setFieldValueByName('cap_type', mCapType[1])) {
        matched.push({ label: 'Capacitor Type', value: mCapType[1] });
        break;
      }
    }
  }

  const capMfgVal = extractLabelFromLines(lines, [/^Manufacture\s+(.+?)(?:\s+Manufacture)?$/i], false);
  if (capMfgVal && !document.querySelector('[data-field="cap_mfg"]')?.value && setFieldValueByName('cap_mfg', capMfgVal)) {
    matched.push({ label: 'Capacitor Manufacture', value: capMfgVal });
  }
  for (let i = 0; i < rawLines.length; i++) {
    const line = rawLines[i];
    if (/Manufacture/i.test(line) && line.includes('  |  ')) {
      const segs = line.split('  |  ').map(s => cleanThaiSpacing(s));
      const magIdx = segs.findIndex(s => /^Manufacture$/i.test(s));
      if (magIdx > 0 && !document.querySelector('[data-field="mag_mfg"]')?.value) {
        const beforeMag = segs[magIdx - 1].replace(/^Manufacture\s+/i, '').trim();
        if (beforeMag && beforeMag !== capMfgVal && setFieldValueByName('mag_mfg', beforeMag)) {
          matched.push({ label: 'Magnetic Manufacture', value: beforeMag });
        }
      }
      break;
    }
  }
}

function extractLabelFromLines(lines, patternList, allowNextLine = true) {
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    for (const pat of patternList) {
      const m = line.match(pat);
      if (m) {
        const candidate = cleanExtractedValue(m[1] || '');
        if (candidate && !isPureLabelOrHeader(candidate)) {
          return candidate;
        }
        if (allowNextLine) {
          const nextLine = cleanExtractedValue(lines[i + 1] || '');
          if (nextLine && !isPureLabelOrHeader(nextLine) && !/^---\s*หน้า\s*\d+\s*---$/.test(nextLine)) {
            return nextLine;
          }
        }
      }
    }
  }
  return '';
}

function extractResponsibilityRowValues(lines, labelRegex) {
  const stopRegex = /^(?:Company|Name|Signature|Date|หมายเหตุ|Note|Comments?|Responsibility|Tested\s*by|Test\s*by|Checked\s*by|Witnessed\s*by|---\s*หน้า\s*\d+\s*---)$/i;
  for (let i = 0; i < lines.length; i++) {
    const line = cleanThaiSpacing(lines[i]);
    const inlineMatch = line.match(new RegExp(`^(?:${labelRegex.source})\\s*[:\\-|]?\\s*(.*)$`, 'i'));
    if (inlineMatch) {
      const afterLabel = cleanExtractedValue(inlineMatch[1] || '');
      if (afterLabel && !isPureLabelOrHeader(afterLabel)) {
        return afterLabel;
      }
      const collected = [];
      for (let j = i + 1; j < Math.min(lines.length, i + 5); j++) {
        const next = cleanThaiSpacing(lines[j]);
        if (!next || stopRegex.test(next)) break;
        if (!isPureLabelOrHeader(next)) {
          collected.push(next);
        }
      }
      if (collected.length) {
        return collected.join('  ');
      }
    }
  }
  return '';
}

function splitResponsibilityColumns(rawStr, mode = 'generic') {
  const cleaned = cleanThaiSpacing(String(rawStr || ''));
  if (!cleaned) return [];

  if (mode === 'company') {
    const peaMatches = cleaned.match(/Provincial\s+Electricity\s+Authority/gi);
    if (peaMatches && peaMatches.length) {
      return peaMatches.map(s => cleanThaiSpacing(s));
    }
  }

  if (mode === 'name') {
    const titledMatches = cleaned.match(/(?:Mr\.|Ms\.|Mrs\.|นาย|นาง|นางสาว)\s*[A-Za-zก-๙]+(?:\s+[A-Za-zก-๙.]+)*/g);
    if (titledMatches && titledMatches.length >= 2) {
      return titledMatches.map(s => cleanThaiSpacing(s));
    }
  }

  if (mode === 'date') {
    const dateMatches = cleaned.match(/(\d{1,2}\s+[A-Za-zก-๙]+\s+\d{4}|\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}|\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})/g);
    if (dateMatches && dateMatches.length) {
      return dateMatches.map(s => cleanThaiSpacing(s));
    }
  }

  const splitParts = cleaned
    .split(/\s{2,}|\s+\|\s+/)
    .map(s => cleanThaiSpacing(s))
    .filter(s => s && !isPureLabelOrHeader(s));

  if (splitParts.length > 1) {
    return splitParts;
  }

  return [cleaned];
}

function parseResponsibilityFromPage(lines, prefix, pageLabel, matched) {
  const respStartIdx = lines.findIndex(l => /^Responsibility\b/i.test(l));
  const scopedLines = respStartIdx !== -1 ? lines.slice(respStartIdx) : lines;

  const compLine = extractResponsibilityRowValues(scopedLines, /Company/) || extractLabelFromLines(lines, [/^Company\s+(.+)$/i], false);
  if (compLine) {
    const parts = splitResponsibilityColumns(compLine, 'company');
    if (parts[0] && setFieldValueByName(`${prefix}_t_comp`, parts[0])) {
      matched.push({ label: `${pageLabel} Tested by (Company)`, value: parts[0] });
    }
    if (parts[1] && setFieldValueByName(`${prefix}_c_comp`, parts[1])) {
      matched.push({ label: `${pageLabel} Checked by (Company)`, value: parts[1] });
    }
    if (parts[2] && setFieldValueByName(`${prefix}_w_comp`, parts[2])) {
      matched.push({ label: `${pageLabel} Witnessed by (Company)`, value: parts[2] });
    }
  }

  const nameLine = extractResponsibilityRowValues(scopedLines, /Name/) || extractLabelFromLines(lines, [/^Name\s+(.+)$/i], false);
  if (nameLine) {
    const parts = splitResponsibilityColumns(nameLine, 'name');
    if (parts[0] && setFieldValueByName(`${prefix}_t_name`, parts[0])) {
      matched.push({ label: `${pageLabel} Tested by (Name)`, value: parts[0] });
    }
    if (parts[1] && setFieldValueByName(`${prefix}_c_name`, parts[1])) {
      matched.push({ label: `${pageLabel} Checked by (Name)`, value: parts[1] });
    }
    if (parts[2] && setFieldValueByName(`${prefix}_w_name`, parts[2])) {
      matched.push({ label: `${pageLabel} Witnessed by (Name)`, value: parts[2] });
    }
  }

  const dateLine = extractResponsibilityRowValues(scopedLines, /Date/) || extractLabelFromLines(lines, [/^Date\s+(.+)$/i], false);
  if (dateLine) {
    const dateMatches = splitResponsibilityColumns(dateLine, 'date');
    if (dateMatches && dateMatches[0] && setFieldValueByName(`${prefix}_t_date`, dateMatches[0])) {
      matched.push({ label: `${pageLabel} Test Date`, value: dateMatches[0] });
    }
    if (dateMatches && dateMatches[1] && setFieldValueByName(`${prefix}_c_date`, dateMatches[1])) {
      matched.push({ label: `${pageLabel} Check Date`, value: dateMatches[1] });
    }
    if (dateMatches && dateMatches[2] && setFieldValueByName(`${prefix}_w_date`, dateMatches[2])) {
      matched.push({ label: `${pageLabel} Witness Date`, value: dateMatches[2] });
    }
  }
}

function findTrInsulationRowData(tokens, rowRegex) {
  const unitRe = new RegExp(`^${UNIT_TOKEN_PATTERN}$`, 'i');
  for (let i = 0; i < tokens.length; i++) {
    const t = cleanThaiSpacing(tokens[i]);
    if (rowRegex.test(t)) {
      const nums = [];
      let unitVal = '';
      for (let j = i + 1; j < Math.min(tokens.length, i + 12); j++) {
        const cand = cleanThaiSpacing(tokens[j]);
        if (/^(?:HV\s*to\s*GND|LV\s*to\s*GND|HV\s*to\s*LV|3\.\s*Earthing|Should\s+be|Remark|Responsibility)/i.test(cand)) {
          break;
        }
        if (/^[0-9]+(?:[.,][0-9]+)?$/.test(cand)) {
          nums.push(cand.replace(/,/g, ''));
        } else if (!unitVal && unitRe.test(cand)) {
          unitVal = normalizeTrUnitToken(cand);
        }
      }
      if (nums.length >= 2) {
        return {
          voltage: nums[0],
          resistance: nums[1],
          unit: unitVal || 'GΩ'
        };
      }
      if (nums.length === 1) {
        return {
          voltage: '',
          resistance: nums[0],
          unit: unitVal || 'GΩ'
        };
      }
    }
  }
  return null;
}

function parseTransformerPdfSection(rawLines, lines, detectedChecks, matched, respPrefix = 'tr1', allLines = null) {
  const pageTitle = respPrefix === 'tr2' ? 'TR2' : 'TR';
  const customerVal = extractLabelFromLines(lines, [/^Customer\s*[:\-]?\s*(.*)$/i]);
  const locationVal = extractLabelFromLines(lines, [/^Location\s*[:\-]?\s*(.*)$/i]);
  const siteVal = extractLabelFromLines(lines, [/^(?:PEA\s*Site|Site)\s*[:\-]?\s*(.*)$/i]);
  const deviceVal = extractLabelFromLines(lines, [/^Device\s*No\.?\s*[:\-]?\s*(.*)$/i]);

  if (customerVal && setFieldValueByName('tr_customer', customerVal)) matched.push({ label: `${pageTitle} Customer`, value: customerVal });
  if (locationVal && setFieldValueByName('tr_location', locationVal)) matched.push({ label: `${pageTitle} Location`, value: locationVal });
  if (siteVal && setFieldValueByName('tr_site', siteVal)) matched.push({ label: `${pageTitle} Site`, value: siteVal });
  if (deviceVal && setFieldValueByName('tr_device', deviceVal)) matched.push({ label: `${pageTitle} Device No.`, value: deviceVal });

  const trSpecMappings = [
    { field: 'tr_mfg', label: 'TR Manufacture', re: /^Manufacture\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_year', label: 'TR Year of manufacture', re: /^Year\s+of\s+manufacture\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_freq', label: 'TR Rated frequency', re: /^Rated\s+frequency\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_vector', label: 'TR Vector-group symbol', re: /^Vector[- ]group\s+symbol\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_power', label: 'TR Rated power', re: /^Rated\s+power\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_cooling', label: 'TR Type of cooling', re: /^Type\s+of\s+cooling\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_hv_v', label: 'TR Rated voltage HV', re: /^Rated\s+voltage\s+HV\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_lv_v', label: 'TR Rated voltage LV', re: /^Rated\s+voltage\s+LV\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_hv_a', label: 'TR Rated current HV', re: /^Rated\s+current\s+HV\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_lv_a', label: 'TR Rated current LV', re: /^Rated\s+current\s+LV\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_sn', label: 'TR Serial no.', re: /^Serial\s*no\.?\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_oil_rise', label: 'TR Oil temp rise', re: /^Oil\s+temperature\s+rise\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_wnd_rise', label: 'TR Winding temp rise', re: /^Winding\s+temperature\s+rise\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_ambient_temp', label: 'TR Ambient temp', re: /^Max\.?\s*ambient\s+temperature\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_imp', label: 'TR Impedance voltage', re: /^Impedance\s+voltage(?:\s+at\s+[^\s0-9.,]+(?:\s+[^\s0-9.,]+)*)?\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_oil_qty', label: 'TR Oil quantity', re: /^Oil\s+quantity\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_untank_mass', label: 'TR Untank mass', re: /^Untank\s+mass\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_mass', label: 'TR Total mass', re: /^Total\s+mass\s*[:\-]?\s*([0-9.,]+)/i },
    { field: 'tr_pea_no', label: 'TR PEA No.', re: /^PEA\s*No\.?\s*[:\-]?\s*(.+)$/i },
    { field: 'tr_tap', label: 'TR Tap position', re: /^Tap\s+position\s*[:\-]?\s*(.+)$/i }
  ];

  trSpecMappings.forEach(item => {
    const val = extractLabelFromLines(lines, [item.re], false);
    if (val && setFieldValueByName(item.field, val)) {
      matched.push({ label: item.label, value: val });
    }
  });

  if (!document.querySelector('[data-field="tr_imp"]')?.value) {
    const impValFromLines = extractLabelFromLines(lines, [/Impedance\s+voltage.*?\b([0-9]+(?:[.,][0-9]+)?)\b/i], false);
    if (impValFromLines && setFieldValueByName('tr_imp', impValFromLines)) {
      matched.push({ label: 'TR Impedance voltage', value: impValFromLines });
    } else if (Array.isArray(allLines)) {
      const impLine = allLines.find(l => /Impedance\s+voltage/i.test(l.text));
      if (impLine) {
        const sortedItems = [...impLine.items].sort((a, b) => a.x - b.x);
        const numItem = sortedItems.find(it => /^[0-9]+(?:[.,][0-9]+)?$/.test(it.str.trim()));
        if (numItem && setFieldValueByName('tr_imp', numItem.str.trim())) {
          matched.push({ label: 'TR Impedance voltage', value: numItem.str.trim() });
        }
      }
    }
  }

  if (detectedChecks && detectedChecks.hasTrVisual && detectedChecks.trVisual) {
    let checkedCount = 0;
    for (let k = 1; k <= 8; k++) {
      const fKey = `tr_chk${k}`;
      const isChk = Boolean(detectedChecks.trVisual[fKey]);
      setFieldValueByName(fKey, isChk);
      if (isChk) checkedCount++;
    }
    if (checkedCount > 0) {
      matched.push({ label: `${pageTitle} Visual Inspection`, value: `✓ Checked ${checkedCount}/8 รายการ` });
    }
  }

  const visRowPatterns = [
    { idx: 1, re: /^1\.\s*Cleaning\s+and\s+tightening/i },
    { idx: 2, re: /^2\.\s*Bushing\s+undamaged/i },
    { idx: 3, re: /^3\.\s*Connection\s+check/i },
    { idx: 4, re: /^4\.\s*Oil\s+level\s+check/i },
    { idx: 5, re: /^5\.\s*Oil\s+drain\s+valve\s+check/i },
    { idx: 6, re: /^6\.\s*Dehydrating\s+breather/i },
    { idx: 7, re: /^7\.\s*High\s+voltage\s+fuse/i },
    { idx: 8, re: /^8\.\s*Low\s+voltage\s+fuse/i }
  ];

  visRowPatterns.forEach(vRow => {
    for (const rLine of rawLines) {
      const cols = String(rLine || '')
        .split(/\s*\|\s*|\s{2,}/)
        .map(s => fixThaiWords(String(s || '').trim()))
        .filter(Boolean);
      if (cols.length >= 2 && vRow.re.test(cleanThaiSpacing(cols[0]))) {
        const remCandidate = cols.slice(1).find(c =>
          !/^(?:Checked|Unchecked|Pass|Fail|✓|✔|x|X)$/i.test(c.trim()) &&
          !vRow.re.test(cleanThaiSpacing(c))
        );
        if (remCandidate && setFieldValueByName(`tr_rem${vRow.idx}`, remCandidate)) {
          matched.push({ label: `${pageTitle} Visual #${vRow.idx} Remark`, value: remCandidate });
        }
        break;
      }
    }
  });

  if (detectedChecks && detectedChecks.hasTrInsStatus && detectedChecks.trInsStatus) {
    setFieldValueByName('tr_ins_pass', Boolean(detectedChecks.trInsStatus.pass));
    setFieldValueByName('tr_ins_fail', Boolean(detectedChecks.trInsStatus.fail));
    const insSt = [];
    if (detectedChecks.trInsStatus.pass) insSt.push('Pass');
    if (detectedChecks.trInsStatus.fail) insSt.push('Fail');
    if (insSt.length) {
      matched.push({ label: `${pageTitle} ข้อ 2 สถานะ`, value: insSt.join(', ') });
    }
  }

  if (detectedChecks && detectedChecks.hasTrEarthStatus && detectedChecks.trEarthStatus) {
    setFieldValueByName('tr_earth_pass', Boolean(detectedChecks.trEarthStatus.pass));
    setFieldValueByName('tr_earth_cond', Boolean(detectedChecks.trEarthStatus.cond));
    setFieldValueByName('tr_earth_fail', Boolean(detectedChecks.trEarthStatus.fail));
    const earthSt = [];
    if (detectedChecks.trEarthStatus.pass) earthSt.push('Pass');
    if (detectedChecks.trEarthStatus.cond) earthSt.push('Pass with Condition');
    if (detectedChecks.trEarthStatus.fail) earthSt.push('Fail');
    if (earthSt.length) {
      matched.push({ label: `${pageTitle} ข้อ 3 สถานะ`, value: earthSt.join(', ') });
    }
  }

  if (detectedChecks && detectedChecks.hasTrOilStatus && detectedChecks.trOilStatus) {
    setFieldValueByName('tr_oil_pass', Boolean(detectedChecks.trOilStatus.pass));
    setFieldValueByName('tr_oil_fail', Boolean(detectedChecks.trOilStatus.fail));
    const oilSt = [];
    if (detectedChecks.trOilStatus.pass) oilSt.push('Pass');
    if (detectedChecks.trOilStatus.fail) oilSt.push('Fail');
    if (oilSt.length) {
      matched.push({ label: `${pageTitle} ข้อ 4 สถานะ`, value: oilSt.join(', ') });
    }
  }

  const trTokens = tokenizePageLines(rawLines);
  const trInsRows = [
    { re: /^HV\s*to\s*GND$/i, vField: 'tr_ins_v1', rField: 'tr_ins_r1', uField: 'tr_ins_u1', label: 'TR Insulation HV to GND' },
    { re: /^LV\s*to\s*GND$/i, vField: 'tr_ins_v2', rField: 'tr_ins_r2', uField: 'tr_ins_u2', label: 'TR Insulation LV to GND' },
    { re: /^HV\s*to\s*LV$/i, vField: 'tr_ins_v3', rField: 'tr_ins_r3', uField: 'tr_ins_u3', label: 'TR Insulation HV to LV' }
  ];

  trInsRows.forEach(item => {
    const found = findTrInsulationRowData(trTokens, item.re) || findValueAndUnitInTokens(trTokens, item.re, false);
    if (found) {
      if (found.voltage) {
        setFieldValueByName(item.vField, found.voltage);
        matched.push({ label: `${item.label} Test Voltage (Vdc)`, value: `${found.voltage} Vdc` });
      }
      const resVal = found.resistance || found.val;
      if (resVal) {
        setFieldValueByName(item.rField, resVal);
        setFieldValueByName(item.uField, normalizeTrUnitToken(found.unit));
        matched.push({ label: item.label, value: `${resVal} ${found.unit}` });
      }
    }
  });

  const trEarthRows = [
    { re: /Transformer\s*\/?\s*High\s*Voltage/i, vField: 'tr_earth_v1', uField: 'tr_earth_u1', label: 'TR Earth Transformer/HV' },
    { re: /^Meter$/i, vField: 'tr_earth_v2', uField: 'tr_earth_u2', label: 'TR Earth Meter' },
    { re: /^Low\s*Voltage$/i, vField: 'tr_earth_v3', uField: 'tr_earth_u3', label: 'TR Earth Low Voltage' }
  ];

  trEarthRows.forEach(item => {
    const found = findValueAndUnitInTokens(trTokens, item.re, false);
    if (found) {
      setFieldValueByName(item.vField, found.val);
      setFieldValueByName(item.uField, normalizeTrUnitToken(found.unit || 'Ω'));
      matched.push({ label: item.label, value: `${found.val} ${found.unit || 'Ω'}` });
    }
  });

  for (let s = 1; s <= 6; s++) {
    for (const rLine of rawLines) {
      const flat = cleanThaiSpacing(rLine.replace(/\s*\|\s*/g, ' '));
      const mBd = flat.match(new RegExp(`^${s}\\s+([0-9]+(?:\\.[0-9]+)?)\\b`));
      if (mBd && mBd[1]) {
        setFieldValueByName(`tr_oil_bd${s}`, mBd[1]);
        matched.push({ label: `TR Oil Test #${s}`, value: `${mBd[1]} kV/2.5mm.` });
        break;
      }
    }
  }

  recalculateTrDerivedValues();
  parseResponsibilityFromPage(lines, respPrefix, pageTitle, matched);
}

function parseAndFillFromPdfText(rawText, pagesStructured = null) {
  const matched = [];

  const sectionsByPage = [];
  const pageSplitRegex = /---\s*หน้า\s*(\d+)\s*---/g;
  let matchExec;
  const markers = [];
  while ((matchExec = pageSplitRegex.exec(rawText)) !== null) {
    markers.push({ pageNum: parseInt(matchExec[1], 10), index: matchExec.index + matchExec[0].length });
  }

  if (markers.length) {
    for (let i = 0; i < markers.length; i++) {
      const start = markers[i].index;
      const end = i + 1 < markers.length ? markers[i + 1].index - (`--- หน้า ${markers[i + 1].pageNum} ---`).length : rawText.length;
      const pageNum = markers[i].pageNum;
      const struct = Array.isArray(pagesStructured)
        ? pagesStructured.find(p => p.pageNum === pageNum)
        : null;
      sectionsByPage.push({
        pageNum,
        text: rawText.slice(start, end),
        allLines: struct ? struct.allLines : null,
        detectedChecks: struct ? struct.detectedChecks : null
      });
    }
  } else {
    const firstStruct = Array.isArray(pagesStructured) && pagesStructured[0] ? pagesStructured[0] : null;
    sectionsByPage.push({
      pageNum: 1,
      text: rawText,
      allLines: firstStruct ? firstStruct.allLines : null,
      detectedChecks: firstStruct ? firstStruct.detectedChecks : null
    });
  }

  let trSectionCount = 0;

  sectionsByPage.forEach(sec => {
    const { rawLines, lines } = normalizePageLines(sec.text);

    const isTrPage = lines.some(l => /Distribution\s+Transformer/i.test(l));
    const isPage1 = !isTrPage && (sec.pageNum === 1 || lines.some(l => /Switching\s+Capacitor\s+Bank/i.test(l)));
    const isPage2 = !isTrPage && !isPage1 && (sec.pageNum === 2 || lines.some(l => /Circuit\s+Breaker\s+Contact\s+Resistance/i.test(l)));
    const isPage3 = !isTrPage && !isPage1 && !isPage2 && (sec.pageNum === 3 || lines.some(l => /Power\s+Cable\s+Insulation\s+Resistance/i.test(l)));

    if (isTrPage) {
      trSectionCount += 1;
      const respPrefix = trSectionCount >= 2 ? 'tr2' : 'tr1';
      parseTransformerPdfSection(rawLines, lines, sec.detectedChecks, matched, respPrefix, sec.allLines);
      return;
    }

    const customerVal = extractLabelFromLines(lines, [/^Customer\s*[:\-]?\s*(.*)$/i]);
    const locationVal = extractLabelFromLines(lines, [/^Location\s*[:\-]?\s*(.*)$/i]);
    const siteVal = extractLabelFromLines(lines, [/^(?:PEA\s*Site|Site)\s*[:\-]?\s*(.*)$/i]);
    const deviceVal = extractLabelFromLines(lines, [/^Device\s*No\.?\s*[:\-]?\s*(.*)$/i]);

    if (isPage1) {
      if (customerVal && setFieldValueByName('p1_customer', customerVal)) matched.push({ label: 'หน้า 1 Customer', value: customerVal });
      if (locationVal && setFieldValueByName('p1_location', locationVal)) matched.push({ label: 'หน้า 1 Location', value: locationVal });
      if (siteVal && setFieldValueByName('p1_site', siteVal)) matched.push({ label: 'หน้า 1 PEA Site', value: siteVal });
      if (deviceVal && setFieldValueByName('p1_device', deviceVal)) matched.push({ label: 'หน้า 1 Device No.', value: deviceVal });

      extractPage1TechnicalData(sec.allLines, lines, rawLines, matched);

      if (sec.detectedChecks && sec.detectedChecks.p1Visual) {
        const visLabels = {
          p1_v1: '1. Cleaning and tightening',
          p1_v2: '2. Power factor controller check',
          p1_v2a: 'Auto Mode',
          p1_v2b: 'Manual Mode',
          p1_v3: '3. Magnetic operation check',
          p1_v4: '4. Fuse check'
        };
        Object.entries(visLabels).forEach(([field, label]) => {
          const checked = Boolean(sec.detectedChecks.p1Visual[field]);
          setFieldValueByName(field, checked);
          if (checked) matched.push({ label: `Visual (หน้า 1): ${label}`, value: '✓ Checked' });
        });
      }

      if (sec.detectedChecks && sec.detectedChecks.p1CapStatus) {
        const st = sec.detectedChecks.p1CapStatus;
        setFieldValueByName('p1_st_pass', Boolean(st.pass));
        setFieldValueByName('p1_st_cond', Boolean(st.cond));
        setFieldValueByName('p1_st_fail', Boolean(st.fail));
        const activeSt = [];
        if (st.pass) activeSt.push('Pass');
        if (st.cond) activeSt.push('Pass With Condition');
        if (st.fail) activeSt.push('Fail');
        if (activeSt.length) {
          matched.push({ label: 'สถานะ Capacitance', value: activeSt.join(', ') });
        }
      }

      let updatedCapStep = false;
      let standaloneExpected = '';
      let maxStepFound = 0;

      lines.forEach(line => {
        const mOnlyStep = line.match(/^([1-9][0-9]?)\.$/);
        if (mOnlyStep) {
          const n = parseInt(mOnlyStep[1], 10);
          if (n > maxStepFound && n <= 30) maxStepFound = n;
        }
      });

      rawLines.forEach((rLine, idx) => {
        const flatLine = cleanThaiSpacing(rLine.replace(/\s*\|\s*/g, ' '));
        const stepMatch = flatLine.match(/^([1-9][0-9]?)\.\s+([0-9.,]+)\s+([0-9.,]+)\s+([0-9.,]+)(.*)$/);
        if (!stepMatch) {
          if (/^[0-9]+\.[0-9]+$/.test(flatLine) && idx > 0) {
            standaloneExpected = flatLine;
          }
          return;
        }

        const stepNum = parseInt(stepMatch[1], 10);
        if (stepNum > maxStepFound) maxStepFound = stepNum;
        const ab = stepMatch[2];
        const bc = stepMatch[3];
        const ca = stepMatch[4];
        const rest = (stepMatch[5] || '').trim();

        while (capRowsData.length < stepNum) {
          const nextIdx = capRowsData.length;
          capRowsData.push(createDefaultCapRow(nextIdx, `${nextIdx + 1}.`));
        }

        const row = capRowsData[stepNum - 1];
        row.step = `${stepNum}.`;
        row.ab = ab;
        row.bc = bc;
        row.ca = ca;

        const expMatch = rest.match(/\b([0-9]+\.[0-9]+)\b/);
        if (expMatch) {
          row.expectedCap = expMatch[1];
          if (!expectedCapValue) expectedCapValue = expMatch[1];
          matched.push({ label: `Expected Step ${stepNum}`, value: expMatch[1] });
        }

        const remText = cleanThaiSpacing(rest.replace(/\b[0-9]+\.[0-9]+\b/g, ''));
        if (remText && !/^(?:Pass|Fail)$/i.test(remText)) {
          row.remark = cleanThaiSpacing(remText);
        }

        updatedCapStep = true;
        matched.push({ label: `Cap Step ${stepNum}`, value: `AB=${ab}, BC=${bc}, CA=${ca}${row.remark ? ` (${row.remark})` : ''}` });
      });

      if (maxStepFound > capRowsData.length) {
        while (capRowsData.length < maxStepFound) {
          const nextIdx = capRowsData.length;
          capRowsData.push(createDefaultCapRow(nextIdx, `${nextIdx + 1}.`));
        }
        updatedCapStep = true;
      }

      if (sec.detectedChecks && sec.detectedChecks.p1CapRows) {
        Object.entries(sec.detectedChecks.p1CapRows).forEach(([stepStr, flags]) => {
          const sIdx = parseInt(stepStr, 10) - 1;
          if (capRowsData[sIdx]) {
            capRowsData[sIdx].mccbPass = Boolean(flags.mccbPass);
            capRowsData[sIdx].mccbFail = Boolean(flags.mccbFail);
            capRowsData[sIdx].magPass = Boolean(flags.magPass);
            capRowsData[sIdx].magFail = Boolean(flags.magFail);
            updatedCapStep = true;
          }
        });
      }

      capRowsData.forEach(r => {
        if (r.remark) r.remark = cleanThaiSpacing(r.remark);
      });

      if (!expectedCapValue && standaloneExpected) {
        expectedCapValue = standaloneExpected;
        matched.push({ label: 'Expected Capacitance', value: expectedCapValue });
      }

      if (updatedCapStep || expectedCapValue) {
        renderCapTable();
      }

      for (let i = 0; i < lines.length; i++) {
        if (/Capacitance\s+of\s+Capacitor\s+Should\s+be/i.test(lines[i])) {
          const block = [lines[i], lines[i + 1] || '', lines[i + 2] || ''].join(' ');
          const nums = block.match(/[0-9]+\.[0-9]+/g);
          if (nums && nums[0] && setFieldValueByName('cap_max_lim', nums[0])) {
            matched.push({ label: 'Max Limit (+10%)', value: nums[0] });
          }
          if (nums && nums[1] && setFieldValueByName('cap_min_lim', nums[1])) {
            matched.push({ label: 'Min Limit (-5%)', value: nums[1] });
          }
          break;
        }
      }

      const p1Com = extractLabelFromLines(lines, [/^3\.?\s*Comments?\s*[:\-]?\s*(.+)$/i], false);
      if (p1Com && setFieldValueByName('p1_comment', p1Com)) {
        matched.push({ label: 'หน้า 1 Comment', value: p1Com });
      }

      parseResponsibilityFromPage(lines, 'p1', 'หน้า 1', matched);
    }

    if (isPage2) {
      if (customerVal && setFieldValueByName('p3_customer', customerVal)) matched.push({ label: 'หน้า 2 Customer', value: customerVal });
      if (locationVal && setFieldValueByName('p3_location', locationVal)) matched.push({ label: 'หน้า 2 Location', value: locationVal });
      if (siteVal && setFieldValueByName('p3_site', siteVal)) matched.push({ label: 'หน้า 2 Site', value: siteVal });
      if (deviceVal && setFieldValueByName('p3_device', deviceVal)) matched.push({ label: 'หน้า 2 Device No.', value: deviceVal });

      if (sec.detectedChecks && sec.detectedChecks.p2Visual) {
        let checkedCount = 0;
        for (let k = 1; k <= 7; k++) {
          const fKey = `p3_chk${k}`;
          const isChk = Boolean(sec.detectedChecks.p2Visual[fKey]);
          setFieldValueByName(fKey, isChk);
          if (isChk) checkedCount++;
        }
        if (checkedCount > 0) {
          matched.push({ label: 'Visual Inspection (หน้า 2)', value: `✓ Checked ${checkedCount}/7 รายการ` });
        }
      }

      const cbPhases = [
        { re: /^A\s*-\s*a\s+([0-9.,]+)\s+([0-9.,]+)\s+([0-9.,]+)(.*)$/i, idx: 1 },
        { re: /^B\s*-\s*b\s+([0-9.,]+)\s+([0-9.,]+)\s+([0-9.,]+)(.*)$/i, idx: 2 },
        { re: /^C\s*-\s*c\s+([0-9.,]+)\s+([0-9.,]+)\s+([0-9.,]+)(.*)$/i, idx: 3 }
      ];
      cbPhases.forEach(p => {
        for (const rLine of rawLines) {
          const flat = cleanThaiSpacing(rLine.replace(/\s*\|\s*/g, ' '));
          const m = flat.match(p.re);
          if (m) {
            setFieldValueByName(`cb_c${p.idx}_a`, m[1]);
            setFieldValueByName(`cb_c${p.idx}_t`, m[2]);
            setFieldValueByName(`cb_c${p.idx}_r`, m[3]);
            if (m[4] && m[4].trim()) setFieldValueByName(`cb_c${p.idx}_rem`, m[4].trim());
            matched.push({ label: `CB Contact #${p.idx}`, value: `${m[3]} μΩ` });
            break;
          }
        }
      });

      const tokens = tokenizePageLines(rawLines);
      const offMeasurements = extractCbOffMeasurements(rawLines);
      offMeasurements.forEach(item => {
        if (item.result) {
          setFieldValueByName(item.fieldVal, item.result.val);
          setFieldValueByName(item.fieldUnit, item.result.unit);
          matched.push({ label: item.label, value: `${item.result.val} ${item.result.unit}` });
        }
      });

      const onSpecs = [
        { re: /^A\s*-\s*G$/i, fieldVal: 'on_v1', fieldUnit: 'on_u1', label: 'CB ON A-G' },
        { re: /^B\s*-\s*G$/i, fieldVal: 'on_v2', fieldUnit: 'on_u2', label: 'CB ON B-G' },
        { re: /^C\s*-\s*G$/i, fieldVal: 'on_v3', fieldUnit: 'on_u3', label: 'CB ON C-G' },
        { re: /^A\s*-\s*B$/i, fieldVal: 'on_v4', fieldUnit: 'on_u4', label: 'CB ON A-B' },
        { re: /^B\s*-\s*C$/i, fieldVal: 'on_v5', fieldUnit: 'on_u5', label: 'CB ON B-C' },
        { re: /^C\s*-\s*A$/i, fieldVal: 'on_v6', fieldUnit: 'on_u6', label: 'CB ON C-A' }
      ];
      onSpecs.forEach(item => {
        const found = findValueAndUnitInTokens(tokens, item.re, false);
        if (found) {
          setFieldValueByName(item.fieldVal, found.val);
          setFieldValueByName(item.fieldUnit, found.unit);
          matched.push({ label: item.label, value: `${found.val} ${found.unit}` });
        }
      });

      const mdbSpecs = [
        { re: /^Phase\s*A\s*to\s*G$/i, fieldVal: 'mdb_r1', fieldUnit: 'mdb_u1', label: 'MDB Phase A to G' },
        { re: /^Phase\s*B\s*to\s*G$/i, fieldVal: 'mdb_r2', fieldUnit: 'mdb_u2', label: 'MDB Phase B to G' },
        { re: /^Phase\s*C\s*to\s*G$/i, fieldVal: 'mdb_r3', fieldUnit: 'mdb_u3', label: 'MDB Phase C to G' },
        { re: /^Phase\s*A\s*to\s*B$/i, fieldVal: 'mdb_r4', fieldUnit: 'mdb_u4', label: 'MDB Phase A to B' },
        { re: /^Phase\s*B\s*to\s*C$/i, fieldVal: 'mdb_r5', fieldUnit: 'mdb_u5', label: 'MDB Phase B to C' },
        { re: /^Phase\s*C\s*to\s*A$/i, fieldVal: 'mdb_r6', fieldUnit: 'mdb_u6', label: 'MDB Phase C to A' }
      ];
      mdbSpecs.forEach(item => {
        const found = findValueAndUnitInTokens(tokens, item.re, true);
        if (found) {
          setFieldValueByName(item.fieldVal, found.val);
          setFieldValueByName(item.fieldUnit, found.unit);
          matched.push({ label: item.label, value: `${found.val} ${found.unit}` });
        }
      });

      const stdVal = extractLabelFromLines(lines, [/^Standard\s*[:\-]?\s*(.+)$/i], false);
      if (stdVal && setFieldValueByName('p3_standard', stdVal)) {
        matched.push({ label: 'Standard', value: stdVal });
      }

      const thaiNoteVal = extractLabelFromLines(lines, [/^หมายเหตุ\s*[:\-]?\s*(.+)$/i], false);
      if (thaiNoteVal && setFieldValueByName('p3_thai_note', thaiNoteVal)) {
        matched.push({ label: 'หมายเหตุ (หน้า 2)', value: thaiNoteVal });
      }

      parseResponsibilityFromPage(lines, 'p3', 'หน้า 2', matched);
    }

    if (isPage3) {
      if (customerVal && setFieldValueByName('p2_customer', customerVal)) matched.push({ label: 'หน้า 3 Customer', value: customerVal });
      if (locationVal && setFieldValueByName('p2_location', locationVal)) matched.push({ label: 'หน้า 3 Location', value: locationVal });
      if (siteVal && setFieldValueByName('p2_site', siteVal)) matched.push({ label: 'หน้า 3 Site', value: siteVal });
      if (deviceVal && setFieldValueByName('p2_device', deviceVal)) matched.push({ label: 'หน้า 3 Device No.', value: deviceVal });

      const cabSpecMappings = [
        { field: 'cab_mfg', label: 'Cable Manufacture', re: /^Manufacture\s*[:\-]?\s*(.+?)(?:\s+Type\b.*)?$/i },
        { field: 'cab_type', label: 'Cable Type', re: /^Type\s*[:\-]?\s*(.+)$/i },
        { field: 'cab_size', label: 'Cable Size', re: /^Cable\s*size\s*[:\-]?\s*(.+?)(?:\s+Cable\s*length\b.*)?$/i },
        { field: 'cab_len', label: 'Cable Length', re: /^Cable\s*length\s*[:\-]?\s*(.+)$/i },
        { field: 'cab_curr', label: 'Rated continue current', re: /^Rated\s*continue\s*current\s*[:\-]?\s*(.+?)(?:\s+Rated\s*voltage\b.*)?$/i },
        { field: 'cab_volt', label: 'Rated voltage', re: /^Rated\s*voltage\s*[:\-]?\s*(.+)$/i }
      ];
      cabSpecMappings.forEach(item => {
        const val = extractLabelFromLines(lines, [item.re], false);
        if (val && setFieldValueByName(item.field, val)) {
          matched.push({ label: item.label, value: val });
        }
      });

      const cabTokens = tokenizePageLines(rawLines);
      const cabRows = [
        { re: /^Phase\s*A\s*to\s*G$/i, vField: 'cab_r1_c2', rField: 'cab_r1_c3', uField: 'cab_u1', label: 'Cable Phase A to G' },
        { re: /^Phase\s*B\s*to\s*G$/i, vField: 'cab_r2_c2', rField: 'cab_r2_c3', uField: 'cab_u2', label: 'Cable Phase B to G' },
        { re: /^Phase\s*C\s*to\s*G$/i, vField: 'cab_r3_c2', rField: 'cab_r3_c3', uField: 'cab_u3', label: 'Cable Phase C to G' }
      ];

      cabRows.forEach(item => {
        const found = findValueAndUnitInTokens(cabTokens, item.re, true);
        if (found) {
          setFieldValueByName(item.vField, '500');
          setFieldValueByName(item.rField, found.val);
          setFieldValueByName(item.uField, found.unit);
          matched.push({ label: item.label, value: `${found.val} ${found.unit}` });
        } else {
          setFieldValueByName(item.vField, '500');
          setFieldValueByName(item.rField, '-');
          setFieldValueByName(item.uField, 'MΩ');
          matched.push({ label: item.label, value: '- MΩ' });
        }
      });

      const commentIdx = lines.findIndex(l => /^6\.?\s*Comment$/i.test(l));
      if (commentIdx !== -1) {
        const commentLines = [];
        for (let k = commentIdx + 1; k < lines.length; k++) {
          if (/^Responsibility\b/i.test(lines[k])) break;
          if (!/ระบุข้อสังเกตหรือข้อเสนอแนะเพิ่มเติม/i.test(lines[k])) {
            commentLines.push(lines[k]);
          }
        }
        const fullComment = commentLines.join('\n').trim();
        if (fullComment && setFieldValueByName('p2_comment_text', fullComment)) {
          matched.push({ label: 'หน้า 3 Comment', value: fullComment });
        }
      }

      parseResponsibilityFromPage(lines, 'p2', 'หน้า 3', matched);
    }
  });

  recalculateCapacitorFormulas(false);
  autoResizeRemarkTextareas();
  saveToStorage();
  return matched;
}

function closePdfModal() {
  const modal = document.getElementById('pdfExtractModal');
  if (modal) modal.style.display = 'none';
}

function confirmPdfImportFromModal() {
  if (pendingPdfApplyPayload) {
    const { rawText, pagesStructured, fileName, numPages } = pendingPdfApplyPayload;
    const matchedItems = parseAndFillFromPdfText(rawText, pagesStructured);
    const status = document.getElementById('saveStatus');
    if (status) status.textContent = `นำเข้า PDF (${fileName}) ครบ ${numPages} หน้าแล้ว`;
    pendingPdfApplyPayload = null;
  }
  closePdfModal();
}

function openPdfModal(fileName, numPages, fullText, matchedItems, pagesStructured = null) {
  const modal = document.getElementById('pdfExtractModal');
  const summary = document.getElementById('pdfExtractSummary');
  const matchedList = document.getElementById('pdfMatchedList');
  const rawTextArea = document.getElementById('pdfRawTextArea');
  if (!modal) return;

  pendingPdfApplyPayload = {
    fileName,
    numPages,
    rawText: fullText,
    pagesStructured: pagesStructured || lastExtractedPdfPages
  };

  if (summary) {
    summary.textContent = `ไฟล์: ${fileName} (${numPages} หน้า) — ดึงข้อมูลและช่องติ๊กถูกลงฟอร์มแล้ว ${matchedItems.length} รายการ (สามารถแก้ไขเพิ่มเติมได้ทุกช่อง)`;
  }
  if (rawTextArea) {
    rawTextArea.value = fullText;
  }
  if (matchedList) {
    if (!matchedItems.length) {
      matchedList.innerHTML = `<div style="color:#64748b;">ไม่พบบรรทัดที่ตรงแพทเทิร์นอัตโนมัติ (ไม่ได้ใส่ข้อมูลแทน) — สามารถดูข้อความด้านขวาแล้วคัดลอกไปวางในช่องที่ต้องการได้เลยครับ</div>`;
    } else {
      matchedList.innerHTML = matchedItems
        .map(m => `<div style="background:#fff; border:1px solid #e2e8f0; border-radius:4px; padding:5px 8px;"><strong>${m.label}:</strong> ${m.value}</div>`)
        .join('');
    }
  }

  modal.style.display = 'flex';
}

async function handlePdfFileSelected(file) {
  if (!file) return;
  const triggerBtn = document.getElementById('btnImportPdfEdit') || document.getElementById('btnOpenPdf');
  const status = document.getElementById('saveStatus');
  const originalText = triggerBtn ? triggerBtn.textContent : '';

  try {
    if (triggerBtn) {
      triggerBtn.disabled = true;
      triggerBtn.textContent = '⏳ กำลังอ่าน PDF...';
    }
    if (status) status.textContent = 'กำลังอ่านข้อมูลและช่องติ๊กถูกจากไฟล์ PDF...';

    const { numPages, fullText, pagesStructured } = await extractDataFromPdfFile(file);
    lastExtractedPdfPages = pagesStructured;
    const matchedItems = parseAndFillFromPdfText(fullText, pagesStructured);

    if (status) status.textContent = `นำเข้า PDF (${file.name}) ครบ ${numPages} หน้าแล้ว`;
    openPdfModal(file.name, numPages, fullText, matchedItems, pagesStructured);
  } catch (err) {
    console.error('PDF import error:', err);
    if (status) status.textContent = 'อ่านไฟล์ PDF ไม่สำเร็จ';
    alert('ไม่สามารถเปิดหรืออ่านไฟล์ PDF ได้: ' + err.message);
  } finally {
    if (triggerBtn) {
      triggerBtn.disabled = false;
      triggerBtn.textContent = originalText || '📥 นำเข้า PDF เพื่อแก้ไข (Import PDF & Edit)';
    }
  }
}

// ================= GOOGLE SHEETS FETCH =================
function extractSpreadsheetId(input) {
  const raw = String(input || '').trim();
  if (!raw) return '';
  const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  if (/^[a-zA-Z0-9-_]{20,}$/.test(raw)) return raw;
  return '';
}

function captureCurrentSheetSetSnapshot() {
  const state = collectReportState();
  sheetSetSnapshots[activeSheetSetKey] = {
    fields: { ...state.fields },
    capRowsData: JSON.parse(JSON.stringify(state.capRowsData || [])),
    expectedCapValue: state.expectedCapValue ?? '',
    trOilMerged: Boolean(state.trOilMerged)
  };
}

function applyTransformerFetchedFields(fieldsObj) {
  if (!fieldsObj || typeof fieldsObj !== 'object') return;
  Object.entries(fieldsObj).forEach(([key, val]) => {
    if (!/^(?:tr|tr1|tr2)_/.test(key)) return;
    const el = document.querySelector(`[data-field="${key}"]`);
    if (!el) return;
    if (el.type === 'checkbox') {
      el.checked = Boolean(val);
    } else if (el.tagName === 'SELECT') {
      setFieldValueByName(key, val);
    } else {
      el.value = sanitizeGoogleSheetText(val);
      syncTransformerMetaFields(key, el.value);
    }
  });
}

async function fetchFromGoogleSheets() {
  if (!SHEETS_WEBAPP_URL) {
    alert('ยังไม่ได้ตั้งค่า SHEETS_WEBAPP_URL ใน script.js ครับ');
    return;
  }

  const urlInput = document.getElementById('sheetUrlInput');
  const setSelect = document.getElementById('sheetSetSelect');
  const sheetUrl = urlInput ? urlInput.value.trim() : '';
  const sheetId = extractSpreadsheetId(sheetUrl);
  const rawSet = setSelect ? setSelect.value : '1';
  const targetSetKey = normalizeSheetSetKey(rawSet);

  if (sheetUrl && !sheetId) {
    alert('รูปแบบลิงก์ Google Sheets ไม่ถูกต้องครับ กรุณาตรวจสอบลิงก์อีกครั้ง');
    return;
  }

  const btn = document.getElementById('btnFetchSheets');
  const status = document.getElementById('saveStatus');
  const originalText = btn ? btn.textContent : '';

  try {
    if (btn) {
      btn.disabled = true;
      btn.textContent = '⏳ กำลังดึงข้อมูล...';
    }
    if (status) status.textContent = 'กำลังดึงจาก Google Sheets...';

    captureCurrentSheetSetSnapshot();

    const params = new URLSearchParams();
    if (sheetId) params.set('sheetId', sheetId);
    params.set('sheetSet', rawSet);

    const endpoint = `${SHEETS_WEBAPP_URL}?${params.toString()}`;

    const res = await fetch(endpoint, { method: 'GET' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);

    const payload = await res.json();
    if (payload.ok === false || payload.error) {
      throw new Error(payload.error || 'การดึงข้อมูลจาก Google Sheets ล้มเหลว');
    }

    const stateToApply = payload.fields || payload.capRowsData || payload.expectedCapValue !== undefined
      ? { ...payload }
      : { fields: { ...payload } };

    if (stateToApply.fields && typeof stateToApply.fields === 'object') {
      const sanitizedFields = {};
      Object.entries(stateToApply.fields).forEach(([k, v]) => {
        if (typeof v === 'boolean') {
          sanitizedFields[k] = v;
        } else {
          sanitizedFields[k] = sanitizePfcFieldValue(k, v);
        }
      });

      ['cb_c1_a', 'cb_c1_t', 'cb_c2_a', 'cb_c2_t', 'cb_c3_a', 'cb_c3_t'].forEach(k => {
        if (!sanitizedFields[k]) {
          delete sanitizedFields[k];
        }
      });

      Object.keys(sanitizedFields).forEach(k => {
        if (/^tr_rem[1-8]$/.test(k) && String(sanitizedFields[k] ?? '').trim() === '') {
          delete sanitizedFields[k];
        }
      });

      stateToApply.fields = sanitizedFields;
    }

    if (Array.isArray(stateToApply.capRowsData)) {
      stateToApply.capRowsData = stateToApply.capRowsData.map((r, idx) => ({
        ...createDefaultCapRow(idx),
        ...r,
        step: sanitizeGoogleSheetText(r.step),
        ab: sanitizeGoogleSheetText(r.ab),
        bc: sanitizeGoogleSheetText(r.bc),
        ca: sanitizeGoogleSheetText(r.ca),
        expectedCap: sanitizeGoogleSheetText(r.expectedCap),
        remark: sanitizeGoogleSheetText(r.remark),
        mccbPass: Boolean(r.mccbPass),
        mccbFail: Boolean(r.mccbFail),
        magPass: Boolean(r.magPass),
        magFail: Boolean(r.magFail)
      }));
    }

    document.querySelectorAll('[data-field]').forEach(el => {
      if (el.type === 'checkbox') {
        el.checked = false;
      } else if (el.tagName === 'SELECT') {
        const fname = el.dataset.field || '';
        el.value = fname.startsWith('tr_earth_') ? 'Ω' : (fname.startsWith('tr_') ? 'GΩ' : 'MΩ');
      } else {
        el.value = '';
      }
    });

    activeSheetSetKey = targetSetKey;
    applyReportState(stateToApply);
    applyTransformerFetchedFields(stateToApply.fields);
    applyDefaultCbContactValues(true);
    applyDefaultCablePointValues(true);
    applyDefaultResponsibilityValues(true);
    applyDefaultTrStaticValues(true, false);
    recalculateTrDerivedValues();
    autoResizeRemarkTextareas();
    captureCurrentSheetSetSnapshot();
    saveToStorage();

    const trSheetLabel = payload.sheetsUsed && payload.sheetsUsed.tr ? ` [TR: ${payload.sheetsUsed.tr}]` : '';
    if (status) status.textContent = `ดึงข้อมูลจาก Google Sheets (ชุด ${targetSetKey})${trSheetLabel} สำเร็จ`;
    alert(`ดึงข้อมูลจาก Google Sheets (ชุดที่ ${targetSetKey})${trSheetLabel} มาเติมเรียบร้อยแล้วครับ`);
  } catch (err) {
    console.error('Fetch Google Sheets error:', err);
    if (status) status.textContent = 'ดึงข้อมูลไม่สำเร็จ';
    alert('ไม่สามารถดึงข้อมูลจาก Google Sheets ได้: ' + err.message);
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = originalText || '📥 ดึงจาก Google Sheets';
    }
  }
}

// ================= EXPORT / IMPORT JSON =================
function buildExportJsonPayload() {
  captureCurrentSheetSetSnapshot();
  const state = collectReportState();
  return {
    schema: JSON_EXPORT_SCHEMA,
    version: JSON_EXPORT_VERSION,
    exportedAt: new Date().toISOString(),
    activeSheetSet: activeSheetSetKey,
    sheetSets: {
      '1': sheetSetSnapshots['1'] || (activeSheetSetKey === '1' ? {
        fields: { ...state.fields },
        capRowsData: JSON.parse(JSON.stringify(state.capRowsData || [])),
        expectedCapValue: state.expectedCapValue ?? '',
        trOilMerged: Boolean(state.trOilMerged)
      } : null),
      '2': sheetSetSnapshots['2'] || (activeSheetSetKey === '2' ? {
        fields: { ...state.fields },
        capRowsData: JSON.parse(JSON.stringify(state.capRowsData || [])),
        expectedCapValue: state.expectedCapValue ?? '',
        trOilMerged: Boolean(state.trOilMerged)
      } : null)
    },
    reportState: state
  };
}

function exportReportJson() {
  try {
    const payload = buildExportJsonPayload();
    const jsonStr = JSON.stringify(payload, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);

    const devNo = String(
      document.querySelector('[data-field="tr_device"]')?.value ||
      document.querySelector('[data-field="p1_device"]')?.value ||
      document.querySelector('[data-field="p3_device"]')?.value ||
      'report'
    ).trim().replace(/[^a-zA-Z0-9_-]+/g, '_');

    const dateStamp = new Date().toISOString().slice(0, 10);
    const a = document.createElement('a');
    a.href = url;
    a.download = `field_inspection_${devNo || 'data'}_${dateStamp}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);

    const status = document.getElementById('saveStatus');
    if (status) status.textContent = 'ส่งออกไฟล์ JSON แล้ว';
  } catch (err) {
    console.error('Export JSON error:', err);
    alert('ไม่สามารถส่งออกไฟล์ JSON ได้: ' + err.message);
  }
}

function validateAndExtractJsonState(parsed) {
  if (!parsed || typeof parsed !== 'object') {
    throw new Error('โครงสร้างไฟล์ JSON ไม่ถูกต้อง');
  }

  if (parsed.schema && parsed.schema !== JSON_EXPORT_SCHEMA) {
    throw new Error(`ไม่รองรับ Schema ของไฟล์ JSON: ${parsed.schema}`);
  }

  if (parsed.version !== undefined && (typeof parsed.version !== 'number' || parsed.version < 1 || parsed.version > JSON_EXPORT_VERSION)) {
    throw new Error(`ไม่รองรับเวอร์ชันของไฟล์ JSON: ${parsed.version}`);
  }

  const candidateState = parsed.reportState && typeof parsed.reportState === 'object'
    ? parsed.reportState
    : parsed;

  const hasValidShape =
    (candidateState.fields && typeof candidateState.fields === 'object') ||
    Array.isArray(candidateState.capRowsData) ||
    (candidateState.headings && typeof candidateState.headings === 'object');

  if (!hasValidShape) {
    throw new Error('ไฟล์ JSON ไม่มีข้อมูลรายงานที่ใช้งานได้');
  }

  return {
    state: candidateState,
    sheetSets: parsed.sheetSets && typeof parsed.sheetSets === 'object' ? parsed.sheetSets : null,
    activeSheetSet: parsed.activeSheetSet ? normalizeSheetSetKey(parsed.activeSheetSet) : null
  };
}

async function handleJsonFileSelected(file) {
  if (!file) return;
  try {
    const text = await file.text();
    const parsed = JSON.parse(text);
    const { state, sheetSets, activeSheetSet } = validateAndExtractJsonState(parsed);

    const confirmed = confirm(`ต้องการนำเข้าข้อมูลจากไฟล์ "${file.name}" และเขียนทับข้อมูลปัจจุบันในฟอร์มหรือไม่?`);
    if (!confirmed) return;

    if (sheetSets) {
      sheetSetSnapshots = {
        '1': sheetSets['1'] || null,
        '2': sheetSets['2'] || null
      };
    }
    if (activeSheetSet) {
      activeSheetSetKey = activeSheetSet;
    }

    applyReportState(state);
    recalculateCapacitorFormulas(false);
    recalculateTrDerivedValues();
    autoResizeRemarkTextareas();
    captureCurrentSheetSetSnapshot();
    saveToStorage();

    const status = document.getElementById('saveStatus');
    if (status) status.textContent = `นำเข้า JSON (${file.name}) สำเร็จ`;
    alert('นำเข้าข้อมูลจากไฟล์ JSON เรียบร้อยแล้วครับ');
  } catch (err) {
    console.error('Import JSON error:', err);
    alert('นำเข้าไฟล์ JSON ไม่สำเร็จ: ' + err.message);
  }
}

// ================= EVENT BINDINGS =================
function bindEvents() {
  document.querySelectorAll('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      const target = btn.dataset.target;

      document.querySelectorAll('.a4-page').forEach(page => {
        const isMatched =
          target === 'all' ||
          page.id === target ||
          (target === 'page-tr' && page.dataset.trGroup === 'true');

        if (isMatched) {
          page.style.display = 'flex';
          page.classList.remove('hide-on-tab');
        } else {
          page.style.display = 'none';
          page.classList.add('hide-on-tab');
        }
      });
      autoResizeRemarkTextareas();
    });
  });

  const controlBar = document.getElementById('controlBar');
  const toggleMenuBtn = document.getElementById('btnToggleControlPanel');
  if (controlBar && toggleMenuBtn) {
    toggleMenuBtn.addEventListener('click', () => {
      const isOpen = controlBar.classList.toggle('menu-open');
      toggleMenuBtn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
      toggleMenuBtn.textContent = isOpen ? '✕ ปิดเมนู' : '☰ เครื่องมือ / เมนู';
    });

    document.querySelectorAll('.tab-btn').forEach(tab => {
      tab.addEventListener('click', () => {
        if (window.innerWidth <= 1023 && controlBar.classList.contains('menu-open')) {
          controlBar.classList.remove('menu-open');
          toggleMenuBtn.setAttribute('aria-expanded', 'false');
          toggleMenuBtn.textContent = '☰ เครื่องมือ / เมนู';
        }
      });
    });
  }

  document.addEventListener('input', (e) => {
    if (e.target.matches('[data-field]')) {
      syncTransformerMetaFields(e.target.dataset.field, e.target.value);
    }
    if (e.target.matches('[data-field="cap_rated"], [data-field="cap_freq"], [data-field="cap_volt"], [data-field="cap_cap"]')) {
      recalculateCapacitorFormulas(false);
    }
    if (e.target.matches('[data-field^="tr_ins_1m_"], [data-field^="tr_ins_10m_"], [data-field^="tr_oil_bd"]')) {
      recalculateTrDerivedValues();
    }
    if (e.target.matches('textarea.remark-auto-textarea, textarea.tr-merged-remark, textarea.tr-oil-merged-textarea')) {
      autoResizeRemarkTextareas();
    }
    if (e.target.matches('input, textarea, select, .editable')) {
      saveToStorage();
    }
  });
  document.addEventListener('change', (e) => {
    if (e.target.matches('[data-field^="tr_ins_u1_"], [data-field^="tr_ins_u10_"]')) {
      recalculateTrDerivedValues();
    }
    if (e.target.matches('input[type="checkbox"], select')) {
      saveToStorage();
    }
  });

  const formulaModal = document.getElementById('formulaEditorModal');
  formulaModal?.addEventListener('click', (e) => {
    if (e.target === formulaModal) closeFormulaModal();
  });
  document.getElementById('formulaModalInput')?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      saveFormulaFromModal();
    } else if (e.key === 'Escape') {
      closeFormulaModal();
    }
  });

  // Export / Import JSON bindings
  document.getElementById('btnExportJson')?.addEventListener('click', exportReportJson);
  const jsonInput = document.getElementById('jsonFileInput');
  document.getElementById('btnImportJson')?.addEventListener('click', () => {
    if (jsonInput) jsonInput.click();
  });
  jsonInput?.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handleJsonFileSelected(file);
    e.target.value = '';
  });

  // PDF Import bindings (รองรับทั้งปุ่ม btnImportPdfEdit / pdfImportFileInput และปุ่มเดิม btnOpenPdf / pdfFileInput)
  const pdfInput = document.getElementById('pdfImportFileInput') || document.getElementById('pdfFileInput');
  const importPdfBtn = document.getElementById('btnImportPdfEdit') || document.getElementById('btnOpenPdf');
  importPdfBtn?.addEventListener('click', () => {
    if (pdfInput) pdfInput.click();
  });
  pdfInput?.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handlePdfFileSelected(file);
    e.target.value = '';
  });

  document.getElementById('btnClosePdfModal')?.addEventListener('click', closePdfModal);
  document.getElementById('btnCancelPdfImport')?.addEventListener('click', closePdfModal);
  document.getElementById('btnConfirmPdfImport')?.addEventListener('click', confirmPdfImportFromModal);
  document.getElementById('btnDonePdfModal')?.addEventListener('click', closePdfModal);
  document.getElementById('btnApplyPdfTextAgain')?.addEventListener('click', () => {
    const rawText = document.getElementById('pdfRawTextArea')?.value || '';
    const matchedItems = parseAndFillFromPdfText(rawText, lastExtractedPdfPages);
    const matchedList = document.getElementById('pdfMatchedList');
    if (matchedList) {
      matchedList.innerHTML = matchedItems.length
        ? matchedItems.map(m => `<div style="background:#fff; border:1px solid #e2e8f0; border-radius:4px; padding:5px 8px;"><strong>${m.label}:</strong> ${m.value}</div>`).join('')
        : `<div style="color:#64748b;">ไม่พบบรรทัดที่ตรงแพทเทิร์นอัตโนมัติ (ไม่ได้ใส่ข้อมูลแทน)</div>`;
    }
  });

  document.getElementById('logoUpload')?.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      applyLogoDataUrl(ev.target.result);
      saveToStorage();
    };
    reader.readAsDataURL(file);
  });

  document.getElementById('diagramUpload')?.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      applyDiagramDataUrl(ev.target.result);
      saveToStorage();
    };
    reader.readAsDataURL(file);
  });

  document.getElementById('earthDiagramUpload')?.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      applyEarthDiagramDataUrl(ev.target.result);
      saveToStorage();
    };
    reader.readAsDataURL(file);
  });

  document.getElementById('btnFetchSheets')?.addEventListener('click', fetchFromGoogleSheets);

  document.getElementById('btnResetSample')?.addEventListener('click', () => {
    if (confirm('ต้องการคืนค่าเริ่มต้นตามแบบฟอร์มหรือไม่?')) {
      try {
        localStorage.removeItem(STORAGE_KEY);
      } catch (err) {
        console.warn('Cannot access localStorage:', err);
      }
      location.reload();
    }
  });

  document.getElementById('btnClearAll')?.addEventListener('click', () => {
    if (confirm('ต้องการล้างข้อมูลที่กรอกทั้งหมดให้เป็นช่องว่างหรือไม่?')) {
      document.querySelectorAll('input.field-input, input.table-input, input.inline-num, textarea').forEach(el => {
        el.value = '';
      });
      document.querySelectorAll('input[type="checkbox"]').forEach(chk => {
        if (chk.id !== 'toggleEditMode') chk.checked = false;
      });
      document.querySelectorAll('select.ins-unit-select').forEach(sel => {
        sel.value = 'MΩ';
      });
      capRowsData = DEFAULT_CAP_ROWS.map((r, idx) => ({
        ...r,
        expectedCap: '',
        expectedFormula: getDefaultStepExpectedFormula(idx)
      }));
      capFormulas = { ...DEFAULT_CAP_FORMULAS };
      expectedCapValue = '';
      trOilMerged = false;
      sheetSetSnapshots = { '1': null, '2': null };
      renderCapTable();
      applyTrOilMergeState(false, false);
      applyDefaultCbContactValues(false);
      applyDefaultCablePointValues(false);
      applyDefaultResponsibilityValues(false);
      applyDefaultTrStaticValues(false, true);
      recalculateCapacitorFormulas(false);
      updateFormulaPreviews();
      autoResizeRemarkTextareas();
      saveToStorage();
    }
  });
}

function applyLogoDataUrl(dataUrl) {
  if (!dataUrl) return;
  document.querySelectorAll('.company-logo').forEach(img => {
    img.src = dataUrl;
    img.style.display = 'block';
  });
  document.querySelectorAll('.default-pea-logo').forEach(el => {
    el.style.display = 'none';
  });
}

function applyDiagramDataUrl(dataUrl) {
  if (!dataUrl) return;
  const img = document.getElementById('customDiagramImg');
  const svg = document.getElementById('defaultCbSvg');
  if (!img || !svg) return;
  img.src = dataUrl;
  img.style.display = 'block';
  svg.style.display = 'none';
}

function applyEarthDiagramDataUrl(dataUrl) {
  if (!dataUrl) return;
  const img = document.getElementById('customEarthDiagramImg');
  const svg = document.getElementById('defaultEarthSvg');
  if (!img || !svg) return;
  img.src = dataUrl;
  img.style.display = 'block';
  svg.style.display = 'none';
}

// ================= STORAGE STATE =================
function collectReportState() {
  const fields = {};
  document.querySelectorAll('[data-field]').forEach(el => {
    const key = el.dataset.field;
    fields[key] = el.type === 'checkbox' ? el.checked : el.value;
  });

  const headings = {};
  document.querySelectorAll('[data-key]').forEach(el => {
    headings[el.dataset.key] = el.innerText;
  });

  const logoImg = document.querySelector('.company-logo');
  const diagImg = document.getElementById('customDiagramImg');
  const earthDiagImg = document.getElementById('customEarthDiagramImg');
  const urlInput = document.getElementById('sheetUrlInput');
  const setSelect = document.getElementById('sheetSetSelect');

  return {
    fields,
    headings,
    capRowsData,
    expectedCapValue,
    capFormulas,
    trOilMerged,
    activeSheetSetKey,
    sheetSetSnapshots,
    sheetUrl: urlInput ? urlInput.value : '',
    sheetSet: setSelect ? setSelect.value : '1',
    logoDataUrl: logoImg && logoImg.style.display !== 'none' ? logoImg.src : '',
    diagramDataUrl: diagImg && diagImg.style.display !== 'none' ? diagImg.src : '',
    earthDiagramDataUrl: earthDiagImg && earthDiagImg.style.display !== 'none' ? earthDiagImg.src : ''
  };
}

function applyReportState(state) {
  if (!state) return;

  const urlInput = document.getElementById('sheetUrlInput');
  if (urlInput && typeof state.sheetUrl === 'string') {
    urlInput.value = state.sheetUrl;
  }

  const setSelect = document.getElementById('sheetSetSelect');
  if (setSelect && typeof state.sheetSet === 'string') {
    setSelect.value = state.sheetSet;
  }

  if (typeof state.activeSheetSetKey === 'string') {
    activeSheetSetKey = normalizeSheetSetKey(state.activeSheetSetKey);
  }

  if (state.sheetSetSnapshots && typeof state.sheetSetSnapshots === 'object') {
    sheetSetSnapshots = {
      '1': state.sheetSetSnapshots['1'] || null,
      '2': state.sheetSetSnapshots['2'] || null
    };
  }

  if (typeof state.trOilMerged === 'boolean') {
    applyTrOilMergeState(state.trOilMerged, false);
  }

  if (state.capFormulas) {
    capFormulas = { ...DEFAULT_CAP_FORMULAS, ...state.capFormulas };
  }

  if (state.capRowsData) {
    capRowsData = state.capRowsData.map((r, idx) => ({
      ...createDefaultCapRow(idx),
      ...r,
      expectedFormula: r.expectedFormula || getDefaultStepExpectedFormula(idx)
    }));
    expectedCapValue = state.expectedCapValue ?? '';
    renderCapTable();
  }

  if (state.fields) {
    Object.entries(state.fields).forEach(([key, val]) => {
      const el = document.querySelector(`[data-field="${key}"]`);
      if (!el) return;
      if (el.type === 'checkbox') {
        el.checked = Boolean(val);
      } else if (el.tagName === 'SELECT') {
        setFieldValueByName(key, val);
      } else {
        el.value = sanitizePfcFieldValue(key, val);
        syncTransformerMetaFields(key, el.value);
      }
    });
  }

  recalculateCapacitorFormulas(false);
  recalculateTrDerivedValues();
  autoResizeRemarkTextareas();

  if (state.headings) {
    Object.entries(state.headings).forEach(([key, text]) => {
      const el = document.querySelector(`[data-key="${key}"]`);
      if (el) el.innerText = text;
    });
  }

  if (state.logoDataUrl) applyLogoDataUrl(state.logoDataUrl);
  if (state.diagramDataUrl) applyDiagramDataUrl(state.diagramDataUrl);
  if (state.earthDiagramDataUrl) applyEarthDiagramDataUrl(state.earthDiagramDataUrl);
}

function saveToStorage() {
  try {
    captureCurrentSheetSetSnapshot();
    const state = collectReportState();
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    const status = document.getElementById('saveStatus');
    if (status) {
      status.textContent = 'บันทึกอัตโนมัติแล้ว';
      clearTimeout(window._saveTimer);
      window._saveTimer = setTimeout(() => {
        status.textContent = 'พร้อมใช้งาน';
      }, 1500);
    }
  } catch (err) {
    console.warn('Storage error:', err);
  }
}

function loadFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return;
    applyReportState(JSON.parse(raw));
  } catch (err) {
    console.warn('Failed to load/parse saved state:', err);
  }
}