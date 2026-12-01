// Original Uo Automation Lab formula tokenizer, beautifier and explainer.
// Not derived from GPL Excel Formula Beautifier projects.
// Excel and Google Sheets are trademarks of their owners; this tool is unofficial.

export class FormulaError extends Error {}

const FUNC_DOCS = {
  IF: 'Returns one value if a condition is true, and another if it is false.',
  IFS: 'Checks conditions in order and returns the value for the first one that is true.',
  IFERROR: 'Returns a fallback value when the first argument results in an error.',
  IFNA: 'Returns a fallback value when the first argument results in #N/A.',
  AND: 'Returns TRUE only if every argument is TRUE.',
  OR: 'Returns TRUE if any argument is TRUE.',
  XOR: 'Returns TRUE if an odd number of arguments are TRUE.',
  NOT: 'Reverses a logical value.',
  SUM: 'Adds numbers or values in the given ranges.',
  SUMIF: 'Adds values that meet one condition.',
  SUMIFS: 'Adds values that meet several conditions.',
  AVERAGE: 'Returns the arithmetic mean of the arguments.',
  AVERAGEIF: 'Averages values that meet one condition.',
  AVERAGEIFS: 'Averages values that meet several conditions.',
  COUNT: 'Counts cells that contain numbers.',
  COUNTA: 'Counts cells that are not empty.',
  COUNTBLANK: 'Counts empty cells.',
  COUNTIF: 'Counts cells that meet one condition.',
  COUNTIFS: 'Counts cells that meet several conditions.',
  MIN: 'Returns the smallest number.',
  MAX: 'Returns the largest number.',
  ROUND: 'Rounds a number to a given number of digits.',
  ROUNDUP: 'Rounds a number away from zero.',
  ROUNDDOWN: 'Rounds a number toward zero.',
  INT: 'Rounds a number down to the nearest integer.',
  MOD: 'Returns the remainder after division.',
  ABS: 'Returns the absolute value of a number.',
  VLOOKUP: 'Looks up a value in the first column of a table and returns a value from a later column.',
  HLOOKUP: 'Looks up a value in the first row of a table and returns a value from a later row.',
  XLOOKUP: 'Looks up a value in a range and returns the matching item from another range (Excel 365 / 2021 and current Google Sheets).',
  INDEX: 'Returns a value from a range by row and column number.',
  MATCH: 'Returns the relative position of a lookup value in a range.',
  FILTER: 'Returns only the rows or columns that meet a condition.',
  UNIQUE: 'Returns distinct values from a range.',
  SORT: 'Sorts a range or array.',
  TEXT: 'Converts a number to text with a display format.',
  VALUE: 'Converts a text number into a numeric value.',
  LEFT: 'Returns characters from the start of a text string.',
  RIGHT: 'Returns characters from the end of a text string.',
  MID: 'Returns characters from the middle of a text string.',
  LEN: 'Returns the length of a text string.',
  TRIM: 'Removes extra spaces from text.',
  LOWER: 'Converts text to lowercase.',
  UPPER: 'Converts text to uppercase.',
  PROPER: 'Capitalises the first letter of each word.',
  CONCAT: 'Joins text values.',
  CONCATENATE: 'Joins text values (older name for CONCAT).',
  TEXTJOIN: 'Joins text values with a delimiter.',
  SUBSTITUTE: 'Replaces text with new text.',
  DATE: 'Builds a date from year, month and day.',
  TODAY: 'Returns the current date.',
  NOW: 'Returns the current date and time.',
  YEAR: 'Returns the year of a date.',
  MONTH: 'Returns the month of a date.',
  DAY: 'Returns the day of a date.',
  EOMONTH: 'Returns the last day of a month a given number of months away.',
  NETWORKDAYS: 'Counts working days between two dates.',
  WEEKDAY: 'Returns the day of the week as a number.',
  ISBLANK: 'Returns TRUE if a cell is empty.',
  ISERROR: 'Returns TRUE if the value is any error.',
  ISNA: 'Returns TRUE if the value is #N/A.',
  ISNUMBER: 'Returns TRUE if the value is a number.',
  ISTEXT: 'Returns TRUE if the value is text.',
  ISFORMULA: 'Returns TRUE if the cell contains a formula.',
  INDIRECT: 'Returns a reference given as a text string.',
  OFFSET: 'Returns a reference offset from a starting cell.',
  ROW: 'Returns the row number of a reference.',
  COLUMN: 'Returns the column number of a reference.',
  ROWS: 'Returns the number of rows in a range.',
  COLUMNS: 'Returns the number of columns in a range.',
  CHOOSE: 'Returns an argument by numeric index.',
  SWITCH: 'Compares a value against a list and returns the first match.',
  LET: 'Names intermediate calculations inside a formula.',
  LAMBDA: 'Defines a reusable custom function.',
  ARRAYFORMULA: 'Applies a formula to a range (Google Sheets).',
  QUERY: 'Runs a SQL-like query against a range (Google Sheets).',
  IMPORTRANGE: 'Imports a range from another spreadsheet (Google Sheets).',
  SPARKLINE: 'Draws a mini chart inside a cell (Google Sheets).'
};

const A1 = /\$?[A-Za-z]{1,3}\$?\d+/y;

export function tokenize(input) {
  if (input == null) throw new FormulaError('Paste a formula to begin.');
  let s = String(input).replace(/^\uFEFF/, '').trim();
  if (s.startsWith('=')) s = s.slice(1);
  const tokens = [];
  let i = 0;
  const push = (type, value, raw = value) => tokens.push({ type, value, raw });

  while (i < s.length) {
    const c = s[i];
    if (c === ' ' || c === '\t' || c === '\r' || c === '\n') { i++; continue; }
    if (c === '"') {
      let j = i + 1, out = '';
      while (j < s.length) {
        if (s[j] === '"') {
          if (s[j + 1] === '"') { out += '"'; j += 2; continue; }
          break;
        }
        out += s[j++];
      }
      if (j >= s.length) throw new FormulaError('Unclosed text string (missing ").');
      push('string', out, s.slice(i, j + 1));
      i = j + 1;
      continue;
    }
    if (c === "'") {
      let j = i + 1;
      while (j < s.length && !(s[j] === "'" && s[j + 1] !== "'")) {
        if (s[j] === "'" && s[j + 1] === "'") { j += 2; continue; }
        j++;
      }
      if (j >= s.length) throw new FormulaError("Unclosed sheet name (missing ').");
      const raw = s.slice(i, j + 1);
      i = j + 1;
      if (s[i] === '!') {
        push('sheet', raw, raw);
        push('op', '!', '!');
        i++;
      } else {
        push('name', raw, raw);
      }
      continue;
    }
    if (c === '<') {
      if (s[i + 1] === '>' || s[i + 1] === '=') { push('op', s.slice(i, i + 2)); i += 2; continue; }
      push('op', '<'); i++; continue;
    }
    if (c === '>') {
      if (s[i + 1] === '=') { push('op', '>='); i += 2; continue; }
      push('op', '>'); i++; continue;
    }
    if ('+-*/^&=%,;:{}()'.includes(c)) { push('op', c); i++; continue; }
    if (c === '.' || (c >= '0' && c <= '9')) {
      const m = s.slice(i).match(/^\d*\.?\d+([eE][+-]?\d+)?%?/);
      if (!m) throw new FormulaError(`Unexpected character near "${s.slice(i, i + 8)}".`);
      push('number', m[0]);
      i += m[0].length;
      continue;
    }
    if (c === '$' || /[A-Za-z_]/.test(c) || c === '\\') {
      // Sheet name without quotes, or identifier, or A1
      let j = i;
      if (c === '$') j++;
      while (j < s.length && /[A-Za-z0-9._$\\]/.test(s[j])) j++;
      let ident = s.slice(i, j);
      // A1 cell or start of a range already split later via ':'
      A1.lastIndex = 0;
      const a1 = A1.exec(ident);
      if (a1 && a1[0] === ident) {
        // peek for unquoted sheet! — handled when ident then !
        if (s[j] === '!') {
          push('sheet', ident);
          push('op', '!');
          i = j + 1;
          continue;
        }
        push('ref', ident);
        i = j;
        continue;
      }
      if (s[j] === '!') {
        push('sheet', ident);
        push('op', '!');
        i = j + 1;
        continue;
      }
      // skip spaces before (
      let k = j;
      while (k < s.length && (s[k] === ' ' || s[k] === '\t')) k++;
      if (s[k] === '(') {
        push('func', ident);
        i = j;
        continue;
      }
      push('name', ident);
      i = j;
      continue;
    }
    throw new FormulaError(`Unexpected character "${c}" at position ${i + 1}.`);
  }
  return tokens;
}

export function bracketStatus(tokens) {
  let round = 0, curly = 0;
  for (const t of tokens) {
    if (t.value === '(') round++;
    else if (t.value === ')') round--;
    else if (t.value === '{') curly++;
    else if (t.value === '}') curly--;
    if (round < 0) return { ok: false, message: 'A closing ) appears before its opening (.' };
    if (curly < 0) return { ok: false, message: 'A closing } appears before its opening {.' };
  }
  if (round !== 0) return { ok: false, message: `Brackets are unbalanced: ${round > 0 ? 'missing ' + round + ' closing )' : 'too many closing )'}.` };
  if (curly !== 0) return { ok: false, message: `Array braces are unbalanced.` };
  return { ok: true, message: 'Brackets are balanced.' };
}

export function beautify(input) {
  const tokens = tokenize(input);
  let out = input.trim().startsWith('=') || String(input).trim().startsWith('=') || true;
  const hadEq = String(input).trim().startsWith('=');
  const parts = hadEq ? ['='] : [];
  let depth = 0;
  const indent = () => '\n' + '  '.repeat(depth);
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    const prev = parts.length ? parts[parts.length - 1] : '';
    if (t.type === 'func') {
      if (parts.length && !parts[parts.length - 1].endsWith('\n') && parts.join('') !== '=') {
        /* keep tight */
      }
      parts.push(t.value);
      continue;
    }
    if (t.value === '(') {
      parts.push('(');
      const next = tokens[i + 1];
      if (next && next.value !== ')') {
        depth++;
        parts.push(indent());
      }
      continue;
    }
    if (t.value === ')') {
      const prevTok = tokens[i - 1];
      if (prevTok && prevTok.value !== '(') {
        depth = Math.max(0, depth - 1);
        parts.push(indent());
      }
      parts.push(')');
      continue;
    }
    if (t.value === ',') {
      parts.push(',');
      parts.push(indent());
      continue;
    }
    if (t.value === ';') {
      parts.push(';');
      parts.push(indent());
      continue;
    }
    if (t.type === 'string') {
      parts.push(t.raw);
      continue;
    }
    // space around operators except ! : % { }
    if (t.type === 'op' && !'!:%{}'.includes(t.value) && t.value !== '(' && t.value !== ')') {
      const tight = t.value === '-' && (!prev || /[=\n(,\+\-\*\/\^&<>]$/.test(prev.trim() ? prev : '='));
      if (tight) parts.push('-');
      else parts.push(' ' + t.value + ' ');
      continue;
    }
    parts.push(t.raw || t.value);
  }
  return parts.join('').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n');
}

export function collect(tokens) {
  const functions = [];
  const seenFn = new Set();
  const refs = [];
  const seenRef = new Set();
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.type === 'func') {
      const name = t.value.toUpperCase();
      if (!seenFn.has(name)) {
        seenFn.add(name);
        functions.push({
          name,
          doc: FUNC_DOCS[name] || 'A spreadsheet function. Check Excel or Google Sheets help for the exact arguments.'
        });
      }
    }
    if (t.type === 'ref') {
      let label = t.value.toUpperCase();
      if (tokens[i + 1] && tokens[i + 1].value === ':' && tokens[i + 2] && tokens[i + 2].type === 'ref') {
        label = label + ':' + tokens[i + 2].value.toUpperCase();
      }
      // include preceding sheet!
      if (i >= 2 && tokens[i - 1].value === '!' && tokens[i - 2].type === 'sheet') {
        label = (tokens[i - 2].raw || tokens[i - 2].value) + '!' + label;
      }
      if (!seenRef.has(label)) {
        seenRef.add(label);
        refs.push(label);
      }
    }
  }
  return { functions, refs };
}

export function analyse(input) {
  const raw = String(input ?? '');
  if (!raw.trim()) throw new FormulaError('Paste a formula to begin.');
  const tokens = tokenize(raw);
  const brackets = bracketStatus(tokens);
  const { functions, refs } = collect(tokens);
  const pretty = beautify(raw);
  let summary = '';
  const first = functions[0];
  if (first) {
    summary = `This formula starts with ${first.name}. ${first.doc}`;
  } else if (tokens.length) {
    summary = 'This formula has no functions — it is a reference, a constant, or a simple calculation.';
  }
  return { pretty, tokens, brackets, functions, refs, summary };
}

export const functionDocs = FUNC_DOCS;
