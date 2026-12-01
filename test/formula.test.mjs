import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { tokenize, beautify, analyse, FormulaError } from '../js/formula.js';

describe('tokenize', () => {
  it('strips a leading equals and reads functions, refs and strings', () => {
    const t = tokenize('=IF(A2<>"", "Hello, (world)", B2)');
    const types = t.map((x) => x.type + ':' + x.value);
    assert.ok(types[0].startsWith('func:IF') || types[0] === 'func:IF');
    assert.equal(t.filter((x) => x.type === 'func').map((x) => x.value.toUpperCase())[0], 'IF');
    assert.ok(t.some((x) => x.type === 'ref' && x.value.toUpperCase() === 'A2'));
    assert.ok(t.some((x) => x.type === 'string' && x.value === 'Hello, (world)'));
  });

  it('keeps parentheses inside strings from affecting depth', () => {
    const t = tokenize('=LEFT("a(b)", 1)');
    const parens = t.filter((x) => x.value === '(' || x.value === ')');
    assert.equal(parens.length, 2);
  });

  it('reads a quoted sheet name and a range', () => {
    const t = tokenize("=SUM('Sales 2026'!$A$2:$A$10)");
    assert.ok(t.some((x) => x.type === 'sheet'));
    assert.ok(t.some((x) => x.type === 'ref' && x.value.toUpperCase() === '$A$2'));
    assert.ok(t.some((x) => x.type === 'ref' && x.value.toUpperCase() === '$A$10'));
  });

  it('throws on an unclosed string', () => {
    assert.throws(() => tokenize('=IF(A1,"x)'), FormulaError);
  });
});

describe('beautify and analyse', () => {
  const src = '=IFERROR(SUMIFS(D:D,E:E,1,F:F,"Apple")+1,IF(3*A1>10,20,100))';

  it('indents nested functions and keeps a leading =', () => {
    const pretty = beautify(src);
    assert.ok(pretty.startsWith('='));
    assert.ok(pretty.includes('\n'));
    assert.ok(pretty.includes('IFERROR('));
    assert.ok(pretty.includes('SUMIFS('));
    // strings and structure survive a round-trip tokenize
    const again = tokenize(pretty);
    assert.equal(again.filter((x) => x.type === 'func').length, 3);
  });

  it('reports functions, refs and balanced brackets', () => {
    const info = analyse(src);
    assert.equal(info.brackets.ok, true);
    const names = info.functions.map((f) => f.name);
    assert.deepEqual(names, ['IFERROR', 'SUMIFS', 'IF']);
    assert.ok(info.refs.includes('A1'));
    assert.ok(info.summary.includes('IFERROR'));
    assert.ok(info.functions[0].doc.length > 20);
  });

  it('flags unbalanced brackets', () => {
    const info = analyse('=SUM(A1,B1');
    assert.equal(info.brackets.ok, false);
    assert.match(info.brackets.message, /missing/);
  });

  it('explains a formula with no functions', () => {
    const info = analyse('=A1+B1');
    assert.equal(info.functions.length, 0);
    assert.ok(info.summary.includes('no functions'));
    assert.deepEqual(info.refs, ['A1', 'B1']);
  });

  it('rejects a blank input', () => {
    assert.throws(() => analyse('   '), FormulaError);
  });
});
