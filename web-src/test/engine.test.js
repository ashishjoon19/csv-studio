const E = require('../src/engine.js');
const assert = require('assert');
const csv = `Name,Department,Salary,City,JoinDate
Alice,Engineering,"₹3,450",London,2020-01-10
Bob,Sales,1200,Paris,2021-03-05
Charlie,Engineering,"$2,100.50",London,2019-06-30
Diana,HR,900,Berlin,2022-11-01
Eve,Sales,,Paris,2023-02-14
Frank,Engineering,5000,Delhi,2018-07-07
Grace,sales,1800,"New York",2021-09-09
`;
const t = E.makeTable(E.parseCsv(csv, ','));
const q = (s, cs) => E.runSql(t, s, cs);
const names = (r, c = 0) => r.rows.map((x) => x[c]);
let pass = 0;
function ok(name, fn) { try { fn(); pass++; } catch (e) { console.log('FAIL', name, '\n   ', e.message); process.exitCode = 1; } }

ok('top3 salary desc', () => assert.deepEqual(names(q('SELECT TOP 3 * FROM employees WHERE Salary > 1000 ORDER BY Salary DESC')), ['Frank', 'Alice', 'Charlie']));
ok('group having', () => { const r = q('SELECT Department, COUNT(*) AS n, AVG(Salary) AS avg_sal FROM t GROUP BY Department HAVING COUNT(*) > 1 ORDER BY n DESC'); assert.deepEqual(r.rows, [['Engineering', '3', '3516.833333'], ['Sales', '3', '1500']]); });
ok('like + parens', () => assert.deepEqual(names(q("SELECT Name, City FROM t WHERE Department LIKE 'eng%' AND (City = 'London' OR Salary BETWEEN 4000 AND 6000)")), ['Alice', 'Charlie', 'Frank']));
ok('distinct', () => assert.deepEqual(names(q('SELECT DISTINCT City FROM t ORDER BY City')), ['Berlin', 'Delhi', 'London', 'New York', 'Paris']));
ok('is null / in', () => assert.deepEqual(names(q("SELECT * FROM t WHERE Salary IS NULL OR Name IN ('Bob','Grace')")), ['Bob', 'Eve', 'Grace']));
ok('alias + orderby hidden', () => { const r = q('SELECT Name AS "Full Name", Salary FROM t WHERE Salary >= 1800 ORDER BY Salary ASC, Name DESC'); assert.deepEqual(r.headers, ['Full Name', 'Salary']); assert.deepEqual(names(r), ['Grace', 'Charlie', 'Alice', 'Frank']); });
ok('upper', () => assert.deepEqual(names(q('SELECT UPPER(Name) FROM t')).slice(0, 2), ['ALICE', 'BOB']));
ok('unknown col', () => assert.throws(() => q('SELECT * FROM t WHERE NOSUCH = 1'), /not found/));
ok('date order', () => assert.deepEqual(names(q("SELECT Name FROM t WHERE JoinDate >= '2021-01-01' ORDER BY JoinDate")), ['Bob', 'Grace', 'Diana', 'Eve']));
ok('stacked statements', () => assert.throws(() => q("SELECT * FROM t WHERE Name = 'x'; DROP TABLE t"), /single/));
ok('delete refused', () => assert.throws(() => q('DELETE FROM t'), /Only SELECT/));
ok('aggs', () => assert.deepEqual(q('SELECT COUNT(*), SUM(Salary), MIN(Salary), MAX(Salary) FROM t').rows[0], ['7', '14450.5', '900', '5000']));
ok('not in / not', () => assert.deepEqual(names(q("SELECT * FROM t WHERE City NOT IN ('Paris','London') AND NOT Department = 'HR'")), ['Frank', 'Grace']));
ok('regexp', () => assert.deepEqual(names(q("SELECT * FROM t WHERE Name REGEXP '^[A-C]'")), ['Alice', 'Bob', 'Charlie']));
ok('limit', () => assert.equal(q('SELECT * FROM t LIMIT 2').rows.length, 2));
ok('limit offset', () => assert.deepEqual(names(q('SELECT Name FROM t LIMIT 2 OFFSET 2')), ['Charlie', 'Diana']));
ok('legacy rule', () => assert.deepEqual(names(q("Salary > 1000 AND Department = 'Sales'")), ['Bob', 'Grace']));
ok('legacy bare values', () => assert.deepEqual(names(q('Salary > 1000 AND Department contains Eng')), ['Alice', 'Charlie', 'Frank']));
ok('legacy + order', () => assert.deepEqual(names(q('Salary > 1000 ORDER BY Salary DESC LIMIT 2')), ['Frank', 'Alice']));
ok('order by agg', () => assert.deepEqual(names(q('SELECT Department FROM t GROUP BY Department ORDER BY COUNT(*) DESC, Department')), ['Engineering', 'Sales', 'HR']));
ok('having sum nonselected', () => assert.deepEqual(names(q('SELECT Department FROM t GROUP BY Department HAVING SUM(Salary) > 3000')), ['Engineering']));
ok('order by position', () => assert.deepEqual(names(q('SELECT Name, Salary FROM t ORDER BY 2 DESC LIMIT 3')), ['Frank', 'Alice', 'Charlie']));
ok('lower in where', () => assert.deepEqual(names(q("select name from t where lower(city) = 'paris'")), ['Bob', 'Eve']));
ok('blank salary last asc', () => assert.equal(names(q('SELECT Name FROM t ORDER BY Salary')).pop(), 'Eve'));
ok('blank salary last desc', () => assert.equal(names(q('SELECT Name FROM t ORDER BY Salary DESC')).pop(), 'Eve'));
ok('ne includes blanks', () => assert.ok(names(q("SELECT * FROM t WHERE Salary != 1200")).includes('Eve')));
ok('case sensitive', () => { assert.equal(q("SELECT * FROM t WHERE Department = 'sales'", true).rows.length, 1); assert.equal(q("SELECT * FROM t WHERE Department = 'sales'", false).rows.length, 3); });
ok('any column', () => assert.deepEqual(names(q("SELECT * FROM t WHERE [*] contains 'diana'")), ['Diana']));
ok('count distinct', () => assert.equal(q('SELECT COUNT(DISTINCT City) FROM t').rows[0][0], '5'));
ok('between dates', () => assert.deepEqual(names(q("SELECT Name FROM t WHERE JoinDate BETWEEN '2019-01-01' AND '2020-12-31' ORDER BY JoinDate")), ['Charlie', 'Alice']));
ok('comments', () => assert.equal(q('SELECT Name -- hi\n FROM t /* x */ LIMIT 1').rows.length, 1));
ok('currency compare', () => assert.deepEqual(names(q('SELECT Name FROM t WHERE Salary > 3000 ORDER BY Name')), ['Alice', 'Frank']));
ok('quoted semicolon ok', () => assert.equal(q("SELECT * FROM t WHERE Name = 'a;b'").rows.length, 0));
ok('quote escape', () => assert.equal(q("SELECT * FROM t WHERE Name = 'O''Brien'").rows.length, 0));
ok('qualified col', () => assert.equal(q('SELECT t.Name FROM t LIMIT 1').rows[0][0], 'Alice'));

// view pipeline & clean
ok('view sort+top', () => { const r = E.applyView(t, { sql: '', fcol: 'Department', fop: 'eq', fv1: 'engineering', sortCol: 'Salary', sortDir: 'desc', top: 2 }); assert.deepEqual(names(r), ['Frank', 'Alice']); assert.equal(r.matched, 3); });
ok('view sql+filter', () => { const r = E.applyView(t, { sql: 'SELECT Name, City FROM t', fcol: 'City', fop: 'eq', fv1: 'Paris' }); assert.deepEqual(names(r), ['Bob', 'Eve']); });
ok('regex filter', () => { const r = E.applyView(t, { fcol: 'Name', fop: 'regex', fv1: '^[DE]' }); assert.deepEqual(names(r), ['Diana', 'Eve']); });

const wrapped = E.makeTable(E.parseCsv('Attendance id,Name\n="05255072",Prateek\n="26096512",Zed\n', ','));
ok('unwrap keeps zeros', () => { const r = E.cleanTable(wrapped, 0, 'unwrap', {}, true); assert.deepEqual(r.rows.map((x) => x[0]), ['05255072', '26096512']); assert.equal(r.changed, 2); });
ok('regex remove', () => { const r = E.cleanTable(wrapped, 0, 'regex', { pattern: '[^0-9]', replacement: '' }, true); assert.equal(r.rows[0][0], '05255072'); });
ok('title', () => { const r = E.cleanTable(wrapped, 1, 'title', {}, true); assert.equal(r.rows[0][1], 'Prateek'); });

// csv parsing
ok('multiline quoted', () => { const r = E.parseCsv('a,b\n"x\ny","he said ""hi"""\n', ','); assert.deepEqual(r[1], ['x\ny', 'he said "hi"']); });
ok('crlf', () => assert.equal(E.parseCsv('a,b\r\n1,2\r\n', ',').length, 2));
ok('delim detect semicolon', () => assert.equal(E.detectDelimiter('a;b;c\n1;2;3\n4;5;6\n'), ';'));
ok('delim detect tab', () => assert.equal(E.detectDelimiter('a\tb\n1\t2\n'), '\t'));
ok('delim detect comma w/ quoted semis', () => assert.equal(E.detectDelimiter('a,b\n"x;y",2\n'), ','));
ok('windows-1252', () => { const buf = new Uint8Array([0x43, 0x61, 0x66, 0xE9, 0x0A]).buffer; assert.ok(E.decodeBuffer(buf).text.startsWith('Café')); });
ok('utf8 bom', () => { const buf = new Uint8Array([0xEF, 0xBB, 0xBF, 0x41, 0x0A]).buffer; assert.equal(E.decodeBuffer(buf).text, 'A\n'); });
ok('ragged rows padded', () => { const tb = E.makeTable(E.parseCsv('a,b,c\n1,2\n1,2,3,4\n', ',')); assert.equal(tb.headers.length, 4); assert.equal(tb.rows[0].length, 4); });
ok('number parse', () => { assert.equal(E.parseNumber('(1,200)'), -1200); assert.equal(E.parseNumber('12,34,567'), 1234567); assert.equal(E.parseNumber('50%'), 0.5); assert.equal(E.parseNumber('abc'), null); assert.equal(E.parseNumber('₹3,450'), 3450); });
ok('date parse', () => { assert.equal(E.parseDate('01-02-2026'), Date.UTC(2026, 1, 1)); assert.equal(E.parseDate('2026-02-30'), null); });
console.log('passed', pass);
