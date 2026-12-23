// فحص ملفات أجيال بمتصفح المعلم. لازم يضل مطابق لدوال read_ajyal و guess_full و check بملف build.py
(function (root) {
  var KEYS = ['e1', 'e2', 'f'], LABELS = ['التقييم الأول', 'التقييم الثاني', 'النهائي'], PER_PAGE = 25;
  var KINDS = ['علامته كلها أصفار', 'علامة ناقصة (خانة فاضية)', 'مكتوب كلام بدل العلامة (بتنحسب صفر)',
    'علامة أكبر من الحد', 'المجموع بملف أجيال مش مطابق', 'اسم مكرر بنفس الشعبة', 'ملف انحفظ من جديد بالإكسل'];

  function txt(v) {
    return String(v == null ? '' : v).replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).trim();
  }
  function num(v) {
    if (v === '') return null;
    return /^[-+]?(\d+\.?\d*|\.\d+)$/.test(v) ? parseFloat(v) : 0;
  }
  function g(x) { return String(+x.toFixed(2)); }
  function bad(m) { var e = new Error(m); e.user = true; return e; }

  function read(XLSX, bytes, name) {
    var resaved = bytes[0] === 0x50 && bytes[1] === 0x4B;   // xlsx: انحفظ من جديد بالإكسل
    var ws;
    try { var wb = XLSX.read(bytes, { type: 'array' }); ws = wb.Sheets[wb.SheetNames[2]]; } catch (e) { ws = null; }
    if (!ws || !ws['!ref']) throw bad('هذا مش ملف علامات من أجيال.');
    var rg = XLSX.utils.decode_range(ws['!ref']);
    var grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true, range: { s: { r: 0, c: 0 }, e: rg.e } })
      .map(function (r) { return Array.from(r, txt); });

    function before(label) {
      for (var r = 0; r < Math.min(8, grid.length); r++) {
        var v = grid[r].filter(Boolean), i = v.indexOf(label);
        if (i >= 2) return v[i - 2];
      }
      throw bad('هذا مش ملف علامات من أجيال (ما لقينا «' + label + '»).');
    }
    var cls = before('الصف'), sec = before('الشعبة'), subj = before('المادة الدراسية');
    var names = { 'اسم الطالب': 'name', 'الرقم المتسلسل': 'seq', 'تقييم أول': 'e1', 'تقييم ثاني': 'e2', 'نهائي': 'f' };
    var cols = {}, pct = null, first = -1, sem = /S2(?!\d)/.test(name || '') ? 2 : 1;
    for (var r = 0; r < Math.min(20, grid.length); r++) {
      grid[r].forEach(function (v, c) {
        if (names[v]) cols[names[v]] = c;
        if (v.indexOf('نتيجة الفصل') === 0) { cols.total = c; sem = v.slice(0, 22).indexOf('الثاني') >= 0 ? 2 : 1; }
      });
      var filled = grid[r].filter(Boolean);
      if ('f' in cols && filled.length && filled.every(function (v) { return /^\d+(\.\d+)?%?$/.test(v); })) {
        pct = grid[r]; first = r + 1; break;
      }
    }
    if (first < 0 || !('name' in cols) || !('seq' in cols)) throw bad('شكل الجدول بالملف غير معروف.');
    var parts = KEYS.map(function (k) { return k in cols ? parseFloat(pct[cols[k]]) || 0 : 0; });
    var whole = parts[0] + parts[1] + parts[2];
    if (!whole) throw bad('ما قدرنا نقرأ توزيع العلامات بالملف.');
    var students = [];
    grid.slice(first).forEach(function (row) {
      var nm = row[cols.name];
      if (!nm || !/^\d+(\.0)?$/.test(row[cols.seq])) return;
      var raw = KEYS.map(function (k) { return k in cols ? row[cols[k]] : ''; });
      students.push({ name: nm, marks: raw.map(num),
        words: raw.map(function (v) { return v && !/^-?\d+(\.\d+)?$/.test(v) ? v : ''; }),
        total: 'total' in cols ? num(row[cols.total]) : null });
    });
    if (!students.length) throw bad('الملف ما فيه أسماء طلاب.');
    var c = { cls: cls, sec: sec, subj: subj, students: students, resaved: resaved, sem: sem, w: parts.map(function (p) { return p / whole; }) };
    c.full = guessFull(whole, c);
    c.pages = Math.ceil(students.length / PER_PAGE);
    c.group = [subj, cls, sec].join('|');
    c.key = [subj, cls, sec, sem].concat(students.map(function (s) { return s.name; })).join('|');
    return c;
  }

  function guessFull(whole, c) {
    if (Math.round(whole) === 200 || Math.round(whole) === 300) return Math.round(whole);
    var sums = c.students.map(function (s) { return s.marks.reduce(function (a, v) { return a + (v || 0); }, 0); });
    function above(n) { return sums.filter(function (s) { return s > n; }).length; }
    var need = Math.min(2, sums.length);
    if (above(100) < need) return 100;
    var over = c.students.filter(function (s) {
      return s.marks.some(function (v, i) { return v !== null && v > c.w[i] * 200 + 0.001; });
    }).length;
    return above(200) >= need || /العربية|عربي/.test(c.subj) || over >= 2 ? 300 : 200;
  }

  // بترجع [{kind, text}] لشعبة وحدة
  function check(c) {
    var out = [], seen = {};
    if (c.resaved) out.push({ kind: KINDS[6], text: 'تأكد إن العلامات نفسها اللي على أجيال' });
    var used = [0, 1, 2].filter(function (i) { return c.w[i]; });
    c.students.forEach(function (s) {
      function add(k, extra) { out.push({ kind: KINDS[k], text: s.name + (extra ? ': ' + extra : '') }); }
      var have = used.map(function (i) { return s.marks[i]; }).filter(function (v) { return v !== null; });
      if (seen['$' + s.name]) add(5);
      seen['$' + s.name] = 1;
      var empty = used.filter(function (i) { return s.marks[i] === null; });
      if (empty.length) add(1, empty.map(function (i) { return LABELS[i]; }).join(' ، '));
      else if (have.length && !have.some(Boolean)) add(0);
      s.words.forEach(function (v, i) { if (v) add(2, LABELS[i] + ' = «' + v + '»'); });
      used.forEach(function (i) {
        var top = c.w[i] * c.full, v = s.marks[i];
        if (v !== null && (v < -0.001 || v > top + 0.001)) add(3, LABELS[i] + ' = ' + g(v) + ' والحد ' + g(top));
      });
      var sum = have.reduce(function (a, v) { return a + v; }, 0);
      if (s.total !== null && have.length === used.length && Math.abs(sum - s.total) > 0.01)
        add(4, 'بالملف ' + g(s.total) + ' ومجموع العلامات ' + g(sum));
    });
    return out;
  }

  function norm(name) {
    return name.replace(/[\u064b-\u0652\u0640]/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').split(/\s+/).filter(Boolean).join(' ');
  }
  function names(c) {
    var seen = {};
    return c.students.map(function (s) { var n = norm(s.name); seen['$' + n] = (seen['$' + n] || 0) + 1; return { id: n + '#' + seen['$' + n], n: n, name: s.name }; });
  }
  // مثل combine بملف build.py: بيجمع ملف الفصل الثاني مع شعبته. بيرجع {pages, lonely:[{c, name, sem}]}
  function combine(list) {
    var out = list.filter(function (c) { return c.sem === 1; }).map(function (c) { return { a: c }; }), lonely = [], pages = 0;
    list.filter(function (c) { return c.sem === 2; }).forEach(function (b) {
      var mine = {}, best = null, top = 0;
      names(b).forEach(function (x) { mine['$' + x.n] = 1; });
      out.forEach(function (g) {
        if (!g.a || g.b || g.a.group !== b.group) return;
        var u = {}; names(g.a).forEach(function (x) { if (mine['$' + x.n]) u['$' + x.n] = 1; });
        var n = Object.keys(u).length;
        if (n > top) { top = n; best = g; }
      });
      if (best) best.b = b; else out.push({ b: b });
    });
    out.forEach(function (g) {
      var n = (g.a || g.b).students.length;
      if (g.a && g.b) {
        var one = names(g.a), two = names(g.b), ia = {}, ib = {};
        one.forEach(function (x) { ia['$' + x.id] = 1; }); two.forEach(function (x) { ib['$' + x.id] = 1; });
        one.forEach(function (x) { if (!ib['$' + x.id]) lonely.push({ c: g.a, name: x.name, sem: 1 }); });
        two.forEach(function (x) { if (!ia['$' + x.id]) { n++; lonely.push({ c: g.a, name: x.name, sem: 2 }); } });
      }
      pages += Math.ceil(n / PER_PAGE);
    });
    return { pages: pages, lonely: lonely, classes: out.length };
  }

  root.Ajyal = { combine: combine, read: read, check: check, MAX_PAGES: 22 };
  if (typeof module !== 'undefined') module.exports = root.Ajyal;
})(typeof window !== 'undefined' ? window : globalThis);
