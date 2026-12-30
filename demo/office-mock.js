/**
 * Office.js e il foglio della dimostrazione, in memoria: solo ciò che serve agli strumenti elencati in demo.js.
 * Le scritture hanno effetto subito e load() fotografa i valori, quindi sync() non deve fare nulla.
 */
(function () {
  "use strict";
  const lang = new URLSearchParams(location.search).get("lang") ?? navigator.language;
  const it = /^it\b/i.test(lang);
  const locale = it ? "it-IT" : "en-US";
  const format = (digits) => new Intl.NumberFormat(locale, { minimumFractionDigits: digits, maximumFractionDigits: digits || 10, useGrouping: digits > 0 ? "always" : false });
  const money = format(2);
  const plain = format(0);

  const blank = () => ({ v: "", n: "General", fill: null });
  const book = {
    it,
    locale,
    name: it ? "Clienti" : "Customers",
    rows: [],
    sel: { row: 1, col: 0, rows: 1, cols: 1 },
    history: [],
    changed: () => {},
    selected: () => {},
    onSelect: () => {},
    onContent: () => {},
    cell(r, c) {
      while (this.rows.length <= r) this.rows.push([]);
      return (this.rows[r][c] ??= blank());
    },
    peek(r, c) {
      return this.rows[r]?.[c] ?? blank();
    },
    text(x) {
      return typeof x.v === "number" ? (x.n === "General" ? plain : money).format(x.v) : String(x.v);
    },
    /** Area usata, o null se il foglio è vuoto. */
    used() {
      let top = Infinity, left = Infinity, bottom = -1, right = -1;
      this.rows.forEach((row, r) =>
        row.forEach((x, c) => {
          if (x.v === "") return;
          top = Math.min(top, r);
          left = Math.min(left, c);
          bottom = Math.max(bottom, r);
          right = Math.max(right, c);
        }),
      );
      return bottom < 0 ? null : { row: top, col: left, rows: bottom - top + 1, cols: right - left + 1 };
    },
    snapshot() {
      return JSON.stringify(this.rows, (_, x) => x ?? null);
    },
    /** Esegue una modifica che Annulla riporta indietro per intero. */
    async change(work) {
      const before = this.snapshot();
      try {
        return await work();
      } finally {
        if (this.snapshot() !== before) {
          this.history.push(before);
          this.notify(before);
        }
      }
    },
    undo() {
      if (!this.history.length) return;
      this.restore(this.history.pop());
    },
    restore(rows) {
      const before = this.snapshot();
      this.rows = JSON.parse(rows).map((row) => row.map((x) => x ?? blank()));
      this.notify(before);
    },
    notify(before) {
      this.changed(before);
      this.onContent();
    },
    select(row, col, rows = 1, cols = 1) {
      this.sel = { row, col, rows, cols };
      this.selected();
    },
  };
  window.eskDemoBook = book;

  const caps = (words) => Object.fromEntries(words.split(" ").map((w) => [w, w[0].toUpperCase() + w.slice(1)]));
  const nothing = () => {};
  /** Il foglio finisce qui: chi seleziona una colonna intera non deve crearne un milione di righe. */
  const MAX_ROWS = 1048576;

  class Range {
    constructor(row, col, rows, cols) {
      Object.assign(this, { rowIndex: row, columnIndex: col, rowCount: rows, columnCount: cols, cellCount: rows * cols, isNullObject: false });
      const each = (f) => this.each(f);
      this.format = {
        fill: {
          clear: () => each((x) => (x.fill = null)),
          set color(v) {
            each((x) => (x.fill = v));
          },
        },
      };
      this.areas = { items: [this], load: nothing };
    }
    each(f) {
      for (let r = 0; r < this.rowCount; r++) for (let c = 0; c < this.columnCount; c++) f(book.cell(this.rowIndex + r, this.columnIndex + c), r, c);
    }
    load() {
      const read = (f) => Array.from({ length: this.rowCount }, (_, r) => Array.from({ length: this.columnCount }, (_, c) => f(book.peek(this.rowIndex + r, this.columnIndex + c))));
      if (this.rowCount * this.columnCount > 100000) return this;
      this.read = {
        values: read((x) => x.v),
        text: read((x) => book.text(x)),
        numberFormat: read((x) => x.n),
        valueTypes: read((x) => (x.v === "" ? "Empty" : typeof x.v === "number" ? "Double" : typeof x.v === "boolean" ? "Boolean" : "String")),
      };
      return this;
    }
    get values() { return this.read.values; }
    get formulas() { return this.read.values; }
    get text() { return this.read.text; }
    get numberFormat() { return this.read.numberFormat; }
    get valueTypes() { return this.read.valueTypes; }
    set values(m) {
      // Come Excel: un testo che è un numero lo diventa, se la cella non è in formato Testo
      this.each((x, r, c) => {
        const v = m[r][c];
        x.v = typeof v === "string" && x.n !== "@" && /^-?\d+(\.\d+)?$/.test(v) ? Number(v) : v;
      });
    }
    set formulas(m) { this.values = m; }
    set numberFormat(m) { this.each((x, r, c) => (x.n = m[r][c])); }
    get worksheet() { return sheet; }
    getCell(r, c) { return new Range(this.rowIndex + r, this.columnIndex + c, 1, 1); }
    getSurroundingRegion() {
      const filled = (r, c) => r >= 0 && c >= 0 && book.peek(r, c).v !== "";
      let { rowIndex: top, columnIndex: left } = this, bottom = top, right = left;
      const any = (r1, r2, c1, c2) => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (filled(r, c)) return true; return false; };
      for (let grown = true; grown; ) {
        grown = false;
        if (any(top - 1, top - 1, left - 1, right + 1)) { top--; grown = true; }
        if (any(bottom + 1, bottom + 1, left - 1, right + 1)) { bottom++; grown = true; }
        if (any(top - 1, bottom + 1, left - 1, left - 1)) { left--; grown = true; }
        if (any(top - 1, bottom + 1, right + 1, right + 1)) { right++; grown = true; }
      }
      return new Range(top, left, bottom - top + 1, right - left + 1);
    }
    getSpecialCellsOrNullObject() { return this; }
    getEntireRow() { return new Range(this.rowIndex, 0, this.rowCount, 16384); }
    getEntireColumn() { return new Range(0, this.columnIndex, MAX_ROWS, this.columnCount); }
    select() {
      const { rowIndex, columnIndex, rowCount, columnCount } = this;
      book.select(rowIndex, columnIndex, rowCount, columnCount);
    }
    clear(what) {
      this.each((x) => {
        x.v = "";
        if (what !== "Contents") Object.assign(x, blank());
      });
    }
    /** Sposta le celle sotto (o a destra) dell'intervallo, solo per la sua larghezza (o altezza). */
    shift(byRow, insert) {
      const { rowIndex: r0, columnIndex: c0, rowCount: n, columnCount: m } = this;
      if (byRow) {
        const height = book.rows.length;
        const width = Math.min(c0 + m, Math.max(...book.rows.map((x) => x.length)));
        for (let c = c0; c < width; c++) {
          const column = Array.from({ length: Math.max(height, r0) }, (_, r) => book.peek(r, c));
          column.splice(r0, insert ? 0 : n, ...(insert ? Array.from({ length: n }, blank) : []));
          while (column.length < height) column.push(blank());
          column.forEach((x, r) => { book.cell(r, c); book.rows[r][c] = x; });
        }
      } else {
        for (let r = r0; r < Math.min(r0 + n, book.rows.length); r++) {
          for (let c = 0; c < c0 + m; c++) book.cell(r, c);
          book.rows[r].splice(c0, insert ? 0 : m, ...(insert ? Array.from({ length: m }, blank) : []));
        }
      }
    }
    insert(direction) { this.shift(direction === "Down", true); return this; }
    delete(direction) { this.shift(direction === "Up", false); }
  }

  const parse = (a) => {
    const m = /^([A-Z]*)(\d*)$/i.exec(a);
    if (!m || !a) throw new Error(it ? "Indirizzo non valido" : "Invalid address");
    const col = [...m[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
    return { col: m[1] ? col : null, row: m[2] ? m[2] - 1 : null };
  };
  const sheet = {
    name: book.name,
    isNullObject: false,
    load: nothing,
    protection: { protected: false, load: nothing },
    getRangeByIndexes: (r, c, n, m) => new Range(r, c, n, m),
    getRange(address) {
      const [a, b = a] = address.split(":").map(parse);
      const top = Math.min(a.row ?? 0, b.row ?? 0), left = Math.min(a.col ?? 0, b.col ?? 0);
      return new Range(top, left, Math.max(a.row ?? MAX_ROWS - 1, b.row ?? MAX_ROWS - 1) - top + 1, Math.max(a.col ?? 16383, b.col ?? 16383) - left + 1);
    },
    getUsedRangeOrNullObject() {
      const u = book.used();
      return u ? new Range(u.row, u.col, u.rows, u.cols) : { isNullObject: true, load: nothing };
    },
  };
  const context = {
    sync: () => Promise.resolve(),
    application: { cultureInfo: { numberFormat: { load: nothing, numberDecimalSeparator: it ? "," : "." } } },
    workbook: {
      protection: { protected: false, load: nothing },
      getSelectedRange: () => new Range(book.sel.row, book.sel.col, book.sel.rows, book.sel.cols),
      worksheets: {
        getActiveWorksheet: () => sheet,
        getItem: (name) => {
          if (name !== sheet.name) throw new Error(it ? "Foglio non trovato" : "Sheet not found");
          return sheet;
        },
        onChanged: { add: (f) => (book.onContent = () => void f()) },
      },
    },
  };
  window.Excel = {
    run: (a, b) => book.change(() => (b ?? a)(context)),
    ClearApplyTo: caps("all contents"),
    DeleteShiftDirection: caps("left up"),
    InsertShiftDirection: caps("down right"),
    RangeValueType: caps("empty error"),
    SpecialCellType: caps("visible"),
    SheetVisibility: caps("visible hidden veryHidden"),
    HorizontalAlignment: caps("center"),
    VerticalAlignment: caps("center"),
    RangeCopyType: caps("all formats values"),
  };

  const commands = {};
  window.eskDemoCommand = (name) => commands[name]?.({ completed: nothing });
  window.Office = {
    HostType: { Excel: "Excel" },
    EventType: { DocumentSelectionChanged: "selection" },
    context: {
      displayLanguage: locale,
      contentLanguage: locale,
      requirements: { isSetSupported: (name) => name !== "OpenBrowserWindowApi" },
      document: { addHandlerAsync: (_, f) => (book.onSelect = f) },
    },
    addin: { showAsTaskpane: () => Promise.resolve() },
    actions: { associate: (name, f) => (commands[name] = f) },
    onReady: (f) => Promise.resolve({ host: "Excel" }).then(f),
  };

  // Ogni visita ricomincia da capo, senza toccare le opzioni di chi usa ESK Neo dallo stesso indirizzo
  const kept = new Map();
  Object.defineProperty(window, "localStorage", {
    value: { getItem: (k) => kept.get(k) ?? null, setItem: (k, v) => void kept.set(k, String(v)), removeItem: (k) => void kept.delete(k) },
  });
})();
