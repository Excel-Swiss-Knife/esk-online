/** Pagina della dimostrazione: disegna il foglio, i pulsanti e i dati di partenza. Il riquadro è il programma vero. */
(function () {
  "use strict";
  const book = window.eskDemoBook;
  const $ = (id) => document.getElementById(id);
  /** Strumenti offerti: il registro del programma tiene solo questi. */
  window.eskDemoTools = ["trim", "case", "duplicates", "split"];
  const names = /*NAMES*/ {};

  const T = book.it
    ? {
        steps: ["Scegli uno strumento", "Guarda l’anteprima nel riquadro", "Premi Esegui"],
        undo: "Annulla",
        reset: "Ricomincia",
        note: "Dati inventati, in un foglio di prova: non è Excel. Per dividere i nomi, seleziona una cella di Referente e aggiungi lo spazio come separatore. Se registri una Routine, premi Ricomincia ed eseguila di nuovo.",
        grid: "Foglio di prova",
        head: ["Cliente", "Città", "Referente", "Ordine", "Importo"],
      }
    : {
        steps: ["Pick a tool", "Check the preview in the pane", "Press Run"],
        undo: "Undo",
        reset: "Start over",
        note: "Made-up data in a sample sheet: this is not Excel. To split the names, select a cell under Contact and add the space as delimiter. If you record a Routine, press Start over and run it again.",
        grid: "Sample sheet",
        head: ["Customer", "City", "Contact", "Order", "Amount"],
      };
  const DATA = [
    ["  Arredi Colombo", "milano", "Laura  Conti", "A-1041", 1240],
    ["Ferramenta Riva ", "COMO", "Paolo Riva", "A-1042", 385.5],
    ["Arredi Colombo", "Milano", "Laura Conti", "A-1041", 1240],
    ["Studio  Marini", "torino ", "Elena  Marini", "A-1043", 920],
    ["Pasticceria Alba", "Bergamo", "Marco Villa", "A-1044", 210],
    [" Officina Greco", "MONZA", "Sara Greco", "A-1045", 1780.9],
    ["Studio Marini", "Torino", "Elena Marini", "A-1043", 920],
    ["Libreria  Corti", "lecco", "Anna Corti ", "A-1046", 146],
    ["Vivaio Sereni ", "VARESE", "  Ivo Sereni", "A-1047", 640],
    ["Pasticceria Alba", "Bergamo", "Marco Villa", "A-1044", 210],
  ];
  const START = JSON.stringify([T.head, ...DATA].map((row, r) => row.map((v, c) => ({ v, n: r && c === 4 ? "#,##0.00" : "General", fill: null }))));

  document.documentElement.lang = book.it ? "it" : "en";
  document.title = book.it ? "ESK Neo, prova dal vivo" : "ESK Neo, live demo";
  $("steps").append(...T.steps.map((x) => Object.assign(document.createElement("li"), { textContent: x })));
  $("undo").textContent = T.undo;
  $("reset").textContent = T.reset;
  $("note").textContent = T.note;
  $("grid").setAttribute("aria-label", T.grid);

  // ---- foglio
  const table = $("grid").firstElementChild;
  const letter = (c) => String.fromCharCode(65 + c);
  let editing = null;

  /** Celle diverse da `before`, il foglio di prima: si illuminano. */
  function draw(before) {
    const old = before && JSON.parse(before);
    const used = book.used();
    const rows = Math.max(20, (used ? used.row + used.rows : 0) + 4);
    const cols = Math.max(8, (used ? used.col + used.cols : 0) + 2);
    const th = (text) => Object.assign(document.createElement("th"), { textContent: text });
    const head = document.createElement("thead");
    head.insertRow().append(th(""), ...Array.from({ length: cols }, (_, c) => th(letter(c))));
    const body = document.createElement("tbody");
    for (let r = 0; r < rows; r++) {
      const tr = body.insertRow();
      tr.append(th(r + 1));
      for (let c = 0; c < cols; c++) {
        const x = book.peek(r, c);
        const cell = tr.insertCell();
        cell.textContent = book.text(x);
        cell.classList.toggle("head", r === 0 && x.v !== "");
        cell.classList.toggle("num", typeof x.v === "number");
        cell.classList.toggle("hot", !!old && x.v !== "" && x.v !== (old[r]?.[c]?.v ?? ""));
        if (x.fill) cell.style.backgroundColor = x.fill;
      }
    }
    table.replaceChildren(head, body);
    $("undo").disabled = !book.history.length;
    drawSelection();
  }

  /** Senza rifare la tabella: durante un trascinamento o un doppio clic le celle devono restare le stesse. */
  function drawSelection() {
    const { sel } = book;
    const inRow = (r) => r >= sel.row && r < sel.row + sel.rows;
    const inCol = (c) => c >= sel.col && c < sel.col + sel.cols;
    [...table.tHead.rows[0].cells].forEach((x, i) => x.classList.toggle("in", inCol(i - 1)));
    [...table.tBodies[0].rows].forEach((tr, r) =>
      [...tr.cells].forEach((x, i) => {
        const on = inRow(r) && (i === 0 || inCol(i - 1));
        const one = i > 0 && sel.rows * sel.cols === 1;
        x.classList.toggle("in", on && !one);
        x.classList.toggle("one", on && one);
      }),
    );
    $("address").textContent = letter(sel.col) + (sel.row + 1);
    $("content").textContent = book.text(book.peek(sel.row, sel.col));
  }
  book.changed = draw;
  book.selected = drawSelection;

  const td = (r, c) => table.tBodies[0].rows[r]?.cells[c + 1];
  function place(e) {
    const cell = e.target.closest?.("#grid th, #grid td") ?? null;
    if (!cell) return null;
    const row = cell.parentElement.sectionRowIndex;
    return { row: cell.closest("thead") ? -1 : row, col: cell.cellIndex - 1 };
  }
  function pick(a, b = a) {
    const last = { rows: table.tBodies[0].rows.length, cols: table.tHead.rows[0].cells.length - 1 };
    const top = Math.max(0, Math.min(a.row, b.row)), left = Math.max(0, Math.min(a.col, b.col));
    book.select(
      a.row < 0 ? 0 : top,
      a.col < 0 ? 0 : left,
      a.row < 0 ? 1048576 : Math.max(a.row, b.row) - top + 1,
      a.col < 0 ? last.cols : Math.max(a.col, b.col) - left + 1,
    );
  }

  let start = null;
  $("grid").addEventListener("pointerdown", (e) => {
    if (editing?.contains(e.target)) return;
    commit();
    // Con il dito trascinare serve a scorrere: basta il tocco, gestito da click
    if (e.pointerType === "touch" || e.button) return;
    start = place(e);
    if (start) pick(start);
  });
  $("grid").addEventListener("pointerover", (e) => {
    const p = start && e.buttons & 1 && place(e);
    if (p) pick(start, { row: Math.max(p.row, 0), col: Math.max(p.col, 0) });
  });
  addEventListener("pointerup", () => {
    if (start) book.onSelect();
    start = null;
  });
  $("grid").addEventListener("click", (e) => {
    const p = e.pointerType === "touch" && !editing?.contains(e.target) && place(e);
    if (!p) return;
    pick(p);
    book.onSelect();
  });
  $("grid").addEventListener("dblclick", (e) => {
    const p = place(e);
    if (p && p.row >= 0 && p.col >= 0) edit();
  });

  /** Modifica la cella selezionata; `text` sostituisce il contenuto, come quando si inizia a scrivere. */
  function edit(text) {
    if (editing) return;
    const { row, col } = book.sel;
    pick({ row, col });
    editing = td(row, col);
    if (!editing) return;
    const input = Object.assign(document.createElement("input"), { value: text ?? $("content").textContent });
    input.setAttribute("aria-label", $("address").textContent);
    editing.replaceChildren(input);
    input.focus();
    input.addEventListener("blur", commit);
  }
  function commit() {
    if (!editing) return;
    const text = editing.firstElementChild.value;
    editing = null;
    const { row, col } = book.sel;
    if (text === book.text(book.peek(row, col))) return draw();
    const number = book.it ? /^-?\d+(,\d+)?$/ : /^-?\d+(\.\d+)?$/;
    void book.change(async () => {
      const x = book.cell(row, col);
      x.v = x.n !== "@" && number.test(text) ? Number(text.replace(",", ".")) : text;
    });
  }
  const move = (r, c) => {
    const row = Math.min(Math.max(book.sel.row + r, 0), table.tBodies[0].rows.length - 1);
    const col = Math.min(Math.max(book.sel.col + c, 0), table.tHead.rows[0].cells.length - 2);
    book.select(row, col);
    td(row, col).scrollIntoView({ block: "nearest", inline: "nearest" });
    book.onSelect();
  };
  const ARROWS = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  $("grid").addEventListener("keydown", (e) => {
    if (editing) {
      if (e.key === "Enter") {
        commit();
        $("grid").focus();
        move(1, 0);
      } else if (e.key === "Escape") {
        editing = null;
        draw();
        $("grid").focus();
      } else return;
    } else if (e.ctrlKey || e.metaKey || e.altKey) return;
    else if (ARROWS[e.key]) move(...ARROWS[e.key]);
    else if (e.key === "Enter" || e.key === "F2") edit();
    else if (e.key === "Delete" || e.key === "Backspace") {
      const u = book.used();
      const { sel } = book;
      if (u) void book.change(async () => {
        for (let r = sel.row; r < Math.min(sel.row + sel.rows, u.row + u.rows); r++) for (let c = sel.col; c < sel.col + sel.cols; c++) book.cell(r, c).v = "";
      });
    } else if (e.key.length === 1) edit(e.key);
    else return;
    e.preventDefault();
  });

  const undo = () => {
    editing = null;
    book.undo();
  };
  $("undo").addEventListener("click", undo);
  addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.key.toLowerCase() !== "z" || e.target.matches?.("input:not([type=checkbox], [type=radio])")) return;
    e.preventDefault();
    undo();
  });
  $("reset").addEventListener("click", () => {
    editing = null;
    book.history.length = 0;
    book.sel = { row: 1, col: 0, rows: 1, cols: 1 };
    book.restore(START);
    book.onSelect();
  });

  // ---- pulsanti
  const buttons = [...window.eskDemoTools, "routines"].map((id) => {
    const b = Object.assign(document.createElement("button"), { type: "button", textContent: names[book.it ? "it" : "en"][id] });
    b.addEventListener("click", () => {
      window.eskDemoCommand(`open${id[0].toUpperCase()}${id.slice(1)}`);
      $("root").scrollTop = 0;
    });
    return b;
  });
  $("tools").append(...buttons);
  // Il pulsante dello strumento aperto si riconosce dal titolo del riquadro, che si può cambiare anche da lì
  new MutationObserver(() => {
    const title = $("root").querySelector(".fui-Text")?.textContent;
    for (const b of buttons) b.setAttribute("aria-pressed", String(title === b.textContent));
  }).observe($("root"), { childList: true, subtree: true, characterData: true });

  // Sul telefono la ricerca del riquadro non deve aprire la tastiera da sola
  if (matchMedia("(pointer: coarse)").matches) {
    const focus = HTMLInputElement.prototype.focus;
    HTMLInputElement.prototype.focus = function (...args) {
      if (!$("root").contains(this)) focus.apply(this, args);
    };
  }

  book.restore(START);
  // Si parte da uno strumento, con l'anteprima già piena: il programma la apre appena registra i suoi comandi
  const { associate } = Office.actions;
  Office.actions.associate = (name, f) => {
    associate(name, f);
    if (name === "openTrim") f({ completed() {} });
  };
})();
