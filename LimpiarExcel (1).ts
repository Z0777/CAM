/**
 * Office Script: LimpiarExcel  (v3: explicit sheet type guard, sheet name read once per sheet, clear error when the key header is not found)
 * Reads a messy Excel (Summary or VCR plan), cleans every value and returns only what has to be
 * created or updated in SharePoint. Used by the flow PIPE_ImportExcel (action "Run script").
 *
 * - Finds the header row automatically (the row that contains the key header, e.g. "Set Name" / "VCR ID").
 * - Ignores empty rows and empty columns; reads every sheet that has the key header (or only `hoja`).
 * - Matches each Excel header with the SharePoint column by Title or InternalName
 *   (case, spaces, accents and symbols do not matter). Unknown headers go to the log.
 * - Converts by SharePoint type: dates (Excel serial, dd/mm/yyyy, d/m/yy, yyyy-mm-dd, 12-Mar-2026),
 *   numbers (1,234.5 · 1.234,5 · 85%), Yes/No, Choice, Text (max 255), Note.
 * - Excel errors (#VALUE!, #N/A…) and N/A, NA, -, ? become empty with a warning.
 * - Key: trimmed text; a key that looks like a number (410215, "410,215.00") is stored as "410215".
 * - SyncHash: rows whose values did not change since the last load are skipped.
 * - Dates are sent at 12:00 UTC so they never move one day back in Guatemala (UTC-6).
 */

interface Campo { InternalName: string; Title: string; TypeAsString: string; }
interface Existente { Id: number; Clave: string; SyncHash: string; EnExcel: boolean; }
interface Resultado {
  leidas: number; nuevas: number; actualizadas: number; sinCambio: number; advertencias: number; errores: number;
  crearJson: string; actualizarJson: string; noEnExcelJson: string; logJson: string; columnasSinMatch: string;
}
type Valor = string | number | boolean | null | string[];
interface Registro { [campo: string]: Valor; }
interface LogFila { Fila: number; Columna: string; ValorExcel: string; Accion: string; Nivel: string; Hoja: string; }

function main(
  workbook: ExcelScript.Workbook,
  claveExcel: string,          // header of the key column in the Excel: "Set Name" or "VCR ID"
  claveSP: string,             // internal name of the key column in SharePoint: "Key" or "VCRID"
  camposJson: string,          // JSON from SharePoint: fields (InternalName, Title, TypeAsString)
  existentesJson: string,      // JSON from the flow: [{Id, Clave, SyncHash, EnExcel}]
  vaciosBorran: boolean,       // true = an empty Excel cell clears the SharePoint value
  protegidas: string,          // internal names never written by the Excel, separated by ;
  extrasCrearJson: string,     // JSON object added only to new items, e.g. {"Anio":2026,"SiteName":"Salama Station"}
  hoja: string,                // sheet name; empty, "vacio" or "todas" = every sheet that has the key header
  formatoFecha: string         // "DMY" (default) or "MDY" for ambiguous text dates
): Resultado {
  const norm = (s: string) => String(s ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");
  const campos: Campo[] = JSON.parse(camposJson || "[]") as Campo[];
  const existentes: Existente[] = JSON.parse(existentesJson || "[]") as Existente[];
  const extras: Registro = JSON.parse(extrasCrearJson || "{}") as Registro;
  const prot = new Set((protegidas || "").split(";").map(x => x.trim()).filter(x => x.length > 0));
  const NO_ESCRIBIR = new Set(["Id", "ID", "Created", "Modified", "Author", "Editor", "Attachments", "ContentType", "SyncHash", "EnExcel", "FechaSync", "IDOrigen"]);
  const TIPOS_OK = new Set(["Text", "Note", "Number", "Currency", "Integer", "DateTime", "Boolean", "Choice", "MultiChoice"]);
  const tiene = (n: string) => campos.some(c => c.InternalName === n);
  if (!tiene(claveSP)) {
    const parecida = campos.find(c => norm(c.Title) === norm(claveSP) || norm(c.InternalName) === norm(claveSP) || norm(c.Title) === norm(claveExcel));
    throw new Error("claveSP '" + claveSP + "' is not an internal column name of the list." + (parecida ? " Use '" + parecida.InternalName + "' (column '" + parecida.Title + "') in the variable vClaveSP." : " Check the internal name in List settings → column → the URL ends with Field=<internal name>."));
  }
  // fixed values from the flow (Anio, SiteName, Estado) converted to the column type: 2027 → "2027" in a text column
  const extraTipado = (n: string): Valor => {
    const c = campos.find(x => x.InternalName === n);
    const v = extras[n];
    if (!c || v === null || v === undefined || Array.isArray(v)) return v === undefined ? null : v;
    return convertir(v, c.TypeAsString, n).valor;
  };
  const dmy = (formatoFecha || "DMY").toUpperCase() !== "MDY";

  // Summary Excel header → DATASUMMARY1 internal name (used when the SharePoint Title is different). Edit if needed.
  const ALIAS: { [excel: string]: string } = {
    "VCR ID": "VCR",
    "Set Name": "SetName",
    "Field": "Field",
    "Rank": "Rank",
    "Season": "Season",
    "Crop": "Crop",
    "MCT": "MCT",
    "FTS Program": "Program",
    "Trial intent": "TrialIntent",
    "Generation": "Generation",
    "Gen>>Gen": "GenGen",
    "Operation type": "OperationType",
    "Status": "Status",
    "Current cycle length": "CycleLength",
    "Remarks": "Remarks",
    "Required plants": "PlantsRequired",
    "Nursery": "Nursery",
    "Nursery time": "NurseryTime",
    "Greenhouse": "Greenhouse",
    "Transplanted plants": "PlantsTransplanted",
    "PEA Responsible": "PEA",
    "Earliest start date": "EarliestStartDate",
    "Latest start date": "LatestStartDate",
    "Male Sowing Date": "SowingMaleReal",
    "Female Sowing Date": "SowingFemReal",
    "GERM %": "GermPct",
    "Tissue collection Date": "TissuePreReal",
    "Expected transplanting date": "TransplantExp",
    "Real transplanting date": "TransplantReal",
    "DDS": "DDS",
    "Expected pollination start date": "PolStartExp",
    "Real Pollination start date": "PolStartReal",
    "Expected pollination finish date": "PolEndExp",
    "Real Pollination finish date": "PolEndReal",
    "Attemps Poll Stat": "Attempts",
    "Expected First harvest date": "HarvestFirstExp",
    "Real first harvest date": "HarvestFirstReal",
    "Expected Last harvest date": "HarvestLastExp",
    "Real last harvest date": "HarvestLastReal",
    "Cycle lenght": "CycleLengthReal",
    "Expected Composite sampling date": "CompositeSampling",
    "Post Harvesting Start Date": "ProcessingReal",
    "Post Harvesting Finish Date": "PostHarvFinish",
    "Post harvesting time": "PostHarvTime",
    "Final Stand Count - FNSC": "FNSC",
    "Mapped": "Mapped",
    "Real FRUIT COUNT": "FruitCount",
    "FRNUM": "FRNUM",
    "# de Plantas a Cosechar": "PlantsToHarvest",
    "Area Total (Mts2)": "AreaM2",
    "Area Total Has": "AreaHas",
    "Gr. de Semilla": "GrSemilla",
    "Kls Semilla": "KlsSemilla",
    "Source set/Factura": "SourceSet",
    "HARVINS": "HARVINS",
    "Modulo": "Modulo",
    "Linea": "Linea",
    "MAS Tissue Sampling Date": "MASSampling",
    "MAS Shipment date": "MASShipment",
    "MAS Results Available Date": "MASResults",
    "MAS Selection Date": "MASSelection",
    "Hand Off": "HandOff",
    "DDSS": "DDSS",
    "Sowing Date HO": "SowingDateHO",
    "Germcount %": "GermcountPct",
    "Muestreo PIPAA-MAGA/CPE": "PIPAA",
    "Recibo de resultados de Lab. UVG": "ReciboUVG",
    "Envío para analisis ToBRFV a semillas": "EnvioToBRFV",
    "Recibo de resultados ToBRFV de Lab. UVG": "ReciboToBRFV",
    "ToBRFV Result2": "ToBRFVResult2",
    "Inspección plantas madre (FPPO)": "FPPO",
    "Seed reception date": "SPAReal",
    "Successes Poll Stat": "Successes",
    "GPS": "GPS",
    "GERMCOUNT Date": "GermcountDate",
    "Real NURSE FATE": "NurseFate",
    "Ship to": "ShipTo",
    "FNSC": "FNSC",
    "Gr./Kls Semilla": "GrSemilla"
  };
  // field index by normalized Title and InternalName
  const porNombre = new Map<string, Campo>();
  campos.forEach(c => { porNombre.set(norm(c.Title), c); if (!porNombre.has(norm(c.InternalName))) porNombre.set(norm(c.InternalName), c); });
  Object.keys(ALIAS).forEach(t => { const c = campos.find(x => x.InternalName === ALIAS[t]); if (c && !porNombre.has(norm(t))) porNombre.set(norm(t), c); });

  const existe = new Map<string, Existente>();
  existentes.forEach(e => { if (e.Clave !== null && e.Clave !== undefined) existe.set(normClave(String(e.Clave)), e); });

  const log: LogFila[] = [];
  let adv = 0, err = 0;
  const addLog = (l: LogFila) => { if (l.Nivel === "Advertencia") adv++; if (l.Nivel === "Error") err++; if (log.length < 1500) log.push(l); };

  const filas = new Map<string, { reg: Registro; claveTxt: string; fila: number; hoja: string }>();
  const sinMatch = new Set<string>();
  let leidas = 0;

  // explicit type guard: the Office Scripts editor does not narrow (Worksheet | undefined)[] by itself
  const hojaRaw = (hoja || "").trim();
  // "vacio", "todas", "-" ... = read every sheet (the flow field cannot be left empty)
  const hojaTxt = ["", "vacio", "vacío", "empty", "todas", "todos", "all", "*", "-", "none", "ninguna"].indexOf(hojaRaw.toLowerCase()) >= 0 ? "" : hojaRaw;
  const hojas: ExcelScript.Worksheet[] = hojaTxt
    ? [workbook.getWorksheet(hojaTxt)].filter((s): s is ExcelScript.Worksheet => s !== undefined)
    : workbook.getWorksheets();
  if (hojaTxt && hojas.length === 0) throw new Error("Sheet '" + hojaTxt + "' not found. Sheets in the file: " + workbook.getWorksheets().map(w => w.getName()).join(", ") + ". Leave the parameter 'hoja' empty to read every sheet.");
  let hojasConClave = 0;
  const vistos: string[] = [];
  for (const sh of hojas) {
    const nomHoja = sh.getName();   // read once per sheet (every API read is a round trip to Excel)
    const rango = sh.getUsedRange(true);
    if (!rango) continue;
    const v = rango.getValues();
    const fila0 = rango.getRowIndex();
    // header row = first of the first 40 rows that contains the key header
    let hr = -1, kc = -1;
    for (let r = 0; r < Math.min(40, v.length) && hr < 0; r++) {
      for (let c = 0; c < v[r].length; c++) if (norm(String(v[r][c])) === norm(claveExcel)) { hr = r; kc = c; break; }
    }
    if (hr < 0) {
      const primera = v.find(f => f.some(x => String(x ?? "").trim() !== ""));
      vistos.push(nomHoja + ": " + (primera ? primera.filter(x => String(x ?? "").trim() !== "").slice(0, 8).map(x => String(x)).join(" | ") : "(empty)"));
      continue;
    }
    hojasConClave++;
    // column map
    const mapa: { c: number; campo: Campo; titulo: string }[] = [];
    let tituloMapeado = false;
    for (let c = 0; c < v[hr].length; c++) {
      const t = String(v[hr][c] ?? "").trim();
      if (!t || c === kc) continue;
      const campo = porNombre.get(norm(t));
      if (!campo) { sinMatch.add(t); continue; }
      if (prot.has(campo.InternalName) || NO_ESCRIBIR.has(campo.InternalName) || !TIPOS_OK.has(campo.TypeAsString)) continue;
      if (campo.InternalName === "Title") tituloMapeado = true;
      mapa.push({ c, campo, titulo: t });
    }
    const campoClaveTitulo = porNombre.get(norm(claveExcel)); // e.g. "Set Name" → SetName
    for (let r = hr + 1; r < v.length; r++) {
      const fila = v[r];
      if (fila.every(x => x === "" || x === null)) continue; // empty row
      leidas++;
      const nFila = fila0 + r + 1;
      const claveTxt = claveTexto(fila[kc]);
      if (!claveTxt) { addLog({ Fila: nFila, Columna: claveExcel, ValorExcel: "(empty)", Accion: "Row without key → skipped", Nivel: "Error", Hoja: nomHoja }); continue; }
      const reg: Registro = {};
      reg[claveSP] = claveTxt;
      if (campoClaveTitulo && campoClaveTitulo.InternalName !== claveSP && !prot.has(campoClaveTitulo.InternalName)) reg[campoClaveTitulo.InternalName] = claveTxt;
      if (!tituloMapeado && tiene("Title") && claveSP !== "Title") reg["Title"] = claveTxt;
      for (const m of mapa) {
        const crudo = fila[m.c];
        const res = convertir(crudo, m.campo.TypeAsString, m.campo.InternalName);
        if (res.aviso) addLog({ Fila: nFila, Columna: m.titulo, ValorExcel: String(crudo), Accion: res.aviso, Nivel: res.valor === null ? "Advertencia" : "Info", Hoja: nomHoja });
        reg[m.campo.InternalName] = res.valor;
      }
      const k = normClave(claveTxt);
      if (filas.has(k)) addLog({ Fila: nFila, Columna: claveExcel, ValorExcel: claveTxt, Accion: "Duplicate key in the Excel → this row wins (row " + (filas.get(k) as { fila: number }).fila + " ignored)", Nivel: "Advertencia", Hoja: nomHoja });
      filas.set(k, { reg, claveTxt, fila: nFila, hoja: nomHoja });
    }
  }

  if (hojasConClave === 0)
    throw new Error("Key header not found: no sheet has a column called '" + claveExcel + "' in its first 40 rows. Check the parameter claveExcel (it must be 'VCR ID' or 'Set Name') and the Excel headers. First row seen → " + vistos.join(" ‖ "));

  // compare with SharePoint
  const crear: Registro[] = [], actualizar: { Id: number; campos: Registro }[] = [];
  let sinCambio = 0;
  const ahora = new Date().toISOString();
  filas.forEach((f, k) => {
    const hash = firma(f.reg);
    const e = existe.get(k);
    if (e && e.SyncHash === hash && e.EnExcel !== false) { sinCambio++; return; }
    const r: Registro = {};
    Object.keys(f.reg).forEach(n => { if (f.reg[n] !== null || vaciosBorran) r[n] = f.reg[n]; });
    if (tiene("SyncHash")) r["SyncHash"] = hash;
    if (tiene("EnExcel")) r["EnExcel"] = true;
    if (tiene("FechaSync")) r["FechaSync"] = ahora;
    if (e) { actualizar.push({ Id: e.Id, campos: r }); }
    else { Object.keys(extras).forEach(n => { if (tiene(n) && (r[n] === undefined || r[n] === null)) r[n] = extraTipado(n); }); crear.push(r); }
  });
  const noEnExcel: number[] = [];
  if (tiene("EnExcel")) existe.forEach((e, k) => { if (!filas.has(k) && e.EnExcel !== false) noEnExcel.push(e.Id); });
  Object.keys(extras).forEach(n => { if (!tiene(n)) addLog({ Fila: 0, Columna: n, ValorExcel: String(extras[n]), Accion: "Extra value not written: the list has no column with internal name '" + n + "'", Nivel: "Advertencia", Hoja: "" }); });
  sinMatch.forEach(t => addLog({ Fila: 0, Columna: t, ValorExcel: "", Accion: "Excel column without SharePoint column → not loaded", Nivel: "Advertencia", Hoja: "" }));

  return {
    leidas, nuevas: crear.length, actualizadas: actualizar.length, sinCambio, advertencias: adv, errores: err,
    crearJson: JSON.stringify(crear), actualizarJson: JSON.stringify(actualizar), noEnExcelJson: JSON.stringify(noEnExcel),
    logJson: JSON.stringify(log), columnasSinMatch: Array.from(sinMatch).join("; ")
  };

  // ---------------- helpers ----------------
  function claveTexto(x: string | number | boolean): string {
    if (x === null || x === undefined) return "";
    if (typeof x === "number") return Number.isInteger(x) ? String(x) : String(Math.round(x * 1e6) / 1e6);
    let s = String(x).replace(/ /g, " ").replace(/\s+/g, " ").trim();
    if (/^\d{1,3}(,\d{3})+(\.0+)?$/.test(s) || /^\d+\.0+$/.test(s)) s = s.replace(/,/g, "").replace(/\.0+$/, "");
    return s;
  }
  function normClave(s: string): string { return String(s).replace(/\s+/g, " ").trim().toUpperCase(); }
  function vacioOError(s: string): boolean {
    const t = s.trim().toUpperCase();
    return t.startsWith("#") || ["N/A", "NA", "-", "--", "?", "NULL", "NONE", "S/D", "SD"].includes(t);
  }
  function iso(d: Date): string {
    const p = (n: number) => (n < 10 ? "0" : "") + n;
    return d.getUTCFullYear() + "-" + p(d.getUTCMonth() + 1) + "-" + p(d.getUTCDate()) + "T12:00:00Z";
  }
  function fechaValida(y: number, m: number, d: number): Date | null {
    if (y < 100) y += 2000;
    if (y < 1990 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return null;
    const f = new Date(Date.UTC(y, m - 1, d));
    return f.getUTCMonth() === m - 1 ? f : null; // 31/02 → invalid
  }
  function convertir(x: string | number | boolean, tipo: string, nombre: string): { valor: Valor; aviso: string } {
    const vacio = x === null || x === undefined || (typeof x === "string" && x.trim() === "");
    if (vacio) return { valor: null, aviso: "" };
    if (typeof x === "string" && vacioOError(x)) return { valor: null, aviso: "Not a value (" + x.trim() + ") → empty" };
    switch (tipo) {
      case "DateTime": {
        if (typeof x === "number") {
          if (x > 20000 && x < 80000) return { valor: iso(new Date(Math.round((x - 25569) * 86400000))), aviso: "" };
          return { valor: null, aviso: "Number is not a date → empty" };
        }
        const s = String(x).trim();
        let m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
        if (m) { const f = fechaValida(+m[1], +m[2], +m[3]); return f ? { valor: iso(f), aviso: "" } : { valor: null, aviso: "Invalid date → empty" }; }
        m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/);
        if (m) {
          let a = +m[1], b = +m[2]; const y = +m[3];
          let d = dmy ? a : b, mo = dmy ? b : a, aviso = "";
          if (mo > 12 && d <= 12) { const t = d; d = mo; mo = t; aviso = "Read as " + (dmy ? "m/d" : "d/m") + " (month > 12)"; }
          const f = fechaValida(y, mo, d);
          return f ? { valor: iso(f), aviso } : { valor: null, aviso: "Invalid date → empty" };
        }
        const meses = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], mesesEs = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
        m = s.toLowerCase().match(/^(\d{1,2})[\s\-\/.]+([a-z]{3})[a-z]*[\s\-\/.,]+(\d{2,4})$/);
        if (m) { let i = meses.indexOf(m[2]); if (i < 0) i = mesesEs.indexOf(m[2]); const f = i >= 0 ? fechaValida(+m[3], i + 1, +m[1]) : null; return f ? { valor: iso(f), aviso: "" } : { valor: null, aviso: "Invalid date → empty" }; }
        m = s.toLowerCase().match(/^([a-z]{3})[a-z]*[\s\-\/.]+(\d{1,2}),?[\s\-\/.]+(\d{2,4})$/);
        if (m) { let i = meses.indexOf(m[1]); if (i < 0) i = mesesEs.indexOf(m[1]); const f = i >= 0 ? fechaValida(+m[3], i + 1, +m[2]) : null; return f ? { valor: iso(f), aviso: "" } : { valor: null, aviso: "Invalid date → empty" }; }
        return { valor: null, aviso: "Not a date → empty" };
      }
      case "Number": case "Currency": case "Integer": {
        if (typeof x === "number") return { valor: x, aviso: "" };
        if (typeof x === "boolean") return { valor: x ? 1 : 0, aviso: "" };
        let s = String(x).replace(/\s| /g, "");
        const pct = s.endsWith("%"); s = s.replace(/%$/, "");
        if (s.includes(",") && s.includes(".")) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
        else if (/^\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, "");
        else s = s.replace(",", ".");
        const n = Number(s);
        if (isNaN(n)) return { valor: null, aviso: "Not a number → empty" };
        return { valor: pct ? n / 100 : n, aviso: "" };
      }
      case "Boolean": {
        const t = String(x).trim().toLowerCase();
        if (["yes", "si", "sí", "true", "1", "x", "y", "s"].includes(t)) return { valor: true, aviso: "" };
        if (["no", "false", "0", "n"].includes(t)) return { valor: false, aviso: "" };
        return { valor: null, aviso: "Not Yes/No → empty" };
      }
      case "MultiChoice": return { valor: String(x).split(/[;,]/).map(z => z.trim()).filter(z => z.length > 0), aviso: "" };
      case "Choice": {
        let t = String(x).replace(/\s+/g, " ").trim();
        if (nombre === "Status") {
          const syn: { [k: string]: string } = { cancel: "Cancelled", canceled: "Cancelled", cancelado: "Cancelled", complete: "Completed", completado: "Completed", lock: "Locked", "in progress": "In Progress", progress: "In Progress", activo: "Active", nuevo: "New" };
          const r = syn[t.toLowerCase()]; if (r) return { valor: r, aviso: r !== t ? t + " → " + r : "" };
        }
        if (typeof x === "number") t = Number.isInteger(x) ? String(x) : String(x);
        return { valor: t, aviso: "" };
      }
      case "Note": return { valor: String(x).trim(), aviso: "" };
      default: {
        // VCR columns are text: 410215, "410,215.00" and " 410215 " are the same VCR
        if (/vcr/i.test(nombre)) { const c = claveTexto(x); return { valor: c || null, aviso: c !== String(x) && typeof x === "string" && c !== x.trim() ? String(x) + " → " + c : "" }; }
        let t = typeof x === "number" && Number.isInteger(x) ? String(x) : String(x).replace(/\s+/g, " ").trim();
        if (t.length > 255) return { valor: t.substring(0, 255), aviso: "Text longer than 255 → cut" };
        return { valor: t, aviso: "" };
      }
    }
  }
  function firma(r: Registro): string {
    const s = Object.keys(r).sort().map(k => k + "=" + JSON.stringify(r[k])).join("|");
    let h = 0x811c9dc5;
    for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return ("00000000" + h.toString(16)).slice(-8) + "-" + s.length;
  }
}
