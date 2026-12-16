/* Catálogo Distribuidora 22
 * Productos: planilla "LISTA DE PRECIOS MAYORISTA 22" (Google Sheets, compartida con "cualquiera con el enlace").
 *   Se lee con el endpoint /export?format=csv (valores tal cual, incluidos los títulos de rubro;
 *   el endpoint gviz descarta esos títulos porque la columna de códigos es numérica).
 *   La planilla tiene dos bloques lado a lado (columnas B-C-D y G-H-I): código, descripción y precio.
 *   Una fila con solo texto en la columna del código es un título de rubro (Fiambres, Quesos, ...).
 *   El precio mayorista sale de la pestaña "Hoja 1" (gid=0). El minorista, de "Precios minoristas",
 *   con el mismo armado; se empareja por la misma celda y, si no, por código.
 * Negocio: pestaña "Negocio" de la planilla anterior.
 * Si la planilla no responde se usan los archivos locales (productos.csv / negocio.csv).
 */
/* Códigos que German pidió sacar del catálogo (siguen en la planilla). */
const CODIGOS_OCULTOS = new Set(["1549", "59", "1547", "1550", "50"]);
/* Compara códigos ignorando ceros a la izquierda en códigos numéricos ("050" = "50"). */
const normalizarCodigo = (c) => {
  const s = String(c == null ? "" : c).trim();
  return /^\d+$/.test(s) ? s.replace(/^0+(?=\d)/, "") : s;
};
const CODIGOS_OCULTOS_NORM = new Set([...CODIGOS_OCULTOS].map(normalizarCodigo));
const estaOculto = (c) => CODIGOS_OCULTOS.has(String(c == null ? "" : c).trim()) || CODIGOS_OCULTOS_NORM.has(normalizarCodigo(c));
const SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/1EsS-QtIC9zFykkjClvFXfwsnRw1f-X1kCf6krQzsW0w/export?format=csv&gid=0";
const SHEET_MINORISTA_CSV_URL = "https://docs.google.com/spreadsheets/d/1EsS-QtIC9zFykkjClvFXfwsnRw1f-X1kCf6krQzsW0w/export?format=csv&gid=1826029664";
const SHEET_NEGOCIO_CSV_URL = "https://docs.google.com/spreadsheets/d/1OA-szh_6LR38sl342Am9U78bmAGlhyboYBBvQdVMezU/gviz/tq?tqx=out:csv&sheet=Negocio&headers=1";

const REFRESH_MS = 60_000;
const STORAGE_LIST = "catalogoDemo.lista";

const LISTS = {
  minorista: { label: "Minorista", priceKey: "Precio_Minorista" },
  mayorista: { label: "Mayorista", priceKey: "Precio_Mayorista" },
};

const state = {
  products: [],
  negocio: {},
  list: "minorista",
  hasMinorista: false,
  rubroOrder: [],
  query: "",
  marca: "",
  rubro: "",
  categoria: "",
  soloOfertas: false,
  lastLoadedAt: null,
  loadError: "",
  source: "local",
};

/* ---------- CSV ---------- */
function parseCSV(text) {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const rows = [];
  let row = [];
  let cell = "";
  let i = 0;
  let inQuotes = false;
  while (i < text.length) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') {
          cell += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i += 1;
        continue;
      }
      cell += c;
      i += 1;
      continue;
    }
    if (c === '"') {
      inQuotes = true;
      i += 1;
      continue;
    }
    if (c === ",") {
      row.push(cell);
      cell = "";
      i += 1;
      continue;
    }
    if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i += 1;
      row.push(cell);
      if (row.some((v) => String(v).trim() !== "") || rows.length) rows.push(row);
      row = [];
      cell = "";
      i += 1;
      continue;
    }
    cell += c;
    i += 1;
  }
  if (cell !== "" || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows;
}

function csvToObjects(text) {
  const rows = parseCSV(text);
  if (!rows.length) return [];
  const headers = rows[0].map((h) => String(h).trim());
  return rows
    .slice(1)
    .filter((r) => r.some((c) => String(c).trim() !== ""))
    .map((r) => {
      const o = {};
      headers.forEach((h, i) => {
        o[h] = r[i] == null ? "" : String(r[i]).trim();
      });
      return o;
    });
}

function looksLikeHTML(text) {
  const head = text.slice(0, 200).trim().toLowerCase();
  return head.startsWith("<!doctype") || head.startsWith("<html") || head.includes("<body");
}

function withCacheBust(url) {
  const join = url.includes("?") ? "&" : "?";
  return `${url}${join}_=${Date.now()}`;
}

async function fetchCSV(preferred, fallback) {
  const attempts = [];
  if (preferred && preferred.trim()) attempts.push({ url: preferred.trim(), source: "sheet" });
  attempts.push({ url: fallback, source: "local" });
  let lastError = "";
  for (const attempt of attempts) {
    try {
      const res = await fetch(withCacheBust(attempt.url), { cache: "no-store" });
      if (!res.ok) {
        lastError = `No se pudo leer ${attempt.url} (${res.status})`;
        continue;
      }
      const text = await res.text();
      if (!text.trim() || looksLikeHTML(text)) {
        lastError = `La respuesta de ${attempt.url} no es un CSV. Si usás Google Sheets, compartí la planilla para que cualquiera con el enlace pueda verla.`;
        continue;
      }
      return { text, source: attempt.source };
    } catch (err) {
      lastError = `Error de red al leer ${attempt.url}`;
    }
  }
  throw new Error(lastError || "No se pudo cargar el catálogo.");
}

/* ---------- formatting ---------- */
function fold(s) {
  return String(s || "")
    .normalize("NFD")
    .replace(/\p{M}/gu, "")
    .toLowerCase()
    .trim();
}

function parsePrice(raw) {
  if (raw == null || raw === "") return NaN;
  let s = String(raw).trim().replace(/\$/g, "").replace(/\s/g, "");
  if (!s) return NaN;
  if (s.includes(",") && s.includes(".")) {
    if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
    else s = s.replace(/,/g, "");
  } else if (s.includes(",")) {
    s = s.replace(/\./g, "").replace(",", ".");
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : NaN;
}

/* Precios de la planilla: "13,380" = 13380 (coma de miles), "700", "2,439,360", "1.234,50". */
function parseSheetPrice(raw) {
  if (raw == null) return NaN;
  let s = String(raw).trim().replace(/\$/g, "").replace(/\s/g, "");
  if (!s) return NaN;
  if (/^\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, "");           // 13,380 / 2,439,360
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");     // 13.380
  else if (/^\d{1,3}(,\d{3})+\.\d+$/.test(s)) s = s.replace(/,/g, "");  // 13,380.50
  else if (/^\d{1,3}(\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, "").replace(",", "."); // 13.380,50
  else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");            // 12,5
  const n = Number(s);
  return Number.isFinite(n) ? n : NaN;
}

function formatPrice(value) {
  const n = typeof value === "number" ? value : parsePrice(value);
  if (!Number.isFinite(n)) return "—";
  const [int, dec] = n.toFixed(2).split(".");
  const withDots = int.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return `$ ${withDots},${dec}`;
}

function isYes(v) {
  const f = fold(v);
  return f === "si" || f === "sí" || f === "yes" || f === "true" || f === "1";
}

function uniqueSorted(values) {
  const seen = new Map();
  for (const v of values) {
    const t = String(v || "").trim();
    if (!t) continue;
    const k = fold(t);
    if (!seen.has(k)) seen.set(k, t);
  }
  return [...seen.values()].sort((a, b) => a.localeCompare(b, "es-AR"));
}

function timeAgo(date) {
  if (!date) return "";
  const s = Math.max(0, Math.round((Date.now() - date) / 1000));
  if (s < 8) return "Actualizado hace un momento";
  if (s < 60) return `Actualizado hace ${s} s`;
  const m = Math.floor(s / 60);
  if (m === 1) return "Actualizado hace 1 min";
  if (m < 60) return `Actualizado hace ${m} min`;
  const h = Math.floor(m / 60);
  return h === 1 ? "Actualizado hace 1 h" : `Actualizado hace ${h} h`;
}

/* ---------- load ---------- */
/* Lee una pestaña con el armado de la lista de precios: recorre TODAS las filas y columnas.
 *   - producto: código (con algún dígito) + descripción + precio (en la celda siguiente),
 *   - título de rubro: texto suelto con las dos celdas siguientes vacías.
 * El rubro vigente se guarda por columna de código. Se incluyen filas con precio 0 o vacío
 * para poder cruzarlas después con la otra pestaña. */
const CODE_RE = /^(?=.*\d)[A-Za-z0-9._-]{1,14}$/;

function parsePriceList(text) {
  const rows = parseCSV(text);
  const currentRubro = new Map();
  const rubroOrder = [];
  const items = [];
  const addRubro = (name) => {
    if (name && !rubroOrder.includes(name)) rubroOrder.push(name);
  };
  for (let r = 0; r < rows.length; r++) {
    const cells = rows[r].map((c) => String(c == null ? "" : c).trim());
    let j = 0;
    while (j < cells.length) {
      const a = cells[j];
      if (!a) { j += 1; continue; }
      const b = cells[j + 1] || "";
      const c = cells[j + 2] || "";
      if (CODE_RE.test(a) && b) {
        const price = parseSheetPrice(c);
        const rubro = currentRubro.get(j) || "Otros";
        addRubro(rubro);
        items.push({ row: r, col: j, Codigo: a, Producto: b, Precio: price, Rubro: rubro });
        j += 3;
        continue;
      }
      if (!CODE_RE.test(a) && !b && !c && !Number.isFinite(parseSheetPrice(a))) {
        currentRubro.set(j, a);
        addRubro(a);
        j += 3;
        continue;
      }
      j += 1;
    }
  }
  return { items, rubroOrder };
}

/* Cruza mayorista y minorista: primero por la misma celda (misma fila y columna),
 * si no por código + nombre, y al final por código si es único. Un producto se oculta
 * solo si ambos precios están en 0 o vacíos. */
function mergePriceLists(mayorista, minorista) {
  const byPos = new Map();
  const byCode = new Map();
  const byCodeName = new Map();
  for (const it of minorista.items || []) {
    byPos.set(`${it.row}:${it.col}`, it);
    if (!byCode.has(it.Codigo)) byCode.set(it.Codigo, []);
    byCode.get(it.Codigo).push(it);
    byCodeName.set(`${it.Codigo}|${fold(it.Producto)}`, it);
  }
  const products = [];
  const skipped = [];
  const priceOk = (n) => Number.isFinite(n) && n > 0;
  for (const m of mayorista.items || []) {
    if (estaOculto(m.Codigo)) continue;
    let minPrice = NaN;
    const atPos = byPos.get(`${m.row}:${m.col}`);
    if (atPos && atPos.Codigo === m.Codigo) {
      minPrice = atPos.Precio;
    } else {
      const named = byCodeName.get(`${m.Codigo}|${fold(m.Producto)}`);
      if (named) minPrice = named.Precio;
      else {
        const same = (byCode.get(m.Codigo) || []).filter((x) => priceOk(x.Precio));
        if (same.length === 1) minPrice = same[0].Precio;
      }
    }
    const mayOk = priceOk(m.Precio);
    const minOk = priceOk(minPrice);
    if (mayOk || minOk) {
      products.push({
        Codigo: m.Codigo,
        Producto: m.Producto,
        Marca: "",
        Rubro: m.Rubro,
        Categoria: "",
        Precio_Mayorista: mayOk ? m.Precio : NaN,
        Precio_Minorista: minOk ? minPrice : NaN,
        Stock: "Sí",
        Oferta: "No",
        Foto: `fotos/${encodeURIComponent(m.Codigo)}.jpg?v=202612161249`,
      });
    } else {
      skipped.push({ fila: m.row + 1, codigo: m.Codigo, producto: m.Producto });
    }
  }
  return { products, rubroOrder: mayorista.rubroOrder || [], skipped };
}

function parseProductSheet(text) {
  return mergePriceLists(parsePriceList(text), { items: [] });
}

function parseNegocio(text) {
  const rows = parseCSV(text).filter((r) => r.some((c) => String(c).trim() !== ""));
  const negocio = {};
  if (!rows.length) return negocio;
  const header = rows[0].map((c) => String(c).trim());
  const h0 = fold(header[0] || "");
  const h1 = fold(header[1] || "");
  // gviz without headers=1 can merge the header with the first data row:
  // "key nombre","value Catálogo Demo"
  const merged = /^(key|clave)\s+/.test(h0) && !/^(key|clave)$/.test(h0);
  if (merged) {
    const key = header[0].replace(/^(key|clave)\s+/i, "").trim();
    const value = (header[1] || "").replace(/^(value|valor)\s+/i, "").trim();
    if (key) negocio[key] = value;
    for (const r of rows.slice(1)) {
      const k = String(r[0] || "").trim();
      const v = String(r[1] || "").trim();
      if (k) negocio[k] = v;
    }
    return negocio;
  }
  const objects = csvToObjects(text);
  for (const row of objects) {
    const key = (row.key || row.clave || Object.values(row)[0] || "").trim();
    const value = (row.value || row.valor || Object.values(row)[1] || "").trim();
    if (key) negocio[key] = value;
  }
  return negocio;
}

async function loadAll() {
  const status = document.getElementById("status");
  try {
    const [prod, nego, mino] = await Promise.all([
      fetchCSV(SHEET_CSV_URL, "productos.csv"),
      fetchCSV(SHEET_NEGOCIO_CSV_URL, "negocio.csv"),
      fetchCSV(SHEET_MINORISTA_CSV_URL, "precios-minoristas.csv").catch(() => ({ text: "", source: "none" })),
    ]);
    const mayoristaList = parsePriceList(prod.text);
    const minoristaList = mino && mino.text ? parsePriceList(mino.text) : { items: [] };
    const { products, rubroOrder } = mergePriceLists(mayoristaList, minoristaList);
    if (!products.length) throw new Error("La planilla de productos está vacía.");
    const negocio = parseNegocio(nego.text);
    state.products = products;
    state.rubroOrder = rubroOrder;
    state.negocio = negocio;
    state.hasMinorista = products.some((p) => Number.isFinite(p.Precio_Minorista) && p.Precio_Minorista > 0);
    state.lastLoadedAt = Date.now();
    state.loadError = "";
    state.source = prod.source;
    renderNegocio();
    syncListBar();
    fillFilters();
    renderCatalog();
    tickUpdated();
  } catch (err) {
    state.loadError = err.message || "No se pudo cargar el catálogo.";
    if (!state.products.length) {
      status.className = "status error";
      status.textContent = state.loadError;
    } else {
      status.className = "status error";
      status.textContent = "No se pudo actualizar; se muestran los últimos datos.";
    }
    tickUpdated();
  }
}

/* ---------- filters & catalog ---------- */
function fillSelect(id, values, emptyLabel, current) {
  const el = document.getElementById(id);
  const keep = current && values.includes(current) ? current : "";
  el.innerHTML = "";
  const opt0 = document.createElement("option");
  opt0.value = "";
  opt0.textContent = emptyLabel;
  el.appendChild(opt0);
  for (const v of values) {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    el.appendChild(opt);
  }
  el.value = keep;
  return keep;
}

function fillFilters() {
  const marcas = uniqueSorted(state.products.map((p) => p.Marca));
  const presentes = new Set(state.products.map((p) => p.Rubro));
  const rubros = state.rubroOrder.filter((r) => presentes.has(r)); // orden de la planilla
  let categoriasFuente = state.products;
  if (state.rubro) categoriasFuente = categoriasFuente.filter((p) => p.Rubro === state.rubro);
  const categorias = uniqueSorted(categoriasFuente.map((p) => p.Categoria));
  state.marca = fillSelect("filtro-marca", marcas, "Todas", state.marca);
  state.rubro = fillSelect("filtro-rubro", rubros, "Todos", state.rubro);
  state.categoria = fillSelect("filtro-categoria", categorias, "Todas", state.categoria);
  const hideMarca = marcas.length === 0;
  const hideRubro = rubros.length === 0;
  const hideCat = categorias.length === 0;
  document.getElementById("filtro-marca").closest("label").hidden = hideMarca;
  document.getElementById("filtro-rubro").closest("label").hidden = hideRubro;
  document.getElementById("filtro-categoria").closest("label").hidden = hideCat;
  document.querySelector(".filters").classList.toggle("filters-minimal", hideMarca && hideRubro && hideCat);
}

function filteredProducts() {
  const q = fold(state.query);
  return state.products.filter((p) => {
    if (state.marca && p.Marca !== state.marca) return false;
    if (state.rubro && p.Rubro !== state.rubro) return false;
    if (state.categoria && p.Categoria !== state.categoria) return false;
    if (state.soloOfertas && !isYes(p.Oferta)) return false;
    if (q) {
      const hay = fold(`${p.Producto} ${p.Marca} ${p.Codigo} ${p.Rubro} ${p.Categoria}`);
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function groupByCategoria(products) {
  const map = new Map();
  for (const p of products) {
    const key = p.Categoria || "Sin categoría";
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(p);
  }
  const groups = [...map.entries()].map(([name, items]) => ({
    name,
    rubro: uniqueSorted(items.map((i) => i.Rubro)).join(" · "),
    items: items.sort((a, b) => a.Producto.localeCompare(b.Producto, "es-AR")),
  }));
  groups.sort((a, b) => {
    const r = a.rubro.localeCompare(b.rubro, "es-AR");
    return r || a.name.localeCompare(b.name, "es-AR");
  });
  return groups;
}

/* Rubros en el orden de la planilla; dentro de cada rubro se respeta el orden de la planilla. */
function groupByRubro(products) {
  const map = new Map();
  for (const p of products) {
    const key = p.Rubro || "";
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(p);
  }
  const pos = (name) => {
    const i = state.rubroOrder.indexOf(name);
    return i === -1 ? Number.MAX_SAFE_INTEGER : i;
  };
  return [...map.entries()]
    .map(([name, items]) => ({ name, rubro: "", items }))
    .sort((a, b) => pos(a.name) - pos(b.name));
}

function placeholderSVG() {
  return `<svg width="44" height="44" viewBox="0 0 44 44" fill="none" aria-hidden="true">
    <rect x="8" y="12" width="28" height="22" rx="3" stroke="currentColor" stroke-width="1.8"/>
    <path d="M8 28l7.5-7.5 6 6 4-4L36 31" stroke="currentColor" stroke-width="1.8" fill="none"/>
    <circle cx="16.5" cy="18.5" r="2.2" fill="currentColor"/>
  </svg>`;
}

function escapeHTML(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderCatalog() {
  const root = document.getElementById("catalogo");
  const status = document.getElementById("status");
  const items = filteredProducts();
  const total = state.products.length;
  if (!state.loadError) {
    status.className = "status";
    const origen = state.source === "sheet" ? "desde la planilla" : "(datos guardados)";
    status.textContent = items.length === total
      ? `${total} productos ${origen}`
      : `${items.length} de ${total} productos ${origen}`;
  }
  if (!items.length) {
    root.innerHTML = `<div class="empty"><p>No encontramos productos con esos filtros.</p><p>Probá con otra búsqueda o borrá los filtros.</p></div>`;
    return;
  }
  const hasCategorias = items.some((p) => p.Categoria);
  const groups = hasCategorias ? groupByCategoria(items) : groupByRubro(items);
  if (!groups.length || (groups.length === 1 && !groups[0].name)) {
    root.innerHTML = `<div class="grid">${items.map(renderCard).join("")}</div>`;
    return;
  }
  root.innerHTML = groups
    .map((g) => {
      const count = g.items.length === 1 ? "1 producto" : `${g.items.length} productos`;
      return `<section class="group">
        <div class="group-head">
          <div>
            ${g.rubro ? `<p class="group-kicker">${escapeHTML(g.rubro)}</p>` : ""}
            <h2>${escapeHTML(g.name)}</h2>
          </div>
          <span class="group-count">${count}</span>
        </div>
        <div class="grid">
          ${g.items.map(renderCard).join("")}
        </div>
      </section>`;
    })
    .join("");
}

function renderCard(p) {
  const out = !isYes(p.Stock);
  const offer = isYes(p.Oferta);
  const photo = p.Foto
    ? `<img src="${escapeHTML(p.Foto)}" alt="" loading="lazy" onerror="this.replaceWith(this.nextElementSibling || this.parentNode.querySelector('svg'))">` + placeholderSVG()
    : placeholderSVG();
  const badges = [
    offer ? `<span class="badge badge-oferta">Oferta</span>` : "",
    out ? `<span class="badge badge-stock">Sin stock</span>` : "",
  ].join("");
  return `<article class="card${out ? " is-out" : ""}" data-codigo="${escapeHTML(p.Codigo)}">
    <div class="card-photo">${photo}</div>
    <div class="card-body">
      <h3 class="card-name">${escapeHTML(p.Producto)}</h3>
      <p class="card-meta">${escapeHTML([p.Marca, p.Codigo].filter(Boolean).join(" · "))}</p>
      <div class="badges">${badges}</div>
      <p class="card-price">${formatPrice(currentPrice(p))}</p>
    </div>
  </article>`;
}

/* ---------- negocio ---------- */
function waNumber(raw) {
  return String(raw || "").replace(/[^\d]/g, "");
}

function renderNegocio() {
  const n = state.negocio;
  if (n.nombre) {
    document.getElementById("nombre-negocio").textContent = n.nombre;
    document.getElementById("foot-nombre").textContent = n.nombre;
    document.title = n.nombre;
  }
  document.getElementById("foot-direcciones").textContent = n.direcciones || "";
  document.getElementById("foot-horario").textContent = n.horario ? `Horario: ${n.horario}` : "";
  const min = parsePrice(n.pedido_minimo);
  document.getElementById("foot-minimo").textContent = Number.isFinite(min)
    ? `Pedido mínimo para la entrega: ${formatPrice(min)}`
    : n.pedido_minimo
      ? `Pedido mínimo para la entrega: ${n.pedido_minimo}`
      : "";
  document.getElementById("foot-aviso").textContent = n.aviso || "Precios sujetos a cambio sin previo aviso.";
  const waEl = document.getElementById("foot-whatsapp");
  const number = waNumber(n.whatsapp);
  if (number) {
    waEl.innerHTML = `<a class="foot-wa" href="https://wa.me/${number}" target="_blank" rel="noopener noreferrer">Escribinos por WhatsApp</a>`;
  } else {
    waEl.innerHTML = "";
  }
}

function tickUpdated() {
  const el = document.getElementById("actualizado");
  if (!state.lastLoadedAt) {
    el.textContent = state.loadError || "Cargando catálogo…";
    return;
  }
  el.textContent = timeAgo(state.lastLoadedAt);
}

function currentPrice(product) {
  if (state.hasMinorista && state.list === "minorista") {
    const v = product.Precio_Minorista;
    if (Number.isFinite(v) && v > 0) return v;
  }
  return product.Precio_Mayorista;
}

function loadList() {
  try {
    const saved = localStorage.getItem(STORAGE_LIST);
    state.list = saved && LISTS[saved] ? saved : "minorista";
  } catch {
    state.list = "minorista";
  }
}

function saveList() {
  try { localStorage.setItem(STORAGE_LIST, state.list); } catch {}
}

function setList(list) {
  if (!LISTS[list]) return;
  state.list = list;
  saveList();
  syncListBar();
  renderCatalog();
}

function syncListBar() {
  const bar = document.querySelector(".list-bar");
  if (!bar) return;
  bar.hidden = !state.hasMinorista;
  const shown = state.hasMinorista ? state.list : "mayorista";
  document.querySelectorAll(".list-pill").forEach((btn) => {
    btn.setAttribute("aria-checked", String(btn.dataset.list === shown));
  });
}

/* ---------- init ---------- */
function init() {
  loadList();
  try {
    localStorage.removeItem("catalogoDemo.carrito");
    localStorage.removeItem("catalogoDemo.sucursal");
  } catch {}
  syncListBar();

  document.getElementById("q").addEventListener("input", (e) => {
    state.query = e.target.value;
    renderCatalog();
  });
  document.getElementById("filtro-marca").addEventListener("change", (e) => {
    state.marca = e.target.value;
    renderCatalog();
  });
  document.getElementById("filtro-rubro").addEventListener("change", (e) => {
    state.rubro = e.target.value;
    fillFilters();
    renderCatalog();
  });
  document.getElementById("filtro-categoria").addEventListener("change", (e) => {
    state.categoria = e.target.value;
    renderCatalog();
  });
  document.getElementById("solo-ofertas").addEventListener("change", (e) => {
    state.soloOfertas = e.target.checked;
    renderCatalog();
  });
  document.querySelectorAll(".list-pill").forEach((btn) => {
    btn.addEventListener("click", () => setList(btn.dataset.list));
  });

  loadAll();
  setInterval(loadAll, REFRESH_MS);
  setInterval(tickUpdated, 1000);
}

init();
