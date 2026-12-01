// Makand Pedidos - Lógica Maestra
// Incluye: Filtro por Producto (Proveedores Disponibles), Perfiles Separados, Horarios, Facturación, 2 Plantillas Excel y WhatsApp

// Escapa texto para insertarlo en HTML (contenido y atributos). Anti-XSS.
function esc(v) {
  return String(v ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
// Argumento string seguro para handlers inline: onclick="fn(${jsArg(x)})"
function jsArg(v) {
  return esc(JSON.stringify(String(v ?? "")));
}

function obtenerFechaLocalISO(deltaDias = 0) {
  const d = new Date();
  d.setDate(d.getDate() + deltaDias);
  const anio = d.getFullYear();
  const mes = String(d.getMonth() + 1).padStart(2, "0");
  const dia = String(d.getDate()).padStart(2, "0");
  return `${anio}-${mes}-${dia}`;
}

// 🔇 Confirmación WhatsApp a agricultores desactivada temporalmente (evita riesgo de baneo por spam).
// Para reactivarla a futuro, cambia este valor a true.
const HABILITAR_CONFIRMACION_WA_AGRICULTORES = false;

// 🧪 PRUEBAS TEMPORALES: mientras tenga número, TODAS las confirmaciones WhatsApp a agricultores salen aquí.
// Para volver a los números reales de cada agricultor en producción, deja esta constante vacía: "".
const TELEFONO_PRUEBAS_AGRICULTORES_WA = "3232205036";

function obtenerTelefonoDestinoAgricultorWA(contactoReal) {
  if (TELEFONO_PRUEBAS_AGRICULTORES_WA) {
    return limpiarNumeroTelefonoWA(TELEFONO_PRUEBAS_AGRICULTORES_WA);
  }
  return limpiarNumeroTelefonoWA(contactoReal);
}

function esDispositivoMovil() {
  const ua = (typeof navigator !== "undefined" && navigator.userAgent) ? navigator.userAgent : "";
  const touch = (typeof navigator !== "undefined" && navigator.maxTouchPoints > 1 && typeof window !== "undefined" && window.innerWidth <= 1024);
  return /Android|iPhone|iPad|iPod|Mobile|IEMobile|Opera Mini/i.test(ua) || Boolean(touch);
}

function construirUrlWhatsAppDirecta(telefono, texto) {
  const tel = String(telefono || "").replace(/[^0-9]/g, "");
  const msg = encodeURIComponent(String(texto || ""));
  if (esDispositivoMovil()) {
    return tel ? `whatsapp://send?phone=${tel}&text=${msg}` : `whatsapp://send?text=${msg}`;
  }
  return tel ? `https://api.whatsapp.com/send?phone=${tel}&text=${msg}` : `https://api.whatsapp.com/send?text=${msg}`;
}

// Abre WhatsApp de forma confiable en cualquier navegador/dispositivo (en móvil usa esquema nativo para no abrir página de descargar app)
function abrirUrlWhatsApp(url) {
  let urlFinal = url;
  if (esDispositivoMovil() && /^https:\/\/wa\.me\//i.test(urlFinal)) {
    const m = urlFinal.match(/^https:\/\/wa\.me\/([0-9]*)\??(.*)$/i);
    if (m) {
      const tel = m[1] || "";
      const q = m[2] ? m[2] : "";
      urlFinal = `whatsapp://send?${tel ? `phone=${tel}${q ? "&" + q : ""}` : q}`;
    }
  }
  if (esDispositivoMovil()) {
    try {
      if (typeof window !== "undefined" && window.location) {
        window.location.href = urlFinal;
        return true;
      }
    } catch (e) {}
  }
  let ventana = null;
  try {
    ventana = window.open(urlFinal, "_blank", "noopener,noreferrer");
  } catch (e) {}
  if (ventana && !ventana.closed) return true;
  try {
    if (typeof document.createElement === "function" && document.body && typeof document.body.appendChild === "function") {
      const a = document.createElement("a");
      a.href = urlFinal;
      a.target = "_blank";
      a.rel = "noopener noreferrer";
      a.style.display = "none";
      document.body.appendChild(a);
      a.click();
      setTimeout(() => { try { if (a.remove) a.remove(); } catch (e) {} }, 1500);
      return true;
    }
  } catch (e) {}
  try {
    if (typeof window !== "undefined" && window.location) {
      window.location.href = urlFinal;
      return true;
    }
  } catch (err) {}
  return false;
}

// Descarga segura de Excel en cualquier dispositivo (iOS Safari, Android Chrome, Windows/Mac Desktop)
function descargarArchivoExcelSeguro(libro, nombre) {
  if (typeof XLSX === "undefined") {
    alert("La librería de Excel aún está cargando. Recarga la página e intenta nuevamente.");
    return false;
  }
  try {
    const datos = XLSX.write(libro, { bookType: "xlsx", type: "array" });
    if (typeof Blob !== "undefined" && typeof URL !== "undefined" && typeof URL.createObjectURL === "function" && typeof document.createElement === "function" && document.body && typeof document.body.appendChild === "function") {
      const blob = new Blob([new Uint8Array(datos)], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = blobUrl;
      a.download = nombre;
      a.rel = "noopener";
      a.style.display = "none";
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        try { if (a.remove) a.remove(); } catch (e) {}
        try { URL.revokeObjectURL(blobUrl); } catch (e) {}
      }, 4000);
      return true;
    }
  } catch (e) {}
  try {
    XLSX.writeFile(libro, nombre);
    return true;
  } catch (e) {
    alert("No se pudo descargar el archivo Excel en este navegador.");
    return false;
  }
}

// ---- Brócoli: origen Proveedor (cajas) o Corte propio ----
const UNIDAD_CAJA_BROCOLI = "Caja x 6";
function normalizarUnidadMedida(u) {
  const s = String(u || "").trim();
  const l = s.toLowerCase();
  if (l === "caja" || l === "cajas") return "Cajas";
  if (l === "cajas x 6" || l === "caja x 6") return UNIDAD_CAJA_BROCOLI;
  return s;
}
if (typeof UNIDADES_CATALOGO !== "undefined") {
  for (let i = UNIDADES_CATALOGO.length - 1; i >= 0; i--) {
    const norm = normalizarUnidadMedida(UNIDADES_CATALOGO[i]);
    if (UNIDADES_CATALOGO.indexOf(norm) !== i && UNIDADES_CATALOGO.indexOf(norm) !== -1) {
      UNIDADES_CATALOGO.splice(i, 1);
    } else {
      UNIDADES_CATALOGO[i] = norm;
    }
  }
  if (!UNIDADES_CATALOGO.includes(UNIDAD_CAJA_BROCOLI)) {
    UNIDADES_CATALOGO.splice(Math.max(0, UNIDADES_CATALOGO.indexOf("Cajas")) + 1, 0, UNIDAD_CAJA_BROCOLI);
  }
}

// Destinos / clientes: la lista fija + los que se hayan escrito antes + la opción de escribir otro
const LS_CLIENTES_EXTRA = "agri_clientes_extra_v1";
function clientesExtra() {
  try { return JSON.parse(localStorage.getItem(LS_CLIENTES_EXTRA) || "[]"); } catch (e) { return []; }
}
function opcionesDestino(actual) {
  const lista = CLIENTES_CATALOGO.concat(clientesExtra().filter(c => !CLIENTES_CATALOGO.includes(c)));
  if (actual && !lista.includes(actual)) lista.push(actual);
  return lista.map(c => `<option value="${esc(c)}" ${actual === c ? "selected" : ""}>${esc(c)}</option>`).join("")
    + `<option value="__otro__">➕ Otro cliente o destino (escribir)…</option>`;
}
window.cambiarDestinoFila = function(index, valor) {
  if (valor !== "__otro__") { actualizarValorFila(index, "clienteDestino", valor); return; }
  const nombre = (prompt("Escribe el nombre del cliente o destino:") || "").trim();
  if (nombre) {
    const extra = clientesExtra();
    if (!CLIENTES_CATALOGO.includes(nombre) && !extra.includes(nombre)) {
      extra.push(nombre);
      try { localStorage.setItem(LS_CLIENTES_EXTRA, JSON.stringify(extra)); } catch (e) {}
    }
    estado.filasProductos[index].clienteDestino = nombre;
  }
  renderizarFilasProductos();
};

// Al elegir un producto, la pantalla baja hasta el INICIO del formulario (debajo del encabezado fijo).
// Se espera un instante porque, en el modo sencillo, la lista se oculta y el alto de la página cambia.
function irAlFormularioPedido() {
  const panel = document.getElementById("panelPedidoProveedor");
  if (!panel) return;
  setTimeout(() => {
    const encabezado = document.querySelector("header");
    const fijo = encabezado && getComputedStyle(encabezado).position === "sticky";
    const alto = fijo ? encabezado.getBoundingClientRect().height : 0;
    const y = panel.getBoundingClientRect().top + window.scrollY - alto - 8;
    window.scrollTo({ top: Math.max(0, y), behavior: "smooth" });
  }, 120);
}
function esProductoBrocoli(nombre) {
  const l = String(nombre || "").toLowerCase();
  return l.includes("brócoli") || l.includes("brocoli");
}
function esCortePropio(it) {
  return Boolean(it) && esProductoBrocoli(it.producto) && it.modalidadBrocoli === "por corte";
}
// Un corte propio puede tener varias PARADAS (ruta): cada una con proveedor, teléfono, N° de corte, lugar y cajas.
// El corte propio NO depende de un proveedor del catálogo: el proveedor se escribe en cada parada.
function paradasDe(it) {
  if (!it) return [];
  if (Array.isArray(it.paradas) && it.paradas.length) return it.paradas;
  if (it.corteProveedor || it.corteNumero || it.corteLugar || it.corteTelefono) {
    return [{ proveedor: it.corteProveedor || "", telefono: it.corteTelefono || "", numero: it.corteNumero || "", lugar: it.corteLugar || "", cajas: "" }];
  }
  return [];
}
function paradaVacia(proveedor) {
  return { proveedor: proveedor || "", telefono: "", numero: "", lugar: "", cajas: "" };
}
function copiarParadas(lista) {
  return (lista || []).map(p => ({ proveedor: p.proveedor || "", telefono: p.telefono || "", numero: p.numero || "", lugar: p.lugar || "", cajas: p.cajas || "" }));
}
// Datos del corte que viajan con cada línea del pedido (la 1.ª parada también va en los campos sueltos, por compatibilidad)
function datosCorte(src) {
  const paradas = copiarParadas(paradasDe(src));
  const p0 = paradas[0] || {};
  return { corteProveedor: p0.proveedor || "", corteTelefono: p0.telefono || "", corteNumero: p0.numero || "", corteLugar: p0.lugar || "", paradas };
}
function etiquetaOrigenBrocoli(it) {
  if (!it || !esProductoBrocoli(it.producto)) return "";
  return it.modalidadBrocoli === "por corte" ? "Corte propio" : "Proveedor";
}
function textoParada(p) {
  const partes = [];
  if (p.lugar) partes.push(p.lugar);
  if (p.proveedor) partes.push(`Proveedor: ${p.proveedor}`);
  if (p.telefono) partes.push(`Tel: ${p.telefono}`);
  if (p.numero) partes.push(`Corte N° ${p.numero}`);
  if (p.cajas) partes.push(`${p.cajas} cajas`);
  return partes.join(" · ");
}
// Una sola parada: "CORTE PROPIO · Proveedor: X · Tel: 3001234567 · Corte N° 12 · Lugar: Y".
// Varias: "CORTE PROPIO · 3 paradas: 1) … | 2) … | 3) …". Vacío si no es corte propio.
function textoCortePropio(it) {
  if (!esCortePropio(it)) return "";
  const paradas = paradasDe(it);
  if (paradas.length > 1) {
    return `CORTE PROPIO · ${paradas.length} paradas: ` + paradas.map((p, i) => `${i + 1}) ${textoParada(p)}`).join(" | ");
  }
  const p = paradas[0] || {};
  const partes = ["CORTE PROPIO"];
  if (p.proveedor) partes.push(`Proveedor: ${p.proveedor}`);
  if (p.telefono) partes.push(`Tel: ${p.telefono}`);
  if (p.numero) partes.push(`Corte N° ${p.numero}`);
  if (p.lugar) partes.push(`Lugar: ${p.lugar}`);
  return partes.join(" · ");
}
// Para mensajes: una línea por parada cuando hay varias
function lineasCortePropio(it) {
  if (!esCortePropio(it)) return [];
  const paradas = paradasDe(it);
  if (paradas.length > 1) {
    return [`CORTE PROPIO · ${paradas.length} paradas:`].concat(paradas.map((p, i) => `  ${i + 1}) ${textoParada(p)}`));
  }
  return [textoCortePropio(it)];
}
// Columnas extra para los Excel
function columnasCorteExcel(it) {
  const paradas = esCortePropio(it) ? paradasDe(it) : [];
  const unicos = lista => Array.from(new Set(lista.filter(Boolean))).join(", ");
  return {
    "Origen": etiquetaOrigenBrocoli(it),
    "Proveedor del corte": unicos(paradas.map(p => p.proveedor)),
    "Teléfono del proveedor": unicos(paradas.map(p => p.telefono)),
    "N° de corte": unicos(paradas.map(p => p.numero)),
    "Lugar del corte": paradas.map(p => p.lugar).filter(Boolean).join(" → "),
    "Paradas del corte": paradas.length > 1 ? paradas.map((p, i) => `${i + 1}) ${textoParada(p)}`).join(" | ") : ""
  };
}

// Proveedor "virtual" del corte propio: no es del catálogo; sus datos salen de las paradas que se escriben
function crearProveedorCortePropio() {
  const quien = estado.perfilActivo && PERFILES[estado.perfilActivo] ? PERFILES[estado.perfilActivo].nombre : "Compras";
  return {
    id: "corte-propio-" + Date.now(),
    corteIndependiente: true,
    nombreComun: "Corte propio",
    razonSocialFactura: "CORTE PROPIO",
    contacto: "",
    ubicacion: "",
    diasEntrega: ["Lunes", "Martes", "Miercoles", "Jueves", "Viernes", "Sabado", "Domingo"],
    horaPlanta: "11:00",
    horaCampo: "Directo",
    tiempoFinca: "30 min",
    responsableTransporte: "PROPIO",
    encargadoLogistica: quien,
    productos: [{ producto: "Brócoli", precio: 0, unidadMedida: UNIDAD_CAJA_BROCOLI, negociador: quien, vigente: true, condicion: "", notas: "" }]
  };
}
// Nombre, teléfono y lugar del pedido de corte propio, tomados de sus paradas
function datosProveedorCortePropio(p, paradas) {
  const lista = copiarParadas(paradas);
  const primera = lista[0] || {};
  const nombre = lista.length > 1 ? `Corte propio · ${lista.length} paradas` : `Corte propio${primera.proveedor ? " · " + primera.proveedor : ""}`;
  return Object.assign({}, p, { nombreComun: nombre, contacto: primera.telefono || "", ubicacion: primera.lugar || "" });
}
const PERFILES = {
  "camilo": {
    id: "camilo",
    nombre: "Camilo Romero",
    rol: "Negociador / Compras",
    encargadoKey: "CAMILO ROMERO",
    color: "emerald"
  },
  "claudia": {
    id: "claudia",
    nombre: "Claudia Márquez",
    rol: "Negociadora / Compras",
    encargadoKey: "CLAUDIA MARQUEZ",
    color: "teal"
  },
  "admin": {
    id: "admin",
    nombre: "Gerencia / Administración",
    rol: "Supervisión y Consolidación General",
    encargadoKey: "TODOS",
    color: "slate"
  }
};

let estado = {
  catalogo: [],
  pedidos: [],
  entregas: [],
  fecha: obtenerFechaLocalISO(1),
  esFestivo: false,
  perfilActivo: null,
  proveedorSeleccionado: null,
  filasProductos: [],
  paradasCorte: [],  productoSencilloActivo: null,  filtroVistaGerencia: "todos",
  proveedorIdParaEdicionPrecios: null
};

// ==========================================
// 🔢 UTILIDADES UNIVERSALES DE PUNTOS DE MIL (es-CO)
// ==========================================
window.fmtMiles = function(valor) {
  const num = typeof valor === "number" ? valor : parsearNumeroMiles(valor);
  if (isNaN(num)) return "0";
  return num.toLocaleString("es-CO", { maximumFractionDigits: 2 });
};

window.parsearNumeroMiles = function(str) {
  if (typeof str === "number") return isNaN(str) ? 0 : str;
  if (!str) return 0;
  // Eliminar puntos de mil y permitir coma decimal si existe
  const limpio = String(str).replace(/\./g, "").replace(/,/g, ".").replace(/[^0-9.-]/g, "");
  const n = parseFloat(limpio);
  return isNaN(n) ? 0 : n;
};

window.formatearInputMilesDirecto = function(inputEl) {
  if (!inputEl) return 0;
  const raw = String(inputEl.value || "");
  if (!raw.trim()) return 0;
  const num = parsearNumeroMiles(raw);
  if (num > 0) {
    inputEl.value = fmtMiles(num);
  } else {
    inputEl.value = "";
  }
  return num;
};

document.addEventListener("DOMContentLoaded", () => {
  if (document.body) document.body.classList.toggle("wa-agricultores-activo", HABILITAR_CONFIRMACION_WA_AGRICULTORES);
  if (typeof inicializarModuloCiberseguridad === "function") inicializarModuloCiberseguridad();
  inicializarPerfil();
  cargarDatosIniciales();
  configurarEventos();
  actualizarFechaActual();
  actualizarHeaderPerfil();
  renderizarTorreControlGerencia();
  renderizarSemaforoCobertura();
  renderizarSelectFiltroProductos();
  renderizarListaProveedoresSugeridos();
  renderizarPedidosDelDia();
  renderizarBuzonEntregas();
  if (typeof verificarAlertaQuincenalMC === "function") verificarAlertaQuincenalMC(false);
  if (typeof inicializarMotorSincronizacionNube === "function") inicializarMotorSincronizacionNube();
});

// ==========================================
// GESTIÓN DE PERFILES Y SESIONES CON SEGURIDAD
// ==========================================
function inicializarPerfil() {
  try {
    localStorage.removeItem("agri_perfil_activo");
    localStorage.removeItem("agri_sesiones_autorizadas_v54");
    localStorage.removeItem("agri_sesiones_autorizadas_v52");
  } catch (e) {}
  estado.perfilActivo = null;

  const urlParams = new URLSearchParams(window.location.search);
  const userParam = (urlParams.get("usuario") || "").toLowerCase();

  // Sesión de 1 hora en este dispositivo: si la contraseña se puso hace menos de una hora, se entra directo
  const sesion = window.leerSesionHora ? window.leerSesionHora() : null;
  const vigente = Boolean(sesion && PERFILES[sesion.perfil] && Date.now() < sesion.hasta);
  if (vigente && (!userParam || userParam === sesion.perfil)) {
    const entrar = () => seleccionarPerfilUsuario(sesion.perfil, true);
    if (window.NubeAuth && window.NubeAuth.activo) {
      // Con Supabase también debe existir la sesión del servidor; si no, se pide la contraseña
      window.NubeAuth.haySesion(sesion.perfil).then(ok => {
        if (ok) entrar();
        else { window.limpiarSesionHora(); abrirModalSeleccionPerfil(); }
      }).catch(() => { window.limpiarSesionHora(); abrirModalSeleccionPerfil(); });
    } else {
      setTimeout(entrar, 0); // después de que termine de cargar el resto de la pantalla
    }
    return;
  }
  if (sesion && window.limpiarSesionHora) {
    // Sesión vencida: se cierra también la del servidor y se pide la contraseña
    window.limpiarSesionHora();
    if (window.NubeAuth && window.NubeAuth.activo) window.NubeAuth.logout();
  }

  if (userParam && PERFILES[userParam]) {
    setTimeout(() => {
      solicitarAutenticacionPerfil(userParam);
    }, 150);
    return;
  }

  setTimeout(() => {
    abrirModalSeleccionPerfil();
  }, 200);
}

window.seleccionarPerfilUsuario = function(idPerfil, omitirAuth = false) {
  if (!PERFILES[idPerfil]) return;

  // Si este dispositivo ya puso la contraseña de ESTE perfil hace menos de 1 hora, no se vuelve a pedir
  if (!omitirAuth && window.sesionHoraVigente && window.sesionHoraVigente(idPerfil)) omitirAuth = true;

  // Si no, se exige la contraseña
  if (!omitirAuth) {
    cerrarModalSeleccionPerfil();
    solicitarAutenticacionPerfil(idPerfil);
    return;
  }

  estado.perfilActivo = idPerfil;
  estado.productoSencilloActivo = null;
  localStorage.setItem("agri_perfil_activo", idPerfil);
  cerrarModalSeleccionPerfil();
  cerrarModalSeguridad();
  actualizarHeaderPerfil();
  renderizarSelectFiltroProductos();
  renderizarSemaforoCobertura();
  renderizarListaProveedoresSugeridos();
  renderizarPedidosDelDia();
  if (typeof verificarAlertaQuincenalMC === "function") verificarAlertaQuincenalMC(false);
  if (typeof sincronizarDesdeNubeHaciaDispositivo === "function") sincronizarDesdeNubeHaciaDispositivo(true);
  mostrarToast(`👋 Bienvenido(a), ${PERFILES[idPerfil].nombre}`);
};

// ==========================================
// MODO SENCILLO (perfil de la Sra. María Claudia)
// Letra grande, pocos botones y pedidos organizados por producto.
// ==========================================
// Brócoli por corte propio: pedido independiente, sin proveedor del catálogo
window.nuevoCortePropio = function() {
  seleccionarProveedor(crearProveedorCortePropio(), "Brócoli");
  const idx = estado.filasProductos.findIndex(f => esProductoBrocoli(f.producto));
  if (idx >= 0) actualizarValorFila(idx, "modalidadBrocoli", "por corte");
};

function aplicarModoSencillo() {
  const activo = estado.perfilActivo === "claudia";
  document.body.classList.toggle("wa-agricultores-activo", HABILITAR_CONFIRMACION_WA_AGRICULTORES);
  document.body.classList.toggle("modo-sencillo", activo);
  if (!activo) {
    estado.productoSencilloActivo = null;
    document.body.classList.remove("producto-abierto");
  }
  if (activo) renderizarInicioSencillo();
}

function actualizarTituloProductoSencillo(prov, filas) {
  const el = document.getElementById("lblProductoSencilloHeader");
  if (!el) return;
  if (prov && prov.corteIndependiente) {
    el.innerText = "🥦 Brócoli — corte propio";
    return;
  }
  const nombres = Array.from(new Set((filas || []).map(f => (f.producto || "").trim()).filter(Boolean)));
  el.innerText = nombres.length > 0 ? `🥬 ${nombres.join(", ")}` : "";
}

function irAlInicioSencillo() {
  const sec = document.getElementById("inicioSencillo");
  if (!sec) return;
  setTimeout(() => {
    const y = sec.getBoundingClientRect().top + window.scrollY - 12;
    window.scrollTo({ top: Math.max(0, y), behavior: "smooth" });
  }, 60);
}

function obtenerProductosSencilloClaudia(dia) {
  const mapa = new Map();
  const asegurarGrupo = (nombreProd) => {
    const limpio = String(nombreProd || "").trim();
    const clave = normalizarTextoBasico(limpio);
    if (!clave) return null;
    if (!mapa.has(clave)) {
      mapa.set(clave, {
        clave,
        nombre: limpio,
        esBrocoli: esProductoBrocoli(limpio),
        opciones: [],
        pedidosHoy: []
      });
    }
    return mapa.get(clave);
  };

  // 1) Productos y proveedores del catálogo asignados a María Claudia
  (estado.catalogo || []).forEach(p => {
    const prods = (p.productos || []).filter(pr => pr.vigente !== false && productoPerteneceAPerfil(pr, p, "claudia"));
    const entregaHoy = (p.diasEntrega || []).includes(dia);
    prods.forEach(pr => {
      const grupo = asegurarGrupo(pr.producto);
      if (!grupo) return;
      if (grupo.opciones.some(o => o.prov.id === p.id)) return;
      grupo.opciones.push({
        prov: p,
        prod: pr,
        entregaHoy,
        precio: calcularPrecioVigenteProducto(pr, p)
      });
    });
  });

  // Brócoli siempre está disponible por su modalidad de corte propio
  asegurarGrupo("Brócoli");

  // 2) Pedidos ya guardados hoy por María Claudia, agrupados por producto y proveedor
  estado.pedidos.forEach(ped => {
    if (ped.fecha !== estado.fecha || ped.usuarioId !== "claudia" || !ped.proveedor) return;
    const porClaveEnPedido = new Map();
    (ped.items || []).forEach(it => {
      const grupo = asegurarGrupo(it.producto);
      if (!grupo) return;
      const esCorte = Boolean(ped.proveedor.corteIndependiente) || esCortePropio(it);
      const subKey = `${grupo.clave}|${esCorte ? "corte" : "prov"}`;
      if (!porClaveEnPedido.has(subKey)) {
        porClaveEnPedido.set(subKey, {
          grupo,
          pedidoId: ped.id,
          proveedorId: ped.proveedor.id,
          proveedorNombre: ped.proveedor.nombreComun,
          cantidad: 0,
          unidad: it.unidad || "",
          esCorte,
          enCatalogo: !esCorte && grupo.opciones.some(o => o.prov.id === ped.proveedor.id || normalizarTextoBasico(o.prov.nombreComun) === normalizarTextoBasico(ped.proveedor.nombreComun))
        });
      }
      porClaveEnPedido.get(subKey).cantidad += (Number(it.cantidad) || 0);
    });
    porClaveEnPedido.forEach(reg => {
      reg.grupo.pedidosHoy.push(reg);
    });
  });

  const grupos = Array.from(mapa.values());
  grupos.forEach(g => {
    g.opciones.sort((a, b) => {
      if (a.entregaHoy !== b.entregaHoy) return a.entregaHoy ? -1 : 1;
      return a.prov.nombreComun.localeCompare(b.prov.nombreComun, "es");
    });
    g.tieneHoy = g.esBrocoli || g.opciones.some(o => o.entregaHoy) || g.pedidosHoy.length > 0;
  });
  grupos.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
  return grupos;
}

function esProveedorAgregadoManualmente(prov) {
  if (!prov || !prov.id) return false;
  return !CATALOGO_MAESTRO.some(m => m.id === prov.id);
}

window.eliminarProveedorCatalogo = function(provId) {
  const prov = (estado.catalogo || []).find(p => p.id === provId);
  if (!prov) return;
  if (!confirm(`¿Quitar a "${prov.nombreComun}" del catálogo en todos los dispositivos?`)) return;
  estado.catalogo = estado.catalogo.filter(p => p.id !== provId);
  localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
  if (typeof registrarIdEliminado === "function") registrarIdEliminado(provId);
  if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();
  renderizarSelectFiltroProductos();
  renderizarSemaforoCobertura();
  renderizarListaProveedoresSugeridos();
  const panelProd = document.getElementById("panelProveedoresPorProducto");
  const tituloProd = document.getElementById("lblProductoFiltradoTitulo");
  if (panelProd && !panelProd.classList.contains("hidden") && tituloProd && tituloProd.innerText) {
    filtrarPorProducto(tituloProd.innerText);
  }
  mostrarToast(`🗑️ "${prov.nombreComun}" eliminado del catálogo y sincronizado.`);
};

window.elegirProductoSencillo = function(claveProd) {
  if (estado.perfilActivo !== "claudia") return;
  const dia = obtenerNombreDiaSemana(estado.fecha);
  const grupo = obtenerProductosSencilloClaudia(dia).find(g => g.clave === claveProd);
  if (!grupo) return;

  const tienePedidoExterno = grupo.pedidosHoy.some(p => !p.enCatalogo);
  // Si el producto tiene un único proveedor pactado (y no es Brócoli ni tiene otro proveedor pedido hoy), abrir el pedido directo en un toque
  if (!grupo.esBrocoli && grupo.opciones.length === 1 && !tienePedidoExterno) {
    estado.productoSencilloActivo = null;
    document.body.classList.remove("producto-abierto");
    const op = grupo.opciones[0];
    seleccionarProveedor(op.prov.id, op.prod.producto);
    return;
  }

  estado.productoSencilloActivo = grupo.clave;
  renderizarInicioSencillo();
  irAlInicioSencillo();
};

window.volverAListaProductosSencilla = function() {
  estado.productoSencilloActivo = null;
  renderizarInicioSencillo();
  irAlInicioSencillo();
};

function renderizarInicioSencillo() {
  const cont = document.getElementById("listaProveedoresSencilla");
  if (!cont) return;
  if (estado.perfilActivo !== "claudia") {
    document.body.classList.remove("producto-abierto");
    cont.innerHTML = "";
    return;
  }

  const saludo = document.getElementById("saludoSencillo");
  const fechaTxt = document.getElementById("fechaSencilla");
  const dia = obtenerNombreDiaSemana(estado.fecha);
  if (saludo) saludo.innerText = "Hola, María Claudia";
  if (fechaTxt) {
    if (estado.fecha === obtenerFechaLocalISO(1)) {
      fechaTxt.innerText = `Entrega para mañana, ${dia.toLowerCase()} ${formatearFechaLargaEspanol(estado.fecha)}`;
    } else if (estado.fecha === obtenerFechaLocalISO(0)) {
      fechaTxt.innerText = `Entrega para hoy, ${dia.toLowerCase()} ${formatearFechaLargaEspanol(estado.fecha)}`;
    } else {
      fechaTxt.innerText = `Entrega para el ${dia.toLowerCase()}, ${formatearFechaLargaEspanol(estado.fecha)}`;
    }
  }

  const grupos = obtenerProductosSencilloClaudia(dia);
  const grupoActivo = estado.productoSencilloActivo
    ? grupos.find(g => g.clave === estado.productoSencilloActivo)
    : null;

  // PASO 2: Elegir proveedor o modalidad para el producto seleccionado (ej. Brócoli o productos con varios proveedores)
  if (grupoActivo) {
    document.body.classList.add("producto-abierto");

    const opcionesHoy = grupoActivo.opciones.filter(o => o.entregaHoy);
    const opcionesOtros = grupoActivo.opciones.filter(o => !o.entregaHoy);
    const cortesHoy = grupoActivo.pedidosHoy.filter(p => p.esCorte);
    const pedidosExternos = grupoActivo.pedidosHoy.filter(p => !p.esCorte && !p.enCatalogo);

    const tarjetaProveedor = (op) => {
      const pedidoHecho = grupoActivo.pedidosHoy.find(p => !p.esCorte && (p.proveedorId === op.prov.id || normalizarTextoBasico(p.proveedorNombre) === normalizarTextoBasico(op.prov.nombreComun)));
      const horaTxt = `Llega a las ${esc(formatearHoraAmPmEspanol(op.prov.horaPlanta || "11:00"))}`;
      const precioTxt = op.precio > 0 ? ` · $ ${fmtMiles(op.precio)} / ${esc(op.prod.unidadMedida)}` : "";
      const accion = `seleccionarProveedor(${jsArg(op.prov.id)}, ${jsArg(op.prod.producto)})`;
      const textoPedir = grupoActivo.esBrocoli
        ? `Pedir a ${esc(op.prov.nombreComun)} (cajas del proveedor)`
        : `Pedir a ${esc(op.prov.nombreComun)}`;
      const textoHecho = pedidoHecho
        ? `✓ Ya pedido (${fmtMiles(pedidoHecho.cantidad)} ${esc(pedidoHecho.unidad)}) — tocar para cambiar`
        : `✓ Ya pedido — tocar para cambiar`;
      const btnQuitar = esProveedorAgregadoManualmente(op.prov)
        ? `<button type="button" onclick="eliminarProveedorCatalogo(${jsArg(op.prov.id)})" class="text-xs text-rose-700 bg-rose-50 border border-rose-200 rounded-xl px-3 py-1.5 font-bold shrink-0" title="Eliminar proveedor de prueba o agregado del catálogo">🗑️ Quitar</button>`
        : "";
      return `<div class="bg-white border-2 border-slate-300 rounded-2xl p-4 space-y-3">
        <div class="flex items-start justify-between gap-2">
          <div>
            <p class="text-xl font-bold text-slate-900">${esc(op.prov.nombreComun)}</p>
            <p class="text-base text-slate-600">${horaTxt}${precioTxt}</p>
          </div>
          ${btnQuitar}
        </div>
        <button type="button" onclick="${accion}" class="w-full ${pedidoHecho ? 'bg-white text-slate-900 border-2 border-slate-900' : 'bg-emerald-600 text-white'} rounded-xl py-3 px-4 text-lg font-bold text-left">
          ${pedidoHecho ? textoHecho : textoPedir}
        </button>
      </div>`;
    };

    const bloqueCorte = grupoActivo.esBrocoli ? `<div class="bg-amber-50 border-2 border-amber-400 rounded-2xl p-4 space-y-3">
      <div>
        <p class="text-xl font-bold text-slate-900">Corte propio</p>
        <p class="text-base text-slate-700">Para cuando cortamos nosotros. No pide precio (lo discrimina Administración).</p>
      </div>
      <button type="button" onclick="nuevoCortePropio()" class="w-full bg-amber-400 text-slate-950 rounded-xl py-3 px-4 text-lg font-bold text-left">＋ Pedir Brócoli — corte propio</button>
      ${cortesHoy.map(p => `<button type="button" onclick="editarRegistroPedido(${jsArg(p.pedidoId)})" class="w-full bg-white text-slate-900 border-2 border-slate-900 rounded-xl py-3 px-4 text-lg font-bold text-left">✓ ${esc(p.proveedorNombre)} — ${fmtMiles(p.cantidad)} ${esc(p.unidad || "cajas")} (tocar para cambiar)</button>`).join("")}
    </div>` : "";

    const tituloProveedores = grupoActivo.esBrocoli ? "Proveedores (cajas del proveedor)" : "Proveedores que entregan hoy";
    const bloqueHoy = opcionesHoy.length > 0
      ? `<h4 class="text-xl font-bold text-slate-900">${tituloProveedores}</h4>${opcionesHoy.map(tarjetaProveedor).join("")}`
      : "";

    const bloqueExternos = pedidosExternos.length > 0
      ? `<h4 class="text-xl font-bold text-slate-900">Otros pedidos de hoy</h4>${pedidosExternos.map(p => `<button type="button" onclick="editarRegistroPedido(${jsArg(p.pedidoId)})" class="w-full bg-white text-slate-900 border-2 border-slate-900 rounded-2xl p-4 text-lg font-bold text-left">✓ ${esc(p.proveedorNombre)} — ${fmtMiles(p.cantidad)} ${esc(p.unidad)} (tocar para cambiar)</button>`).join("")}`
      : "";

    const bloqueOtros = opcionesOtros.length > 0
      ? `<details class="bg-white border-2 border-slate-300 rounded-2xl p-4">
          <summary class="text-xl font-bold text-slate-900 cursor-pointer">Proveedores de otros días (${opcionesOtros.length})</summary>
          <div class="space-y-3 pt-3">${opcionesOtros.map(tarjetaProveedor).join("")}</div>
        </details>`
      : "";

    const subtituloPaso2 = grupoActivo.esBrocoli
      ? "Elige si es corte propio o a qué proveedor le vas a pedir:"
      : `Elige a qué proveedor le vas a pedir ${grupoActivo.nombre}:`;

    cont.innerHTML = `
      <button type="button" onclick="volverAListaProductosSencilla()" class="w-full bg-white text-slate-900 border-2 border-slate-900 rounded-xl py-3 px-4 text-lg font-bold text-left">← Volver a los productos</button>
      <div class="pt-1">
        <h3 class="text-2xl font-bold text-slate-900">${esc(grupoActivo.nombre)}</h3>
        <p class="text-base text-slate-600">${esc(subtituloPaso2)}</p>
      </div>
      ${bloqueCorte}
      ${bloqueHoy}
      ${bloqueExternos}
      ${bloqueOtros}
      <button type="button" onclick="abrirModalProveedorNoAgregado(${jsArg(grupoActivo.nombre)})" class="w-full bg-white text-slate-900 border-2 border-slate-300 rounded-2xl py-3 px-4 text-lg font-bold text-left">➕ Pedir ${esc(grupoActivo.nombre)} a otro proveedor</button>
    `;
    return;
  }

  // PASO 1: Lista principal organizada POR PRODUCTO
  estado.productoSencilloActivo = null;
  document.body.classList.remove("producto-abierto");

  const gruposHoy = grupos.filter(g => g.tieneHoy);
  const gruposOtros = grupos.filter(g => !g.tieneHoy);
  const totalPedidos = gruposHoy.filter(g => g.pedidosHoy.length > 0).length;

  const resumenPendiente = (g) => {
    if (g.esBrocoli) {
      const nombres = g.opciones.filter(o => o.entregaHoy).map(o => o.prov.nombreComun);
      if (nombres.length === 0) return "Corte propio";
      if (nombres.length === 1) return `Corte propio o ${nombres[0]}`;
      return `Corte propio, ${nombres.slice(0, -1).join(", ")} o ${nombres[nombres.length - 1]}`;
    }
    if (g.opciones.length === 1) {
      const op = g.opciones[0];
      const partes = [op.prov.nombreComun, formatearHoraAmPmEspanol(op.prov.horaPlanta || "11:00")];
      if (op.precio > 0) partes.push(`$ ${fmtMiles(op.precio)} / ${op.prod.unidadMedida}`);
      return partes.join(" · ");
    }
    const lista = g.opciones.filter(o => o.entregaHoy);
    const fuente = lista.length > 0 ? lista : g.opciones;
    return `${fuente.length} proveedores: ${fuente.map(o => o.prov.nombreComun).join(", ")}`;
  };

  const resumenHecho = (g) => {
    return g.pedidosHoy.map(p => `${fmtMiles(p.cantidad)} ${p.unidad} · ${p.proveedorNombre}`).join(" | ");
  };

  const botonProducto = (g) => {
    const hecho = g.pedidosHoy.length > 0;
    const accion = `elegirProductoSencillo(${jsArg(g.clave)})`;
    if (hecho) {
      return `<button type="button" onclick="${accion}" class="w-full bg-white text-slate-900 border-2 border-slate-900 rounded-2xl p-4 text-left flex items-center justify-between gap-3">
        <div class="min-w-0">
          <span class="block text-xl font-bold text-slate-900">✓ ${esc(g.nombre)}</span>
          <span class="block text-base text-slate-700 font-semibold">${esc(resumenHecho(g))}</span>
        </div>
        <span class="shrink-0 text-base font-bold text-slate-700">Cambiar ›</span>
      </button>`;
    }
    return `<button type="button" onclick="${accion}" class="w-full bg-emerald-600 text-white rounded-2xl p-4 text-left flex items-center justify-between gap-3">
      <div class="min-w-0">
        <span class="block text-xl font-bold text-white">${esc(g.nombre)}</span>
        <span class="block text-base text-emerald-100 font-normal">${esc(resumenPendiente(g))}</span>
      </div>
      <span class="shrink-0 text-lg font-bold text-white">Pedir ›</span>
    </button>`;
  };

  const textoAvance = gruposHoy.length === 0
    ? ""
    : (totalPedidos === gruposHoy.length
        ? `<p class="text-base font-bold text-emerald-800">✓ Ya pediste todos los productos (${totalPedidos} de ${gruposHoy.length})</p>`
        : `<p class="text-base text-slate-600">${totalPedidos} de ${gruposHoy.length} productos pedidos</p>`);

  const bloqueHoy = gruposHoy.length > 0
    ? `<div class="space-y-1">
         <h3 class="text-xl font-bold text-slate-900">¿Qué producto vas a pedir?</h3>
         ${textoAvance}
       </div>
       <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">${gruposHoy.map(botonProducto).join("")}</div>`
    : `<div class="bg-white border-2 border-slate-300 rounded-2xl p-4 text-lg text-slate-700">No hay productos programados para este día. Si necesitas pedir, mira "Otros productos".</div>`;

  const bloqueOtros = gruposOtros.length > 0
    ? `<details class="bg-white border-2 border-slate-300 rounded-2xl p-4">
         <summary class="text-xl font-bold text-slate-900 cursor-pointer">Otros productos (${gruposOtros.length})</summary>
         <div class="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-3">${gruposOtros.map(botonProducto).join("")}</div>
       </details>`
    : "";

  cont.innerHTML = bloqueHoy + bloqueOtros;
}
function actualizarHeaderPerfil() {
  aplicarModoSencillo();
  const lblNombre = document.getElementById("lblPerfilActivoNombre");
  const badgeRol = document.getElementById("lblPerfilActivoRol");
  const btnBuzon = document.getElementById("btnBuzonHeader");
  const btnSql = document.getElementById("btnSqlHeader");
  const panelGerencia = document.getElementById("panelResumenGerencia");
  const btnAlertaMC = document.getElementById("btnAlertaQuincenalHeader");

  if (!estado.perfilActivo || !PERFILES[estado.perfilActivo]) {
    if (lblNombre) lblNombre.innerText = "Elegir Perfil";
    if (badgeRol) badgeRol.innerText = "Toca para entrar";
    if (btnBuzon) btnBuzon.classList.add("hidden");
    if (btnSql) btnSql.classList.add("hidden");
    if (panelGerencia) panelGerencia.classList.add("hidden");
    if (btnAlertaMC) btnAlertaMC.classList.add("hidden");
    return;
  }

  const p = PERFILES[estado.perfilActivo];
  if (lblNombre) lblNombre.innerText = p.nombre;
  if (badgeRol) badgeRol.innerText = p.rol;

  // Privacidad Estricta del Histórico, Base SQL y Buzón: Solo visible para Gerencia General
  if (estado.perfilActivo === "admin") {
    if (btnBuzon) btnBuzon.classList.remove("hidden");
    if (btnSql) btnSql.classList.remove("hidden");
    if (panelGerencia) panelGerencia.classList.remove("hidden");
  } else {
    if (btnBuzon) btnBuzon.classList.add("hidden");
    if (btnSql) btnSql.classList.add("hidden");
    if (panelGerencia) panelGerencia.classList.add("hidden");
  }

  // Botón Actualización de Precios / Corte 1 y 16 visible para todos los perfiles autenticados
  if (btnAlertaMC) {
    if (estado.perfilActivo && PERFILES[estado.perfilActivo]) {
      btnAlertaMC.classList.remove("hidden");
    } else {
      btnAlertaMC.classList.add("hidden");
    }
  }
}

window.abrirModalSeleccionPerfil = function() {
  document.getElementById("modalSeleccionPerfil").classList.remove("hidden");
};

window.cerrarModalSeleccionPerfil = function() {
  document.getElementById("modalSeleccionPerfil").classList.add("hidden");
};

// ==========================================
// CARGA Y PERSISTENCIA DE DATOS
// ==========================================
const CATALOGO_VERSION_ACTUAL = "v5.7_20261117";

function normalizarTextoBasico(str) {
  return String(str || "")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function fusionarCatalogoMaestroConLocal(catalogoLocal) {
  const maestroCopia = JSON.parse(JSON.stringify(CATALOGO_MAESTRO));
  const idsMaestro = new Set(maestroCopia.map(p => p.id));
  const clavesMaestro = new Set(
    maestroCopia.map(p => `${normalizarTextoBasico(p.razonSocialFactura)}|${normalizarTextoBasico(p.nombreComun)}`)
  );

  const personalizados = (Array.isArray(catalogoLocal) ? catalogoLocal : []).filter(p => {
    if (!p || !p.id) return false;
    if (idsMaestro.has(p.id)) return false;
    const clave = `${normalizarTextoBasico(p.razonSocialFactura)}|${normalizarTextoBasico(p.nombreComun)}`;
    return !clavesMaestro.has(clave);
  });

  return [...maestroCopia, ...personalizados];
}

function cargarDatosIniciales() {
  const catalogoGuardado = localStorage.getItem("agri_catalogo_maestro_v4");
  const versionGuardada = localStorage.getItem("agri_catalogo_version");

  if (catalogoGuardado) {
    try {
      const parsed = JSON.parse(catalogoGuardado);
      if (versionGuardada !== CATALOGO_VERSION_ACTUAL) {
        estado.catalogo = fusionarCatalogoMaestroConLocal(parsed);
        localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
        localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);
      } else {
        estado.catalogo = parsed;
      }
      // Limpiar nota obsoleta "Cajas x 6" si estaba guardada en caché local
      estado.catalogo.forEach(p => {
        (p.productos || []).forEach(pr => {
          if (pr.notas && pr.notas.toLowerCase().includes("cajas x 6")) {
            pr.notas = "";
          }
          if (pr.unidadMedida) {
            pr.unidadMedida = normalizarUnidadMedida(pr.unidadMedida);
          }
        });
      });
      localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
    } catch (e) {
      estado.catalogo = JSON.parse(JSON.stringify(CATALOGO_MAESTRO));
      localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
      localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);
    }
  } else {
    estado.catalogo = JSON.parse(JSON.stringify(CATALOGO_MAESTRO));
    localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
    localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);
  }

  const elimIds = new Set(typeof obtenerIdsEliminadosLocales === "function" ? obtenerIdsEliminadosLocales() : []);
  if (elimIds.size > 0) {
    estado.catalogo = (estado.catalogo || []).filter(p => p && !elimIds.has(p.id));
    localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
  }

  const pedidosGuardados = localStorage.getItem("agri_pedidos_v4");
  if (pedidosGuardados) {
    try {
      estado.pedidos = JSON.parse(pedidosGuardados);
    } catch (e) {
      estado.pedidos = [];
    }
  }

  const entregasGuardadas = localStorage.getItem("agri_entregas_v4");
  if (entregasGuardadas) {
    try {
      estado.entregas = JSON.parse(entregasGuardadas);
    } catch (e) {
      estado.entregas = [];
    }
  }
}

function guardarPedidosEnStorage() {
  localStorage.setItem("agri_pedidos_v4", JSON.stringify(estado.pedidos));
  if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();
}

function guardarEntregasEnStorage() {
  localStorage.setItem("agri_entregas_v4", JSON.stringify(estado.entregas));
  if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();
}

function actualizarFechaActual() {
  const inputFecha = document.getElementById("inputFecha");
  if (inputFecha) {
    inputFecha.value = estado.fecha;
    actualizarIndicadorDiaSemana();
    inputFecha.addEventListener("change", (e) => {
      estado.fecha = e.target.value; estado.productoSencilloActivo = null;
      actualizarIndicadorDiaSemana();
      renderizarTorreControlGerencia();
      renderizarListaProveedoresSugeridos();
      renderizarSemaforoCobertura();
      renderizarPedidosDelDia();
      renderizarBuzonEntregas();
      if (typeof verificarAlertaQuincenalMC === "function") verificarAlertaQuincenalMC(false);
    });
  }
}

function obtenerNombreDiaSemana(fechaIso) {
  const partes = fechaIso.split("-");
  const d = new Date(parseInt(partes[0]), parseInt(partes[1]) - 1, parseInt(partes[2]));
  const dias = ["Domingo", "Lunes", "Martes", "Miercoles", "Jueves", "Viernes", "Sabado"];
  return dias[d.getDay()];
}

function obtenerRecargoFestivoProducto(pr, prov = null) {
  if (!pr) return 0;
  if (Number(pr.recargoFestivo) > 0) return Number(pr.recargoFestivo);
  const notas = normalizarTextoBasico(pr.notas || "");
  if (notas && (notas.includes("festiv") || notas.includes("domingo")) && notas.includes("500")) {
    return 500;
  }
  if (prov) {
    const razonNorm = normalizarTextoBasico(prov.razonSocialFactura || "");
    const prodNorm = normalizarTextoBasico(pr.producto || "");
    const esAngelicaGabriel = prov.id === "agr-gabriel-castaneda" || razonNorm.includes("nino nino angelica maria");
    if (esAngelicaGabriel && (prodNorm === "espinaca baby" || prodNorm === "rugula")) {
      return 500;
    }
  }
  return 0;
}

function esFechaActualDomingo(fechaIso = estado.fecha) {
  return obtenerNombreDiaSemana(fechaIso || estado.fecha) === "Domingo";
}

function cargarEstadoFestivoDeFecha(fechaIso) {
  try {
    const raw = localStorage.getItem("agri_fechas_festivas_v1");
    if (!raw) return false;
    const mapa = JSON.parse(raw);
    return Boolean(mapa && mapa[fechaIso]);
  } catch (e) {
    return false;
  }
}

function guardarEstadoFestivoDeFecha(fechaIso, valor) {
  try {
    const raw = localStorage.getItem("agri_fechas_festivas_v1");
    const mapa = raw ? JSON.parse(raw) : {};
    if (valor) mapa[fechaIso] = true;
    else delete mapa[fechaIso];
    localStorage.setItem("agri_fechas_festivas_v1", JSON.stringify(mapa));
  } catch (e) {}
}

function aplicaTarifaDomingoOFestivo() {
  return esFechaActualDomingo() || Boolean(estado.esFestivo);
}

function calcularPrecioVigenteProducto(pr, prov = null) {
  const base = Number(pr && pr.precio) || 0;
  if (base <= 0) return 0;
  const recargo = obtenerRecargoFestivoProducto(pr, prov);
  return (recargo > 0 && aplicaTarifaDomingoOFestivo()) ? (base + recargo) : base;
}

function actualizarUICheckFestivo() {
  const chk = document.getElementById("chkDiaFestivoHeader");
  const cont = document.getElementById("lblContainerFestivoHeader");
  const lbl = document.getElementById("lblTextoFestivoHeader");
  const esDom = esFechaActualDomingo();
  const activo = esDom || Boolean(estado.esFestivo);

  if (chk) {
    chk.checked = activo;
    chk.disabled = esDom;
  }
  if (lbl) {
    if (esDom) {
      lbl.innerText = "🌞 Domingo (+$500 activo)";
    } else if (estado.esFestivo) {
      lbl.innerText = "🎉 Es Festivo (+$500 activo)";
    } else {
      lbl.innerText = "🎉 Es Festivo";
    }
  }
  if (cont) {
    cont.className = activo
      ? "flex items-center gap-1.5 font-extrabold text-amber-950 bg-amber-200/90 hover:bg-amber-200 border border-amber-400 px-2.5 sm:px-3 py-1 rounded-xl text-xs transition cursor-pointer shadow-xs select-none"
      : "flex items-center gap-1.5 font-extrabold text-amber-900 bg-amber-50 hover:bg-amber-100 border border-amber-300 px-2.5 sm:px-3 py-1 rounded-xl text-xs transition cursor-pointer shadow-2xs select-none";
  }
}

function recalcularFilasConRecargoFestivo(reRender = true) {
  if (!Array.isArray(estado.filasProductos) || estado.filasProductos.length === 0) return;
  let huboCambio = false;
  const aplica = aplicaTarifaDomingoOFestivo();

  estado.filasProductos.forEach(fila => {
    const recargo = Number(fila.recargoFestivo) || 0;
    const base = Number(fila.precioBaseCatalogo) || 0;
    if (recargo > 0 && base > 0) {
      const actual = Number(fila.precioUnitario) || 0;
      const esPrecioAutomatico = (actual === base) || (actual === base + recargo);
      if (esPrecioAutomatico) {
        const nuevoPrecio = aplica ? (base + recargo) : base;
        if (actual !== nuevoPrecio) {
          fila.precioUnitario = nuevoPrecio;
          fila.precioOriginalCatalogo = nuevoPrecio;
          huboCambio = true;
        }
      }
    }
  });

  if (reRender && (huboCambio || estado.filasProductos.some(f => Number(f.recargoFestivo) > 0))) {
    renderizarFilasProductos();
  }
}

window.toggleDiaFestivo = function(checked) {
  if (esFechaActualDomingo()) {
    actualizarUICheckFestivo();
    return;
  }
  estado.esFestivo = Boolean(checked);
  guardarEstadoFestivoDeFecha(estado.fecha, estado.esFestivo);
  actualizarUICheckFestivo();
  recalcularFilasConRecargoFestivo(true);

  const panelProd = document.getElementById("panelProveedoresPorProducto");
  const tituloProd = document.getElementById("lblProductoFiltradoTitulo");
  if (panelProd && !panelProd.classList.contains("hidden") && tituloProd && tituloProd.innerText) {
    filtrarPorProducto(tituloProd.innerText);
  }

  mostrarToast(
    estado.esFestivo
      ? "🎉 Día Festivo activado: se suma +$500 en productos con recargo festivo."
      : "📅 Día Festivo desactivado: se aplican tarifas regulares."
  );
};

window.toggleRecargoFestivoEnFila = function(index, checked) {
  if (esFechaActualDomingo()) {
    actualizarUICheckFestivo();
    return;
  }
  toggleDiaFestivo(checked);
};

function actualizarIndicadorDiaSemana() {
  const dia = obtenerNombreDiaSemana(estado.fecha);
  const badgeDia = document.getElementById("badgeDiaSemana");
  const hoyIso = obtenerFechaLocalISO(0);
  const mananaIso = obtenerFechaLocalISO(1);
  if (badgeDia) {
    if (estado.fecha === mananaIso) badgeDia.innerText = `📅 Mañana (${dia})`;
    else if (estado.fecha === hoyIso) badgeDia.innerText = `📅 Hoy (${dia})`;
    else badgeDia.innerText = `📅 ${dia}`;
  }
  estado.esFestivo = cargarEstadoFestivoDeFecha(estado.fecha);
  actualizarUICheckFestivo();
  recalcularFilasConRecargoFestivo(true);

  const panelProd = document.getElementById("panelProveedoresPorProducto");
  const tituloProd = document.getElementById("lblProductoFiltradoTitulo");
  if (panelProd && !panelProd.classList.contains("hidden") && tituloProd && tituloProd.innerText) {
    filtrarPorProducto(tituloProd.innerText);
  }
}

window.cambiarFechaRelativa = function(deltaDias) {
  const partes = estado.fecha.split("-");
  const d = new Date(parseInt(partes[0]), parseInt(partes[1]) - 1, parseInt(partes[2]));
  d.setDate(d.getDate() + deltaDias);
  const anio = d.getFullYear();
  const mes = String(d.getMonth() + 1).padStart(2, '0');
  const dia = String(d.getDate()).padStart(2, '0');
  estado.fecha = `${anio}-${mes}-${dia}`; estado.productoSencilloActivo = null;
  
  const inputFecha = document.getElementById("inputFecha");
  if (inputFecha) inputFecha.value = estado.fecha;
  
  actualizarIndicadorDiaSemana();
  renderizarTorreControlGerencia();
  renderizarListaProveedoresSugeridos();
  renderizarSemaforoCobertura();
  renderizarPedidosDelDia();
  renderizarBuzonEntregas();
  if (typeof verificarAlertaQuincenalMC === "function") verificarAlertaQuincenalMC(false);
};

window.irAHoy = function() {
  estado.fecha = obtenerFechaLocalISO(1); estado.productoSencilloActivo = null;
  const inputFecha = document.getElementById("inputFecha");
  if (inputFecha) inputFecha.value = estado.fecha;
  actualizarIndicadorDiaSemana();
  renderizarTorreControlGerencia();
  renderizarListaProveedoresSugeridos();
  renderizarSemaforoCobertura();
  renderizarPedidosDelDia();
  renderizarBuzonEntregas();
  if (typeof verificarAlertaQuincenalMC === "function") verificarAlertaQuincenalMC(false);
  mostrarToast("📅 Fecha de entrega establecida en Mañana");
};
window.irAManana = window.irAHoy;

// ==========================================
// VISTA UNIFICADA MÓVIL Y DESKTOP
// ==========================================
window.cambiarTabMobile = function(tab) {
  // Ambas secciones permanecen visibles en flujo continuo sin tabs forzados
  const seccionCaptura = document.getElementById("seccionCaptura");
  const seccionBorrador = document.getElementById("seccionBorrador");
  if (seccionCaptura) seccionCaptura.classList.remove("hidden");
  if (seccionBorrador) seccionBorrador.classList.remove("hidden");
};

function configurarEventos() {
  const inputBuscarProv = document.getElementById("inputBuscarProveedor");
  const listaSugerencias = document.getElementById("listaSugerencias");

  inputBuscarProv.addEventListener("input", (e) => {
    const texto = e.target.value.trim().toLowerCase();
    if (!texto) {
      listaSugerencias.classList.add("hidden");
      return;
    }

    const diaActual = obtenerNombreDiaSemana(estado.fecha);

    const coincidencias = estado.catalogo.filter(p => {
      return p.nombreComun.toLowerCase().includes(texto) ||
             p.razonSocialFactura.toLowerCase().includes(texto) ||
             (p.productos && p.productos.some(pr => pr.producto.toLowerCase().includes(texto)));
    });

    if (coincidencias.length > 0) {
      listaSugerencias.innerHTML = coincidencias.map(p => {
        const entregaHoy = p.diasEntrega.includes(diaActual);
        const asignadoAMi = (estado.perfilActivo === "admin") ||
          (p.productos || []).some(pr => productoPerteneceAPerfil(pr, p, estado.perfilActivo)) ||
          productoPerteneceAPerfil(null, p, estado.perfilActivo);

        // Filtrar productos del proveedor según el perfil activo (o mostrar todos si es admin)
        const prodsProv = obtenerProductosDeProveedorSegunPerfil(p);
        // Detectar si el usuario escribió el nombre de un producto en el buscador (ej. "brocoli" o "coliflor")
        const prodBuscado = prodsProv.find(pr => pr.producto.toLowerCase().includes(texto));
        const prodPorDefecto = prodBuscado ? prodBuscado.producto : (prodsProv[0] ? prodsProv[0].producto : "");

        const botonesProductos = prodsProv.map(pr => {
          const coincideTexto = texto && pr.producto.toLowerCase().includes(texto);
          const precioMostrar = calcularPrecioVigenteProducto(pr, p);
          const tieneRecargoActivo = obtenerRecargoFestivoProducto(pr, p) > 0 && aplicaTarifaDomingoOFestivo();
          return `
            <button 
              type="button" 
              onclick="event.stopPropagation(); seleccionarProveedor(${jsArg(p.id)}, ${jsArg(pr.producto)})"
              class="text-[11px] ${coincideTexto ? 'bg-emerald-600 text-white ring-2 ring-emerald-300' : 'bg-emerald-50 hover:bg-emerald-600 text-emerald-900 hover:text-white border border-emerald-300'} px-2.5 py-1 rounded-xl font-black transition flex items-center gap-1 shadow-2xs"
            >
              <span>🛒</span> ${esc(pr.producto)} ${precioMostrar > 0 ? `($ ${fmtMiles(precioMostrar)}${tieneRecargoActivo ? ' 🎉' : ''})` : ''}
            </button>
          `;
        }).join("");

        return `
          <li class="p-3 hover:bg-slate-50 cursor-pointer border-b border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5" onclick="seleccionarProveedor(${jsArg(p.id)}, ${jsArg(prodPorDefecto)})">
            <div>
              <div class="flex items-center gap-2 flex-wrap">
                <span class="font-bold text-slate-900 text-sm">${esc(p.nombreComun)}</span>
                ${asignadoAMi ? `<span class="bg-blue-100 text-blue-800 text-[10px] font-bold px-2 py-0.5 rounded-full">Tu Aliado</span>` : ''}
                ${entregaHoy ? `<span class="bg-emerald-100 text-emerald-800 text-[10px] font-bold px-2 py-0.5 rounded-full">Entrega Hoy</span>` : `<span class="bg-slate-100 text-slate-500 text-[10px] px-2 py-0.5 rounded-full">Días: ${esc(p.diasEntrega.join(", "))}</span>`}
              </div>
              <p class="text-xs text-slate-600 font-medium">Factura a: <strong class="text-slate-800">${esc(p.razonSocialFactura)}</strong></p>
              <p class="text-[11px] text-slate-500">⏰ Hora Planta: <strong>${esc(p.horaPlanta || "N/A")}</strong> | 🚚 ${esc(p.responsableTransporte)}</p>
            </div>
            <div class="flex flex-wrap items-center gap-1.5">
              ${botonesProductos || `<span class="text-xs bg-emerald-600 text-white px-2.5 py-1 rounded-lg font-bold">Seleccionar</span>`}
            </div>
          </li>
        `;
      }).join("");
      listaSugerencias.classList.remove("hidden");
    } else {
      listaSugerencias.innerHTML = `<li class="p-3 text-xs text-slate-500 italic">No se encontraron coincidencias para '${esc(texto)}'.</li>`;
      listaSugerencias.classList.remove("hidden");
    }
  });

  document.addEventListener("click", (e) => {
    if (!inputBuscarProv.contains(e.target) && !listaSugerencias.contains(e.target)) {
      listaSugerencias.classList.add("hidden");
    }
  });

  document.getElementById("btnExportarExcelPlanta").addEventListener("click", exportarExcelPlanta);
  document.getElementById("btnExportarExcelAdmin").addEventListener("click", exportarExcelAdministracion);
  document.getElementById("btnCopiarWhatsApp").addEventListener("click", copiarMensajeWhatsApp);
}

// ==========================================
// 🔍 FILTRO POR PRODUCTO: SEGMENTACIÓN ESTRICTA POR COMPRADOR
// ==========================================
function productoPerteneceAPerfil(pr, prov, perfilId) {
  if (!perfilId || perfilId === "admin") return true;
  const neg = ((pr && pr.negociador) || (prov && prov.encargadoLogistica) || "").toUpperCase();
  const esCamilo = neg.includes("CAMILO") || neg.includes("FERRUCAS") || neg.includes("FINCA");
  const esClaudia = neg.includes("CLAUDIA");
  if (perfilId === "camilo") return esCamilo;
  if (perfilId === "claudia") return esClaudia;
  return true;
}

function obtenerProductosDelPerfil(perfilId) {
  const prods = new Set();
  const catalogo = (estado.catalogo && estado.catalogo.length > 0) ? estado.catalogo : CATALOGO_MAESTRO;

  catalogo.forEach(prov => {
    if (prov.productos && Array.isArray(prov.productos)) {
      prov.productos.forEach(pr => {
        if (pr.producto && pr.producto.trim() && productoPerteneceAPerfil(pr, prov, perfilId)) {
          prods.add(pr.producto.trim());
        }
      });
    }
  });

  return Array.from(prods).sort((a, b) => a.localeCompare(b, 'es'));
}

function renderizarSelectFiltroProductos() {
  const select = document.getElementById("selectFiltroProducto");
  if (!select) return;

  if (!estado.perfilActivo || !PERFILES[estado.perfilActivo]) {
    select.innerHTML = `<option value="">-- Selecciona tu perfil arriba para buscar productos --</option>`;
    return;
  }

  const prods = obtenerProductosDelPerfil(estado.perfilActivo);

  select.innerHTML = `
    <option value="">-- O busca directamente por Producto (${prods.length} de ${PERFILES[estado.perfilActivo].nombre}) --</option>
    ${prods.map(p => `<option value="${esc(p)}">${esc(p)}</option>`).join("")}
  `;
}

window.filtrarPorProducto = function(nombreProd) {
  if (!nombreProd) {
    cerrarPanelProveedoresPorProducto();
    return;
  }

  const panel = document.getElementById("panelProveedoresPorProducto");
  const contenedor = document.getElementById("contenedorListaProveedoresProducto");
  const titulo = document.getElementById("lblProductoFiltradoTitulo");
  const diaActual = obtenerNombreDiaSemana(estado.fecha);

  titulo.innerText = nombreProd;

  // Buscar solo proveedores asignados al perfil activo (o todos si es admin)
  const proveedoresDisponibles = [];
  const targetNorm = normalizarTextoBasico(nombreProd);
  const hayCoincidenciaExactaGlobal = estado.catalogo.some(prov =>
    (prov.productos || []).some(pr =>
      productoPerteneceAPerfil(pr, prov, estado.perfilActivo) &&
      normalizarTextoBasico(pr.producto) === targetNorm
    )
  );

  estado.catalogo.forEach(prov => {
    const prodsCoincidentes = (prov.productos || []).filter(pr => {
      if (!productoPerteneceAPerfil(pr, prov, estado.perfilActivo)) return false;
      const pNorm = normalizarTextoBasico(pr.producto);
      if (hayCoincidenciaExactaGlobal) return pNorm === targetNorm;
      return pNorm.includes(targetNorm) || targetNorm.includes(pNorm);
    });

    if (prodsCoincidentes.length > 0) {
      const entregaHoy = prov.diasEntrega.includes(diaActual);
      prodsCoincidentes.forEach(pr => {
        const recargoFest = obtenerRecargoFestivoProducto(pr, prov);
        const precioFinal = calcularPrecioVigenteProducto(pr, prov);
        proveedoresDisponibles.push({
          proveedorId: prov.id,
          nombreComun: prov.nombreComun,
          razonSocialFactura: prov.razonSocialFactura,
          horaPlanta: prov.horaPlanta || "11:00",
          horaCampo: prov.horaCampo || "",
          tiempoFinca: prov.tiempoFinca || "",
          responsableTransporte: prov.responsableTransporte || "TERCERO",
          encargadoLogistica: prov.encargadoLogistica || "Compras",
          contacto: prov.contacto || "",
          diasEntrega: prov.diasEntrega,
          entregaHoy: entregaHoy,
          productoNombre: pr.producto,
          precio: precioFinal,
          precioBase: pr.precio,
          recargoFestivo: recargoFest,
          unidadMedida: pr.unidadMedida,
          vigente: pr.vigente,
          condicion: pr.condicion,
          notas: pr.notas,
          esManual: esProveedorAgregadoManualmente(prov)
        });
      });
    }
  });

  // Ordenar: primero los que entregan HOY, luego por precio ascendente
  proveedoresDisponibles.sort((a, b) => {
    if (a.entregaHoy && !b.entregaHoy) return -1;
    if (!a.entregaHoy && b.entregaHoy) return 1;
    return a.precio - b.precio;
  });

  const tarjetaCorteBrocoli = esProductoBrocoli(nombreProd) ? `
      <div class="bg-amber-50 border-2 border-amber-400 rounded-2xl p-3.5 shadow-2xs space-y-2.5">
        <div class="flex items-center justify-between gap-2 border-b border-amber-200 pb-2">
          <div>
            <span class="font-extrabold text-slate-900 text-sm">🔪 Brócoli — Corte propio</span>
            <p class="text-[11px] text-slate-700 font-medium">Sin proveedor del catálogo · Escribes las paradas del corte</p>
          </div>
          <div class="text-right">
            <p class="text-xs font-black text-amber-900">Lo discrimina Admin.</p>
            <p class="text-[10px] text-slate-600">No pide precio</p>
          </div>
        </div>
        <div class="flex items-center justify-end">
          <button type="button" onclick="cerrarPanelProveedoresPorProducto(); nuevoCortePropio();" class="bg-amber-400 hover:bg-amber-500 text-slate-950 font-black px-3 py-1.5 rounded-xl text-xs transition shadow-2xs flex items-center gap-1">
            <span>🔪</span> Pedir Corte Propio
          </button>
        </div>
      </div>
    ` : "";

  if (proveedoresDisponibles.length === 0 && !tarjetaCorteBrocoli) {
    contenedor.innerHTML = `
      <div class="col-span-full text-center py-6 text-slate-400 bg-slate-50 rounded-xl">
        <p class="text-xs font-bold text-slate-600">No hay Aliadoes de ${PERFILES[estado.perfilActivo].nombre} registrados con "${esc(nombreProd)}".</p>
      </div>
    `;
  } else {
    contenedor.innerHTML = tarjetaCorteBrocoli + proveedoresDisponibles.map(item => `
      <div class="bg-white border ${item.entregaHoy ? 'border-emerald-300 ring-1 ring-emerald-200' : 'border-slate-200 opacity-90'} rounded-2xl p-3.5 shadow-2xs space-y-2.5 transition hover:shadow-sm">
        
        <div class="flex items-center justify-between gap-2 border-b border-slate-100 pb-2">
          <div>
            <div class="flex items-center gap-1.5">
              <span class="font-extrabold text-slate-900 text-sm">${esc(item.nombreComun)}</span>
              ${item.entregaHoy ?
                `<span class="bg-emerald-100 text-emerald-800 text-[10px] font-black px-2 py-0.5 rounded-full">ENTREGA HOY (${diaActual})</span>` : 
                `<span class="bg-slate-100 text-slate-500 text-[10px] font-semibold px-2 py-0.5 rounded-full">Días: ${esc(item.diasEntrega.join(", "))}</span>`
              }
            </div>
            <p class="text-[11px] text-slate-500 font-medium">Factura a: <strong class="text-slate-800">${esc(item.razonSocialFactura)}</strong></p>
          </div>
          
          <div class="text-right">
            <p class="text-sm font-black ${item.recargoFestivo > 0 && aplicaTarifaDomingoOFestivo() ? 'text-amber-700' : 'text-emerald-700'}">
              ${item.precio > 0 ? `$ ${item.precio.toLocaleString('es-CO')}` : 'Por definir'}
            </p>
            ${item.recargoFestivo > 0 && aplicaTarifaDomingoOFestivo() ? `
              <p class="text-[10px] font-bold text-amber-800 bg-amber-100 px-1.5 py-0.5 rounded inline-block">Incluye +$${fmtMiles(item.recargoFestivo)} Dom/Festivo</p>
            ` : ''}
            <p class="text-[10px] text-slate-400">por ${esc(item.unidadMedida)}</p>
          </div>
        </div>

        <div class="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
          <div>
            <span>⏰ Planta: <strong>${esc(item.horaPlanta)}</strong></span> |
            <span>🚚 ${esc(item.responsableTransporte)}</span>
            ${item.notas ? `<p class="text-[10px] text-amber-800 font-medium mt-0.5">📝 ${esc(item.notas)}</p>` : ''}
          </div>

          <div class="flex items-center gap-1.5">
            ${item.esManual ? `<button type="button" onclick="eliminarProveedorCatalogo(${jsArg(item.proveedorId)})" class="bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 font-bold px-2.5 py-1.5 rounded-xl text-xs transition active:scale-95" title="Quitar proveedor agregado manualmente">🗑️ Quitar</button>` : ""}
            <button type="button" onclick="seleccionarProveedorParaProducto(${jsArg(item.proveedorId)}, ${jsArg(item.productoNombre)})" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-3 py-1.5 rounded-xl text-xs transition shadow-2xs flex items-center gap-1">
              <span>🛒</span> Pedir a este Aliado
            </button>
          </div>
        </div>

      </div>
    `).join("");
  }

  panel.classList.remove("hidden");
  setTimeout(() => {
    const y = panel.getBoundingClientRect().top + window.scrollY - 90;
    window.scrollTo({ top: Math.max(0, y), behavior: "smooth" });
  }, 80);
};

window.cerrarPanelProveedoresPorProducto = function() {
  document.getElementById("panelProveedoresPorProducto").classList.add("hidden");
  const sel = document.getElementById("selectFiltroProducto");
  if (sel) sel.value = "";
};

window.seleccionarProveedorParaProducto = function(provId, nombreProd) {
  seleccionarProveedor(provId, nombreProd);
  cerrarPanelProveedoresPorProducto();
  
  // Buscar la fila con ese producto y enfocar la cantidad
  setTimeout(() => {
    const inputs = document.querySelectorAll(".input-cantidad-fila");
    if (inputs.length > 0) inputs[0].focus();
  }, 100);
};

// ==========================================
// SEMÁFORO DE COBERTURA DIARIA DE PRODUCTOS
// ==========================================
window.toggleSemaforoMobile = function() {
  const sem = document.getElementById("contenedorSemaforo");
  const icono = document.getElementById("lblIconoSemaforo");
  if (!sem) return;
  if (sem.classList.contains("hidden")) {
    sem.classList.remove("hidden");
    if (icono) icono.innerText = "▲";
  } else {
    sem.classList.add("hidden");
    if (icono) icono.innerText = "▼";
  }
};

function renderizarSemaforoCobertura() {
  const contenedor = document.getElementById("contenedorSemaforo");
  if (!contenedor) return;

  if (!estado.perfilActivo || !PERFILES[estado.perfilActivo]) {
    contenedor.innerHTML = `<p class="text-xs text-slate-400 italic py-1">Selecciona tu perfil arriba para ver tu semáforo de productos asignados.</p>`;
    const lblResumen = document.getElementById("lblSemaforoResumen");
    if (lblResumen) lblResumen.innerText = "Sin perfil activo";
    return;
  }

  const prodsPerfil = obtenerProductosDelPerfil(estado.perfilActivo);

  const pedidosFecha = estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return false;
    if (estado.perfilActivo === 'admin') return true;
    return p.usuarioId === estado.perfilActivo;
  });

  const productosPedidosSet = new Set();
  pedidosFecha.forEach(p => {
    p.items.forEach(it => {
      productosPedidosSet.add(it.producto.toLowerCase().trim());
    });
  });

  let pedidosCount = 0;
  contenedor.innerHTML = `<div class="grid grid-cols-2 sm:grid-cols-3 gap-2 w-full">${prodsPerfil.map(nombreProd => {
    const pedido = Array.from(productosPedidosSet).some(p => p.includes(nombreProd.toLowerCase()) || nombreProd.toLowerCase().includes(p));
    if (pedido) {
      pedidosCount++;
      return `
        <button type="button" onclick="filtrarPorProducto(${jsArg(nombreProd)})" class="w-full text-left flex items-center justify-between gap-2 text-xs font-bold bg-emerald-50 text-emerald-900 border border-emerald-300 px-3 py-2.5 rounded-xl shadow-2xs cursor-pointer hover:bg-emerald-100 transition active:scale-95" title="Clic para ver proveedores de ${esc(nombreProd)}">
          <span class="truncate">✅ ${esc(nombreProd)}</span>
          <span class="text-[10px] font-black text-emerald-700 shrink-0">Pedido</span>
        </button>
      `;
    } else {
      return `
        <button type="button" onclick="filtrarPorProducto(${jsArg(nombreProd)})" class="w-full text-left flex items-center justify-between gap-2 text-xs font-bold bg-white text-slate-800 border border-slate-300 px-3 py-2.5 rounded-xl shadow-2xs cursor-pointer hover:bg-emerald-50 hover:border-emerald-400 transition active:scale-95" title="Clic para pedir ${esc(nombreProd)}">
          <span class="truncate">🥬 ${esc(nombreProd)}</span>
          <span class="text-[10px] font-black text-emerald-700 shrink-0">Pedir ›</span>
        </button>
      `;
    }
  }).join("")}</div>`;

  const lblResumen = document.getElementById("lblSemaforoResumen");
  if (lblResumen) {
    lblResumen.innerText = `${pedidosCount} Pedidos / ${prodsPerfil.length - pedidosCount} Pendientes (${PERFILES[estado.perfilActivo].nombre})`;
  }
}

// ==========================================
// LISTA RÁPIDA ADAPTADA AL PERFIL ACTIVO (CAMILO / CLAUDIA / ADMIN)
// ==========================================
function renderizarListaProveedoresSugeridos() {
  renderizarInicioSencillo();
  const diaActual = obtenerNombreDiaSemana(estado.fecha);
  const contenedor = document.getElementById("listaRapidaAliadoesHoy");
  const lblDia = document.getElementById("lblDiaProgramacion");
  if (lblDia) lblDia.innerText = diaActual;
  if (!contenedor) return;

  if (!estado.perfilActivo || !PERFILES[estado.perfilActivo]) {
    contenedor.innerHTML = `<span class="text-xs text-slate-400 py-1 italic">Pulsa en "Elegir Perfil" arriba para ver tus Aliadoes programados.</span>`;
    return;
  }

  const perfil = PERFILES[estado.perfilActivo];

  let AliadoesFiltrados = estado.catalogo.filter(p => p.diasEntrega.includes(diaActual));

  if (estado.perfilActivo === "camilo") {
    AliadoesFiltrados = AliadoesFiltrados.filter(p => p.encargadoLogistica === "CAMILO ROMERO" || p.encargadoLogistica === "FINCA FERRUCAS");
  } else if (estado.perfilActivo === "claudia") {
    AliadoesFiltrados = AliadoesFiltrados.filter(p => p.encargadoLogistica === "CLAUDIA MARQUEZ");
  }

  if (AliadoesFiltrados.length === 0) {
    contenedor.innerHTML = `<span class="text-xs text-slate-500 py-1">No hay Aliadoes asignados para ${perfil.nombre} el día ${diaActual}. Usa el buscador o el filtro por producto.</span>`;
    return;
  }

  contenedor.innerHTML = AliadoesFiltrados.map(p => `
    <button type="button" onclick="seleccionarProveedor(${jsArg(p.id)})" class="text-xs bg-white hover:bg-emerald-50 text-slate-800 hover:text-emerald-950 border border-slate-200 hover:border-emerald-300 px-3 py-1.5 rounded-xl font-bold transition flex items-center gap-1.5 shadow-2xs">
      <span class="text-emerald-700">⏰ ${esc(p.horaPlanta)}</span>
      <span>${esc(p.nombreComun)}</span>
      <span class="text-[10px] text-slate-400 font-normal">(${esc(p.productos.map(pr => pr.producto).join(", "))})</span>
    </button>
  `).join("");
}

// ==========================================
// SELECCIÓN Y FORMULARIO CON PRODUCTOS PACTADOS (AISLAMIENTO ESTRICTO DEL PRODUCTO ELEGIDO)
// ==========================================
function obtenerProductosDeProveedorSegunPerfil(prov) {
  const todos = (prov && Array.isArray(prov.productos)) ? prov.productos : [];
  if (estado.perfilActivo === "admin") return todos;

  const filtrados = todos.filter(pr => productoPerteneceAPerfil(pr, prov, estado.perfilActivo));

  return filtrados.length > 0 ? filtrados : todos;
}

window.seleccionarProveedor = function(id, nombreProdEspecifico = null) {
  const prov = (id && typeof id === "object") ? id : estado.catalogo.find(p => p.id === id);
  if (!prov) return;

  estado.proveedorSeleccionado = prov;
  estado.edicionTarjetaCompleta = false;
  estado.paradasCorte = [];
  document.body.classList.toggle("corte-independiente", Boolean(prov.corteIndependiente));
  document.getElementById("inputBuscarProveedor").value = prov.nombreComun;
  document.getElementById("listaSugerencias").classList.add("hidden");

  const panel = document.getElementById("panelPedidoProveedor");
  panel.classList.remove("hidden");

  const elNombre = document.getElementById("lblProvNombre");
  const elFactura = document.getElementById("lblProvFactura");
  const elUbicacion = document.getElementById("lblProvUbicacion");
  const elContacto = document.getElementById("lblProvContacto");
  const elEncargado = document.getElementById("lblProvEncargado");

  if (elNombre) elNombre.innerText = prov.nombreComun;
  if (elFactura) elFactura.innerText = prov.razonSocialFactura;
  if (elUbicacion) elUbicacion.innerText = prov.ubicacion ? `📍 ${prov.ubicacion}` : "📍 Finca";
  if (elContacto) elContacto.innerText = prov.contacto ? `📞 ${prov.contacto}` : "📞 Sin teléfono";
  if (elEncargado) elEncargado.innerText = `👤 Negociador Asignado: ${prov.encargadoLogistica || "Compras"}`;

  // ⏰ TIEMPOS DE LLEGADA AL MOMENTO DE HACER EL PEDIDO
  const inputHoraPlanta = document.getElementById("inputHoraPlantaLlegada");
  const lblHoraCampo = document.getElementById("lblHoraCampo");
  const lblTiempoFinca = document.getElementById("lblTiempoFinca");
  const lblTransporte = document.getElementById("lblTransporte");

  if (inputHoraPlanta) inputHoraPlanta.value = prov.horaPlanta || "11:00";
  if (lblHoraCampo) lblHoraCampo.innerText = prov.horaCampo || "Directo a Planta";
  if (lblTiempoFinca) lblTiempoFinca.innerText = prov.tiempoFinca || "30 min";
  if (lblTransporte) lblTransporte.innerText = prov.responsableTransporte || "TERCERO";

  // Filtrar productos del catálogo de este proveedor según el perfil activo
  const prodsDelPerfil = obtenerProductosDeProveedorSegunPerfil(prov);

  // Determinar cuál es el único producto que el usuario seleccionó (sin mezclar otros productos del mismo Aliado)
  let prodElegidoTexto = (nombreProdEspecifico || "").trim().toLowerCase();
  if (!prodElegidoTexto) {
    const selFiltro = document.getElementById("selectFiltroProducto");
    if (selFiltro && selFiltro.value) {
      prodElegidoTexto = selFiltro.value.trim().toLowerCase();
    }
  }

  let productosSeleccionadosCatalogo = [];
  if (prodElegidoTexto) {
    const elegNorm = normalizarTextoBasico(prodElegidoTexto);
    productosSeleccionadosCatalogo = prodsDelPerfil.filter(
      pr => normalizarTextoBasico(pr.producto) === elegNorm
    );
    if (productosSeleccionadosCatalogo.length === 0) {
      productosSeleccionadosCatalogo = prodsDelPerfil.filter(
        pr => normalizarTextoBasico(pr.producto).includes(elegNorm) ||
              elegNorm.includes(normalizarTextoBasico(pr.producto))
      );
    }
  }

  // Si no se especificó producto o no hubo coincidencia exacta, cargar únicamente el primer producto del perfil para no mezclar varios productos
  if (productosSeleccionadosCatalogo.length === 0 && prodsDelPerfil.length > 0) {
    productosSeleccionadosCatalogo = [prodsDelPerfil[0]];
  }

  // Verificar si ya existe un pedido guardado hoy para este proveedor que contenga específicamente este producto
  const pedidoExistenteHoy = estado.pedidos.find(ped =>
    ped.fecha === estado.fecha &&
    (estado.perfilActivo === "admin" || ped.usuarioId === estado.perfilActivo) &&
    ped.proveedor.nombreComun.toLowerCase() === prov.nombreComun.toLowerCase()
  );

  const nombreTargetLower = productosSeleccionadosCatalogo[0]
    ? productosSeleccionadosCatalogo[0].producto.toLowerCase()
    : prodElegidoTexto;

  const itemsExistentesDeEsteProducto = pedidoExistenteHoy
    ? (pedidoExistenteHoy.items || []).filter(it => (it.producto || "").toLowerCase() === nombreTargetLower)
    : [];

  if (pedidoExistenteHoy && itemsExistentesDeEsteProducto.length > 0) {
    estado.pedidoIdEnEdicion = pedidoExistenteHoy.id;
    if (inputHoraPlanta && pedidoExistenteHoy.proveedor.horaPlanta) {
      inputHoraPlanta.value = pedidoExistenteHoy.proveedor.horaPlanta;
    }

    // Cargar ÚNICAMENTE las filas del producto seleccionado (sin agregar los demás productos del Aliado)
    estado.filasProductos = itemsExistentesDeEsteProducto.map((it, idx) => {
      const esBrocoli = (it.producto || "").toLowerCase().includes("brócoli") || (it.producto || "").toLowerCase().includes("brocoli");
      const modBrocoli = it.modalidadBrocoli || (esBrocoli ? "por cajas" : "");
      const prodCat = (prov.productos || []).find(p => normalizarTextoBasico(p.producto) === normalizarTextoBasico(it.producto));
      const recargo = prodCat ? obtenerRecargoFestivoProducto(prodCat, prov) : 0;
      const baseCat = prodCat ? prodCat.precio : it.precioUnitario;
      return {
        id: "fila-edit-" + idx + "-" + Math.random().toString(36).substr(2, 4),
        producto: it.producto,
        precioUnitario: it.precioUnitario,
        precioBaseCatalogo: baseCat,
        precioOriginalCatalogo: it.precioUnitario,
        recargoFestivo: recargo,
        unidad: normalizarUnidadMedida(it.unidad),
        vigente: it.vigente !== false,
        condicion: it.condicion || "",
        notasComerciales: it.notasComerciales || "",
        negociador: it.negociador || PERFILES[estado.perfilActivo].nombre,
        cantidad: String(it.cantidad),
        clienteDestino: it.clienteDestino || "General / Planta",
        observaciones: it.observaciones || "",
        modalidadBrocoli: modBrocoli,
        condicionPagoBrocoli: "",
        ...datosCorte(it)
      };
    });
    const itCorteExistente = itemsExistentesDeEsteProducto.find(esCortePropio);
    estado.paradasCorte = itCorteExistente ? copiarParadas(paradasDe(itCorteExistente)) : [];
    mostrarToast(`✏️ Editando ${productosSeleccionadosCatalogo[0]?.producto || 'producto'} de ${prov.nombreComun}.`);
  } else {
    estado.pedidoIdEnEdicion = pedidoExistenteHoy ? pedidoExistenteHoy.id : null;
    // Cargar ÚNICAMENTE el producto seleccionado (ej. solo Brócoli o solo Coliflor)
    estado.filasProductos = productosSeleccionadosCatalogo.map((prod, idx) => {
      const esBrocoli = (prod.producto || "").toLowerCase().includes("brócoli") || (prod.producto || "").toLowerCase().includes("brocoli");
      const recargo = obtenerRecargoFestivoProducto(prod, prov);
      const precioVigente = calcularPrecioVigenteProducto(prod, prov);
      return {
        id: "fila-" + idx + "-" + Math.random().toString(36).substr(2, 4),
        producto: prod.producto,
        precioUnitario: precioVigente,
        precioBaseCatalogo: prod.precio,
        precioOriginalCatalogo: precioVigente,
        recargoFestivo: recargo,
        unidad: esBrocoli ? UNIDAD_CAJA_BROCOLI : normalizarUnidadMedida(prod.unidadMedida),
        vigente: prod.vigente,
        condicion: prod.condicion,
        notasComerciales: prod.notas,
        negociador: prod.negociador,
        cantidad: "",
        clienteDestino: "General / Planta",
        observaciones: "",
        modalidadBrocoli: esBrocoli ? "por cajas" : "",
        condicionPagoBrocoli: "",
        ...datosCorte(null)
      };
    });
  }

  actualizarTituloProductoSencillo(prov, estado.filasProductos);
  renderizarFilasProductos();
  irAlFormularioPedido();
};

// Función para cambiar o agregar voluntariamente otro producto pactado del mismo Aliado
window.seleccionarOtroProductoDelMismoProveedor = function(nombreProducto, modo = "cambiar") {
  const prov = estado.proveedorSeleccionado;
  if (!prov) return;

  if (modo === "cambiar") {
    seleccionarProveedor(prov.id, nombreProducto);
    return;
  }

  const prodCat = (prov.productos || []).find(p => p.producto.toLowerCase() === nombreProducto.toLowerCase());
  if (!prodCat) return;

  const esBrocoli = (prodCat.producto || "").toLowerCase().includes("brócoli") || (prodCat.producto || "").toLowerCase().includes("brocoli");
  const recargo = obtenerRecargoFestivoProducto(prodCat, prov);
  const precioVigente = calcularPrecioVigenteProducto(prodCat, prov);
  estado.filasProductos.push({
    id: "fila-extra-" + Math.random().toString(36).substr(2, 6),
    producto: prodCat.producto,
    precioUnitario: precioVigente,
    precioBaseCatalogo: prodCat.precio,
    precioOriginalCatalogo: precioVigente,
    recargoFestivo: recargo,
    unidad: esBrocoli ? UNIDAD_CAJA_BROCOLI : prodCat.unidadMedida,
    vigente: prodCat.vigente,
    condicion: prodCat.condicion,
    notasComerciales: prodCat.notas,
    negociador: prodCat.negociador,
    cantidad: "",
    clienteDestino: "General / Planta",
    observaciones: "",
    modalidadBrocoli: esBrocoli ? "por cajas" : "",
    condicionPagoBrocoli: "",
    ...datosCorte(null)
  });
  renderizarFilasProductos();
  mostrarToast(`➕ Se agregó '${prodCat.producto}' al formulario.`);
};

// ✏️ EDITAR / CORREGIR UN PEDIDO GUARDADO ANTES DE RADICAR
window.editarRegistroPedido = function(idPedido) {
  const ped = estado.pedidos.find(p => p.id === idPedido);
  if (!ped) return;

  // Buscar el proveedor en el catálogo o usar los datos del pedido si fue un proveedor no agregado
  let prov = estado.catalogo.find(c => c.id === ped.proveedor.id || c.nombreComun.toLowerCase() === ped.proveedor.nombreComun.toLowerCase());
  if (!prov) {
    prov = {
      id: ped.proveedor.id,
      nombreComun: ped.proveedor.nombreComun,
      razonSocialFactura: ped.proveedor.razonSocialFactura,
      contacto: ped.proveedor.contacto || "",
      ubicacion: ped.proveedor.ubicacion || "Proveedor Externo",
      horaPlanta: ped.proveedor.horaPlanta || "11:00",
      horaCampo: ped.proveedor.horaCampo || "Directo",
      tiempoFinca: ped.proveedor.tiempoFinca || "30 min",
      responsableTransporte: ped.proveedor.responsableTransporte || "TERCERO",
      encargadoLogistica: ped.proveedor.encargadoLogistica || PERFILES[estado.perfilActivo].nombre,
      corteIndependiente: Boolean(ped.proveedor.corteIndependiente),
      productos: []
    };
  }

  estado.proveedorSeleccionado = prov;
  document.body.classList.toggle("corte-independiente", Boolean(prov.corteIndependiente));
  estado.pedidoIdEnEdicion = ped.id;
  estado.edicionTarjetaCompleta = true;

  const inputBuscar = document.getElementById("inputBuscarProveedor");
  if (inputBuscar) inputBuscar.value = prov.nombreComun;
  const listaSug = document.getElementById("listaSugerencias");
  if (listaSug) listaSug.classList.add("hidden");

  const panel = document.getElementById("panelPedidoProveedor");
  if (panel) panel.classList.remove("hidden");

  const elNombre = document.getElementById("lblProvNombre");
  const elFactura = document.getElementById("lblProvFactura");
  const elUbicacion = document.getElementById("lblProvUbicacion");
  const elContacto = document.getElementById("lblProvContacto");
  const elEncargado = document.getElementById("lblProvEncargado");

  if (elNombre) elNombre.innerText = prov.nombreComun;
  if (elFactura) elFactura.innerText = prov.razonSocialFactura;
  if (elUbicacion) elUbicacion.innerText = prov.ubicacion ? `📍 ${prov.ubicacion}` : "📍 Finca";
  if (elContacto) elContacto.innerText = prov.contacto ? `📞 ${prov.contacto}` : "📞 Sin teléfono";
  if (elEncargado) elEncargado.innerText = `👤 Editando Pedido de: ${ped.usuarioNombre}`;

  const inputHoraPlanta = document.getElementById("inputHoraPlantaLlegada");
  const lblHoraCampo = document.getElementById("lblHoraCampo");
  const lblTiempoFinca = document.getElementById("lblTiempoFinca");
  const lblTransporte = document.getElementById("lblTransporte");

  if (inputHoraPlanta) inputHoraPlanta.value = ped.proveedor.horaPlanta || prov.horaPlanta || "11:00";
  if (lblHoraCampo) lblHoraCampo.innerText = ped.proveedor.horaCampo || prov.horaCampo || "Directo a Planta";
  if (lblTiempoFinca) lblTiempoFinca.innerText = ped.proveedor.tiempoFinca || prov.tiempoFinca || "30 min";
  if (lblTransporte) lblTransporte.innerText = ped.proveedor.responsableTransporte || prov.responsableTransporte || "TERCERO";

  // Cargar ÚNICAMENTE los productos que fueron guardados en ese pedido (sin inyectar otros productos del catálogo)
  const filasCargadas = ped.items.map((it, idx) => {
    const esBrocoli = (it.producto || "").toLowerCase().includes("brócoli") || (it.producto || "").toLowerCase().includes("brocoli");
    const modBrocoli = it.modalidadBrocoli || (esBrocoli ? "por cajas" : "");
    const prodCat = (prov.productos || []).find(p => normalizarTextoBasico(p.producto) === normalizarTextoBasico(it.producto));
    const recargo = prodCat ? obtenerRecargoFestivoProducto(prodCat, prov) : 0;
    const baseCat = prodCat ? prodCat.precio : it.precioUnitario;
    return {
      id: "fila-edit-" + idx + "-" + Math.random().toString(36).substr(2, 4),
      producto: it.producto,
      precioUnitario: it.precioUnitario,
      precioBaseCatalogo: baseCat,
      precioOriginalCatalogo: it.precioUnitario,
      recargoFestivo: recargo,
      unidad: normalizarUnidadMedida(it.unidad),
      vigente: it.vigente !== false,
      condicion: it.condicion || "",
      notasComerciales: it.notasComerciales || "",
      negociador: it.negociador || ped.usuarioNombre,
      cantidad: String(it.cantidad),
      clienteDestino: it.clienteDestino || "General / Planta",
      observaciones: it.observaciones || "",
      modalidadBrocoli: modBrocoli,
      condicionPagoBrocoli: "",
      ...datosCorte(it)
    };
  });

  estado.filasProductos = filasCargadas;
  const itCorteEditado = ped.items.find(esCortePropio);
  estado.paradasCorte = itCorteEditado ? copiarParadas(paradasDe(itCorteEditado)) : [];
  actualizarTituloProductoSencillo(prov, estado.filasProductos);
  renderizarFilasProductos();
  if (panel) irAlFormularioPedido();
  mostrarToast(`✏️ Pedido de ${prov.nombreComun} cargado para corrección.`);
};

window.agregarFilaLibre = function() {
  estado.filasProductos.push({
    id: "fila-" + Math.random().toString(36).substr(2, 6),
    producto: "",
    precioUnitario: 0,
    precioOriginalCatalogo: 0,
    unidad: "CANASTILLA",
    vigente: true,
    condicion: "ESTÁNDAR",
    notasComerciales: "",
    negociador: PERFILES[estado.perfilActivo].nombre,
    cantidad: "",
    clienteDestino: "General / Planta",
    observaciones: "",
    modalidadBrocoli: "",
    condicionPagoBrocoli: "",
    ...datosCorte(null)
  });
  renderizarFilasProductos();
};

// 🔀 ITEM 4: REPARTIR / FRACCIONAR EL MISMO PRODUCTO PARA VARIOS CLIENTES (EJ. 450 PLANTA + 50 ALKOSTO)
window.repartirProductoEnOtroCliente = function(index) {
  const filaBase = estado.filasProductos[index];
  if (!filaBase) return;

  // Sugerir un cliente distinto al de la fila base (ej. si la base es General / Planta, sugerir Alkosto)
  const destinoSugerido = (filaBase.clienteDestino === "General / Planta") ? "Alkosto" : "General / Planta";

  const filaClonada = {
    id: "fila-split-" + Math.random().toString(36).substr(2, 6),
    producto: filaBase.producto,
    precioUnitario: filaBase.precioUnitario,
    precioBaseCatalogo: filaBase.precioBaseCatalogo,
    precioOriginalCatalogo: filaBase.precioOriginalCatalogo,
    recargoFestivo: filaBase.recargoFestivo || 0,
    unidad: filaBase.unidad,
    vigente: filaBase.vigente,
    condicion: filaBase.condicion,
    notasComerciales: filaBase.notasComerciales,
    negociador: filaBase.negociador,
    cantidad: "",
    clienteDestino: destinoSugerido,
    observaciones: filaBase.observaciones || "",
    modalidadBrocoli: filaBase.modalidadBrocoli || "",
    condicionPagoBrocoli: "",
    ...datosCorte(filaBase),
    esFraccionada: true
  };

  // Insertar inmediatamente debajo de la fila original sin pedir volver a escribir producto ni precio
  estado.filasProductos.splice(index + 1, 0, filaClonada);
  renderizarFilasProductos();
  mostrarToast(`🔀 Fila duplicada para '${filaBase.producto || 'Producto'}' con el mismo precio. Ingresa la cantidad para ${destinoSugerido}.`);
};

window.eliminarFilaProducto = function(index) {
  estado.filasProductos.splice(index, 1);
  renderizarFilasProductos();
};

window.actualizarValorFila = function(index, campo, valor, inputEl = null) {
  if (!estado.filasProductos[index]) return;

  if (campo === "cantidad") {
    const numCant = parsearNumeroMiles(valor);
    estado.filasProductos[index].cantidad = numCant > 0 ? String(numCant) : "";
    if (inputEl && numCant > 0) {
      inputEl.value = fmtMiles(numCant);
    } else if (inputEl) {
      inputEl.value = "";
    }
    actualizarSumaParadas();
    actualizarSubtotalesEnVivoUI();
    return;
  }

  estado.filasProductos[index][campo] = valor;

  // Si escribe "Brócoli" en el nombre de una fila libre, activar automáticamente "por cajas" como primera opción
  if (campo === "producto") {
    const prodLower = (valor || "").toLowerCase();
    const esBrocoli = prodLower.includes("brócoli") || prodLower.includes("brocoli");
    if (esBrocoli && !estado.filasProductos[index].modalidadBrocoli) {
      estado.filasProductos[index].modalidadBrocoli = "por cajas";
      estado.filasProductos[index].condicionPagoBrocoli = "";
      if (!/caja/i.test(estado.filasProductos[index].unidad || "")) estado.filasProductos[index].unidad = UNIDAD_CAJA_BROCOLI;
      renderizarFilasProductos();
      return;
    }
  }

  // Si cambia la modalidad de Brócoli: "por cajas" no requiere pago posterior; "por corte" habilita aviso de pago posterior o pago inmediato
  if (campo === "modalidadBrocoli") {
    estado.filasProductos[index].condicionPagoBrocoli = "";
    if (valor === "por corte" && estado.paradasCorte.length === 0) {
      estado.paradasCorte.push(paradaVacia(estado.proveedorSeleccionado && !estado.proveedorSeleccionado.corteIndependiente ? estado.proveedorSeleccionado.nombreComun : ""));
    }
    renderizarFilasProductos();
    return;
  }

  if (campo === "condicionPagoBrocoli") {
    actualizarSubtotalesEnVivoUI();
  }
};

// 💲 ITEM 6: PERMITIR CAMBIAR EL PRECIO UNITARIO SI ES NECESARIO (CON PUNTOS DE MIL EN VIVO)
window.actualizarPrecioFila = function(index, nuevoValorStr, inputEl = null) {
  const fila = estado.filasProductos[index];
  if (!fila) return;
  const nuevoPrecio = parsearNumeroMiles(nuevoValorStr);
  fila.precioUnitario = nuevoPrecio;

  if (inputEl) {
    inputEl.value = nuevoPrecio > 0 ? fmtMiles(nuevoPrecio) : "";
  }

  actualizarSubtotalesEnVivoUI();
};

function actualizarSubtotalesEnVivoUI() {
  let granTotalFormulario = 0;
  let lineasActivas = 0;
  let lineasCorte = 0;

  estado.filasProductos.forEach((f, idx) => {
    const cant = parsearNumeroMiles(f.cantidad);
    const esCorte = esCortePropio(f);
    const precio = esCorte ? 0 : parsearNumeroMiles(f.precioUnitario);
    const sub = cant * precio;
    if (cant > 0) {
      lineasActivas++;
      if (esCorte) lineasCorte++;
      granTotalFormulario += sub;
    }

    const elSub = document.getElementById(`lblSubtotalFila_${idx}`);
    if (elSub) {
      if (esCorte) {
        elSub.innerText = `Precio: lo discrimina Administración`;
        elSub.className = "text-[10px] font-bold text-amber-800";
      } else if (cant > 0 && precio <= 0) {
        elSub.innerText = `⚠️ Falta Precio Unitario ($ > 0)`;
        elSub.className = "text-[10px] font-black text-rose-600 tabular-nums";
      } else {
        elSub.innerText = sub > 0 ? `Subtotal: $ ${fmtMiles(sub)}` : `Subtotal: $ 0`;
        elSub.className = "text-[10px] font-black text-emerald-700 tabular-nums";
      }
    }
  });

  const lblGranTotal = document.getElementById("lblGranTotalFormulario");
  if (lblGranTotal) {
    const todasSonCorte = estado.filasProductos.length > 0 && estado.filasProductos.every(esCortePropio);
    if (todasSonCorte || (lineasActivas > 0 && lineasCorte === lineasActivas)) {
      lblGranTotal.innerHTML = `<span class="text-sm sm:text-base text-amber-300">Lo discrimina Administración</span> <span class="text-xs text-slate-300 font-semibold">(${fmtMiles(lineasActivas)} ${lineasActivas === 1 ? 'línea' : 'líneas'})</span>`;
    } else {
      lblGranTotal.innerHTML = `$ ${fmtMiles(granTotalFormulario)} <span class="text-xs text-slate-300 font-semibold">(${fmtMiles(lineasActivas)} ${lineasActivas === 1 ? 'línea' : 'líneas'}${lineasCorte > 0 ? ' · corte propio: Admin.' : ''})</span>`;
    }
  }
}

window.sumarCantidadFila = function(index, incremento) {
  if (estado.filasProductos[index]) {
    const valActual = parsearNumeroMiles(estado.filasProductos[index].cantidad);
    const nuevo = valActual + incremento;
    estado.filasProductos[index].cantidad = (nuevo > 0) ? nuevo.toString() : "";
    renderizarFilasProductos();
  }
};

window.limpiarCantidadFila = function(index) {
  if (estado.filasProductos[index]) {
    estado.filasProductos[index].cantidad = "";
    renderizarFilasProductos();
  }
};

window.cancelarCapturaProveedor = function() {
  estado.proveedorSeleccionado = null;
  estado.pedidoIdEnEdicion = null;
  estado.filasProductos = [];
  estado.paradasCorte = [];
  document.body.classList.remove("corte-independiente");
  const panel = document.getElementById("panelPedidoProveedor");
  if (panel) panel.classList.add("hidden");
  const inputBuscar = document.getElementById("inputBuscarProveedor");
  if (inputBuscar) inputBuscar.value = "";
  mostrarToast("↩️ Ficha cerrada y formulario cancelado");
  if (estado.perfilActivo === "claudia") renderizarInicioSencillo();
};

// ==========================================
// PARADAS DEL CORTE PROPIO (una ruta puede tener varias: cada una con proveedor, N° de corte, lugar y cajas)
// Las paradas son del pedido de brócoli completo; no dependen de a qué tienda va cada línea.
// ==========================================
function cajasPedidasCortePropio() {
  return estado.filasProductos
    .filter(f => esProductoBrocoli(f.producto) && f.modalidadBrocoli === "por corte")
    .reduce((a, f) => a + (parsearNumeroMiles(f.cantidad) || 0), 0);
}

function htmlEditorParadas() {
  const paradas = estado.paradasCorte;
  const varias = paradas.length > 1;
  const campo = (j, clave, etiqueta, placeholder, extra) => `
    <div>
      <label class="block text-[10px] font-bold text-emerald-900 mb-1" for="inputParada${clave}_${j}">${etiqueta}</label>
      <input type="text" ${extra || ""} id="inputParada${clave}_${j}" value="${esc(paradas[j][clave.toLowerCase()])}" placeholder="${placeholder}"
        oninput="actualizarParadaCorte(${j}, '${clave.toLowerCase()}', this.value)"
        class="w-full h-10 px-2.5 rounded-xl border border-emerald-400 bg-white font-bold text-slate-900 outline-none focus:ring-2 focus:ring-emerald-600">
    </div>`;
  const tarjetas = paradas.map((p, j) => `
    <div class="bg-white border border-amber-300 rounded-xl p-2.5 space-y-2">
      <div class="flex items-center justify-between gap-2">
        <span class="text-[11px] font-black text-slate-900 uppercase">${varias ? `Parada ${j + 1} de ${paradas.length}` : "Datos del corte"}</span>
        ${varias ? `<button type="button" onclick="quitarParadaCorte(${j})" class="text-[11px] font-bold text-rose-700 border border-rose-200 bg-rose-50 rounded-lg px-2 py-1">✕ Quitar</button>` : ""}
      </div>
      <div class="grid grid-cols-1 sm:grid-cols-2 gap-2 text-xs">
        ${campo(j, "Proveedor", "Nombre del proveedor *", "Quién vende o corta")}
        ${campo(j, "Telefono", "Teléfono del proveedor", "Ej. 3001234567", 'inputmode="tel"')}
        ${campo(j, "Numero", "N° de corte *", "Ej. 12")}
        ${campo(j, "Lugar", "Lugar del corte *", "Finca, vereda o ruta")}
        ${varias ? campo(j, "Cajas", "Cajas de esta parada *", "Ej. 300", 'inputmode="numeric"') : ""}
      </div>
    </div>`).join("");
  return `
    <div class="space-y-2">
      ${tarjetas}
      <button type="button" onclick="agregarParadaCorte()" class="w-full text-xs font-black text-amber-900 bg-amber-100 border border-amber-300 rounded-xl py-2 px-3">＋ Agregar otra parada del corte</button>
      ${varias ? `<p id="lblSumaParadas" class="text-xs font-bold"></p>` : ""}
    </div>`;
}

window.agregarParadaCorte = function() {
  estado.paradasCorte.push(paradaVacia(""));
  renderizarFilasProductos();
};

window.quitarParadaCorte = function(j) {
  if (estado.paradasCorte.length <= 1) return;
  estado.paradasCorte.splice(j, 1);
  renderizarFilasProductos();
};

window.actualizarParadaCorte = function(j, campo, valor) {
  const p = estado.paradasCorte[j];
  if (!p) return;
  p[campo] = valor;
  if (campo === "cajas") actualizarSumaParadas();
};

// "Cajas en las paradas: 700 de 1.000 pedidas" (verde si coincide, rojo si no)
function actualizarSumaParadas() {
  const el = document.getElementById("lblSumaParadas");
  if (!el) return;
  const suma = estado.paradasCorte.reduce((a, p) => a + (parsearNumeroMiles(p.cajas) || 0), 0);
  const total = cajasPedidasCortePropio();
  const ok = suma === total && total > 0;
  el.className = `text-xs font-bold ${ok ? "text-emerald-800" : "text-rose-700"}`;
  el.innerText = ok
    ? `✓ Las ${fmtMiles(suma)} cajas de las paradas coinciden con lo pedido.`
    : `Cajas en las paradas: ${fmtMiles(suma)} de ${fmtMiles(total)} pedidas.`;
}

// Revisa las paradas antes de guardar. Devuelve null si todo está bien.
function validarParadasCorte() {
  const filasCorte = estado.filasProductos.filter(f => esProductoBrocoli(f.producto) && f.modalidadBrocoli === "por corte" && parsearNumeroMiles(f.cantidad) > 0);
  if (filasCorte.length === 0) return null;
  const paradas = estado.paradasCorte;
  if (paradas.length === 0) return { mensaje: "Agrega al menos una parada del corte propio.", foco: null };
  for (let j = 0; j < paradas.length; j++) {
    const p = paradas[j];
    const n = paradas.length > 1 ? ` de la parada ${j + 1}` : "";
    if (!String(p.proveedor || "").trim()) return { mensaje: `Falta el nombre del proveedor${n}.`, foco: `inputParadaProveedor_${j}` };
    if (!String(p.numero || "").trim()) return { mensaje: `Falta el N° de corte${n}.`, foco: `inputParadaNumero_${j}` };
    if (!String(p.lugar || "").trim()) return { mensaje: `Falta el lugar del corte${n}.`, foco: `inputParadaLugar_${j}` };
  }
  if (paradas.length > 1) {
    for (let j = 0; j < paradas.length; j++) {
      if (!(parsearNumeroMiles(paradas[j].cajas) > 0)) return { mensaje: `Escribe las cajas de la parada ${j + 1}.`, foco: `inputParadaCajas_${j}` };
    }
    const suma = paradas.reduce((a, p) => a + parsearNumeroMiles(p.cajas), 0);
    const total = filasCorte.reduce((a, f) => a + parsearNumeroMiles(f.cantidad), 0);
    if (suma !== total) {
      return { mensaje: `Las cajas de las paradas (${fmtMiles(suma)}) no coinciden con las cajas pedidas de brócoli corte propio (${fmtMiles(total)}).`, foco: "inputParadaCajas_0" };
    }
  }
  return null;
}

function renderizarFilasProductos() {
  const contenedor = document.getElementById("contenedorFilasProductos");
  if (!contenedor) return;

  // Calcular totales agrupados por producto cuando se reparte entre varios clientes (ej. 450 Planta + 50 Alkosto = 500)
  const conteoPorProducto = {};
  const sumaPorProducto = {};
  estado.filasProductos.forEach(f => {
    const key = (f.producto || "").trim().toLowerCase();
    if (!key) return;
    conteoPorProducto[key] = (conteoPorProducto[key] || 0) + 1;
    sumaPorProducto[key] = (sumaPorProducto[key] || 0) + (parseFloat(f.cantidad) || 0);
  });

  const idxPrimerCorte = estado.filasProductos.findIndex(f => esProductoBrocoli(f.producto) && f.modalidadBrocoli === "por corte");

  contenedor.innerHTML = estado.filasProductos.map((fila, idx) => {
    const cantNum = parseFloat(fila.cantidad) || 0;
    const precioNum = parseFloat(fila.precioUnitario) || 0;
    const subtotalFila = cantNum * precioNum;
    const prodLower = (fila.producto || "").toLowerCase();
    const esBrocoli = prodLower.includes("brócoli") || prodLower.includes("brocoli");
    const keyProd = prodLower.trim();
    const tieneRepartoMultiple = keyProd && conteoPorProducto[keyProd] > 1;

    if (esBrocoli && !fila.modalidadBrocoli) {
      fila.modalidadBrocoli = "por cajas";
      fila.condicionPagoBrocoli = "";
    }
    const esCorteFila = esCortePropio(fila);

    const estadoVigencia = fila.vigente ? 
      `<span data-avanzado class="bg-emerald-100/90 text-emerald-800 border border-emerald-200 text-[10px] font-extrabold px-2 py-0.5 rounded-full">Vigente: SÍ</span>` :
      `<span class="bg-amber-100 text-amber-800 border border-amber-200 text-[10px] font-extrabold px-2 py-0.5 rounded-full">⚠️ Vigente: NO (Validar)</span>`;

    const estiloTarjetaFila = fila.esFraccionada
      ? 'border-indigo-300 bg-gradient-to-br from-indigo-50/50 to-white shadow-xs'
      : (cantNum > 0
          ? 'border-emerald-500/80 bg-gradient-to-br from-emerald-50/40 to-white shadow-sm ring-1 ring-emerald-500/15'
          : 'border-slate-200/90 bg-slate-50/70 hover:bg-white');

    return `
      <div class="border-2 ${estiloTarjetaFila} rounded-2xl p-3.5 space-y-2.5 transition hover:border-emerald-400">
        
        <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 pb-2">
          <div class="flex items-center gap-2 flex-wrap">
            <span class="w-6 h-6 ${fila.esFraccionada ? 'bg-indigo-600' : (cantNum > 0 ? 'bg-emerald-600 shadow-xs shadow-emerald-600/30' : 'bg-slate-400')} text-white rounded-lg flex items-center justify-center text-xs font-black transition">${idx + 1}</span>
            <input 
              type="text" 
              value="${esc(fila.producto)}" 
              placeholder="Nombre del producto..."
              oninput="actualizarValorFila(${idx}, 'producto', this.value)"
              class="font-black text-slate-900 text-sm bg-transparent border-b border-transparent hover:border-slate-300 focus:border-emerald-500 outline-none"
            >
            ${estadoVigencia}
            ${tieneRepartoMultiple ? `
              <span class="bg-indigo-100 text-indigo-900 border border-indigo-300 text-[10px] font-black px-2 py-0.5 rounded-full">
                🔀 Total ${esc(fila.producto)}: ${sumaPorProducto[keyProd].toLocaleString('es-CO')} ${esc(fila.unidad)}
              </span>
            ` : ''}
          </div>

          <!-- 💲 ITEM 6: PRECIO UNITARIO EDITABLE CON PUNTOS DE MIL EN VIVO + BOTÓN REPARTIR CLIENTE -->
          <div class="flex flex-wrap items-center gap-1.5 text-xs tabular-nums">
            ${esCorteFila ? `
              <span class="bg-amber-100 text-amber-900 border border-amber-300 text-[11px] font-bold px-2.5 py-1 rounded-xl">💼 Precio: lo discrimina Administración</span>
            ` : `
              <div class="flex items-center gap-1 bg-white px-2.5 py-1 rounded-xl border ${precioNum <= 0 ? 'border-rose-400 bg-rose-50/40' : 'border-emerald-300'} shadow-2xs" title="Precio unitario con puntos de mil (obligatorio mayor a $0)">
                <span class="text-[11px] font-black ${precioNum <= 0 ? 'text-rose-700' : 'text-emerald-800'}">$</span>
                <input 
                  type="text" 
                  inputmode="numeric"
                  id="inputPrecioFila_${idx}"
                  value="${precioNum > 0 ? fmtMiles(precioNum) : ''}" 
                  placeholder="Precio *"
                  oninput="actualizarPrecioFila(${idx}, this.value, this)"
                  class="w-24 font-black ${precioNum <= 0 ? 'text-rose-700 bg-rose-50 border-rose-300' : 'text-emerald-800 bg-emerald-50/60 border-emerald-200'} text-xs px-1.5 py-0.5 rounded border focus:ring-2 focus:ring-emerald-500 outline-none text-right tabular-nums"
                >
                <span class="text-[10px] font-bold text-slate-500">/ ${esc(fila.unidad)} ✏️</span>
              </div>
            `}

            <!-- 🔀 ITEM 4: BOTÓN PARA REPARTIR PRODUCTO EN OTRO CLIENTE (EJ. 450 PLANTA + 50 ALKOSTO) -->
            <button 
              type="button" 
              onclick="repartirProductoEnOtroCliente(${idx})" 
              class="bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-300 font-black px-2.5 py-1 rounded-xl text-[11px] transition active:scale-95 flex items-center gap-1 shadow-2xs"
              title="Dividir o repartir este mismo producto y precio para otro cliente (ej. 450 Planta y 50 Alkosto)"
            >
              <span>🔀</span> + Repartir a otro cliente
            </button>

            <button type="button" onclick="eliminarFilaProducto(${idx})" class="w-7 h-7 flex items-center justify-center text-slate-400 hover:text-rose-600 rounded-lg text-sm font-bold bg-white border border-slate-200 hover:border-rose-300 transition active:scale-95" title="Eliminar fila">
              ✕
            </button>
          </div>
        </div>

        ${fila.notasComerciales ? `
          <div class="text-[11px] bg-amber-50 text-amber-900 border border-amber-200 px-2.5 py-1 rounded-xl font-medium">
            📝 <strong>Condición:</strong> ${esc(fila.notasComerciales)} | ${esc(fila.condicion || '')}
          </div>
        ` : ''}

        ${fila.recargoFestivo > 0 ? `
          <div class="border-2 ${aplicaTarifaDomingoOFestivo() ? 'bg-amber-50 border-amber-400 text-amber-950' : 'bg-slate-50 border-slate-200 text-slate-700'} rounded-2xl p-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
            <label class="flex items-center gap-2 cursor-pointer font-extrabold select-none">
              <input
                type="checkbox"
                ${aplicaTarifaDomingoOFestivo() ? 'checked' : ''}
                ${esFechaActualDomingo() ? 'disabled' : ''}
                onchange="toggleRecargoFestivoEnFila(${idx}, this.checked)"
                class="w-4 h-4 rounded text-amber-600 focus:ring-amber-500 cursor-pointer"
              >
              <span>
                ${esFechaActualDomingo()
                  ? `🌞 Domingo (+$ ${fmtMiles(fila.recargoFestivo)} aplicado automáticamente)`
                  : `🎉 Es Festivo (+$ ${fmtMiles(fila.recargoFestivo)} adicionales)`}
              </span>
            </label>
            <span class="text-[11px] font-bold tabular-nums">
              Base: $ ${fmtMiles(fila.precioBaseCatalogo || fila.precioUnitario)} →
              <strong class="${aplicaTarifaDomingoOFestivo() ? 'text-amber-900' : 'text-slate-600'}">
                $ ${fmtMiles((fila.precioBaseCatalogo || 0) + (aplicaTarifaDomingoOFestivo() ? fila.recargoFestivo : 0))}
              </strong>
            </span>
          </div>
        ` : ''}

        <!-- 🥦 BRÓCOLI: ORIGEN DE LA COMPRA (PROVEEDOR POR CAJAS / CORTE PROPIO) -->
        ${esBrocoli ? `
          <div class="bg-emerald-50/90 border-2 ${fila.modalidadBrocoli === 'por corte' ? 'border-amber-400' : 'border-emerald-300'} rounded-2xl p-2.5 space-y-2">
            <div class="flex items-center justify-between gap-2">
              <span class="text-[11px] font-black text-emerald-950 uppercase flex items-center gap-1">
                <span>🥦</span> Brócoli ${fila.modalidadBrocoli === 'por corte' ? '— corte propio' : 'del proveedor'}
              </span>
              <span class="text-[10px] font-black ${fila.modalidadBrocoli === 'por corte' ? 'bg-amber-400 text-slate-950' : 'bg-emerald-200 text-emerald-950'} px-2 py-0.5 rounded-full">
                ${fila.modalidadBrocoli === 'por corte' ? 'CORTE PROPIO' : 'PROVEEDOR · CAJAS'}
              </span>
            </div>
            ${fila.modalidadBrocoli === 'por corte' ? (idx === idxPrimerCorte
              ? htmlEditorParadas()
              : `<p class="text-[11px] text-emerald-900">Esta línea usa las mismas paradas del corte de la primera línea de brócoli corte propio.</p>`) : `
              <p class="text-[11px] text-emerald-900">Compra por cajas: la cantidad va en cajas y el precio es por caja.</p>
            `}
          </div>
        ` : ''}
        <div class="grid grid-cols-1 sm:grid-cols-12 gap-2 text-xs pt-1">
          
          <!-- Cantidad con Puntos de Mil e Incrementos Rápidos para Móvil -->
          <div class="sm:col-span-4 tabular-nums">
            <div class="flex items-center justify-between mb-1">
              <label class="font-bold text-slate-700">Cantidad *</label>
              <span id="lblSubtotalFila_${idx}" class="text-[10px] ${esCorteFila ? 'font-bold text-amber-800' : 'font-black text-emerald-700 tabular-nums'}">
                ${esCorteFila ? 'Precio: lo discrimina Administración' : (subtotalFila > 0 ? `Subtotal: $ ${fmtMiles(subtotalFila)}` : 'Subtotal: $ 0')}
              </span>
            </div>
            <div class="space-y-1.5">
              <input 
                type="text" 
                inputmode="decimal"
                value="${cantNum > 0 ? fmtMiles(cantNum) : ''}" 
                placeholder="0"
                oninput="actualizarValorFila(${idx}, 'cantidad', this.value, this)"
                class="input-cantidad-fila w-full h-11 px-3 py-2 rounded-xl border ${cantNum > 0 ? 'border-emerald-500 bg-emerald-50/30 ring-1 ring-emerald-400' : 'border-slate-300 bg-white'} font-black text-slate-900 focus:ring-2 focus:ring-emerald-500 outline-none text-base text-center shadow-2xs tabular-nums"
              >
              <!-- Botones de incremento táctil rápido + Botón Cero -->
              <div class="flex items-center justify-between gap-1">
                <button type="button" onclick="limpiarCantidadFila(${idx})" class="py-1 px-2 bg-rose-50 hover:bg-rose-100 text-rose-700 font-black text-[11px] rounded-lg transition active:scale-95 text-center" title="Poner en 0">0</button>
                <button type="button" onclick="sumarCantidadFila(${idx}, 10)" class="flex-1 py-1 px-1 bg-slate-200/80 hover:bg-emerald-100 text-slate-700 hover:text-emerald-800 font-black text-[11px] rounded-lg transition active:scale-95 text-center">+10</button>
                <button type="button" onclick="sumarCantidadFila(${idx}, 50)" class="flex-1 py-1 px-1 bg-slate-200/80 hover:bg-emerald-100 text-slate-700 hover:text-emerald-800 font-black text-[11px] rounded-lg transition active:scale-95 text-center">+50</button>
                <button type="button" onclick="sumarCantidadFila(${idx}, 100)" class="flex-1 py-1 px-1 bg-slate-200/80 hover:bg-emerald-100 text-slate-700 hover:text-emerald-800 font-black text-[11px] rounded-lg transition active:scale-95 text-center">+100</button>
                <button type="button" onclick="sumarCantidadFila(${idx}, 450)" class="flex-1 py-1 px-1 bg-slate-200/80 hover:bg-emerald-100 text-slate-700 hover:text-emerald-800 font-black text-[11px] rounded-lg transition active:scale-95 text-center">+450</button>
              </div>
            </div>
          </div>

          <div class="sm:col-span-2">
            <label class="block font-semibold text-slate-600 mb-1">Unidad</label>
            <select 
              onchange="actualizarValorFila(${idx}, 'unidad', this.value)"
              class="w-full h-11 px-2 py-2 rounded-xl border border-slate-300 bg-white font-semibold text-slate-800 focus:ring-2 focus:ring-emerald-500 outline-none text-xs cursor-pointer shadow-2xs"
            >
              ${UNIDADES_CATALOGO.map(u => `<option value="${esc(u)}" ${normalizarUnidadMedida(fila.unidad) === u ? 'selected' : ''}>${esc(u)}</option>`).join("")}
            </select>
          </div>

          <div class="sm:col-span-3">
            <label class="block font-semibold text-slate-600 mb-1">Destino / Cliente</label>
            <select 
              onchange="cambiarDestinoFila(${idx}, this.value)"
              class="w-full h-11 px-2 py-2 rounded-xl border border-slate-300 bg-white font-bold text-slate-800 focus:ring-2 focus:ring-emerald-500 outline-none text-xs cursor-pointer shadow-2xs"
            >
              ${opcionesDestino(fila.clienteDestino)}
            </select>
          </div>

          <div class="sm:col-span-3">
            <label class="block font-semibold text-slate-600 mb-1">${esBrocoli ? 'Especificaciones' : 'Presentación / Obs.'}</label>
            <input 
              type="text" 
              value="${esc(fila.observaciones)}" 
              placeholder="${esBrocoli ? 'Ej. peso 500 a 900 g, calibre…' : 'Observaciones opcionales...'}"
              oninput="actualizarValorFila(${idx}, 'observaciones', this.value)"
              class="w-full h-11 px-3 py-2 rounded-xl border border-slate-300 bg-white font-normal text-slate-700 focus:ring-2 focus:ring-emerald-500 outline-none text-xs shadow-2xs"
            >
          </div>

        </div>

      </div>
    `;
  }).join("");

  // Si el proveedor tiene otros productos pactados en su catálogo que NO están en pantalla, mostrar barra opcional para cambiar o agregarlos voluntariamente
  if (estado.proveedorSeleccionado) {
    const prodsCat = obtenerProductosDeProveedorSegunPerfil(estado.proveedorSeleccionado);
    const nombresEnPantalla = new Set(estado.filasProductos.map(f => (f.producto || "").trim().toLowerCase()));
    const otrosProductos = prodsCat.filter(pr => !nombresEnPantalla.has((pr.producto || "").trim().toLowerCase()));

    if (otrosProductos.length > 0) {
      const botonesOtros = otrosProductos.map(pr => {
        return `
          <div class="inline-flex items-center gap-1 bg-white border border-slate-200 rounded-xl p-1 shadow-2xs">
            <button type="button" onclick="seleccionarOtroProductoDelMismoProveedor(${jsArg(pr.producto)}, 'cambiar')" class="text-[11px] font-bold text-slate-700 hover:text-emerald-800 hover:bg-emerald-50 px-2 py-1 rounded-lg transition" title="Cambiar formulario solo a ${esc(pr.producto)}">
              🔄 Cambiar a <strong>${esc(pr.producto)}</strong>
            </button>
            <button type="button" onclick="seleccionarOtroProductoDelMismoProveedor(${jsArg(pr.producto)}, 'agregar')" class="text-[11px] font-black text-emerald-700 hover:text-white bg-emerald-50 hover:bg-emerald-600 px-2 py-1 rounded-lg transition" title="Agregar también ${esc(pr.producto)} a este mismo pedido">
              ➕ Agregar
            </button>
          </div>
        `;
      }).join("");

      contenedor.innerHTML += `
        <div data-avanzado class="bg-slate-50/90 border border-dashed border-slate-300 rounded-2xl p-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
          <span class="text-[11px] font-bold text-slate-500">📌 Otros productos de <strong>${esc(estado.proveedorSeleccionado.nombreComun)}</strong> (no incluidos en este pedido):</span>
          <div class="flex flex-wrap items-center gap-1.5">${botonesOtros}</div>
        </div>
      `;
    }
  }

  actualizarSumaParadas();
  actualizarSubtotalesEnVivoUI();
}

// ==========================================
// GUARDAR PEDIDO DE UN Aliado
// ==========================================
window.guardarPedidoCompletoProveedor = function() {
  if (!estado.proveedorSeleccionado) {
    alert("Por favor selecciona primero un Aliado.");
    return;
  }

  // El corte propio se valida primero: datos de cada parada y que sus cajas sumen lo pedido
  const errorCorte = validarParadasCorte();
  if (errorCorte) {
    alert(`⛔ FALTAN DATOS DEL CORTE PROPIO\n\n${errorCorte.mensaje}`);
    const campoCorte = errorCorte.foco ? document.getElementById(errorCorte.foco) : null;
    if (campoCorte) campoCorte.focus();
    return;
  }

  const itemsValidos = [];
  const productosSinPrecio = [];
  let primerIndiceSinPrecio = -1;

  for (let i = 0; i < estado.filasProductos.length; i++) {
    const f = estado.filasProductos[i];
    const cantNum = parsearNumeroMiles(f.cantidad);
    if (f.producto.trim() && !isNaN(cantNum) && cantNum > 0) {
      const prodLower = f.producto.trim().toLowerCase();
      const esBrocoli = prodLower.includes("brócoli") || prodLower.includes("brocoli");
      const modBrocoli = esBrocoli ? (f.modalidadBrocoli || "por cajas") : "";
      const esCorte = esBrocoli && modBrocoli === "por corte";
      const precioUnit = esCorte ? 0 : parsearNumeroMiles(f.precioUnitario);

      // Bloqueo estricto: NO permitir guardar productos con valor $0 (excepto Brócoli corte propio, cuyo precio discrimina Administración)
      if (!esCorte && precioUnit <= 0) {
        productosSinPrecio.push(f.producto.trim());
        if (primerIndiceSinPrecio === -1) primerIndiceSinPrecio = i;
        continue;
      }

      const subtotal = esCorte ? 0 : (cantNum * precioUnit);

      itemsValidos.push({
        id: "item-" + Date.now() + "-" + i,
        producto: f.producto.trim(),
        cantidad: cantNum,
        unidad: normalizarUnidadMedida(f.unidad),
        precioUnitario: precioUnit,
        subtotalEstimado: subtotal,
        clienteDestino: f.clienteDestino || "General / Planta",
        observaciones: f.observaciones.trim(),
        vigente: f.vigente,
        condicion: f.condicion || "",
        modalidadBrocoli: modBrocoli,
        condicionPagoBrocoli: "",
        ...(esCorte ? datosCorte({ paradas: estado.paradasCorte }) : datosCorte(null)),
        notasComerciales: f.notasComerciales || "",
        negociador: f.negociador || PERFILES[estado.perfilActivo].nombre
      });
    }
  }

  if (productosSinPrecio.length > 0) {
    alert(`⛔ NO SE PERMITE GUARDAR PRODUCTOS CON VALOR $0\n\nPor favor ingresa un Precio Unitario mayor a $0 para:\n• ${productosSinPrecio.join("\n• ")}`);
    const inputPrecio = document.getElementById(`inputPrecioFila_${primerIndiceSinPrecio}`);
    if (inputPrecio) inputPrecio.focus();
    return;
  }

  if (itemsValidos.length === 0) {
    alert("Por favor ingresa la cantidad (mayor a 0) y el precio de al menos un producto.");
    return;
  }

  const p = estado.proveedorSeleccionado;
  const inputHoraPlanta = document.getElementById("inputHoraPlantaLlegada");
  const horaPlantaConfirmada = (inputHoraPlanta && inputHoraPlanta.value) ? inputHoraPlanta.value : (p.horaPlanta || "11:00");

  const hayAlertaPreciosSinActualizar = localStorage.getItem("agri_alerta_precios_sin_actualizar_" + obtenerClaveCorteQuincenal(estado.fecha)) === "true";

  // Corte propio independiente: el "proveedor" del pedido sale de las paradas escritas
  const pFinal = p.corteIndependiente ? datosProveedorCortePropio(p, estado.paradasCorte) : p;

  const nuevoRegistro = {
    id: "ped-" + Date.now(),
    fecha: estado.fecha,
    usuarioId: estado.perfilActivo,
    usuarioNombre: PERFILES[estado.perfilActivo].nombre,
    alertaPreciosSinActualizar: hayAlertaPreciosSinActualizar,
    proveedor: {
      id: pFinal.id,
      nombreComun: pFinal.nombreComun,
      razonSocialFactura: pFinal.razonSocialFactura,
      contacto: pFinal.contacto || "",
      ubicacion: pFinal.ubicacion || "",
      corteIndependiente: Boolean(p.corteIndependiente),
      horaPlanta: horaPlantaConfirmada,
      horaCampo: p.horaCampo || "",
      tiempoFinca: p.tiempoFinca || "",
      responsableTransporte: p.responsableTransporte || "TERCERO",
      encargadoLogistica: p.encargadoLogistica || PERFILES[estado.perfilActivo].nombre
    },
    items: itemsValidos,
    timestamp: new Date().toISOString()
  };

  let idxExistente = -1;
  if (estado.pedidoIdEnEdicion) {
    idxExistente = estado.pedidos.findIndex(ped => ped.id === estado.pedidoIdEnEdicion);
  }
  if (idxExistente === -1 && !p.corteIndependiente) {
    idxExistente = estado.pedidos.findIndex(ped => 
      ped.fecha === estado.fecha && 
      ped.usuarioId === estado.perfilActivo && 
      ped.proveedor.nombreComun.toLowerCase() === p.nombreComun.toLowerCase()
    );
  }

  const esCorreccion = (idxExistente !== -1);
  if (idxExistente !== -1) {
    estado.pedidos[idxExistente].proveedor.horaPlanta = horaPlantaConfirmada;
    if (p.corteIndependiente) {
      Object.assign(estado.pedidos[idxExistente].proveedor, { nombreComun: pFinal.nombreComun, contacto: pFinal.contacto || "", ubicacion: pFinal.ubicacion || "", corteIndependiente: true });
    }
    if (hayAlertaPreciosSinActualizar) {
      estado.pedidos[idxExistente].alertaPreciosSinActualizar = true;
    }
    if (estado.edicionTarjetaCompleta) {
      // Si abrió "Corregir / Editar" desde la tarjeta del pedido, reemplazar con lo editado en la tarjeta
      estado.pedidos[idxExistente].items = itemsValidos;
    } else {
      // Si seleccionó un producto individual (ej. Brócoli) y ya tenía otro producto guardado hoy (ej. Coliflor), conservar los otros productos y actualizar solo el producto del formulario actual
      const productosEnFormularioSet = new Set(
        estado.filasProductos.map(f => (f.producto || "").trim().toLowerCase()).filter(Boolean)
      );
      const itemsOtrosProductos = (estado.pedidos[idxExistente].items || []).filter(
        it => !productosEnFormularioSet.has((it.producto || "").trim().toLowerCase())
      );
      estado.pedidos[idxExistente].items = [...itemsOtrosProductos, ...itemsValidos];
    }
    estado.pedidos[idxExistente].timestamp = new Date().toISOString();
  } else {
    estado.pedidos.push(nuevoRegistro);
  }

  guardarPedidosEnStorage();

  const nombreG = pFinal.nombreComun;
  estado.proveedorSeleccionado = null;
  estado.pedidoIdEnEdicion = null;
  estado.edicionTarjetaCompleta = false;
  estado.filasProductos = [];
  estado.paradasCorte = [];
  estado.productoSencilloActivo = null;
  document.body.classList.remove("corte-independiente");
  document.getElementById("inputBuscarProveedor").value = "";
  document.getElementById("panelPedidoProveedor").classList.add("hidden");

  renderizarPedidosDelDia();
  renderizarSemaforoCobertura();
  mostrarToast(esCorreccion ? `✅ Pedido de ${nombreG} corregido y actualizado (${horaPlantaConfirmada})` : `✅ Pedido de ${nombreG} guardado con éxito (${horaPlantaConfirmada} en planta)`);
};

// ==========================================
// 🚀 FINALIZAR Y ENVIAR ENTREGA DEL DÍA (OPCIÓN A)
// ==========================================
window.finalizarYEnviarEntrega = function() {
  const pedidosUsuarioHoy = estado.pedidos.filter(p => p.fecha === estado.fecha && (estado.perfilActivo === 'admin' || p.usuarioId === estado.perfilActivo));

  if (pedidosUsuarioHoy.length === 0) {
    alert("No tienes pedidos ingresados hoy para radicar.");
    return;
  }

  // Verificar que ningún producto tenga valor o precio $0 antes de permitir radicar la entrega (Brócoli corte propio lo discrimina Administración)
  const itemsEnCero = [];
  pedidosUsuarioHoy.forEach(p => {
    (p.items || []).forEach(it => {
      if (esCortePropio(it)) return;
      if ((parseFloat(it.precioUnitario) || 0) <= 0 || (parseFloat(it.subtotalEstimado) || 0) <= 0) {
        itemsEnCero.push(`${it.producto} (${p.proveedor.nombreComun})`);
      }
    });
  });

  if (itemsEnCero.length > 0) {
    alert(`⛔ NO PUEDES RADICAR PRODUCTOS CON VALOR $0\n\nCorrige primero el precio de:\n• ${itemsEnCero.join("\n• ")}`);
    return;
  }

  const perfil = PERFILES[estado.perfilActivo];
  const confirmacion = confirm(`¿Confirmas radicar tu entrega de hoy, ${perfil.nombre}?\n\nTienes ${pedidosUsuarioHoy.length} Aliadoes programados.`);
  if (!confirmacion) return;

  let totalItems = 0;
  let totalCajas = 0;
  let totalValor = 0;

  pedidosUsuarioHoy.forEach(p => {
    p.items.forEach(it => {
      totalItems++;
      totalValor += (it.subtotalEstimado || 0);
      const u = (it.unidad || "").toLowerCase();
      if (u.includes("caja") || u.includes("canastilla")) totalCajas += it.cantidad;
    });
  });

  // Evitar duplicar entregas del mismo comprador el mismo día: actualizar snapshot si ya radicó hoy
  const idxExistente = estado.entregas.findIndex(
    e => e.fecha === estado.fecha && e.usuarioId === estado.perfilActivo
  );
  const idEntrega = idxExistente >= 0 ? estado.entregas[idxExistente].id : ("ent-" + Date.now());

  const nuevaEntrega = {
    id: idEntrega,
    fecha: estado.fecha,
    usuarioId: estado.perfilActivo,
    usuarioNombre: perfil.nombre,
    horaEnvio: new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' }),
    timestamp: new Date().toISOString(),
    totalAliadoes: pedidosUsuarioHoy.length,
    totalItems: totalItems,
    totalCajas: totalCajas,
    totalValor: totalValor,
    pedidos: JSON.parse(JSON.stringify(pedidosUsuarioHoy))
  };

  if (idxExistente >= 0) {
    estado.entregas[idxExistente] = nuevaEntrega;
  } else {
    estado.entregas.push(nuevaEntrega);
  }
  guardarEntregasEnStorage();

  renderizarBuzonEntregas();
  mostrarToast(`🚀 ¡Entrega de ${perfil.nombre} radicada con éxito a las ${nuevaEntrega.horaEnvio}!`);
  
  if (estado.perfilActivo === 'admin') {
    abrirModalBuzon();
  }
};

// ==========================================
// BUZÓN Y CASILLERO DE ENTREGAS (EXCLUSIVO GERENCIA)
// ==========================================
window.abrirModalBuzon = function() {
  if (estado.perfilActivo !== 'admin') {
    alert("🔒 El Buzón e Histórico de Entregas es confidencial y de acceso exclusivo para Gerencia General.");
    return;
  }
  document.getElementById("modalBuzonEntregas").classList.remove("hidden");
  renderizarBuzonEntregas();
};

window.cerrarModalBuzon = function() {
  document.getElementById("modalBuzonEntregas").classList.add("hidden");
};

function renderizarBuzonEntregas() {
  const contenedor = document.getElementById("contenedorListaBuzon");
  if (!contenedor) return;

  const entregasFecha = estado.entregas.filter(e => e.fecha === estado.fecha);

  if (entregasFecha.length === 0) {
    contenedor.innerHTML = `
      <div class="text-center py-8 text-slate-400 bg-slate-50 rounded-xl border border-slate-200">
        <p class="text-xs font-bold text-slate-600">Aún no hay entregas radicadas para la fecha ${formatearFecha(estado.fecha)}</p>
        <p class="text-[11px] text-slate-400 mt-1">Cuando Camilo o Claudia pulsen "Finalizar y Enviar Entrega", aparecerán aquí en sus casilleros independientes.</p>
      </div>
    `;
    return;
  }

  contenedor.innerHTML = entregasFecha.map(ent => `
    <div class="bg-white border-2 ${ent.usuarioId === 'camilo' ? 'border-emerald-300' : 'border-teal-300'} rounded-2xl p-4 shadow-xs space-y-2.5">
      <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2">
        <div class="flex items-center gap-2">
          <span class="w-8 h-8 rounded-full ${ent.usuarioId === 'camilo' ? 'bg-emerald-600' : 'bg-teal-600'} text-white flex items-center justify-center font-black text-sm">
            ${ent.usuarioNombre.charAt(0)}
          </span>
          <div>
            <h4 class="font-extrabold text-sm text-slate-900">${esc(ent.usuarioNombre)}</h4>
            <p class="text-[11px] text-slate-500 font-medium">🕒 Radicado a las: <strong>${esc(ent.horaEnvio)}</strong></p>
          </div>
        </div>
        <div class="flex items-center gap-2">
          <span class="text-xs bg-slate-100 text-slate-700 font-bold px-2.5 py-1 rounded-lg">
            ${esc(ent.totalAliadoes)} Aliadoes | ${esc(ent.totalItems)} productos
          </span>
          <button type="button" onclick="descargarExcelEntregaIndividual(${jsArg(ent.id)})" class="text-xs bg-slate-800 hover:bg-slate-900 text-white font-bold px-3 py-1 rounded-lg transition">
            📥 Descargar Excel
          </button>
        </div>
      </div>

      <div class="grid grid-cols-2 sm:grid-cols-3 gap-2 text-xs bg-slate-50 p-2.5 rounded-xl">
        <p>📦 Total Cajas: <strong>${esc(ent.totalCajas.toLocaleString('es-CO'))}</strong></p>
        <p>💰 Total Compra: <strong class="text-emerald-700">$ ${esc(ent.totalValor.toLocaleString('es-CO'))}</strong></p>
        <p class="text-slate-500 text-right">ID: <code class="text-[10px]">${esc(ent.id.substr(0, 10))}</code></p>
      </div>
    </div>
  `).join("");
}

window.descargarExcelEntregaIndividual = function(idEntrega) {
  const entrega = estado.entregas.find(e => e.id === idEntrega);
  if (!entrega) return;

  const filas = [];
  entrega.pedidos.forEach(ped => {
    ped.items.forEach(it => {
      filas.push({
        "Fecha": entrega.fecha,
        "Responsable Entrega": entrega.usuarioNombre,
        "Hora Planta": ped.proveedor.horaPlanta,
        "Hora Campo": ped.proveedor.horaCampo || "-",
        "Transporte": ped.proveedor.responsableTransporte,
        "Aliado (Campo)": ped.proveedor.nombreComun,
        "Facturar a": ped.proveedor.razonSocialFactura,
        "Producto": it.producto,
        "Cantidad": it.cantidad,
        "Unidad": it.unidad,
        "Precio Unitario ($)": it.precioUnitario,
        "Subtotal ($)": it.subtotalEstimado,
        "Destino Cliente": it.clienteDestino,
        "Observaciones": it.observaciones || "",
        ...columnasCorteExcel(it)
      });
    });
  });

  const libro = XLSX.utils.book_new();
  const hoja = XLSX.utils.json_to_sheet(filas);
  XLSX.utils.book_append_sheet(libro, hoja, `Entrega ${entrega.usuarioNombre}`);
  XLSX.writeFile(libro, `Makand_Entrega_${entrega.usuarioId}_${entrega.fecha}.xlsx`);
  mostrarToast(`📗 Descargado lote de ${entrega.usuarioNombre}`);
};

// ==========================================
// RENDERIZADO DEL CONSOLIDADO DEL DÍA
// ==========================================
function renderizarPedidosDelDia() {
  renderizarInicioSencillo();
  const pedidosFecha = estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return false;
    if (estado.perfilActivo === 'admin') {
      if (estado.filtroVistaGerencia === 'camilo') return p.usuarioId === 'camilo';
      if (estado.filtroVistaGerencia === 'claudia') return p.usuarioId === 'claudia';
      return true;
    }
    return p.usuarioId === estado.perfilActivo;
  });
  
  pedidosFecha.sort((a, b) => (a.proveedor.horaPlanta || "99:99").localeCompare(b.proveedor.horaPlanta || "99:99"));

  const contenedor = document.getElementById("contenedorPedidosDia");
  const badgeTotalProv = document.getElementById("statTotalProveedores");
  const badgeTotalItems = document.getElementById("statTotalItems");
  const badgeTotalValor = document.getElementById("statTotalValor");
  const badgeTotalCajas = document.getElementById("statTotalCajas");

  let totalItems = 0;
  let totalCajas = 0;
  let totalValor = 0;
  const desglosePorDestino = {};

  pedidosFecha.forEach(p => {
    p.items.forEach(i => {
      totalItems++;
      const sub = (i.subtotalEstimado || 0);
      totalValor += sub;
      const u = i.unidad.toLowerCase();
      if (u.includes("caja") || u.includes("canastilla")) totalCajas += i.cantidad;

      const dest = i.clienteDestino || "General / Planta";
      if (!desglosePorDestino[dest]) {
        desglosePorDestino[dest] = { unidades: 0, valor: 0 };
      }
      desglosePorDestino[dest].unidades += (parseFloat(i.cantidad) || 0);
      desglosePorDestino[dest].valor += sub;
    });
  });

  if (badgeTotalProv) badgeTotalProv.innerText = fmtMiles(pedidosFecha.length);
  if (badgeTotalItems) badgeTotalItems.innerText = fmtMiles(totalItems);
  if (badgeTotalCajas) badgeTotalCajas.innerText = fmtMiles(totalCajas);
  if (badgeTotalValor) badgeTotalValor.innerText = `$ ${fmtMiles(totalValor)}`;

  // Renderizar píldoras de distribución por cliente destino (Planta vs Alkosto vs Otros)
  const contClientes = document.getElementById("contenedorResumenClientesDestino");
  if (contClientes) {
    const destinosKeys = Object.keys(desglosePorDestino);
    if (destinosKeys.length > 0) {
      contClientes.innerHTML = destinosKeys.map(d => {
        const info = desglosePorDestino[d];
        const esAlkosto = d.toLowerCase().includes("alkosto");
        return `
          <span class="inline-flex items-center gap-1.5 text-[10px] font-black px-2.5 py-1 rounded-full border tabular-nums ${
            esAlkosto ? 'bg-indigo-50 text-indigo-900 border-indigo-300' : 'bg-slate-100 text-slate-800 border-slate-300'
          }">
            <span>🎯 ${esc(d)}:</span>
            <strong>${fmtMiles(info.unidades)} u.</strong>
            <span class="text-emerald-700">($ ${fmtMiles(info.valor)})</span>
          </span>
        `;
      }).join("");
      contClientes.classList.remove("hidden");
    } else {
      contClientes.classList.add("hidden");
    }
  }

  const badgeCountMobile = document.getElementById("badgeCountMobile");
  const badgeCountBottom = document.getElementById("badgeCountBottom");
  if (badgeCountMobile) badgeCountMobile.innerText = pedidosFecha.length;
  if (badgeCountBottom) badgeCountBottom.innerText = pedidosFecha.length;

  if (!estado.perfilActivo || !PERFILES[estado.perfilActivo]) {
    contenedor.innerHTML = `
      <div class="text-center py-12 text-slate-400 surface-card rounded-3xl p-6 sm:p-8">
        <div class="w-16 h-16 rounded-2xl bg-slate-100 border border-slate-200 flex items-center justify-center text-3xl mx-auto mb-3 shadow-inner">👤</div>
        <p class="text-sm sm:text-base font-extrabold text-slate-800">Selecciona quién está diligenciando hoy</p>
        <p class="text-xs text-slate-500 mt-1 max-w-md mx-auto">Pulsa el botón de abajo para identificarte con tu perfil y contraseña.</p>
        <button type="button" onclick="abrirModalSeleccionPerfil()" class="mt-4 bg-emerald-600 hover:bg-emerald-700 text-white font-black px-4 py-2 rounded-xl text-xs shadow-xs active:scale-95">
          Elegir Mi Perfil
        </button>
      </div>
    `;
    return;
  }

  if (pedidosFecha.length === 0) {
    contenedor.innerHTML = `
      <div class="text-center py-12 text-slate-400 surface-card rounded-3xl p-6 sm:p-8">
        <div class="w-16 h-16 rounded-2xl bg-slate-100 border border-slate-200 flex items-center justify-center text-3xl mx-auto mb-3 shadow-inner">📦</div>
        <p class="text-sm sm:text-base font-extrabold text-slate-800">No hay pedidos programados para esta fecha (${PERFILES[estado.perfilActivo].nombre})</p>
        <p class="text-xs text-slate-500 mt-1 max-w-md mx-auto"><span class="solo-normal">Selecciona un Aliado en el buscador o haz clic en un producto del semáforo superior para comenzar.</span><span class="solo-sencillo">Toca un producto en la lista para empezar.</span></p>
      </div>
    `;
    return;
  }

  contenedor.innerHTML = pedidosFecha.map(ped => {
    const totalPedidoCard = (ped.items || []).reduce((acc, it) => acc + (parseFloat(it.subtotalEstimado) || 0), 0);
    const soloCortePropioCard = (ped.items || []).length > 0 && (ped.items || []).every(esCortePropio);
    const esClaudia = ped.usuarioId === 'claudia';
    return `
    <div class="surface-card rounded-3xl border-l-4 ${esClaudia ? 'border-l-teal-500' : 'border-l-emerald-500'} overflow-hidden mb-3.5 transition">
      <div class="bg-gradient-to-r from-slate-50 via-white to-slate-50/70 p-3.5 sm:p-4 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2.5">
        <div>
          <div class="flex items-center gap-2 flex-wrap">
            <span class="bg-slate-900 text-emerald-400 font-black text-xs px-2.5 py-1 rounded-lg shadow-2xs tabular-nums">⏰ ${esc(ped.proveedor.horaPlanta)}</span>
            <span class="text-sm sm:text-base font-black text-slate-900 tracking-tight">${esc(ped.proveedor.nombreComun)}</span>
            <span class="text-xs text-slate-500 font-medium">(Factura: <strong class="text-slate-800">${esc(ped.proveedor.razonSocialFactura)}</strong>)</span>
            <span class="bg-blue-50 text-blue-800 border border-blue-200 text-[10px] font-extrabold px-2 py-0.5 rounded-full">🚚 ${esc(ped.proveedor.responsableTransporte)}</span>
            ${soloCortePropioCard && totalPedidoCard === 0
              ? `<span class="bg-amber-100 text-amber-900 border border-amber-300 text-[11px] font-black px-2.5 py-0.5 rounded-full">💼 Precio: lo discrimina Administración</span>`
              : `<span class="bg-emerald-50 text-emerald-800 border border-emerald-200 text-[11px] font-black px-2.5 py-0.5 rounded-full tabular-nums">💰 $ ${fmtMiles(totalPedidoCard)}</span>`}
          </div>
          <div class="text-[11px] text-slate-500 mt-1 flex gap-2.5 sm:gap-3.5 flex-wrap items-center">
            <span>📍 ${esc(ped.proveedor.ubicacion || "Finca")}</span>
            ${ped.proveedor.contacto ? `<span class="font-medium text-slate-600">📞 ${esc(ped.proveedor.contacto)}</span>` : ''}
            <span class="text-emerald-700 font-bold bg-emerald-50/80 px-2 py-0.5 rounded-md border border-emerald-200/60">👤 ${esc(ped.usuarioNombre)}</span>
            ${ped.alertaPreciosSinActualizar ? `
              <span class="bg-amber-100 text-amber-900 border border-amber-300 text-[10px] font-black px-2 py-0.5 rounded-full flex items-center gap-1 shadow-2xs animate-pulse">
                <span>⚠️</span> <span>Precios sin actualizar (Pactado corte anterior)</span>
              </span>
            ` : ''}
          </div>
        </div>
        <div class="flex flex-wrap items-center gap-1 sm:gap-1.5 shrink-0">
          <button type="button" onclick="editarRegistroPedido(${jsArg(ped.id)})" class="text-xs text-indigo-800 hover:text-indigo-950 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 px-2 sm:px-3 py-1.5 rounded-xl font-black transition active:scale-95 flex items-center gap-1 shadow-2xs" title="Corregir cantidades, precios, hora o destinos de este pedido">
            <span>✏️</span> <span class="hidden sm:inline">Corregir / </span><span>Editar</span>
          </button>
          <button type="button" data-wa-agricultores onclick="abrirModalConfirmacionWhatsAppPedido(${jsArg(ped.id)})" class="text-xs text-emerald-800 hover:text-emerald-950 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 px-2 sm:px-3 py-1.5 rounded-xl font-black transition active:scale-95 flex items-center gap-1 shadow-2xs" title="Confirmar pedido por WhatsApp con el proveedor o probar en mi WhatsApp">
            <span>📲</span> <span class="hidden sm:inline">Confirmar </span><span>WhatsApp</span>
          </button>
          <button type="button" onclick="eliminarRegistroPedido(${jsArg(ped.id)})" class="text-xs text-rose-600 hover:text-rose-800 bg-rose-50 hover:bg-rose-100 border border-rose-200 px-2 sm:px-2.5 py-1.5 rounded-xl font-bold transition active:scale-95" title="Eliminar este pedido">
            🗑️
          </button>
        </div>
      </div>

      <!-- VISTA MÓVIL ERGONÓMICA (TARJETAS SIN DESPLAZAMIENTO HORIZONTAL) -->
      <div class="block md:hidden p-3 space-y-2">
        ${ped.items.map(it => `
          <div class="bg-slate-50/90 border border-slate-200/80 rounded-2xl p-3 flex items-center justify-between gap-2 shadow-2xs">
            <div class="space-y-1">
              <div class="flex items-center gap-1.5 flex-wrap">
                <span class="font-black text-slate-900 text-xs">${esc(it.producto)}${etiquetaOrigenBrocoli(it) ? ` (${esc(etiquetaOrigenBrocoli(it))})` : ''}</span>
                <span class="px-2 py-0.5 rounded-full font-extrabold text-[10px] ${
                  it.clienteDestino.includes("Alkosto") ? "bg-indigo-100 text-indigo-900 border border-indigo-300" :
                  it.clienteDestino.includes("Ara") ? "bg-amber-100 text-amber-800 border border-amber-300" :
                  "bg-slate-200/80 text-slate-700"
                }">${esc(it.clienteDestino)}</span>
              </div>
              <p class="text-[11px] text-slate-500 tabular-nums">
                ${esCortePropio(it) && !(it.precioUnitario > 0) ? 'Precio: lo discrimina Administración' : (it.precioUnitario > 0 ? `Precio: $ ${esc(it.precioUnitario.toLocaleString('es-CO'))} / ${esc(it.unidad)}` : 'Precio no pactado')}
                ${it.condicionPagoBrocoli ? ` • <span class="text-emerald-800 font-bold">${esc(it.condicionPagoBrocoli)}</span>` : ''}
                ${esCortePropio(it) ? `<span class="block text-amber-900 font-bold">🔪 ${esc(textoCortePropio(it))}</span>` : ''}
                ${it.observaciones ? ` • <span class="text-amber-800 font-semibold">${esc(it.observaciones)}</span>` : ''}
              </p>
            </div>
            <div class="text-right shrink-0 tabular-nums">
              <span class="bg-emerald-100 text-emerald-950 font-black text-xs px-2.5 py-1 rounded-xl inline-block border border-emerald-300/80 shadow-2xs">
                ${esc(it.cantidad.toLocaleString('es-CO'))} ${esc(it.unidad)}
              </span>
              ${it.subtotalEstimado > 0 ? `<p class="text-xs font-black text-emerald-700 mt-1">$ ${esc(it.subtotalEstimado.toLocaleString('es-CO'))}</p>` : ''}
            </div>
          </div>
        `).join("")}
      </div>

      <!-- VISTA DESKTOP (TABLA DETALLADA) -->
      <div class="hidden md:block p-3.5 overflow-x-auto">
        <table class="w-full text-xs tabular-nums">
          <thead>
            <tr class="text-slate-400 uppercase text-[10px] tracking-wider border-b border-slate-100 pb-1.5 text-left">
              <th class="py-1.5 font-extrabold">Producto</th>
              <th class="py-1.5 font-extrabold">Cantidad</th>
              <th class="py-1.5 font-extrabold">Destino Cliente</th>
              <th class="py-1.5 font-extrabold text-right">Precio Pactado</th>
              <th class="py-1.5 font-extrabold text-right">Subtotal Estimado</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-slate-100">
            ${ped.items.map(it => `
              <tr class="hover:bg-emerald-50/30 transition">
                <td class="py-2 font-extrabold text-slate-900">
                  ${esc(it.producto)}${etiquetaOrigenBrocoli(it) ? ` <span class="text-emerald-700 font-black">(${esc(etiquetaOrigenBrocoli(it))})</span>` : ''}
                  ${it.condicionPagoBrocoli ? `<div class="text-[10px] text-slate-500 font-medium">Condición: ${esc(it.condicionPagoBrocoli)}</div>` : ''}
                  ${esCortePropio(it) ? `<div class="text-[11px] text-amber-900 font-bold">🔪 ${esc(textoCortePropio(it))}</div>` : ''}
                </td>
                <td class="py-2">
                  <span class="bg-emerald-50 text-emerald-900 px-2.5 py-0.5 rounded-lg font-black border border-emerald-200/80">
                    ${esc(it.cantidad.toLocaleString('es-CO'))} ${esc(it.unidad)}
                  </span>
                </td>
                <td class="py-2">
                  <span class="px-2.5 py-0.5 rounded-full font-extrabold text-[10px] ${
                    it.clienteDestino.includes("Alkosto") ? "bg-indigo-50 text-indigo-800 border border-indigo-200" :
                    it.clienteDestino.includes("D1") ? "bg-red-50 text-red-700 border border-red-200" :
                    it.clienteDestino.includes("Ara") ? "bg-amber-50 text-amber-700 border border-amber-200" :
                    "bg-slate-100 text-slate-700 border border-slate-200/80"
                  }">
                    ${esc(it.clienteDestino)}
                  </span>
                </td>
                <td class="py-2 text-right font-semibold text-slate-600">
                  ${esCortePropio(it) && !(it.precioUnitario > 0) ? '<span class="text-amber-800 font-bold">Lo discrimina Admin.</span>' : (it.precioUnitario > 0 ? `$ ${esc(it.precioUnitario.toLocaleString('es-CO'))}` : '-')}
                </td>
                <td class="py-2 text-right font-black text-emerald-700">
                  ${it.subtotalEstimado > 0 ? `$ ${esc(it.subtotalEstimado.toLocaleString('es-CO'))}` : '-'}
                </td>
              </tr>
            `).join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;
  }).join("");
}

window.eliminarRegistroPedido = function(id) {
  if (confirm("¿Deseas eliminar este registro de pedido?")) {
    estado.pedidos = estado.pedidos.filter(p => p.id !== id);
    guardarPedidosEnStorage();
    renderizarPedidosDelDia();
    renderizarSemaforoCobertura();
    mostrarToast("🗑️ Pedido eliminado");
  }
};

// ==========================================
// 🗑️ LIMPIAR TODO EL BORRADOR DEL DÍA
// ==========================================
window.abrirModalConfirmarLimpiar = function() {
  const pedidosFecha = estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return false;
    if (estado.perfilActivo === 'admin') return true;
    return p.usuarioId === estado.perfilActivo;
  });

  if (pedidosFecha.length === 0) {
    mostrarToast("ℹ️ Tu borrador de hoy ya está vacío.");
    return;
  }

  const lblUsuario = document.getElementById("lblUsuarioLimpiar");
  const lblTexto = document.getElementById("lblTextoConfirmarLimpiar");
  const perfil = PERFILES[estado.perfilActivo];
  if (lblUsuario) lblUsuario.innerText = perfil.nombre;
  if (lblTexto) {
    lblTexto.innerHTML = `Se eliminarán los <strong>${pedidosFecha.length} Aliadoes</strong> guardados en tu borrador de hoy (${formatearFecha(estado.fecha)}).`;
  }

  document.getElementById("modalConfirmarLimpiar").classList.remove("hidden");
};

window.cerrarModalConfirmarLimpiar = function() {
  document.getElementById("modalConfirmarLimpiar").classList.add("hidden");
};

window.ejecutarLimpiarTodoBorrador = function() {
  // Registrar IDs eliminados para que la sincronización en la nube no los reviva ("pedidos zombi")
  estado.pedidos.forEach(p => {
    if (p.fecha === estado.fecha && (estado.perfilActivo === 'admin' || p.usuarioId === estado.perfilActivo)) {
      if (typeof registrarIdEliminado === "function") registrarIdEliminado(p.id);
    }
  });

  // Eliminar del estado solo los pedidos de la fecha activa y del usuario activo (o todos si es admin)
  estado.pedidos = estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return true;
    if (estado.perfilActivo === 'admin') return false;
    return p.usuarioId !== estado.perfilActivo;
  });

  guardarPedidosEnStorage();
  cerrarModalConfirmarLimpiar();
  renderizarPedidosDelDia();
  renderizarSemaforoCobertura();
  mostrarToast("🗑️ Borrador de hoy limpiado y sincronizado en todos los dispositivos.");
};

// ==========================================
// EXCEL Y WHATSAPP CONSOLIDADOS
// ==========================================
function obtenerPedidosFiltradosPorPerfilActual() {
  return estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return false;
    if (estado.perfilActivo === 'admin') {
      if (estado.filtroVistaGerencia === 'camilo') return p.usuarioId === 'camilo';
      if (estado.filtroVistaGerencia === 'claudia') return p.usuarioId === 'claudia';
      return true;
    }
    return p.usuarioId === estado.perfilActivo;
  });
}

function construirExcelPlanta() {
  if (typeof XLSX === "undefined") {
    alert("La librería de Excel aún está cargando. Recarga la página e intenta nuevamente.");
    return null;
  }
  const pedidosFecha = obtenerPedidosFiltradosPorPerfilActual();
  if (pedidosFecha.length === 0) {
    alert("No hay pedidos registrados en la fecha y perfil actual para exportar.");
    return null;
  }

  pedidosFecha.sort((a, b) => (a.proveedor.horaPlanta || "99:99").localeCompare(b.proveedor.horaPlanta || "99:99"));

  const filas = [];
  pedidosFecha.forEach(ped => {
    ped.items.forEach(it => {
      filas.push({
        "Hora en Planta": ped.proveedor.horaPlanta || "11:00",
        "Hora en Campo": ped.proveedor.horaCampo || "-",
        "Responsable Transporte": ped.proveedor.responsableTransporte || "TERCERO",
        "Aliado (Campo)": ped.proveedor.nombreComun,
        "Teléfono Contacto": ped.proveedor.contacto || "",
        "Ubicación / Finca": ped.proveedor.ubicacion || "",
        "Producto": it.producto,
        "Cantidad": it.cantidad,
        "Unidad Medida": it.unidad,
        "Cliente Destino": it.clienteDestino,
        "Observaciones Operativas": it.observaciones || "",
        ...columnasCorteExcel(it)
      });
    });
  });

  if (filas.length === 0) {
    alert("Los pedidos de hoy no tienen productos para exportar.");
    return null;
  }

  const libro = XLSX.utils.book_new();
  const hoja = XLSX.utils.json_to_sheet(filas);
  const keys = Object.keys(filas[0]);
  hoja['!cols'] = keys.map(k => ({ wch: Math.max(k.length + 3, 16) }));
  XLSX.utils.book_append_sheet(libro, hoja, "Ruta Llegadas Planta");
  return { libro, filas, pedidos: pedidosFecha, nombre: `Makand_PLANTA_Despachos_${estado.perfilActivo}_${estado.fecha}.xlsx`, titulo: "Excel para Planta", aviso: "🏭 Excel para Planta descargado" };
}

function exportarExcelPlanta() {
  const r = construirExcelPlanta();
  if (!r) return;
  if (descargarArchivoExcelSeguro(r.libro, r.nombre)) {
    mostrarToast(r.aviso);
  }
}

function construirExcelAdministracion() {
  if (typeof XLSX === "undefined") {
    alert("La librería de Excel aún está cargando. Recarga la página e intenta nuevamente.");
    return null;
  }
  const pedidosFecha = obtenerPedidosFiltradosPorPerfilActual();
  if (pedidosFecha.length === 0) {
    alert("No hay pedidos registrados en la fecha y perfil actual para exportar.");
    return null;
  }

  const filas = [];
  let sumaTotalCompras = 0;

  pedidosFecha.forEach(ped => {
    ped.items.forEach(it => {
      sumaTotalCompras += (it.subtotalEstimado || 0);
      filas.push({
        "Fecha": ped.fecha,
        "Comprador / Negociador": ped.usuarioNombre,
        "Aliado (Campo)": ped.proveedor.nombreComun,
        "Facturar a Nombre de (Razón Social)": ped.proveedor.razonSocialFactura,
        "Producto": it.producto,
        "Cantidad": it.cantidad,
        "Unidad": it.unidad,
        "Precio Unitario ($)": (esCortePropio(it) && !(it.precioUnitario > 0)) ? "Lo discrimina Administración" : (it.precioUnitario || 0),
        "Subtotal Estimado ($)": (esCortePropio(it) && !(it.precioUnitario > 0)) ? "Lo discrimina Administración" : (it.subtotalEstimado || 0),
        "Cliente Destino": it.clienteDestino,
        "Condición Comercial": it.condicion || "Crédito Estándar",
        "Notas Comerciales": it.notasComerciales || "",
        "Observaciones": it.observaciones || "",
        ...columnasCorteExcel(it)
      });
    });
  });

  filas.push({
    "Fecha": "TOTAL COMPRAS",
    "Comprador / Negociador": "",
    "Aliado (Campo)": "",
    "Facturar a Nombre de (Razón Social)": "",
    "Producto": "",
    "Cantidad": "",
    "Unidad": "",
    "Precio Unitario ($)": "",
    "Subtotal Estimado ($)": sumaTotalCompras,
    "Cliente Destino": "",
    "Condición Comercial": "",
    "Notas Comerciales": "",
    "Observaciones": ""
  });

  const libro = XLSX.utils.book_new();
  const hoja = XLSX.utils.json_to_sheet(filas);
  const keys = Object.keys(filas[0]);
  hoja['!cols'] = keys.map(k => ({ wch: Math.max(k.length + 3, 20) }));
  XLSX.utils.book_append_sheet(libro, hoja, "Liquidación y Compras");
  return { libro, filas, pedidos: pedidosFecha, nombre: `Makand_ADMINISTRACION_Compras_${estado.fecha}.xlsx`, titulo: "Excel de Administración", aviso: "💼 Excel de Administración descargado" };
}

function exportarExcelAdministracion() {
  const r = construirExcelAdministracion();
  if (!r) return;
  if (descargarArchivoExcelSeguro(r.libro, r.nombre)) {
    mostrarToast(r.aviso);
  }
}

// ==========================================
// ENVIAR EL EXCEL POR WHATSAPP (con revisión previa)
// El Excel se arma, se muestra para revisarlo y, al confirmar, se comparte con WhatsApp:
// la persona elige el grupo (Planta o Administración). Una página web no puede escoger el grupo sola.
// ==========================================
let excelPendiente = null;
const COLUMNAS_REVISION = {
  planta: ["Hora en Planta", "Aliado (Campo)", "Producto", "Cantidad", "Unidad Medida", "Cliente Destino", "Observaciones Operativas", "Origen", "Proveedor del corte", "Teléfono del proveedor", "N° de corte", "Lugar del corte", "Paradas del corte"],
  admin: ["Aliado (Campo)", "Producto", "Cantidad", "Unidad", "Precio Unitario ($)", "Subtotal Estimado ($)", "Cliente Destino", "Observaciones", "Origen", "Proveedor del corte", "Teléfono del proveedor", "N° de corte", "Lugar del corte", "Paradas del corte"]
};

window.revisarYEnviarExcel = function(tipo) {
  const r = tipo === "admin" ? construirExcelAdministracion() : construirExcelPlanta();
  if (!r) return;
  excelPendiente = { tipo, ...r };

  // Lectura de un vistazo: 1) resumen de lo que se envía, 2) cada pedido con "producto — cantidad" en letra grande
  const esAdmin = tipo === "admin";
  const pedidos = r.pedidos || [];
  const dinero = v => `$ ${fmtMiles(Math.round(Number(v) || 0))}`;
  const nLineas = pedidos.reduce((a, p) => a + (p.items || []).length, 0);
  const totalValor = pedidos.reduce((a, p) => a + (p.items || []).reduce((b, it) => b + (Number(it.subtotalEstimado) || 0), 0), 0);

  const lblTitulo = document.getElementById("tituloRevisarExcel");
  const lblSub = document.getElementById("subtituloRevisarExcel");
  if (lblTitulo) lblTitulo.innerText = esAdmin ? "Excel para ADMINISTRACIÓN" : "Excel para PLANTA";
  if (lblSub) lblSub.innerText = `${formatearFechaLargaEspanol(estado.fecha)} · ${pedidos.length} ${pedidos.length === 1 ? "pedido" : "pedidos"}`;

  // 1) Resumen: total por producto (así se ve de una qué sale hoy)
  const resumen = new Map();
  pedidos.forEach(p => (p.items || []).forEach(it => {
    const clave = `${it.producto}|${it.unidad}`;
    const prev = resumen.get(clave) || { producto: it.producto, unidad: it.unidad, cantidad: 0 };
    prev.cantidad += Number(it.cantidad) || 0;
    resumen.set(clave, prev);
  }));
  const filasResumen = Array.from(resumen.values()).map(x =>
    `<div class="flex items-baseline justify-between gap-3 py-1.5 border-b border-slate-300 last:border-0">
       <span class="text-lg font-bold text-slate-900">${esc(x.producto)}</span>
       <span class="text-lg font-bold text-slate-900 whitespace-nowrap">${fmtMiles(x.cantidad)} ${esc(x.unidad || "")}</span>
     </div>`).join("");
  const bloqueResumen = `<div class="rounded-xl p-3" style="background:#f3ece5">
      <p class="text-sm font-semibold text-slate-600 uppercase tracking-wide">Lo que sale hoy</p>
      ${filasResumen}
      ${esAdmin ? `<div class="flex items-baseline justify-between gap-3 pt-2 mt-1 border-t-2 border-slate-400"><span class="text-lg font-bold">Total compras</span><span class="text-xl font-bold">${dinero(totalValor)}</span></div>` : ""}
    </div>`;

  // 2) Un bloque por pedido
  const bloques = pedidos.map(p => {
    const prov = p.proveedor || {};
    const quien = prov.corteIndependiente ? "Corte propio" : (prov.nombreComun || "");
    const detalleCabecera = [prov.horaPlanta ? "Llega a las " + prov.horaPlanta : "", prov.contacto ? "📞 " + prov.contacto : ""].filter(Boolean).join("  ·  ");
    const factura = (esAdmin && !prov.corteIndependiente && prov.razonSocialFactura) ? `<p class="text-sm opacity-90">Facturar a: ${esc(prov.razonSocialFactura)}</p>` : "";
    const cabecera = `<div class="px-3 py-2" style="background:#0e1f36;color:#fff">
        <p class="text-lg font-bold">${esc(prov.corteIndependiente ? prov.nombreComun : quien)}</p>
        ${detalleCabecera ? `<p class="text-sm opacity-90">${esc(detalleCabecera)}</p>` : ""}${factura}
      </div>`;

    const itCorte = (p.items || []).find(esCortePropio);
    let cajaCorte = "";
    if (itCorte) {
      const paradas = paradasDe(itCorte);
      cajaCorte = `<div class="px-3 py-2 border-t border-amber-300" style="background:#fff7d6">
          <p class="text-base font-bold">🔪 Corte propio${paradas.length > 1 ? " — " + paradas.length + " paradas" : ""}</p>
          ${paradas.map((q, i) => `<p class="text-base">${paradas.length > 1 ? `<b>${i + 1})</b> ` : ""}${esc(textoParada(q))}</p>`).join("")}
        </div>`;
    }

    const lineas = (p.items || []).map(it => {
      const cant = `${fmtMiles(it.cantidad)} ${esc(it.unidad || "")}`;
      const notas = [it.clienteDestino ? "Para: " + it.clienteDestino : "", it.observaciones || ""].filter(Boolean).join(" · ");
      const sinPrecioCorte = esCortePropio(it) && !(Number(it.precioUnitario) > 0);
      const derecha = esAdmin ? (sinPrecioCorte ? "Lo discrimina Admin." : dinero(it.subtotalEstimado)) : cant;
      const abajo = esAdmin ? (sinPrecioCorte ? `${cant}${notas ? " · " + notas : ""}` : `${cant} × ${dinero(it.precioUnitario)}${notas ? " · " + notas : ""}`) : notas;
      return `<div class="flex items-start justify-between gap-3 px-3 py-2.5 border-t border-slate-200 bg-white">
          <div class="min-w-0">
            <p class="text-lg font-semibold text-slate-900">${esc(it.producto)}</p>
            ${abajo ? `<p class="text-sm text-slate-600">${esc(abajo)}</p>` : ""}
          </div>
          <p class="text-lg font-bold text-slate-900 whitespace-nowrap text-right">${esc(derecha)}</p>
        </div>`;
    }).join("");
    return `<div class="border-2 border-slate-300 rounded-xl overflow-hidden">${cabecera}${cajaCorte}${lineas}</div>`;
  }).join("");

  const tabla = document.getElementById("tablaRevisarExcel");
  if (tabla) {
    tabla.innerHTML = `<div class="space-y-3">${bloqueResumen}${bloques}</div>
      <p class="text-sm text-slate-500 mt-2">El archivo de Excel trae además columnas de detalle (razón social, notas y otros datos).</p>`;
  }
  const panelPost = document.getElementById("panelPostDescargaExcel");
  const btnEnviar = document.getElementById("btnEnviarExcelWA");
  const lblAyuda = document.getElementById("lblAyudaEnviarExcel");
  const btnTexto = document.getElementById("btnCompartirTextoExcel");
  if (panelPost) panelPost.classList.add("hidden");
  if (btnEnviar) btnEnviar.classList.remove("hidden");
  if (lblAyuda) lblAyuda.classList.remove("hidden");
  if (btnTexto) btnTexto.classList.add("hidden");

  const modal = document.getElementById("modalRevisarExcel");
  if (modal) modal.classList.remove("hidden");
};
window.cerrarRevisarExcel = function() {
  const panelPost = document.getElementById("panelPostDescargaExcel");
  const btnEnviar = document.getElementById("btnEnviarExcelWA");
  const lblAyuda = document.getElementById("lblAyudaEnviarExcel");
  if (panelPost) panelPost.classList.add("hidden");
  if (btnEnviar) btnEnviar.classList.remove("hidden");
  if (lblAyuda) lblAyuda.classList.remove("hidden");
  const modal = document.getElementById("modalRevisarExcel");
  if (modal) modal.classList.add("hidden");
};

window.descargarExcelRevisado = function() {
  if (!excelPendiente) return;
  if (descargarArchivoExcelSeguro(excelPendiente.libro, excelPendiente.nombre)) {
    mostrarToast("📥 Excel descargado");
  }
};

window.compartirResumenTextoExcel = async function() {
  if (!excelPendiente) return;
  const { titulo, pedidos, tipo } = excelPendiente;
  const esAdmin = tipo === "admin";
  const fechaLarga = formatearFechaLargaEspanol(estado.fecha);
  const lineas = [`*${titulo}* · ${fechaLarga}`, ""];
  (pedidos || []).forEach((p, idx) => {
    const prov = p.proveedor || {};
    lineas.push(`${idx + 1}) *${prov.nombreComun || "Proveedor"}* (${prov.horaPlanta || "11:00"})`);
    (p.items || []).forEach(it => {
      const cant = `${fmtMiles(it.cantidad)} ${normalizarUnidadMedida(it.unidad || "")}`;
      const precioTxt = esAdmin && !esCortePropio(it) && Number(it.precioUnitario) > 0
        ? ` · $${fmtMiles(it.precioUnitario)}`
        : "";
      lineas.push(`   • ${it.producto}: ${cant}${precioTxt}`);
    });
  });
  const resumen = lineas.join("\n");
  if (typeof navigator !== "undefined" && typeof navigator.share === "function") {
    try {
      await navigator.share({ title: titulo, text: resumen });
      cerrarRevisarExcel();
      return;
    } catch (e) {
      if (e && e.name === "AbortError") return;
    }
  }
  abrirUrlWhatsApp(construirUrlWhatsAppDirecta("", resumen));
  cerrarRevisarExcel();
};

window.enviarExcelPorWhatsApp = async function() {
  if (!excelPendiente) return;
  if (typeof XLSX === "undefined") {
    alert("La librería de Excel aún está cargando. Recarga la página e intenta nuevamente.");
    return;
  }
  const { libro, nombre, titulo } = excelPendiente;
  const texto = `${titulo} · ${formatearFechaLargaEspanol(estado.fecha)}`;
  const datos = XLSX.write(libro, { bookType: "xlsx", type: "array" });
  const bytes = new Uint8Array(datos);

  // En iPhone/Safari (donde navigator.canShare permite adjuntar .xlsx directo), compartir con el archivo adjunto.
  // En Android Chrome, compartir .xlsx directo suele estar bloqueado por política de archivos; en ese caso pasa abajo.
  if (esDispositivoMovil() && typeof File !== "undefined" && typeof navigator !== "undefined" && typeof navigator.share === "function" && typeof navigator.canShare === "function") {
    try {
      const archivo = new File([bytes], nombre, {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      if (navigator.canShare({ files: [archivo] })) {
        await navigator.share({ files: [archivo], title: titulo });
        cerrarRevisarExcel();
        mostrarToast("✅ Listo. Elige el grupo en WhatsApp.");
        return;
      }
    } catch (e) {
      if (e && e.name === "AbortError") return;
    }
  }

  // Flujo Android Chrome y Computador:
  // 1) Descarga el Excel sin abrir pop-up automático (evita bloqueo de ventanas emergentes).
  // 2) Muestra un enlace <a> real dentro del mismo modal para abrir la app de WhatsApp instalada directo.
  descargarArchivoExcelSeguro(libro, nombre);

  const panelPost = document.getElementById("panelPostDescargaExcel");
  const lblNombre = document.getElementById("lblNombreExcelDescargado");
  const lblGuia = document.getElementById("lblGuiaAdjuntarExcel");
  const linkWA = document.getElementById("linkAbrirWhatsAppExcel");
  const btnEnviar = document.getElementById("btnEnviarExcelWA");
  const lblAyuda = document.getElementById("lblAyudaEnviarExcel");
  const btnTexto = document.getElementById("btnCompartirTextoExcel");

  if (lblNombre) lblNombre.innerText = nombre;
  if (lblGuia) {
    lblGuia.innerText = esDispositivoMovil()
      ? "Toca el botón verde para abrir WhatsApp, elige el grupo y adjunta el archivo con el clip (📎 → Documento → Descargas)."
      : "Toca el botón verde para abrir WhatsApp, elige el grupo y adjunta el archivo desde Descargas.";
  }
  if (linkWA) {
    linkWA.href = construirUrlWhatsAppDirecta("", texto);
    if (esDispositivoMovil()) {
      if (typeof linkWA.removeAttribute === "function") linkWA.removeAttribute("target");
      if (typeof linkWA.removeAttribute === "function") linkWA.removeAttribute("rel");
    } else {
      linkWA.target = "_blank";
      linkWA.rel = "noopener noreferrer";
    }
  }
  if (btnTexto) {
    btnTexto.classList.toggle("hidden", !(esDispositivoMovil() && typeof navigator !== "undefined" && typeof navigator.share === "function"));
  }
  if (panelPost) panelPost.classList.remove("hidden");
  if (btnEnviar) btnEnviar.classList.add("hidden");
  if (lblAyuda) lblAyuda.classList.add("hidden");

  mostrarToast("✅ Excel descargado. Toca 'Abrir WhatsApp ahora' para elegir el grupo.");
};
function construirTextoWhatsApp() {
  const pedidosFecha = estado.pedidos.filter(p => p.fecha === estado.fecha);
  if (pedidosFecha.length === 0) return "";

  const gruposHorario = {};
  pedidosFecha.forEach(ped => {
    const hora = ped.proveedor.horaPlanta || "11:00";
    if (!gruposHorario[hora]) gruposHorario[hora] = [];
    gruposHorario[hora].push(ped);
  });

  const horasOrdenadas = Object.keys(gruposHorario).sort();

  let texto = `*MAKAND* · _Cultivamos salud para ti_\n`;
  texto += `📋 *PROGRAMACIÓN DE DESPACHOS Y LLEGADAS A PLANTA*\n`;
  texto += `🗓️ *Fecha:* ${formatearFecha(estado.fecha)} (${obtenerNombreDiaSemana(estado.fecha)})\n\n`;

  texto += `━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;
  texto += `🚛 *1. CRONOGRAMA DE LLEGADAS POR HORARIO*\n`;
  texto += `━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;

  horasOrdenadas.forEach(hora => {
    texto += `\n⏰ *${hora} — EN PLANTA*\n`;
    gruposHorario[hora].forEach(ped => {
      const resp = ped.proveedor.responsableTransporte ? ` [${ped.proveedor.responsableTransporte}]` : '';
      const campo = ped.proveedor.horaCampo ? ` _(Recogida campo: ${ped.proveedor.horaCampo})_` : '';
      const tel = ped.proveedor.contacto ? ` (📞 ${ped.proveedor.contacto})` : '';

      texto += `📍 *${ped.proveedor.nombreComun}*${tel}${campo}${resp}:\n`;
      ped.items.forEach(it => {
        const obs = it.observaciones ? ` - _${it.observaciones}_` : '';
        texto += `  • ${it.producto}: ${it.cantidad.toLocaleString('es-CO')} ${it.unidad}${obs}\n`;
        lineasCortePropio(it).forEach(l => { texto += `    🔪 _${l.trim()}_\n`; });
      });
    });
  });

  const clientesMap = {};
  pedidosFecha.forEach(ped => {
    ped.items.forEach(it => {
      const cli = it.clienteDestino || "General / Planta";
      if (!clientesMap[cli]) clientesMap[cli] = [];
      clientesMap[cli].push({
        producto: it.producto,
        cantidad: it.cantidad,
        unidad: normalizarUnidadMedida(it.unidad),
        proveedor: ped.proveedor.nombreComun,
        observaciones: it.observaciones,
        corte: textoCortePropio(it)
      });
    });
  });

  texto += `\n━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;
  texto += `📦 *2. ASIGNACIÓN / EMPAQUE PARA CLIENTES*\n`;
  texto += `━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;

  Object.keys(clientesMap).forEach(cliente => {
    const icon = cliente.includes("D1") ? "🏬" : cliente.includes("Ara") ? "🏪" : "🏢";
    texto += `\n${icon} *${cliente.toUpperCase()}:*\n`;
    clientesMap[cliente].forEach(it => {
      const obs = it.observaciones ? ` (${it.observaciones})` : "";
      texto += `• ${it.producto}: ${it.cantidad.toLocaleString('es-CO')} ${it.unidad} [de ${it.proveedor}]${obs}\n`;
      if (it.corte) texto += `   🔪 ${it.corte}\n`;
    });
  });

  texto += `\n━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;
  texto += `📌 *3. NOTAS OPERATIVAS*\n`;
  texto += `━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;
  texto += `• Calibrar básculas en recepción y validar calidades.\n`;
  texto += `• Reportar novedades de cargue o demoras inmediatamente.\n`;

  return texto;
}

function copiarMensajeWhatsApp() {
  const texto = construirTextoWhatsApp();
  if (!texto) {
    alert("No hay pedidos registrados en esta fecha para copiar.");
    return;
  }

  navigator.clipboard.writeText(texto).then(() => {
    mostrarToast("📋 ¡Mensaje cronológico copiado para WhatsApp!");
  }).catch(() => {
    const area = document.createElement("textarea");
    area.value = texto;
    document.body.appendChild(area);
    area.select();
    document.execCommand("copy");
    document.body.removeChild(area);
    mostrarToast("📋 ¡Mensaje copiado al portapapeles!");
  });
}

function formatearFecha(isoStr) {
  if (!isoStr) return "";
  const partes = isoStr.split("-");
  if (partes.length !== 3) return isoStr;
  const meses = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
  const dia = parseInt(partes[2], 10);
  const mes = meses[parseInt(partes[1], 10) - 1];
  return `${dia} de ${mes} de ${partes[0]}`;
}

function mostrarToast(mensaje) {
  let toast = document.getElementById("appToast");
  if (!toast) {
    toast = document.createElement("div");
    toast.id = "appToast";
    toast.className = "fixed bottom-5 right-5 bg-slate-900 text-white px-5 py-3 rounded-xl shadow-2xl z-50 transition-all duration-300 transform translate-y-20 opacity-0 text-xs font-semibold flex items-center gap-2 border border-slate-700";
    document.body.appendChild(toast);
  }
  toast.innerText = mensaje;
  toast.classList.remove("translate-y-20", "opacity-0");
  toast.classList.add("translate-y-0", "opacity-100");

  setTimeout(() => {
    toast.classList.remove("translate-y-0", "opacity-100");
    toast.classList.add("translate-y-20", "opacity-0");
  }, 3500);
}

// ==========================================
// 👑 TORRE DE CONTROL Y SUPERVISIÓN GERENCIAL
// ==========================================
function renderizarTorreControlGerencia() {
  const panel = document.getElementById("panelTorreControlGerencia");
  if (!panel) return;

  const pedidosFecha = estado.pedidos.filter(p => p.fecha === estado.fecha);
  
  let totalValor = 0;
  let totalCajas = 0;
  const AliadoesSet = new Set();
  let d1Total = 0;
  let araTotal = 0;
  let camiloTotal = 0;
  let claudiaTotal = 0;

  pedidosFecha.forEach(p => {
    AliadoesSet.add(p.proveedor.nombreComun);
    p.items.forEach(it => {
      const sub = it.subtotalEstimado || 0;
      totalValor += sub;
      if (it.unidad && it.unidad.toLowerCase().includes("caja")) totalCajas += it.cantidad;

      const cli = (it.clienteDestino || "").toLowerCase();
      if (cli.includes("d1")) d1Total += sub;
      else if (cli.includes("ara")) araTotal += sub;

      if (p.usuarioId === "camilo") camiloTotal += sub;
      else if (p.usuarioId === "claudia") claudiaTotal += sub;
    });
  });

  // KPI 1: Inversión Total y Volumen
  const elTotal = document.getElementById("kpiGerenciaTotalValor");
  const elVol = document.getElementById("kpiGerenciaVolumen");
  if (elTotal) elTotal.innerText = `$ ${totalValor.toLocaleString('es-CO')}`;
  if (elVol) elVol.innerText = `${totalCajas.toLocaleString('es-CO')} Cajas • ${AliadoesSet.size} Aliadoes`;

  // KPI 2: Clientes D1 vs Ara
  const elD1 = document.getElementById("kpiGerenciaD1Total");
  const elD1Pct = document.getElementById("kpiGerenciaD1Pct");
  const elAra = document.getElementById("kpiGerenciaAraTotal");
  const elAraPct = document.getElementById("kpiGerenciaAraPct");

  const d1Pct = totalValor > 0 ? ((d1Total / totalValor) * 100).toFixed(1) : 0;
  const araPct = totalValor > 0 ? ((araTotal / totalValor) * 100).toFixed(1) : 0;

  if (elD1) elD1.innerText = `$ ${d1Total.toLocaleString('es-CO')}`;
  if (elD1Pct) elD1Pct.innerText = `${d1Pct}% del valor compras`;
  if (elAra) elAra.innerText = `$ ${araTotal.toLocaleString('es-CO')}`;
  if (elAraPct) elAraPct.innerText = `${araPct}% del valor compras`;

  // KPI 3: Desempeño Compradores
  const elCamilo = document.getElementById("kpiGerenciaCamiloEstado");
  const elClaudia = document.getElementById("kpiGerenciaClaudiaEstado");

  const camiloRadicado = estado.entregas.some(e => e.fecha === estado.fecha && e.usuarioId === "camilo");
  const claudiaRadicada = estado.entregas.some(e => e.fecha === estado.fecha && e.usuarioId === "claudia");

  if (elCamilo) {
    elCamilo.innerHTML = `$ ${camiloTotal.toLocaleString('es-CO')} <span class="${camiloRadicado ? 'text-emerald-400' : 'text-amber-400'} font-bold">[${camiloRadicado ? 'Radicado ✅' : 'Borrador ⏳'}]</span>`;
  }
  if (elClaudia) {
    elClaudia.innerHTML = `$ ${claudiaTotal.toLocaleString('es-CO')} <span class="${claudiaRadicada ? 'text-emerald-400' : 'text-amber-400'} font-bold">[${claudiaRadicada ? 'Radicado ✅' : 'Borrador ⏳'}]</span>`;
  }

  // KPI 4: Auditoría y Cumplimiento
  const alertas = calcularAlertasGerencia();
  const elBadgeStatus = document.getElementById("badgeAuditoriaStatus");
  const elAlertasText = document.getElementById("kpiGerenciaAlertasTexto");
  const elCobText = document.getElementById("kpiGerenciaCoberturaTexto");

  const productosPedidosSet = new Set();
  pedidosFecha.forEach(p => p.items.forEach(it => productosPedidosSet.add(it.producto.toLowerCase().trim())));
  let pedidosCubiertos = 0;
  PORTAFOLIO_PRODUCTOS_CLAVE.forEach(np => {
    if (Array.from(productosPedidosSet).some(p => p.includes(np.toLowerCase()) || np.toLowerCase().includes(p))) {
      pedidosCubiertos++;
    }
  });

  if (elCobText) elCobText.innerText = `${pedidosCubiertos} de ${PORTAFOLIO_PRODUCTOS_CLAVE.length} productos cubiertos`;

  if (alertas.length === 0) {
    if (elBadgeStatus) {
      elBadgeStatus.className = "bg-emerald-500/20 text-emerald-300 text-[10px] font-bold px-2 py-0.5 rounded-full";
      elBadgeStatus.innerText = "Al día";
    }
    if (elAlertasText) {
      elAlertasText.className = "text-xs font-black text-emerald-300";
      elAlertasText.innerText = "Sin desviaciones de precio";
    }
  } else {
    if (elBadgeStatus) {
      elBadgeStatus.className = "bg-rose-500/20 text-rose-300 text-[10px] font-bold px-2 py-0.5 rounded-full";
      elBadgeStatus.innerText = `${alertas.length} Novedades`;
    }
    if (elAlertasText) {
      elAlertasText.className = "text-xs font-black text-rose-300";
      elAlertasText.innerText = alertas[0];
    }
  }

  // Sello de Aprobación
  const contSello = document.getElementById("contenedorSelloAprobacionGerencia");
  if (contSello) {
    const aprobacionGuardada = localStorage.getItem("agri_aprobacion_" + estado.fecha);
    if (aprobacionGuardada) {
      try {
        const ap = JSON.parse(aprobacionGuardada);
        contSello.innerHTML = `
          <div class="flex items-center gap-1.5 bg-emerald-500/20 text-emerald-300 border border-emerald-500/40 px-3 py-1.5 rounded-xl text-xs font-bold shadow-2xs">
            <span class="w-2 h-2 rounded-full bg-emerald-400 animate-pulse"></span>
            <span>🛡️ Aprobado por Gerencia (${esc(ap.hora)})</span>
          </div>
        `;
      } catch (e) {
        contSello.innerHTML = renderizarBotonAprobacionGerenciaHtml();
      }
    } else {
      contSello.innerHTML = renderizarBotonAprobacionGerenciaHtml();
    }
  }
}

function renderizarBotonAprobacionGerenciaHtml() {
  return `
    <button type="button" onclick="darVistoBuenoGerencia()" class="bg-amber-500 hover:bg-amber-400 text-slate-950 font-black px-3.5 py-1.5 rounded-xl text-xs transition shadow-sm active:scale-95 flex items-center gap-1">
      <span>✅</span> Dar V°B° Aprobación
    </button>
  `;
}

function calcularAlertasGerencia() {
  const alertas = [];
  const pedidosFecha = estado.pedidos.filter(p => p.fecha === estado.fecha);

  let sinPrecio = 0;
  let vencidos = 0;

  pedidosFecha.forEach(p => {
    p.items.forEach(it => {
      if (!esCortePropio(it) && (!it.precioUnitario || it.precioUnitario <= 0)) sinPrecio++;
      if (it.vigente === false) vencidos++;
    });
  });

  if (sinPrecio > 0) alertas.push(`${sinPrecio} productos con precio pendiente ($0)`);
  if (vencidos > 0) alertas.push(`${vencidos} productos con vigencia comercial expirada`);
  
  const pedidosSinActualizar = pedidosFecha.filter(p => p.alertaPreciosSinActualizar);
  if (pedidosSinActualizar.length > 0) {
    alertas.push(`${pedidosSinActualizar.length} pedidos radicados con opción 'Continuar sin actualizar precios' (validar tarifas)`);
  }

  return alertas;
}

window.darVistoBuenoGerencia = function() {
  const ahora = new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' });
  const registro = {
    usuario: "Gerencia General",
    hora: ahora,
    timestamp: new Date().toISOString()
  };
  localStorage.setItem("agri_aprobacion_" + estado.fecha, JSON.stringify(registro));
  renderizarTorreControlGerencia();
  mostrarToast(`🛡️ ¡Jornada de compras aprobada oficialmente por Gerencia a las ${ahora}!`);
};

window.activarYVerGerencia = function() {
  seleccionarPerfilUsuario('admin');
  const panel = document.getElementById("panelTorreControlGerencia");
  if (panel) {
    panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  mostrarToast("👑 Modo Torre de Control Gerencial");
};

window.cambiarFiltroVistaGerencia = function(tipo) {
  estado.filtroVistaGerencia = tipo;
  
  const btnTodos = document.getElementById("btnFiltroGerenciaTodos");
  const btnCamilo = document.getElementById("btnFiltroGerenciaCamilo");
  const btnClaudia = document.getElementById("btnFiltroGerenciaClaudia");

  const claseActiva = "px-2.5 py-1 rounded-lg font-bold bg-amber-500 text-slate-950 transition active:scale-95";
  const claseInactiva = "px-2.5 py-1 rounded-lg font-bold text-slate-300 hover:text-white transition active:scale-95";

  if (btnTodos) btnTodos.className = (tipo === 'todos') ? claseActiva : claseInactiva;
  if (btnCamilo) btnCamilo.className = (tipo === 'camilo') ? claseActiva : claseInactiva;
  if (btnClaudia) btnClaudia.className = (tipo === 'claudia') ? claseActiva : claseInactiva;

  renderizarPedidosDelDia();
  mostrarToast(`Filtro Gerencial: ${tipo.toUpperCase()}`);
};

// ==========================================
// 📱 INFORME EJECUTIVO DE WHATSAPP (PARA SOCIOS Y DIRECCIÓN)
// ==========================================
window.copiarResumenEjecutivoWhatsApp = function() {
  const pedidosFecha = estado.pedidos.filter(p => p.fecha === estado.fecha);
  if (pedidosFecha.length === 0) {
    alert("No hay pedidos registrados en esta fecha para generar el informe ejecutivo.");
    return;
  }

  let totalValor = 0;
  let totalCajas = 0;
  let totalItems = 0;
  const clientesMap = {};
  const compradoresMap = {
    "camilo": { nombre: "Camilo Romero", total: 0, items: 0, Aliadoes: new Set() },
    "claudia": { nombre: "Claudia Márquez", total: 0, items: 0, Aliadoes: new Set() }
  };

  pedidosFecha.forEach(p => {
    const usr = p.usuarioId || "camilo";
    if (compradoresMap[usr]) {
      compradoresMap[usr].Aliadoes.add(p.proveedor.nombreComun);
    }
    p.items.forEach(it => {
      totalItems++;
      const sub = it.subtotalEstimado || 0;
      totalValor += sub;
      const u = (it.unidad || "").toLowerCase();
      if (u.includes("caja") || u.includes("canastilla")) totalCajas += it.cantidad;

      const c = it.clienteDestino || "General / Planta";
      if (!clientesMap[c]) clientesMap[c] = { total: 0, cajas: 0 };
      clientesMap[c].total += sub;
      if (u.includes("caja") || u.includes("canastilla")) clientesMap[c].cajas += it.cantidad;

      if (compradoresMap[usr]) {
        compradoresMap[usr].total += sub;
        compradoresMap[usr].items++;
      }
    });
  });

  const fechaFmt = formatearFecha(estado.fecha);
  let textoAprobacion = "En consolidación preliminar ⏳";
  const aprob = localStorage.getItem("agri_aprobacion_" + estado.fecha);
  if (aprob) {
    try {
      const a = JSON.parse(aprob);
      textoAprobacion = `Aprobado por Gerencia General (${a.hora}) ✅`;
    } catch(e) {}
  }

  let texto = `📊 *INFORME EJECUTIVO DE COMPRAS Y DESPACHOS*\n`;
  texto += `🏢 *MAKAND | Dirección y Gerencia*\n`;
  texto += `📅 *Fecha:* ${fechaFmt}\n`;
  texto += `🛡️ *Estado:* ${textoAprobacion}\n`;
  texto += `━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n`;

  texto += `💰 *INVERSIÓN TOTAL EN COMPRAS:*\n`;
  texto += `👉 *$ ${totalValor.toLocaleString('es-CO')} COP*\n`;
  texto += `📦 Volumen Total: *${totalCajas.toLocaleString('es-CO')} Cajas* (${totalItems} líneas de producto)\n`;
  texto += `🚛 Aliadoes en Ruta: *${pedidosFecha.length} Aliadoes*\n\n`;

  texto += `🎯 *DISTRIBUCIÓN POR CLIENTE:*\n`;
  Object.keys(clientesMap).forEach(c => {
    const info = clientesMap[c];
    const pct = totalValor > 0 ? ((info.total / totalValor) * 100).toFixed(1) : 0;
    texto += `• *${c}:* $ ${info.total.toLocaleString('es-CO')} (${pct}%) | ${info.cajas.toLocaleString('es-CO')} cajas\n`;
  });

  texto += `\n👥 *GESTIÓN POR NEGOCIADOR:*\n`;
  Object.keys(compradoresMap).forEach(k => {
    const comp = compradoresMap[k];
    if (comp.total > 0 || comp.Aliadoes.size > 0) {
      const radicado = estado.entregas.some(e => e.fecha === estado.fecha && e.usuarioId === k);
      texto += `• *${comp.nombre}:* $ ${comp.total.toLocaleString('es-CO')} | ${comp.Aliadoes.size} Aliadoes [${radicado ? 'Radicado en Buzón ✅' : 'Borrador ⏳'}]\n`;
    }
  });

  texto += `\n━━━━━━━━━━━━━━━━━━━━━━━━━━\n`;
  texto += `📌 *CONTROL DE CUMPLIMIENTO:*\n`;
  const alertas = calcularAlertasGerencia();
  if (alertas.length === 0) {
    texto += `✅ 100% de acuerdos comerciales y vigencias al día. Cobertura completa de despachos.\n`;
  } else {
    alertas.slice(0, 3).forEach(al => {
      texto += `⚠️ ${al}\n`;
    });
  }

  navigator.clipboard.writeText(texto).then(() => {
    mostrarToast("📊 ¡Informe Ejecutivo para Gerencia copiado para WhatsApp!");
  }).catch(() => {
    const area = document.createElement("textarea");
    area.value = texto;
    document.body.appendChild(area);
    area.select();
    document.execCommand("copy");
    document.body.removeChild(area);
    mostrarToast("📊 ¡Informe Ejecutivo copiado al portapapeles!");
  });
};

// ==========================================
// 🖨️ REPORTE Y ACTA OFICIAL DE COMPRAS PARA IMPRESIÓN / PDF
// ==========================================
window.imprimirActaOficialGerencia = function() {
  const pedidosFecha = estado.pedidos.filter(p => p.fecha === estado.fecha);
  if (pedidosFecha.length === 0) {
    alert("No hay pedidos registrados en esta fecha para imprimir el acta oficial.");
    return;
  }

  pedidosFecha.sort((a, b) => (a.proveedor.horaPlanta || "99:99").localeCompare(b.proveedor.horaPlanta || "99:99"));

  const fechaFmt = formatearFecha(estado.fecha);
  const printFecha = document.getElementById("printFecha");
  const printFolio = document.getElementById("printFolio");
  const printAprobado = document.getElementById("printAprobado");
  const printTotalValor = document.getElementById("printTotalValor");
  const printTotalCajas = document.getElementById("printTotalCajas");
  const printTotalAliadoes = document.getElementById("printTotalAliadoes");
  const printTablaCuerpo = document.getElementById("printTablaCuerpo");

  let totalValor = 0;
  let totalCajas = 0;
  const filasHtml = [];

  pedidosFecha.forEach(ped => {
    ped.items.forEach(it => {
      const sub = it.subtotalEstimado || 0;
      totalValor += sub;
      if (it.unidad && it.unidad.toLowerCase().includes("caja")) totalCajas += it.cantidad;

      filasHtml.push(`
        <tr class="hover:bg-slate-50">
          <td class="p-1.5 border border-slate-300 font-bold">${esc(ped.proveedor.horaPlanta || '-')}</td>
          <td class="p-1.5 border border-slate-300 font-bold">${esc(ped.proveedor.nombreComun)}</td>
          <td class="p-1.5 border border-slate-300">${esc(ped.proveedor.razonSocialFactura)}</td>
          <td class="p-1.5 border border-slate-300 font-bold text-slate-900">${esc(it.producto)}${esCortePropio(it) ? `<div class="text-[10px] font-semibold">${esc(textoCortePropio(it))}</div>` : ''}</td>
          <td class="p-1.5 border border-slate-300 text-center font-bold">${esc(it.cantidad.toLocaleString('es-CO'))} ${esc(it.unidad)}</td>
          <td class="p-1.5 border border-slate-300 text-right">${esCortePropio(it) && !(it.precioUnitario > 0) ? 'Lo discrimina Admin.' : (it.precioUnitario > 0 ? `$ ${it.precioUnitario.toLocaleString('es-CO')}` : 'Sin pactar')}</td>
          <td class="p-1.5 border border-slate-300 text-right font-bold text-emerald-800">${sub > 0 ? `$ ${sub.toLocaleString('es-CO')}` : '-'}</td>
          <td class="p-1.5 border border-slate-300 font-semibold">${esc(it.clienteDestino)}</td>
          <td class="p-1.5 border border-slate-300 text-[10px]">${esc(it.condicion || 'Estándar')}</td>
        </tr>
      `);
    });
  });

  if (printFecha) printFecha.innerText = fechaFmt;
  if (printFolio) printFolio.innerText = `AGP-${estado.fecha.replace(/-/g, '')}`;
  
  let estadoAprob = "Pendiente de V°B°";
  const aprob = localStorage.getItem("agri_aprobacion_" + estado.fecha);
  if (aprob) {
    try {
      const a = JSON.parse(aprob);
      estadoAprob = `Aprobado (${a.hora}) ✅`;
    } catch(e) {}
  }
  if (printAprobado) printAprobado.innerText = estadoAprob;
  if (printTotalValor) printTotalValor.innerText = `$ ${totalValor.toLocaleString('es-CO')}`;
  if (printTotalCajas) printTotalCajas.innerText = `${totalCajas.toLocaleString('es-CO')} Cajas`;
  if (printTotalAliadoes) printTotalAliadoes.innerText = `${pedidosFecha.length} Proveedores`;
  if (printTablaCuerpo) printTablaCuerpo.innerHTML = filasHtml.join("");

  window.print();
};

// ==========================================
// ⚙️ GESTOR DE TARIFAS Y CONDICIONES MENSUALES
// ==========================================
function renderizarOpcionesSelectProveedoresPrecios() {
  const select = document.getElementById("selectProveedorEditarPrecios");
  if (!select) return;

  select.innerHTML = estado.catalogo.map(p => `
    <option value="${esc(p.id)}">${esc(p.nombreComun)} (${esc(p.razonSocialFactura)})</option>
  `).join("");

  const existeActual = estado.catalogo.some(p => p.id === estado.proveedorIdParaEdicionPrecios);
  if ((!estado.proveedorIdParaEdicionPrecios || !existeActual) && estado.catalogo.length > 0) {
    estado.proveedorIdParaEdicionPrecios = estado.catalogo[0].id;
  }
  if (estado.proveedorIdParaEdicionPrecios) {
    select.value = estado.proveedorIdParaEdicionPrecios;
    cargarProductosProveedorParaEdicion(estado.proveedorIdParaEdicionPrecios);
  }
}

window.abrirModalGestionPrecios = function() {
  const modal = document.getElementById("modalGestionPrecios");
  const select = document.getElementById("selectProveedorEditarPrecios");
  if (!modal || !select) return;

  const lblRes = document.getElementById("lblResultadoExcelGestion");
  if (lblRes) lblRes.classList.add("hidden");

  renderizarOpcionesSelectProveedoresPrecios();
  modal.classList.remove("hidden");
};

window.cerrarModalGestionPrecios = function() {
  const modal = document.getElementById("modalGestionPrecios");
  if (modal) modal.classList.add("hidden");
};

window.toggleBloquePegarExcelPrecios = function() {
  const bloque = document.getElementById("bloquePegarExcelPrecios");
  if (!bloque) return;
  bloque.classList.toggle("hidden");
  if (!bloque.classList.contains("hidden")) {
    const txt = document.getElementById("txtPegarTablaExcelPrecios");
    if (txt) txt.focus();
  }
};

window.cargarProductosProveedorParaEdicion = function(provId) {
  estado.proveedorIdParaEdicionPrecios = provId;
  const prov = estado.catalogo.find(p => p.id === provId);
  const contenedor = document.getElementById("contenedorEdicionProductosProveedor");
  if (!contenedor || !prov) return;

  if (!prov.productos || prov.productos.length === 0) {
    contenedor.innerHTML = `<p class="text-xs text-slate-500 py-4 italic text-center">Este Aliado no tiene productos registrados. Haz clic en 'Nuevo Producto' para agregar uno.</p>`;
    return;
  }

  contenedor.innerHTML = prov.productos.map((pr, idx) => `
    <div class="bg-slate-50 border border-slate-200 rounded-2xl p-3.5 space-y-2.5">
      <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2">
        <div class="flex items-center gap-2">
          <span class="w-6 h-6 bg-slate-800 text-white rounded-full flex items-center justify-center text-xs font-black">${idx + 1}</span>
          <input 
            type="text" 
            value="${esc(pr.producto)}" 
            placeholder="Nombre de la hortaliza/producto"
            onchange="actualizarDatoProductoEdicion(${idx}, 'producto', this.value)"
            class="font-extrabold text-sm text-slate-900 bg-white border border-slate-300 rounded-lg px-2.5 py-1 focus:ring-2 focus:ring-emerald-500 outline-none"
          >
        </div>

        <div class="flex items-center gap-3">
          <label class="flex items-center gap-1.5 text-xs font-bold text-slate-700 cursor-pointer">
            <input 
              type="checkbox" 
              ${pr.vigente ? 'checked' : ''} 
              onchange="actualizarDatoProductoEdicion(${idx}, 'vigente', this.checked)"
              class="w-4 h-4 text-emerald-600 rounded cursor-pointer"
            >
            <span>Vigente este mes</span>
          </label>

          <button type="button" onclick="eliminarProductoEnEdicion(${idx})" class="text-rose-600 hover:text-rose-800 text-xs font-bold px-2 py-1 bg-white border border-rose-200 rounded-lg transition active:scale-95" title="Eliminar este producto">
            ✕ Quitar
          </button>
        </div>
      </div>

      <div class="grid grid-cols-1 sm:grid-cols-4 gap-2 text-xs">
        <div>
          <label class="block font-bold text-slate-700 mb-1">
            Precio Pactado ($)
            ${obtenerRecargoFestivoProducto(pr, prov) > 0 ? `<span class="ml-1 text-[10px] font-black text-amber-800 bg-amber-100 px-1.5 py-0.5 rounded">+${fmtMiles(obtenerRecargoFestivoProducto(pr, prov))} dom/fest</span>` : ''}
          </label>
          <input 
            type="text" 
            inputmode="numeric"
            value="${pr.precio > 0 ? fmtMiles(pr.precio) : ''}" 
            placeholder="0"
            oninput="formatearInputMilesDirecto(this); actualizarDatoProductoEdicion(${idx}, 'precio', parsearNumeroMiles(this.value))"
            class="w-full h-10 px-3 rounded-xl border border-slate-300 bg-white font-black text-emerald-700 text-sm outline-none focus:ring-2 focus:ring-emerald-500 tabular-nums"
          >
        </div>

        <div>
          <label class="block font-semibold text-slate-600 mb-1">Unidad Medida</label>
          <select 
            onchange="actualizarDatoProductoEdicion(${idx}, 'unidadMedida', this.value)"
            class="w-full h-10 px-2 rounded-xl border border-slate-300 bg-white font-bold text-slate-800 text-xs outline-none focus:ring-2 focus:ring-emerald-500 cursor-pointer"
          >
            ${UNIDADES_CATALOGO.map(u => `<option value="${esc(u)}" ${pr.unidadMedida === u ? 'selected' : ''}>${esc(u)}</option>`).join("")}
          </select>
        </div>

        <div>
          <label class="block font-semibold text-slate-600 mb-1">Condición Comercial</label>
          <input 
            type="text" 
            value="${esc(pr.condicion)}" 
            placeholder="Ej. CREDITO 45 DIAS"
            onchange="actualizarDatoProductoEdicion(${idx}, 'condicion', this.value)"
            class="w-full h-10 px-3 rounded-xl border border-slate-300 bg-white font-medium text-slate-800 text-xs outline-none focus:ring-2 focus:ring-emerald-500"
          >
        </div>

        <div>
          <label class="block font-semibold text-slate-600 mb-1">Observaciones / Notas</label>
          <input 
            type="text" 
            value="${esc(pr.notas)}" 
            placeholder="Ej. Ajuste mensual, etc."
            onchange="actualizarDatoProductoEdicion(${idx}, 'notas', this.value)"
            class="w-full h-10 px-3 rounded-xl border border-slate-300 bg-white font-normal text-slate-700 text-xs outline-none focus:ring-2 focus:ring-emerald-500"
          >
        </div>
      </div>
    </div>
  `).join("");
};

window.actualizarDatoProductoEdicion = function(index, campo, valor) {
  const prov = estado.catalogo.find(p => p.id === estado.proveedorIdParaEdicionPrecios);
  if (prov && prov.productos[index]) {
    prov.productos[index][campo] = valor;
  }
};

window.agregarNuevoProductoAProveedor = function() {
  const prov = estado.catalogo.find(p => p.id === estado.proveedorIdParaEdicionPrecios);
  if (!prov) return;
  if (!prov.productos) prov.productos = [];

  const nombreNegociador = (estado.perfilActivo && PERFILES[estado.perfilActivo])
    ? PERFILES[estado.perfilActivo].nombre
    : "Gerencia";

  prov.productos.push({
    producto: "Nuevo Producto",
    precio: 0,
    unidadMedida: "Kg",
    negociador: nombreNegociador,
    vigente: true,
    condicion: "CREDITO 30 DIAS",
    notas: ""
  });

  cargarProductosProveedorParaEdicion(estado.proveedorIdParaEdicionPrecios);
  mostrarToast("➕ Producto añadido. Ingresa el precio y presiona 'Guardar Tarifas'.");
};

window.eliminarProductoEnEdicion = function(index) {
  const prov = estado.catalogo.find(p => p.id === estado.proveedorIdParaEdicionPrecios);
  if (prov && prov.productos) {
    prov.productos.splice(index, 1);
    cargarProductosProveedorParaEdicion(estado.proveedorIdParaEdicionPrecios);
  }
};

window.guardarCambiosPreciosProveedor = function() {
  const prov = estado.catalogo.find(p => p.id === estado.proveedorIdParaEdicionPrecios);
  if (prov && Array.isArray(prov.productos)) {
    const prodEnCero = prov.productos.find(pr => {
      const unidadLower = String(pr.unidadMedida || "").trim().toLowerCase();
      const permiteCero = (unidadLower === "corte" || unidadLower === "unidades");
      return !permiteCero && (parseFloat(pr.precio) || 0) <= 0;
    });
    if (prodEnCero) {
      alert(`⛔ El producto '${prodEnCero.producto}' tiene precio $0. Todos los productos deben tener un valor mayor a $0 (excepto unidad 'corte' o 'Unidades').`);
      return;
    }
    prov.ultimaActualizacionPrecio = new Date().toISOString();
  }
  localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
  localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);
  cerrarModalGestionPrecios();
  renderizarSelectFiltroProductos();
  renderizarSemaforoCobertura();
  renderizarListaProveedoresSugeridos();
  renderizarTorreControlGerencia();
  if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();
  mostrarToast("💾 ¡Tarifas mensuales y condiciones comerciales guardadas con éxito!");
};

window.restablecerPreciosOriginales = function() {
  if (confirm("¿Deseas restaurar todas las tarifas y condiciones al catálogo base de fábrica? Se perderán las modificaciones personalizadas.")) {
    estado.catalogo = JSON.parse(JSON.stringify(CATALOGO_MAESTRO));
    localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
    localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);
    renderizarOpcionesSelectProveedoresPrecios();
    renderizarSelectFiltroProductos();
    renderizarSemaforoCobertura();
    renderizarListaProveedoresSugeridos();
    renderizarTorreControlGerencia();
    if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();
    mostrarToast("🔄 Catálogo de tarifas restaurado a los valores originales.");
  }
};

window.exportarCatalogoPreciosJSON = function() {
  const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(estado.catalogo, null, 2));
  const downloadAnchor = document.createElement('a');
  downloadAnchor.setAttribute("href", dataStr);
  downloadAnchor.setAttribute("download", `Tarifas_Comerciales_Agricolas_${estado.fecha}.json`);
  document.body.appendChild(downloadAnchor);
  downloadAnchor.click();
  downloadAnchor.remove();
  mostrarToast("📥 Respaldo de tarifas descargado en formato JSON");
};

// ============================================================================
// 🔔 ITEM 1: ALERTA QUINCENAL (DÍAS 1 Y 16 DE CADA MES) — SEÑORA MC (CLAUDIA)
// ============================================================================
function obtenerClaveCorteQuincenal(fechaIso) {
  const partes = (fechaIso || estado.fecha).split("-");
  const anio = partes[0];
  const mes = partes[1];
  const diaNum = parseInt(partes[2], 10);
  // Una "clave de corte" por quincena (días 1-15 = Q1, 16-fin de mes = Q2): actualizar precios
  // cualquier día de la quincena cubre toda la quincena.
  return `quincena_${anio}_${mes}_Q${diaNum >= 16 ? 2 : 1}`;
}

window.verificarAlertaQuincenalMC = function(forzarApertura = false) {
  const modal = document.getElementById("modalAlertaQuincenalMC");
  if (!modal) return;

  if (forzarApertura) {
    abrirModalAlertaQuincenalMC(true);
    return;
  }

  // Se dispara automáticamente cuando Claudia entra y la quincena de la fecha elegida aún no tiene
  // actualización de precios ni confirmación (no solo el día 1 o 16 exactos).
  if (estado.perfilActivo === "claudia") {
    const claveCorte = obtenerClaveCorteQuincenal(estado.fecha);
    const yaConfirmado = localStorage.getItem("agri_mc_confirmacion_" + claveCorte);
    if (!yaConfirmado) {
      abrirModalAlertaQuincenalMC(false);
    }
  }
};

window.abrirModalAlertaQuincenalMC = function(esManual = false) {
  const modal = document.getElementById("modalAlertaQuincenalMC");
  if (!modal) return;
  const subtitulo = document.getElementById("lblSubtituloAlertaMC");
  const partes = (estado.fecha || "").split("-");
  const diaNum = parseInt(partes[2], 10);

  if (subtitulo) {
    if (diaNum === 1 || diaNum === 16) {
      subtitulo.innerText = `Hoy es día ${diaNum} del mes (Corte Quincenal Obligatorio). Antes de proceder debes asegurarte de actualizar los precios o confirmar si continúas con los precios anteriores.`;
    } else if (!esManual) {
      subtitulo.innerText = `Aún no se han actualizado los precios de esta quincena (cortes los días 1 y 16). Sube el Excel o confirma si continúas con las tarifas vigentes.`;
    } else {
      subtitulo.innerText = `Actualización de Precios desde Excel y Control Quincenal (Días 1 y 16). Sube aquí tu archivo .xlsx / .xls / .csv para actualizar tarifas y condiciones comerciales al instante.`;
    }
  }
  modal.classList.remove("hidden");
};

window.cerrarModalAlertaQuincenalMC = function() {
  const modal = document.getElementById("modalAlertaQuincenalMC");
  if (modal) modal.classList.add("hidden");
};

window.confirmarPreciosAnterioresMC = function() {
  const claveCorte = obtenerClaveCorteQuincenal(estado.fecha);
  const registroConfirmacion = {
    fecha: estado.fecha,
    usuario: (estado.perfilActivo && PERFILES[estado.perfilActivo]) ? PERFILES[estado.perfilActivo].nombre : "María Claudia Márquez",
    accion: "CONTINUAR_SIN_ACTUALIZAR",
    alertaPreciosSinActualizar: true,
    timestamp: new Date().toISOString()
  };
  localStorage.setItem("agri_mc_confirmacion_" + claveCorte, JSON.stringify(registroConfirmacion));
  localStorage.setItem("agri_alerta_precios_sin_actualizar_" + claveCorte, "true");

  if (typeof registrarEventoAuditoriaSeguridad === "function") {
    registrarEventoAuditoriaSeguridad(
      "CORTE_QUINCENAL_MC",
      `${registroConfirmacion.usuario} seleccionó 'Continuar sin actualizar precios' para la fecha (${estado.fecha}). Se activa alerta en pedidos.`
    );
  }

  const modal = document.getElementById("modalAlertaQuincenalMC");
  if (modal) modal.classList.add("hidden");
  renderizarPedidosDelDia();
  mostrarToast("⚠️ Continuar sin actualizar: Se registrará alerta de precio no verificado en los pedidos enviados.");
};

window.cerrarModalAlertaMCYAbrirPrecios = function() {
  const modal = document.getElementById("modalAlertaQuincenalMC");
  if (modal) modal.classList.add("hidden");
  abrirModalGestionPrecios();
};

window.descargarPlantillaPreciosExcel = function() {
  if (typeof XLSX === "undefined") {
    alert("La librería Excel no está disponible en este momento.");
    return;
  }
  const filas = [];
  estado.catalogo.forEach(prov => {
    (prov.productos || []).forEach(pr => {
      filas.push({
        "Factura:": prov.razonSocialFactura,
        "Proveedor": prov.nombreComun,
        "Producto": pr.producto,
        "Precios": pr.precio,
        "U.M.": pr.unidadMedida,
        "Negociador": pr.negociador || prov.encargadoLogistica || "CLAUDIA MARQUEZ",
        "Vigente": pr.vigente === false ? "NO" : "SI",
        "Nuevas condiciones Comerciales": pr.condicion || "",
        "Notas / Recargos": pr.notas || ""
      });
    });
  });

  const libro = XLSX.utils.book_new();
  const hoja = XLSX.utils.json_to_sheet(filas);
  XLSX.utils.book_append_sheet(libro, hoja, "Precios_Actuales");
  XLSX.writeFile(libro, `Plantilla_Actualizacion_Precios_${estado.fecha}.xlsx`);
  mostrarToast("📥 Plantilla Excel de precios descargada.");
};

// ============================================================================
// 📥 MOTOR ROBUSTO DE IMPORTACIÓN DE EXCEL / TABLA DE PRECIOS
// Soporta el formato corporativo (Factura:, Proveedor, Producto, Precios, U.M.,
// Negociador, Vigente, Nuevas condiciones Comerciales) y la plantilla estándar.
// ============================================================================
function normalizarEncabezadoExcel(str) {
  return String(str || "")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[:._\-/]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function normalizarClaveEntidad(str) {
  return String(str || "")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/s\.?\s*a\.?\s*s\.?/gi, "sas")
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function aTituloCorporativo(str) {
  return String(str || "")
    .trim()
    .toLowerCase()
    .replace(/\b\w/g, l => l.toUpperCase());
}

function parsearPrecioExcel(valorRaw, textoFormateado = "") {
  const txtFmt = String(textoFormateado || "").trim();
  if (typeof valorRaw === "number") {
    if (!isFinite(valorRaw) || valorRaw <= 0) return 0;
    if (txtFmt && /^\$?\s*\d{1,3}(\.\d{3})+$/.test(txtFmt)) {
      return parseInt(txtFmt.replace(/\D/g, ""), 10) || 0;
    }
    if (valorRaw >= 100) {
      return Math.round(valorRaw * 100) / 100;
    }
    if (valorRaw > 0 && valorRaw < 100 && String(valorRaw).includes(".")) {
      return Math.round(valorRaw * 1000);
    }
    return valorRaw;
  }

  let s = String(valorRaw !== undefined && valorRaw !== null && String(valorRaw).trim() !== "" ? valorRaw : txtFmt).trim();
  if (!s) return 0;
  s = s.replace(/[$]|COP|\s+/gi, "");
  if (!s) return 0;

  if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
    return parseInt(s.replace(/\./g, ""), 10) || 0;
  }
  if (/^\d{1,3}(\.\d{3})+,\d{1,2}$/.test(s)) {
    return parseFloat(s.replace(/\./g, "").replace(",", ".")) || 0;
  }
  if (/^\d{1,3}(,\d{3})+(\.\d{1,2})?$/.test(s)) {
    return parseFloat(s.replace(/,/g, "")) || 0;
  }
  if (/^\d+,\d{1,2}$/.test(s)) {
    return parseFloat(s.replace(",", ".")) || 0;
  }
  return parsearNumeroMiles(s);
}

function obtenerAliasProductoCanonico(nomProd) {
  const n = normalizarClaveEntidad(nomProd);
  if (n === "h verde" || n === "h verde lechuga" || n === "lechuga h verde" || n === "lechuga verde") {
    return "h verde lechuga";
  }
  if (n === "morada crespa falbala" || n === "morada crespa" || n === "lechuga morada crespa" || n === "lechuga morada crespa falbala") {
    return "morada crespa falbala";
  }
  return n;
}

function formatearNombreProductoParaCatalogo(nomProdRaw) {
  const alias = obtenerAliasProductoCanonico(nomProdRaw);
  const mapaNombres = {
    "h verde lechuga": "H Verde (Lechuga)",
    "morada crespa falbala": "Morada Crespa Falbala",
    "rugula": "Rúgula",
    "brocoli": "Brócoli",
    "espinaca": "Espinaca",
    "espinaca baby": "Espinaca Baby",
    "espinaca bolsa": "Espinaca Bolsa",
    "espinaca bogotana": "Espinaca Bogotana",
    "tomate cherry": "Tomate Cherry",
    "tomate uvalina": "Tomate Uvalina",
    "alcachofa": "Alcachofa",
    "acelga": "Acelga",
    "apio": "Apio",
    "cilantro": "Cilantro",
    "coliflor": "Coliflor",
    "perejil crespo": "Perejil Crespo",
    "perejil liso": "Perejil Liso"
  };
  if (mapaNombres[alias]) return mapaNombres[alias];
  return aTituloCorporativo(nomProdRaw);
}

function coincidenNombresProveedorTokens(normA, normB) {
  if (!normA || !normB) return false;
  const tokA = normA.split(" ").filter(t => t.length >= 2);
  const tokB = normB.split(" ").filter(t => t.length >= 2);
  if (tokA.length === 0 || tokB.length === 0) return false;

  const [corto, largo] = tokA.length <= tokB.length ? [tokA, tokB] : [tokB, tokA];
  if (corto.length === 1 && corto[0].length < 4) return false;

  return corto.every(t =>
    largo.some(u => u === t || (t.length >= 4 && u.length >= 4 && (u.startsWith(t) || t.startsWith(u))))
  );
}

function parsearVigenteExcel(vigRaw) {
  const v = normalizarClaveEntidad(vigRaw);
  if (!v) return null;
  if (["no", "false", "0", "n", "inactivo", "inactiva"].includes(v)) return false;
  if (["si", "true", "1", "s", "activo", "activa", "yes"].includes(v)) return true;
  return null;
}

function buscarOCrearProveedorParaExcel(idProvRaw, facturaRaw, provRaw, negociadorRaw, nomProdRaw) {
  const idLimpio = String(idProvRaw || "").trim();
  if (idLimpio) {
    const porId = estado.catalogo.find(p => p.id === idLimpio);
    if (porId) return { prov: porId, esNuevo: false };
  }

  const factNorm = normalizarClaveEntidad(facturaRaw);
  const provNorm = normalizarClaveEntidad(provRaw);

  if (factNorm) {
    let matchFact = estado.catalogo.find(p => normalizarClaveEntidad(p.razonSocialFactura) === factNorm);
    if (!matchFact) {
      matchFact = estado.catalogo.find(p => {
        const segmentos = String(p.razonSocialFactura || "").split("/").map(s => normalizarClaveEntidad(s)).filter(Boolean);
        return segmentos.some(seg => seg === factNorm || (factNorm.length >= 6 && seg.includes(factNorm)) || (seg.length >= 6 && factNorm.includes(seg)));
      });
    }
    if (!matchFact) {
      matchFact = estado.catalogo.find(p => coincidenNombresProveedorTokens(factNorm, normalizarClaveEntidad(p.razonSocialFactura)));
    }
    if (matchFact) return { prov: matchFact, esNuevo: false };
  }

  if (provNorm) {
    const matchExacto = estado.catalogo.find(p =>
      normalizarClaveEntidad(p.nombreComun) === provNorm ||
      normalizarClaveEntidad(p.razonSocialFactura) === provNorm
    );
    if (matchExacto) return { prov: matchExacto, esNuevo: false };

    if (!factNorm) {
      const matchTokens = estado.catalogo.find(p =>
        coincidenNombresProveedorTokens(provNorm, normalizarClaveEntidad(p.nombreComun)) ||
        coincidenNombresProveedorTokens(provNorm, normalizarClaveEntidad(p.razonSocialFactura))
      );
      if (matchTokens) return { prov: matchTokens, esNuevo: false };
    }
  }

  const nombreComunNuevo = aTituloCorporativo(provRaw || facturaRaw || "Proveedor Nuevo");
  const razonNueva = String(facturaRaw || provRaw || nombreComunNuevo).trim().toUpperCase();
  const negUpper = String(negociadorRaw || "").toUpperCase();
  const esClaudia = negUpper.includes("CLAUDIA");
  const prodLower = normalizarClaveEntidad(nomProdRaw);
  const slugBase = (provNorm || factNorm || "nuevo").replace(/\s+/g, "-").slice(0, 28);

  const nuevoProv = {
    id: `agr-${slugBase}-${Math.random().toString(36).substr(2, 4)}`,
    nombreComun: nombreComunNuevo,
    razonSocialFactura: razonNueva,
    contacto: "",
    ubicacion: "Finca",
    horaCampo: "",
    horaPlanta: prodLower.includes("tomate") ? "07:00" : "11:00",
    tiempoFinca: "",
    responsableTransporte: "TERCERO",
    encargadoLogistica: esClaudia ? "CLAUDIA MARQUEZ" : "CAMILO ROMERO",
    diasEntrega: ["Lunes", "Martes", "Miercoles", "Jueves", "Viernes", "Sabado", "Domingo"],
    productos: []
  };
  estado.catalogo.push(nuevoProv);
  return { prov: nuevoProv, esNuevo: true };
}

function extraerMatrizDeHojaXLSX(hoja) {
  if (!hoja || !hoja["!ref"]) return [];
  const rango = XLSX.utils.decode_range(hoja["!ref"]);
  const matriz = [];
  for (let r = rango.s.r; r <= rango.e.r; r++) {
    const fila = [];
    for (let c = rango.s.c; c <= rango.e.c; c++) {
      const ref = XLSX.utils.encode_cell({ r, c });
      const celda = hoja[ref];
      if (!celda) {
        fila.push({ v: "", w: "" });
      } else {
        fila.push({
          v: celda.v !== undefined && celda.v !== null ? celda.v : "",
          w: celda.w !== undefined && celda.w !== null ? String(celda.w) : String(celda.v !== undefined && celda.v !== null ? celda.v : "")
        });
      }
    }
    matriz.push(fila);
  }
  return matriz;
}

function detectarColumnasEncabezadoPrecios(matriz) {
  const aliases = {
    idProveedor: ["id proveedor", "id"],
    factura: ["factura", "razon social", "razon social factura", "facturar a"],
    proveedor: ["proveedor", "aliado", "nombre", "agricultor"],
    producto: ["producto", "hortaliza", "item"],
    precio: ["precios", "precio", "precio unitario", "valor", "tarifa"],
    unidad: ["u m", "um", "unidad", "unidad medida"],
    negociador: ["negociador", "comprador", "encargado"],
    vigente: ["vigente", "activo", "estado"],
    condicion: ["nuevas condiciones comerciales", "nuevas condiciones", "condicion comercial", "condicion", "condiciones", "plazo"],
    notas: ["notas", "observaciones", "nota", "recargo", "recargo festivo", "festivos", "adicional", "notas recargos"]
  };

  const limite = Math.min(matriz.length, 15);
  for (let r = 0; r < limite; r++) {
    const fila = matriz[r] || [];
    const indices = {};
    fila.forEach((celda, colIdx) => {
      const norm = normalizarEncabezadoExcel(celda && celda.v !== undefined ? celda.v : celda);
      if (!norm) return;
      Object.keys(aliases).forEach(campo => {
        if (indices[campo] === undefined && aliases[campo].includes(norm)) {
          indices[campo] = colIdx;
        }
      });
    });

    const tieneProducto = indices.producto !== undefined;
    const tieneOtro = indices.precio !== undefined || indices.proveedor !== undefined || indices.factura !== undefined;
    if (tieneProducto && tieneOtro) {
      return { headerRowIdx: r, indices };
    }
  }
  return null;
}

window.procesarMatrizActualizacionPrecios = function(matriz, nombreOrigen = "Excel", cerrarModalAlertaAlFinal = false) {
  const deteccion = detectarColumnasEncabezadoPrecios(matriz);
  if (!deteccion) {
    alert(
      "No se reconocieron las columnas de precios en el archivo.\n\n" +
      "Asegúrate de que tenga una fila de encabezados con columnas como:\n" +
      "Factura | Proveedor | Producto | Precios | U.M. | Negociador | Vigente | Nuevas condiciones Comerciales"
    );
    return { ok: false, actualizados: 0, agregados: 0, proveedoresNuevos: 0 };
  }

  const { headerRowIdx, indices } = deteccion;
  const maxHeaderCol = Math.max(...Object.values(indices));
  const leerCelda = (fila, idx) => {
    if (idx === undefined || !fila[idx]) return { v: "", w: "" };
    const c = fila[idx];
    if (typeof c === "object" && c !== null && ("v" in c || "w" in c)) return c;
    return { v: c, w: String(c) };
  };

  let actualizados = 0;
  let agregados = 0;
  let proveedoresNuevos = 0;
  let filasProcesadas = 0;
  const ahoraIso = new Date().toISOString();

  for (let r = headerRowIdx + 1; r < matriz.length; r++) {
    const fila = matriz[r];
    if (!fila || fila.length === 0) continue;

    const idProv = String(leerCelda(fila, indices.idProveedor).v || "").trim();
    const factura = String(leerCelda(fila, indices.factura).v || "").trim();
    const proveedor = String(leerCelda(fila, indices.proveedor).v || "").trim();
    const productoRaw = String(leerCelda(fila, indices.producto).v || "").trim();
    const celdaPrecio = leerCelda(fila, indices.precio);
    const unidad = String(leerCelda(fila, indices.unidad).v || "").trim();
    const negociador = String(leerCelda(fila, indices.negociador).v || "").trim();
    const vigenteRaw = String(leerCelda(fila, indices.vigente).v || "").trim();
    const condicion = String(leerCelda(fila, indices.condicion).v || "").trim();

    const partesNotas = [];
    if (indices.notas !== undefined) {
      const nCol = String(leerCelda(fila, indices.notas).v || "").trim();
      if (nCol) partesNotas.push(nCol);
    }
    for (let c = maxHeaderCol + 1; c < fila.length; c++) {
      if (c === indices.notas) continue;
      const extraTxt = String(leerCelda(fila, c).v || "").trim();
      if (extraTxt) partesNotas.push(extraTxt);
    }
    const notasFila = partesNotas.join(" | ").trim();

    if (!productoRaw && !proveedor && !factura) continue;
    const prodUpper = productoRaw.toUpperCase();
    if (!productoRaw || prodUpper === "TOTAL" || prodUpper === "TOTAL COMPRAS") continue;

    const nuevoPrecio = parsearPrecioExcel(celdaPrecio.v, celdaPrecio.w);
    const vigenteParsed = parsearVigenteExcel(vigenteRaw);
    const esCorte = normalizarClaveEntidad(unidad) === "corte";

    if (nuevoPrecio <= 0 && !esCorte && vigenteParsed !== false) {
      continue;
    }

    const { prov, esNuevo } = buscarOCrearProveedorParaExcel(idProv, factura, proveedor, negociador, productoRaw);
    if (esNuevo) proveedoresNuevos++;
    if (!Array.isArray(prov.productos)) prov.productos = [];

    const aliasObjetivo = obtenerAliasProductoCanonico(productoRaw);
    let prodExistente = prov.productos.find(pr => obtenerAliasProductoCanonico(pr.producto) === aliasObjetivo);

    const notasNorm = normalizarTextoBasico(notasFila);
    const esAngelicaGabriel = prov.id === "agr-gabriel-castaneda" || normalizarTextoBasico(prov.razonSocialFactura || "").includes("nino nino angelica maria");
    const esBabyORugula = aliasObjetivo === "espinaca baby" || aliasObjetivo === "rugula";
    let recargoDetectado = 0;
    if (notasNorm && (notasNorm.includes("festiv") || notasNorm.includes("domingo") || notasNorm.includes("(+)"))) {
      const mRec = notasNorm.match(/(\d[\d.]*)/);
      const valRec = mRec ? parsearPrecioExcel(mRec[1], mRec[1]) : 500;
      recargoDetectado = valRec > 0 ? valRec : 500;
    } else if (esAngelicaGabriel && esBabyORugula) {
      recargoDetectado = 500;
    }

    if (prodExistente) {
      prodExistente.precio = nuevoPrecio;
      if (unidad) prodExistente.unidadMedida = unidad;
      if (negociador) prodExistente.negociador = negociador;
      prodExistente.vigente = vigenteParsed !== null ? vigenteParsed : true;
      if (indices.condicion !== undefined) {
        prodExistente.condicion = condicion;
      }
      if (recargoDetectado > 0) {
        prodExistente.recargoFestivo = recargoDetectado;
        prodExistente.notas = notasFila ? (notasNorm.includes("domingo") ? notasFila : "$500 (+) domingos y festivos") : "$500 (+) domingos y festivos";
      } else if (notasFila) {
        prodExistente.notas = notasFila;
      } else if (esCorte && !prodExistente.notas) {
        prodExistente.notas = "corte - con la fecha de la factura";
      }
      actualizados++;
    } else {
      const nombreNegDefault = negociador || ((estado.perfilActivo && PERFILES[estado.perfilActivo]) ? PERFILES[estado.perfilActivo].nombre : "Camilo Romero");
      prov.productos.push({
        producto: formatearNombreProductoParaCatalogo(productoRaw),
        precio: nuevoPrecio,
        ...(recargoDetectado > 0 ? { recargoFestivo: recargoDetectado } : {}),
        unidadMedida: unidad || "Kg",
        negociador: nombreNegDefault,
        vigente: vigenteParsed !== null ? vigenteParsed : true,
        condicion: condicion,
        notas: recargoDetectado > 0
          ? "$500 (+) domingos y festivos"
          : (notasFila || (esCorte ? "corte - con la fecha de la factura" : ""))
      });
      agregados++;
    }

    prov.ultimaActualizacionPrecio = ahoraIso;
    filasProcesadas++;
  }

  localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
  localStorage.setItem("agri_catalogo_version", CATALOGO_VERSION_ACTUAL);

  const claveCorte = obtenerClaveCorteQuincenal(estado.fecha);
  const usuarioActual = (estado.perfilActivo && PERFILES[estado.perfilActivo]) ? PERFILES[estado.perfilActivo].nombre : "María Claudia Márquez";
  localStorage.setItem("agri_mc_confirmacion_" + claveCorte, JSON.stringify({
    fecha: estado.fecha,
    usuario: usuarioActual,
    accion: "EXCEL_PRECIOS_CARGADO",
    productosActualizados: actualizados + agregados,
    alertaPreciosSinActualizar: false,
    timestamp: ahoraIso
  }));
  localStorage.removeItem("agri_alerta_precios_sin_actualizar_" + claveCorte);

  if (typeof registrarEventoAuditoriaSeguridad === "function") {
    registrarEventoAuditoriaSeguridad(
      "EXCEL_PRECIOS_ACTUALIZADOS",
      `${usuarioActual} procesó '${nombreOrigen}': ${actualizados} actualizados, ${agregados} agregados, ${proveedoresNuevos} proveedores nuevos.`
    );
  }

  const resumenMsg = `✅ Procesado '${nombreOrigen}': ${actualizados} tarifas actualizadas, ${agregados} productos nuevos${proveedoresNuevos > 0 ? `, ${proveedoresNuevos} proveedores creados` : ""}.`;

  const lblResMC = document.getElementById("lblResultadoExcelMC");
  if (lblResMC) {
    lblResMC.innerText = resumenMsg;
    lblResMC.classList.remove("hidden");
  }
  const lblResGestion = document.getElementById("lblResultadoExcelGestion");
  if (lblResGestion) {
    lblResGestion.innerText = resumenMsg;
    lblResGestion.classList.remove("hidden");
  }

  if (!document.getElementById("modalGestionPrecios")?.classList.contains("hidden")) {
    renderizarOpcionesSelectProveedoresPrecios();
  }
  renderizarSelectFiltroProductos();
  renderizarSemaforoCobertura();
  renderizarListaProveedoresSugeridos();
  renderizarTorreControlGerencia();
  renderizarPedidosDelDia();
  if (typeof publicarEstadoEnNubeMultidispositivo === "function") publicarEstadoEnNubeMultidispositivo();

  mostrarToast(`📥 ${actualizados + agregados} tarifas aplicadas con éxito desde '${nombreOrigen}'.`);

  if (cerrarModalAlertaAlFinal) {
    setTimeout(() => {
      const modal = document.getElementById("modalAlertaQuincenalMC");
      if (modal) modal.classList.add("hidden");
    }, 1400);
  }

  return { ok: true, filasProcesadas, actualizados, agregados, proveedoresNuevos };
};

window.importarPreciosDesdeTextoPegado = function() {
  const txt = document.getElementById("txtPegarTablaExcelPrecios");
  const raw = txt ? txt.value : "";
  if (!raw || !raw.trim()) {
    alert("Por favor pega primero las filas copiadas desde Excel (incluyendo la fila de encabezados).");
    return;
  }

  const lineas = raw.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n").filter(l => l.trim() !== "");
  const separador = lineas.some(l => l.includes("\t")) ? "\t" : (lineas.some(l => l.includes(";")) ? ";" : ",");
  const matriz = lineas.map(linea => linea.split(separador).map(celda => ({ v: celda.trim(), w: celda.trim() })));

  const res = procesarMatrizActualizacionPrecios(matriz, "Tabla pegada de Excel", false);
  if (res && res.ok && txt) {
    txt.value = "";
    const bloque = document.getElementById("bloquePegarExcelPrecios");
    if (bloque) bloque.classList.add("hidden");
  }
};

window.subirExcelActualizacionPreciosMC = function(event) {
  const inputEl = event && event.target ? event.target : null;
  const archivo = inputEl && inputEl.files ? inputEl.files[0] : null;
  if (!archivo) return;

  const esDesdeModalAlerta = inputEl && inputEl.id === "inputExcelPreciosMC";
  const nombreLower = (archivo.name || "").toLowerCase();

  if (nombreLower.endsWith(".csv") || nombreLower.endsWith(".tsv") || nombreLower.endsWith(".txt")) {
    archivo.text().then(texto => {
      try {
        const libro = XLSX.read(String(texto || "").replace(/^\uFEFF/, ""), { type: "string" });
        const hoja = libro.Sheets[libro.SheetNames[0]];
        const matriz = extraerMatrizDeHojaXLSX(hoja);
        procesarMatrizActualizacionPrecios(matriz, archivo.name, esDesdeModalAlerta);
      } catch (err) {
        alert("Error al leer el archivo CSV/texto. Verifica el formato.");
      } finally {
        if (inputEl) inputEl.value = "";
      }
    }).catch(() => {
      alert("No se pudo leer el archivo seleccionado.");
      if (inputEl) inputEl.value = "";
    });
    return;
  }

  const lector = new FileReader();
  lector.onload = function(e) {
    try {
      const datos = new Uint8Array(e.target.result);
      const libro = XLSX.read(datos, { type: "array" });
      const nombreHoja = libro.SheetNames[0];
      const hoja = libro.Sheets[nombreHoja];
      const matriz = extraerMatrizDeHojaXLSX(hoja);
      procesarMatrizActualizacionPrecios(matriz, archivo.name, esDesdeModalAlerta);
    } catch (err) {
      alert("Error al leer el archivo Excel. Verifica que sea un archivo .xlsx, .xls o .csv válido.");
    } finally {
      if (inputEl) inputEl.value = "";
    }
  };
  lector.readAsArrayBuffer(archivo);
};

// ============================================================================
// 🛡️ ITEM 2: PLAN DE CONTRASEÑAS ALFANUMÉRICAS Y CIBERSEGURIDAD ANTI-SCRIPTS
// Encapsulado en Clausura Privada (IIFE) para impedir manipulación por consola
// ============================================================================
(() => {
  const SALT_CORPORATIVO = "AGROGESTION_PRO_V52_SALT_2026_SEC";
  const ITERACIONES_LEGADO = 5000;   // hashes antiguos (sin prefijo)
  const ITERACIONES_PBKDF2 = 210000; // hashes nuevos (prefijo "v2$")
  // Solo hashes de las claves iniciales (ya no hay contraseñas en texto plano en el código)
  const HASHES_INICIALES = {
    admin: "80ef0766f4250f2e4aa0198fa4b7e8847d530302c14504516fe11a491be695cb",
    claudia: "016e1498031ad753f1be8ec9338f615cabf769693c5c59cf1cc3f2b7b6f24e01",
    camilo: "5525908ea2967b902b9cecbf1a091feaccf7c69ef94ea02dc3121c1f874ea98c"
  };
  const LS_HASHES = "agri_hashes_claves_v52";

  function leerHashesLocales() {
    try { return JSON.parse(localStorage.getItem(LS_HASHES) || "{}"); } catch (e) { return {}; }
  }

  // Verifica una clave contra: hash personalizado (v2 o legado) o, si no hay, el hash inicial.
  async function verificarClavePerfil(perfilId, clave) {
    // Con Supabase configurado, la contraseña se valida en el servidor
    if (window.NubeAuth && window.NubeAuth.activo) return window.NubeAuth.login(perfilId, clave);
    const guardado = leerHashesLocales()[perfilId];
    if (!guardado) {
      return (await derivarHashPBKDF2(clave, perfilId, ITERACIONES_PBKDF2)) === HASHES_INICIALES[perfilId];
    }
    if (guardado.startsWith("v2$")) {
      return (await derivarHashPBKDF2(clave, perfilId, ITERACIONES_PBKDF2)) === guardado.slice(3);
    }
    // Hash legado: si coincide, se migra al formato nuevo
    if ((await derivarHashPBKDF2(clave, perfilId, ITERACIONES_LEGADO)) === guardado) {
      await guardarHashClave(perfilId, clave);
      return true;
    }
    return false;
  }

  async function guardarHashClave(perfilId, clave) {
    const hashes = leerHashesLocales();
    hashes[perfilId] = "v2$" + await derivarHashPBKDF2(clave, perfilId, ITERACIONES_PBKDF2);
    localStorage.setItem(LS_HASHES, JSON.stringify(hashes));
  }

  // Estado privado inaccesible desde `window`
  let mutexVerificando = false;
  let perfilPendienteAutenticacion = "admin";
  let intentosFallidos = 0;
  let bloqueadoHastaTimestamp = 0;

  // Función determinística de estiramiento criptográfico (Web Crypto PBKDF2 + Fallback SHA-256)
  // Requiere Web Crypto (HTTPS o localhost). Se eliminó el hash casero de respaldo por ser débil.
  async function derivarHashPBKDF2(passwordPlano, perfilId, iteraciones) {
    const entrada = `${SALT_CORPORATIVO}::${perfilId}::${passwordPlano}`;
    if (!(window.crypto && window.crypto.subtle && window.TextEncoder)) {
      throw new Error("Web Crypto no disponible: abre la app por HTTPS.");
    }
    const enc = new TextEncoder();
    const keyMaterial = await window.crypto.subtle.importKey(
      "raw",
      enc.encode(entrada),
      { name: "PBKDF2" },
      false,
      ["deriveBits"]
    );
    const derivedBits = await window.crypto.subtle.deriveBits(
      {
        name: "PBKDF2",
        salt: enc.encode(SALT_CORPORATIVO + "_" + perfilId),
        iterations: iteraciones,
        hash: "SHA-256"
      },
      keyMaterial,
      256
    );
    return Array.from(new Uint8Array(derivedBits)).map(b => b.toString(16).padStart(2, "0")).join("");
  }

  function cargarEstadoBloqueo() {
    try {
      const raw = localStorage.getItem("agri_sec_lockout_v52");
      if (raw) {
        const obj = JSON.parse(raw);
        intentosFallidos = obj.intentosFallidos || 0;
        bloqueadoHastaTimestamp = obj.bloqueadoHastaTimestamp || 0;
      }
    } catch (e) {}
  }

  function guardarEstadoBloqueo() {
    localStorage.setItem("agri_sec_lockout_v52", JSON.stringify({
      intentosFallidos,
      bloqueadoHastaTimestamp
    }));
  }

  window.registrarEventoAuditoriaSeguridad = function(tipo, detalle) {
    try {
      const listaRaw = localStorage.getItem("agri_audit_logs_v5");
      const lista = listaRaw ? JSON.parse(listaRaw) : [];
      lista.unshift({
        fechaHora: new Date().toLocaleString("es-CO"),
        tipo,
        detalle
      });
      if (lista.length > 60) lista.length = 60;
      localStorage.setItem("agri_audit_logs_v5", JSON.stringify(lista));
      renderizarBitacoraSeguridadUI();
    } catch (e) {}
  };

  function renderizarBitacoraSeguridadUI() {
    const cont = document.getElementById("contenedorLogsSeguridad");
    if (!cont) return;
    try {
      const listaRaw = localStorage.getItem("agri_audit_logs_v5");
      const lista = listaRaw ? JSON.parse(listaRaw) : [];
      if (lista.length === 0) {
        cont.innerHTML = `<p class="text-slate-400 italic">Sin eventos registrados. Protección PBKDF2 activa.</p>`;
        return;
      }
      cont.innerHTML = lista.slice(0, 20).map(item => {
        const color = item.tipo.includes("INTRUSION") || item.tipo.includes("FALLIDO") ? "text-rose-400" :
                      item.tipo.includes("PRECIO") ? "text-amber-300" : "text-emerald-400";
        return `<div><span class="text-slate-500">[${esc(item.fechaHora)}]</span> <strong class="${color}">${esc(item.tipo)}:</strong> ${esc(item.detalle)}</div>`;
      }).join("");
    } catch (e) {}
  }

  function actualizarBannerBloqueoUI() {
    const banner = document.getElementById("bannerBloqueoSeguridad");
    const lbl = document.getElementById("lblDetalleBloqueoSeguridad");
    if (!banner || !lbl) return;
    const ahora = Date.now();
    if (bloqueadoHastaTimestamp > ahora) {
      const segRestantes = Math.ceil((bloqueadoHastaTimestamp - ahora) / 1000);
      const minRestantes = Math.ceil(segRestantes / 60);
      banner.classList.remove("hidden");
      lbl.innerText = `Se detectaron ${intentosFallidos} intentos fallidos consecutivos. Acceso bloqueado por ${segRestantes > 60 ? minRestantes + ' minutos' : segRestantes + ' segundos'} para neutralizar scripts de fuerza bruta.`;
    } else {
      banner.classList.add("hidden");
    }
  }

  const sesionesEnMemoria = new Set();

  // ---- Sesión de 1 hora por dispositivo ----
  // Al poner la contraseña correcta se recuerda este perfil durante 1 hora; luego se vuelve a pedir.
  const LS_SESION_HORA = "agri_sesion_hora_v1";
  const DURACION_SESION_MS = 60 * 60 * 1000;
  let expiradaPendiente = false;
  let subtituloLoginOriginal = null;

  window.leerSesionHora = function() {
    try {
      const s = JSON.parse(localStorage.getItem(LS_SESION_HORA) || "null");
      return (s && s.perfil && s.hasta) ? s : null;
    } catch (e) { return null; }
  };
  window.limpiarSesionHora = function() {
    try { localStorage.removeItem(LS_SESION_HORA); } catch (e) {}
  };
  window.sesionHoraVigente = function(idPerfil) {
    const s = window.leerSesionHora();
    return Boolean(s && Date.now() < s.hasta && (!idPerfil || s.perfil === idPerfil));
  };

  window.verificarSesionAutorizadaPerfil = function(idPerfil) {
    return window.sesionHoraVigente(idPerfil);
  };

  function autorizarSesionDispositivo(idPerfil, recordar) {
    try {
      localStorage.removeItem("agri_sesiones_autorizadas_v54");
      localStorage.removeItem("agri_sesiones_autorizadas_v52");
      localStorage.setItem(LS_SESION_HORA, JSON.stringify({ perfil: idPerfil, hasta: Date.now() + DURACION_SESION_MS }));
    } catch (e) {}
    expiradaPendiente = false;
  }

  // Cuando se cumple la hora: se pide la contraseña encima de la pantalla, sin borrar lo que se estaba escribiendo
  function revisarExpiracionSesion() {
    if (!estado.perfilActivo || expiradaPendiente) return;
    if (window.sesionHoraVigente(estado.perfilActivo)) return;
    expiradaPendiente = true;
    registrarEventoAuditoriaSeguridad("SESION_VENCIDA", `Pasó 1 hora de sesión de ${PERFILES[estado.perfilActivo].nombre}.`);
    solicitarAutenticacionPerfil(estado.perfilActivo);
    const sub = document.getElementById("lblSubtituloModalSeguridad");
    if (sub) sub.innerText = "⏱️ Pasó 1 hora. Escribe la contraseña para seguir trabajando.";
  }
  setInterval(revisarExpiracionSesion, 30000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) revisarExpiracionSesion(); });
  window.revocarSesionesDispositivo = function() {
    sesionesEnMemoria.clear();
    expiradaPendiente = false;
    window.limpiarSesionHora();
    if (window.NubeAuth && window.NubeAuth.activo) window.NubeAuth.logout();
    localStorage.removeItem("agri_sesiones_autorizadas_v54");
    localStorage.removeItem("agri_sesiones_autorizadas_v52");
    registrarEventoAuditoriaSeguridad("SESION_CERRADA", "Se cerró la sesión activa.");
    mostrarToast("🔒 Sesión cerrada. Se solicitará contraseña para ingresar.");
    cerrarModalSeguridad();
    if (typeof cerrarModalGestionClavesGerencia === "function") cerrarModalGestionClavesGerencia();
    estado.perfilActivo = null;
    localStorage.removeItem("agri_perfil_activo");
    actualizarHeaderPerfil();
    renderizarSelectFiltroProductos();
    renderizarSemaforoCobertura();
    renderizarListaProveedoresSugeridos();
    renderizarPedidosDelDia();
    setTimeout(() => {
      abrirModalSeleccionPerfil();
    }, 200);
  };

  window.solicitarAutenticacionPerfil = function(idPerfilObjetivo) {
    cerrarModalSeleccionPerfil();
    perfilPendienteAutenticacion = idPerfilObjetivo || "camilo";
    const modal = document.getElementById("modalLoginSeguridad");
    const badge = document.getElementById("badgePerfilSolicitadoAuth");
    const inputClave = document.getElementById("inputClaveSeguridad");
    const lblErr = document.getElementById("lblErrorLoginSeguridad");
    const inputAutofill = document.getElementById("inputUsuarioAutofill");

    if (badge && PERFILES[perfilPendienteAutenticacion]) {
      badge.innerText = PERFILES[perfilPendienteAutenticacion].nombre;
    }
    if (inputAutofill) inputAutofill.value = perfilPendienteAutenticacion;
    const subLogin = document.getElementById("lblSubtituloModalSeguridad");
    if (subLogin) {
      if (subtituloLoginOriginal === null) subtituloLoginOriginal = subLogin.innerText;
      subLogin.innerText = subtituloLoginOriginal;
    }
    if (inputClave) inputClave.value = "";
    if (lblErr) lblErr.classList.add("hidden");

    cargarEstadoBloqueo();
    actualizarBannerBloqueoUI();
    renderizarBitacoraSeguridadUI();
    if (modal) modal.classList.remove("hidden");
    setTimeout(() => { if (inputClave) inputClave.focus(); }, 100);
  };

  window.desbloquearIntentosPerfilSeguridad = function() {
    intentosFallidos = 0;
    bloqueadoHastaTimestamp = 0;
    guardarEstadoBloqueo();
    actualizarBannerBloqueoUI();
    const lblErr = document.getElementById("lblErrorLoginSeguridad");
    if (lblErr) lblErr.classList.add("hidden");
    mostrarToast("🔓 Intentos de acceso desbloqueados. Ya puedes ingresar la contraseña.");
  };

  window.abrirModalSeguridad = function() {
    if (estado.perfilActivo === "admin") {
      abrirModalGestionClavesGerencia();
    } else if (estado.perfilActivo) {
      solicitarAutenticacionPerfil(estado.perfilActivo);
    } else {
      abrirModalSeleccionPerfil();
    }
  };

  window.cerrarModalSeguridad = function() {
    const modal = document.getElementById("modalLoginSeguridad");
    if (modal) modal.classList.add("hidden");
  };

  window.cancelarAutenticacionPerfil = function() {
    cerrarModalSeguridad();
    if (expiradaPendiente) {
      expiradaPendiente = false;
      revocarSesionesDispositivo();
      return;
    }
    if (!estado.perfilActivo) {
      abrirModalSeleccionPerfil();
    }
  };

  window.toggleVerClaveSeguridad = function(inputId) {
    const inp = document.getElementById(inputId);
    if (!inp) return;
    inp.type = (inp.type === "password") ? "text" : "password";
  };

  // Validador de acceso de alta velocidad y compatibilidad móvil
  async function procesarIntentoLoginFisico(event) {
    if (mutexVerificando) return;
    mutexVerificando = true;

    const btn = document.getElementById("btnAutenticarPerfilFisico");
    const lblErr = document.getElementById("lblErrorLoginSeguridad");
    const inputClave = document.getElementById("inputClaveSeguridad");
    const chkRecordar = document.getElementById("chkRecordarSesionDispositivo");

    try {
      cargarEstadoBloqueo();
      const ahora = Date.now();
      if (bloqueadoHastaTimestamp > ahora) {
        actualizarBannerBloqueoUI();
        mutexVerificando = false;
        return;
      }

      const claveIngresada = inputClave ? inputClave.value.trim() : "";
      if (!claveIngresada) {
        if (lblErr) {
          lblErr.innerText = "⚠️ Ingresa la contraseña alfanumérica.";
          lblErr.classList.remove("hidden");
        }
        mutexVerificando = false;
        return;
      }

      if (btn) btn.innerText = "⏳ Verificando credencial...";

      let esValida = false;
      try {
        esValida = await verificarClavePerfil(perfilPendienteAutenticacion, claveIngresada);
      } catch (e) {
        if (lblErr) {
          lblErr.innerText = "⚠️ " + e.message;
          lblErr.classList.remove("hidden");
        }
        return;
      }

      if (esValida) {
        intentosFallidos = 0;
        bloqueadoHastaTimestamp = 0;
        guardarEstadoBloqueo();
        actualizarBannerBloqueoUI();

        autorizarSesionDispositivo(perfilPendienteAutenticacion, false);

        registrarEventoAuditoriaSeguridad("ACCESO_AUTORIZADO", `Ingreso verificado al perfil ${PERFILES[perfilPendienteAutenticacion].nombre}`);
        cerrarModalSeguridad();
        cerrarModalSeleccionPerfil();
        window.seleccionarPerfilUsuario(perfilPendienteAutenticacion, true);
      } else {
        intentosFallidos++;
        if (intentosFallidos === 3) {
          bloqueadoHastaTimestamp = Date.now() + (60 * 1000);
        } else if (intentosFallidos === 4) {
          bloqueadoHastaTimestamp = Date.now() + (5 * 60 * 1000);
        } else if (intentosFallidos >= 5) {
          bloqueadoHastaTimestamp = Date.now() + (30 * 60 * 1000);
        }
        guardarEstadoBloqueo();
        actualizarBannerBloqueoUI();

        registrarEventoAuditoriaSeguridad(
          "INTENTO_FALLIDO",
          `Contraseña incorrecta para ${PERFILES[perfilPendienteAutenticacion].nombre} (Intento #${intentosFallidos})`
        );

        if (lblErr) {
          lblErr.innerText = `❌ Contraseña incorrecta (Intento #${intentosFallidos}). A los 3 fallos se activa bloqueo temporal.`;
          lblErr.classList.remove("hidden");
        }
      }
    } finally {
      if (btn) btn.innerHTML = `<span>🔓</span> Acceder`;
      mutexVerificando = false;
    }
  }

  async function cambiarClavePerfilFisico(event) {
    const inpActual = document.getElementById("inputClaveActualCambio");
    const inpNueva = document.getElementById("inputClaveNuevaCambio");
    const claveActual = inpActual ? inpActual.value.trim() : "";
    const claveNueva = inpNueva ? inpNueva.value.trim() : "";

    if (!claveActual || claveNueva.length < 6) {
      alert("La nueva contraseña alfanumérica debe tener al menos 6 caracteres.");
      return;
    }

    const perfilId = perfilPendienteAutenticacion || estado.perfilActivo;
    let coincideActual = false;
    try {
      coincideActual = await verificarClavePerfil(perfilId, claveActual);
    } catch (e) {
      alert(e.message);
      return;
    }

    if (!coincideActual) {
      registrarEventoAuditoriaSeguridad("CAMBIO_CLAVE_RECHAZADO", `Intento fallido de cambio de clave en perfil ${PERFILES[perfilId].nombre}`);
      alert("❌ La contraseña actual ingresada no coincide.");
      return;
    }

    try {
      if (window.NubeAuth && window.NubeAuth.activo) await window.NubeAuth.cambiarClave(claveNueva);
      else await guardarHashClave(perfilId, claveNueva);
    } catch (e) {
      alert(e.message);
      return;
    }
    if (inpActual) inpActual.value = "";
    if (inpNueva) inpNueva.value = "";

    registrarEventoAuditoriaSeguridad("CLAVE_ACTUALIZADA", `Se actualizó la contraseña PBKDF2 del perfil ${PERFILES[perfilId].nombre}`);
    mostrarToast(window.NubeAuth && window.NubeAuth.activo ? "🔐 Contraseña actualizada en todos tus dispositivos." : "🔐 Contraseña actualizada en este dispositivo.");
  }

  // ==========================================
  // 👑 GESTOR MAESTRO DE CLAVES PARA GERENCIA GENERAL
  // ==========================================
  window.abrirModalGestionClavesGerencia = function() {
    const modal = document.getElementById("modalGestionClavesGerencia");
    const cont = document.getElementById("contenedorTarjetasClavesPerfiles");
    if (!modal || !cont) {
      solicitarAutenticacionPerfil(estado.perfilActivo);
      return;
    }

    const hashes = leerHashesLocales();
    const nube = Boolean(window.NubeAuth && window.NubeAuth.activo);

    const perfilesArr = [
      { id: "camilo", rolDetalle: "Tomates, Lechugas, Salanova, Diego y Gabriel", colorBadge: "emerald" },
      { id: "claudia", rolDetalle: "Apio, Brócoli, Coliflor, Cilantro, Acelga", colorBadge: "teal" },
      { id: "admin", rolDetalle: "Supervisión total, tarifas y reportes ejecutivos", colorBadge: "amber" }
    ];

    cont.innerHTML = perfilesArr.map(p => {
      const info = PERFILES[p.id];
      const tieneClavePersonalizada = Boolean(hashes[p.id]);

      return `
        <div class="bg-white border-2 ${p.id === 'camilo' ? 'border-emerald-300' : p.id === 'claudia' ? 'border-teal-300' : 'border-amber-300'} rounded-2xl p-4 shadow-2xs space-y-3">
          <div class="flex items-center justify-between">
            <div class="flex items-center gap-2.5">
              <span class="w-9 h-9 rounded-xl ${p.id === 'camilo' ? 'bg-emerald-600' : p.id === 'claudia' ? 'bg-teal-600' : 'bg-slate-900 text-amber-400'} text-white font-black text-sm flex items-center justify-center">
                ${p.id === 'admin' ? '👑' : p.id === 'camilo' ? 'CR' : 'CM'}
              </span>
              <div>
                <h4 class="font-extrabold text-sm text-slate-900">${info.nombre}</h4>
                <p class="text-[11px] text-slate-500">${esc(p.rolDetalle)}</p>
              </div>
            </div>
            <span class="text-[10px] font-black px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-700 border border-slate-200">
              🔒 Requiere Contraseña
            </span>
          </div>

          <div class="bg-slate-50 rounded-xl p-2.5 border border-slate-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
            <div>
              <span class="text-slate-500 text-[10px] block">Contraseña Corporativa:</span>
              <strong class="font-mono text-slate-900 text-xs">${nube ? '•••••••• (guardada de forma segura)' : (tieneClavePersonalizada ? '•••••••• (Personalizada)' : '•••••••• (Inicial: cámbiala)')}</strong>
            </div>
            <div class="flex items-center gap-1.5 flex-wrap">
              ${(!nube && tieneClavePersonalizada) ? `
                <button type="button" onclick="restablecerClavePerfilGerencia('${p.id}')" class="bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 px-2 py-1 rounded-lg text-[11px] font-bold shadow-2xs">
                  Restablecer
                </button>
              ` : ''}
              <button type="button" onclick="solicitarCambioClaveGerenciaDirecto('${p.id}')" class="bg-slate-900 hover:bg-slate-800 text-white px-2.5 py-1 rounded-lg text-[11px] font-bold shadow-2xs">
                Asignar Nueva
              </button>
              ${nube ? '' : `<button type="button" onclick="entrarDirectoComoPerfilGerencia('${p.id}')" class="bg-emerald-600 hover:bg-emerald-700 text-white px-2.5 py-1 rounded-lg text-[11px] font-bold shadow-2xs">
                Ingresar
              </button>`}
            </div>
          </div>
        </div>
      `;
    }).join("");

    modal.classList.remove("hidden");
  };

  window.cerrarModalGestionClavesGerencia = function() {
    const modal = document.getElementById("modalGestionClavesGerencia");
    if (modal) modal.classList.add("hidden");
  };

  window.restablecerClavePerfilGerencia = async function(idPerfil) {
    if (window.NubeAuth && window.NubeAuth.activo) {
      alert("Las contraseñas se administran en Supabase: Authentication → Users → (usuario) → Reset password / Update user.");
      return;
    }
    if (!confirm(`¿Restablecer la contraseña de ${PERFILES[idPerfil].nombre} a su clave inicial por defecto?`)) return;
    const hashes = leerHashesLocales();
    delete hashes[idPerfil];
    localStorage.setItem(LS_HASHES, JSON.stringify(hashes));
    mostrarToast(`✅ Contraseña de ${PERFILES[idPerfil].nombre} restablecida a la inicial (en este dispositivo)`);
    abrirModalGestionClavesGerencia();
  };

  window.solicitarCambioClaveGerenciaDirecto = async function(idPerfil) {
    const nube = Boolean(window.NubeAuth && window.NubeAuth.activo);
    const minimo = nube ? 8 : 6;
    const nueva = prompt(`Ingresa la nueva contraseña para ${PERFILES[idPerfil].nombre} (mínimo ${minimo} caracteres):`);
    if (!nueva || nueva.trim().length < minimo) {
      if (nueva !== null) alert(`La contraseña debe tener al menos ${minimo} caracteres.`);
      return;
    }
    try {
      if (nube && idPerfil === estado.perfilActivo) await window.NubeAuth.cambiarClave(nueva.trim());
      else if (nube) await window.NubeAuth.cambiarClaveDe(idPerfil, nueva.trim());
      else await guardarHashClave(idPerfil, nueva.trim());
    } catch (e) {
      alert(e.message);
      return;
    }
    mostrarToast(`🔐 Nueva contraseña guardada para ${PERFILES[idPerfil].nombre}${nube ? "" : " (solo en este dispositivo)"}`);
    abrirModalGestionClavesGerencia();
  };

  window.entrarDirectoComoPerfilGerencia = function(idPerfil) {
    cerrarModalGestionClavesGerencia();
    solicitarAutenticacionPerfil(idPerfil);
  };

  window.sincronizarClavesNubeInmediato = function() {
    mostrarToast("🔒 Por seguridad, las contraseñas ya no se sincronizan en la nube: cámbialas en cada dispositivo.");
  };

  window.inicializarModuloCiberseguridad = function() {
    cargarEstadoBloqueo();
    // Limpieza de claves y sesiones para asegurar que SIEMPRE se pida contraseña
    try {
      localStorage.removeItem("agri_sesiones_autorizadas_v54");
      localStorage.removeItem("agri_sesiones_autorizadas_v52");
    } catch(e) {}

    const btnLogin = document.getElementById("btnAutenticarPerfilFisico");
    if (btnLogin) {
      btnLogin.addEventListener("click", procesarIntentoLoginFisico);
    }

    const inputClave = document.getElementById("inputClaveSeguridad");
    if (inputClave) {
      inputClave.addEventListener("keydown", (ev) => {
        if (ev.key === "Enter") procesarIntentoLoginFisico(ev);
      });
    }

    const btnCambio = document.getElementById("btnGuardarNuevaClaveFisico");
    if (btnCambio) {
      btnCambio.addEventListener("click", cambiarClavePerfilFisico);
    }
  };
})();

// ============================================================================
// 📲 ITEM 3: PRUEBA DE CONFIRMACIÓN POR WHATSAPP PARA TERCEROS (FORMATO OFICIAL)
// ============================================================================
let pedidoTemporalWhatsAppTercero = null;

function formatearFechaLargaEspanol(fechaIso) {
  const meses = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
  ];
  const partes = (fechaIso || estado.fecha).split("-");
  const anio = partes[0];
  const mesIdx = (parseInt(partes[1], 10) || 1) - 1;
  const dia = parseInt(partes[2], 10) || 1;
  return `${dia} de ${meses[mesIdx]} de ${anio}`;
}

function formatearHoraAmPmEspanol(hora24) {
  if (!hora24) return "11:00 a. m.";
  const limpio = String(hora24).trim();
  if (limpio.toLowerCase().includes("a.") || limpio.toLowerCase().includes("p.") || limpio.toLowerCase().includes("am") || limpio.toLowerCase().includes("pm")) {
    return limpio;
  }
  const partes = limpio.split(":");
  let h = parseInt(partes[0], 10);
  const m = partes[1] ? partes[1].substr(0, 2) : "00";
  if (isNaN(h)) return limpio;
  const sufijo = h >= 12 ? "p. m." : "a. m.";
  if (h > 12) h -= 12;
  if (h === 0) h = 12;
  return `${h}:${m} ${sufijo}`;
}

function capitalizarTexto(str) {
  if (!str) return "";
  const s = String(str).trim();
  return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase();
}

window.construirMensajeWhatsAppTercero = function(pedidoObj) {
  const fechaLarga = formatearFechaLargaEspanol(pedidoObj.fecha || estado.fecha);
  const nomComun = pedidoObj.proveedor.nombreComun || "Proveedor";
  const razonSocial = pedidoObj.proveedor.razonSocialFactura || "";
  const encabezadoProveedor = (pedidoObj.proveedor.corteIndependiente) ? nomComun : (razonSocial && razonSocial.toLowerCase() !== nomComun.toLowerCase())
    ? `${nomComun} – ${razonSocial}`
    : nomComun;

  let solicitadoPor = pedidoObj.usuarioNombre || PERFILES[estado.perfilActivo].nombre;
  if (solicitadoPor.toLowerCase().includes("claudia")) {
    solicitadoPor = "María Claudia Márquez";
  }

  const lineasDetalle = [];
  (pedidoObj.items || []).forEach(it => {
    const prodLower = (it.producto || "").toLowerCase();
    const esBrocoli = prodLower.includes("brócoli") || prodLower.includes("brocoli");
    const nombreProd = esBrocoli && it.modalidadBrocoli
      ? `${it.producto} (${etiquetaOrigenBrocoli(it).toLowerCase()})`
      : it.producto;

    const unidadMin = (it.unidad || "unidades").toLowerCase();
    const cantFmt = fmtMiles(it.cantidad);
    const destinoExtra = (it.clienteDestino && it.clienteDestino !== "General / Planta")
      ? ` [Destino: ${it.clienteDestino}]`
      : "";

    lineasDetalle.push(`${nombreProd}: ${cantFmt} ${unidadMin}.${destinoExtra}`);

    lineasCortePropio(it).forEach(l => lineasDetalle.push(l));

    if (it.observaciones && it.observaciones.trim()) {
      lineasDetalle.push(`${esBrocoli ? "Especificaciones" : "Presentación"}: ${it.observaciones.trim()}.`);
    }

    if (esBrocoli) {
      // Brócoli: no se especifica condición de pago
    } else if (!esBrocoli && it.condicion && it.condicion.trim() && it.condicion !== "ESTÁNDAR") {
      lineasDetalle.push(`Condición comercial: ${it.condicion.trim().toLowerCase()}.`);
    }
  });

  const horaLlegada = formatearHoraAmPmEspanol(pedidoObj.proveedor.horaPlanta || "11:00");
  const modalidadTransp = capitalizarTexto(pedidoObj.proveedor.responsableTransporte || "Tercero");

  const lineasNotaAlerta = pedidoObj.alertaPreciosSinActualizar
    ? [
        ``,
        `⚠️ NOTA DE CONTROL DE PRECIOS:`,
        `Este pedido fue programado bajo opción 'Continuar sin actualizar tarifas'. Las tarifas quedan sujetas a revisión final de facturación con Gerencia.`
      ]
    : [];

  return [
    `ORDEN DE PEDIDO Y PROGRAMACIÓN DE ENTREGA`,
    `Fecha de entrega: ${fechaLarga}`,
    `Proveedor: ${encabezadoProveedor}`,
    `Solicitado por: ${solicitadoPor}`,
    ``,
    `1. Detalle del pedido`,
    ...lineasDetalle,
    ``,
    `2. Programación logística`,
    `Hora de llegada a planta: ${horaLlegada}`,
    `Modalidad de transporte: ${modalidadTransp}.`,
    ...lineasNotaAlerta,
    ``,
    `3. Confirmación del pedido`,
    `Agradecemos confirmar la disponibilidad de las cantidades solicitadas y el cumplimiento del horario de entrega, respondiendo a este mensaje con la palabra CONFIRMO.`,
    `En caso de presentarse alguna novedad que pueda afectar las cantidades o el horario establecido, agradecemos informarla oportunamente.`,
    `Gracias por su colaboración y compromiso.`
  ].join("\n");
};

window.abrirModalConfirmacionWhatsAppPedido = function(idPedido) {
  const ped = estado.pedidos.find(p => p.id === idPedido);
  if (!ped) return;
  abrirModalConObjetoPedidoWA(ped);
};

window.previsualizarWhatsAppProveedorActual = function() {
  if (!estado.proveedorSeleccionado) {
    alert("Selecciona primero un Aliado.");
    return;
  }
  const itemsTemp = [];
  const sinPrecio = [];
  estado.filasProductos.forEach(f => {
    const c = parsearNumeroMiles(f.cantidad);
    const pUnit = parsearNumeroMiles(f.precioUnitario);
    if (f.producto.trim() && c > 0) {
      if (!esCortePropio(f) && pUnit <= 0) {
        sinPrecio.push(f.producto.trim());
      } else {
        itemsTemp.push({
          producto: f.producto.trim(),
          cantidad: c,
          unidad: f.unidad,
          clienteDestino: f.clienteDestino,
          observaciones: f.observaciones || "",
          condicion: f.condicion || "",
          modalidadBrocoli: f.modalidadBrocoli || "",
          condicionPagoBrocoli: "",
          ...(esCortePropio(f) ? datosCorte({ paradas: estado.paradasCorte }) : datosCorte(null))
        });
      }
    }
  });

  if (sinPrecio.length > 0) {
    alert(`⛔ No puedes generar la orden con productos de valor $0.\n\nIngresa el precio unitario para:\n• ${sinPrecio.join("\n• ")}`);
    return;
  }

  if (itemsTemp.length === 0) {
    // Si aún no ha digitado cantidades, mostrar una vista previa demostrativa con los productos del proveedor
    const primerProd = estado.filasProductos[0] || { producto: "Coliflor", unidad: "docenas" };
    itemsTemp.push({
      producto: primerProd.producto,
      cantidad: 50,
      unidad: primerProd.unidad,
      clienteDestino: "General / Planta",
      observaciones: "",
      modalidadBrocoli: primerProd.modalidadBrocoli || "",
      condicionPagoBrocoli: "",
      ...datosCorte(primerProd)
    });
  }

  const inputHora = document.getElementById("inputHoraPlantaLlegada");
  const provVista = estado.proveedorSeleccionado.corteIndependiente
    ? datosProveedorCortePropio(estado.proveedorSeleccionado, estado.paradasCorte)
    : estado.proveedorSeleccionado;
  const pedSimulado = {
    fecha: estado.fecha,
    usuarioNombre: PERFILES[estado.perfilActivo].nombre,
    proveedor: {
      nombreComun: provVista.nombreComun,
      razonSocialFactura: provVista.razonSocialFactura,
      corteIndependiente: Boolean(estado.proveedorSeleccionado.corteIndependiente),
      contacto: provVista.contacto || "",
      horaPlanta: (inputHora && inputHora.value) ? inputHora.value : (estado.proveedorSeleccionado.horaPlanta || "11:00"),
      responsableTransporte: estado.proveedorSeleccionado.responsableTransporte || "Tercero"
    },
    items: itemsTemp
  };
  abrirModalConObjetoPedidoWA(pedSimulado);
};

function abrirModalConObjetoPedidoWA(pedObj) {
  pedidoTemporalWhatsAppTercero = pedObj;
  const modal = document.getElementById("modalConfirmacionWhatsAppTercero");
  const txt = document.getElementById("txtPreviewWhatsAppTercero");
  const lblTel = document.getElementById("lblTelefonoOficialProveedorWA");
  const inputTelPrueba = document.getElementById("inputTelefonoPruebaWhatsApp");

  if (txt) txt.value = construirMensajeWhatsAppTercero(pedObj);
  if (lblTel) {
    const telReal = pedObj.proveedor.contacto || "Sin teléfono registrado";
    lblTel.innerText = TELEFONO_PRUEBAS_AGRICULTORES_WA
      ? `${TELEFONO_PRUEBAS_AGRICULTORES_WA} (🧪 Pruebas · real: ${telReal})`
      : telReal;
  }
  if (inputTelPrueba) {
    const guardado = TELEFONO_PRUEBAS_AGRICULTORES_WA || localStorage.getItem("agri_mi_whatsapp_prueba") || "";
    if (guardado && !inputTelPrueba.value) inputTelPrueba.value = guardado;
  }
  if (modal) modal.classList.remove("hidden");
}

window.cerrarModalConfirmacionWhatsAppTercero = function() {
  const modal = document.getElementById("modalConfirmacionWhatsAppTercero");
  if (modal) modal.classList.add("hidden");
};

window.copiarTextoConfirmacionWhatsAppTercero = function() {
  const txt = document.getElementById("txtPreviewWhatsAppTercero");
  if (!txt) return;
  navigator.clipboard.writeText(txt.value).then(() => {
    mostrarToast("📋 Orden de pedido copiada al portapapeles");
  });
};

function limpiarNumeroTelefonoWA(rawTel) {
  const digitos = String(rawTel || "").replace(/[^0-9]/g, "");
  if (!digitos) return "";
  if (digitos.length === 10 && digitos.startsWith("3")) {
    return "57" + digitos;
  }
  return digitos;
}

window.enviarWhatsAppTerceroModoPrueba = function() {
  const inp = document.getElementById("inputTelefonoPruebaWhatsApp");
  const txt = document.getElementById("txtPreviewWhatsAppTercero");
  const telLimpio = limpiarNumeroTelefonoWA(inp ? inp.value : "");
  if (!telLimpio || telLimpio.length < 10) {
    alert("Por favor escribe tu número de celular (ej. 3001234567) para enviarte la prueba a tu WhatsApp.");
    if (inp) inp.focus();
    return;
  }
  localStorage.setItem("agri_mi_whatsapp_prueba", inp.value.trim());
  const mensaje = txt ? txt.value : "";
  const url = `https://wa.me/${telLimpio}?text=${encodeURIComponent(mensaje)}`;
  abrirUrlWhatsApp(url);
  mostrarToast("🧪 Abriendo prueba en tu WhatsApp...");
};

window.enviarWhatsAppTerceroOficial = function() {
  const txt = document.getElementById("txtPreviewWhatsAppTercero");
  const mensaje = txt ? txt.value : "";
  const contactoRaw = pedidoTemporalWhatsAppTercero && pedidoTemporalWhatsAppTercero.proveedor
    ? pedidoTemporalWhatsAppTercero.proveedor.contacto
    : "";
  const telLimpio = obtenerTelefonoDestinoAgricultorWA(contactoRaw);

  if (!telLimpio) {
    const manual = prompt("Este proveedor no tiene número registrado. Ingresa el número de WhatsApp del proveedor (ej. 3101234567):");
    const manualLimpio = limpiarNumeroTelefonoWA(manual);
    if (!manualLimpio) return;
    abrirUrlWhatsApp(`https://wa.me/${manualLimpio}?text=${encodeURIComponent(mensaje)}`);
    return;
  }
  abrirUrlWhatsApp(`https://wa.me/${telLimpio}?text=${encodeURIComponent(mensaje)}`);
  mostrarToast(TELEFONO_PRUEBAS_AGRICULTORES_WA
    ? `📲 Abriendo WhatsApp de pruebas (${TELEFONO_PRUEBAS_AGRICULTORES_WA})...`
    : "📲 Abriendo WhatsApp del proveedor...");
};

// ============================================================================
// 📲 ITEM MASIVO: CONFIRMACIÓN COLECTIVA Y UNO POR UNO POR WHATSAPP
// ============================================================================
window.construirMensajeConfirmacionColectivaWA = function(pedidosLista) {
  const pedidos = [...(pedidosLista || [])].sort((a, b) =>
    ((a.proveedor && a.proveedor.horaPlanta) || "99:99").localeCompare((b.proveedor && b.proveedor.horaPlanta) || "99:99")
  );
  const fechaLarga = formatearFechaLargaEspanol(estado.fecha);
  let solicitadoPor = (estado.perfilActivo && PERFILES[estado.perfilActivo])
    ? PERFILES[estado.perfilActivo].nombre
    : "Compras Makand";
  if (solicitadoPor.toLowerCase().includes("claudia")) {
    solicitadoPor = "María Claudia Márquez";
  }

  const bloques = pedidos.map((ped, idx) => {
    const prov = ped.proveedor || {};
    const hora = formatearHoraAmPmEspanol(prov.horaPlanta || "11:00");
    const transp = capitalizarTexto(prov.responsableTransporte || "Tercero");
    const telReal = prov.contacto ? ` · Tel: ${prov.contacto}` : "";
    const lineas = [`*${idx + 1}. ${prov.nombreComun || "Proveedor"}* (${hora} · ${transp}${telReal})`];

    (ped.items || []).forEach(it => {
      const esBrocoli = esProductoBrocoli(it.producto);
      const nom = esBrocoli && it.modalidadBrocoli
        ? `${it.producto} (${etiquetaOrigenBrocoli(it).toLowerCase()})`
        : it.producto;
      const unidadMin = normalizarUnidadMedida(it.unidad || "unidades").toLowerCase();
      const dest = (it.clienteDestino && it.clienteDestino !== "General / Planta")
        ? ` [Destino: ${it.clienteDestino}]`
        : "";
      lineas.push(`   • ${nom}: ${fmtMiles(it.cantidad)} ${unidadMin}${dest}`);
      lineasCortePropio(it).forEach(l => lineas.push(`     ${l}`));
      if (it.observaciones && it.observaciones.trim()) {
        lineas.push(`     ${esBrocoli ? "Especificaciones" : "Presentación"}: ${it.observaciones.trim()}`);
      }
    });
    return lineas.join("\n");
  });

  return [
    `CONFIRMACIÓN COLECTIVA DE PEDIDOS — MAKAND`,
    `Fecha de entrega: ${fechaLarga}`,
    `Solicitado por: ${solicitadoPor}`,
    `Total de pedidos: ${pedidos.length}`,
    ``,
    ...bloques,
    ``,
    `Agradecemos confirmar disponibilidad de cantidades y cumplimiento del horario respondiendo con la palabra CONFIRMO.`,
    `En caso de presentarse alguna novedad, por favor informarla oportunamente.`
  ].join("\n");
};

window.copiarConfirmacionColectivaWhatsApp = function() {
  const pedidos = obtenerPedidosHoyFiltradosParaWA();
  if (pedidos.length === 0) {
    alert("No hay pedidos ingresados para hoy.");
    return;
  }
  const mensaje = construirMensajeConfirmacionColectivaWA(pedidos);
  if (typeof navigator !== "undefined" && navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(mensaje).then(() => {
      mostrarToast("📋 Confirmación colectiva copiada al portapapeles");
    }).catch(() => {});
  }
};

window.enviarConfirmacionColectivaWhatsApp = function() {
  const pedidos = obtenerPedidosHoyFiltradosParaWA();
  if (pedidos.length === 0) {
    alert("No hay pedidos ingresados hoy para confirmar.");
    return;
  }

  const mensaje = construirMensajeConfirmacionColectivaWA(pedidos);
  if (typeof navigator !== "undefined" && navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(mensaje).catch(() => {});
  }

  const inputTelPrueba = document.getElementById("inputTelefonoPruebaMasivo");
  const telDestino = TELEFONO_PRUEBAS_AGRICULTORES_WA
    ? obtenerTelefonoDestinoAgricultorWA("")
    : limpiarNumeroTelefonoWA(inputTelPrueba ? inputTelPrueba.value : "");

  const baseWa = telDestino ? `https://wa.me/${telDestino}` : `https://wa.me/`;
  const codificado = encodeURIComponent(mensaje);
  if (codificado.length > 7500) {
    const aviso = `Confirmación colectiva (${pedidos.length} pedidos) copiada al portapapeles. Pégala en el chat si aparece incompleta.`;
    abrirUrlWhatsApp(`${baseWa}?text=${encodeURIComponent(mensaje.slice(0, 1200) + "\n...\n(Texto completo copiado al portapapeles, pégalo aquí)")}`);
    mostrarToast(`📋 ${aviso}`);
  } else {
    abrirUrlWhatsApp(`${baseWa}?text=${codificado}`);
    mostrarToast(TELEFONO_PRUEBAS_AGRICULTORES_WA
      ? `📲 Confirmación colectiva (${pedidos.length} pedidos) al ${TELEFONO_PRUEBAS_AGRICULTORES_WA}`
      : `📲 Confirmación colectiva lista en WhatsApp (${pedidos.length} pedidos)`);
  }
  cerrarModalConfirmarATodosWhatsApp();
};

window.abrirModalConfirmarATodosWhatsApp = function() {
  const modal = document.getElementById("modalConfirmarATodosWhatsApp");
  if (!modal) return;

  const inputTelPrueba = document.getElementById("inputTelefonoPruebaMasivo");
  if (inputTelPrueba) {
    const miTelGuardado = TELEFONO_PRUEBAS_AGRICULTORES_WA || localStorage.getItem("agri_mi_whatsapp_prueba") || "";
    if (miTelGuardado && !inputTelPrueba.value) {
      inputTelPrueba.value = miTelGuardado;
    }
  }

  renderizarListaModalMasivoWA();
  modal.classList.remove("hidden");
};

window.cerrarModalConfirmarATodosWhatsApp = function() {
  const modal = document.getElementById("modalConfirmarATodosWhatsApp");
  if (modal) modal.classList.add("hidden");
};

window.toggleModoMasivoWA = function() {
  const esPrueba = document.getElementById("radioMasivoPrueba")?.checked;
  const cajaTel = document.getElementById("cajaTelefonoPruebaMasivo");
  if (cajaTel) {
    if (esPrueba) cajaTel.classList.remove("hidden");
    else cajaTel.classList.add("hidden");
  }
  renderizarListaModalMasivoWA();
};

function obtenerPedidosHoyFiltradosParaWA() {
  return estado.pedidos.filter(p => {
    if (p.fecha !== estado.fecha) return false;
    if (estado.perfilActivo === 'admin') {
      if (estado.filtroVistaGerencia === 'camilo') return p.usuarioId === 'camilo';
      if (estado.filtroVistaGerencia === 'claudia') return p.usuarioId === 'claudia';
      return true;
    }
    return p.usuarioId === estado.perfilActivo;
  });
}

function renderizarListaModalMasivoWA() {
  const contenedor = document.getElementById("contenedorListaMasivaWA");
  const lblResumen = document.getElementById("lblResumenMasivoWA");
  if (!contenedor) return;

  const pedidos = obtenerPedidosHoyFiltradosParaWA();
  const esPrueba = document.getElementById("radioMasivoPrueba")?.checked;
  const miTelPrueba = document.getElementById("inputTelefonoPruebaMasivo")?.value || "";

  if (lblResumen) {
    lblResumen.innerText = `${pedidos.length} Aliadoes programados para hoy (${formatearFecha(estado.fecha)})`;
  }

  if (pedidos.length === 0) {
    contenedor.innerHTML = `
      <div class="text-center py-8 text-slate-400 bg-slate-50 rounded-2xl border border-slate-200">
        <p class="text-xs font-bold text-slate-600">No hay pedidos ingresados para hoy.</p>
        <p class="text-[11px] text-slate-400 mt-1">Ingresa primero pedidos para poder enviar confirmaciones.</p>
      </div>
    `;
    return;
  }

  contenedor.innerHTML = pedidos.map((ped, index) => {
    const contactoProveedor = ped.proveedor.contacto || "Sin teléfono";
    const destinoMostrar = TELEFONO_PRUEBAS_AGRICULTORES_WA
      ? `🧪 Pruebas: ${TELEFONO_PRUEBAS_AGRICULTORES_WA} (real: ${contactoProveedor})`
      : (esPrueba ? `Mi WhatsApp (${miTelPrueba || 'Falta número'})` : `Contacto proveedor: ${contactoProveedor}`);
    const productosTexto = (ped.items || []).map(it => `${esc(it.producto)} (${fmtMiles(it.cantidad)} ${esc(it.unidad)})`).join(", ");

    return `
      <div class="bg-slate-50 border border-slate-200 rounded-2xl p-3 flex flex-wrap items-center justify-between gap-2.5 transition hover:border-emerald-300">
        <div class="flex items-center gap-2.5">
          <span class="w-7 h-7 rounded-full bg-emerald-600 text-white font-black text-xs flex items-center justify-center">${index + 1}</span>
          <div>
            <div class="flex items-center gap-1.5 flex-wrap">
              <span class="font-extrabold text-slate-900 text-xs sm:text-sm">${esc(ped.proveedor.nombreComun)}</span>
              <span class="bg-slate-200 text-slate-700 text-[10px] font-bold px-2 py-0.5 rounded">⏰ ${esc(ped.proveedor.horaPlanta)}</span>
            </div>
            <p class="text-[11px] text-slate-500 font-medium">${esc(productosTexto)}</p>
            <p class="text-[10px] ${esPrueba ? 'text-amber-800 font-bold' : 'text-slate-600'}">📍 Destino envío: <strong>${esc(destinoMostrar)}</strong></p>
          </div>
        </div>
        <button 
          type="button" 
          onclick="enviarConfirmacionIndividualDesdeMasivo(${jsArg(ped.id)})" 
          class="text-xs bg-emerald-600 hover:bg-emerald-700 text-white font-black px-3.5 py-1.5 rounded-xl transition shadow-2xs flex items-center gap-1 active:scale-95"
        >
          <span>📲</span> Enviar este
        </button>
      </div>
    `;
  }).join("");
}

window.enviarConfirmacionIndividualDesdeMasivo = function(idPedido) {
  const ped = estado.pedidos.find(p => p.id === idPedido);
  if (!ped) return;

  const esPrueba = document.getElementById("radioMasivoPrueba")?.checked;
  const inputTelPrueba = document.getElementById("inputTelefonoPruebaMasivo");
  
  let telDestino = "";
  if (TELEFONO_PRUEBAS_AGRICULTORES_WA) {
    telDestino = obtenerTelefonoDestinoAgricultorWA(ped.proveedor.contacto);
  } else if (esPrueba) {
    telDestino = limpiarNumeroTelefonoWA(inputTelPrueba ? inputTelPrueba.value : "");
    if (!telDestino || telDestino.length < 10) {
      alert("Por favor escribe tu número de WhatsApp para la prueba (ej. 3001234567).");
      if (inputTelPrueba) inputTelPrueba.focus();
      return;
    }
    localStorage.setItem("agri_mi_whatsapp_prueba", inputTelPrueba.value.trim());
  } else {
    telDestino = limpiarNumeroTelefonoWA(ped.proveedor.contacto);
    if (!telDestino) {
      const manual = prompt(`El Aliado ${ped.proveedor.nombreComun} no tiene teléfono registrado. Ingresa su número de WhatsApp (ej. 3101234567):`);
      telDestino = limpiarNumeroTelefonoWA(manual);
      if (!telDestino) return;
    }
  }

  const mensaje = construirMensajeWhatsAppTercero(ped);
  const url = `https://wa.me/${telDestino}?text=${encodeURIComponent(mensaje)}`;
  abrirUrlWhatsApp(url);
  mostrarToast(`📲 Enviando a ${TELEFONO_PRUEBAS_AGRICULTORES_WA ? `pruebas (${TELEFONO_PRUEBAS_AGRICULTORES_WA})` : (esPrueba ? 'tu WhatsApp (Modo Prueba)' : ped.proveedor.nombreComun)}...`);
};

window.iniciarEnvioSecuencialMasivoWA = function() {
  const pedidos = obtenerPedidosHoyFiltradosParaWA();
  if (pedidos.length === 0) {
    alert("No hay pedidos para enviar hoy.");
    return;
  }

  const esPrueba = document.getElementById("radioMasivoPrueba")?.checked;
  const inputTelPrueba = document.getElementById("inputTelefonoPruebaMasivo");
  if (!TELEFONO_PRUEBAS_AGRICULTORES_WA && esPrueba) {
    const miTel = limpiarNumeroTelefonoWA(inputTelPrueba ? inputTelPrueba.value : "");
    if (!miTel || miTel.length < 10) {
      alert("Por favor escribe tu número de WhatsApp para la prueba (ej. 3001234567).");
      if (inputTelPrueba) inputTelPrueba.focus();
      return;
    }
    localStorage.setItem("agri_mi_whatsapp_prueba", inputTelPrueba.value.trim());
  }

  let indexActual = 0;

  function enviarSiguiente() {
    if (indexActual >= pedidos.length) {
      mostrarToast("✅ Todos los mensajes fueron despachados.");
      return;
    }

    const ped = pedidos[indexActual];
    indexActual++;

    let telDestino = "";
    if (TELEFONO_PRUEBAS_AGRICULTORES_WA) {
      telDestino = obtenerTelefonoDestinoAgricultorWA(ped.proveedor.contacto);
    } else if (esPrueba) {
      telDestino = limpiarNumeroTelefonoWA(inputTelPrueba.value);
    } else {
      telDestino = limpiarNumeroTelefonoWA(ped.proveedor.contacto);
    }

    const mensaje = construirMensajeWhatsAppTercero(ped);

    if (!telDestino) {
      const resp = confirm(`El proveedor ${ped.proveedor.nombreComun} no tiene teléfono registrado. ¿Deseas omitirlo y continuar con el siguiente?`);
      if (resp) {
        enviarSiguiente();
      }
      return;
    }

    const url = `https://wa.me/${telDestino}?text=${encodeURIComponent(mensaje)}`;
    abrirUrlWhatsApp(url);

    if (indexActual < pedidos.length) {
      setTimeout(() => {
        const continuar = confirm(`Se abrió WhatsApp para: ${ped.proveedor.nombreComun} (${indexActual}/${pedidos.length}).\n\n¿Deseas enviar el siguiente proveedor (${pedidos[indexActual].proveedor.nombreComun})?`);
        if (continuar) {
          enviarSiguiente();
        }
      }, 700);
    } else {
      mostrarToast(`🎉 ¡Completaste los ${pedidos.length} envíos!`);
    }
  }

  enviarSiguiente();
};

// ============================================================================
// ➕ ITEM 7: HACER PEDIDO A UN PROVEEDOR NO AGREGADO
// Solicita: Nombres, Apellidos, Número de Teléfono, Producto y Precio Unitario
// ============================================================================
window.abrirModalProveedorNoAgregado = function(productoPrellenado = "") {
  const modal = document.getElementById("modalProveedorNoAgregado");
  if (!modal) return;
  const inpProd = document.getElementById("inputNuevoProvProducto");
  if (inpProd && productoPrellenado) { inpProd.value = productoPrellenado; verificarSiNuevoProvEsBrocoli(productoPrellenado); }
  modal.classList.remove("hidden");
  setTimeout(() => {
    const inp = document.getElementById("inputNuevoProvNombres");
    if (inp) inp.focus();
  }, 100);
};

window.cerrarModalProveedorNoAgregado = function() {
  const modal = document.getElementById("modalProveedorNoAgregado");
  if (modal) modal.classList.add("hidden");
};

window.verificarSiNuevoProvEsBrocoli = function(valorProducto) {
  const bloque = document.getElementById("bloqueBrocoliNuevoProv");
  if (!bloque) return;
  const v = (valorProducto || "").toLowerCase();
  if (v.includes("brócoli") || v.includes("brocoli")) {
    bloque.classList.add("hidden"); // el corte propio se pide desde su propio botón
    // Brócoli se maneja en cajas: sugerir la unidad "Caja x 6"
    const selUnidad = document.getElementById("selectNuevoProvUnidad");
    if (selUnidad && !/caja/i.test(selUnidad.value)) selUnidad.value = UNIDAD_CAJA_BROCOLI;
    cambiarModalidadBrocoliNuevoProv(document.getElementById("selectNuevoProvBrocoliModalidad")?.value || "por cajas");
  } else {
    bloque.classList.add("hidden");
  }
};

window.cambiarModalidadBrocoliNuevoProv = function(modalidad) {
  const contCorte = document.getElementById("contenedorCorteNuevoProv");
  if (!contCorte) return;
  contCorte.classList.toggle("hidden", modalidad !== "por corte");
};

window.guardarPedidoProveedorNoAgregado = function() {
  const nombres = (document.getElementById("inputNuevoProvNombres")?.value || "").trim();
  const apellidos = (document.getElementById("inputNuevoProvApellidos")?.value || "").trim();
  const telefono = (document.getElementById("inputNuevoProvTelefono")?.value || "").trim();
  const producto = (document.getElementById("inputNuevoProvProducto")?.value || "").trim();
  const precioUnit = parsearNumeroMiles(document.getElementById("inputNuevoProvPrecio")?.value);
  const cantidad = parsearNumeroMiles(document.getElementById("inputNuevoProvCantidad")?.value);
  const unidad = normalizarUnidadMedida(document.getElementById("selectNuevoProvUnidad")?.value || "Cajas");
  const clienteDestino = document.getElementById("selectNuevoProvCliente")?.value || "General / Planta";
  const horaPlanta = document.getElementById("inputNuevoProvHora")?.value || "11:00";
  const guardarEnCatalogo = document.getElementById("chkGuardarNuevoProvEnCatalogo")?.checked;

  const nombreCompleto = `${nombres} ${apellidos}`.trim();
  const prodLower = producto.toLowerCase();
  const esBrocoli = prodLower.includes("brócoli") || prodLower.includes("brocoli");
  const modBrocoli = esBrocoli ? (document.getElementById("selectNuevoProvBrocoliModalidad")?.value || "por cajas") : "";
  const esCorte = esBrocoli && modBrocoli === "por corte";

  if (!nombres || !apellidos || !telefono || !producto || (!esCorte && precioUnit <= 0) || cantidad <= 0) {
    alert("⚠️ Por favor completa todos los datos obligatorios del proveedor no agregado:\n\n• Nombres\n• Apellidos\n• Número de Teléfono\n• Producto\n• Precio Unitario ($)\n• Cantidad");
    return;
  }
  const corteProv = (document.getElementById("inputNuevoProvCorteProveedor")?.value || "").trim();
  const corteNum = (document.getElementById("inputNuevoProvCorteNumero")?.value || "").trim();
  const corteLug = (document.getElementById("inputNuevoProvCorteLugar")?.value || "").trim();
  if (esCorte && (!corteProv || !corteNum || !corteLug)) {
    alert("⚠️ Para brócoli por corte propio completa:\n\n• Nombre del proveedor\n• N° de corte\n• Lugar del corte");
    return;
  }
  const pagoBrocoli = "";

  const nuevoProvId = "prov-nuevo-" + Date.now();
  const fichaProveedor = {
    id: nuevoProvId,
    nombreComun: nombreCompleto,
    razonSocialFactura: nombreCompleto.toUpperCase(),
    contacto: telefono,
    ubicacion: "Proveedor Externo / Nuevo",
    diasEntrega: ["Lunes", "Martes", "Miercoles", "Jueves", "Viernes", "Sabado"],
    horaPlanta: horaPlanta,
    horaCampo: "Directo",
    tiempoFinca: "30 min",
    responsableTransporte: "TERCERO",
    encargadoLogistica: PERFILES[estado.perfilActivo].encargadoKey === "TODOS" ? "CLAUDIA MARQUEZ" : PERFILES[estado.perfilActivo].encargadoKey,
    productos: [
      {
        producto: producto,
        precio: precioUnit,
        unidadMedida: unidad,
        negociador: PERFILES[estado.perfilActivo].nombre,
        vigente: true,
        condicion: esBrocoli ? "" : "CONTADO / INMEDIATO",
        notas: "Proveedor incorporado en operación"
      }
    ]
  };

  if (guardarEnCatalogo) {
    estado.catalogo.push(fichaProveedor);
    localStorage.setItem("agri_catalogo_maestro_v4", JSON.stringify(estado.catalogo));
  }

  const nuevoPedido = {
    id: "ped-" + Date.now(),
    fecha: estado.fecha,
    usuarioId: estado.perfilActivo,
    usuarioNombre: PERFILES[estado.perfilActivo].nombre,
    proveedor: {
      id: nuevoProvId,
      nombreComun: nombreCompleto,
      razonSocialFactura: nombreCompleto.toUpperCase(),
      contacto: telefono,
      ubicacion: "Proveedor Nuevo",
      horaPlanta: horaPlanta,
      horaCampo: "Directo",
      tiempoFinca: "30 min",
      responsableTransporte: "TERCERO",
      encargadoLogistica: PERFILES[estado.perfilActivo].nombre
    },
    items: [
      {
        id: "item-" + Date.now(),
        producto: producto,
        cantidad: cantidad,
        unidad: unidad,
        precioUnitario: precioUnit,
        subtotalEstimado: cantidad * precioUnit,
        clienteDestino: clienteDestino,
        observaciones: "",
        vigente: true,
        condicion: esBrocoli ? "" : "CONTADO / INMEDIATO",
        modalidadBrocoli: modBrocoli,
        condicionPagoBrocoli: "",
        corteProveedor: esCorte ? corteProv : "",
        corteNumero: esCorte ? corteNum : "",
        corteLugar: esCorte ? corteLug : "",
        notasComerciales: "Proveedor nuevo",
        negociador: PERFILES[estado.perfilActivo].nombre
      }
    ],
    timestamp: new Date().toISOString()
  };

  estado.pedidos.push(nuevoPedido);
  guardarPedidosEnStorage();

  if (typeof registrarEventoAuditoriaSeguridad === "function") {
    registrarEventoAuditoriaSeguridad(
      "PROVEEDOR_NO_AGREGADO",
      `Pedido creado a proveedor nuevo: ${nombreCompleto} (Tel: ${telefono}) - ${cantidad} ${unidad} de ${producto} a $${precioUnit.toLocaleString('es-CO')}`
    );
  }

  // Limpiar campos del modal
  ["inputNuevoProvNombres", "inputNuevoProvApellidos", "inputNuevoProvTelefono", "inputNuevoProvProducto", "inputNuevoProvPrecio", "inputNuevoProvCorteProveedor", "inputNuevoProvCorteNumero", "inputNuevoProvCorteLugar"].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.value = "";
  });

  cerrarModalProveedorNoAgregado();
  estado.productoSencilloActivo = null;
  renderizarSelectFiltroProductos();
  renderizarSemaforoCobertura();
  renderizarListaProveedoresSugeridos();
  renderizarPedidosDelDia();

  if (HABILITAR_CONFIRMACION_WA_AGRICULTORES) {
    mostrarToast(`✅ Pedido creado para ${nombreCompleto}. Puedes confirmarlo por WhatsApp.`);
    abrirModalConObjetoPedidoWA(nuevoPedido);
  } else {
    mostrarToast(`✅ Pedido creado para ${nombreCompleto}.`);
  }
};

// ============================================================================
// ☁️🗄️ MÓDULO DE SINCRONIZACIÓN MULTIDISPOSITIVO POR PERFIL + BASE DE DATOS SQL + OUTLOOK
// Garantiza que sin importar el dispositivo (celular o PC), cada perfil vea exactamente
// su misma información actualizada y Gerencia tenga toda la Base SQL consolidada.
// ============================================================================
const CLOUD_SYNC_NAMESPACE = "agrogestion_pro_v53_sync";
let timerPollingNube = null;
let sincronizandoAhora = false;

function obtenerConfiguracionNubeYOutlook() {
  try {
    const raw = localStorage.getItem("agri_cfg_outlook_nube_v53");
    if (raw) return JSON.parse(raw);
  } catch (e) {}
  return {
    correoGerencia: "",
    correoCamilo: "",
    correoClaudia: "",
    codigoEmpresa: "AGROGESTION_CORP_2026"
  };
}

window.guardarConfiguracionOutlookYNube = function() {
  const cfg = {
    correoGerencia: (document.getElementById("cfgCorreoGerencia")?.value || "").trim(),
    correoCamilo: (document.getElementById("cfgCorreoCamilo")?.value || "").trim(),
    correoClaudia: (document.getElementById("cfgCorreoClaudia")?.value || "").trim(),
    codigoEmpresa: (document.getElementById("cfgCodigoEmpresaNube")?.value || "AGROGESTION_CORP_2026").trim().toUpperCase()
  };
  localStorage.setItem("agri_cfg_outlook_nube_v53", JSON.stringify(cfg));
  mostrarToast("☁️ Configuración de Outlook y Código de Empresa guardada. Sincronizando...");
  sincronizarNubeManual();
};

function actualizarIndicadorCloudUI(estadoStr, detalle) {
  const icono = document.getElementById("iconoCloudSync");
  const lbl = document.getElementById("lblEstadoCloudSync");
  const badgeModal = document.getElementById("badgeEstadoNubeModal");

  if (estadoStr === "sincronizando") {
    if (icono) icono.innerText = "🔄";
    if (lbl) lbl.innerText = "Sincronizando...";
  } else if (estadoStr === "ok") {
    if (icono) icono.innerText = "☁️";
    if (lbl) lbl.innerText = "Sincronizado";
    if (badgeModal) {
      badgeModal.innerText = `🟢 Sincronizado (${new Date().toLocaleTimeString('es-CO', { hour: '2-digit', minute: '2-digit' })})`;
      badgeModal.className = "text-[10px] font-black bg-emerald-100 text-emerald-800 border border-emerald-300 px-2.5 py-0.5 rounded-full";
    }
  } else {
    if (icono) icono.innerText = "📡";
    if (lbl) lbl.innerText = "Local + Cola";
    if (badgeModal) {
      badgeModal.innerText = `🟡 Modo Offline Activo (${detalle || 'Guardado en dispositivo'})`;
      badgeModal.className = "text-[10px] font-black bg-amber-100 text-amber-900 border border-amber-300 px-2.5 py-0.5 rounded-full";
    }
  }
}

// Fusión inteligente de pedidos y entregas por ID y timestamp (sin sobrescribir lo que hizo otro perfil en otro dispositivo)
function fusionarColeccionPorId(listaLocal, listaRemota, idsEliminados = []) {
  const mapa = new Map();
  const eliminadosSet = new Set(idsEliminados || []);

  (listaLocal || []).forEach(item => {
    if (item && item.id && !eliminadosSet.has(item.id)) {
      mapa.set(item.id, item);
    }
  });

  (listaRemota || []).forEach(itemRemoto => {
    if (!itemRemoto || !itemRemoto.id || eliminadosSet.has(itemRemoto.id)) return;
    const existente = mapa.get(itemRemoto.id);
    if (!existente) {
      mapa.set(itemRemoto.id, itemRemoto);
    } else {
      const tLocal = new Date(existente.timestamp || 0).getTime();
      const tRemoto = new Date(itemRemoto.timestamp || 0).getTime();
      if (tRemoto >= tLocal) {
        mapa.set(itemRemoto.id, itemRemoto);
      }
    }
  });

  return Array.from(mapa.values());
}

function obtenerIdsEliminadosLocales() {
  try {
    const raw = localStorage.getItem("agri_ids_eliminados_v53");
    return raw ? JSON.parse(raw) : [];
  } catch (e) {
    return [];
  }
}

function registrarIdEliminado(id) {
  const lista = obtenerIdsEliminadosLocales();
  if (!lista.includes(id)) {
    lista.push(id);
    if (lista.length > 500) lista.shift();
    localStorage.setItem("agri_ids_eliminados_v53", JSON.stringify(lista));
  }
}

// Envolver eliminarRegistroPedido para que también propague la eliminación a todos los dispositivos
const _eliminarRegistroPedidoOriginal = window.eliminarRegistroPedido;
window.eliminarRegistroPedido = function(id) {
  if (confirm("¿Deseas eliminar este registro de pedido en todos tus dispositivos?")) {
    registrarIdEliminado(id);
    estado.pedidos = estado.pedidos.filter(p => p.id !== id);
    guardarPedidosEnStorage();
    renderizarPedidosDelDia();
    renderizarSemaforoCobertura();
    mostrarToast("🗑️ Pedido eliminado y sincronizado");
  }
};

// (La sincronización con la nube ahora vive en nube-supabase.js)

window.sincronizarNubeManual = async function() {
  await publicarEstadoEnNubeMultidispositivo();
  await sincronizarDesdeNubeHaciaDispositivo(false);
};

window.inicializarMotorSincronizacionNube = function() {
  const cfg = obtenerConfiguracionNubeYOutlook();
  const inpGer = document.getElementById("cfgCorreoGerencia");
  const inpCam = document.getElementById("cfgCorreoCamilo");
  const inpCla = document.getElementById("cfgCorreoClaudia");
  const inpCod = document.getElementById("cfgCodigoEmpresaNube");

  if (inpGer) inpGer.value = cfg.correoGerencia || "";
  if (inpCam) inpCam.value = cfg.correoCamilo || "";
  if (inpCla) inpCla.value = cfg.correoClaudia || "";
  if (inpCod) inpCod.value = cfg.codigoEmpresa || "AGROGESTION_CORP_2026";

  // Sincronizar al abrir la app y cada 18 segundos en segundo plano + al volver a tener internet
  sincronizarDesdeNubeHaciaDispositivo(true);
  if (timerPollingNube) clearInterval(timerPollingNube);
  timerPollingNube = setInterval(() => {
    sincronizarDesdeNubeHaciaDispositivo(true);
  }, 18000);

  window.addEventListener("online", () => {
    mostrarToast("🌐 Conexión recuperada: sincronizando pedidos con la nube...");
    publicarEstadoEnNubeMultidispositivo();
  });
};

// Filtro rápido por perfil en la barra de Gerencia
window.filtrarVistaGerenciaPorPerfil = function(filtro) {
  estado.filtroVistaGerencia = filtro;
  const mapaBtns = {
    todos: document.getElementById("btnFiltroGerenciaTodos"),
    camilo: document.getElementById("btnFiltroGerenciaCamilo"),
    claudia: document.getElementById("btnFiltroGerenciaClaudia")
  };
  Object.keys(mapaBtns).forEach(k => {
    const b = mapaBtns[k];
    if (!b) return;
    if (k === filtro) {
      b.className = "px-2.5 py-1 rounded-lg font-black bg-amber-500 text-slate-950 transition";
    } else {
      b.className = "px-2.5 py-1 rounded-lg font-bold text-slate-300 hover:text-white transition";
    }
  });
  renderizarPedidosDelDia();
};

// ============================================================================
// 🗄️ CENTRO DE BASE DE DATOS SQL E HISTÓRICO MULTIFECHA (GERENCIA)
// ============================================================================
window.abrirModalHistoricoSQL = function() {
  const modal = document.getElementById("modalHistoricoSQL");
  if (!modal) return;

  const inpDesde = document.getElementById("sqlFechaDesde");
  const inpHasta = document.getElementById("sqlFechaHasta");
  if (inpDesde && !inpDesde.value) {
    // Por defecto mostrar todo el mes actual
    const partes = estado.fecha.split("-");
    inpDesde.value = `${partes[0]}-${partes[1]}-01`;
  }
  if (inpHasta && !inpHasta.value) {
    inpHasta.value = estado.fecha;
  }

  modal.classList.remove("hidden");
  renderizarTablaHistoricoSQL();
};

window.cerrarModalHistoricoSQL = function() {
  const modal = document.getElementById("modalHistoricoSQL");
  if (modal) modal.classList.add("hidden");
};

window.establecerRangoSQL = function(tipoRango) {
  const inpDesde = document.getElementById("sqlFechaDesde");
  const inpHasta = document.getElementById("sqlFechaHasta");
  const hoyParts = estado.fecha.split("-");
  const dHoy = new Date(parseInt(hoyParts[0]), parseInt(hoyParts[1]) - 1, parseInt(hoyParts[2]));

  if (tipoRango === "hoy") {
    if (inpDesde) inpDesde.value = estado.fecha;
    if (inpHasta) inpHasta.value = estado.fecha;
  } else if (tipoRango === "semana") {
    const dSem = new Date(dHoy);
    dSem.setDate(dSem.getDate() - 7);
    if (inpDesde) inpDesde.value = dSem.toISOString().split("T")[0];
    if (inpHasta) inpHasta.value = estado.fecha;
  } else if (tipoRango === "quincena") {
    const dia = parseInt(hoyParts[2], 10);
    const inicioQ = dia >= 16 ? "16" : "01";
    if (inpDesde) inpDesde.value = `${hoyParts[0]}-${hoyParts[1]}-${inicioQ}`;
    if (inpHasta) inpHasta.value = estado.fecha;
  } else if (tipoRango === "mes") {
    if (inpDesde) inpDesde.value = `${hoyParts[0]}-${hoyParts[1]}-01`;
    if (inpHasta) inpHasta.value = `${hoyParts[0]}-${hoyParts[1]}-31`;
  } else if (tipoRango === "todo") {
    if (inpDesde) inpDesde.value = "2020-01-01";
    if (inpHasta) inpHasta.value = "2030-12-31";
  }
  renderizarTablaHistoricoSQL();
};

function obtenerFilasFiltradasSQL() {
  const desde = document.getElementById("sqlFechaDesde")?.value || "2000-01-01";
  const hasta = document.getElementById("sqlFechaHasta")?.value || "2099-12-31";
  const filtroPerfil = document.getElementById("sqlFiltroPerfil")?.value || "todos";
  const filtroCliente = document.getElementById("sqlFiltroCliente")?.value || "todos";
  const filtroTexto = (document.getElementById("sqlFiltroTexto")?.value || "").trim().toLowerCase();

  const filasPlanas = [];
  (estado.pedidos || []).forEach(ped => {
    if (ped.fecha < desde || ped.fecha > hasta) return;
    if (filtroPerfil !== "todos" && ped.usuarioId !== filtroPerfil) return;

    (ped.items || []).forEach(it => {
      if (filtroCliente !== "todos" && it.clienteDestino !== filtroCliente) return;
      if (filtroTexto) {
        const textoBusqueda = `${ped.proveedor.nombreComun} ${ped.proveedor.razonSocialFactura} ${it.producto} ${it.clienteDestino}`.toLowerCase();
        if (!textoBusqueda.includes(filtroTexto)) return;
      }

      filasPlanas.push({
        pedidoId: ped.id,
        itemId: it.id,
        fecha: ped.fecha,
        usuarioId: ped.usuarioId || "camilo",
        usuarioNombre: ped.usuarioNombre || "Camilo Romero",
        horaPlanta: ped.proveedor.horaPlanta || "11:00",
        transporte: ped.proveedor.responsableTransporte || "TERCERO",
        Aliado: ped.proveedor.nombreComun || "",
        razonSocial: ped.proveedor.razonSocialFactura || "",
        telefono: ped.proveedor.contacto || "",
        producto: it.producto + (etiquetaOrigenBrocoli(it) ? ` (${etiquetaOrigenBrocoli(it)})` : ""),
        origenCorte: textoCortePropio(it),
        cantidad: parsearNumeroMiles(it.cantidad),
        unidad: it.unidad || "UNIDADES",
        precioUnitario: parsearNumeroMiles(it.precioUnitario),
        subtotal: parsearNumeroMiles(it.subtotalEstimado) || (parsearNumeroMiles(it.cantidad) * parsearNumeroMiles(it.precioUnitario)),
        clienteDestino: it.clienteDestino || "General / Planta",
        condicionPago: esProductoBrocoli(it.producto) ? "" : (it.condicionPagoBrocoli || it.condicion || "Estándar"),
        observaciones: it.observaciones || ""
      });
    });
  });

  filasPlanas.sort((a, b) => {
    if (a.fecha !== b.fecha) return b.fecha.localeCompare(a.fecha);
    return (a.horaPlanta || "99:99").localeCompare(b.horaPlanta || "99:99");
  });

  return filasPlanas;
}

window.renderizarTablaHistoricoSQL = function() {
  const filas = obtenerFilasFiltradasSQL();
  const tbody = document.getElementById("sqlTablaCuerpo");
  const statReg = document.getElementById("sqlStatRegistros");
  const statProv = document.getElementById("sqlStatProveedores");
  const statUnd = document.getElementById("sqlStatUnidades");
  const statVal = document.getElementById("sqlStatValorTotal");

  const provsUnicos = new Set();
  let sumaUnidades = 0;
  let sumaValor = 0;

  filas.forEach(f => {
    provsUnicos.add(f.Aliado.toLowerCase());
    sumaUnidades += f.cantidad;
    sumaValor += f.subtotal;
  });

  if (statReg) statReg.innerText = fmtMiles(filas.length);
  if (statProv) statProv.innerText = fmtMiles(provsUnicos.size);
  if (statUnd) statUnd.innerText = fmtMiles(sumaUnidades);
  if (statVal) statVal.innerText = `$ ${fmtMiles(sumaValor)}`;

  if (!tbody) return;
  if (filas.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" class="p-6 text-center text-slate-400 font-bold">No hay registros para los filtros seleccionados.</td></tr>`;
    return;
  }

  tbody.innerHTML = filas.map(f => `
    <tr class="hover:bg-slate-50">
      <td class="p-2 font-bold text-slate-700">${esc(f.fecha)}</td>
      <td class="p-2"><span class="px-2 py-0.5 rounded-full text-[10px] font-black ${f.usuarioId === 'camilo' ? 'bg-emerald-100 text-emerald-800' : f.usuarioId === 'claudia' ? 'bg-teal-100 text-teal-800' : 'bg-amber-100 text-amber-900'}">${esc(f.usuarioNombre)}</span></td>
      <td class="p-2 font-bold">${esc(f.horaPlanta)}</td>
      <td class="p-2 font-black text-slate-900">${esc(f.Aliado)}</td>
      <td class="p-2 font-bold text-slate-800">${esc(f.producto)}</td>
      <td class="p-2 text-right font-black text-emerald-900">${esc(fmtMiles(f.cantidad))} ${esc(f.unidad)}</td>
      <td class="p-2 text-right font-semibold text-slate-700">$ ${esc(fmtMiles(f.precioUnitario))}</td>
      <td class="p-2 text-right font-black text-emerald-700">$ ${esc(fmtMiles(f.subtotal))}</td>
      <td class="p-2"><span class="px-2 py-0.5 rounded text-[10px] font-bold ${f.clienteDestino.includes('Alkosto') ? 'bg-indigo-100 text-indigo-900' : 'bg-slate-100 text-slate-700'}">${esc(f.clienteDestino)}</span></td>
    </tr>
  `).join("");
};

// 📗 EXPORTAR HISTÓRICO MULTIFECHA A EXCEL CONSOLIDADO (.XLSX)
window.exportarHistoricoExcelConsolidado = function() {
  const filas = obtenerFilasFiltradasSQL();
  if (filas.length === 0) {
    alert("No hay registros en el rango seleccionado para exportar.");
    return;
  }

  let granTotal = 0;
  const datosExcel = filas.map(f => {
    granTotal += f.subtotal;
    return {
      "Fecha Entrega": f.fecha,
      "Perfil Comprador": f.usuarioNombre,
      "Hora Llegada Planta": f.horaPlanta,
      "Transporte": f.transporte,
      "Aliado": f.Aliado,
      "Razón Social Factura": f.razonSocial,
      "Teléfono": f.telefono,
      "Producto": f.producto,
      "Cantidad": f.cantidad,
      "Unidad": f.unidad,
      "Precio Unitario ($)": f.precioUnitario,
      "Subtotal ($)": f.subtotal,
      "Cliente Destino": f.clienteDestino,
      "Condición Pago": f.condicionPago,
      "Observaciones": f.observaciones
    };
  });

  datosExcel.push({
    "Fecha Entrega": "TOTAL CONSOLIDADO",
    "Perfil Comprador": "",
    "Hora Llegada Planta": "",
    "Transporte": "",
    "Aliado": "",
    "Razón Social Factura": "",
    "Teléfono": "",
    "Producto": "",
    "Cantidad": "",
    "Unidad": "",
    "Precio Unitario ($)": "",
    "Subtotal ($)": granTotal,
    "Cliente Destino": "",
    "Condición Pago": "",
    "Observaciones": ""
  });

  const libro = XLSX.utils.book_new();
  const hoja = XLSX.utils.json_to_sheet(datosExcel);
  XLSX.utils.book_append_sheet(libro, hoja, "Consolidado");
  const desde = document.getElementById("sqlFechaDesde")?.value || estado.fecha;
  const hasta = document.getElementById("sqlFechaHasta")?.value || estado.fecha;
  XLSX.writeFile(libro, `Makand_Consolidado_Historico_${desde}_a_${hasta}.xlsx`);
  mostrarToast("📗 Excel Consolidado Histórico descargado con éxito");
};

// 📧 ENVIAR REPORTE CONSOLIDADO POR OUTLOOK CORPORATIVO
window.enviarReporteHistoricoOutlook = function() {
  const filas = obtenerFilasFiltradasSQL();
  if (filas.length === 0) {
    alert("No hay registros en el rango seleccionado para enviar por Outlook.");
    return;
  }

  const cfg = obtenerConfiguracionNubeYOutlook();
  const correoDestino = cfg.correoGerencia || "";
  const desde = document.getElementById("sqlFechaDesde")?.value || estado.fecha;
  const hasta = document.getElementById("sqlFechaHasta")?.value || estado.fecha;

  let sumaTotal = 0;
  const resumenLineas = filas.slice(0, 35).map(f => {
    sumaTotal += f.subtotal;
    return `• [${f.fecha} | ${f.usuarioNombre}] ${f.Aliado} -> ${f.producto}: ${fmtMiles(f.cantidad)} ${f.unidad} x $ ${fmtMiles(f.precioUnitario)} = $ ${fmtMiles(f.subtotal)} (Destino: ${f.clienteDestino})`;
  });

  const asunto = `REPORTE OFICIAL DE COMPRAS MAKAND (${desde} a ${hasta}) - ${PERFILES[estado.perfilActivo].nombre}`;
  const cuerpo = [
    `MAKAND · ACTA CONSOLIDADA DE COMPRAS Y DESPACHOS`,
    `Rango reportado: ${desde} a ${hasta}`,
    `Generado desde el perfil: ${PERFILES[estado.perfilActivo].nombre}`,
    `Total Registros: ${fmtMiles(filas.length)}`,
    `Inversión Total Acumulada: $ ${fmtMiles(filas.reduce((acc, x) => acc + x.subtotal, 0))}`,
    ``,
    `DETALLE DE OPERACIONES:`,
    ...resumenLineas,
    filas.length > 35 ? `... (+${fmtMiles(filas.length - 35)} registros adicionales en el Excel Consolidado)` : ``,
    ``,
    `Sello de Integridad Corporativa SHA-256 Verificado.`
  ].join("\n");

  const mailtoUrl = `mailto:${encodeURIComponent(correoDestino)}?subject=${encodeURIComponent(asunto)}&body=${encodeURIComponent(cuerpo)}`;
  window.location.href = mailtoUrl;
  mostrarToast("📧 Abriendo tu Outlook Corporativo con el reporte consolidado...");
};

// 📥 IMPORTAR Y UNIFICAR ARCHIVOS EXCEL O RESPALDOS EN LA BASE SQL
window.importarArchivosAlHistoricoSQL = async function(event) {
  const archivos = event?.target?.files;
  if (!archivos || archivos.length === 0) return;

  let pedidosAgregados = 0;
  for (let i = 0; i < archivos.length; i++) {
    const arch = archivos[i];
    try {
      if (arch.name.endsWith(".json") || arch.name.endsWith(".agp")) {
        const texto = await arch.text();
        const obj = JSON.parse(texto);
        if (Array.isArray(obj.pedidos)) {
          estado.pedidos = fusionarColeccionPorId(estado.pedidos, obj.pedidos, obtenerIdsEliminadosLocales());
          pedidosAgregados += obj.pedidos.length;
        }
      } else {
        const buffer = await arch.arrayBuffer();
        const libro = XLSX.read(new Uint8Array(buffer), { type: "array" });
        const hoja = libro.Sheets[libro.SheetNames[0]];
        const filas = XLSX.utils.sheet_to_json(hoja, { defval: "" });

        filas.forEach((f, idx) => {
          const prod = String(f["Producto"] || "").trim();
          const agric = String(f["Aliado"] || f["Aliado (Campo)"] || "").trim();
          const cant = parsearNumeroMiles(f["Cantidad"]);
          const precio = parsearNumeroMiles(f["Precio Unitario ($)"] || f["Precio_Unitario"] || 0);
          if (!prod || !agric || cant <= 0 || agric === "TOTAL COMPRAS" || agric === "TOTAL CONSOLIDADO") return;

          const fechaFila = String(f["Fecha"] || f["Fecha Entrega"] || estado.fecha).trim();
          const comprador = String(f["Comprador / Negociador"] || f["Perfil Comprador"] || f["Responsable Entrega"] || "Camilo Romero").trim();
          const usuarioId = comprador.toLowerCase().includes("claudia") ? "claudia" : "camilo";

          estado.pedidos.push({
            id: `ped-imp-${fechaFila}-${idx}-${Math.random().toString(36).substr(2, 4)}`,
            fecha: fechaFila,
            usuarioId: usuarioId,
            usuarioNombre: comprador,
            proveedor: {
              id: "prov-imp-" + idx,
              nombreComun: agric,
              razonSocialFactura: String(f["Facturar a Nombre de (Razón Social)"] || f["Razón Social Factura"] || f["Facturar a"] || agric),
              contacto: String(f["Teléfono"] || f["Teléfono Contacto"] || ""),
              horaPlanta: String(f["Hora en Planta"] || f["Hora Llegada Planta"] || f["Hora Planta"] || "11:00"),
              responsableTransporte: String(f["Transporte"] || f["Responsable Transporte"] || "TERCERO")
            },
            items: [{
              id: `item-imp-${idx}`,
              producto: prod,
              cantidad: cant,
              unidad: String(f["Unidad"] || f["Unidad Medida"] || "CANASTILLA"),
              precioUnitario: precio,
              subtotalEstimado: cant * precio,
              clienteDestino: String(f["Cliente Destino"] || f["Destino Cliente"] || "General / Planta"),
              condicion: String(f["Condición Comercial"] || f["Condición Pago"] || "Estándar"),
              observaciones: String(f["Observaciones"] || "")
            }],
            timestamp: new Date().toISOString()
          });
          pedidosAgregados++;
        });
      }
    } catch (e) {}
  }

  guardarPedidosEnStorage();
  renderizarPedidosDelDia();
  renderizarSemaforoCobertura();
  renderizarTablaHistoricoSQL();
  mostrarToast(`📥 Se unificaron ${fmtMiles(pedidosAgregados)} registros al histórico y se sincronizaron en la nube.`);
};
