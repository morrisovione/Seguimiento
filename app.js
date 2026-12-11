(function () {
  const cfg = window.TORRE_CONFIG || {};
  const UNIDADES_TALLER = (cfg.UNIDADES_EN_TALLER || ["CDP63", "CDP52"]).map((u) =>
    String(u).toUpperCase()
  );

  const CODIGOS_NO_OCUPADOS = [
    "POI", "ABAUS", "FNAP", "FEQUI", "CLTAP", "ANULA", "CIFIN", "COMER",
    "PMUNC", "MECON", "FPOST", "CLIDU", "NQSER", "FTAP", "FIPTV", "IPTVH",
    "ATELI", "FIWAY", "FPOS1", "EXCED"
  ];
  const STORAGE_PREFIX = "torre_control_seguimiento_v37";
  const SESION_USUARIO_KEY = "torre_control_usuario_activo_v2";

  const CREDENCIALES_USUARIOS = {
    OviOne: "ezequiel",
    "165H": "ultra7"
  };

  let supabaseClient = null;
  if (window.supabase && cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY) {
    try {
      supabaseClient = window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY);
    } catch (_) {
      supabaseClient = null;
    }
  }

  let usuarioActual = (() => {
    try {
      return sessionStorage.getItem(SESION_USUARIO_KEY) || "OviOne";
    } catch (_) {
      return "OviOne";
    }
  })();

  let filasCsvEta = [];
  let filasExcelBolsa = [];
  let nombreArchivoCsv = "";
  let nombreArchivoExcel = "";
  let nombreArchivoVacantes = "";
  let registrosVacantes = [];
  let mapaExcelPorSol = new Map();
  let solicitudesExcluidasSet = new Set();
  let ordenesActivas = [];
  let ordenesBajasCorte = [];
  let ordenesEvaluadas = [];
  let matrizSeguimientoRows = [];
  let cierresSensiblesDetectados = [];
  let avisoCierreSensibleOculto = false;
  let filtroActual = "TODAS";
  let horaSimuladaDecimal = null;

  const pantallaAccesoUsuario = document.getElementById("pantallaAccesoUsuario");
  const btnPerfilSegBo = document.getElementById("btnPerfilSegBo");
  const btnPerfilOviOne = document.getElementById("btnPerfilOviOne");
  const cajaPasswordOviOne = document.getElementById("cajaPasswordOviOne");
  const inputPasswordOviOne = document.getElementById("inputPasswordOviOne");
  const errorPasswordOviOne = document.getElementById("errorPasswordOviOne");
  const btnEntrarOviOne = document.getElementById("btnEntrarOviOne");
  const badgeUsuarioActivo = document.getElementById("badgeUsuarioActivo");
  const btnCambiarUsuario = document.getElementById("btnCambiarUsuario");

  const inputCsvEta = document.getElementById("inputCsvEta");
  const inputExcelBolsa = document.getElementById("inputExcelBolsa");
  const fechaCorteInput = document.getElementById("fechaCorteInput");
  const simuladorHoraInput = document.getElementById("simuladorHoraInput");
  const btnHoraReal = document.getElementById("btnHoraReal");
  const etiquetaHoraActiva = document.getElementById("etiquetaHoraActiva");
  const mensajeImportacion = document.getElementById("mensajeImportacion");
  const panelRefreshLog = document.getElementById("panelRefreshLog");
  const detalleRefreshLog = document.getElementById("detalleRefreshLog");
  const estadoConexion = document.getElementById("estadoConexion");
  const estadoCruceExcel = document.getElementById("estadoCruceExcel");
  const avisoExcluidos = document.getElementById("avisoExcluidos");
  const tbodyOrdenes = document.getElementById("tbodyOrdenes");
  const filtroCdp = document.getElementById("filtroCdp");
  const buscadorInput = document.getElementById("buscadorInput");
  const badgeFiltroActual = document.getElementById("badgeFiltroActual");

  let perfilPendienteClave = "OviOne";

  function claveStorageUsuario(usuario = usuarioActual) {
    const limpio = String(usuario || "OviOne").replace(/[^a-zA-Z0-9_-]/g, "_");
    return `${STORAGE_PREFIX}_${limpio}`;
  }

  function esTecnicoUnidadValida(codigo) {
    return /^(CDP|PRI)\d+/i.test(String(codigo || "").trim());
  }

  function esTecnicoCdpValido(codigo) {
    return esTecnicoUnidadValida(codigo);
  }

  function ocultarCuadroActualPuesto() {
    const es165H = String(usuarioActual).toUpperCase() === "165H";
    const candidatos = Array.from(
      document.querySelectorAll("div, section, article, aside, span, p, label")
    );
    for (const el of candidatos) {
      if (el === document.body || el === document.documentElement) continue;
      const txt = (el.textContent || "").replace(/\s+/g, " ").trim().toUpperCase();
      const coincidePuesto =
        txt === "ACTUAL PUESTO" ||
        txt === "PUESTO ACTUAL" ||
        txt.includes("ACTUAL (PUESTO 13)") ||
        txt.includes("META PODIO");

      if (coincidePuesto && es165H) {
        const tarjeta =
          el.closest("[data-puesto], .actual-puesto, .puesto-actual, .card, .box, .panel") ||
          el.parentElement;
        if (tarjeta && tarjeta !== document.body && tarjeta.children.length <= 4) {
          tarjeta.style.display = "none";
          tarjeta.classList.add("hidden");
        } else {
          el.style.display = "none";
          el.classList.add("hidden");
        }
      }
    }
  }

  function aplicarMarcaPorUsuario() {
    const esProintel = String(usuarioActual).toUpperCase() === "165H";

    const elementos = Array.from(
      document.querySelectorAll("span, div, p, a, badge, label, strong")
    );
    for (const el of elementos) {
      if (el.id === "badgeMarcaEmpresaUsuario") continue;
      if (el.children.length > 0) continue;
      const txt = (el.textContent || "").replace(/\s+/g, " ").trim().toUpperCase();
      if (esProintel && /CONTRUDEPORT\s*[·\-–—]?\s*ZONA\s*CENTRO/i.test(txt)) {
        el.style.display = "none";
        el.classList.add("hidden");
        el.dataset.ocultadoPor165h = "1";
      } else if (!esProintel && el.dataset.ocultadoPor165h === "1") {
        el.style.display = "";
        el.classList.remove("hidden");
        delete el.dataset.ocultadoPor165h;
      }
    }

    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    let nodo;
    while ((nodo = walker.nextNode())) {
      if (!nodo.parentElement) continue;
      if (nodo.parentElement.closest("script, style, textarea, input")) continue;
      const original = nodo.nodeValue || "";
      if (esProintel && /CONTRUDEPORT\s*[·\-–—]?\s*ZONA\s*CENTRO/i.test(original)) {
        nodo.nodeValue = original.replace(
          /CONTRUDEPORT\s*[·\-–—]?\s*ZONA\s*CENTRO/gi,
          "PROINTEL"
        );
      }
    }

    const badgeMarca = document.getElementById("badgeMarcaEmpresaUsuario");
    if (badgeMarca) {
      badgeMarca.textContent = esProintel ? "PROINTEL" : "CONTRUDEPORT · ZONA CENTRO";
    }
  }

  function prepararControlesAccesoMultiUsuario() {
    if (pantallaAccesoUsuario && !document.getElementById("btnPerfil165H")) {
      const contenedorBotones =
        (btnPerfilOviOne && btnPerfilOviOne.parentElement) ||
        pantallaAccesoUsuario.querySelector("div");

      if (contenedorBotones) {
        const btn165H = document.createElement("button");
        btn165H.type = "button";
        btn165H.id = "btnPerfil165H";
        btn165H.className =
          btnPerfilOviOne && btnPerfilOviOne.className
            ? btnPerfilOviOne.className
            : "px-4 py-2.5 rounded-lg bg-slate-800 text-white font-bold text-sm hover:bg-slate-700 transition";
        btn165H.textContent = "165H";
        btn165H.addEventListener("click", () => {
          perfilPendienteClave = "165H";
          if (cajaPasswordOviOne) cajaPasswordOviOne.classList.remove("hidden");
          if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
          if (inputPasswordOviOne) {
            inputPasswordOviOne.value = "";
            inputPasswordOviOne.placeholder = "Contraseña 165H";
            inputPasswordOviOne.focus();
          }
        });
        contenedorBotones.appendChild(btn165H);
      }
    }

    if (
      badgeUsuarioActivo &&
      badgeUsuarioActivo.parentElement &&
      !document.getElementById("badgeMarcaEmpresaUsuario")
    ) {
      const bMarca = document.createElement("span");
      bMarca.id = "badgeMarcaEmpresaUsuario";
      bMarca.className =
        "ml-1.5 px-2 py-0.5 rounded bg-indigo-950 text-indigo-200 border border-indigo-700 text-[10px] font-extrabold uppercase";
      bMarca.textContent =
        String(usuarioActual).toUpperCase() === "165H"
          ? "PROINTEL"
          : "CONTRUDEPORT · ZONA CENTRO";
      badgeUsuarioActivo.parentElement.insertBefore(bMarca, badgeUsuarioActivo.nextSibling);
    }
  }

  function crearControlesVacantes() {
    if (document.getElementById("panelVacantesDia")) return;

    const ancla =
      panelRefreshLog ||
      (mensajeImportacion && mensajeImportacion.parentElement) ||
      (tbodyOrdenes && tbodyOrdenes.closest("table") && tbodyOrdenes.closest("table").parentElement);

    if (!ancla || !ancla.parentElement) return;

    const wrapper = document.createElement("div");
    wrapper.id = "panelVacantesDia";
    wrapper.className =
      "mb-2.5 rounded-lg border border-slate-200 bg-white/95 px-3 py-2 shadow-sm";
    wrapper.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-2">
        <div class="flex flex-wrap items-center gap-1.5">
          <button type="button" id="btnVacantesDia"
            class="px-2.5 py-1 rounded-md bg-amber-500 hover:bg-amber-600 text-slate-950 font-extrabold text-xs transition shadow-xs">
            VACANTES
          </button>
          <label for="inputArchivoVacantes"
            class="cursor-pointer px-2.5 py-1 rounded-md bg-slate-800 hover:bg-slate-700 text-white font-semibold text-xs transition">
            Subir Vacantes
          </label>
          <input type="file" id="inputArchivoVacantes" accept=".xlsx,.xls,.csv" class="hidden" />
          <span id="badgeArchivoVacantes" class="text-[11px] text-slate-500 font-medium">Sin archivo de vacantes</span>
        </div>
        <div id="resultadoVacantesDia" class="text-xs text-slate-700 font-medium"></div>
      </div>
    `;

    ancla.parentElement.insertBefore(wrapper, ancla);

    const inputVac = document.getElementById("inputArchivoVacantes");
    const btnVac = document.getElementById("btnVacantesDia");

    if (inputVac) {
      inputVac.addEventListener("change", (e) => {
        const archivo = e.target.files && e.target.files[0];
        if (!archivo) return;
        cargarArchivoVacantes(archivo);
      });
    }

    if (btnVac) {
      btnVac.addEventListener("click", () => {
        mostrarVacantesParaFechaCorte(true);
      });
    }
  }

  function actualizarBadgeVacantes() {
    const badge = document.getElementById("badgeArchivoVacantes");
    if (!badge) return;
    if (nombreArchivoVacantes && registrosVacantes.length > 0) {
      badge.textContent = `✓ ${nombreArchivoVacantes} (${registrosVacantes.length} reg.)`;
      badge.className = "text-[11px] text-emerald-700 font-semibold truncate max-w-[260px]";
      badge.title = nombreArchivoVacantes;
    } else {
      badge.textContent = "Sin archivo de vacantes";
      badge.className = "text-[11px] text-slate-500 font-medium";
    }
  }

  function cargarArchivoVacantes(archivo) {
    nombreArchivoVacantes = archivo.name;
    const reader = new FileReader();
    const esCsv = /\.csv$/i.test(archivo.name);

    reader.onload = (evt) => {
      try {
        let filasRaw = [];
        if (esCsv) {
          if (!window.Papa) throw new Error("No cargó PapaParse.");
          const res = window.Papa.parse(String(evt.target.result || ""), {
            header: true,
            skipEmptyLines: "greedy",
            delimitersToGuess: [",", ";", "\t", "|"]
          });
          filasRaw = Array.isArray(res.data) ? res.data : [];
        } else {
          if (!window.XLSX) throw new Error("No cargó XLSX.");
          const data = new Uint8Array(evt.target.result);
          const wb = window.XLSX.read(data, { type: "array" });
          const hoja = wb.Sheets[wb.SheetNames[0]];
          filasRaw = hoja ? window.XLSX.utils.sheet_to_json(hoja, { defval: "" }) : [];
        }

        const parseados = [];
        for (const r of filasRaw) {
          const fechaRaw = obtenerValorColumna(r, ["FECHA", "Fecha", "DATE", "Fecha Vacante"]);
          const cuadRaw = obtenerValorColumna(r, [
            "CUADRILLA",
            "Cuadrilla",
            "TECNICO",
            "COD_TEC",
            "UNIDAD"
          ]).toUpperCase();

          const dt = parsearFechaFlexible(fechaRaw, false);
          const fechaIso = dt ? formatearFechaISO(dt) : "";
          const cuadrillaLimpia = cuadRaw.replace(/\s+/g, "");

          if (fechaIso && cuadrillaLimpia) {
            parseados.push({
              fecha_iso: fechaIso,
              fecha_texto: dt ? formatearFechaCorta(dt) : fechaRaw,
              cuadrilla: cuadrillaLimpia
            });
          }
        }

        registrosVacantes = parseados;
        guardarEstadoLocal();
        actualizarBadgeVacantes();
        mostrarVacantesParaFechaCorte(false);
      } catch (err) {
        const resEl = document.getElementById("resultadoVacantesDia");
        if (resEl) {
          resEl.innerHTML = `<span class="text-rose-700 font-bold">Error al leer vacantes: ${escaparHtml(
            err.message
          )}</span>`;
        }
      }
    };

    if (esCsv) reader.readAsText(archivo, "UTF-8");
    else reader.readAsArrayBuffer(archivo);
  }

  function obtenerVacantesFecha(fechaIso) {
    if (!registrosVacantes.length || !fechaIso) return [];
    const setCuad = new Set();
    for (const item of registrosVacantes) {
      if (item.fecha_iso === fechaIso && item.cuadrilla) {
        setCuad.add(item.cuadrilla);
      }
    }
    return Array.from(setCuad).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }

  function mostrarVacantesParaFechaCorte(mostrarAvisoVacio = true) {
    const resEl = document.getElementById("resultadoVacantesDia");
    if (!resEl) return;

    const fechaCorteDt = obtenerFechaCorte();
    const fechaIso = formatearFechaISO(fechaCorteDt);
    const fechaCorta = formatearFechaCorta(fechaCorteDt);

    if (!registrosVacantes.length) {
      resEl.innerHTML = mostrarAvisoVacio
        ? `<span class="text-amber-800 font-semibold">Sube primero el archivo de vacantes (${fechaCorta}).</span>`
        : "";
      return;
    }

    const vacantesHoy = obtenerVacantesFecha(fechaIso);
    if (!vacantesHoy.length) {
      resEl.innerHTML = `<span class="text-slate-600">Sin vacantes registradas para el <strong>${escaparHtml(
        fechaCorta
      )}</strong> (${escaparHtml(fechaIso)}).</span>`;
      return;
    }

    const chips = vacantesHoy
      .map(
        (c) =>
          `<span class="inline-block px-2 py-0.5 rounded bg-amber-100 text-amber-950 border border-amber-400 font-mono text-[11px] font-extrabold">${escaparHtml(
            c
          )}</span>`
      )
      .join(" ");

    resEl.innerHTML = `<span class="text-slate-800 font-bold mr-1">Vacantes ${escaparHtml(
      fechaCorta
    )} (${vacantesHoy.length}):</span>${chips}`;
  }

  function ajustarEncabezadoTablaPlataforma() {
    if (!tbodyOrdenes) return;
    const tabla = tbodyOrdenes.closest("table");
    const theadRow = tabla ? tabla.querySelector("thead tr") : null;
    if (!theadRow) return;

    const ths = Array.from(theadRow.querySelectorAll("th"));
    ths.forEach((th) => {
      const txt = th.textContent.replace(/\s+/g, " ").trim().toUpperCase();
      if (
        txt.includes("DÍAS / FEC_CITA") ||
        txt.includes("DIAS / FEC_CITA") ||
        txt.includes("CLIENTE / UBICACIÓN") ||
        txt.includes("CLIENTE / UBICACION")
      ) {
        th.style.display = "none";
      } else if (txt.includes("CLARO (MOT")) {
        th.textContent = "CLARO (MOT / COMENTARIO EXACTOS)";
      }
    });
  }

  function aplicarEstiloMinimalistaYControles() {
    if (!document.getElementById("torreMinimalLuxuryStyles")) {
      const style = document.createElement("style");
      style.id = "torreMinimalLuxuryStyles";
      style.textContent = `
        @keyframes pulsoCierreSensible {
          0%, 100% {
            box-shadow: 0 0 0 0 rgba(220, 38, 38, 0.35);
            border-color: rgb(239, 68, 68);
          }
          50% {
            box-shadow: 0 0 0 5px rgba(220, 38, 38, 0);
            border-color: rgb(185, 28, 28);
          }
        }
        .alerta-cierre-intermitente {
          animation: pulsoCierreSensible 1.4s ease-in-out infinite;
        }
        .kpi-grid-luxury {
          display: grid !important;
          grid-template-columns: repeat(auto-fit, minmax(118px, 1fr)) !important;
          gap: 0.45rem !important;
        }
        .kpi-card {
          padding: 0.5rem 0.65rem !important;
          border-radius: 0.6rem !important;
          min-height: auto !important;
          box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
          transition: all 0.16s ease !important;
        }
        .kpi-card:hover {
          transform: translateY(-1px);
          box-shadow: 0 4px 10px rgba(15, 23, 42, 0.07) !important;
        }
        .kpi-card.kpi-activa {
          outline: 2px solid #0f172a !important;
          outline-offset: -1px !important;
        }
        .kpi-card div:nth-child(1),
        .kpi-card span:first-child {
          font-size: 9.5px !important;
          letter-spacing: 0.04em !important;
          line-height: 1.15 !important;
        }
        .kpi-card div:nth-child(2) {
          font-size: 1.15rem !important;
          line-height: 1.2 !important;
          margin-top: 0.15rem !important;
          margin-bottom: 0.1rem !important;
        }
        .kpi-card div:nth-child(3) {
          font-size: 9.5px !important;
          line-height: 1.15 !important;
          opacity: 0.85 !important;
        }
      `;
      document.head.appendChild(style);
    }

    const btnMsvExistente = document.querySelector('[data-filtro="MSV"]');
    if (btnMsvExistente) btnMsvExistente.remove();

    const tarjetas = Array.from(document.querySelectorAll(".kpi-card"));
    if (tarjetas.length > 0) {
      const cont = tarjetas[0].parentElement;
      if (cont) {
        cont.classList.add("kpi-grid-luxury");

        if (!document.getElementById("bannerCierreSensible")) {
          const banner = document.createElement("div");
          banner.id = "bannerCierreSensible";
          banner.className =
            "hidden mb-2.5 rounded-lg border-2 border-red-500 bg-red-50 px-3 py-2 text-red-950 alerta-cierre-intermitente";
          cont.parentElement.insertBefore(banner, cont);
        }
      }

      if (cont && !document.querySelector('[data-filtro="CERRADA_ETA"]')) {
        const btnComp = document.createElement("button");
        btnComp.type = "button";
        btnComp.id = "btnKpiCompletadas";
        btnComp.className =
          "kpi-card text-left border border-emerald-300/90 bg-emerald-50/70 hover:bg-emerald-100/70";
        btnComp.setAttribute("data-filtro", "CERRADA_ETA");
        btnComp.innerHTML = `
          <div class="flex items-center justify-between gap-1">
            <span class="font-bold uppercase text-emerald-900">COMPLETADAS</span>
            <span id="badgeSensibleComp" class="hidden px-1.5 py-0.2 rounded bg-red-600 text-white text-[9px] font-extrabold">! 0</span>
          </div>
          <div id="kpiCerradasEta" class="font-extrabold text-emerald-700">0</div>
          <div id="subKpiCompletadas" class="text-emerald-800 truncate">Cerradas ETA</div>
        `;
        cont.appendChild(btnComp);
      }
    }

    if (inputCsvEta && inputCsvEta.parentElement && !document.getElementById("badgeArchivoCsvGuardado")) {
      const bCsv = document.createElement("div");
      bCsv.id = "badgeArchivoCsvGuardado";
      bCsv.className = "text-[10.5px] font-semibold text-indigo-700 mt-1 hidden truncate";
      inputCsvEta.parentElement.appendChild(bCsv);
    }

    if (
      inputExcelBolsa &&
      inputExcelBolsa.parentElement &&
      !document.getElementById("badgeArchivoExcelGuardado")
    ) {
      const bXls = document.createElement("div");
      bXls.id = "badgeArchivoExcelGuardado";
      bXls.className = "text-[10.5px] font-semibold text-emerald-700 mt-1 hidden truncate";
      inputExcelBolsa.parentElement.appendChild(bXls);
    }

    crearControlesVacantes();
    prepararControlesAccesoMultiUsuario();
    ocultarCuadroActualPuesto();
    ajustarEncabezadoTablaPlataforma();
  }

  function actualizarEtiquetasArchivosGuardados() {
    const bCsv = document.getElementById("badgeArchivoCsvGuardado");
    if (bCsv) {
      if (nombreArchivoCsv) {
        bCsv.textContent = `✓ ${nombreArchivoCsv}`;
        bCsv.title = nombreArchivoCsv;
        bCsv.classList.remove("hidden");
      } else {
        bCsv.classList.add("hidden");
      }
    }
    const bXls = document.getElementById("badgeArchivoExcelGuardado");
    if (bXls) {
      if (nombreArchivoExcel) {
        bXls.textContent = `✓ ${nombreArchivoExcel}`;
        bXls.title = nombreArchivoExcel;
        bXls.classList.remove("hidden");
      } else {
        bXls.classList.add("hidden");
      }
    }
    actualizarBadgeVacantes();
  }

  function formatearFechaISO(dt) {
    if (!dt || isNaN(dt.getTime())) return "";
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}-${String(
      dt.getDate()
    ).padStart(2, "0")}`;
  }

  function formatearFechaCorta(dt) {
    if (!dt || isNaN(dt.getTime())) return "";
    return `${String(dt.getDate()).padStart(2, "0")}/${String(dt.getMonth() + 1).padStart(
      2,
      "0"
    )}/${dt.getFullYear()}`;
  }

  function fechaCalendarioLocal(dt) {
    if (!dt || isNaN(dt.getTime())) return null;
    return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
  }

  if (fechaCorteInput && !fechaCorteInput.value) {
    fechaCorteInput.value = formatearFechaISO(new Date());
  }

  function cargarEstadoDeUsuario(nombreUsuario) {
    const clave = claveStorageUsuario(nombreUsuario);
    nombreArchivoCsv = "";
    nombreArchivoExcel = "";
    nombreArchivoVacantes = "";
    registrosVacantes = [];
    ordenesActivas = [];
    ordenesBajasCorte = [];
    ordenesEvaluadas = [];
    matrizSeguimientoRows = [];
    cierresSensiblesDetectados = [];
    avisoCierreSensibleOculto = false;
    filtroActual = "TODAS";
    if (fechaCorteInput) {
      fechaCorteInput.value = formatearFechaISO(new Date());
    }

    try {
      const raw = localStorage.getItem(clave);
      if (raw) {
        const previo = JSON.parse(raw);
        if (previo.fechaCorte && fechaCorteInput) {
          fechaCorteInput.value = previo.fechaCorte;
        }
        if (previo.filtroActual && previo.filtroActual !== "MSV") {
          filtroActual = previo.filtroActual;
        }
        if (previo.nombreArchivoCsv) nombreArchivoCsv = previo.nombreArchivoCsv;
        if (previo.nombreArchivoExcel) nombreArchivoExcel = previo.nombreArchivoExcel;
        if (previo.nombreArchivoVacantes) nombreArchivoVacantes = previo.nombreArchivoVacantes;
        if (Array.isArray(previo.registrosVacantes)) {
          registrosVacantes = previo.registrosVacantes;
        }
        if (Array.isArray(previo.cierresSensiblesDetectados)) {
          cierresSensiblesDetectados = previo.cierresSensiblesDetectados;
        }
        if (typeof previo.avisoCierreSensibleOculto === "boolean") {
          avisoCierreSensibleOculto = previo.avisoCierreSensibleOculto;
        }
        if (Array.isArray(previo.ordenesActivas)) {
          ordenesActivas = previo.ordenesActivas.map((o) => ({
            ...o,
            fecha_prog_dt: o.fecha_prog_dt ? fechaCalendarioLocal(new Date(o.fecha_prog_dt)) : null
          }));
        }
        ordenesBajasCorte = Array.isArray(previo.ordenesBajasCorte) ? previo.ordenesBajasCorte : [];
        ordenesEvaluadas = [...ordenesActivas, ...ordenesBajasCorte];
        matrizSeguimientoRows = Array.isArray(previo.matrizSeguimientoRows)
          ? previo.matrizSeguimientoRows
          : [];
      }
    } catch (_) {}

    actualizarEtiquetasArchivosGuardados();
    mostrarVacantesParaFechaCorte(false);
    actualizarSelectorCdp();
    actualizarKPIs();
    renderizarAlertaCierresSensibles();
    renderizarSeguimientoRuta();
    renderizarTabla();
    aplicarMarcaPorUsuario();
    ocultarCuadroActualPuesto();
  }

  function establecerUsuarioActivo(nombreUsuario, recargarDatosUsuario = true) {
    usuarioActual = nombreUsuario;
    try {
      sessionStorage.setItem(SESION_USUARIO_KEY, nombreUsuario);
    } catch (_) {}
    if (badgeUsuarioActivo) badgeUsuarioActivo.textContent = `Usuario: ${nombreUsuario}`;
    if (pantallaAccesoUsuario) {
      pantallaAccesoUsuario.classList.add("hidden");
      pantallaAccesoUsuario.style.display = "none";
    }
    if (recargarDatosUsuario) {
      cargarEstadoDeUsuario(nombreUsuario);
    } else {
      aplicarMarcaPorUsuario();
      ocultarCuadroActualPuesto();
    }
  }

  function validarAccesoConClave() {
    const perfil = perfilPendienteClave || "OviOne";
    const claveEsperada = CREDENCIALES_USUARIOS[perfil];
    const claveIngresada = inputPasswordOviOne ? inputPasswordOviOne.value.trim() : "";

    if (claveIngresada === claveEsperada) {
      if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
      establecerUsuarioActivo(perfil, true);
      if (mensajeImportacion) {
        const marca = perfil === "165H" ? "PROINTEL" : perfil;
        mensajeImportacion.textContent = `Sesión independiente activa: ${perfil} (${marca}).`;
      }
    } else if (errorPasswordOviOne) {
      errorPasswordOviOne.classList.remove("hidden");
    }
  }

  function escaparHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normalizarClave(k) {
    return String(k || "")
      .replace(/^[\ufeff"'\s]+|["'\s]+$/g, "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase();
  }

  function obtenerValorColumna(fila, posiblesNombres) {
    if (!fila || typeof fila !== "object") return "";
    for (const nombre of posiblesNombres) {
      if (
        fila[nombre] !== undefined &&
        fila[nombre] !== null &&
        String(fila[nombre]).trim() !== ""
      ) {
        return String(fila[nombre]).trim();
      }
    }
    const claves = Object.keys(fila);
    for (const nombre of posiblesNombres) {
      const objetivo = normalizarClave(nombre);
      const matchKey = claves.find((k) => normalizarClave(k) === objetivo);
      if (
        matchKey &&
        fila[matchKey] !== undefined &&
        fila[matchKey] !== null &&
        String(fila[matchKey]).trim() !== ""
      ) {
        return String(fila[matchKey]).trim();
      }
    }
    return "";
  }

  function serialExcelAFecha(valor) {
    if (valor === null || valor === undefined || valor === "") return null;
    let num = null;
    if (typeof valor === "number") {
      num = valor;
    } else {
      const limpio = String(valor).trim().replace(",", ".");
      if (/^\d{4,6}(\.\d+)?$/.test(limpio)) num = parseFloat(limpio);
    }
    if (num === null || isNaN(num) || num < 20000 || num > 80000) return null;
    const diasEnteros = Math.floor(num);
    const utcMs = Date.UTC(1899, 11, 30) + diasEnteros * 86400000;
    const dUtc = new Date(utcMs);
    return isNaN(dUtc.getTime())
      ? null
      : new Date(dUtc.getUTCFullYear(), dUtc.getUTCMonth(), dUtc.getUTCDate());
  }

  function parsearFechaFlexible(valor, permitirMdY = false) {
    if (valor === null || valor === undefined || valor === "") return null;
    if (valor instanceof Date && !isNaN(valor.getTime())) {
      return fechaCalendarioLocal(valor);
    }
    const fechaSerial = serialExcelAFecha(valor);
    if (fechaSerial) return fechaSerial;

    const strVal = String(valor).trim();
    const limpio = strVal.split(/\s+/)[0];
    if (!limpio) return null;

    let m = limpio.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
    if (m) {
      const d = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
      return isNaN(d.getTime()) ? null : fechaCalendarioLocal(d);
    }

    m = limpio.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      const p1 = parseInt(m[1], 10);
      const p2 = parseInt(m[2], 10);
      let anio = parseInt(m[3], 10);
      if (anio < 100) anio += 2000;

      if (p2 > 12 && p1 <= 12) {
        return fechaCalendarioLocal(new Date(anio, p1 - 1, p2));
      }
      if (p1 > 12 && p2 <= 12) {
        return fechaCalendarioLocal(new Date(anio, p2 - 1, p1));
      }
      if (permitirMdY && p1 <= 12 && p2 <= 12) {
        return fechaCalendarioLocal(new Date(anio, p1 - 1, p2));
      }
      return fechaCalendarioLocal(new Date(anio, p2 - 1, p1));
    }
    return null;
  }

  function obtenerFechaCorte() {
    const parsed = fechaCorteInput ? parsearFechaFlexible(fechaCorteInput.value, false) : null;
    return fechaCalendarioLocal(parsed || new Date());
  }

  function calcularVentanaDiasTexto(fechaRefDt, fechaProgDt, claroItem) {
    if (claroItem && claroItem.dias_excel !== "" && !isNaN(Number(claroItem.dias_excel))) {
      const d = Math.max(0, Math.round(Number(claroItem.dias_excel)));
      return `0+${d}`;
    }
    const baseRef = fechaCalendarioLocal(fechaRefDt || new Date());
    const target = fechaCalendarioLocal(fechaProgDt || claroItem?.fec_reg_dt || baseRef);
    if (!baseRef || !target) return "0+0";
    const diffDias = Math.max(0, Math.round((baseRef.getTime() - target.getTime()) / 86400000));
    return `0+${diffDias}`;
  }

  function extraerFechaEnTexto(texto) {
    if (!texto) return null;
    const matches = String(texto).match(/\b(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})\b/g) || [];
    for (const raw of matches) {
      const dt = parsearFechaFlexible(raw, false);
      if (dt) return dt;
    }
    return null;
  }

  function extraerNumeroSolicitud(ot) {
    const limpio = String(ot || "").trim().toUpperCase();
    const matchNums = limpio.match(/\d{5,}/);
    if (matchNums) return matchNums[0];
    return limpio.replace(/^GAIASV/i, "").trim();
  }

  function detectarCodigoNoOcupado(texto) {
    const upper = String(texto || "").toUpperCase();
    return CODIGOS_NO_OCUPADOS.filter((code) => new RegExp(`\\b${code}\\b`, "i").test(upper));
  }

  function esEstadoCerradoEta(estadoRaw) {
    return /\b(completad[oa]|finalizad[oa]|cerrad[oa]|ejecutad[oa]|completed|closed|done|finished)\b/i.test(
      String(estadoRaw || "")
    );
  }

  function esEstadoIniciadoEta(estadoRaw) {
    const limpio = String(estadoRaw || "").trim();
    if (/pendiente/i.test(limpio)) return false;
    return /\b(iniciad[oa]|en\s*ruta|en\s*sitio|en\s*proceso|started|enroute)\b/i.test(limpio);
  }

  function esEstadoSuspendidoEta(estadoRaw, razonSusp) {
    const estadoLimpio = String(estadoRaw || "").trim();
    if (/\b(suspendid[oa]|suspended|cancelad[oa]|no\s*completad[oa])\b/i.test(estadoLimpio)) {
      return true;
    }
    if (
      /pendiente|iniciad[oa]|en\s*ruta|en\s*sitio|en\s*proceso|completad[oa]|cerrad[oa]/i.test(
        estadoLimpio
      )
    ) {
      return false;
    }
    return String(razonSusp || "").trim() !== "";
  }

  function esMsvEnServicio(texto) {
    return /\b(MSV|PUESTA\s*EN\s*SERVICIO|EN\s*SERVICIO)\b/i.test(String(texto || ""));
  }

  function extraerDetallePosteriorAlMotivo(coment) {
    return String(coment || "").trim();
  }

  function detectarTiposSensiblesCierre(previaObj, actualObj) {
    const motPrev = previaObj ? String(previaObj.motivo_excel || "").toUpperCase() : "";
    const comentPrev = previaObj ? String(previaObj.coment_excel || "").toUpperCase() : "";
    const alertasPrev = previaObj && Array.isArray(previaObj.alertas) ? previaObj.alertas : [];
    const estadoPrev = previaObj ? String(previaObj.estado_operativo || "").toUpperCase() : "";

    const motAct = actualObj ? String(actualObj.motivo_excel || "").toUpperCase() : "";
    const comentAct = actualObj ? String(actualObj.coment_excel || "").toUpperCase() : "";
    const alertasAct = actualObj && Array.isArray(actualObj.alertas) ? actualObj.alertas : [];
    const estadoAct = actualObj ? String(actualObj.estado_operativo || "").toUpperCase() : "";

    const combinado = `${motPrev} ${comentPrev} ${alertasPrev.join(" ")} ${estadoPrev} ${motAct} ${comentAct} ${alertasAct.join(" ")} ${estadoAct}`;
    const tipos = [];

    if (/0\s*\+\s*2|0\+2/.test(combinado)) tipos.push("0+2");
    if (/CITA[_\s]*VENCIDA|VENCID[AO]/.test(combinado)) tipos.push("CITA VENCIDA");
    if (/\b(CORCO|CORTO)\b/.test(combinado)) tipos.push("CORCO");
    if (/\bLISTO\b/.test(combinado)) tipos.push("LISTO");

    return tipos;
  }

  function registrarCierreSensible(previaObj, actualObj, tiposDetectados) {
    if (!tiposDetectados.length) return;
    const sol = actualObj.numero_solicitud;
    const idxExistente = cierresSensiblesDetectados.findIndex((x) => x.numero_solicitud === sol);
    const registro = {
      numero_solicitud: sol,
      orden_trabajo: actualObj.orden_trabajo,
      cuadrilla_cdp: actualObj.cuadrilla_cdp,
      tipos: tiposDetectados,
      motivo_excel: actualObj.motivo_excel || (previaObj ? previaObj.motivo_excel : "") || "",
      coment_excel: actualObj.coment_excel || (previaObj ? previaObj.coment_excel : "") || "",
      detectado_en: new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })
    };

    if (idxExistente >= 0) {
      cierresSensiblesDetectados[idxExistente] = registro;
    } else {
      cierresSensiblesDetectados.unshift(registro);
    }
    avisoCierreSensibleOculto = false;
  }

  function extraerOrdenesDesdeEta(filasEta) {
    const contadorPorTecnico = new Map();
    const ordenesEta = [];
    const vistos = new Set();

    for (const f of filasEta || []) {
      const tipoActividad = obtenerValorColumna(f, ["Tipo Actividad", "Tipo de actividad"]);
      if (/tiempo de almuerzo|tiempo\s*almuerzo/i.test(tipoActividad)) continue;

      let otRaw = obtenerValorColumna(f, [
        "Orden de Trabajo",
        "orden_trabajo",
        "Numero de Orden Principal",
        "ID",
        "N_SOL",
        "Solicitud",
        "Nro Solicitud"
      ]);
      otRaw = otRaw.replace(/^["']+|["']+$/g, "").trim();

      const idTec = obtenerValorColumna(f, ["Identificador Tecnico", "Identificador Técnico", "COD_TEC"]);
      const tecRaw = obtenerValorColumna(f, ["Tecnico", "Técnico", "Recurso"]);
      const tecnico = (
        (esTecnicoUnidadValida(idTec) ? idTec : "") ||
        (esTecnicoUnidadValida(tecRaw) ? tecRaw : "") ||
        idTec ||
        tecRaw ||
        "SIN_ASIGNAR"
      )
        .toUpperCase()
        .replace(/\s+/g, "");

      if (!otRaw || /^(NAN|NULL|ORDEN DE TRABAJO)$/i.test(otRaw)) {
        if (!esTecnicoUnidadValida(tecnico)) continue;
        continue;
      }

      const numSolBase = extraerNumeroSolicitud(otRaw) || otRaw.toUpperCase();
      const claveUnica = `${tecnico}__${numSolBase}`;
      if (vistos.has(claveUnica)) continue;
      vistos.add(claveUnica);

      const posRaw = obtenerValorColumna(f, [
        "Posicion en la Ruta",
        "Posicion",
        "Posición",
        "Orden Ruta",
        "Secuencia"
      ]);
      const posNum =
        posRaw && !isNaN(parseInt(posRaw, 10)) && parseInt(posRaw, 10) > 0
          ? parseInt(posRaw, 10)
          : null;
      const siguientePos = (contadorPorTecnico.get(tecnico) || 0) + 1;
      contadorPorTecnico.set(tecnico, siguientePos);
      const posicionRuta = posNum || siguientePos;

      const estadoEtaRaw =
        obtenerValorColumna(f, ["Estado", "Estado Actividad", "Status"]) || "En Carga ETA";
      const fechaEtaRaw = obtenerValorColumna(f, ["Fecha", "Fecha Ruta", "Date"]);
      const fechaEtaDt = parsearFechaFlexible(fechaEtaRaw, true);
      const fechaProgRaw = obtenerValorColumna(f, ["Fecha Programación", "Fecha Programacion"]);
      const fechaProgDt = parsearFechaFlexible(fechaProgRaw, false);
      const cliente = obtenerValorColumna(f, ["Cliente", "Nombre", "CLIENTE"]) || "SIN NOMBRE";
      const direccion = obtenerValorColumna(f, [
        "Dirección Instalación",
        "Dirección",
        "Direccion",
        "DISTRI",
        "DEP"
      ]);
      const inicioHora = obtenerValorColumna(f, ["Inicio", "Hora Inicio"]);
      const finHora = obtenerValorColumna(f, ["Finalización", "Finalizacion", "Hora Fin"]);
      const razonSusp = obtenerValorColumna(f, [
        "Razón de Suspension",
        "Razon de Suspension",
        "Motivo de Suspensión",
        "Motivo Suspension",
        "Motivo de Suspension",
        "Notas",
        "Observaciones"
      ]);

      ordenesEta.push({
        orden_trabajo: otRaw.toUpperCase(),
        numero_solicitud: numSolBase,
        tecnico_eta: tecnico,
        posicion_ruta: posicionRuta,
        estado_eta_raw: estadoEtaRaw,
        fecha_eta_dt: fechaEtaDt,
        fecha_prog_eta_dt: fechaProgDt,
        cliente_eta: cliente,
        ubicacion_eta: direccion,
        inicio_hora: inicioHora || null,
        fin_hora: finHora || null,
        razon_suspension: razonSusp
      });
    }

    return ordenesEta;
  }

  function leerFilasExcelClaro(workbook) {
    if (!workbook || !Array.isArray(workbook.SheetNames)) return [];
    for (const nombreHoja of workbook.SheetNames) {
      const hoja = workbook.Sheets[nombreHoja];
      const filas = window.XLSX.utils.sheet_to_json(hoja, { defval: "" });
      if (!filas.length) continue;
      const keys = Object.keys(filas[0]).map((k) => normalizarClave(k));
      if (keys.includes("n_sol") || keys.includes("fec_cita") || keys.includes("mot")) {
        return filas;
      }
    }
    const primera = workbook.SheetNames[0];
    return primera ? window.XLSX.utils.sheet_to_json(workbook.Sheets[primera], { defval: "" }) : [];
  }

  function indexarExcelBolsa(filasExcel) {
    mapaExcelPorSol = new Map();
    solicitudesExcluidasSet = new Set();
    let filasExcluidasCount = 0;

    for (const r of filasExcel || []) {
      const nSolRaw = obtenerValorColumna(r, ["N_SOL"]);
      const solKey = extraerNumeroSolicitud(nSolRaw);
      if (!solKey) continue;

      const mot = obtenerValorColumna(r, ["MOT", "MOTIVO"]).toUpperCase();
      const coment = obtenerValorColumna(r, ["COMENT", "COMENTARIO"]);
      const respMot = obtenerValorColumna(r, ["RESPONSABLE_MOTIVO"]).toUpperCase();
      const acc = obtenerValorColumna(r, ["ACC"]);
      const codsExcluidos = detectarCodigoNoOcupado(`${mot} ${acc}`);

      if (CODIGOS_NO_OCUPADOS.includes(mot) || codsExcluidos.length > 0 || respMot === "INGENIERIA") {
        solicitudesExcluidasSet.add(solKey);
        filasExcluidasCount++;
        continue;
      }

      const fecCitaRaw = obtenerValorColumna(r, ["FEC_CITA"]);
      const fecRegRaw = obtenerValorColumna(r, ["FEC_REG"]);
      const fecCitaColDt = parsearFechaFlexible(fecCitaRaw, false);
      const fechaEnComentDt = extraerFechaEnTexto(coment);
      const fecRegDt = parsearFechaFlexible(fecRegRaw, false);

      const fecCitaDt = fechaCalendarioLocal(fechaEnComentDt || fecCitaColDt);
      const fecCitaISO = formatearFechaISO(fecCitaDt);
      const fecCitaTexto = fecCitaDt ? formatearFechaCorta(fecCitaDt) : fecCitaRaw;

      const diasRaw = obtenerValorColumna(r, ["DIAS"]);
      const diasNum =
        diasRaw && !isNaN(parseFloat(diasRaw)) ? Number(parseFloat(diasRaw).toFixed(1)) : "";
      const op = obtenerValorColumna(r, ["OP", "O"]).toUpperCase();
      const codTec = obtenerValorColumna(r, ["COD_TEC", "TEC", "CUADRILLA"]).toUpperCase();
      const tecnicoNombre = obtenerValorColumna(r, ["TECNICO"]);
      const cliente = obtenerValorColumna(r, ["CLIENTE"]);
      const ncli = obtenerValorColumna(r, ["NCLI"]);
      const nd = obtenerValorColumna(r, ["ND"]);
      const distri = obtenerValorColumna(r, ["DISTRI", "CIUDAD"]);
      const depto = obtenerValorColumna(r, ["DEP"]);
      const barrio = obtenerValorColumna(r, ["BARRIO"]);
      const calle = obtenerValorColumna(r, ["CALLE"]);
      const numCasa = obtenerValorColumna(r, ["NO", "NUM"]);
      const producto = obtenerValorColumna(r, ["PRODUCTO"]);
      const detallePostMot = extraerDetallePosteriorAlMotivo(coment);

      if (!mapaExcelPorSol.has(solKey)) {
        mapaExcelPorSol.set(solKey, {
          n_sol: solKey,
          motivo_excel: mot,
          coment_excel: coment,
          detalle_post_mot: detallePostMot,
          dias_excel: diasNum,
          fec_reg_dt: fechaCalendarioLocal(fecRegDt),
          producto_acc: acc || producto,
          op,
          cod_tec: codTec,
          tecnico_nombre: tecnicoNombre,
          cliente,
          ncli,
          nd,
          distrito: distri,
          departamento: depto,
          barrio,
          calle,
          num_casa: numCasa,
          fecha_cita_iso: fecCitaISO,
          fecha_cita_texto: fecCitaTexto,
          fecha_cita_dt: fecCitaDt
        });
      }
    }

    if (estadoCruceExcel) {
      if (mapaExcelPorSol.size > 0 || filasExcluidasCount > 0) {
        estadoCruceExcel.textContent = `Claro: ${mapaExcelPorSol.size} (${filasExcluidasCount} excl.)`;
        estadoCruceExcel.className =
          "px-2 py-0.5 text-[11px] font-semibold bg-indigo-900/90 text-indigo-200 border border-indigo-700 rounded";
      } else {
        estadoCruceExcel.textContent = "Excel Bolsa: Sin cargar";
        estadoCruceExcel.className =
          "px-2 py-0.5 text-[11px] font-semibold bg-slate-800 text-slate-300 border border-slate-700 rounded";
      }
    }

    if (avisoExcluidos) {
      if (solicitudesExcluidasSet.size > 0) {
        avisoExcluidos.textContent = `Excluidas en bolsa: ${solicitudesExcluidasSet.size} sol.`;
        avisoExcluidos.classList.remove("hidden");
      } else {
        avisoExcluidos.classList.add("hidden");
      }
    }
  }

  function definirTipoSolicitud(etaItem, claroItem, fechaCorteRef) {
    const estaCargadaEta = Boolean(etaItem);
    const estadoEtaRaw = etaItem ? String(etaItem.estado_eta_raw || "").trim() : "";
    const razonSusp = etaItem ? String(etaItem.razon_suspension || "").trim() : "";
    const cerradaEnEta = estaCargadaEta && esEstadoCerradoEta(estadoEtaRaw);
    const suspendidaEnEta =
      estaCargadaEta && !cerradaEnEta && esEstadoSuspendidoEta(estadoEtaRaw, razonSusp);
    const iniciadaEnEta =
      estaCargadaEta && !cerradaEnEta && !suspendidaEnEta && esEstadoIniciadoEta(estadoEtaRaw);

    const estadoCargaLabel = cerradaEnEta
      ? "CERRADA EN ETA"
      : suspendidaEnEta
      ? "SUSPENDIDA EN ETA"
      : iniciadaEnEta
      ? "INICIADA EN ETA"
      : estaCargadaEta
      ? "PENDIENTE EN ETA"
      : "NO CARGADA";

    const mot = claroItem ? String(claroItem.motivo_excel || "").trim().toUpperCase() : "";
    const coment = claroItem ? String(claroItem.coment_excel || "").trim() : "";
    const texto = `${mot} ${coment} ${estadoEtaRaw} ${razonSusp}`.toUpperCase();
    const esMsv = !cerradaEnEta && esMsvEnServicio(texto);
    const fechaCitaDt = claroItem
      ? fechaCalendarioLocal(claroItem.fecha_cita_dt)
      : etaItem
      ? fechaCalendarioLocal(etaItem.fecha_prog_eta_dt || etaItem.fecha_eta_dt)
      : null;

    const ventanaTexto = calcularVentanaDiasTexto(
      fechaCorteRef,
      fechaCitaDt || (etaItem && etaItem.fecha_eta_dt),
      claroItem
    );

    if (suspendidaEnEta) {
      const causaSuspension = razonSusp || coment || mot || "Suspendida en ETA";
      return {
        tipoPrincipal: "SUSPENDIDA",
        alertaClave: "SUSPENDIDA",
        diloTexto: `SUSPENDIDA · ${causaSuspension}`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: true,
        cerradaEnEta: false,
        suspendidaEnEta: true,
        iniciadaEnEta: false,
        ventanaTexto,
        esMsv
      };
    }

    if (cerradaEnEta) {
      return {
        tipoPrincipal: "CERRADA_ETA",
        alertaClave: "CERRADA_ETA",
        diloTexto: `COMPLETADA EN ETA (${estadoEtaRaw})`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: false,
        cerradaEnEta: true,
        suspendidaEnEta: false,
        iniciadaEnEta: false,
        ventanaTexto,
        esMsv: false
      };
    }

    if (/\b(POMPX|PONPX)\b/.test(texto)) {
      const extra = coment ? ` · ${coment}` : "";
      return {
        tipoPrincipal: "POMPX",
        alertaClave: "POMPX",
        diloTexto: `POMPX (MÁX. VIERNES) · ${estadoCargaLabel}${extra}`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: true,
        cerradaEnEta: false,
        suspendidaEnEta: false,
        iniciadaEnEta,
        ventanaTexto,
        esMsv
      };
    }

    if (/CORCO|CORTO/.test(texto)) {
      const extra = coment ? ` · ${coment}` : "";
      return {
        tipoPrincipal: "CORCO",
        alertaClave: "CORCO",
        diloTexto: `${estadoCargaLabel} · CORCO${extra}`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: true,
        cerradaEnEta: false,
        suspendidaEnEta: false,
        iniciadaEnEta,
        ventanaTexto,
        esMsv
      };
    }

    if (/LGTNR/.test(texto)) {
      const extra = coment ? ` · ${coment}` : "";
      return {
        tipoPrincipal: "LGTNR",
        alertaClave: "LGTNR",
        diloTexto: `${estadoCargaLabel} · LGTNR${extra}`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: true,
        cerradaEnEta: false,
        suspendidaEnEta: false,
        iniciadaEnEta,
        ventanaTexto,
        esMsv
      };
    }

    const esMotivoCita = /\b(CITA|RECITA|CIPRO)\b/.test(mot);
    if (esMotivoCita) {
      const partesCita = [estadoCargaLabel, mot];
      if (coment) partesCita.push(coment);

      return {
        tipoPrincipal: "CITA_PROGRAMADA",
        alertaClave: "CITA_PROGRAMADA",
        diloTexto: partesCita.join(" · "),
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: false,
        cerradaEnEta: false,
        suspendidaEnEta: false,
        iniciadaEnEta,
        ventanaTexto,
        esMsv
      };
    }

    if (mot) {
      const extraDet = coment ? ` · ${coment}` : "";
      return {
        tipoPrincipal: mot,
        alertaClave: mot,
        diloTexto: `${estadoCargaLabel} · ${mot}${extraDet}`,
        fechaCitaDt,
        diasAtraso: 0,
        esCritica: /LISTO/i.test(mot),
        cerradaEnEta: false,
        suspendidaEnEta: false,
        iniciadaEnEta,
        ventanaTexto,
        esMsv
      };
    }

    const sinDatosClaro = !mot && !coment;
    const diloBase =
      iniciadaEnEta && sinDatosClaro
        ? `${estadoCargaLabel} · ${ventanaTexto}`
        : `${estadoCargaLabel}${coment ? ` · ${coment}` : ""}`;

    return {
      tipoPrincipal: estaCargadaEta ? "EN_RUTA" : "BOLSA",
      alertaClave: estaCargadaEta ? "EN_RUTA_INICIADA" : "BOLSA",
      diloTexto: diloBase,
      fechaCitaDt,
      diasAtraso: 0,
      esCritica: false,
      cerradaEnEta: false,
      suspendidaEnEta: false,
      iniciadaEnEta,
      ventanaTexto,
      esMsv
    };
  }

  function combinarOrdenEtaConClaro(etaItem, claroItem, fechaCorte, indice) {
    const nSol = etaItem ? etaItem.numero_solicitud : claroItem.n_sol;
    const ot = etaItem ? etaItem.orden_trabajo : nSol;
    const cuadrilla =
      (etaItem && esTecnicoUnidadValida(etaItem.tecnico_eta) ? etaItem.tecnico_eta : "") ||
      (claroItem && esTecnicoUnidadValida(claroItem.cod_tec) ? claroItem.cod_tec : "") ||
      (etaItem && etaItem.tecnico_eta !== "SIN_ASIGNAR" ? etaItem.tecnico_eta : "") ||
      (claroItem && claroItem.cod_tec) ||
      "SIN_ASIGNAR";

    const tieneTecnicoCdp = esTecnicoUnidadValida(cuadrilla);
    const posicionRuta = etaItem ? etaItem.posicion_ruta : null;
    const estadoEtaRaw = etaItem ? etaItem.estado_eta_raw : "No cargada en ETA";
    const def = definirTipoSolicitud(etaItem, claroItem, fechaCorte);

    const estadoRuta = !etaItem
      ? "BOLSA CLARO"
      : def.cerradaEnEta
      ? `CERRADA (${estadoEtaRaw})`
      : def.suspendidaEnEta
      ? `SUSPENDIDA (${estadoEtaRaw})`
      : def.iniciadaEnEta
      ? `INICIADA (${estadoEtaRaw})`
      : `PENDIENTE (${estadoEtaRaw})`;

    const mot = claroItem ? claroItem.motivo_excel : "";
    const coment = claroItem ? claroItem.coment_excel : "";
    const detallePostMot = claroItem ? claroItem.detalle_post_mot : "";
    const razonSusp = etaItem ? etaItem.razon_suspension : "";

    const fechaCitaDt = def.fechaCitaDt;
    const fechaProgStr = fechaCitaDt
      ? formatearFechaCorta(fechaCitaDt)
      : claroItem && claroItem.fecha_cita_texto
      ? claroItem.fecha_cita_texto
      : "-";

    const alertas = [];
    if (etaItem && !def.cerradaEnEta) alertas.push("EN_RUTA_INICIADA");
    if (def.alertaClave && !alertas.includes(def.alertaClave)) {
      alertas.push(def.alertaClave);
    }

    const cliente =
      (claroItem && claroItem.cliente) ||
      (etaItem && etaItem.cliente_eta) ||
      "SIN NOMBRE";

    const ubicacion =
      (claroItem && [claroItem.departamento, claroItem.distrito].filter(Boolean).join(" · ")) ||
      (etaItem && etaItem.ubicacion_eta) ||
      "";

    const etiquetaMotivo = claroItem
      ? mot
        ? `MOT: ${mot}`
        : `Sin MOT en Claro · ${def.ventanaTexto}`
      : `Sin solicitud en Claro · ${def.ventanaTexto}`;

    const memoClaroExacto = coment
      ? `${etiquetaMotivo} — ${coment}`
      : etiquetaMotivo;

    return {
      es_valida: true,
      orden_index: indice,
      orden_trabajo: ot,
      numero_solicitud: nSol,
      posicion_ruta: posicionRuta,
      cuadrilla_cdp: cuadrilla,
      tiene_tecnico_cdp: tieneTecnicoCdp,
      estado_eta_raw: estadoEtaRaw,
      estado_ruta: estadoRuta,
      estado_operativo: def.tipoPrincipal,
      clasificacion_cita: def.tipoPrincipal,
      cerrada_en_eta: def.cerradaEnEta,
      suspendida_en_eta: def.suspendidaEnEta,
      iniciada_en_eta: def.iniciadaEnEta,
      ventana_texto: def.ventanaTexto,
      es_msv: def.esMsv,
      razon_suspension: razonSusp,
      motivo_excel: mot,
      coment_excel: coment,
      detalle_post_mot: detallePostMot,
      dilo_label: def.diloTexto,
      dias_atraso: def.diasAtraso,
      dias_excel: claroItem ? claroItem.dias_excel : "",
      op_excel: claroItem ? claroItem.op : "",
      ncli_excel: claroItem ? claroItem.ncli : "",
      nd_excel: claroItem ? claroItem.nd : "",
      producto_acc: claroItem ? claroItem.producto_acc : "",
      depto_excel: claroItem ? claroItem.departamento : "",
      distrito_excel: claroItem ? claroItem.distrito : "",
      barrio_excel: claroItem ? claroItem.barrio : "",
      calle_excel: claroItem ? claroItem.calle : "",
      num_casa_excel: claroItem ? claroItem.num_casa : "",
      cliente,
      ubicacion,
      fecha_contrato: claroItem && claroItem.dias_excel !== "" ? `${claroItem.dias_excel}d` : null,
      fecha_programacion: fechaProgStr,
      fecha_prog_dt: fechaCitaDt,
      inicio_hora: etaItem ? etaItem.inicio_hora : null,
      fin_hora: etaItem ? etaItem.fin_hora : null,
      memo_resumen: memoClaroExacto,
      alertas,
      es_critica: def.esCritica
    };
  }

  function ejecutarMotorValidacionErrores(ordenesEta, ordenesVigentes) {
    const avisos = [];
    const sinCruceClaro = ordenesVigentes.filter(
      (o) => o.posicion_ruta !== null && !mapaExcelPorSol.has(o.numero_solicitud)
    );
    if (sinCruceClaro.length > 0 && mapaExcelPorSol.size > 0) {
      avisos.push(`${sinCruceClaro.length} sol. de ETA sin cruce en Claro`);
    }

    const suspendidasSinMotivo = ordenesVigentes.filter(
      (o) => o.suspendida_en_eta && !o.razon_suspension && !o.coment_excel
    );
    if (suspendidasSinMotivo.length > 0) {
      avisos.push(`${suspendidasSinMotivo.length} suspendidas sin causa detallada`);
    }

    const unidadesSinTecnico = ordenesEta.filter(
      (e) => !e.tecnico_eta || !esTecnicoUnidadValida(e.tecnico_eta)
    );
    if (unidadesSinTecnico.length > 0) {
      avisos.push(`${unidadesSinTecnico.length} filas ETA sin técnico CDP`);
    }

    return avisos;
  }

  function horaADecimal(strHora) {
    if (!strHora) return null;
    const m = String(strHora).trim().match(/^(\d{1,2}):(\d{2})/);
    if (!m) return null;
    const h = parseInt(m[1], 10) + parseInt(m[2], 10) / 60;
    return isNaN(h) ? null : h;
  }

  function obtenerHoraReferenciaDecimal() {
    if (horaSimuladaDecimal !== null && !isNaN(horaSimuladaDecimal)) {
      return horaSimuladaDecimal;
    }
    const ahora = new Date();
    return ahora.getHours() + ahora.getMinutes() / 60;
  }

  function construirMatrizSeguimiento(ordenesVigentes, bajasCorte) {
    const filas = [];

    for (const ord of ordenesVigentes) {
      const fecCitaISO = formatearFechaISO(ord.fecha_prog_dt);
      const gestionLabel = ord.cerrada_en_eta
        ? "CERRADA"
        : ord.suspendida_en_eta
        ? "SUSPENDIDA"
        : ord.posicion_ruta !== null
        ? ord.iniciada_en_eta || esEstadoIniciadoEta(ord.estado_eta_raw)
          ? "INICIADA"
          : "PENDIENTE"
        : "PENDIENTE";

      const ubicacionUnidad =
        ord.posicion_ruta !== null
          ? ord.cerrada_en_eta
            ? `Cerrada en Pos #${ord.posicion_ruta} (${ord.cuadrilla_cdp})`
            : `En Ruta Pos #${ord.posicion_ruta} (${ord.cuadrilla_cdp})`
          : `Bolsa Claro (${ord.cuadrilla_cdp})`;

      const comentMatriz =
        ord.coment_excel ||
        (gestionLabel === "INICIADA" && !ord.motivo_excel
          ? ord.ventana_texto || "0+0"
          : "");

      filas.push({
        N_SOL: ord.numero_solicitud,
        GESTION: gestionLabel,
        DILO: ord.dilo_label,
        TEC: ord.cuadrilla_cdp,
        POSICION_TECNICO: ubicacionUnidad,
        ESTADO_ETA: ord.estado_eta_raw,
        CLIENTE: ord.cliente || "",
        ACC: ord.producto_acc || "",
        FEC_CITA: fecCitaISO || ord.fecha_programacion || "",
        MOT: ord.motivo_excel || "",
        COMENTARIO_POST_MOTIVO: comentMatriz,
        COMENT: comentMatriz
      });
    }

    for (const baj of bajasCorte) {
      filas.push({
        N_SOL: baj.numero_solicitud,
        GESTION: "BAJA CORTE",
        DILO: "QUITADA EN NUEVO CORTE",
        TEC: baj.cuadrilla_cdp,
        POSICION_TECNICO: `Fuera de ruta (${baj.cuadrilla_cdp})`,
        ESTADO_ETA: "Fuera del corte",
        CLIENTE: baj.cliente || "",
        ACC: baj.producto_acc || "",
        FEC_CITA: formatearFechaISO(baj.fecha_prog_dt) || "",
        MOT: baj.motivo_excel || "",
        COMENTARIO_POST_MOTIVO: baj.coment_excel || "",
        COMENT: baj.motivo_baja || ""
      });
    }

    return filas;
  }

  function guardarEstadoLocal() {
    try {
      const payload = {
        usuario: usuarioActual,
        fechaCorte: fechaCorteInput ? fechaCorteInput.value : "",
        filtroActual,
        nombreArchivoCsv,
        nombreArchivoExcel,
        nombreArchivoVacantes,
        registrosVacantes,
        ordenesActivas,
        ordenesBajasCorte,
        matrizSeguimientoRows,
        cierresSensiblesDetectados,
        avisoCierreSensibleOculto,
        actualizadoEn: new Date().toISOString()
      };
      localStorage.setItem(claveStorageUsuario(usuarioActual), JSON.stringify(payload));
    } catch (_) {}
  }

  function renderizarAlertaCierresSensibles() {
    const banner = document.getElementById("bannerCierreSensible");
    const badgeComp = document.getElementById("badgeSensibleComp");
    const subComp = document.getElementById("subKpiCompletadas");

    const activosSensibles = cierresSensiblesDetectados.filter((x) => !avisoCierreSensibleOculto);

    if (badgeComp) {
      if (cierresSensiblesDetectados.length > 0) {
        badgeComp.textContent = `! ${cierresSensiblesDetectados.length}`;
        badgeComp.classList.remove("hidden");
        badgeComp.classList.add("alerta-cierre-intermitente");
      } else {
        badgeComp.classList.add("hidden");
        badgeComp.classList.remove("alerta-cierre-intermitente");
      }
    }

    if (subComp) {
      if (cierresSensiblesDetectados.length > 0) {
        const resTipos = Array.from(
          new Set(cierresSensiblesDetectados.flatMap((x) => x.tipos))
        ).join(", ");
        subComp.textContent = `Sensibles: ${resTipos}`;
      } else {
        subComp.textContent = "Cerradas ETA";
      }
    }

    if (!banner) return;
    if (!activosSensibles.length) {
      banner.classList.add("hidden");
      banner.innerHTML = "";
      return;
    }

    banner.classList.remove("hidden");
    const chips = activosSensibles
      .slice(0, 8)
      .map((item) => {
        const etqTipos = item.tipos.join(" + ");
        return `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-red-600 text-white font-mono text-[11px] font-extrabold">#${escaparHtml(
          item.numero_solicitud
        )} <span class="font-sans text-[10px] bg-red-800/80 px-1 rounded">${escaparHtml(
          etqTipos
        )}</span> <span class="font-sans text-[10px] opacity-90">${escaparHtml(
          item.cuadrilla_cdp
        )}</span></span>`;
      })
      .join(" ");

    const extraCount =
      activosSensibles.length > 8
        ? `<span class="text-[11px] font-bold text-red-800">+${activosSensibles.length - 8} más</span>`
        : "";

    banner.innerHTML = `
      <div class="flex flex-wrap items-center justify-between gap-2">
        <div class="flex flex-wrap items-center gap-1.5">
          <span class="px-1.5 py-0.5 rounded bg-red-700 text-white text-[10px] font-extrabold uppercase tracking-wide">ALERTA CIERRE SENSIBLE</span>
          <span class="text-xs font-extrabold">Se completaron en ETA solicitudes sensibles (0+2 / Cita Vencida / CORCO / LISTO):</span>
          ${chips}
          ${extraCount}
        </div>
        <div class="flex items-center gap-1.5">
          <button type="button" id="btnVerCompletadasSensibles" class="px-2 py-1 rounded bg-red-900 text-white text-[11px] font-bold hover:bg-red-800 transition">
            Ver en Completadas
          </button>
          <button type="button" id="btnDescartarAlertaSensible" class="px-2 py-1 rounded bg-white text-red-900 border border-red-300 text-[11px] font-bold hover:bg-red-100 transition">
            Entendido
          </button>
        </div>
      </div>
    `;

    const btnVer = document.getElementById("btnVerCompletadasSensibles");
    if (btnVer) {
      btnVer.addEventListener("click", () => {
        filtroActual = "CERRADA_ETA";
        guardarEstadoLocal();
        document.querySelectorAll(".kpi-card").forEach((b) => {
          b.classList.toggle("kpi-activa", b.getAttribute("data-filtro") === "CERRADA_ETA");
        });
        renderizarTabla();
        if (tbodyOrdenes) {
          tbodyOrdenes.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      });
    }

    const btnDesc = document.getElementById("btnDescartarAlertaSensible");
    if (btnDesc) {
      btnDesc.addEventListener("click", () => {
        avisoCierreSensibleOculto = true;
        guardarEstadoLocal();
        renderizarAlertaCierresSensibles();
      });
    }
  }

  function ejecutarRefresh(sincronizarNube = false, origenRefresh = "manual") {
    const fechaCorte = obtenerFechaCorte();
    const mapaPrevioPorSol = new Map(ordenesActivas.map((o) => [o.numero_solicitud, o]));

    const ordenesEta = extraerOrdenesDesdeEta(filasCsvEta);
    const mapaEtaPorSol = new Map(ordenesEta.map((o) => [o.numero_solicitud, o]));

    const nuevasActivas = [];
    let idx = 0;

    for (const etaItem of ordenesEta) {
      const claroItem = mapaExcelPorSol.get(etaItem.numero_solicitud) || null;
      const ev = combinarOrdenEtaConClaro(etaItem, claroItem, fechaCorte, idx++);

      const previa = mapaPrevioPorSol.get(ev.numero_solicitud);
      const tiposSensibles = detectarTiposSensiblesCierre(previa, ev);
      const esCierreSensible =
        ev.cerrada_en_eta &&
        tiposSensibles.length > 0 &&
        (!previa ||
          !previa.cerrada_en_eta ||
          origenRefresh === "csv_eta" ||
          origenRefresh === "excel_bolsa");

      if (esCierreSensible) {
        registrarCierreSensible(previa, ev, tiposSensibles);
      }

      const esNueva = mapaPrevioPorSol.size > 0 && !previa;
      const cambioPosicion =
        previa &&
        previa.posicion_ruta !== ev.posicion_ruta &&
        (previa.posicion_ruta !== null || ev.posicion_ruta !== null);
      const cambioEstado =
        previa &&
        (previa.estado_operativo !== ev.estado_operativo ||
          previa.cuadrilla_cdp !== ev.cuadrilla_cdp ||
          previa.motivo_excel !== ev.motivo_excel ||
          previa.fecha_programacion !== ev.fecha_programacion ||
          previa.cerrada_en_eta !== ev.cerrada_en_eta ||
          previa.iniciada_en_eta !== ev.iniciada_en_eta ||
          previa.suspendida_en_eta !== ev.suspendida_en_eta);

      nuevasActivas.push({
        ...ev,
        tipos_cierre_sensible: tiposSensibles,
        cierre_sensible_flag: Boolean(ev.cerrada_en_eta && tiposSensibles.length > 0),
        es_nueva_en_refresh: Boolean(esNueva),
        cambio_posicion: Boolean(cambioPosicion),
        cambio_estado: Boolean(cambioEstado)
      });
    }

    for (const [nSol, claroItem] of mapaExcelPorSol.entries()) {
      if (solicitudesExcluidasSet.has(nSol)) continue;
      if (mapaEtaPorSol.has(nSol)) continue;

      const ev = combinarOrdenEtaConClaro(null, claroItem, fechaCorte, idx++);
      const previa = mapaPrevioPorSol.get(ev.numero_solicitud);
      const esNueva = mapaPrevioPorSol.size > 0 && !previa;
      const cambioEstado =
        previa &&
        (previa.estado_operativo !== ev.estado_operativo ||
          previa.cuadrilla_cdp !== ev.cuadrilla_cdp ||
          previa.motivo_excel !== ev.motivo_excel ||
          previa.fecha_programacion !== ev.fecha_programacion);

      nuevasActivas.push({
        ...ev,
        tipos_cierre_sensible: [],
        cierre_sensible_flag: false,
        es_nueva_en_refresh: Boolean(esNueva),
        cambio_posicion: false,
        cambio_estado: Boolean(cambioEstado)
      });
    }

    const clavesVigentesSet = new Set(nuevasActivas.map((o) => o.numero_solicitud));
    const bajasDetectadas = [];
    if (clavesVigentesSet.size > 0 && mapaPrevioPorSol.size > 0) {
      for (const [solPrev, objPrev] of mapaPrevioPorSol.entries()) {
        if (!clavesVigentesSet.has(solPrev)) {
          bajasDetectadas.push({
            ...objPrev,
            estado_ruta: "FUERA DEL CORTE",
            estado_eta_raw: "Bajada en nueva carga",
            alertas: ["BAJADA_CORTE"],
            es_critica: true,
            motivo_baja: `Baja en refresh: ya no aparece en la carga actual. Antes: ${objPrev.estado_operativo} en ${objPrev.cuadrilla_cdp}.`
          });
        }
      }
    }

    ordenesActivas = nuevasActivas.sort(
      (a, b) => (b.es_critica ? 1 : 0) - (a.es_critica ? 1 : 0)
    );
    ordenesBajasCorte = bajasDetectadas;
    ordenesEvaluadas = [...ordenesActivas, ...ordenesBajasCorte];

    matrizSeguimientoRows = construirMatrizSeguimiento(ordenesActivas, ordenesBajasCorte);

    const nuevasCount = ordenesActivas.filter((o) => o.es_nueva_en_refresh).length;
    const reordenadasCount = ordenesActivas.filter((o) => o.cambio_posicion).length;
    const cambiosEstadoCount = ordenesActivas.filter((o) => o.cambio_estado).length;
    const cerradasCount = ordenesActivas.filter((o) => o.cerrada_en_eta).length;
    const avisosMotor = ejecutarMotorValidacionErrores(ordenesEta, ordenesActivas);

    if (
      panelRefreshLog &&
      detalleRefreshLog &&
      (origenRefresh === "csv_eta" ||
        origenRefresh === "excel_bolsa" ||
        bajasDetectadas.length > 0 ||
        avisosMotor.length > 0)
    ) {
      panelRefreshLog.classList.remove("hidden");
      const ejemplosBajas = bajasDetectadas
        .slice(0, 5)
        .map(
          (b) =>
            `<span class="font-mono font-bold text-rose-800">${escaparHtml(
              b.numero_solicitud
            )} (${escaparHtml(b.cuadrilla_cdp)})</span>`
        )
        .join(", ");

      const bloqueMotor = avisosMotor.length
        ? `<div class="text-amber-900 mt-0.5">• <strong>Motor de validación:</strong> ${escaparHtml(
            avisosMotor.join(" · ")
          )}</div>`
        : `<div class="text-emerald-800 mt-0.5">• <strong>Motor de validación:</strong> Sin inconsistencias críticas en carga.</div>`;

      detalleRefreshLog.innerHTML = `
        <div>• <strong>Vigentes:</strong> ${ordenesActivas.length} · <strong>Completadas ETA:</strong> ${cerradasCount} · <strong>Nuevas:</strong> ${nuevasCount} · <strong>Cambios posición:</strong> ${reordenadasCount} · <strong>Cambios estado:</strong> ${cambiosEstadoCount}</div>
        <div>• <strong>Carga ETA:</strong> ${ordenesEta.length} · <strong>Quitadas/Bajas del corte:</strong> ${bajasDetectadas.length}${
        ejemplosBajas ? ` (${ejemplosBajas})` : ""
      }</div>
        ${bloqueMotor}
      `;
    }

    guardarEstadoLocal();
    actualizarEtiquetasArchivosGuardados();
    mostrarVacantesParaFechaCorte(false);
    actualizarSelectorCdp();
    actualizarKPIs();
    renderizarAlertaCierresSensibles();
    renderizarSeguimientoRuta();
    renderizarTabla();
    aplicarMarcaPorUsuario();
    ocultarCuadroActualPuesto();

    if (sincronizarNube && supabaseClient && ordenesEvaluadas.length) {
      sincronizarSupabase(true);
    }

    return {
      totalEnCarga: ordenesEta.length,
      nuevasCount,
      bajasCount: bajasDetectadas.length,
      cerradasCount
    };
  }

  function actualizarSelectorCdp() {
    if (!filtroCdp) return;
    const previo = filtroCdp.value;
    const setCdps = new Set(
      ordenesEvaluadas
        .map((o) => o.cuadrilla_cdp)
        .filter((cdp) => esTecnicoUnidadValida(cdp))
    );
    const lista = Array.from(setCdps).sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true })
    );

    const totalCdp = ordenesEvaluadas.filter((o) => esTecnicoUnidadValida(o.cuadrilla_cdp)).length;
    filtroCdp.innerHTML = `<option value="TODOS">Todos los Técnicos CDP (${totalCdp})</option>`;
    for (const cdp of lista) {
      const count = ordenesEvaluadas.filter((o) => o.cuadrilla_cdp === cdp).length;
      const marcaTaller = UNIDADES_TALLER.includes(cdp) ? " [TALLER]" : "";
      const opt = document.createElement("option");
      opt.value = cdp;
      opt.textContent = `${cdp}${marcaTaller} (${count})`;
      filtroCdp.appendChild(opt);
    }
    if (lista.includes(previo)) filtroCdp.value = previo;
    else filtroCdp.value = "TODOS";
  }

  function actualizarKPIs() {
    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = val;
    };
    const cerradasTotal = ordenesActivas.filter((o) => o.cerrada_en_eta).length;

    setText("kpiTotal", ordenesActivas.length);
    setText(
      "kpiEnRutaIniciada",
      ordenesActivas.filter((o) => o.alertas.includes("EN_RUTA_INICIADA")).length
    );
    setText("kpiCeroDos", ordenesActivas.filter((o) => o.alertas.includes("0+2")).length);
    setText(
      "kpiVencidas",
      ordenesActivas.filter((o) => o.alertas.includes("CITA_VENCIDA")).length
    );
    setText("kpiCorco", ordenesActivas.filter((o) => o.alertas.includes("CORCO")).length);
    setText("kpiListo", ordenesActivas.filter((o) => o.alertas.includes("LISTO")).length);
    setText("kpiCerradasEta", cerradasTotal);
    setText("kpiBajas", ordenesBajasCorte.length);
  }

  function reportarCerradasAJefe() {
    const enRuta = ordenesActivas.filter(
      (o) => o.posicion_ruta !== null && esTecnicoUnidadValida(o.cuadrilla_cdp)
    );
    const cerradasEta = enRuta.filter((o) => o.cerrada_en_eta);
    const pendientesEta = enRuta.filter((o) => !o.cerrada_en_eta && !o.suspendida_en_eta);
    const suspendidasEta = enRuta.filter((o) => o.suspendida_en_eta);

    filtroActual = "CERRADA_ETA";
    guardarEstadoLocal();
    renderizarTabla();

    const textoReporte = `Reporte Jefatura: ${cerradasEta.length} completadas/cerradas en ETA de ${enRuta.length} en ruta (${pendientesEta.length} pendientes, ${suspendidasEta.length} suspendidas).`;
    if (mensajeImportacion) {
      mensajeImportacion.innerHTML = `<strong>${escaparHtml(textoReporte)}</strong>`;
    } else {
      alert(textoReporte);
    }
  }

  function renderizarSeguimientoRuta() {
    const cont = document.getElementById("timelineTecnicos");
    if (!cont) return;

    const horaRefDec = obtenerHoraReferenciaDecimal();
    const hh = String(Math.floor(horaRefDec)).padStart(2, "0");
    const mm = String(Math.round((horaRefDec - Math.floor(horaRefDec)) * 60) % 60).padStart(
      2,
      "0"
    );
    if (etiquetaHoraActiva) {
      etiquetaHoraActiva.textContent =
        horaSimuladaDecimal !== null ? `Hora Simulada: ${hh}:${mm}` : `Hora Real: ${hh}:${mm}`;
    }

    const ordenesCdp = ordenesActivas.filter((o) => esTecnicoUnidadValida(o.cuadrilla_cdp));

    if (!ordenesCdp.length) {
      cont.innerHTML = `<div class="text-xs text-slate-500 py-5 text-center border border-dashed border-slate-200 rounded-lg">Sube el CSV de ETA para visualizar la secuencia y el carrito de cada técnico CDP.</div>`;
      return;
    }

    const horaInicioDia = 6;
    const horaFinDia = 20;
    const rangoHoras = horaFinDia - horaInicioDia;

    const grupos = new Map();
    for (const o of ordenesCdp) {
      const clave = o.cuadrilla_cdp;
      if (!grupos.has(clave)) grupos.set(clave, []);
      grupos.get(clave).push(o);
    }

    const pctHoraActual = Math.max(
      0,
      Math.min(100, ((horaRefDec - horaInicioDia) / rangoHoras) * 100)
    );

    const filasHtml = Array.from(grupos.entries())
      .sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }))
      .map(([cdp, items]) => {
        const ordenados = [...items].sort(
          (a, b) => (a.posicion_ruta ?? 999) - (b.posicion_ruta ?? 999)
        );
        const total = ordenados.length;

        let cursorHora = 7.5;
        const bloquesCalculados = ordenados.map((ord) => {
          const hIni = horaADecimal(ord.inicio_hora) ?? cursorHora;
          const hFin = horaADecimal(ord.fin_hora) ?? Math.min(horaFinDia, hIni + 1.4);
          cursorHora = Math.min(horaFinDia - 1.2, hFin + 0.25);

          const estaCerrada = Boolean(ord.cerrada_en_eta);
          const estaSuspendida = Boolean(
            !estaCerrada &&
              (ord.suspendida_en_eta ||
                esEstadoSuspendidoEta(ord.estado_eta_raw, ord.razon_suspension))
          );
          const estaIniciada = Boolean(
            !estaCerrada &&
              !estaSuspendida &&
              (ord.iniciada_en_eta || esEstadoIniciadoEta(ord.estado_eta_raw))
          );
          const esCitaProg = Boolean(
            !estaCerrada &&
              !estaSuspendida &&
              !estaIniciada &&
              ord.estado_operativo === "CITA_PROGRAMADA"
          );
          return { ord, hIni, hFin, estaCerrada, estaSuspendida, estaIniciada, esCitaProg };
        });

        const cerradasCount = bloquesCalculados.filter((b) => b.estaCerrada).length;
        const iniciadasCount = bloquesCalculados.filter((b) => b.estaIniciada).length;
        const suspendidasCount = bloquesCalculados.filter((b) => b.estaSuspendida).length;
        const pctAvance = total > 0 ? Math.round((cerradasCount / total) * 100) : 0;

        const ordenIniciadaActiva = bloquesCalculados.find((b) => b.estaIniciada);
        const siguientePendiente =
          ordenIniciadaActiva ||
          bloquesCalculados.find((b) => !b.estaCerrada && !b.estaSuspendida) ||
          bloquesCalculados.find((b) => !b.estaCerrada);
        const ultimaCerrada = [...bloquesCalculados].reverse().find((b) => b.estaCerrada);

        let horaUnidad = horaRefDec;
        if (siguientePendiente) {
          horaUnidad = Math.max(horaRefDec, siguientePendiente.hIni);
        } else if (ultimaCerrada) {
          horaUnidad = Math.min(horaFinDia - 0.2, ultimaCerrada.hFin + 0.3);
        }

        const pctUnidad = Math.max(
          3,
          Math.min(96, ((horaUnidad - horaInicioDia) / rangoHoras) * 100)
        );

        const tieneAlertaCritica = bloquesCalculados.some(
          (b) =>
            !b.estaCerrada &&
            (b.ord.alertas.includes("CORCO") ||
              b.ord.alertas.includes("POMPX") ||
              b.estaSuspendida)
        );

        const bloquesOrdenes = bloquesCalculados
          .map(({ ord, hIni, hFin, estaCerrada, estaSuspendida, estaIniciada, esCitaProg }) => {
            const leftPct = Math.max(
              0,
              Math.min(94, ((hIni - horaInicioDia) / rangoHoras) * 100)
            );
            const widthPct = Math.max(
              7,
              Math.min(100 - leftPct, ((hFin - hIni) / rangoHoras) * 100)
            );

            let colorClase = "bg-sky-600 text-white border-sky-800";
            let prefijoEstado = "";
            if (estaCerrada) {
              colorClase = "bg-emerald-600 text-white border-emerald-800";
              prefijoEstado = "✓ ";
            } else if (estaSuspendida) {
              colorClase = "bg-rose-700 text-white border-rose-950";
              prefijoEstado = "■ SUSP ";
            } else if (estaIniciada) {
              colorClase = "bg-yellow-300 text-slate-950 border-yellow-600 ring-2 ring-yellow-200";
              prefijoEstado = "▶ INIC ";
            } else if (ord.alertas.includes("CORCO") || ord.alertas.includes("POMPX")) {
              colorClase = "bg-orange-600 text-white border-orange-800";
            } else if (esCitaProg) {
              colorClase = "bg-sky-600 text-white border-sky-800";
            } else if (ord.posicion_ruta !== null) {
              colorClase = "bg-indigo-600 text-white border-indigo-800";
            }

            const baseLabel = ord.posicion_ruta
              ? `#${ord.posicion_ruta} · ${ord.numero_solicitud}`
              : ord.numero_solicitud;
            const etiquetaPos = `${prefijoEstado}${baseLabel}`;
            const estadoRealTooltip = estaCerrada
              ? "COMPLETADA"
              : estaSuspendida
              ? "SUSPENDIDA"
              : estaIniciada
              ? "INICIADA"
              : "PENDIENTE";

            return `
              <div title="${escaparHtml(etiquetaPos)} · Estado ETA: ${escaparHtml(
              estadoRealTooltip
            )} (${escaparHtml(ord.estado_eta_raw)}) · ${escaparHtml(ord.dilo_label)}"
                style="left:${leftPct}%; width:${widthPct}%;"
                class="absolute top-1.5 bottom-1.5 px-1.5 rounded border text-[10px] font-bold truncate flex items-center ${colorClase}">
                ${escaparHtml(etiquetaPos)}
              </div>
            `;
          })
          .join("");

        const tallerTag = UNIDADES_TALLER.includes(cdp)
          ? `<span class="ml-1 px-1.5 py-0.5 rounded bg-orange-100 text-orange-800 text-[10px] font-extrabold">TALLER</span>`
          : "";

        const destinoActual = ordenIniciadaActiva
          ? ordenIniciadaActiva.ord.posicion_ruta
            ? `Iniciada #${ordenIniciadaActiva.ord.posicion_ruta}`
            : `Iniciada ${ordenIniciadaActiva.ord.numero_solicitud}`
          : siguientePendiente
          ? siguientePendiente.ord.posicion_ruta
            ? `Va a #${siguientePendiente.ord.posicion_ruta}`
            : `Va a ${siguientePendiente.ord.numero_solicitud}`
          : "Ruta cerrada";

        const extrasSecuencia = [
          iniciadasCount > 0 ? `${iniciadasCount} inic.` : "",
          suspendidasCount > 0 ? `${suspendidasCount} susp.` : ""
        ]
          .filter(Boolean)
          .join(" · ");

        const indicadorDerecha = tieneAlertaCritica
          ? `<span class="px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-300 text-[10px] font-extrabold whitespace-nowrap">⚠ ${cerradasCount}/${total}${
              suspendidasCount > 0 ? ` · ${suspendidasCount}S` : ""
            }</span>`
          : `<span class="text-[10px] font-bold text-slate-600 whitespace-nowrap">${cerradasCount}/${total} · ${escaparHtml(
              [destinoActual, extrasSecuencia].filter(Boolean).join(" · ")
            )}</span>`;

        return `
          <div class="grid grid-cols-12 gap-2 items-center border ${
            tieneAlertaCritica ? "border-red-200 bg-red-50/40" : "border-slate-100 bg-slate-50/80"
          } rounded-lg p-2">
            <div class="col-span-4 sm:col-span-3 pr-2">
              <div class="text-xs font-extrabold text-slate-900 truncate">${escaparHtml(
                cdp
              )}${tallerTag}</div>
              <div class="flex items-center justify-between gap-1 mt-1">
                <div class="flex-1 h-1.5 bg-slate-200 rounded-full overflow-hidden">
                  <div class="h-full ${
                    tieneAlertaCritica ? "bg-red-600" : "bg-emerald-600"
                  }" style="width:${pctAvance}%"></div>
                </div>
                ${indicadorDerecha}
              </div>
            </div>
            <div class="col-span-8 sm:col-span-9 relative h-8 bg-white border border-slate-200 rounded-md overflow-hidden">
              ${bloquesOrdenes}
              <div title="Hora de referencia" style="left:${pctHoraActual}%;" class="absolute top-0 bottom-0 w-0.5 bg-rose-600/70 z-10 pointer-events-none"></div>
              <div title="Unidad ${escaparHtml(cdp)} · Cerradas ${cerradasCount}/${total} · ${escaparHtml(
          [destinoActual, extrasSecuencia].filter(Boolean).join(" · ")
        )}"
                style="left:${pctUnidad}%;"
                class="carrito-unidad ${tieneAlertaCritica ? "carrito-alerta" : ""}">
                <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 28 20" fill="currentColor" class="w-5 h-3.5">
                  <rect x="2" y="2" width="17" height="1.8" rx="0.6" />
                  <rect x="4" y="3.8" width="1.5" height="2.2" />
                  <rect x="14" y="3.8" width="1.5" height="2.2" />
                  <path d="M2 6h14l3 3.5h5.5c.8 0 1.5.7 1.5 1.5v3.5h-2.2a2.5 2.5 0 01-4.6 0H9.8a2.5 2.5 0 01-4.6 0H2V6zm14.5 1.8v2.2h3.4l-1.9-2.2h-1.5z" />
                  <circle cx="7.5" cy="15.2" r="1.8" />
                  <circle cx="21.5" cy="15.2" r="1.8" />
                </svg>
              </div>
            </div>
          </div>
        `;
      })
      .join("");

    cont.innerHTML = filasHtml;
  }

  function renderizarEstadoRuta(orden) {
    if (orden.estado_ruta === "FUERA DEL CORTE") {
      return `<span class="badge-alerta bg-slate-700 text-white">FUERA DEL CORTE</span>`;
    }
    if (orden.cerrada_en_eta) {
      const tagSensible =
        Array.isArray(orden.tipos_cierre_sensible) && orden.tipos_cierre_sensible.length
          ? ` · ${orden.tipos_cierre_sensible.join("+")}`
          : "";
      const claseCierre =
        Array.isArray(orden.tipos_cierre_sensible) && orden.tipos_cierre_sensible.length
          ? "bg-red-600 text-white alerta-cierre-intermitente font-extrabold"
          : "bg-emerald-600 text-white";
      return `<span class="badge-alerta ${claseCierre}">✓ CERRADA${tagSensible}${
        orden.posicion_ruta ? ` · #${escaparHtml(orden.posicion_ruta)}` : ""
      }</span>`;
    }
    if (orden.suspendida_en_eta) {
      return `<span class="badge-alerta bg-rose-700 text-white">■ SUSPENDIDA${
        orden.posicion_ruta ? ` · #${escaparHtml(orden.posicion_ruta)}` : ""
      }</span>`;
    }
    if (orden.iniciada_en_eta) {
      return `<span class="badge-alerta bg-yellow-300 text-slate-950 border border-yellow-600 font-extrabold">▶ INICIADA${
        orden.posicion_ruta ? ` · #${escaparHtml(orden.posicion_ruta)}` : ""
      }</span>`;
    }
    if (orden.posicion_ruta !== null) {
      return `<span class="badge-alerta bg-indigo-600 text-white">POS #${escaparHtml(
        orden.posicion_ruta
      )}</span>`;
    }
    return `<span class="badge-alerta bg-indigo-50 text-indigo-900 border border-indigo-200">${escaparHtml(
      orden.estado_ruta
    )}</span>`;
  }

  function renderizarBadges(orden) {
    if (
      orden.cerrada_en_eta &&
      Array.isArray(orden.tipos_cierre_sensible) &&
      orden.tipos_cierre_sensible.length > 0
    ) {
      return `<span class="badge-alerta bg-red-100 text-red-950 border-2 border-red-500 font-extrabold alerta-cierre-intermitente">⚡ CERRÓ EN ${escaparHtml(
        orden.tipos_cierre_sensible.join(" / ")
      )} · #${escaparHtml(orden.numero_solicitud)}</span>`;
    }

    const estilos = {
      CERRADA_ETA: "bg-emerald-100 text-emerald-950 border border-emerald-400 font-bold",
      CITA_PROGRAMADA: "bg-sky-100 text-sky-900 border border-sky-300",
      CORCO: "bg-purple-100 text-purple-900 border border-purple-300",
      LISTO: "bg-emerald-100 text-emerald-900 border border-emerald-300",
      AUTOR: "bg-blue-100 text-blue-900 border border-blue-300",
      POMPX: "bg-red-100 text-red-950 border border-red-400 font-extrabold",
      LGTNR: "bg-fuchsia-100 text-fuchsia-900 border border-fuchsia-300",
      SUSPENDIDA: "bg-rose-100 text-rose-950 border border-rose-400 font-bold",
      BAJADA_CORTE: "bg-rose-100 text-rose-900 border border-rose-300"
    };

    const clave = orden.estado_operativo || "BOLSA";
    const clase = estilos[clave] || "bg-slate-100 text-slate-800 border border-slate-300";
    return `<span class="badge-alerta ${clase}">${escaparHtml(orden.dilo_label)}</span>`;
  }

  function renderizarTabla() {
    ajustarEncabezadoTablaPlataforma();
    if (!tbodyOrdenes) return;
    const q = buscadorInput ? buscadorInput.value.trim().toUpperCase() : "";
    const cdpSel = filtroCdp ? filtroCdp.value : "TODOS";

    const filtradas = ordenesEvaluadas.filter((o) => {
      if (filtroActual === "BAJADA_CORTE") {
        if (o.estado_ruta !== "FUERA DEL CORTE") return false;
      } else if (filtroActual === "TODAS") {
        if (o.estado_ruta === "FUERA DEL CORTE") return false;
      } else if (filtroActual === "SOLO_ALERTAS") {
        if (!o.es_critica || o.estado_ruta === "FUERA DEL CORTE") return false;
      } else if (filtroActual === "CERRADA_ETA") {
        if (o.estado_ruta === "FUERA DEL CORTE" || !o.cerrada_en_eta) return false;
      } else {
        if (o.estado_ruta === "FUERA DEL CORTE" || !o.alertas.includes(filtroActual)) return false;
      }

      if (cdpSel !== "TODOS" && o.cuadrilla_cdp !== cdpSel) return false;
      if (q) {
        const motivoBaja = o.motivo_baja || "";
        const bloque = `${o.orden_trabajo} ${o.cuadrilla_cdp} ${o.estado_ruta} ${o.estado_operativo} ${o.dilo_label} ${o.motivo_excel} ${o.coment_excel} ${o.memo_resumen} ${o.ventana_texto || ""} ${motivoBaja}`.toUpperCase();
        if (!bloque.includes(q)) return false;
      }
      return true;
    });

    if (filtroActual === "CERRADA_ETA") {
      filtradas.sort((a, b) => (b.cierre_sensible_flag ? 1 : 0) - (a.cierre_sensible_flag ? 1 : 0));
    }

    if (badgeFiltroActual) {
      badgeFiltroActual.textContent = `${filtroActual.replace(/_/g, " ")} (${filtradas.length})`;
    }

    if (!filtradas.length) {
      tbodyOrdenes.innerHTML = `<tr><td colspan="6" class="py-8 text-center text-slate-500">No hay registros que coincidan con el filtro seleccionado.</td></tr>`;
      return;
    }

    tbodyOrdenes.innerHTML = filtradas
      .map((o) => {
        const esBaja = o.estado_ruta === "FUERA DEL CORTE";
        const esSensibleCerrada = Boolean(o.cerrada_en_eta && o.cierre_sensible_flag);

        const fondoFila = esBaja
          ? "bg-slate-100/90 hover:bg-slate-200/70"
          : esSensibleCerrada
          ? "bg-red-50/90 hover:bg-red-100/70"
          : o.cerrada_en_eta
          ? "bg-emerald-50/40 hover:bg-emerald-50"
          : o.suspendida_en_eta || o.estado_operativo === "POMPX"
          ? "bg-red-50/50 hover:bg-red-50"
          : o.iniciada_en_eta
          ? "bg-yellow-50/60 hover:bg-yellow-50"
          : o.posicion_ruta !== null
          ? "bg-indigo-50/40 hover:bg-indigo-50/80"
          : "hover:bg-slate-50";

        const marcaTec = o.tiene_tecnico_cdp
          ? `<span class="block text-[10px] font-bold text-emerald-700">Técnico asignado</span>`
          : `<span class="block text-[10px] text-slate-400">Ruta / sin CDP</span>`;

        const tieneMotivo = Boolean(o.motivo_excel);
        const badgeMot = tieneMotivo
          ? `<span class="inline-block px-1.5 py-0.5 rounded bg-slate-900 text-white font-mono text-[10px] font-bold">MOT: ${escaparHtml(
              o.motivo_excel
            )}</span>`
          : o.iniciada_en_eta && !o.coment_excel
          ? `<span class="inline-block px-1.5 py-0.5 rounded bg-yellow-200 text-slate-950 border border-yellow-500 font-mono text-[10px] font-extrabold">${escaparHtml(
              o.ventana_texto || "0+0"
            )}</span>`
          : `<span class="inline-block px-1.5 py-0.5 rounded bg-slate-200 text-slate-700 text-[10px] font-semibold">Sin MOT</span>`;

        const comentarioExacto = esBaja
          ? o.motivo_baja
          : o.coment_excel ||
            (o.iniciada_en_eta && !tieneMotivo
              ? `Ventana ${o.ventana_texto || "0+0"}`
              : tieneMotivo
              ? ""
              : "Sin comentario en Claro");

        return `
          <tr class="${fondoFila} transition">
            <td class="py-2 px-3 font-mono font-bold text-slate-900 whitespace-nowrap">${escaparHtml(
              o.orden_trabajo
            )}</td>
            <td class="py-2 px-3 whitespace-nowrap">${renderizarEstadoRuta(o)}</td>
            <td class="py-2 px-3 min-w-[200px]">${renderizarBadges(o)}</td>
            <td class="py-2 px-3 font-bold text-slate-800 whitespace-nowrap">
              ${escaparHtml(o.cuadrilla_cdp)}
              ${marcaTec}
            </td>
            <td class="py-2 px-3 max-w-[380px]">
              <div class="mb-0.5">${badgeMot}</div>
              <div class="${
                esBaja ? "text-rose-900 font-medium" : "text-slate-800 font-mono text-[11.5px]"
              } break-words" title="${escaparHtml(comentarioExacto)}">${escaparHtml(
          comentarioExacto
        )}</div>
            </td>
            <td class="py-2 px-3 text-right whitespace-nowrap">
              <button type="button" onclick="encolarConsultaGaia('${escaparHtml(
                o.numero_solicitud
              )}', '${escaparHtml(o.cuadrilla_cdp)}')"
                class="px-2 py-1 text-[11px] font-bold rounded bg-slate-900 text-white hover:bg-blue-700 transition">
                Consultar GAIA
              </button>
            </td>
          </tr>
        `;
      })
      .join("");
  }

  async function verificarSupabase() {
    if (!estadoConexion) return;
    if (!supabaseClient) {
      estadoConexion.textContent = "Respaldo Local Activo";
      return;
    }
    try {
      const { error } = await supabaseClient
        .from("ordenes_operativas")
        .select("*")
        .limit(1);
      if (error) {
        estadoConexion.textContent = "Respaldo Local Activo";
        estadoConexion.className =
          "px-2.5 py-0.5 text-xs font-semibold bg-amber-900/80 text-amber-200 border border-amber-700 rounded";
        return;
      }
      estadoConexion.textContent = "Supabase Online · Tiempo Real";
      estadoConexion.className =
        "px-2.5 py-0.5 text-xs font-semibold bg-emerald-900/80 text-emerald-300 border border-emerald-700 rounded";
    } catch (_) {
      estadoConexion.textContent = "Respaldo Local Activo";
      estadoConexion.className =
        "px-2.5 py-0.5 text-xs font-semibold bg-amber-900/80 text-amber-200 border border-amber-700 rounded";
    }
  }

  async function cargarDesdeSupabase(silencioso = false) {
    if (!supabaseClient) {
      if (!silencioso) alert("Configura Supabase en config.js para leer desde la nube.");
      return;
    }
    if (!silencioso && mensajeImportacion) {
      mensajeImportacion.textContent = "Descargando última foto desde Supabase...";
    }
    try {
      const { data, error } = await supabaseClient
        .from("ordenes_operativas")
        .select("*")
        .limit(1000);

      if (error) throw error;
      if (!data || !data.length) {
        if (!silencioso && mensajeImportacion) {
          mensajeImportacion.textContent = "No hay órdenes en Supabase todavía.";
        }
        return;
      }

      filasCsvEta = data.map((row) => ({
        "Orden de Trabajo": row.orden_trabajo || row.numero_solicitud,
        "Identificador Tecnico": row.cuadrilla || "",
        Cliente: row.cliente || "",
        Estado: row.estado_eta || "En Carga ETA"
      }));
      ejecutarRefresh(false, "nube");

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Nube sincronizada: ${ordenesActivas.length} órdenes refrescadas.`;
      }
    } catch (err) {
      if (!silencioso && mensajeImportacion) {
        mensajeImportacion.textContent = "Aviso al leer nube: " + err.message;
      }
    }
  }

  async function sincronizarSupabase(silencioso = false) {
    if (!supabaseClient || !ordenesEvaluadas.length) {
      if (!silencioso) alert("Primero sube el CSV de ETA o el Excel de Claro.");
      return;
    }
    if (!silencioso && mensajeImportacion) {
      mensajeImportacion.textContent = "Sincronizando con Supabase...";
    }
    try {
      const lotes = ordenesEvaluadas.map((o) => ({
        numero_solicitud: o.numero_solicitud,
        orden_trabajo: o.orden_trabajo,
        cuadrilla: o.cuadrilla_cdp,
        estado_eta: `${o.estado_ruta} (${o.estado_operativo})`,
        cliente: o.cliente,
        observacion_eta: o.estado_ruta === "FUERA DEL CORTE" ? o.motivo_baja : o.memo_resumen,
        alertas: o.alertas.join(","),
        prioridad: o.es_critica ? "ALTA" : "NORMAL"
      }));

      const { error } = await supabaseClient
        .from("ordenes_operativas")
        .upsert(lotes, { onConflict: "orden_trabajo" });

      if (error) throw error;
      if (!silencioso && mensajeImportacion) {
        mensajeImportacion.textContent = `Datos guardados en Supabase: ${lotes.length} registros actualizados.`;
      }
    } catch (err) {
      if (!silencioso && mensajeImportacion) {
        mensajeImportacion.textContent = `Datos guardados en tu navegador. Aviso Supabase: ${err.message}`;
      }
    }
  }

  window.encolarConsultaGaia = async function (numeroSolicitud, cdp) {
    if (!supabaseClient) {
      alert(`Solicitud ${numeroSolicitud} lista.`);
      return;
    }
    try {
      const { error } = await supabaseClient.from("cola_consultas_gaia").insert([
        {
          numero_solicitud: numeroSolicitud,
          cuadrilla_cdp: cdp,
          estado_consulta: "PENDIENTE"
        }
      ]);
      if (error) throw error;
      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Solicitud ${numeroSolicitud} (${cdp}) encolada para consulta en GAIA.`;
      }
    } catch (err) {
      alert("Error al encolar en GAIA: " + err.message);
    }
  };

  function estiloCelda(fillHex, bold = false, colorHex = "0F172A", align = "left") {
    return {
      font: { name: "Calibri", sz: 10, bold, color: { rgb: colorHex } },
      fill: fillHex ? { patternType: "solid", fgColor: { rgb: fillHex } } : undefined,
      alignment: { horizontal: align, vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "CBD5E1" } },
        bottom: { style: "thin", color: { rgb: "CBD5E1" } },
        left: { style: "thin", color: { rgb: "CBD5E1" } },
        right: { style: "thin", color: { rgb: "CBD5E1" } }
      }
    };
  }

  function descargarExcelDepurado() {
    if (!matrizSeguimientoRows.length) {
      alert("Primero sube el CSV de ETA o el Excel de Claro para generar la matriz.");
      return;
    }
    if (!window.XLSX) {
      alert("No cargó la librería XLSX para generar el archivo Excel.");
      return;
    }

    const ahora = new Date();
    const corteStr = fechaCorteInput ? fechaCorteInput.value : formatearFechaISO(ahora);
    const fechaHoraCorte = `${corteStr} ${String(ahora.getHours()).padStart(2, "0")}:${String(
      ahora.getMinutes()
    ).padStart(2, "0")}`;

    const columnas = [
      "N_SOL",
      "GESTION",
      "DILO",
      "TEC",
      "POSICION_TECNICO",
      "ESTADO_ETA",
      "CLIENTE",
      "ACC",
      "FEC_CITA",
      "MOT",
      "COMENTARIO_POST_MOTIVO",
      "COMENT"
    ];

    const ws = {};
    ws["A1"] = {
      v: "SEGUIMIENTO OPERATIVO — ETA + BOLSA CLARO",
      t: "s",
      s: { font: { name: "Calibri", sz: 13, bold: true, color: { rgb: "0F172A" } } }
    };

    ws["A2"] = {
      v: `Corte: ${fechaHoraCorte} | Registros: ${matrizSeguimientoRows.length}`,
      t: "s",
      s: { font: { name: "Calibri", sz: 9, italic: true, color: { rgb: "475569" } } }
    };

    const filaHeader = 4;
    columnas.forEach((col, cIdx) => {
      const ref = XLSX.utils.encode_cell({ r: filaHeader - 1, c: cIdx });
      ws[ref] = {
        v: col,
        t: "s",
        s: {
          font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: "1E293B" } },
          alignment: { horizontal: "center", vertical: "center" }
        }
      };
    });

    matrizSeguimientoRows.forEach((rowObj, rIdx) => {
      const excelRow = filaHeader + rIdx;
      const gestionVal = String(rowObj.GESTION || "");
      const diloVal = String(rowObj.DILO || "");

      let gestionFill = null;
      let gestionText = "334155";
      if (gestionVal === "CERRADA") {
        gestionFill = "DCFCE7";
        gestionText = "166534";
      } else if (gestionVal === "SUSPENDIDA") {
        gestionFill = "FEE2E2";
        gestionText = "991B1B";
      } else if (gestionVal === "INICIADA") {
        gestionFill = "FEF9C3";
        gestionText = "0F172A";
      }

      let diloFill = "F8FAFC";
      let diloText = "0F172A";
      if (
        diloVal.includes("SUSPENDIDA") ||
        diloVal.includes("CORCO") ||
        diloVal.includes("POMPX") ||
        diloVal.includes("QUITADA")
      ) {
        diloFill = "FEE2E2";
        diloText = "991B1B";
      } else if (diloVal.includes("CITA") || diloVal.includes("CIPRO")) {
        diloFill = "E0F2FE";
        diloText = "0369A1";
      } else if (
        diloVal.includes("COMPLETADA") ||
        diloVal.includes("CERRADA") ||
        diloVal.includes("LISTO")
      ) {
        diloFill = "DCFCE7";
        diloText = "166534";
      }

      columnas.forEach((col, cIdx) => {
        const ref = XLSX.utils.encode_cell({ r: excelRow - 1, c: cIdx });
        const val = rowObj[col] ?? "";
        let st = estiloCelda(null, false, "0F172A", "left");

        if (col === "N_SOL") st = estiloCelda(gestionFill, true, "0F172A", "center");
        else if (col === "GESTION") st = estiloCelda(gestionFill, true, gestionText, "center");
        else if (col === "DILO") st = estiloCelda(diloFill, true, diloText, "left");
        else if (col === "TEC") st = estiloCelda(null, true, "0F172A", "center");

        ws[ref] = {
          v: val,
          t: typeof val === "number" ? "n" : "s",
          s: st
        };
      });
    });

    const ultimaFila = filaHeader + matrizSeguimientoRows.length - 1;
    const ultimaColLetra = XLSX.utils.encode_col(columnas.length - 1);
    ws["!ref"] = `A1:${ultimaColLetra}${ultimaFila}`;
    ws["!autofilter"] = { ref: `A${filaHeader}:${ultimaColLetra}${ultimaFila}` };
    ws["!cols"] = columnas.map((c) => ({
      wch: ["COMENT", "COMENTARIO_POST_MOTIVO", "DILO", "CLIENTE"].includes(c) ? 30 : 18
    }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Seguimiento");
    XLSX.writeFile(wb, `Seguimiento_Operativo_${corteStr}.xlsx`);
  }

  function descargarSeguimientoCsv() {
    if (!matrizSeguimientoRows.length) {
      alert("No hay registros cargados para exportar en CSV.");
      return;
    }
    const corteStr = fechaCorteInput ? fechaCorteInput.value : formatearFechaISO(new Date());
    const csv = window.Papa ? window.Papa.unparse(matrizSeguimientoRows) : "";
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Seguimiento_Operativo_${corteStr}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  }

  aplicarEstiloMinimalistaYControles();

  if (fechaCorteInput) {
    fechaCorteInput.addEventListener("change", () => {
      guardarEstadoLocal();
      mostrarVacantesParaFechaCorte(false);
    });
  }

  if (inputCsvEta) {
    inputCsvEta.addEventListener("change", (e) => {
      const archivo = e.target.files && e.target.files[0];
      if (!archivo) return;

      nombreArchivoCsv = archivo.name;
      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Actualizando ruta desde CSV ETA: ${archivo.name}...`;
      }

      const reader = new FileReader();
      reader.onload = (evt) => {
        try {
          if (!window.Papa) throw new Error("No cargó PapaParse.");
          const res = window.Papa.parse(String(evt.target.result || ""), {
            header: true,
            skipEmptyLines: "greedy",
            delimitersToGuess: [",", ";", "\t", "|"]
          });

          filasCsvEta = Array.isArray(res.data) ? res.data : [];
          if (!filasCsvEta.length) throw new Error("El archivo CSV está vacío o sin filas válidas.");

          const { totalEnCarga, cerradasCount } = ejecutarRefresh(false, "csv_eta");
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> actualizado como ETA: <strong>${totalEnCarga}</strong> en ruta (<strong>${cerradasCount}</strong> completadas, <strong>${
              ordenesActivas.length
            }</strong> activas).`;
          }
        } catch (err) {
          if (mensajeImportacion) {
            mensajeImportacion.textContent = `Error al procesar CSV: ${err.message}`;
          }
        }
      };
      reader.readAsText(archivo, "UTF-8");
    });
  }

  if (inputExcelBolsa) {
    inputExcelBolsa.addEventListener("change", (e) => {
      const archivo = e.target.files && e.target.files[0];
      if (!archivo) return;

      nombreArchivoExcel = archivo.name;
      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Actualizando bolsa de Claro: ${archivo.name}...`;
      }
      const reader = new FileReader();
      reader.onload = (evt) => {
        try {
          if (!window.XLSX) throw new Error("No cargó la librería XLSX.");
          const data = new Uint8Array(evt.target.result);
          const workbook = window.XLSX.read(data, { type: "array" });
          filasExcelBolsa = leerFilasExcelClaro(workbook);
          indexarExcelBolsa(filasExcelBolsa);
          const { nuevasCount, bajasCount } = ejecutarRefresh(false, "excel_bolsa");
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> actualizado sobre carga: <strong>${
              ordenesActivas.length
            }</strong> activas (${nuevasCount} nuevas, ${bajasCount} bajas), <strong>${
              solicitudesExcluidasSet.size
            }</strong> excluidas en bolsa.`;
          }
        } catch (err) {
          if (mensajeImportacion) {
            mensajeImportacion.textContent = "Error al leer archivo de Claro: " + err.message;
          }
        }
      };
      reader.readAsArrayBuffer(archivo);
    });
  }

  if (simuladorHoraInput) {
    simuladorHoraInput.addEventListener("change", (e) => {
      horaSimuladaDecimal = horaADecimal(e.target.value);
      renderizarSeguimientoRuta();
    });
  }

  if (btnHoraReal) {
    btnHoraReal.addEventListener("click", () => {
      horaSimuladaDecimal = null;
      if (simuladorHoraInput) simuladorHoraInput.value = "";
      renderizarSeguimientoRuta();
    });
  }

  const btnReevaluar = document.getElementById("btnReevaluar");
  if (btnReevaluar) {
    btnReevaluar.addEventListener("click", () => {
      indexarExcelBolsa(filasExcelBolsa);
      ejecutarRefresh(false, "manual");
      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Refresh ejecutado con fecha de corte ${
          fechaCorteInput ? fechaCorteInput.value : formatearFechaISO(new Date())
        }.`;
      }
    });
  }

  const btnResumenCerradas = document.getElementById("btnResumenCerradas");
  if (btnResumenCerradas) {
    btnResumenCerradas.addEventListener("click", reportarCerradasAJefe);
  }
  document.querySelectorAll('[data-accion="resumen-cerradas"]').forEach((btn) => {
    btn.addEventListener("click", reportarCerradasAJefe);
  });

  const btnCargarDesdeNube = document.getElementById("btnCargarDesdeNube");
  if (btnCargarDesdeNube) {
    btnCargarDesdeNube.addEventListener("click", () => cargarDesdeSupabase(false));
  }

  const btnSincronizarNube = document.getElementById("btnSincronizarNube");
  if (btnSincronizarNube) {
    btnSincronizarNube.addEventListener("click", () => sincronizarSupabase(false));
  }

  const btnDescargarExcelDepurado = document.getElementById("btnDescargarExcelDepurado");
  if (btnDescargarExcelDepurado) {
    btnDescargarExcelDepurado.addEventListener("click", descargarExcelDepurado);
  }

  const btnDescargarSeguimientoCsv = document.getElementById("btnDescargarSeguimientoCsv");
  if (btnDescargarSeguimientoCsv) {
    btnDescargarSeguimientoCsv.addEventListener("click", descargarSeguimientoCsv);
  }

  document.querySelectorAll(".kpi-card").forEach((btn) => {
    btn.addEventListener("click", () => {
      filtroActual = btn.getAttribute("data-filtro") || "TODAS";
      guardarEstadoLocal();
      document.querySelectorAll(".kpi-card").forEach((b) => b.classList.remove("kpi-activa"));
      btn.classList.add("kpi-activa");
      renderizarTabla();
    });
  });

  if (filtroCdp) filtroCdp.addEventListener("change", renderizarTabla);
  if (buscadorInput) buscadorInput.addEventListener("input", renderizarTabla);

  setInterval(() => {
    if (ordenesActivas.length && horaSimuladaDecimal === null) {
      renderizarSeguimientoRuta();
    }
  }, 60000);

  if (btnPerfilSegBo) {
    btnPerfilSegBo.addEventListener("click", () => establecerUsuarioActivo("SEG BO", true));
  }
  if (btnPerfilOviOne) {
    btnPerfilOviOne.addEventListener("click", () => {
      perfilPendienteClave = "OviOne";
      if (cajaPasswordOviOne) cajaPasswordOviOne.classList.remove("hidden");
      if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
      if (inputPasswordOviOne) {
        inputPasswordOviOne.value = "";
        inputPasswordOviOne.placeholder = "Contraseña OviOne";
        inputPasswordOviOne.focus();
      }
    });
  }
  if (btnEntrarOviOne) btnEntrarOviOne.addEventListener("click", validarAccesoConClave);
  if (inputPasswordOviOne) {
    inputPasswordOviOne.addEventListener("keydown", (e) => {
      if (e.key === "Enter") validarAccesoConClave();
    });
  }
  if (btnCambiarUsuario) {
    btnCambiarUsuario.addEventListener("click", () => {
      try {
        sessionStorage.removeItem(SESION_USUARIO_KEY);
      } catch (_) {}
      if (cajaPasswordOviOne) cajaPasswordOviOne.classList.add("hidden");
      if (pantallaAccesoUsuario) {
        pantallaAccesoUsuario.classList.remove("hidden");
        pantallaAccesoUsuario.style.display = "flex";
      }
    });
  }

  const usuarioGuardado = (() => {
    try {
      return sessionStorage.getItem(SESION_USUARIO_KEY) || "";
    } catch (_) {
      return "";
    }
  })();

  if (
    usuarioGuardado === "SEG BO" ||
    usuarioGuardado === "OviOne" ||
    usuarioGuardado === "165H"
  ) {
    establecerUsuarioActivo(usuarioGuardado, true);
  } else {
    cargarEstadoDeUsuario(usuarioActual);
  }

  verificarSupabase();
})();