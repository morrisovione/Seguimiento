(function () {
  const cfg = window.TORRE_CONFIG || {};
  const UNIDADES_TALLER = (cfg.UNIDADES_EN_TALLER || ["CDP63", "CDP52"]).map((u) =>
    String(u).toUpperCase()
  );
  const UMBRAL_HORAS_ALERTA = 2;

  const CODIGOS_NO_OCUPADOS = [
    "POI", "ABAUS", "FNAP", "FEQUI", "CLTAP", "ANULA", "CIFIN", "COMER",
    "PMUNC", "MECON", "FPOST", "CLIDU", "NQSER", "FTAP", "FIPTV", "IPTVH",
    "ATELI", "FIWAY", "FPOS1", "EXCED"
  ];
  const STORAGE_KEY = "torre_control_seguimiento_v16";

  let supabaseClient = null;
  if (window.supabase && cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY) {
    supabaseClient = window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY);
  }

  let filasCsvEta = [];
  let filasExcelBolsa = [];
  let mapaExcelPorSol = new Map();
  let solicitudesExcluidasSet = new Set();
  let ordenesActivas = [];
  let ordenesBajasCorte = [];
  let ordenesEvaluadas = [];
  let matrizSeguimientoRows = [];
  let filtroActual = "TODAS";
  let horaSimuladaDecimal = null;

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

  function formatearFechaISO(dt) {
    if (!dt || isNaN(dt.getTime())) return "";
    const y = dt.getFullYear();
    const m = String(dt.getMonth() + 1).padStart(2, "0");
    const d = String(dt.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function formatearFechaCorta(dt) {
    if (!dt || isNaN(dt.getTime())) return "";
    const d = String(dt.getDate()).padStart(2, "0");
    const m = String(dt.getMonth() + 1).padStart(2, "0");
    const y = dt.getFullYear();
    return `${d}/${m}/${y}`;
  }

  if (fechaCorteInput && !fechaCorteInput.value) {
    fechaCorteInput.value = formatearFechaISO(new Date());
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
      if (/^\d{4,6}(\.\d+)?$/.test(limpio)) {
        num = parseFloat(limpio);
      }
    }
    if (num === null || isNaN(num) || num < 20000 || num > 80000) return null;

    const diasEnteros = Math.floor(num);
    const utcMs = Date.UTC(1899, 11, 30) + diasEnteros * 86400000;
    const dUtc = new Date(utcMs);
    return isNaN(dUtc.getTime())
      ? null
      : new Date(dUtc.getUTCFullYear(), dUtc.getUTCMonth(), dUtc.getUTCDate());
  }

  function parsearFechaFlexible(valor) {
    if (valor === null || valor === undefined || valor === "") return null;

    const fechaSerial = serialExcelAFecha(valor);
    if (fechaSerial) return fechaSerial;

    const strVal = String(valor).trim();
    const limpio = strVal.split(/\s+/)[0];
    if (!limpio) return null;

    let m = limpio.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
    if (m) {
      const d = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
      return isNaN(d.getTime()) ? null : d;
    }

    m = limpio.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      const dia = parseInt(m[1], 10);
      const mes = parseInt(m[2], 10) - 1;
      let anio = parseInt(m[3], 10);
      if (anio < 100) anio += 2000;
      const d = new Date(anio, mes, dia);
      return isNaN(d.getTime()) ? null : d;
    }
    return null;
  }

  function obtenerFechaCorte() {
    const parsed = fechaCorteInput ? parsearFechaFlexible(fechaCorteInput.value) : null;
    if (parsed) return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
    const hoy = new Date();
    return new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate());
  }

  function calcularDiloDesdeFecha(fechaCitaDt, fechaCorte) {
    if (!fechaCitaDt || isNaN(fechaCitaDt.getTime())) return "SIN FEC_CITA";
    const diffDias = Math.round(
      (new Date(fechaCitaDt.getFullYear(), fechaCitaDt.getMonth(), fechaCitaDt.getDate()) -
        new Date(fechaCorte.getFullYear(), fechaCorte.getMonth(), fechaCorte.getDate())) /
        86400000
    );
    if (diffDias < 0) return `VENCIDA (${diffDias}d)`;
    if (diffDias === 0) return "0+0";
    if (diffDias === 1) return "0+1";
    if (diffDias === 2) return "0+2";
    return `+${diffDias}d`;
  }

  function extraerFechaEnTexto(texto) {
    if (!texto) return null;
    const matches = String(texto).match(/\b(\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4})\b/g) || [];
    for (const raw of matches) {
      const dt = parsearFechaFlexible(raw);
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

  function clasificarEstadoRuta(estadoRaw) {
    const st = String(estadoRaw || "").trim().toLowerCase();
    if (st.includes("en ruta") || st === "ruta") return "EN RUTA";
    if (st.includes("iniciado") || st.includes("complet") || st.includes("finaliz")) return "INICIADA";
    if (!st) return "SIN ETA";
    return "PENDIENTE";
  }

  function indexarExcelBolsa(filasExcel) {
    mapaExcelPorSol = new Map();
    solicitudesExcluidasSet = new Set();
    let filasExcluidasCount = 0;

    for (const r of filasExcel) {
      const nSolRaw = obtenerValorColumna(r, [
        "N_SOL",
        "Numero de Orden Principal",
        "Orden de Trabajo",
        "ID"
      ]);
      const solKey = extraerNumeroSolicitud(nSolRaw);
      if (!solKey) continue;

      const mot = obtenerValorColumna(r, ["MOT"]).toUpperCase();
      const coment = obtenerValorColumna(r, ["COMENT"]);
      const respMot = obtenerValorColumna(r, ["RESPONSABLE_MOTIVO"]).toUpperCase();
      const acc = obtenerValorColumna(r, ["ACC"]);
      const codsExcluidos = detectarCodigoNoOcupado(`${mot} ${acc}`);

      if (CODIGOS_NO_OCUPADOS.includes(mot) || codsExcluidos.length > 0 || respMot === "INGENIERIA") {
        solicitudesExcluidasSet.add(solKey);
        filasExcluidasCount++;
        continue;
      }

      const fecCitaRaw = obtenerValorColumna(r, ["FEC_CITA"]);
      const fecCitaSerialDt = parsearFechaFlexible(fecCitaRaw);
      const fechaEnComentDt = extraerFechaEnTexto(`${mot} ${coment}`);
      const fecCitaDt = fecCitaSerialDt || fechaEnComentDt;
      const fecCitaISO = formatearFechaISO(fecCitaDt);
      const fecCitaTexto = fecCitaDt ? formatearFechaCorta(fecCitaDt) : fecCitaRaw;

      const tieneMarcaCitaClaro = /\b(PRECITA|CIPRO|CITA|RECITA)\b/i.test(`${mot} ${coment}`);

      const diasRaw = obtenerValorColumna(r, ["DIAS"]);
      const diasNum =
        diasRaw && !isNaN(parseFloat(diasRaw)) ? Number(parseFloat(diasRaw).toFixed(1)) : "";
      const op = obtenerValorColumna(r, ["OP"]).toUpperCase();
      const codTec = obtenerValorColumna(r, ["COD_TEC"]).toUpperCase();
      const tecNombre = obtenerValorColumna(r, ["TECNICO"]);
      const cliente = obtenerValorColumna(r, ["CLIENTE", "Nombre"]);
      const distri = obtenerValorColumna(r, ["DISTRI"]);
      const depto = obtenerValorColumna(r, ["DEP", "Departamento"]);
      const producto = obtenerValorColumna(r, ["PRODUCTO"]);

      if (!mapaExcelPorSol.has(solKey)) {
        mapaExcelPorSol.set(solKey, {
          n_sol: solKey,
          motivo_excel: mot,
          coment_excel: coment,
          tiene_marca_cita_claro: tieneMarcaCitaClaro,
          dias_excel: diasNum,
          responsable_motivo: respMot,
          producto_acc: acc || producto,
          op,
          cod_tec: codTec,
          tecnico_nombre: tecNombre,
          cliente,
          distrito: distri,
          departamento: depto,
          fecha_cita_iso: fecCitaISO,
          fecha_cita_texto: fecCitaTexto,
          fecha_cita_dt: fecCitaDt
        });
      }
    }

    if (estadoCruceExcel) {
      if (mapaExcelPorSol.size > 0 || filasExcluidasCount > 0) {
        estadoCruceExcel.textContent = `Bolsa Claro: ${mapaExcelPorSol.size} sol. (${filasExcluidasCount} excluidas)`;
        estadoCruceExcel.className =
          "px-2.5 py-0.5 text-xs font-semibold bg-indigo-900/90 text-indigo-200 border border-indigo-700 rounded";
      } else {
        estadoCruceExcel.textContent = "Excel Bolsa: Sin cargar";
        estadoCruceExcel.className =
          "px-2.5 py-0.5 text-xs font-semibold bg-slate-800 text-slate-300 border border-slate-700 rounded";
      }
    }

    if (avisoExcluidos) {
      if (solicitudesExcluidasSet.size > 0) {
        avisoExcluidos.textContent = `Excluidas: ${solicitudesExcluidasSet.size} sol. por motivos no ocupados (POI, FNAP, MECON, etc.)`;
        avisoExcluidos.classList.remove("hidden");
      } else {
        avisoExcluidos.classList.add("hidden");
      }
    }
  }

  function construirMapaCargaEta(filasEta) {
    const mapa = new Map();
    for (const f of filasEta) {
      const tipoActividad = obtenerValorColumna(f, ["Tipo Actividad", "Tipo de actividad"]);
      if (/tiempo de almuerzo/i.test(tipoActividad)) continue;

      let otRaw = obtenerValorColumna(f, [
        "Orden de Trabajo",
        "orden_trabajo",
        "Numero de Orden Principal",
        "ID",
        "N_SOL"
      ]);
      otRaw = otRaw.replace(/^["']+|["']+$/g, "").trim();
      if (!otRaw || /^(NAN|NULL|ORDEN DE TRABAJO)$/i.test(otRaw)) continue;

      const numSol = extraerNumeroSolicitud(otRaw);
      const estadoRaw = obtenerValorColumna(f, ["Estado"]) || "En Carga";
      const estadoRuta = clasificarEstadoRuta(estadoRaw);
      const tecEta = (
        obtenerValorColumna(f, ["Identificador Tecnico", "Tecnico", "COD_TEC"]) || ""
      ).toUpperCase();
      const inicioHora = obtenerValorColumna(f, ["Inicio"]);
      const finHora = obtenerValorColumna(f, ["Finalización"]);
      const razonSusp = obtenerValorColumna(f, ["Razón de Suspension"]);

      if (!mapa.has(numSol)) {
        mapa.set(numSol, {
          orden_trabajo: otRaw.toUpperCase(),
          numero_solicitud: numSol,
          estado_eta_raw: estadoRaw,
          estado_ruta: estadoRuta,
          tecnico_eta: tecEta,
          inicio_hora: inicioHora || null,
          fin_hora: finHora || null,
          razon_suspension: razonSusp
        });
      }
    }
    return mapa;
  }

  function construirOrdenDesdeClaro(ex, etaInfo, fechaCorte, indice) {
    const nSol = ex.n_sol;
    const ot = etaInfo ? etaInfo.orden_trabajo : nSol;
    const cuadrilla =
      ex.cod_tec || (etaInfo && etaInfo.tecnico_eta) || "SIN_ASIGNAR";
    const tieneTecnicoCdp =
      /^CDP\d+/i.test(ex.cod_tec) || (etaInfo && /^CDP\d+/i.test(etaInfo.tecnico_eta));

    const estadoRuta = etaInfo ? etaInfo.estado_ruta : "EN BOLSA CLARO";
    const estadoEtaRaw = etaInfo ? etaInfo.estado_eta_raw : "Bolsa Claro";

    const fechaCitaDt = ex.fecha_cita_dt || extraerFechaEnTexto(`${ex.motivo_excel} ${ex.coment_excel}`);
    const fechaProgStr = fechaCitaDt ? formatearFechaCorta(fechaCitaDt) : ex.fecha_cita_texto || "-";
    const diloLabel = calcularDiloDesdeFecha(fechaCitaDt, fechaCorte);

    const textoClaro = [ex.motivo_excel, ex.coment_excel].filter(Boolean).join(" · ");
    const textoUpper = `${textoClaro} ${etaInfo ? etaInfo.razon_suspension : ""}`.toUpperCase();

    const alertas = [];
    if (estadoRuta === "EN RUTA" || estadoRuta === "INICIADA") alertas.push("EN_RUTA_INICIADA");
    if (textoUpper.includes("CORCO")) alertas.push("CORCO");
    if (textoUpper.includes("LISTO")) alertas.push("LISTO");

    if (fechaCitaDt && fechaCitaDt.getTime() < fechaCorte.getTime()) {
      alertas.push("CITA_VENCIDA");
    }

    const diasNum = typeof ex.dias_excel === "number" ? ex.dias_excel : null;
    if (diasNum !== null && diasNum >= 0 && diasNum <= 2) {
      alertas.push("0+2");
    }

    if (UNIDADES_TALLER.includes(cuadrilla) || UNIDADES_TALLER.some((u) => textoUpper.includes(u))) {
      alertas.push("TALLER");
    }

    const esCritica = alertas.some((a) => a !== "EN_RUTA_INICIADA");

    return {
      es_valida: true,
      orden_index: indice,
      orden_trabajo: ot,
      numero_solicitud: nSol,
      tipo_actividad: ex.producto_acc || "Actividad",
      cuadrilla_cdp: cuadrilla,
      tecnico_eta: etaInfo ? etaInfo.tecnico_eta : "",
      tiene_tecnico_cdp: tieneTecnicoCdp,
      estado_eta_raw: estadoEtaRaw,
      estado_ruta: estadoRuta,
      razon_suspension: etaInfo ? etaInfo.razon_suspension : "",
      motivo_excel: ex.motivo_excel,
      coment_excel: ex.coment_excel,
      tiene_marca_cita_claro: ex.tiene_marca_cita_claro,
      dilo_label: diloLabel,
      dias_excel: ex.dias_excel,
      op_excel: ex.op,
      cod_tec_excel: ex.cod_tec,
      cliente: ex.cliente || "SIN NOMBRE",
      ubicacion: [ex.departamento, ex.distrito].filter(Boolean).join(" · "),
      fecha_contrato: ex.dias_excel !== "" ? `${ex.dias_excel}d` : null,
      dias_contrato: diasNum,
      fecha_programacion: fechaProgStr,
      fecha_prog_dt: fechaCitaDt,
      inicio_hora: etaInfo ? etaInfo.inicio_hora : null,
      fin_hora: etaInfo ? etaInfo.fin_hora : null,
      memo_resumen: textoClaro || `SOL ${nSol} · ${estadoRuta}`,
      alertas,
      es_critica: esCritica
    };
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

  function construirMatrizSeguimiento(ordenesVigentes, bajasCorte, fechaCorte) {
    const mapaOrdenPorSol = new Map(ordenesVigentes.map((o) => [o.numero_solicitud, o]));
    const corteISO = formatearFechaISO(fechaCorte);
    const filas = [];

    for (const [nSol, ex] of mapaExcelPorSol.entries()) {
      if (solicitudesExcluidasSet.has(nSol)) continue;
      const ord = mapaOrdenPorSol.get(nSol);
      const fecCitaDt = ex.fecha_cita_dt || null;
      const fecCitaISO = formatearFechaISO(fecCitaDt);

      let diloAuto = calcularDiloDesdeFecha(fecCitaDt, fechaCorte);
      if (diloAuto === "0+0") diloAuto = "CITA HOY (0+0)";
      else if (diloAuto.startsWith("VENCIDA")) diloAuto = "CITA VENCIDA";
      else if (diloAuto === "0+1") diloAuto = "0+1";
      else if (diloAuto === "0+2") diloAuto = "0+2";
      else if (diloAuto.startsWith("+")) diloAuto = `CITA PROXIMA (${diloAuto})`;
      else if (ex.tiene_marca_cita_claro) diloAuto = "MARCA CITA CLARO";

      const estaEnCargaEta = Boolean(ord && ord.estado_ruta !== "EN BOLSA CLARO");
      const estadoRuta = ord ? ord.estado_ruta : "EN BOLSA CLARO";
      const estadoEtaRaw = ord ? ord.estado_eta_raw : "Bolsa Claro";

      let estadoCruce = estaEnCargaEta ? "EN CARGA ETA" : "SOLO EN BOLSA CLARO";
      if (ord && ord.razon_suspension) estadoCruce = "SUSPENDIDO";

      const alertasOrd = ord ? ord.alertas.filter((a) => a !== "EN_RUTA_INICIADA") : [];
      let alertaOperativa = "NORMAL";
      if (ord && ord.razon_suspension) {
        alertaOperativa = `SUSPENDIDA: ${ord.razon_suspension}`;
      } else if (alertasOrd.includes("CORCO") || alertasOrd.includes("LISTO")) {
        alertaOperativa = `ALERTA: ${alertasOrd
          .filter((x) => x === "CORCO" || x === "LISTO" || x === "0+2")
          .join(" / ")}`;
      } else if (!estaEnCargaEta && diloAuto.startsWith("CITA HOY")) {
        alertaOperativa = "INYECTAR CITA HOY";
      } else if (alertasOrd.includes("CITA_VENCIDA")) {
        alertaOperativa = "CITA VENCIDA";
      } else if (diloAuto === "0+1" || diloAuto === "0+2") {
        alertaOperativa = `VENTANA ${diloAuto}`;
      }

      const tecAsignado = ex.cod_tec || (ord ? ord.tecnico_eta : "") || "SIN_CDP";
      const tieneTecnico = /^CDP\d+/i.test(tecAsignado)
        ? `SI (${tecAsignado})`
        : `NO (${tecAsignado})`;

      const comentarioCompuesto = [
        ex.motivo_excel ? `MOT: ${ex.motivo_excel}` : "",
        ex.coment_excel ? `COMENT: ${ex.coment_excel}` : ""
      ]
        .filter(Boolean)
        .join(" | ");

      filas.push({
        N_SOL: nSol,
        TIENE_TECNICO: tieneTecnico,
        TEC_ASIGNADO: tecAsignado,
        ESTADO_RUTA_ETA: estadoRuta,
        ESTADO_ETA_RAW: estadoEtaRaw,
        ALERTA_OPERATIVA: alertaOperativa,
        ESTADO_CRUCE: estadoCruce,
        DILO_AUTO: diloAuto,
        OP: ex.op || "",
        DIAS: ex.dias_excel !== "" ? ex.dias_excel : "",
        FEC_CITA: fecCitaISO,
        CLIENTE: ex.cliente || "",
        MOTIVO_BOLSA: ex.motivo_excel || "",
        COMENTARIO_MEMO: comentarioCompuesto
      });
    }

    for (const baj of bajasCorte) {
      filas.push({
        N_SOL: baj.numero_solicitud,
        TIENE_TECNICO: baj.tiene_tecnico_cdp ? `SI (${baj.cuadrilla_cdp})` : `NO (${baj.cuadrilla_cdp})`,
        TEC_ASIGNADO: baj.cuadrilla_cdp,
        ESTADO_RUTA_ETA: "FUERA DEL CORTE",
        ESTADO_ETA_RAW: "Bajada de corte",
        ALERTA_OPERATIVA: "QUITADA EN NUEVO CORTE",
        ESTADO_CRUCE: "BAJA DE BOLSA",
        DILO_AUTO: baj.fecha_prog_dt && formatearFechaISO(baj.fecha_prog_dt) === corteISO ? "CITA HOY (0+0)" : "REVISAR BAJA",
        OP: baj.op_excel || "",
        DIAS: baj.dias_excel !== "" ? baj.dias_excel : "",
        FEC_CITA: formatearFechaISO(baj.fecha_prog_dt) || "",
        CLIENTE: baj.cliente,
        MOTIVO_BOLSA: baj.motivo_excel || "",
        COMENTARIO_MEMO: baj.motivo_baja
      });
    }

    return filas;
  }

  function ejecutarRefresh(sincronizarNube = false, origenRefresh = "manual") {
    const fechaCorte = obtenerFechaCorte();
    const mapaPrevioPorSol = new Map(ordenesActivas.map((o) => [o.numero_solicitud, o]));
    const mapaCargaEta = construirMapaCargaEta(filasCsvEta);

    const nuevasActivas = [];
    let idx = 0;

    for (const [nSol, ex] of mapaExcelPorSol.entries()) {
      if (solicitudesExcluidasSet.has(nSol)) continue;

      const etaInfo = mapaCargaEta.get(nSol) || null;
      const ev = construirOrdenDesdeClaro(ex, etaInfo, fechaCorte, idx++);

      const previa = mapaPrevioPorSol.get(nSol);
      const esNueva = origenRefresh === "excel_bolsa" && mapaPrevioPorSol.size > 0 && !previa;
      const cambioPosicion = previa && previa.orden_index !== ev.orden_index;
      const cambioEstado =
        previa &&
        (previa.estado_ruta !== ev.estado_ruta || previa.cuadrilla_cdp !== ev.cuadrilla_cdp);
      const limpioVencida =
        previa && previa.alertas.includes("CITA_VENCIDA") && !ev.alertas.includes("CITA_VENCIDA");

      nuevasActivas.push({
        ...ev,
        es_nueva_en_refresh: Boolean(esNueva),
        cambio_posicion: Boolean(cambioPosicion),
        cambio_estado: Boolean(cambioEstado),
        limpio_vencida: Boolean(limpioVencida)
      });
    }

    const bajasDetectadas = [];
    if (origenRefresh === "excel_bolsa" && mapaExcelPorSol.size > 0 && mapaPrevioPorSol.size > 0) {
      for (const [solPrev, objPrev] of mapaPrevioPorSol.entries()) {
        if (!mapaExcelPorSol.has(solPrev)) {
          bajasDetectadas.push({
            ...objPrev,
            estado_ruta: "FUERA DEL CORTE",
            estado_eta_raw: "No en nuevo Claro",
            alertas: ["BAJADA_CORTE"],
            es_critica: true,
            motivo_baja: `Baja en refresh de Claro: ya no aparece en la bolsa cargada. Antes: ${objPrev.estado_ruta} en ${objPrev.cuadrilla_cdp}.`
          });
        }
      }
    }

    ordenesActivas = nuevasActivas.sort(
      (a, b) =>
        (b.es_nueva_en_refresh ? 1 : 0) - (a.es_nueva_en_refresh ? 1 : 0) ||
        b.alertas.length - a.alertas.length
    );
    ordenesBajasCorte = bajasDetectadas;
    ordenesEvaluadas = [...ordenesActivas, ...ordenesBajasCorte];

    matrizSeguimientoRows = construirMatrizSeguimiento(ordenesActivas, ordenesBajasCorte, fechaCorte);

    const nuevasCount = ordenesActivas.filter((o) => o.es_nueva_en_refresh).length;
    const reordenadasCount = ordenesActivas.filter((o) => o.cambio_posicion).length;
    const cambiosEstadoCount = ordenesActivas.filter((o) => o.cambio_estado).length;
    const citasLimpiadasCount = ordenesActivas.filter((o) => o.limpio_vencida).length;

    if (
      panelRefreshLog &&
      detalleRefreshLog &&
      (origenRefresh === "csv_eta" ||
        origenRefresh === "excel_bolsa" ||
        bajasDetectadas.length > 0 ||
        citasLimpiadasCount > 0)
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

      detalleRefreshLog.innerHTML = `
        <div>• <strong>Vigentes:</strong> ${ordenesActivas.length} · <strong>Nuevas:</strong> ${nuevasCount} · <strong>Reordenadas/en punta:</strong> ${reordenadasCount} · <strong>Cambios estado/CDP:</strong> ${cambiosEstadoCount}</div>
        <div>• <strong>Citas normalizadas (sin vencida):</strong> ${citasLimpiadasCount} · <strong>Quitadas/Bajas del corte:</strong> ${bajasDetectadas.length}${
        ejemplosBajas ? ` (${ejemplosBajas})` : ""
      }</div>
      `;
    }

    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          fechaCorte: fechaCorteInput ? fechaCorteInput.value : "",
          filasCsvEta,
          filasExcelBolsa,
          actualizadoEn: new Date().toISOString()
        })
      );
    } catch (_) {}

    actualizarSelectorCdp();
    actualizarKPIs();
    renderizarSeguimientoRuta();
    renderizarTabla();

    if (sincronizarNube && supabaseClient && ordenesEvaluadas.length) {
      sincronizarSupabase(true);
    }

    return {
      totalEnCarga: mapaCargaEta.size,
      nuevasCount,
      bajasCount: bajasDetectadas.length,
      citasLimpiadasCount
    };
  }

  function actualizarSelectorCdp() {
    if (!filtroCdp) return;
    const previo = filtroCdp.value;
    const setCdps = new Set(ordenesEvaluadas.map((o) => o.cuadrilla_cdp));
    const lista = Array.from(setCdps).sort();

    filtroCdp.innerHTML = `<option value="TODOS">Todos los Técnicos / Bolsas (${ordenesEvaluadas.length})</option>`;
    for (const cdp of lista) {
      const count = ordenesEvaluadas.filter((o) => o.cuadrilla_cdp === cdp).length;
      const marcaTaller = UNIDADES_TALLER.includes(cdp) ? " [TALLER]" : "";
      const opt = document.createElement("option");
      opt.value = cdp;
      opt.textContent = `${cdp}${marcaTaller} (${count})`;
      filtroCdp.appendChild(opt);
    }
    if (lista.includes(previo)) filtroCdp.value = previo;
  }

  function actualizarKPIs() {
    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = val;
    };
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
    setText("kpiBajas", ordenesBajasCorte.length);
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

    if (!ordenesActivas.length) {
      cont.innerHTML = `<div class="text-xs text-slate-500 py-5 text-center border border-dashed border-slate-200 rounded-lg">Sube el archivo de Bolsa Claro para visualizar el avance y el carrito de cada cuadrilla.</div>`;
      return;
    }

    const horaInicioDia = 6;
    const horaFinDia = 20;
    const rangoHoras = horaFinDia - horaInicioDia;

    const grupos = new Map();
    for (const o of ordenesActivas) {
      const clave = o.cuadrilla_cdp || "SIN_ASIGNAR";
      if (!grupos.has(clave)) grupos.set(clave, []);
      grupos.get(clave).push(o);
    }

    const almuerzosPorCdp = new Map();
    for (const f of filasCsvEta) {
      const tipo = obtenerValorColumna(f, ["Tipo Actividad", "Tipo de actividad"]);
      if (/tiempo de almuerzo/i.test(tipo)) {
        const cdp = (
          obtenerValorColumna(f, ["Identificador Tecnico", "Tecnico"]) || "SIN_ASIGNAR"
        ).toUpperCase();
        if (!almuerzosPorCdp.has(cdp)) almuerzosPorCdp.set(cdp, []);
        almuerzosPorCdp.get(cdp).push(f);
      }
    }

    const pctHoraActual = Math.max(
      0,
      Math.min(100, ((horaRefDec - horaInicioDia) / rangoHoras) * 100)
    );

    const filasHtml = Array.from(grupos.entries())
      .sort((a, b) => b[1].length - a[1].length)
      .slice(0, 40)
      .map(([cdp, items]) => {
        const total = items.length;
        const atendidas = items.filter(
          (x) =>
            x.estado_ruta === "EN RUTA" ||
            x.estado_ruta === "INICIADA" ||
            x.alertas.includes("LISTO")
        ).length;
        const pctAvance = total > 0 ? Math.round((atendidas / total) * 100) : 0;

        const tieneVencida = items.some((x) => x.alertas.includes("CITA_VENCIDA"));
        const tieneCorco = items.some((x) => x.alertas.includes("CORCO"));

        let maxHorasTranscurridas = Math.max(0, horaRefDec - 7.5);
        for (const it of items) {
          const hIniOrd = horaADecimal(it.inicio_hora);
          if (hIniOrd !== null && horaRefDec > hIniOrd && it.estado_ruta !== "SIN ETA") {
            const diff = horaRefDec - hIniOrd;
            if (diff > maxHorasTranscurridas) maxHorasTranscurridas = diff;
          }
        }

        const superaDosHoras =
          maxHorasTranscurridas > UMBRAL_HORAS_ALERTA && atendidas === 0 && total > 0;
        const alertaTiempo = superaDosHoras || tieneVencida || tieneCorco;

        const ritmoAvanceHoras = (pctAvance / 100) * 1.5;
        const horaCarrito = Math.max(
          horaInicioDia + 0.4,
          Math.min(horaFinDia - 0.3, horaRefDec + ritmoAvanceHoras)
        );
        const pctCarrito = Math.max(
          2,
          Math.min(97, ((horaCarrito - horaInicioDia) / rangoHoras) * 100)
        );

        let cursorHora = 7.5;
        const bloquesOrdenes = items
          .map((ord) => {
            const hIni = horaADecimal(ord.inicio_hora) ?? cursorHora;
            const hFin = horaADecimal(ord.fin_hora) ?? Math.min(horaFinDia, hIni + 1.4);
            cursorHora = Math.min(horaFinDia - 1.2, hFin + 0.25);

            const leftPct = Math.max(
              0,
              Math.min(94, ((hIni - horaInicioDia) / rangoHoras) * 100)
            );
            const widthPct = Math.max(
              6,
              Math.min(100 - leftPct, ((hFin - hIni) / rangoHoras) * 100)
            );

            let colorClase = "bg-sky-600 text-white border-sky-800";
            if (ord.estado_ruta === "EN RUTA" || ord.estado_ruta === "INICIADA") {
              colorClase = "bg-indigo-600 text-white border-indigo-800";
            } else if (ord.alertas.includes("CITA_VENCIDA") || ord.alertas.includes("CORCO")) {
              colorClase = "bg-red-600 text-white border-red-800";
            } else if (ord.alertas.includes("LISTO")) {
              colorClase = "bg-emerald-600 text-white border-emerald-800";
            } else if (ord.alertas.includes("0+2")) {
              colorClase = "bg-amber-500 text-slate-950 border-amber-700";
            }

            return `
              <div title="${escaparHtml(ord.orden_trabajo)} · Estado: ${escaparHtml(
              ord.estado_ruta
            )} (${escaparHtml(ord.estado_eta_raw)})"
                style="left:${leftPct}%; width:${widthPct}%;"
                class="absolute top-1.5 bottom-1.5 px-1.5 rounded border text-[10px] font-bold truncate flex items-center ${colorClase}">
                ${escaparHtml(ord.numero_solicitud || ord.orden_trabajo)}
              </div>
            `;
          })
          .join("");

        const bloquesAlmuerzo = (almuerzosPorCdp.get(cdp) || [])
          .map((alm) => {
            const hIni = horaADecimal(obtenerValorColumna(alm, ["Inicio"])) ?? 12;
            const hFin = horaADecimal(obtenerValorColumna(alm, ["Finalización"])) ?? 13;
            const leftPct = Math.max(
              0,
              Math.min(94, ((hIni - horaInicioDia) / rangoHoras) * 100)
            );
            const widthPct = Math.max(
              5,
              Math.min(100 - leftPct, ((hFin - hIni) / rangoHoras) * 100)
            );
            return `
              <div title="Tiempo de almuerzo"
                style="left:${leftPct}%; width:${widthPct}%;"
                class="absolute top-1.5 bottom-1.5 px-1 rounded bg-slate-300 text-slate-800 border border-slate-400 text-[10px] font-semibold truncate flex items-center">
                Almuerzo
              </div>
            `;
          })
          .join("");

        const tallerTag = UNIDADES_TALLER.includes(cdp)
          ? `<span class="ml-1 px-1.5 py-0.5 rounded bg-orange-100 text-orange-800 text-[10px] font-extrabold">TALLER</span>`
          : "";

        const textoAlerta = superaDosHoras
          ? `⚠ +${maxHorasTranscurridas.toFixed(1)}h SIN AVANCE`
          : tieneVencida
          ? "⚠ CITA VENCIDA"
          : tieneCorco
          ? "⚠ CORCO"
          : "";

        const indicadorDerecha = textoAlerta
          ? `<span class="px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-300 text-[10px] font-extrabold whitespace-nowrap">${textoAlerta}</span>`
          : `<span class="text-[10px] font-bold text-slate-600">${atendidas}/${total} (${pctAvance}%)</span>`;

        const detalleTooltip = superaDosHoras
          ? `Supera las 2 horas (${maxHorasTranscurridas.toFixed(1)}h) sin avance registrado`
          : tieneVencida
          ? "Tiene cita vencida"
          : tieneCorco
          ? "Tiene alerta CORCO"
          : "En tiempo normal";

        return `
          <div class="grid grid-cols-12 gap-2 items-center border ${
            alertaTiempo ? "border-red-200 bg-red-50/40" : "border-slate-100 bg-slate-50/80"
          } rounded-lg p-2">
            <div class="col-span-4 sm:col-span-3 pr-2">
              <div class="text-xs font-extrabold text-slate-900 truncate">${escaparHtml(
                cdp
              )}${tallerTag}</div>
              <div class="flex items-center justify-between gap-1 mt-1">
                <div class="flex-1 h-1.5 bg-slate-200 rounded-full overflow-hidden">
                  <div class="h-full ${
                    alertaTiempo ? "bg-red-600" : "bg-indigo-600"
                  }" style="width:${pctAvance}%"></div>
                </div>
                ${indicadorDerecha}
              </div>
            </div>
            <div class="col-span-8 sm:col-span-9 relative h-8 bg-white border border-slate-200 rounded-md overflow-hidden">
              ${bloquesOrdenes}
              ${bloquesAlmuerzo}
              <div title="Hora de referencia" style="left:${pctHoraActual}%;" class="absolute top-0 bottom-0 w-0.5 bg-rose-600/70 z-10 pointer-events-none"></div>
              <div title="Carrito ${escaparHtml(
                cdp
              )} · Avance ${pctAvance}% (${atendidas}/${total}) · ${escaparHtml(
          detalleTooltip
        )}"
                style="left:${pctCarrito}%;"
                class="carrito-unidad ${alertaTiempo ? "carrito-alerta" : ""}">
                <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="currentColor" class="w-3.5 h-3.5">
                  <path d="M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2.293 2.293c-.63.63-.184 1.707.707 1.707H17m0 0a2 2 0 100 4 2 2 0 000-4zm-8 2a2 2 0 11-4 0 2 2 0 014 0z" />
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
    if (orden.estado_ruta === "EN RUTA") {
      return `<span class="badge-alerta bg-indigo-600 text-white">EN RUTA</span>`;
    }
    if (orden.estado_ruta === "INICIADA") {
      return `<span class="badge-alerta bg-sky-100 text-sky-900 border border-sky-300">INICIADA</span>`;
    }
    return `<span class="badge-alerta bg-indigo-50 text-indigo-900 border border-indigo-200">${escaparHtml(
      orden.estado_ruta
    )}</span>`;
  }

  function renderizarBadges(orden) {
    const alertas = (orden.alertas || []).filter((a) => a !== "EN_RUTA_INICIADA");
    const tags = [];

    if (orden.dilo_label && orden.dilo_label !== "SIN FEC_CITA" && !orden.dilo_label.startsWith("VENCIDA")) {
      tags.push(
        `<span class="badge-alerta bg-sky-50 text-sky-900 border border-sky-200 mr-1 mb-1">DILO: ${escaparHtml(
          orden.dilo_label
        )}</span>`
      );
    }
    if (orden.es_nueva_en_refresh) {
      tags.push(
        `<span class="badge-alerta bg-cyan-100 text-cyan-900 border border-cyan-300 mr-1 mb-1">NUEVA</span>`
      );
    }
    if (orden.cambio_posicion) {
      tags.push(
        `<span class="badge-alerta bg-amber-50 text-amber-800 border border-amber-200 mr-1 mb-1">REORDENADA</span>`
      );
    }
    if (orden.limpio_vencida) {
      tags.push(
        `<span class="badge-alerta bg-emerald-100 text-emerald-900 border border-emerald-300 mr-1 mb-1">CITA ACTUALIZADA</span>`
      );
    }

    if (!alertas.length) {
      if (!tags.length) {
        return `<span class="badge-alerta bg-emerald-50 text-emerald-700 border border-emerald-200">NORMAL</span>`;
      }
      return tags.join("");
    }

    const estilos = {
      "0+2": "bg-amber-100 text-amber-900 border border-amber-300",
      CITA_VENCIDA: "bg-red-100 text-red-900 border border-red-300",
      CORCO: "bg-purple-100 text-purple-900 border border-purple-300",
      LISTO: "bg-emerald-100 text-emerald-900 border border-emerald-300",
      TALLER: "bg-orange-100 text-orange-900 border border-orange-300",
      BAJADA_CORTE: "bg-rose-100 text-rose-900 border border-rose-300"
    };

    return (
      tags.join("") +
      alertas
        .map(
          (a) =>
            `<span class="badge-alerta ${
              estilos[a] || "bg-slate-200 text-slate-800"
            } mr-1 mb-1">${escaparHtml(a.replace("_", " "))}</span>`
        )
        .join("")
    );
  }

  function renderizarTabla() {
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
      } else {
        if (o.estado_ruta === "FUERA DEL CORTE" || !o.alertas.includes(filtroActual)) return false;
      }

      if (cdpSel !== "TODOS" && o.cuadrilla_cdp !== cdpSel) return false;
      if (q) {
        const motivoBaja = o.motivo_baja || "";
        const bloque = `${o.orden_trabajo} ${o.cliente} ${o.cuadrilla_cdp} ${o.estado_ruta} ${o.estado_eta_raw} ${o.memo_resumen} ${motivoBaja}`.toUpperCase();
        if (!bloque.includes(q)) return false;
      }
      return true;
    });

    if (badgeFiltroActual) {
      badgeFiltroActual.textContent = `${filtroActual.replace(/_/g, " ")} (${filtradas.length})`;
    }

    if (!filtradas.length) {
      tbodyOrdenes.innerHTML = `<tr><td colspan="8" class="py-8 text-center text-slate-500">No hay registros que coincidan con el filtro seleccionado.</td></tr>`;
      return;
    }

    tbodyOrdenes.innerHTML = filtradas
      .map((o) => {
        const esBaja = o.estado_ruta === "FUERA DEL CORTE";
        const fondoFila = esBaja
          ? "bg-slate-100/90 hover:bg-slate-200/70"
          : o.estado_ruta === "EN RUTA" || o.estado_ruta === "INICIADA"
          ? "bg-indigo-50/40 hover:bg-indigo-50/80"
          : o.alertas.includes("CITA_VENCIDA")
          ? "bg-red-50/50 hover:bg-red-50"
          : o.es_critica
          ? "bg-amber-50/40 hover:bg-amber-50/80"
          : "hover:bg-slate-50";

        const marcaTec = o.tiene_tecnico_cdp
          ? `<span class="block text-[10px] font-bold text-emerald-700">Técnico asignado</span>`
          : `<span class="block text-[10px] text-slate-400">Bolsa / sin CDP</span>`;

        const comentarioMostrar = esBaja ? o.motivo_baja : o.memo_resumen;

        return `
          <tr class="${fondoFila} transition">
            <td class="py-2.5 px-3 font-mono font-bold text-slate-900 whitespace-nowrap">${escaparHtml(
              o.orden_trabajo
            )}</td>
            <td class="py-2.5 px-3 whitespace-nowrap">${renderizarEstadoRuta(o)}</td>
            <td class="py-2.5 px-3 min-w-[140px]">${renderizarBadges(o)}</td>
            <td class="py-2.5 px-3 font-bold text-slate-800 whitespace-nowrap">
              ${escaparHtml(o.cuadrilla_cdp)}
              ${marcaTec}
            </td>
            <td class="py-2.5 px-3 whitespace-nowrap">
              <div class="text-slate-700"><span class="font-semibold">Días:</span> ${escaparHtml(
                o.fecha_contrato || "-"
              )}</div>
              <div class="text-slate-700"><span class="font-semibold">FEC_CITA:</span> ${escaparHtml(
                o.fecha_programacion || "-"
              )}</div>
            </td>
            <td class="py-2.5 px-3 max-w-[200px]">
              <div class="font-semibold text-slate-900 truncate" title="${escaparHtml(
                o.cliente
              )}">${escaparHtml(o.cliente)}</div>
              <div class="text-[11px] text-slate-500 truncate">${escaparHtml(o.ubicacion)}</div>
            </td>
            <td class="py-2.5 px-3 max-w-[270px]">
              <div class="${
                esBaja ? "text-rose-900 font-medium" : "text-slate-800"
              } line-clamp-2" title="${escaparHtml(comentarioMostrar)}">${escaparHtml(
          comentarioMostrar
        )}</div>
            </td>
            <td class="py-2.5 px-3 text-right whitespace-nowrap">
              <button type="button" onclick="encolarConsultaGaia('${escaparHtml(
                o.numero_solicitud
              )}', '${escaparHtml(o.cuadrilla_cdp)}')"
                class="px-2.5 py-1 text-[11px] font-bold rounded bg-slate-900 text-white hover:bg-blue-700 transition">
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
      estadoConexion.textContent = "Modo Local";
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

      supabaseClient
        .channel("eta-live-updates")
        .on(
          "postgres_changes",
          { event: "*", schema: "public", table: "ordenes_operativas" },
          () => {
            cargarDesdeSupabase(true);
          }
        )
        .subscribe();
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
        .order("updated_at", { ascending: false })
        .limit(1000);

      if (error) throw error;
      if (!data || !data.length) {
        if (!silencioso && mensajeImportacion) {
          mensajeImportacion.textContent = "No hay órdenes en Supabase todavía.";
        }
        return;
      }

      filasExcelBolsa = data.map((row) => ({
        N_SOL: row.numero_solicitud,
        COD_TEC: row.cuadrilla,
        CLIENTE: row.cliente,
        COMENT: row.observacion_eta,
        FEC_CITA: row.fecha_programacion || ""
      }));
      indexarExcelBolsa(filasExcelBolsa);
      ejecutarRefresh(false, "nube");

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Nube sincronizada: ${ordenesActivas.length} órdenes de bolsa refrescadas.`;
      }
    } catch (err) {
      if (!silencioso && mensajeImportacion) {
        mensajeImportacion.textContent = "Aviso al leer nube: " + err.message;
      }
    }
  }

  async function sincronizarSupabase(silencioso = false) {
    if (!supabaseClient || !ordenesEvaluadas.length) {
      if (!silencioso) alert("Primero carga el archivo de Bolsa Claro.");
      return;
    }
    if (!silencioso && mensajeImportacion) {
      mensajeImportacion.textContent = "Sincronizando bolsa con Supabase...";
    }
    try {
      const lotes = ordenesEvaluadas.map((o) => ({
        numero_solicitud: o.numero_solicitud,
        orden_trabajo: o.orden_trabajo,
        cuadrilla: o.cuadrilla_cdp,
        estado_eta: `${o.estado_ruta} (${o.estado_eta_raw})`,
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
        mensajeImportacion.textContent = `Bolsa guardada en Supabase: ${lotes.length} registros actualizados.`;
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
      alert("Primero sube el archivo de Bolsa Claro para generar la matriz de seguimiento.");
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
      "TIENE_TECNICO",
      "TEC_ASIGNADO",
      "ESTADO_RUTA_ETA",
      "ESTADO_ETA_RAW",
      "ALERTA_OPERATIVA",
      "ESTADO_CRUCE",
      "DILO_AUTO",
      "OP",
      "DIAS",
      "FEC_CITA",
      "CLIENTE",
      "MOTIVO_BOLSA",
      "COMENTARIO_MEMO"
    ];

    const ws = {};
    ws["A1"] = {
      v: "CONSTRUDEPORT — MATRIZ DE SEGUIMIENTO OPERATIVO (BOLSA CLARO + CARGA ETA)",
      t: "s",
      s: { font: { name: "Calibri", sz: 13, bold: true, color: { rgb: "0F172A" } } }
    };

    ws["A2"] = {
      v: `Corte: ${fechaHoraCorte} | Bolsa base: Claro (FEC_CITA, MOT, COMENT, COD_TEC) | Carga ETA: solo estado de carga`,
      t: "s",
      s: { font: { name: "Calibri", sz: 9, italic: true, color: { rgb: "334155" } } }
    };

    const filaHeader = 4;
    columnas.forEach((col, cIdx) => {
      const ref = XLSX.utils.encode_cell({ r: filaHeader - 1, c: cIdx });
      ws[ref] = {
        v: col,
        t: "s",
        s: {
          font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
          fill: { patternType: "solid", fgColor: { rgb: "1B365D" } },
          alignment: { horizontal: "center", vertical: "center" }
        }
      };
    });

    matrizSeguimientoRows.forEach((rowObj, rIdx) => {
      const excelRow = filaHeader + rIdx;
      const rutaVal = String(rowObj.ESTADO_RUTA_ETA || "");
      const alertaVal = String(rowObj.ALERTA_OPERATIVA || "");

      let rutaFill = null;
      let rutaText = "334155";
      if (rutaVal === "EN RUTA") {
        rutaFill = "DBEAFE";
        rutaText = "1E40AF";
      } else if (rutaVal === "INICIADA") {
        rutaFill = "E0F2FE";
        rutaText = "0369A1";
      } else if (rutaVal === "FUERA DEL CORTE") {
        rutaFill = "E2E8F0";
        rutaText = "1E293B";
      }

      let alertaFill = "DCFCE7";
      let alertaText = "166534";
      if (alertaVal.startsWith("INYECTAR")) {
        alertaFill = "FEF3C7";
        alertaText = "92400E";
      } else if (
        alertaVal.startsWith("SUSPENDIDA") ||
        alertaVal.includes("VENCIDA") ||
        alertaVal.includes("CORCO") ||
        alertaVal.includes("QUITADA")
      ) {
        alertaFill = "FEE2E2";
        alertaText = "991B1B";
      } else if (alertaVal.includes("0+2") || alertaVal.includes("0+1") || alertaVal.includes("LISTO")) {
        alertaFill = "DBEAFE";
        alertaText = "1E40AF";
      }

      columnas.forEach((col, cIdx) => {
        const ref = XLSX.utils.encode_cell({ r: excelRow - 1, c: cIdx });
        const val = rowObj[col] ?? "";
        let st = estiloCelda(null, false, "0F172A", col === "DIAS" ? "right" : "left");

        if (col === "N_SOL") st = estiloCelda(null, true, "0F172A", "center");
        else if (col === "TIENE_TECNICO")
          st = estiloCelda(
            null,
            true,
            String(val).startsWith("SI") ? "166534" : "64748B",
            "center"
          );
        else if (col === "TEC_ASIGNADO") st = estiloCelda(null, true, "0F172A", "center");
        else if (col === "ESTADO_RUTA_ETA") st = estiloCelda(rutaFill, true, rutaText, "center");
        else if (col === "ALERTA_OPERATIVA") st = estiloCelda(alertaFill, true, alertaText, "left");
        else if (col === "DILO_AUTO" && String(val).includes("CITA HOY"))
          st = estiloCelda(null, true, "0369A1", "center");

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
    ws["!cols"] = [
      { wch: 12 }, { wch: 18 }, { wch: 14 }, { wch: 18 }, { wch: 16 },
      { wch: 26 }, { wch: 20 }, { wch: 20 }, { wch: 8 }, { wch: 9 },
      { wch: 13 }, { wch: 34 }, { wch: 16 }, { wch: 56 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Seguimiento_Operativo");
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

  if (inputCsvEta) {
    inputCsvEta.addEventListener("change", (e) => {
      const archivo = e.target.files[0];
      if (!archivo) return;

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Leyendo carga del CSV ETA: ${archivo.name}...`;
      }
      window.Papa.parse(archivo, {
        header: true,
        skipEmptyLines: "greedy",
        delimitersToGuess: [",", ";", "\t", "|"],
        complete: (res) => {
          filasCsvEta = res.data || [];
          const { totalEnCarga } = ejecutarRefresh(true, "csv_eta");
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> aplicado solo como carga de referencia (<strong>${totalEnCarga}</strong> órdenes detectadas). Fechas y citas siguen tomadas de Claro.`;
          }
        },
        error: (err) => {
          if (mensajeImportacion) {
            mensajeImportacion.textContent = "Error al leer CSV: " + err.message;
          }
        }
      });
    });
  }

  if (inputExcelBolsa) {
    inputExcelBolsa.addEventListener("change", (e) => {
      const archivo = e.target.files[0];
      if (!archivo) return;

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Cargando bolsa real de Claro: ${archivo.name}...`;
      }
      const reader = new FileReader();
      reader.onload = (evt) => {
        try {
          const data = new Uint8Array(evt.target.result);
          const workbook = window.XLSX.read(data, { type: "array" });
          const primeraHoja = workbook.SheetNames[0];
          filasExcelBolsa = window.XLSX.utils.sheet_to_json(workbook.Sheets[primeraHoja], {
            defval: ""
          });
          indexarExcelBolsa(filasExcelBolsa);
          const { nuevasCount, bajasCount, citasLimpiadasCount } = ejecutarRefresh(
            true,
            "excel_bolsa"
          );
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> aplicado como bolsa real: <strong>${
              ordenesActivas.length
            }</strong> activas (${nuevasCount} nuevas, ${bajasCount} bajas, ${citasLimpiadasCount} citas limpiadas), <strong>${
              solicitudesExcluidasSet.size
            }</strong> excluidas.`;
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
      ejecutarRefresh(true, "manual");
      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Refresh ejecutado con fecha de corte ${
          fechaCorteInput ? fechaCorteInput.value : formatearFechaISO(new Date())
        }.`;
      }
    });
  }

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

  const previoRaw = localStorage.getItem(STORAGE_KEY);
  if (previoRaw) {
    try {
      const previo = JSON.parse(previoRaw);
      if (Array.isArray(previo.filasCsvEta) && previo.filasCsvEta.length) {
        filasCsvEta = previo.filasCsvEta;
      }
      if (Array.isArray(previo.filasExcelBolsa) && previo.filasExcelBolsa.length) {
        filasExcelBolsa = previo.filasExcelBolsa;
        indexarExcelBolsa(filasExcelBolsa);
        ejecutarRefresh(false, "restauracion");
        if (mensajeImportacion) {
          mensajeImportacion.textContent = `Sesión restaurada al ${
            fechaCorteInput ? fechaCorteInput.value : formatearFechaISO(new Date())
          } (${ordenesActivas.length} órdenes de bolsa Claro).`;
        }
      }
    } catch (_) {}
  }

  verificarSupabase();
})();