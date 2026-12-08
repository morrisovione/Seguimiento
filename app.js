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
  const STORAGE_KEY = "torre_control_seguimiento_v11";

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

  function parsearFechaFlexible(valor) {
    if (!valor && valor !== 0) return null;
    if (typeof valor === "number" && valor > 20000 && valor < 70000) {
      const ms = (valor - 25569) * 86400 * 1000;
      const dSerial = new Date(ms);
      return isNaN(dSerial.getTime())
        ? null
        : new Date(dSerial.getFullYear(), dSerial.getMonth(), dSerial.getDate());
    }
    const limpio = String(valor).trim().split(" ")[0];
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
      const respMot = obtenerValorColumna(r, ["RESPONSABLE_MOTIVO"]).toUpperCase();
      const acc = obtenerValorColumna(r, ["ACC"]);
      const codsExcluidos = detectarCodigoNoOcupado(`${mot} ${acc}`);

      if (CODIGOS_NO_OCUPADOS.includes(mot) || codsExcluidos.length > 0 || respMot === "INGENIERIA") {
        solicitudesExcluidasSet.add(solKey);
        filasExcluidasCount++;
        continue;
      }

      const diasRaw = obtenerValorColumna(r, ["DIAS"]);
      const diasNum =
        diasRaw && !isNaN(parseFloat(diasRaw)) ? Number(parseFloat(diasRaw).toFixed(1)) : "";
      const op = obtenerValorColumna(r, ["OP"]).toUpperCase();
      const codTec = obtenerValorColumna(r, ["COD_TEC"]).toUpperCase();
      const tecNombre = obtenerValorColumna(r, ["TECNICO"]);
      const cliente = obtenerValorColumna(r, ["CLIENTE", "Nombre"]);
      const distri = obtenerValorColumna(r, ["DISTRI"]);
      const depto = obtenerValorColumna(r, ["DEP", "Departamento"]);
      const fecCitaDt = parsearFechaFlexible(
        obtenerValorColumna(r, ["FEC_CITA", "FECHA_CITA", "FECHA_PROGRAMACION", "Fecha Cita"])
      );
      const fecCitaISO = formatearFechaISO(fecCitaDt);

      if (!mapaExcelPorSol.has(solKey)) {
        mapaExcelPorSol.set(solKey, {
          n_sol: solKey,
          motivo_excel: mot,
          dias_excel: diasNum,
          responsable_motivo: respMot,
          producto_acc: acc,
          op,
          cod_tec: codTec,
          tecnico_nombre: tecNombre,
          cliente,
          distrito: distri,
          departamento: depto,
          fecha_cita_iso: fecCitaISO,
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

  function evaluarFilaEta(fila, fechaCorte, indiceFila) {
    const tipoActividad = obtenerValorColumna(fila, ["Tipo Actividad", "Tipo de actividad"]);
    const esAlmuerzo = /tiempo de almuerzo/i.test(tipoActividad);

    let otRaw = obtenerValorColumna(fila, [
      "Orden de Trabajo",
      "orden_trabajo",
      "Numero de Orden Principal",
      "ID"
    ]);
    otRaw = otRaw.replace(/^["']+|["']+$/g, "").trim();

    const upperOt = otRaw.toUpperCase();
    if (!otRaw || upperOt === "NAN" || upperOt === "NULL" || upperOt === "ORDEN DE TRABAJO") {
      return { es_valida: false, es_almuerzo: esAlmuerzo };
    }

    const ot = upperOt;
    const numSol = extraerNumeroSolicitud(ot);

    if (solicitudesExcluidasSet.has(numSol)) {
      return { es_valida: false, es_almuerzo: false, excluida_motivo: true };
    }

    const cruceExcel = mapaExcelPorSol.get(numSol) || null;
    const subTipo = obtenerValorColumna(fila, ["Sub Tipo de Orden"]);
    const estadoRaw = obtenerValorColumna(fila, ["Estado"]) || "Pendiente";
    const estadoRuta = clasificarEstadoRuta(estadoRaw);

    const tecnicoEta = (obtenerValorColumna(fila, ["Identificador Tecnico", "Tecnico"]) || "").toUpperCase();
    const tieneTecnicoCdp =
      /^CDP\d+/i.test(tecnicoEta) || (cruceExcel && /^CDP\d+/i.test(cruceExcel.cod_tec));
    const cuadrilla =
      tecnicoEta || (cruceExcel && cruceExcel.cod_tec ? cruceExcel.cod_tec : "SIN_ASIGNAR");

    const cliente = obtenerValorColumna(fila, ["Nombre"]) || (cruceExcel && cruceExcel.cliente) || "SIN NOMBRE";
    const depto =
      obtenerValorColumna(fila, ["Departamento"]) || (cruceExcel && cruceExcel.departamento) || "";
    const muni = obtenerValorColumna(fila, ["Municipio/Canton", "Ciudad"]);
    const nodo =
      obtenerValorColumna(fila, ["Nodo"]) || (cruceExcel && cruceExcel.distrito) || "";
    const memo = obtenerValorColumna(fila, ["MEMO"]);
    const notas = obtenerValorColumna(fila, ["Notas"]);
    const razonSusp = obtenerValorColumna(fila, ["Razón de Suspension"]);

    // Toma la fecha del archivo de Claro (GAIA) cuando el CSV de ETA no trae fecha programada
    const fechaEtaDt = parsearFechaFlexible(
      obtenerValorColumna(fila, ["Fecha Programación", "Fecha", "Fecha Ruta", "Fecha Cita"])
    );
    const fechaProgDt = fechaEtaDt || (cruceExcel ? cruceExcel.fecha_cita_dt : null);
    const fechaProgStr =
      formatearFechaISO(fechaProgDt) || obtenerValorColumna(fila, ["Fecha Programación"]);
    const fechaContratoStr = obtenerValorColumna(fila, ["Fecha Contrato"]);
    const inicioHora = obtenerValorColumna(fila, ["Inicio"]);
    const finHora = obtenerValorColumna(fila, ["Finalización"]);

    const primerLineaMemo =
      memo
        .split(/\r?\n/)
        .map((l) => l.trim())
        .find((l) => l && !l.startsWith("*Numero de orden:")) || "";

    const textoAnalisis = `${memo} ${notas} ${razonSusp} ${subTipo} ${
      cruceExcel ? cruceExcel.motivo_excel : ""
    }`.toUpperCase();
    const fechaContrato = parsearFechaFlexible(fechaContratoStr);

    const alertas = [];
    if (estadoRuta === "EN RUTA" || estadoRuta === "INICIADA") alertas.push("EN_RUTA_INICIADA");
    if (textoAnalisis.includes("CORCO")) alertas.push("CORCO");
    if (textoAnalisis.includes("LISTO")) alertas.push("LISTO");

    if (fechaProgDt && fechaProgDt.getTime() < fechaCorte.getTime()) {
      alertas.push("CITA_VENCIDA");
    }

    let diasContrato = null;
    if (fechaContrato) {
      diasContrato = Math.floor((fechaCorte - fechaContrato) / (1000 * 60 * 60 * 24));
      if (diasContrato >= 0 && diasContrato <= 2) {
        alertas.push("0+2");
      }
    }

    if (UNIDADES_TALLER.includes(cuadrilla) || UNIDADES_TALLER.some((u) => textoAnalisis.includes(u))) {
      alertas.push("TALLER");
    }

    const esCritica = alertas.some((a) => a !== "EN_RUTA_INICIADA");

    return {
      es_valida: true,
      es_almuerzo: false,
      orden_index: indiceFila,
      orden_trabajo: ot,
      numero_solicitud: numSol,
      tipo_actividad: tipoActividad || (cruceExcel ? cruceExcel.producto_acc : "Actividad"),
      sub_tipo: subTipo,
      cuadrilla_cdp: cuadrilla,
      tecnico_eta: tecnicoEta,
      tiene_tecnico_cdp: tieneTecnicoCdp,
      estado_eta_raw: estadoRaw,
      estado_ruta: estadoRuta,
      razon_suspension: razonSusp,
      motivo_excel: cruceExcel ? cruceExcel.motivo_excel : "",
      dias_excel: cruceExcel ? cruceExcel.dias_excel : "",
      op_excel: cruceExcel ? cruceExcel.op : "",
      cod_tec_excel: cruceExcel ? cruceExcel.cod_tec : "",
      cliente,
      ubicacion: [depto, muni, nodo && nodo !== "|" ? nodo : ""].filter(Boolean).join(" · "),
      fecha_contrato: fechaContratoStr || null,
      dias_contrato: diasContrato,
      fecha_programacion: fechaProgStr || null,
      fecha_prog_dt: fechaProgDt,
      inicio_hora: inicioHora || null,
      fin_hora: finHora || null,
      memo_resumen:
        primerLineaMemo ||
        notas ||
        razonSusp ||
        (cruceExcel && cruceExcel.motivo_excel
          ? `Motivo Bolsa: ${cruceExcel.motivo_excel}`
          : "Sin comentario inicial"),
      alertas,
      es_critica: esCritica
    };
  }

  function construirMatrizSeguimiento(ordenesVigentes, bajasCorte, fechaCorte) {
    const mapaEtaPorSol = new Map();
    for (const o of ordenesVigentes) {
      mapaEtaPorSol.set(o.numero_solicitud, o);
    }

    const todasLasSolicitudes = new Set([...mapaExcelPorSol.keys(), ...mapaEtaPorSol.keys()]);
    const corteISO = formatearFechaISO(fechaCorte);
    const filas = [];

    for (const nSol of todasLasSolicitudes) {
      if (solicitudesExcluidasSet.has(nSol)) continue;

      const ex = mapaExcelPorSol.get(nSol) || null;
      const et = mapaEtaPorSol.get(nSol) || null;

      const fecCitaDt = (et && et.fecha_prog_dt) || (ex && ex.fecha_cita_dt) || null;
      const fecCitaISO = formatearFechaISO(fecCitaDt);

      let diloAuto = "CITA ACTUAL / SIN VENCER";
      if (fecCitaISO) {
        if (fecCitaISO === corteISO) diloAuto = "CITA HOY";
        else if (fecCitaDt < fechaCorte) diloAuto = "CITA VENCIDA";
        else diloAuto = "CITA PROXIMA";
      } else if (et && /recita/i.test(`${et.memo_resumen} ${et.sub_tipo}`)) {
        diloAuto = "RECITA";
      }

      let estadoCruce = "SOLO EN BOLSA CLARO";
      if (et && ex) {
        estadoCruce = et.razon_suspension ? "SUSPENDIDO" : "CARGADA EN RUTA";
      } else if (et && !ex) {
        estadoCruce = "SOLO EN ETA";
      }

      const alertasEta = et ? et.alertas.filter((a) => a !== "EN_RUTA_INICIADA") : [];
      let alertaOperativa = "NORMAL";
      if (et && et.razon_suspension) {
        alertaOperativa = `SUSPENDIDA: ${et.razon_suspension}`;
      } else if (alertasEta.includes("CORCO") || alertasEta.includes("LISTO")) {
        alertaOperativa = `ALERTA: ${alertasEta
          .filter((x) => x === "CORCO" || x === "LISTO" || x === "0+2")
          .join(" / ")}`;
      } else if (!et && diloAuto === "CITA HOY") {
        alertaOperativa = "INYECTAR CITA HOY";
      } else if (alertasEta.includes("CITA_VENCIDA")) {
        alertaOperativa = "CITA VENCIDA";
      } else if (alertasEta.includes("0+2")) {
        alertaOperativa = "0+2