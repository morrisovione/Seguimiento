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
  const STORAGE_KEY = "torre_control_seguimiento_v19";
  const SESION_USUARIO_KEY = "torre_control_usuario_activo_v1";

  let supabaseClient = null;
  if (window.supabase && cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY) {
    try {
      supabaseClient = window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY);
    } catch (_) {
      supabaseClient = null;
    }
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

  function establecerUsuarioActivo(nombreUsuario) {
    try {
      sessionStorage.setItem(SESION_USUARIO_KEY, nombreUsuario);
    } catch (_) {}
    if (badgeUsuarioActivo) badgeUsuarioActivo.textContent = `Usuario: ${nombreUsuario}`;
    if (pantallaAccesoUsuario) pantallaAccesoUsuario.classList.add("hidden");
  }

  function validarAccesoOviOne() {
    const clave = inputPasswordOviOne ? inputPasswordOviOne.value : "";
    if (clave === "ezequiel") {
      if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
      establecerUsuarioActivo("OviOne");
    } else if (errorPasswordOviOne) {
      errorPasswordOviOne.classList.remove("hidden");
    }
  }

  if (btnPerfilSegBo) {
    btnPerfilSegBo.addEventListener("click", () => establecerUsuarioActivo("SEG BO"));
  }
  if (btnPerfilOviOne) {
    btnPerfilOviOne.addEventListener("click", () => {
      if (cajaPasswordOviOne) cajaPasswordOviOne.classList.remove("hidden");
      if (inputPasswordOviOne) {
        inputPasswordOviOne.value = "";
        inputPasswordOviOne.focus();
      }
      if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
    });
  }
  if (btnEntrarOviOne) btnEntrarOviOne.addEventListener("click", validarAccesoOviOne);
  if (inputPasswordOviOne) {
    inputPasswordOviOne.addEventListener("keydown", (e) => {
      if (e.key === "Enter") validarAccesoOviOne();
    });
  }
  if (btnCambiarUsuario) {
    btnCambiarUsuario.addEventListener("click", () => {
      try {
        sessionStorage.removeItem(SESION_USUARIO_KEY);
      } catch (_) {}
      if (cajaPasswordOviOne) cajaPasswordOviOne.classList.add("hidden");
      if (pantallaAccesoUsuario) pantallaAccesoUsuario.classList.remove("hidden");
    });
  }

  const usuarioGuardado = (() => {
    try {
      return sessionStorage.getItem(SESION_USUARIO_KEY) || "";
    } catch (_) {
      return "";
    }
  })();
  if (usuarioGuardado === "SEG BO" || usuarioGuardado === "OviOne") {
    establecerUsuarioActivo(usuarioGuardado);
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
      return isNaN(d.getTime()) ? null : fechaCalendarioLocal(d);
    }

    m = limpio.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      const dia = parseInt(m[1], 10);
      const mes = parseInt(m[2], 10) - 1;
      let anio = parseInt(m[3], 10);
      if (anio < 100) anio += 2000;
      const d = new Date(anio, mes, dia);
      return isNaN(d.getTime()) ? null : fechaCalendarioLocal(d);
    }
    return null;
  }

  function obtenerFechaCorte() {
    const parsed = fechaCorteInput ? parsearFechaFlexible(fechaCorteInput.value) : null;
    return fechaCalendarioLocal(parsed || new Date());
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

  function resolverEstadoOperativo(mot, coment, estadoEtaRaw, razonSusp) {
    const texto = `${mot || ""} ${coment || ""} ${estadoEtaRaw || ""} ${razonSusp || ""}`.toUpperCase();
    if (/CORCO|CORTO/.test(texto)) return "CORCO";
    if (/LISTO/.test(texto)) return "LISTO";
    if (/POMPX/.test(texto)) return "POMPX";
    if (/LGTNR/.test(texto)) return "LGTNR";
    if (/CIPRO/.test(texto)) return "CIPRO";
    if (/RECITA/.test(texto)) return "RECITA";
    if (/CITA/.test(texto)) return "CITA";
    if (mot && String(mot).trim()) return String(mot).trim().toUpperCase();
    if (estadoEtaRaw && String(estadoEtaRaw).trim()) return String(estadoEtaRaw).trim().toUpperCase();
    return "ETA";
  }

  function extraerOrdenesDesdeEta(filasEta) {
    const contadorPorTecnico = new Map();
    const ordenesEta = [];
    const vistos = new Set();

    for (const f of filasEta || []) {
      const tipoActividad = obtenerValorColumna(f, ["Tipo Actividad", "Tipo de actividad"]);
      if (/tiempo de almuerzo/i.test(tipoActividad)) continue;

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
      if (!otRaw || /^(NAN|NULL|ORDEN DE TRABAJO)$/i.test(otRaw)) continue;

      const numSol = extraerNumeroSolicitud(otRaw);
      if (!numSol || vistos.has(numSol)) continue;
      vistos.add(numSol);

      const tecnico = (
        obtenerValorColumna(f, ["Identificador Tecnico", "Tecnico", "Recurso", "COD_TEC"]) ||
        "SIN_ASIGNAR"
      ).toUpperCase();

      const posRaw = obtenerValorColumna(f, ["Posicion", "Posición", "Orden Ruta", "Secuencia"]);
      const posNum = posRaw && !isNaN(parseInt(posRaw, 10)) ? parseInt(posRaw, 10) : null;
      const siguientePos = (contadorPorTecnico.get(tecnico) || 0) + 1;
      contadorPorTecnico.set(tecnico, siguientePos);
      const posicionRuta = posNum || siguientePos;

      const estadoEtaRaw = obtenerValorColumna(f, ["Estado"]) || "En Carga ETA";
      const cliente = obtenerValorColumna(f, ["Cliente", "Nombre", "CLIENTE"]) || "SIN NOMBRE";
      const direccion = obtenerValorColumna(f, ["Dirección", "Direccion", "DISTRI", "DEP"]);
      const inicioHora = obtenerValorColumna(f, ["Inicio"]);
      const finHora = obtenerValorColumna(f, ["Finalización", "Finalizacion"]);
      const razonSusp = obtenerValorColumna(f, ["Razón de Suspension", "Razon de Suspension"]);

      ordenesEta.push({
        orden_trabajo: otRaw.toUpperCase(),
        numero_solicitud: numSol,
        tecnico_eta: tecnico,
        posicion_ruta: posicionRuta,
        estado_eta_raw: estadoEtaRaw,
        cliente_eta: cliente,
        ubicacion_eta: direccion,
        inicio_hora: inicioHora || null,
        fin_hora: finHora || null,
        razon_suspension: razonSusp
      });
    }

    return ordenesEta;
  }

  function indexarExcelBolsa(filasExcel) {
    mapaExcelPorSol = new Map();
    solicitudesExcluidasSet = new Set();
    let filasExcluidasCount = 0;

    for (const r of filasExcel || []) {
      const nSolRaw = obtenerValorColumna(r, ["N_SOL"]);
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
      const fecRegRaw = obtenerValorColumna(r, ["FEC_REG"]);
      const fecCitaSerialDt = parsearFechaFlexible(fecCitaRaw);
      const fechaEnTextoDt = extraerFechaEnTexto(`${mot} ${coment}`);
      const fecRegDt = parsearFechaFlexible(fecRegRaw);

      const fecCitaDt = fechaCalendarioLocal(fecCitaSerialDt || fechaEnTextoDt);
      const fecCitaISO = formatearFechaISO(fecCitaDt);
      const fecCitaTexto = fecCitaDt ? formatearFechaCorta(fecCitaDt) : fecCitaRaw;

      const diasRaw = obtenerValorColumna(r, ["DIAS"]);
      const diasNum =
        diasRaw && !isNaN(parseFloat(diasRaw)) ? Number(parseFloat(diasRaw).toFixed(1)) : "";
      const op = obtenerValorColumna(r, ["OP"]).toUpperCase();
      const codTec = obtenerValorColumna(r, ["COD_TEC"]).toUpperCase();
      const tecnicoNombre = obtenerValorColumna(r, ["TECNICO"]);
      const cliente = obtenerValorColumna(r, ["CLIENTE"]);
      const distri = obtenerValorColumna(r, ["DISTRI"]);
      const depto = obtenerValorColumna(r, ["DEP"]);
      const producto = obtenerValorColumna(r, ["PRODUCTO"]);

      if (!mapaExcelPorSol.has(solKey)) {
        mapaExcelPorSol.set(solKey, {
          n_sol: solKey,
          motivo_excel: mot,
          coment_excel: coment,
          dias_excel: diasNum,
          fec_reg_dt: fechaCalendarioLocal(fecRegDt),
          producto_acc: acc || producto,
          op,
          cod_tec: codTec,
          tecnico_nombre: tecnicoNombre,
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
        estadoCruceExcel.textContent = `Claro: ${mapaExcelPorSol.size} sol. (${filasExcluidasCount} excluidas)`;
        estadoCruceExcel.className =
          "px-2.5 py-0.5 text-xs font-semibold bg-indigo-900/90 text-indigo-200 border border-indigo-700 rounded";
      } else {
        estadoCruceExcel.textContent = "Excel Claro: Sin cargar";
        estadoCruceExcel.className =
          "px-2.5 py-0.5 text-xs font-semibold bg-slate-800 text-slate-300 border border-slate-700 rounded";
      }
    }

    if (avisoExcluidos) {
      if (solicitudesExcluidasSet.size > 0) {
        avisoExcluidos.textContent = `Excluidas: ${solicitudesExcluidasSet.size} sol. por motivos no ocupados`;
        avisoExcluidos.classList.remove("hidden");
      } else {
        avisoExcluidos.classList.add("hidden");
      }
    }
  }

  function combinarOrdenEtaConClaro(etaItem, claroItem, fechaCorte, indice) {
    const nSol = etaItem ? etaItem.numero_solicitud : claroItem.n_sol;
    const ot = etaItem ? etaItem.orden_trabajo : nSol;
    const cuadrilla =
      (etaItem && etaItem.tecnico_eta !== "SIN_ASIGNAR" ? etaItem.tecnico_eta : "") ||
      (claroItem && claroItem.cod_tec) ||
      (etaItem && etaItem.tecnico_eta) ||
      "SIN_ASIGNAR";

    const tieneTecnicoCdp = /^CDP\d+/i.test(cuadrilla);
    const posicionRuta = etaItem ? etaItem.posicion_ruta : null;
    const estadoEtaRaw = etaItem ? etaItem.estado_eta_raw : "Solo Bolsa Claro";
    const estadoRuta = etaItem ? "CARGA ETA" : "BOLSA CLARO";

    const mot = claroItem ? claroItem.motivo_excel : "";
    const coment = claroItem ? claroItem.coment_excel : "";
    const razonSusp = etaItem ? etaItem.razon_suspension : "";

    const corteCal = fechaCalendarioLocal(fechaCorte);
    const fechaCitaExcelDt = claroItem ? fechaCalendarioLocal(claroItem.fecha_cita_dt) : null;
    const fechaCitaComentDt = fechaCalendarioLocal(extraerFechaEnTexto(coment));

    // Si COMENT trae una fecha de cita posterior o si FEC_CITA está vacía, usamos la de COMENT
    let fechaCitaDt = fechaCitaExcelDt;
    if (!fechaCitaDt && fechaCitaComentDt) {
      fechaCitaDt = fechaCitaComentDt;
    } else if (
      fechaCitaExcelDt &&
      fechaCitaComentDt &&
      fechaCitaComentDt.getTime() > fechaCitaExcelDt.getTime()
    ) {
      fechaCitaDt = fechaCitaComentDt;
    }

    const fechaProgStr = fechaCitaDt
      ? formatearFechaCorta(fechaCitaDt)
      : claroItem && claroItem.fecha_cita_texto
      ? claroItem.fecha_cita_texto
      : "-";

    let diasBolsaCalc = "";
    if (claroItem && claroItem.dias_excel !== "") {
      diasBolsaCalc = `${claroItem.dias_excel}d bolsa`;
    } else if (claroItem && claroItem.fec_reg_dt && corteCal) {
      const diffBolsa = Math.max(
        0,
        Math.round((corteCal.getTime() - claroItem.fec_reg_dt.getTime()) / 86400000)
      );
      diasBolsaCalc = `${diffBolsa}d bolsa`;
    }

    let diasAtrasoCita = 0;
    let clasificacionCita = "SIN_FECHA";
    let diloLabel = "";

    if (fechaCitaDt && corteCal) {
      const diffDias = Math.round((corteCal.getTime() - fechaCitaDt.getTime()) / 86400000);
      if (diffDias < 0) {
        clasificacionCita = "FUTURA";
        diloLabel = `CITA FUTURA (${formatearFechaCorta(fechaCitaDt)})`;
      } else if (diffDias === 0) {
        clasificacionCita = "HOY";
        diloLabel = "CITA HOY (0+0)";
      } else {
        clasificacionCita = "VENCIDA";
        diasAtrasoCita = diffDias;
        diloLabel = `CITA 0+${diasAtrasoCita}`;
      }
    } else if (mot) {
      diloLabel = mot;
    }

    const estadoOperativo = resolverEstadoOperativo(mot, coment, estadoEtaRaw, razonSusp);
    const textoClaro = [mot, coment].filter(Boolean).join(" · ");
    const textoUpper = `${mot} ${coment} ${estadoEtaRaw} ${razonSusp}`.toUpperCase();

    const alertas = [];
    if (etaItem) alertas.push("EN_RUTA_INICIADA");
    if (clasificacionCita === "VENCIDA") alertas.push("CITA_VENCIDA");
    if (clasificacionCita === "VENCIDA" && diasAtrasoCita >= 2) alertas.push("0+2");
    if (clasificacionCita === "HOY") alertas.push("CITA_HOY");
    if (/CORCO|CORTO/.test(textoUpper) || estadoOperativo === "CORCO") alertas.push("CORCO");
    if (/LISTO/.test(textoUpper) || estadoOperativo === "LISTO") alertas.push("LISTO");
    if (/POMPX/.test(textoUpper) || estadoOperativo === "POMPX") alertas.push("POMPX");
    if (/LGTNR/.test(textoUpper) || estadoOperativo === "LGTNR") alertas.push("LGTNR");
    if (/CIPRO|RECITA|CITA/.test(textoUpper)) alertas.push("CITA_MARCA");
    if (razonSusp) alertas.push("SUSPENDIDA");
    if (UNIDADES_TALLER.includes(cuadrilla) || UNIDADES_TALLER.some((u) => textoUpper.includes(u))) {
      alertas.push("TALLER");
    }

    const esCritica = alertas.some((a) => a !== "EN_RUTA_INICIADA");

    const cliente =
      (claroItem && claroItem.cliente) ||
      (etaItem && etaItem.cliente_eta) ||
      "SIN NOMBRE";

    const ubicacion =
      (claroItem && [claroItem.departamento, claroItem.distrito].filter(Boolean).join(" · ")) ||
      (etaItem && etaItem.ubicacion_eta) ||
      "";

    const partesResumen = [];
    if (posicionRuta) partesResumen.push(`Ruta #${posicionRuta}`);
    if (textoClaro) partesResumen.push(textoClaro);
    else if (estadoEtaRaw) partesResumen.push(estadoEtaRaw);
    if (razonSusp) partesResumen.push(`Susp: ${razonSusp}`);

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
      estado_operativo: estadoOperativo,
      clasificacion_cita: clasificacionCita,
      razon_suspension: razonSusp,
      motivo_excel: mot,
      coment_excel: coment,
      dilo_label: diloLabel,
      dias_atraso: diasAtrasoCita,
      dias_excel: claroItem ? claroItem.dias_excel : "",
      op_excel: claroItem ? claroItem.op : "",
      cliente,
      ubicacion,
      fecha_contrato:
        claroItem && claroItem.dias_excel !== ""
          ? `${claroItem.dias_excel}d`
          : diasBolsaCalc || null,
      fecha_programacion: fechaProgStr,
      fecha_prog_dt: fechaCitaDt,
      inicio_hora: etaItem ? etaItem.inicio_hora : null,
      fin_hora: etaItem ? etaItem.fin_hora : null,
      memo_resumen: partesResumen.join(" · ") || `SOL ${nSol}`,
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
    const corteISO = formatearFechaISO(fechaCorte);
    const filas = [];

    for (const ord of ordenesVigentes) {
      const fecCitaISO = formatearFechaISO(ord.fecha_prog_dt);
      let diloAuto = ord.dilo_label || "ETA";
      if (ord.clasificacion_cita === "HOY") diloAuto = "CITA HOY (0+0)";
      else if (ord.clasificacion_cita === "VENCIDA") {
        diloAuto = ord.motivo_excel ? `${ord.motivo_excel} (0+${ord.dias_atraso})` : `0+${ord.dias_atraso}`;
      }

      let alertaOperativa = "NORMAL";
      if (ord.razon_suspension) {
        alertaOperativa = `SUSPENDIDA: ${ord.razon_suspension}`;
      } else if (ord.dias_atraso >= 2) {
        alertaOperativa = `ALERTA 0+${ord.dias_atraso} (${ord.estado_operativo})`;
      } else if (ord.clasificacion_cita === "VENCIDA") {
        alertaOperativa = `CITA VENCIDA (${ord.estado_operativo})`;
      } else if (ord.clasificacion_cita === "HOY") {
        alertaOperativa = `CITA HOY (${ord.estado_operativo})`;
      } else if (["CORCO", "LISTO", "POMPX", "LGTNR"].includes(ord.estado_operativo)) {
        alertaOperativa = `ESTADO: ${ord.estado_operativo}`;
      }

      const tieneTecnico = /^CDP\d+/i.test(ord.cuadrilla_cdp)
        ? `SI (${ord.cuadrilla_cdp})`
        : `NO (${ord.cuadrilla_cdp})`;

      const comentarioCompuesto = [
        ord.posicion_ruta ? `POS: ${ord.posicion_ruta}` : "",
        ord.motivo_excel ? `MOT: ${ord.motivo_excel}` : "",
        ord.coment_excel ? `COMENT: ${ord.coment_excel}` : "",
        ord.razon_suspension ? `SUSP: ${ord.razon_suspension}` : ""
      ]
        .filter(Boolean)
        .join(" | ");

      filas.push({
        N_SOL: ord.numero_solicitud,
        TIENE_TECNICO: tieneTecnico,
        TEC_ASIGNADO: ord.cuadrilla_cdp,
        ESTADO_RUTA_ETA: ord.posicion_ruta ? `POS #${ord.posicion_ruta}` : ord.estado_ruta,
        ESTADO_ETA_RAW: ord.estado_eta_raw,
        ALERTA_OPERATIVA: alertaOperativa,
        ESTADO_CRUCE: ord.estado_operativo,
        DILO_AUTO: diloAuto,
        OP: ord.op_excel || "",
        DIAS: ord.dias_excel !== "" ? ord.dias_excel : "",
        FEC_CITA: fecCitaISO,
        CLIENTE: ord.cliente || "",
        MOTIVO_BOLSA: ord.motivo_excel || "",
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
        ESTADO_CRUCE: "BAJA",
        DILO_AUTO:
          baj.fecha_prog_dt && formatearFechaISO(baj.fecha_prog_dt) === corteISO
            ? "CITA HOY (0+0)"
            : "REVISAR BAJA",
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

    const ordenesEta = extraerOrdenesDesdeEta(filasCsvEta);
    const mapaEtaPorSol = new Map(ordenesEta.map((o) => [o.numero_solicitud, o]));

    const nuevasActivas = [];
    let idx = 0;

    for (const etaItem of ordenesEta) {
      if (solicitudesExcluidasSet.has(etaItem.numero_solicitud)) continue;
      const claroItem = mapaExcelPorSol.get(etaItem.numero_solicitud) || null;
      const ev = combinarOrdenEtaConClaro(etaItem, claroItem, fechaCorte, idx++);

      const previa = mapaPrevioPorSol.get(ev.numero_solicitud);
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
          previa.fecha_programacion !== ev.fecha_programacion);

      nuevasActivas.push({
        ...ev,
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

    if (
      panelRefreshLog &&
      detalleRefreshLog &&
      (origenRefresh === "csv_eta" ||
        origenRefresh === "excel_bolsa" ||
        bajasDetectadas.length > 0)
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
        <div>• <strong>Vigentes:</strong> ${ordenesActivas.length} · <strong>Nuevas:</strong> ${nuevasCount} · <strong>Cambios posición:</strong> ${reordenadasCount} · <strong>Cambios estado/MOT/cita:</strong> ${cambiosEstadoCount}</div>
        <div>• <strong>Carga ETA:</strong> ${ordenesEta.length} · <strong>Quitadas/Bajas del corte:</strong> ${bajasDetectadas.length}${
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
          ordenesActivas,
          ordenesBajasCorte,
          matrizSeguimientoRows,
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
      totalEnCarga: ordenesEta.length,
      nuevasCount,
      bajasCount: bajasDetectadas.length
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
      cont.innerHTML = `<div class="text-xs text-slate-500 py-5 text-center border border-dashed border-slate-200 rounded-lg">Sube el CSV de ETA para visualizar la ruta y el carrito de cada cuadrilla.</div>`;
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

    const pctHoraActual = Math.max(
      0,
      Math.min(100, ((horaRefDec - horaInicioDia) / rangoHoras) * 100)
    );

    const filasHtml = Array.from(grupos.entries())
      .sort((a, b) => b[1].length - a[1].length)
      .slice(0, 40)
      .map(([cdp, items]) => {
        const ordenados = [...items].sort(
          (a, b) => (a.posicion_ruta ?? 999) - (b.posicion_ruta ?? 999)
        );
        const total = ordenados.length;
        const atendidas = ordenados.filter(
          (x) =>
            x.alertas.includes("LISTO") ||
            /complet|finaliz|iniciado/i.test(String(x.estado_eta_raw || ""))
        ).length;
        const pctAvance = total > 0 ? Math.round((atendidas / total) * 100) : 0;

        const tieneAlertaCritica = ordenados.some(
          (x) =>
            x.alertas.includes("CITA_VENCIDA") ||
            x.alertas.includes("0+2") ||
            x.alertas.includes("CORCO") ||
            x.alertas.includes("SUSPENDIDA")
        );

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
        const bloquesOrdenes = ordenados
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
            if (
              ord.alertas.includes("CITA_VENCIDA") ||
              ord.alertas.includes("0+2") ||
              ord.alertas.includes("CORCO") ||
              ord.alertas.includes("SUSPENDIDA")
            ) {
              colorClase = "bg-red-600 text-white border-red-800";
            } else if (ord.alertas.includes("LISTO")) {
              colorClase = "bg-emerald-600 text-white border-emerald-800";
            } else if (ord.posicion_ruta !== null) {
              colorClase = "bg-indigo-600 text-white border-indigo-800";
            }

            const etiquetaPos = ord.posicion_ruta
              ? `#${ord.posicion_ruta} · ${ord.numero_solicitud}`
              : ord.numero_solicitud;

            return `
              <div title="${escaparHtml(etiquetaPos)} · Estado: ${escaparHtml(
              ord.estado_operativo
            )}"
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

        const indicadorDerecha = tieneAlertaCritica
          ? `<span class="px-1.5 py-0.5 rounded bg-red-100 text-red-800 border border-red-300 text-[10px] font-extrabold whitespace-nowrap">⚠ ALERTA</span>`
          : `<span class="text-[10px] font-bold text-slate-600">${atendidas}/${total} (${pctAvance}%)</span>`;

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
                    tieneAlertaCritica ? "bg-red-600" : "bg-indigo-600"
                  }" style="width:${pctAvance}%"></div>
                </div>
                ${indicadorDerecha}
              </div>
            </div>
            <div class="col-span-8 sm:col-span-9 relative h-8 bg-white border border-slate-200 rounded-md overflow-hidden">
              ${bloquesOrdenes}
              <div title="Hora de referencia" style="left:${pctHoraActual}%;" class="absolute top-0 bottom-0 w-0.5 bg-rose-600/70 z-10 pointer-events-none"></div>
              <div title="Carrito ${escaparHtml(cdp)} · Avance ${pctAvance}%"
                style="left:${pctCarrito}%;"
                class="carrito-unidad ${tieneAlertaCritica ? "carrito-alerta" : ""}">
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
    const alertas = (orden.alertas || []).filter((a) => a !== "EN_RUTA_INICIADA");
    const tags = [];

    if (orden.dilo_label) {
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
        `<span class="badge-alerta bg-amber-50 text-amber-800 border border-amber-200 mr-1 mb-1">CAMBIO POS</span>`
      );
    }
    if (orden.cambio_estado) {
      tags.push(
        `<span class="badge-alerta bg-violet-50 text-violet-900 border border-violet-200 mr-1 mb-1">ACTUALIZADA</span>`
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
      CITA_HOY: "bg-sky-100 text-sky-900 border border-sky-300",
      CITA_MARCA: "bg-cyan-50 text-cyan-900 border border-cyan-200",
      CORCO: "bg-purple-100 text-purple-900 border border-purple-300",
      LISTO: "bg-emerald-100 text-emerald-900 border border-emerald-300",
      POMPX: "bg-blue-100 text-blue-900 border border-blue-300",
      LGTNR: "bg-fuchsia-100 text-fuchsia-900 border border-fuchsia-300",
      SUSPENDIDA: "bg-rose-100 text-rose-900 border border-rose-300",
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
        const bloque = `${o.orden_trabajo} ${o.cliente} ${o.cuadrilla_cdp} ${o.estado_ruta} ${o.estado_operativo} ${o.memo_resumen} ${motivoBaja}`.toUpperCase();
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
          : o.alertas.includes("CITA_VENCIDA") || o.alertas.includes("0+2")
          ? "bg-red-50/50 hover:bg-red-50"
          : o.posicion_ruta !== null
          ? "bg-indigo-50/40 hover:bg-indigo-50/80"
          : o.es_critica
          ? "bg-amber-50/40 hover:bg-amber-50/80"
          : "hover:bg-slate-50";

        const marcaTec = o.tiene_tecnico_cdp
          ? `<span class="block text-[10px] font-bold text-emerald-700">Técnico asignado</span>`
          : `<span class="block text-[10px] text-slate-400">Ruta / sin CDP</span>`;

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
      v: "CONSTRUDEPORT — MATRIZ DE SEGUIMIENTO OPERATIVO (ETA + BOLSA CLARO)",
      t: "s",
      s: { font: { name: "Calibri", sz: 13, bold: true, color: { rgb: "0F172A" } } }
    };

    ws["A2"] = {
      v: `Corte: ${fechaHoraCorte} | Carga base: CSV ETA | Citas/estados/alertas: Bolsa Claro (FEC_CITA, MOT, COMENT)`,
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
      if (rutaVal.startsWith("POS #")) {
        rutaFill = "DBEAFE";
        rutaText = "1E40AF";
      } else if (rutaVal === "FUERA DEL CORTE") {
        rutaFill = "E2E8F0";
        rutaText = "1E293B";
      }

      let alertaFill = "DCFCE7";
      let alertaText = "166534";
      if (alertaVal.startsWith("CITA HOY")) {
        alertaFill = "FEF3C7";
        alertaText = "92400E";
      } else if (
        alertaVal.startsWith("SUSPENDIDA") ||
        alertaVal.includes("VENCIDA") ||
        alertaVal.includes("0+2") ||
        alertaVal.includes("CORCO") ||
        alertaVal.includes("QUITADA")
      ) {
        alertaFill = "FEE2E2";
        alertaText = "991B1B";
      } else if (alertaVal.includes("LISTO")) {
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
    ws["!cols"] = columnas.map(() => ({ wch: 15 }));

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
      const archivo = e.target.files && e.target.files[0];
      if (!archivo) return;

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Cargando ruta desde CSV ETA: ${archivo.name}...`;
      }

      const procesarTextoCsv = (textoCrudo) => {
        try {
          if (!window.Papa) throw new Error("No cargó PapaParse.");
          const res = window.Papa.parse(textoCrudo, {
            header: true,
            skipEmptyLines: "greedy",
            delimitersToGuess: [",", ";", "\t", "|"]
          });

          filasCsvEta = Array.isArray(res.data) ? res.data : [];
          if (!filasCsvEta.length) throw new Error("El archivo CSV está vacío o sin filas válidas.");

          const { totalEnCarga } = ejecutarRefresh(false, "csv_eta");
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> cargado como ETA: <strong>${totalEnCarga}</strong> órdenes en ruta (${
              ordenesActivas.length
            } activas en pantalla).`;
          }
        } catch (err) {
          if (mensajeImportacion) {
            mensajeImportacion.textContent = `Error al procesar CSV: ${err.message}`;
          }
        }
      };

      const reader = new FileReader();
      reader.onload = (evt) => procesarTextoCsv(String(evt.target.result || ""));
      reader.onerror = () => {
        if (mensajeImportacion) {
          mensajeImportacion.textContent = `No se pudo leer el archivo ${archivo.name}.`;
        }
      };
      reader.readAsText(archivo, "UTF-8");
    });
  }

  if (inputExcelBolsa) {
    inputExcelBolsa.addEventListener("change", (e) => {
      const archivo = e.target.files && e.target.files[0];
      if (!archivo) return;

      if (mensajeImportacion) {
        mensajeImportacion.textContent = `Cargando bolsa de Claro: ${archivo.name}...`;
      }
      const reader = new FileReader();
      reader.onload = (evt) => {
        try {
          if (!window.XLSX) throw new Error("No cargó la librería XLSX.");
          const data = new Uint8Array(evt.target.result);
          const workbook = window.XLSX.read(data, { type: "array" });
          const primeraHoja = workbook.SheetNames[0];
          filasExcelBolsa = window.XLSX.utils.sheet_to_json(workbook.Sheets[primeraHoja], {
            defval: ""
          });
          indexarExcelBolsa(filasExcelBolsa);
          const { nuevasCount, bajasCount } = ejecutarRefresh(false, "excel_bolsa");
          if (mensajeImportacion) {
            mensajeImportacion.innerHTML = `<strong>${escaparHtml(
              archivo.name
            )}</strong> aplicado sobre carga: <strong>${
              ordenesActivas.length
            }</strong> activas (${nuevasCount} nuevas, ${bajasCount} bajas), <strong>${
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
      ejecutarRefresh(false, "manual");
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
      if (previo.fechaCorte && fechaCorteInput) {
        fechaCorteInput.value = previo.fechaCorte;
      }
      if (Array.isArray(previo.filasCsvEta)) filasCsvEta = previo.filasCsvEta;
      if (Array.isArray(previo.filasExcelBolsa)) {
        filasExcelBolsa = previo.filasExcelBolsa;
        indexarExcelBolsa(filasExcelBolsa);
      }
      if (Array.isArray(previo.ordenesActivas) && previo.ordenesActivas.length) {
        ordenesActivas = previo.ordenesActivas.map((o) => ({
          ...o,
          fecha_prog_dt: o.fecha_prog_dt ? fechaCalendarioLocal(new Date(o.fecha_prog_dt)) : null
        }));
        ordenesBajasCorte = Array.isArray(previo.ordenesBajasCorte) ? previo.ordenesBajasCorte : [];
        ordenesEvaluadas = [...ordenesActivas, ...ordenesBajasCorte];
        matrizSeguimientoRows = Array.isArray(previo.matrizSeguimientoRows)
          ? previo.matrizSeguimientoRows
          : [];
        actualizarSelectorCdp();
        actualizarKPIs();
        renderizarSeguimientoRuta();
        renderizarTabla();
        if (mensajeImportacion) {
          mensajeImportacion.textContent = `Sesión conservada al actualizar (${ordenesActivas.length} órdenes).`;
        }
      } else if (filasCsvEta.length || filasExcelBolsa.length) {
        ejecutarRefresh(false, "restauracion");
      }
    } catch (_) {}
  }

  verificarSupabase();
  (function initAccesoRapido() {
    const modal = document.getElementById("pantallaAccesoUsuario");
    const segBoBtn = document.getElementById("btnPerfilSegBo");
    const oviBtn = document.getElementById("btnPerfilOviOne");
    const passBox = document.getElementById("cajaPasswordOviOne");
    const passInput = document.getElementById("inputPasswordOviOne");
    const passError = document.getElementById("errorPasswordOviOne");
    const enterOviBtn = document.getElementById("btnEntrarOviOne");
    const badgeUser = document.getElementById("badgeUsuarioActivo");

   function entrar(user) {
      try {
        sessionStorage.setItem("torre_control_usuario_activo_v1", user);
      } catch (_) {}
      if (badgeUser) badgeUser.textContent = `Usuario: ${user}`;
      if (modal) {
        modal.classList.add("hidden");
        modal.style.display = "none";
      }
    }

    if (segBoBtn) {
      segBoBtn.onclick = () => entrar("SEG BO");
    }

    if (oviBtn) {
      oviBtn.onclick = () => {
        if (passBox) passBox.classList.remove("hidden");
        if (passError) passError.classList.add("hidden");
        if (passInput) {
          passInput.value = "";
          passInput.focus();
        }
      };
    }

    if (enterOviBtn) {
      enterOviBtn.onclick = () => {
        if (inputPasswordOviOne && inputPasswordOviOne.value.trim() === "ezequiel") {
          if (errorPasswordOviOne) errorPasswordOviOne.classList.add("hidden");
          entrarComo("OviOne");
        } else if (errorPasswordOviOne) {
          errorPasswordOviOne.classList.remove("hidden");
        }
      };
    }
  })();
})();