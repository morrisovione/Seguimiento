function horaADecimal(strHora) {
    if (!strHora) return null;
    const m = String(strHora).trim().match(/^(\d{1,2}):(\d{2})/);
    if (!m) return null;
    const h = parseInt(m[1], 10) + parseInt(m[2], 10) / 60;
    return isNaN(h) ? null : h;
  }

  function renderizarSeguimientoRuta() {
    const cont = document.getElementById("timelineTecnicos");
    if (!cont) return;

    if (!ordenesEvaluadas.length) {
      cont.innerHTML = `<div class="text-xs text-slate-500 py-4 text-center">Carga un CSV de ETA para ver el avance por técnico.</div>`;
      return;
    }

    const horaInicioDia = 6;
    const horaFinDia = 20;
    const rangoHoras = horaFinDia - horaInicioDia;

    // Agrupar por cuadrilla/técnico
    const grupos = new Map();
    for (const o of ordenesEvaluadas) {
      const clave = o.cuadrilla_cdp || "SIN_ASIGNAR";
      if (!grupos.has(clave)) grupos.set(clave, []);
      grupos.get(clave).push(o);
    }

    // Incluir almuerzos desde filasCrudasCSV para mostrar su bloque en la línea de tiempo
    const almuerzosPorCdp = new Map();
    for (const f of filasCrudasCSV) {
      const tipo = String(f["Tipo Actividad"] || "").toLowerCase();
      if (tipo.includes("almuerzo")) {
        const cdp = String(f["Identificador Tecnico"] || "SIN_ASIGNAR").trim().toUpperCase();
        if (!almuerzosPorCdp.has(cdp)) almuerzosPorCdp.set(cdp, []);
        almuerzosPorCdp.get(cdp).push(f);
      }
    }

    const ahora = new Date();
    const horaActualDec = ahora.getHours() + ahora.getMinutes() / 60;
    const pctHoraActual = Math.max(0, Math.min(100, ((horaActualDec - horaInicioDia) / rangoHoras) * 100));

    const filasHtml = Array.from(grupos.entries())
      .sort((a, b) => b[1].length - a[1].length)
      .slice(0, 25)
      .map(([cdp, items]) => {
        const total = items.length;
        const iniciadas = items.filter((x) => {
          const st = (x.estado_eta || "").toLowerCase();
          return st.includes("iniciado") || st.includes("ruta") || x.alertas.includes("LISTO");
        }).length;
        const pctAvance = total > 0 ? Math.round((iniciadas / total) * 100) : 0;

        let cursorHora = 7.5;
        const bloquesOrdenes = items
          .map((ord) => {
            const hIni = horaADecimal(ord.inicio_hora) ?? cursorHora;
            const hFin = horaADecimal(ord.fin_hora) ?? Math.min(horaFinDia, hIni + 1.5);
            cursorHora = Math.min(horaFinDia - 1, hFin + 0.25);

            const leftPct = Math.max(0, Math.min(95, ((hIni - horaInicioDia) / rangoHoras) * 100));
            const widthPct = Math.max(6, Math.min(100 - leftPct, ((hFin - hIni) / rangoHoras) * 100));

            let colorClase = "bg-sky-600 text-white border-sky-700";
            if (ord.alertas.includes("CITA_VENCIDA") || ord.alertas.includes("CORCO")) {
              colorClase = "bg-red-600 text-white border-red-800";
            } else if (ord.alertas.includes("LISTO")) {
              colorClase = "bg-emerald-600 text-white border-emerald-800";
            } else if (ord.alertas.includes("0+2")) {
              colorClase = "bg-amber-500 text-slate-950 border-amber-700";
            }

            return `
              <div title="${escaparHtml(ord.orden_trabajo)} | ${escaparHtml(ord.estado_eta)} | Alertas: ${escaparHtml(ord.alertas.join(", ") || "OK")}"
                style="left:${leftPct}%; width:${widthPct}%;"
                class="absolute top-1.5 bottom-1.5 px-1.5 rounded border text-[10px] font-bold truncate flex items-center shadow-xs ${colorClase}">
                ${escaparHtml(ord.numero_solicitud || ord.orden_trabajo)}
              </div>
            `;
          })
          .join("");

        const bloquesAlmuerzo = (almuerzosPorCdp.get(cdp) || [])
          .map((alm) => {
            const hIni = horaADecimal(alm["Inicio"]) ?? 12;
            const hFin = horaADecimal(alm["Finalización"]) ?? 13;
            const leftPct = Math.max(0, Math.min(95, ((hIni - horaInicioDia) / rangoHoras) * 100));
            const widthPct = Math.max(5, Math.min(100 - leftPct, ((hFin - hIni) / rangoHoras) * 100));
            return `
              <div title="Tiempo de almuerzo"
                style="left:${leftPct}%; width:${widthPct}%;"
                class="absolute top-1.5 bottom-1.5 px-1 rounded bg-slate-300/90 text-slate-700 border border-slate-400 text-[10px] font-semibold truncate flex items-center">
                Almuerzo
              </div>
            `;
          })
          .join("");

        const tallerTag = UNIDADES_TALLER.includes(cdp)
          ? `<span class="ml-1 px-1.5 py-0.2 rounded bg-orange-100 text-orange-800 text-[10px] font-extrabold">TALLER</span>`
          : "";

        return `
          <div class="grid grid-cols-12 gap-2 items-center border border-slate-100 rounded-lg p-2 bg-slate-50/70">
            <div class="col-span-4 sm:col-span-3 pr-2">
              <div class="text-xs font-extrabold text-slate-900 truncate">${escaparHtml(cdp)}${tallerTag}</div>
              <div class="flex items-center gap-1.5 mt-1">
                <div class="flex-1 h-1.5 bg-slate-200 rounded-full overflow-hidden">
                  <div class="h-full bg-emerald-600" style="width:${pctAvance}%"></div>
                </div>
                <span class="text-[10px] font-bold text-slate-600">${iniciadas}/${total}</span>
              </div>
            </div>
            <div class="col-span-8 sm:col-span-9 relative h-8 bg-white border border-slate-200 rounded-md overflow-hidden">
              ${bloquesOrdenes}
              ${bloquesAlmuerzo}
              <div title="Hora actual" style="left:${pctHoraActual}%;" class="absolute top-0 bottom-0 w-0.5 bg-rose-600 z-10 pointer-events-none"></div>
            </div>
          </div>
        `;
      })
      .join("");

    cont.innerHTML = filasHtml;
  }