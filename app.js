const CONFIG_TIEMPOS_JDE = {
      pollRapidoMs: 55,
      pollNormalMs: 85,
      timeoutCortoMs: 3000,
      timeoutMedioMs: 8000,
      timeoutLargoMs: 15000,
      timeoutConsultaJDEMs: 45000,

      settlePantallaMs: 120,
      settleBlurCampoMs: 75,
      settleTrasLupaMs: 120,
      settleGrillaMs: 105,
      settleMenuMs: 70,
      settleCierreModalMs: 120,

      microEventoMs: 14,
      scrollPasoEsperaMs: 90,
      scrollResetEsperaMs: 85,
      scrollPasosEstimadosPorTramo: 4,
      clicsSigEstimadosPorItem: 1
    };

    const inputArchivo = document.getElementById("archivoExcel");
    const nombreArchivoEl = document.getElementById("nombreArchivoSeleccionado");
    const inputNumeroRemito = document.getElementById("inputNumeroRemito");
    const contenedorRemito4D = document.getElementById("contenedorRemito4D");
    const estadoNumeroRemito = document.getElementById("estadoNumeroRemito");
    const btnCopiarLimpio = document.getElementById("btnCopiarLimpio");
    const btnCopiarDebug = document.getElementById("btnCopiarDebug");
    const btnCopiarWU = document.getElementById("btnCopiarWU");
    const alertasEl = document.getElementById("mensajesAlerta");
    const validacionWOEl = document.getElementById("mensajesValidacionWO");
    const contenedorWOLineasEl = document.getElementById("contenedorWOLineas");
    const cuerpoTabla = document.getElementById("cuerpoTablaConsolidada");

    const modalLotes = document.getElementById("modalLotes");
    const tituloModalLotes = document.getElementById("tituloModalLotes");
    const subtituloModalLotes = document.getElementById("subtituloModalLotes");
    const cuerpoTablaLotes = document.getElementById("cuerpoTablaLotes");
    const btnCerrarModalX = document.getElementById("btnCerrarModalX");
    const btnCerrarModalPie = document.getElementById("btnCerrarModalPie");

    let ultimoConsolidado = [];
    let conteoUbicacionesExcel = {};
    let valoresWOIngresados = {};
    let modoActualGenerado = "limpio";

    inputNumeroRemito.value = "";

    function limpiarTexto(val) {
      return String(val ?? "").replace(/\s+/g, " ").trim();
    }

    // CAMBIO APLICADO: preserva el Lote EXACTAMENTE como viene del Excel (sin .trim() ni eliminar espacios)
    function limpiarLoteExacto(val) {
      return String(val ?? "");
    }

    function escapeHtml(txt) {
      return String(txt ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }

    function obtenerNumeroRemitoActual() {
      return limpiarTexto(inputNumeroRemito ? inputNumeroRemito.value : "");
    }

    function actualizarEstadoVisualRemito() {
      const remito = obtenerNumeroRemitoActual();
      const valido = remito.length > 0;
      if (contenedorRemito4D) {
        contenedorRemito4D.classList.toggle("valido", valido);
        const tieneDatos = ultimoConsolidado.length > 0 || Object.keys(conteoUbicacionesExcel).length > 0;
        const pedirAtencion = tieneDatos && !valido;
        contenedorRemito4D.style.borderColor = pedirAtencion ? "rgba(255, 77, 0, 0.55)" : "";
        contenedorRemito4D.style.background = pedirAtencion ? "rgba(255, 77, 0, 0.08)" : "";
      }
      if (estadoNumeroRemito) {
        estadoNumeroRemito.textContent = valido
          ? `Remito cargado para Ajuste / Decomiso final: "${remito}"`
          : "Ingresá el Número de Remito para habilitar la copia del script.";
      }
      return valido;
    }

    function parsearNumero(val) {
      if (typeof val === "number") return Number.isFinite(val) ? val : 0;
      const normalizado = String(val ?? "").trim().replace(",", ".");
      const num = Number(normalizado);
      return Number.isFinite(num) ? num : 0;
    }

    function redondearStock(num) {
      return Math.round((num + Number.EPSILON) * 1e6) / 1e6;
    }

    function parsearWOValida(rawVal) {
      const limpio = String(rawVal ?? "").trim();
      if (!limpio) return null;
      const num = Number(limpio);
      if (!Number.isFinite(num) || num <= 0) return null;
      return num;
    }

    function obtenerUbicacionesDelExcel(itemsConsolidados) {
      const conteosExcel = { ...conteoUbicacionesExcel };
      const conteosConsolidados = {};

      for (const item of itemsConsolidados) {
        const ubi = limpiarTexto(item["Ubicación"]);
        if (!ubi) continue;
        conteosConsolidados[ubi] = (conteosConsolidados[ubi] || 0) + 1;
        if (!(ubi in conteosExcel)) {
          conteosExcel[ubi] = 1;
        }
      }

      const ubicacionesDetectadas = Array.from(
        new Set([...Object.keys(conteosExcel), ...Object.keys(conteosConsolidados)])
      );

      return {
        conteosExcel,
        conteosConsolidados,
        ubicacionesDetectadas
      };
    }

    function renderizarTarjetasWODinamicas(itemsConsolidados) {
      const { ubicacionesDetectadas } = obtenerUbicacionesDelExcel(itemsConsolidados);

      if (!ubicacionesDetectadas.length) {
        contenedorWOLineasEl.innerHTML = `<p class="wo-vacio">Cargá un archivo Excel para mostrar las ubicaciones detectadas y pedir su WO.</p>`;
        return;
      }

      contenedorWOLineasEl.innerHTML = ubicacionesDetectadas.map((ubi, idx) => {
        const safeId = `wo_dyn_${idx}`;
        const rawGuardado = valoresWOIngresados[ubi] ?? "";
        const woValida = parsearWOValida(rawGuardado);

        return `
          <div class="wo-item ${woValida !== null ? "valida" : ""}" data-card-ubi="${escapeHtml(ubi)}">
            <div class="wo-item-top">
              <label for="${safeId}">${escapeHtml(ubi)}</label>
            </div>
            <input type="number" id="${safeId}" data-ubi="${escapeHtml(ubi)}" step="1" min="1" placeholder="Nro. WO" value="${escapeHtml(rawGuardado)}" />
            <span class="wo-estado">${woValida !== null ? `WO cargada: ${woValida}` : "Sin WO cargada"}</span>
          </div>
        `;
      }).join("");

      contenedorWOLineasEl.querySelectorAll('input[data-ubi]').forEach(inp => {
        inp.addEventListener("input", () => {
          const ubi = inp.getAttribute("data-ubi");
          valoresWOIngresados[ubi] = inp.value;
          sincronizarEstadoBotones(modoActualGenerado);
        });
      });
    }

    function obtenerWODinamicas(ubicacionesDetectadas) {
      const mapaWO = {};
      for (const ubi of ubicacionesDetectadas) {
        const raw = valoresWOIngresados[ubi] ?? "";
        mapaWO[ubi] = parsearWOValida(raw);
      }
      return mapaWO;
    }

    function evaluarValidacionWO(itemsConsolidados) {
      const { conteosExcel, conteosConsolidados, ubicacionesDetectadas } = obtenerUbicacionesDelExcel(itemsConsolidados);
      const mapaWO = obtenerWODinamicas(ubicacionesDetectadas);
      const faltantes = [];

      for (const ubic of ubicacionesDetectadas) {
        if (mapaWO[ubic] === null || mapaWO[ubic] === undefined) {
          faltantes.push(ubic);
        }
      }

      const remitoActual = obtenerNumeroRemitoActual();
      const remitoValido = remitoActual.length > 0;

      const ok =
        itemsConsolidados.length > 0 &&
        ubicacionesDetectadas.length > 0 &&
        faltantes.length === 0 &&
        remitoValido;

      return {
        ok,
        remitoActual,
        remitoValido,
        mapaWO,
        conteosExcel,
        conteosConsolidados,
        ubicacionesDetectadas,
        faltantes
      };
    }

    function actualizarEstadoVisualWO(validacion) {
      const { mapaWO, ubicacionesDetectadas } = validacion;

      for (const ubi of ubicacionesDetectadas) {
        const card = contenedorWOLineasEl.querySelector(`[data-card-ubi="${CSS.escape(ubi)}"]`);
        const estadoEl = card ? card.querySelector(".wo-estado") : null;
        const woVal = mapaWO[ubi];
        const esValida = woVal !== null && woVal !== undefined;

        if (card) {
          card.classList.toggle("valida", esValida);
          card.style.borderColor = esValida ? "" : "rgba(255, 77, 0, 0.55)";
          card.style.background = esValida ? "" : "rgba(255, 77, 0, 0.08)";
        }
        if (estadoEl) {
          estadoEl.textContent = esValida
            ? `WO cargada: ${woVal}`
            : "Sin WO cargada";
          estadoEl.style.color = esValida ? "" : "#ff4d00";
          estadoEl.style.fontWeight = esValida ? "" : "700";
        }
      }
    }

    function renderizarValidacionWO(itemsConsolidados) {
      const validacion = evaluarValidacionWO(itemsConsolidados);
      actualizarEstadoVisualWO(validacion);
      actualizarEstadoVisualRemito();
      validacionWOEl.innerHTML = "";
      return validacion;
    }

    function resetearBotonesCopiar() {
      btnCopiarLimpio.textContent = "7O Automatico";
      btnCopiarLimpio.classList.remove("copied");
      btnCopiarDebug.textContent = "7O Automatico (debug)";
      btnCopiarDebug.classList.remove("copied");
      btnCopiarWU.textContent = "Comprobacion de WU";
      btnCopiarWU.classList.remove("copied");
    }

    function mostrarAlertas(excluidos, totalFilasLeidas, totalConsolidados) {
      alertasEl.innerHTML = "";

      if (excluidos.length > 0) {
        const divErr = document.createElement("div");
        divErr.className = "alert-err";
        const detalle = excluidos
          .map(r => {
            const motivos = [];
            if (r["Estado Lote"] !== "") {
              motivos.push(`Estado Lote: "<strong>${escapeHtml(r["Estado Lote"])}</strong>"`);
            }
            if (r["Stock"] < 0) {
              motivos.push(`Cantidad negativa: <strong>${r["Stock"]}</strong>`);
            }
            return `• Ítem <strong>${escapeHtml(r["Nro. Item"])}</strong> (Ubicación: <strong>${escapeHtml(r["Ubicación"] || "-")}</strong>, Lote: <strong>${escapeHtml(r["Lote"] || "-")}</strong>) — ${motivos.join(" | ")}`;
          })
          .join("<br>");
        divErr.innerHTML = `<strong>Aviso: Se excluyeron ${excluidos.length} fila(s)</strong> (por Estado Lote distinto de vacío o cantidad negativa):<br>${detalle}`;
        alertasEl.appendChild(divErr);
      }
    }

    function abrirModalLotes(indiceGrupo) {
      const grupo = ultimoConsolidado[indiceGrupo];
      if (!grupo) return;

      const lotes = grupo._lotes || [];
      tituloModalLotes.textContent = `Lotes a procesar — Ítem ${grupo["Nro. Item"]} (${grupo["Ubicación"] || "Sin ubicación"})`;
      subtituloModalLotes.textContent = `${grupo["Descripción"]} | Stock Total: ${grupo["Stock"]} ${grupo["UM"]} | ${lotes.length} lote(s) habilitado(s)`;

      cuerpoTablaLotes.innerHTML = lotes.length
        ? lotes.map((l, idx) => `
            <tr>
              <td>${idx + 1}</td>
              <td><pre style="margin:0;font-family:inherit;white-space:pre;">${escapeHtml(l.lote || "(Sin lote)")}</pre></td>
              <td><strong>${l.stock}</strong></td>
              <td>${escapeHtml(l.um || grupo["UM"])}</td>
            </tr>
          `).join("")
        : `<tr><td colspan="4" style="color: var(--muted); text-align: center;">No hay lotes registrados para este ítem.</td></tr>`;

      modalLotes.classList.add("open");
    }

    function cerrarModalLotes() {
      modalLotes.classList.remove("open");
    }

    btnCerrarModalX.addEventListener("click", cerrarModalLotes);
    btnCerrarModalPie.addEventListener("click", cerrarModalLotes);
    modalLotes.addEventListener("click", (e) => {
      if (e.target === modalLotes) cerrarModalLotes();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && modalLotes.classList.contains("open")) {
        cerrarModalLotes();
      }
    });

    function renderizarTabla(items) {
      if (!items.length) {
        cuerpoTabla.innerHTML = `<tr><td colspan="6" style="color: var(--muted); text-align: center;">Cargá un archivo Excel para ver los datos consolidados.</td></tr>`;
        return;
      }

      cuerpoTabla.innerHTML = items.map((item, idx) => `
        <tr>
          <td>${escapeHtml(item["Nro. Item"])}</td>
          <td>${escapeHtml(item["Descripción"])}</td>
          <td><strong>${item["Stock"]}</strong></td>
          <td>${escapeHtml(item["UM"])}</td>
          <td>${escapeHtml(item["Ubicación"])}</td>
          <td><button type="button" class="btn-lotes" data-idx-lotes="${idx}">Ver Lotes (${(item._lotes || []).length})</button></td>
        </tr>
      `).join("");

      cuerpoTabla.querySelectorAll("button[data-idx-lotes]").forEach(btn => {
        btn.addEventListener("click", () => {
          const idx = Number(btn.getAttribute("data-idx-lotes"));
          abrirModalLotes(idx);
        });
      });
    }

    function construirScriptChrome(datosStockConsolidado, woPorLinea, numeroRemito, modo = "limpio") {
      const esDebug = modo === "debug";
      const esComprobacionWU = modo === "wu";

      const datosLimpiosParaScript = datosStockConsolidado.map(({ _lotes, ...resto }) => {
        const lotesPositivos = Array.isArray(_lotes) && _lotes.length > 0
          ? _lotes.map(l => ({
              "Nro. Item": resto["Nro. Item"],
              "Cantidad": Math.abs(Number(l.stock) || 0),
              "Lote": limpiarLoteExacto(l.lote || ""),
              "UM": l.um || resto["UM"] || "",
              "Ubicación": resto["Ubicación"] || ""
            }))
          : [{
              "Nro. Item": resto["Nro. Item"],
              "Cantidad": Math.abs(Number(resto["Stock"]) || 0),
              "Lote": limpiarLoteExacto(resto["Lote"] || ""),
              "UM": resto["UM"] || "",
              "Ubicación": resto["Ubicación"] || ""
            }];
        return {
          ...resto,
          "Lote": limpiarLoteExacto(resto["Lote"] || ""),
          "Lotes": lotesPositivos
        };
      });

      const detalleRetrabajos7O = datosLimpiosParaScript.flatMap(grupo =>
        (grupo["Lotes"] || []).map(l => ({
          "Nro. Item": l["Nro. Item"] || grupo["Nro. Item"],
          "Descripción": grupo["Descripción"],
          "Stock Total": grupo["Stock"],
          "Cantidad": Math.abs(Number(l["Cantidad"]) || 0),
          "Lote": limpiarLoteExacto(l["Lote"] || ""),
          "UM": l["UM"],
          "Ubicación": l["Ubicación"] || grupo["Ubicación"],
          "WO": woPorLinea[l["Ubicación"] || grupo["Ubicación"]] ?? null
        }))
      );

      const jsonEmbajado = JSON.stringify(datosLimpiosParaScript, null, 2);
      const retrabajos7OEmbajado = JSON.stringify(detalleRetrabajos7O, null, 2);
      const woEmbajado = JSON.stringify(woPorLinea, null, 2);
      const remitoEmbajado = JSON.stringify(numeroRemito || "");
      const cfgEmbajada = JSON.stringify(CONFIG_TIEMPOS_JDE, null, 2);

      return `(async function() {
    try { console.clear(); } catch (e) {}

    const MODO_DEBUG = ${esDebug ? "true" : "false"};
    const MODO_COMPROBACION_WU = ${esComprobacionWU ? "true" : "false"};
    const datosStock = ${jsonEmbajado};
    const datosRetrabajos7O = ${retrabajos7OEmbajado};
    const woPorLinea = ${woEmbajado};
    const NUMERO_DE_REMITO_4D = ${remitoEmbajado};
    const CFG = ${cfgEmbajada};

    class EjecucionDetenidaError extends Error {
        constructor(msg = "Ejecución detenida por el usuario") {
            super(msg);
            this.name = "EjecucionDetenidaError";
        }
    }

    let canceladoPorUsuario = false;
    const timeoutsActivos = new Set();
    let timerRelojHUD = null;

    function registrarTimeout(fn, ms) {
        const id = setTimeout(() => {
            timeoutsActivos.delete(id);
            fn();
        }, ms);
        timeoutsActivos.add(id);
        return id;
    }

    function limpiarTimeoutsActivos() {
        for (const id of timeoutsActivos) {
            clearTimeout(id);
        }
        timeoutsActivos.clear();
    }

    function detenerRelojHUD() {
        if (timerRelojHUD !== null) {
            clearInterval(timerRelojHUD);
            timerRelojHUD = null;
        }
    }

    function comprobarCancelacion() {
        if (canceladoPorUsuario) {
            throw new EjecucionDetenidaError();
        }
    }

    const tInicioEjecucion = performance.now();
    let maxProgresoAlcanzado = 0;

    const estadoHUD = {
        activo: true,
        finalizado: false,
        detenido: false,
        error: false,
        itemActual: 0,
        totalItems: datosStock.length,
        progresoPct: 0,
        nroItem: "-",
        ubicacion: "-",
        wo: "-",
        loteTexto: "-",
        paso: "Inicializando automatización..."
    };

    function formatoTiempoTranscurrido() {
        const segReales = Math.max(0, Math.floor((performance.now() - tInicioEjecucion) / 1000));
        const min = Math.floor(segReales / 60);
        const restoSeg = segReales % 60;
        return min > 0 ? \`\${min}m \${String(restoSeg).padStart(2, "0")}s\` : \`\${segReales}s\`;
    }

    function refrescarRelojHUD() {
        try {
            const docRoot = (window.top && window.top.document) ? window.top.document : document;
            const elTiempo = docRoot && docRoot.querySelector("#jde-runner-7o-hud #hud-tiempo");
            if (elTiempo) {
                elTiempo.textContent = \`Tiempo: \${formatoTiempoTranscurrido()}\`;
            }
        } catch (e) {}
    }

    function iniciarRelojHUD() {
        if (timerRelojHUD !== null) return;
        refrescarRelojHUD();
        timerRelojHUD = setInterval(() => {
            if (canceladoPorUsuario || estadoHUD.finalizado || estadoHUD.detenido || estadoHUD.error) {
                refrescarRelojHUD();
                detenerRelojHUD();
                return;
            }
            refrescarRelojHUD();
        }, 1000);
    }

    function calcularPorcentajeTotal(indiceItemActual, fraccionItemActual = 0) {
        const total = Math.max(1, estadoHUD.totalItems || datosStock.length || 1);
        const baseCompletados = Math.max(0, Math.min(total, indiceItemActual));
        const fracClamp = Math.max(0, Math.min(1, fraccionItemActual));
        const pct = ((baseCompletados + fracClamp) / total) * 100;
        return Math.max(0, Math.min(100, Math.round(pct)));
    }

    function actualizarProgresoMonotonico(nuevoPct) {
        const clamped = Math.max(0, Math.min(100, Math.round(Number(nuevoPct) || 0)));
        if (clamped > maxProgresoAlcanzado) {
            maxProgresoAlcanzado = clamped;
        }
        return maxProgresoAlcanzado;
    }

    function solicitarDetenerScript() {
        if (canceladoPorUsuario || estadoHUD.finalizado) return;
        canceladoPorUsuario = true;
        limpiarTimeoutsActivos();
        detenerRelojHUD();
        actualizarHUDEnPantalla({
            detenido: true,
            error: false,
            finalizado: false,
            paso: "Detenido por el usuario."
        });
        console.warn("%c[DETENIDO]%c Script cortado manualmente desde el botón Detener.", "background:#dc2626;color:#fff;font-weight:700;padding:2px 6px;border-radius:4px;", "color:#fca5a5;font-weight:600;");
    }

    function actualizarHUDEnPantalla(parcial = {}) {
        Object.assign(estadoHUD, parcial);
        if (estadoHUD.finalizado && !estadoHUD.error && !estadoHUD.detenido) {
            maxProgresoAlcanzado = 100;
            estadoHUD.progresoPct = 100;
        } else if (parcial.progresoPct !== undefined) {
            estadoHUD.progresoPct = actualizarProgresoMonotonico(parcial.progresoPct);
        } else {
            estadoHUD.progresoPct = maxProgresoAlcanzado;
        }

        try {
            const docRoot = (window.top && window.top.document) ? window.top.document : document;
            if (!docRoot || !docRoot.body) return;

            let host = docRoot.getElementById("jde-runner-7o-hud");
            if (!host) {
                host = docRoot.createElement("div");
                host.id = "jde-runner-7o-hud";
                host.style.cssText = [
                    "position: fixed",
                    "top: 16px",
                    "right: 18px",
                    "z-index: 2147483647",
                    "width: 530px",
                    "max-width: calc(100vw - 24px)",
                    "background: rgba(255, 255, 255, 0.84)",
                    "backdrop-filter: blur(18px) saturate(145%)",
                    "-webkit-backdrop-filter: blur(18px) saturate(145%)",
                    "color: #0f172a",
                    "border: 1px solid rgba(15, 23, 42, 0.1)",
                    "border-radius: 20px",
                    "box-shadow: 0 22px 44px -14px rgba(15, 23, 42, 0.14), 0 6px 16px -4px rgba(15, 23, 42, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.9)",
                    "font-family: 'Plus Jakarta Sans', -apple-system, sans-serif",
                    "overflow: hidden",
                    "transition: transform 0.35s cubic-bezier(0.16, 1, 0.3, 1), box-shadow 0.35s cubic-bezier(0.16, 1, 0.3, 1), border-color 0.25s ease"
                ].join(";");

                if (!docRoot.getElementById("jde-runner-7o-hud-styles")) {
                    const st = docRoot.createElement("style");
                    st.id = "jde-runner-7o-hud-styles";
                    st.textContent = \`
                        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;600;700&family=Plus+Jakarta+Sans:wght@500;600;700;800&family=Space+Grotesk:wght@600;700&display=swap');
                        @keyframes jdeHudPulseDot {
                            0%, 100% { transform: scale(1); opacity: 1; box-shadow: 0 0 0 0 rgba(255, 77, 0, 0.45); }
                            50% { transform: scale(1.15); opacity: 0.85; box-shadow: 0 0 0 6px rgba(255, 77, 0, 0); }
                        }
                        #jde-runner-7o-hud .hud-dot {
                            width: 8px;
                            height: 8px;
                            border-radius: 999px;
                            background: #ff4d00;
                            animation: jdeHudPulseDot 2s cubic-bezier(0.16, 1, 0.3, 1) infinite;
                            flex-shrink: 0;
                        }
                        #jde-runner-7o-hud.is-done {
                            border-color: rgba(5, 150, 105, 0.35);
                            box-shadow: 0 22px 44px -14px rgba(5, 150, 105, 0.18), inset 0 1px 0 rgba(255, 255, 255, 0.92);
                        }
                        #jde-runner-7o-hud.is-done .hud-dot {
                            background: #059669;
                            animation: none;
                        }
                        #jde-runner-7o-hud.is-error,
                        #jde-runner-7o-hud.is-stopped {
                            border-color: rgba(220, 38, 38, 0.35);
                            box-shadow: 0 22px 44px -14px rgba(220, 38, 38, 0.18), inset 0 1px 0 rgba(255, 255, 255, 0.92);
                        }
                        #jde-runner-7o-hud.is-error .hud-dot,
                        #jde-runner-7o-hud.is-stopped .hud-dot {
                            background: #dc2626;
                            animation: none;
                        }
                        #jde-runner-7o-hud .hud-progress-fill {
                            height: 100%;
                            width: 0%;
                            border-radius: 999px;
                            background: linear-gradient(90deg, #ff4d00 0%, #ff7a3d 100%);
                            box-shadow: 0 0 12px rgba(255, 77, 0, 0.32);
                            transition: width 0.35s cubic-bezier(0.16, 1, 0.3, 1);
                        }
                        #jde-runner-7o-hud.is-done .hud-progress-fill {
                            background: linear-gradient(90deg, #059669 0%, #10b981 100%);
                            box-shadow: 0 0 12px rgba(16, 185, 129, 0.3);
                        }
                        #jde-runner-7o-hud.is-error .hud-progress-fill,
                        #jde-runner-7o-hud.is-stopped .hud-progress-fill {
                            background: linear-gradient(90deg, #dc2626 0%, #ef4444 100%);
                            box-shadow: 0 0 12px rgba(239, 68, 68, 0.3);
                        }
                        #jde-runner-7o-hud #hud-btn-stop {
                            font-family: 'IBM Plex Mono', ui-monospace, monospace;
                            background: #ff4d00;
                            color: #ffffff;
                            border: 1px solid rgba(255, 255, 255, 0.35);
                            border-radius: 10px;
                            padding: 6px 14px;
                            cursor: pointer;
                            font-size: 11px;
                            font-weight: 600;
                            line-height: 1.2;
                            box-shadow: 0 8px 18px -6px rgba(255, 77, 0, 0.45), inset 0 1px 0 rgba(255, 255, 255, 0.3);
                            transition: transform 0.3s cubic-bezier(0.16, 1, 0.3, 1), background-color 0.2s ease, box-shadow 0.3s cubic-bezier(0.16, 1, 0.3, 1);
                        }
                        #jde-runner-7o-hud #hud-btn-stop:hover:not(:disabled) {
                            background: #e04300;
                            transform: translateY(-1px) scale(1.02);
                            box-shadow: 0 12px 22px -6px rgba(255, 77, 0, 0.52);
                        }
                        #jde-runner-7o-hud #hud-btn-stop:active:not(:disabled) {
                            transform: scale(0.98);
                        }
                        #jde-runner-7o-hud #hud-btn-stop:disabled {
                            opacity: 0.42;
                            cursor: not-allowed;
                            box-shadow: none;
                            transform: none;
                        }
                        #jde-runner-7o-hud .hud-ctrl-btn {
                            font-family: 'IBM Plex Mono', ui-monospace, monospace;
                            background: rgba(241, 245, 249, 0.85);
                            color: #0f172a;
                            border: 1px solid rgba(15, 23, 42, 0.12);
                            border-radius: 9px;
                            width: 24px;
                            height: 24px;
                            cursor: pointer;
                            font-size: 12px;
                            font-weight: 600;
                            line-height: 1;
                            transition: transform 0.25s cubic-bezier(0.16, 1, 0.3, 1), background-color 0.2s ease, color 0.2s ease;
                        }
                        #jde-runner-7o-hud .hud-ctrl-btn:hover {
                            background: #ff4d00;
                            color: #ffffff;
                            border-color: #ff4d00;
                            transform: scale(1.05);
                        }
                        #jde-runner-7o-hud.minimized .hud-body,
                        #jde-runner-7o-hud.minimized .hud-footer-progress {
                            display: none;
                        }
                    \`;
                    docRoot.head.appendChild(st);
                }

                host.innerHTML = \`
                    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:11px 16px;background:rgba(248, 250, 252, 0.88);color:#0f172a;border-bottom:1px solid rgba(15, 23, 42, 0.08);">
                        <div style="display:flex;align-items:center;gap:9px;min-width:0;">
                            <span class="hud-dot"></span>
                            <strong id="hud-titulo" style="font-family:'Space Grotesk','Plus Jakarta Sans',sans-serif;font-size:12.5px;font-weight:700;letter-spacing:0.04em;text-transform:uppercase;white-space:nowrap;">7O Automatico</strong>
                                                    </div>
                        <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;">
                            <button type="button" id="hud-btn-min" class="hud-ctrl-btn" title="Minimizar">−</button>
                            <button type="button" id="hud-btn-close" class="hud-ctrl-btn" title="Cerrar">×</button>
                        </div>
                    </div>
                    <div class="hud-body" style="padding:12px 16px;font-size:12.5px;display:grid;gap:9px;background:rgba(255, 255, 255, 0.55);">
                        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;color:#475569;font-family:'IBM Plex Mono',monospace;font-size:11px;font-weight:600;">
                            <span id="hud-progreso">Ítem 0 de 0</span>
                            <span id="hud-tiempo">Tiempo: 0s</span>
                        </div>
                        <div id="hud-paso" style="color:#0f172a;font-weight:700;line-height:1.35;word-break:break-word;">Inicializando...</div>
                        <div id="hud-detalle-grid" style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px;font-family:'IBM Plex Mono',monospace;font-size:11px;background:rgba(241, 245, 249, 0.78);padding:8px 10px;border-radius:12px;border:1px solid rgba(15, 23, 42, 0.08);">
                            <div style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><span style="color:#64748b;">Ítem:</span> <strong id="hud-item" style="color:#ff4d00;">-</strong></div>
                            <div style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><span style="color:#64748b;">WO:</span> <strong id="hud-wo" style="color:#0f172a;">-</strong></div>
                            <div style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><span style="color:#64748b;">Ubic:</span> <strong id="hud-ubic" style="color:#0f172a;">-</strong></div>
                            <div style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;"><span style="color:#64748b;">Lote:</span> <strong id="hud-lote" style="color:#059669;">-</strong></div>
                        </div>
                    </div>
                    <div class="hud-footer-progress" style="padding:10px 16px 12px;background:rgba(248, 250, 252, 0.78);border-top:1px solid rgba(15, 23, 42, 0.08);display:grid;gap:8px;">
                        <div style="display:flex;justify-content:space-between;align-items:center;font-family:'IBM Plex Mono',monospace;font-size:11px;color:#475569;">
                            <span style="font-weight:600;">Avance total</span>
                            <strong id="hud-pct-texto" style="color:#0f172a;font-weight:700;">0%</strong>
                        </div>
                        <div style="height:8px;width:100%;border-radius:999px;background:rgba(15, 23, 42, 0.08);border:1px solid rgba(15, 23, 42, 0.06);overflow:hidden;">
                            <div id="hud-barra-avance" class="hud-progress-fill"></div>
                        </div>
                        <div style="display:flex;justify-content:flex-end;padding-top:2px;">
                            <button type="button" id="hud-btn-stop" title="Detener script">Detener</button>
                        </div>
                    </div>
                \`;

                docRoot.body.appendChild(host);

                host.querySelector("#hud-btn-stop")?.addEventListener("click", () => {
                    solicitarDetenerScript();
                });
                host.querySelector("#hud-btn-min")?.addEventListener("click", () => {
                    host.classList.toggle("minimized");
                });
                host.querySelector("#hud-btn-close")?.addEventListener("click", () => {
                    solicitarDetenerScript();
                    host.remove();
                });
            }

            const completadoOk = Boolean(estadoHUD.finalizado && !estadoHUD.error && !estadoHUD.detenido);
            host.classList.toggle("is-done", completadoOk);
            host.classList.toggle("is-error", Boolean(estadoHUD.error));
            host.classList.toggle("is-stopped", Boolean(estadoHUD.detenido));

            const elTitulo = host.querySelector("#hud-titulo");
            const elProgreso = host.querySelector("#hud-progreso");
            const elTiempo = host.querySelector("#hud-tiempo");
            const elPaso = host.querySelector("#hud-paso");
            const elDetalleGrid = host.querySelector("#hud-detalle-grid");
            const elItem = host.querySelector("#hud-item");
            const elWO = host.querySelector("#hud-wo");
            const elUbic = host.querySelector("#hud-ubic");
            const elLote = host.querySelector("#hud-lote");
            const elBtnStop = host.querySelector("#hud-btn-stop");
            const elPctTexto = host.querySelector("#hud-pct-texto");
            const elBarraAvance = host.querySelector("#hud-barra-avance");

            const pctSeguro = Math.max(0, Math.min(100, Number(estadoHUD.progresoPct) || 0));

            if (elDetalleGrid) {
                elDetalleGrid.style.display = completadoOk ? "none" : "grid";
            }

            if (elBtnStop) {
                elBtnStop.disabled = Boolean(canceladoPorUsuario || estadoHUD.finalizado);
            }
            if (elTitulo) {
                elTitulo.textContent = MODO_COMPROBACION_WU ? "Comprobacion WU" : "7O Automatico";
            }
            if (elProgreso) {
                elProgreso.textContent = \`Ítem \${estadoHUD.itemActual} de \${estadoHUD.totalItems}\`;
            }
            if (elTiempo) {
                elTiempo.textContent = \`Tiempo: \${formatoTiempoTranscurrido()}\`;
            }
            if (elPaso) elPaso.textContent = estadoHUD.paso;
            if (elItem) elItem.textContent = estadoHUD.nroItem || "-";
            if (elWO) elWO.textContent = estadoHUD.wo || "-";
            if (elUbic) elUbic.textContent = estadoHUD.ubicacion || "-";
            if (elLote) elLote.textContent = estadoHUD.loteTexto || "-";
            if (elPctTexto) elPctTexto.textContent = \`\${pctSeguro}%\`;
            if (elBarraAvance) elBarraAvance.style.width = \`\${pctSeguro}%\`;

            if (!estadoHUD.finalizado && !estadoHUD.detenido && !estadoHUD.error && !canceladoPorUsuario) {
                iniciarRelojHUD();
            } else {
                detenerRelojHUD();
            }
        } catch (e) {}
    }

    const estiloBadgeLimpio = "background:#0ea5e9;color:#ffffff;font-weight:700;padding:2px 6px;border-radius:4px;";
    const estiloLoteLimpio = "background:#16a34a;color:#ffffff;font-weight:700;padding:2px 6px;border-radius:4px;";
    const estiloPasoLimpio = "color:#38bdf8;font-weight:600;";
    const estiloOkLimpio = "color:#4ade80;font-weight:700;";

    function logLimpio(etiqueta, mensaje, detalle = "") {
        if (MODO_DEBUG || canceladoPorUsuario) return;
        const sufijo = detalle ? \` · \${detalle}\` : "";
        console.log(\`%c7O%c %c\${etiqueta}%c \${mensaje}\${sufijo}\`, estiloBadgeLimpio, "", estiloPasoLimpio, "");
    }

    function logLote(msg) {
        if (canceladoPorUsuario) return;
        if (!MODO_DEBUG) {
            console.log(\`%cLOTE%c \${msg}\`, estiloLoteLimpio, "color:#dcfce7;font-weight:500;");
        } else {
            console.log(\`%c[LOTE · \${formatoTiempoTranscurrido()}]%c \${msg}\`, "background:#15803d;color:#fff;padding:2px 6px;border-radius:4px;font-weight:700;", "");
        }
    }

    function logDebug(msg, extra) {
        if (!MODO_DEBUG || canceladoPorUsuario) return;
        const prefijo = \`%c[DEBUG · \${formatoTiempoTranscurrido()}]%c \${msg}\`;
        const estilos = ["background:#7c3aed;color:#ffffff;font-weight:700;padding:2px 6px;border-radius:4px;", "color:#e2e8f0;"];
        if (extra !== undefined) {
            console.log(prefijo, ...estilos, extra);
        } else {
            console.log(prefijo, ...estilos);
        }
    }

    function warnDebug(msg, extra) {
        if (!MODO_DEBUG || canceladoPorUsuario) return;
        const prefijo = \`%c[DEBUG AVISO · \${formatoTiempoTranscurrido()}]%c \${msg}\`;
        const estilos = ["background:#d97706;color:#ffffff;font-weight:700;padding:2px 6px;border-radius:4px;", "color:#fde68a;"];
        if (extra !== undefined) {
            console.warn(prefijo, ...estilos, extra);
        } else {
            console.warn(prefijo, ...estilos);
        }
    }

    function asegurarSheetJSYExportarExcelSinWU(registrosSinWU) {
        if (!Array.isArray(registrosSinWU) || registrosSinWU.length === 0) return;

        const filasExcel = registrosSinWU.map(r => ({
            "Ítem Consolidado": r.nroItemPadre || "",
            "Ubicación": r.ubicacion || "",
            "WO": r.wo ?? "",
            "Código 5030 sin WU": r.codigo || "",
            "Descripción": r.descripcion || "",
            "UM": r.um || "",
            "Estado WU": "Sin WU del año en curso",
            "Motivo": r.motivo || "No posee WU vigente en el año actual"
        }));

        const triggerDescarga = (libXLSX) => {
            try {
                const wb = libXLSX.utils.book_new();
                const ws = libXLSX.utils.json_to_sheet(filasExcel);
                libXLSX.utils.book_append_sheet(wb, ws, "Sin_WU");
                const fechaStr = new Date().toISOString().slice(0, 10);
                libXLSX.writeFile(wb, \`Codigos_Sin_WU_\${fechaStr}.xlsx\`);
                console.log(\`%c[EXCEL]%c Generado archivo Codigos_Sin_WU_\${fechaStr}.xlsx con \${filasExcel.length} registro(s).\`, "background:#0284c7;color:#fff;font-weight:700;padding:2px 6px;border-radius:4px;", "color:#7dd3fc;font-weight:600;");
            } catch (err) {
                console.error("Error al exportar Excel de códigos sin WU:", err);
            }
        };

        if (window.XLSX && window.XLSX.utils && window.XLSX.writeFile) {
            triggerDescarga(window.XLSX);
            return;
        }

        try {
            const docRoot = (window.top && window.top.document) ? window.top.document : document;
            const scriptEl = docRoot.createElement("script");
            scriptEl.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
            scriptEl.onload = () => {
                if (window.XLSX) triggerDescarga(window.XLSX);
            };
            scriptEl.onerror = () => {
                console.warn("No se pudo cargar SheetJS desde CDN; se guarda el JSON en localStorage/window como respaldo.");
            };
            docRoot.head.appendChild(scriptEl);
        } catch (e) {}
    }

    try {
        actualizarHUDEnPantalla({ paso: "Validando WO, Remito y preparando datos...", progresoPct: 0 });
        logLimpio("INICIO", \`Ejecutando automatización para \${datosStock.length} ítem(s) consolidado(s)\`);

        if (!NUMERO_DE_REMITO_4D || !String(NUMERO_DE_REMITO_4D).trim()) {
            actualizarHUDEnPantalla({ error: true, paso: "Falta Número de Remito obligatorio." });
            console.error("[VALIDACIÓN REMITO] Falta Número de Remito obligatorio. Ejecución detenida.");
            return;
        }

        function obtenerWOAsignadaPorUbicacion(ubicacion) {
            const ubiLimpia = String(ubicacion ?? "").trim();
            if (!ubiLimpia) return null;
            const wo = woPorLinea[ubiLimpia];
            return typeof wo === "number" && Number.isFinite(wo) && wo > 0 ? wo : null;
        }

        for (const item of datosStock) {
            const ubi = String(item["Ubicación"] ?? "").trim();
            const woAsignada = obtenerWOAsignadaPorUbicacion(ubi);
            if (!woAsignada) {
                actualizarHUDEnPantalla({ error: true, paso: \`Falta WO válida para ubicación "\${ubi || "(vacía)"}"\` });
                console.error(\`[VALIDACIÓN WO] Falta WO válida para la ubicación "\${ubi || "(vacía)"}". Ejecución detenida.\`);
                return;
            }
        }

        const jsonString = JSON.stringify(datosStock, null, 2);
        const retrabajos7OString = JSON.stringify(datosRetrabajos7O, null, 2);
        localStorage.setItem("json_stock_jde", jsonString);
        localStorage.setItem("json_retrabajos_7o_jde", retrabajos7OString);
        localStorage.setItem("json_wo_lineas_jde", JSON.stringify(woPorLinea, null, 2));
        window.datosStockJDE = datosStock;
        window.datosRetrabajos7OJDE = datosRetrabajos7O;
        window.woPorLineaJDE = woPorLinea;
        window.numeroRemitoDecomiso4D = NUMERO_DE_REMITO_4D;

        const sucursalValor = "0348";
        const SUCURSAL_4D = "0348";

        const lotesDECAsignadosPor5030 = {};
        const colaDecomiso4D = [];

        function formatearLoteConDEC(loteRaw) {
            return limpiarLoteExacto(loteRaw);
        }

        function construirClave5030(codigo5030, ubicacion, nroItemPadre = "") {
            const cod = limpiarTexto(codigo5030);
            const ubi = limpiarTexto(ubicacion);
            const padre = limpiarTexto(nroItemPadre);
            return padre ? \`\${padre}||\${ubi}||\${cod}\` : \`\${ubi}||\${cod}\`;
        }

        function guardarLoteDECEn5030(codigo5030, ubicacion, loteDEC, nroItemPadre = "", wo = null) {
            const cod = limpiarTexto(codigo5030);
            if (!cod || !cod.startsWith("5030")) return "";
            const loteFormateado = formatearLoteConDEC(loteDEC);
            if (!loteFormateado) return "";

            const ubi = limpiarTexto(ubicacion);
            const padre = limpiarTexto(nroItemPadre);
            const registro = {
                codigo5030: cod,
                ubicacion: ubi,
                nroItemPadre: padre,
                wo: wo ?? obtenerWOAsignadaPorUbicacion(ubi) ?? null,
                loteDEC: loteFormateado,
                actualizadoEn: new Date().toISOString()
            };

            if (padre) {
                lotesDECAsignadosPor5030[construirClave5030(cod, ubi, padre)] = registro;
            }
            lotesDECAsignadosPor5030[construirClave5030(cod, ubi, "")] = registro;
            lotesDECAsignadosPor5030[\`cod||\${cod}\`] = registro;

            window.lotesDEC5030JDE = lotesDECAsignadosPor5030;
            try {
                localStorage.setItem("json_lotes_dec_5030_jde", JSON.stringify(lotesDECAsignadosPor5030, null, 2));
            } catch (e) {}

            for (const reg4D of colaDecomiso4D) {
                const coincideCodigo = limpiarTexto(reg4D.numeroArticulo) === cod;
                const coincideUbi = !ubi || limpiarTexto(reg4D.ubicacion) === ubi;
                const coincidePadre = !padre || !reg4D.nroItemPadre || limpiarTexto(reg4D.nroItemPadre) === padre;
                if (coincideCodigo && coincideUbi && coincidePadre) {
                    reg4D.numeroLoteSerie = loteFormateado;
                    reg4D.loteDEC = loteFormateado;
                }
            }

            try {
                localStorage.setItem("json_decomiso_4d_jde", JSON.stringify(colaDecomiso4D, null, 2));
            } catch (e) {}
            window.datosDecomiso4DJDE = colaDecomiso4D;

            return loteFormateado;
        }

        function obtenerLoteDECGuardadoPara5030(codigo5030, ubicacion, nroItemPadre = "", fallbackLote = "") {
            const cod = limpiarTexto(codigo5030);
            const ubi = limpiarTexto(ubicacion);
            const padre = limpiarTexto(nroItemPadre);

            const candidato =
                (padre && lotesDECAsignadosPor5030[construirClave5030(cod, ubi, padre)]) ||
                lotesDECAsignadosPor5030[construirClave5030(cod, ubi, "")] ||
                lotesDECAsignadosPor5030[\`cod||\${cod}\`] ||
                null;

            if (candidato && limpiarLoteExacto(candidato.loteDEC)) {
                return formatearLoteConDEC(candidato.loteDEC);
            }
            return formatearLoteConDEC(fallbackLote);
        }

        function registrarEnColaDecomiso4D({ numeroArticulo, cantidad, um, ubicacion, numeroLoteSerie, nroItemPadre = "", wo = null }) {
            const artLimpio = limpiarTexto(numeroArticulo);
            if (!artLimpio || !artLimpio.startsWith("5030")) return;

            const ubiLimpia = limpiarTexto(ubicacion);
            const umLimpia = limpiarTexto(um);
            const padreLimpio = limpiarTexto(nroItemPadre);
            const loteDECRescatado = obtenerLoteDECGuardadoPara5030(artLimpio, ubiLimpia, padreLimpio, numeroLoteSerie);
            const cantNegativa = convertirANegativoTexto(cantidad);

            const existenteIdx = colaDecomiso4D.findIndex(r =>
                limpiarTexto(r.numeroArticulo) === artLimpio &&
                limpiarTexto(r.ubicacion) === ubiLimpia &&
                limpiarTexto(r.nroItemPadre || "") === padreLimpio &&
                limpiarLoteExacto(r.numeroLoteSerie || "") === loteDECRescatado
            );

            const payload = {
                numeroArticulo: artLimpio,
                cantidad: cantNegativa,
                um: umLimpia,
                ubicacion: ubiLimpia,
                numeroLoteSerie: loteDECRescatado,
                loteDEC: loteDECRescatado,
                nroItemPadre: padreLimpio,
                wo: wo ?? obtenerWOAsignadaPorUbicacion(ubiLimpia) ?? null
            };

            if (existenteIdx >= 0) {
                colaDecomiso4D[existenteIdx] = { ...colaDecomiso4D[existenteIdx], ...payload };
            } else {
                colaDecomiso4D.push(payload);
            }

            try {
                localStorage.setItem("json_decomiso_4d_jde", JSON.stringify(colaDecomiso4D, null, 2));
            } catch (e) {}
            window.datosDecomiso4DJDE = colaDecomiso4D;
        }

        function esperar(ms) {
            comprobarCancelacion();
            return new Promise((resolve, reject) => {
                registrarTimeout(() => {
                    if (canceladoPorUsuario) {
                        reject(new EjecucionDetenidaError());
                    } else {
                        resolve();
                    }
                }, ms);
            });
        }

        function obtenerVentanasAccesibles() {
            const ventanas = [];
            const vistas = new Set();

            function agregarVentana(win) {
                if (!win || vistas.has(win)) return;
                vistas.add(win);
                ventanas.push(win);

                try {
                    const doc = win.document;
                    if (!doc) return;
                    const frames = doc.querySelectorAll("iframe, frame");
                    for (const frame of frames) {
                        try {
                            if (frame.contentWindow) {
                                agregarVentana(frame.contentWindow);
                            }
                        } catch (e) {}
                    }
                } catch (e) {}
            }

            agregarVentana(window);
            try { agregarVentana(window.parent); } catch (e) {}
            try { agregarVentana(window.top); } catch (e) {}

            return ventanas;
        }

        function buscarEnTodasLasVentanas(buscadorFn) {
            const ventanas = obtenerVentanasAccesibles();
            for (const win of ventanas) {
                try {
                    const doc = win.document;
                    if (!doc) continue;
                    const res = buscadorFn(doc, win);
                    if (res) return res;
                } catch (e) {}
            }
            return null;
        }

        function esElementoVisible(el) {
            if (!el) return false;
            const win = (el.ownerDocument && el.ownerDocument.defaultView) || window;
            const style = win.getComputedStyle ? win.getComputedStyle(el) : null;
            if (style && (style.display === "none" || style.visibility === "hidden" || parseFloat(style.opacity || "1") === 0)) {
                return false;
            }
            if (el.offsetParent === null && (!style || style.position !== "fixed")) {
                const rect = el.getBoundingClientRect ? el.getBoundingClientRect() : null;
                if (!rect || (rect.width === 0 && rect.height === 0)) {
                    return false;
                }
            }
            let padre = el.parentElement;
            while (padre) {
                const pStyle = win.getComputedStyle ? win.getComputedStyle(padre) : null;
                if (pStyle && (pStyle.display === "none" || pStyle.visibility === "hidden")) {
                    return false;
                }
                padre = padre.parentElement;
            }
            return true;
        }

        function jdeEstaOcupado() {
            return !!buscarEnTodasLasVentanas((doc, win) => {
                const loaders = doc.querySelectorAll(
                    '#jdeWaitDiv, .jdeWait, #waitDiv, [id*="pleaseWait"], [id*="PleaseWait"], .loadingOverlay'
                );
                for (const ld of loaders) {
                    if (esElementoVisible(ld)) return ld;
                }
                if (doc.body && doc.body.style && doc.body.style.cursor === "wait") {
                    return doc.body;
                }
                if (win.JDE_BUSY === true || win.isBusy === true) {
                    return doc.body || true;
                }
                return null;
            });
        }

        function esperarCondicion(condicionFn, {
            timeoutMs = CFG.timeoutMedioMs,
            intervaloMs = CFG.pollNormalMs,
            settleMs = 0,
            ignorarOcupado = false
        } = {}) {
            comprobarCancelacion();
            return new Promise((resolve, reject) => {
                const inicio = performance.now();
                let settledTimer = null;

                function cancelarSettle() {
                    if (settledTimer) {
                        clearTimeout(settledTimer);
                        timeoutsActivos.delete(settledTimer);
                        settledTimer = null;
                    }
                }

                function evaluar() {
                    if (canceladoPorUsuario) {
                        cancelarSettle();
                        reject(new EjecucionDetenidaError());
                        return;
                    }

                    if (!ignorarOcupado && jdeEstaOcupado()) {
                        cancelarSettle();
                        if (performance.now() - inicio >= timeoutMs) {
                            resolve(null);
                            return;
                        }
                        registrarTimeout(evaluar, intervaloMs);
                        return;
                    }

                    let res = null;
                    try {
                        res = buscarEnTodasLasVentanas((doc, win) => condicionFn(doc, win));
                    } catch (e) {
                        res = null;
                    }

                    if (res) {
                        if (settleMs > 0) {
                            if (!settledTimer) {
                                settledTimer = registrarTimeout(() => {
                                    settledTimer = null;
                                    if (canceladoPorUsuario) {
                                        reject(new EjecucionDetenidaError());
                                        return;
                                    }
                                    let recheck = null;
                                    try {
                                        recheck = buscarEnTodasLasVentanas((doc, win) => condicionFn(doc, win));
                                    } catch (e) {}
                                    if (recheck && (ignorarOcupado || !jdeEstaOcupado())) {
                                        resolve(recheck);
                                    } else {
                                        evaluar();
                                    }
                                }, settleMs);
                            }
                        } else {
                            resolve(res);
                        }
                        return;
                    }

                    cancelarSettle();

                    if (performance.now() - inicio >= timeoutMs) {
                        resolve(null);
                        return;
                    }

                    registrarTimeout(evaluar, intervaloMs);
                }

                evaluar();
            });
        }

        function esperarElementoVisible(selectorOrFn, opciones = {}) {
            return esperarCondicion((doc, win) => {
                if (typeof selectorOrFn === "function") {
                    return selectorOrFn(doc, win);
                }
                const el = doc.querySelector(selectorOrFn);
                if (el && esElementoVisible(el) && !el.disabled) {
                    return { el, elemento: el, win };
                }
                return null;
            }, opciones);
        }

        function esperarDesaparicionElemento(buscarFn, {
            timeoutMs = CFG.timeoutCortoMs,
            intervaloMs = CFG.pollRapidoMs,
            settleMs = CFG.settleCierreModalMs
        } = {}) {
            comprobarCancelacion();
            return new Promise((resolve, reject) => {
                const inicio = performance.now();
                let settledTimer = null;

                function revisar() {
                    if (canceladoPorUsuario) {
                        if (settledTimer) {
                            clearTimeout(settledTimer);
                            timeoutsActivos.delete(settledTimer);
                        }
                        reject(new EjecucionDetenidaError());
                        return;
                    }

                    const siguePresente = !!buscarFn();
                    if (!siguePresente && !jdeEstaOcupado()) {
                        if (settleMs > 0) {
                            if (!settledTimer) {
                                settledTimer = registrarTimeout(() => {
                                    settledTimer = null;
                                    if (canceladoPorUsuario) {
                                        reject(new EjecucionDetenidaError());
                                        return;
                                    }
                                    if (!buscarFn()) {
                                        resolve(true);
                                    } else {
                                        revisar();
                                    }
                                }, settleMs);
                            }
                        } else {
                            resolve(true);
                        }
                        return;
                    }

                    if (settledTimer) {
                        clearTimeout(settledTimer);
                        timeoutsActivos.delete(settledTimer);
                        settledTimer = null;
                    }

                    if (performance.now() - inicio >= timeoutMs) {
                        resolve(false);
                        return;
                    }

                    registrarTimeout(revisar, intervaloMs);
                }

                revisar();
            });
        }

        async function dispararClicIzquierdoElemento(elemento, win) {
            comprobarCancelacion();
            if (!elemento) return;
            const targetWin = win || (elemento.ownerDocument && elemento.ownerDocument.defaultView) || window;
            const rect = elemento.getBoundingClientRect ? elemento.getBoundingClientRect() : null;
            const clientX = rect && rect.width > 0 ? Math.round(rect.left + rect.width / 2) : 120;
            const clientY = rect && rect.height > 0 ? Math.round(rect.top + rect.height / 2) : 120;

            if (typeof elemento.focus === "function") {
                try { elemento.focus(); } catch (e) {}
            }
            await esperar(CFG.microEventoMs);

            for (const tipoEvento of ["mouseover", "mousemove", "mousedown"]) {
                elemento.dispatchEvent(new targetWin.MouseEvent(tipoEvento, {
                    view: targetWin,
                    bubbles: true,
                    cancelable: true,
                    button: 0,
                    buttons: 1,
                    clientX,
                    clientY
                }));
                await esperar(CFG.microEventoMs);
            }

            for (const tipoEvento of ["mouseup", "click"]) {
                elemento.dispatchEvent(new targetWin.MouseEvent(tipoEvento, {
                    view: targetWin,
                    bubbles: true,
                    cancelable: true,
                    button: 0,
                    buttons: 0,
                    clientX,
                    clientY
                }));
                await esperar(CFG.microEventoMs);
            }

            if (typeof elemento.click === "function") {
                try { elemento.click(); } catch (e) {}
            }
            await esperar(CFG.microEventoMs * 2);
        }

        async function dispararClicDerechoElemento(elemento, win) {
            comprobarCancelacion();
            if (!elemento) return false;
            const targetWin = win || (elemento.ownerDocument && elemento.ownerDocument.defaultView) || window;
            const rect = elemento.getBoundingClientRect ? elemento.getBoundingClientRect() : null;
            const clientX = rect && rect.width > 0 ? Math.round(rect.left + rect.width / 2) : 120;
            const clientY = rect && rect.height > 0 ? Math.round(rect.top + rect.height / 2) : 120;

            if (typeof elemento.focus === "function") {
                try { elemento.focus(); } catch (e) {}
            }
            await esperar(CFG.microEventoMs);

            const baseInit = {
                view: targetWin,
                bubbles: true,
                cancelable: true,
                button: 2,
                buttons: 2,
                clientX,
                clientY
            };

            elemento.dispatchEvent(new targetWin.MouseEvent("mousedown", baseInit));
            await esperar(CFG.microEventoMs);

            elemento.dispatchEvent(new targetWin.MouseEvent("contextmenu", {
                ...baseInit,
                which: 3
            }));
            await esperar(CFG.microEventoMs);

            elemento.dispatchEvent(new targetWin.MouseEvent("mouseup", {
                ...baseInit,
                buttons: 0
            }));
            await esperar(CFG.settleMenuMs);
            await esperar(200);
            return true;
        }

        async function limpiarMenusYSeleccionesColgadas() {
            comprobarCancelacion();
            buscarEnTodasLasVentanas((doc) => {
                const checkboxesMarcados = Array.from(doc.querySelectorAll('td.JSSelectGrid[colindex="-1"] input[type="checkbox"]:checked'));
                for (const cb of checkboxesMarcados) {
                    try {
                        cb.checked = false;
                        cb.dispatchEvent(new Event("change", { bubbles: true, cancelable: true }));
                    } catch (e) {}
                }
                const menusAbiertos = Array.from(doc.querySelectorAll('div[id$="hc_Row_Exit"], div.MenuDropdownBack'));
                for (const menu of menusAbiertos) {
                    try {
                        menu.style.display = "none";
                    } catch (e) {}
                }
                return null;
            });
            await esperar(30);
        }

        async function asignarValorJDE(inputEl, win, valor, dispararEnter = true) {
            comprobarCancelacion();
            inputEl.focus();
            await esperar(CFG.microEventoMs);

            inputEl.value = "";
            inputEl.dispatchEvent(new Event("input", { bubbles: true, cancelable: true }));
            await esperar(CFG.microEventoMs);

            inputEl.value = valor;

            const eventos = dispararEnter
                ? ["keydown", "keypress", "input", "keyup", "change"]
                : ["keydown", "input", "keyup", "change"];

            for (const tipoEvento of eventos) {
                const evento = tipoEvento.startsWith("key")
                    ? new KeyboardEvent(tipoEvento, {
                        key: dispararEnter ? "Enter" : "Tab",
                        keyCode: dispararEnter ? 13 : 9,
                        which: dispararEnter ? 13 : 9,
                        view: win,
                        bubbles: true,
                        cancelable: true
                    })
                    : new Event(tipoEvento, { bubbles: true, cancelable: true });
                inputEl.dispatchEvent(evento);
                await esperar(CFG.microEventoMs);
            }

            inputEl.dispatchEvent(new FocusEvent("blur", { bubbles: true, cancelable: true }));
            await esperar(CFG.settleBlurCampoMs);
        }

        async function hacerClicEnLupa() {
            comprobarCancelacion();
            logDebug("Buscando botón Lupa (#hc_Find)...");
            const hallazgoLupa = await esperarElementoVisible('#hc_Find, img[name="hc_Find"]', {
                timeoutMs: CFG.timeoutCortoMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 30
            });

            if (!hallazgoLupa) {
                console.error('No se encontró el botón de buscar (lupa #hc_Find).');
                return false;
            }

            const imgLupa = hallazgoLupa.elemento;
            const enlacePadre = imgLupa.closest("a") || imgLupa;
            const win = hallazgoLupa.win;

            await dispararClicIzquierdoElemento(imgLupa, win);

            if (enlacePadre !== imgLupa) {
                await dispararClicIzquierdoElemento(enlacePadre, win);
            }

            const evEnter = new KeyboardEvent("keydown", {
                key: "Enter",
                code: "Enter",
                keyCode: 13,
                which: 13,
                view: win,
                bubbles: true,
                cancelable: true
            });
            enlacePadre.dispatchEvent(evEnter);
            await esperar(CFG.microEventoMs * 2);

            const attrOnclick = imgLupa.getAttribute("onclick");
            if (attrOnclick) {
                try {
                    const codigoLimpio = attrOnclick.replace(/^javascript:/i, "");
                    const fn = new win.Function("event", codigoLimpio);
                    fn.call(imgLupa, new win.Event("click", { bubbles: true, cancelable: true }));
                } catch (err) {
                    warnDebug("No se pudo invocar onclick directamente:", err);
                }
            }

            await esperar(CFG.settleTrasLupaMs);
            logDebug("Clic en Lupa ejecutado.");
            return true;
        }

        function buscarBotonSiguiente() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const candidatos = [
                    doc.querySelector('img#jdehtmlGridDown0_1, img[name="jdehtmlGridDown0_1"]'),
                    doc.querySelector('a#NEXT0_1, [id^="jdehtmlGridDown"], [name^="jdehtmlGridDown"]'),
                    doc.querySelector('img[src*="/grid/next_ena"], img[title="Sig"], img[alt="Sig"]')
                ];

                for (const el of candidatos) {
                    if (el && esElementoVisible(el)) {
                        const enlace = el.closest("a") || el;
                        if (esElementoVisible(enlace)) {
                            return { elemento: el, enlace, win };
                        }
                    }
                }
                return null;
            });
        }

        function obtenerTextoRangoActual() {
            const hallazgo = buscarEnTodasLasVentanas((doc) => {
                const el = doc.querySelector('#GridLabel0_1\\.RowNumber, [id*="RowNumber"]');
                return el ? limpiarTexto(el.innerText || el.textContent) : null;
            });
            return hallazgo || "";
        }

        function limpiarTexto(txt) {
            return String(txt ?? "").replace(/\\s+/g, " ").trim();
        }

        // CAMBIO APLICADO: preserva el Lote EXACTAMENTE como viene del Excel (sin .trim())
        function limpiarLoteExacto(txt) {
            return String(txt ?? "");
        }

        function normalizarDecimalTexto(valor) {
            const limpio = limpiarTexto(valor).replace(",", ".");
            if (!limpio) return "";
            if (limpio.startsWith(".")) return "0" + limpio;
            if (limpio.startsWith("-.")) return "-0." + limpio.slice(2);
            if (limpio.startsWith("+.")) return "+0." + limpio.slice(2);
            return limpio;
        }

        function convertirANegativoTexto(valor) {
            const limpio = normalizarDecimalTexto(valor);
            if (!limpio) return "";
            if (limpio.endsWith("-")) return "-" + limpio.slice(0, -1).trim();
            if (limpio.startsWith("-")) return limpio;
            if (limpio.startsWith("+")) return "-" + limpio.slice(1).trim();
            return "-" + limpio;
        }

        function convertirAPositivoTexto(valor) {
            const limpio = normalizarDecimalTexto(valor);
            if (!limpio) return "";
            if (limpio.endsWith("-")) return limpio.slice(0, -1).trim();
            if (limpio.startsWith("-") || limpio.startsWith("+")) return limpio.slice(1).trim();
            return limpio;
        }

        function convertirCantidadAPositivoNumero(cantRaw) {
            if (cantRaw === null || cantRaw === undefined || cantRaw === "") return null;
            const limpio = String(cantRaw)
                .replace(/\\s+/g, "")
                .replace(/,(?=\\d{3}(?:,|$))/g, "")
                .replace(",", ".");
            const num = Number(limpio);
            if (Number.isNaN(num)) return null;
            return Math.abs(num);
        }

        function pareceNumeroCantidad(txt) {
            const limpio = limpiarTexto(txt).replace(",", ".");
            if (!limpio) return false;
            return /^[+-]?(?:\\d+(?:\\.\\d+)?|\\.\\d+)[+-]?$/.test(limpio);
        }

        function obtenerTextoCelda(td) {
            if (!td) return "";
            const inputs = Array.from(td.querySelectorAll('input:not([type="checkbox"]):not([type="hidden"])'));
            for (const inp of inputs) {
                const v = limpiarTexto(inp.value);
                if (v !== "") return v;
            }
            const candidatosTexto = Array.from(td.querySelectorAll("div, span, nobr, a"));
            for (const el of candidatosTexto) {
                if (el.querySelector("div, span, nobr, a, input")) continue;
                const t = limpiarTexto(el.innerText || el.textContent);
                if (t !== "") return t;
            }
            return limpiarTexto(td.innerText || td.textContent);
        }

        function resolverCantidadEnFila(mapaPorColindex, umColIdx) {
            const col9 = limpiarTexto(mapaPorColindex[9] ?? "");
            if (pareceNumeroCantidad(col9)) return col9;

            const candidatosIdx = [10, 11, 12, 8, 13, 7, 6, 5, 4];
            for (const idx of candidatosIdx) {
                if (idx === umColIdx) continue;
                const val = limpiarTexto(mapaPorColindex[idx] ?? "");
                if (pareceNumeroCantidad(val)) return val;
            }

            return col9 !== "" ? col9 : "";
        }

        function extraerFilasActualesEnMapa(mapaFilas, ubicacionBase, woLinea) {
            buscarEnTodasLasVentanas((doc) => {
                const subtablas = Array.from(doc.querySelectorAll('table[id^="jdeGridData0_1."]'));
                for (const subtabla of subtablas) {
                    if (!/^jdeGridData0_1\\.\\d+$/.test(subtabla.id)) continue;

                    const celdasColindex = Array.from(subtabla.querySelectorAll("td[colindex]"));
                    const mapaPorColindex = {};
                    for (const td of celdasColindex) {
                        const colIdx = parseInt(td.getAttribute("colindex"), 10);
                        if (!Number.isNaN(colIdx) && colIdx >= 0) {
                            mapaPorColindex[colIdx] = obtenerTextoCelda(td);
                        }
                    }

                    const nivel = limpiarTexto(mapaPorColindex[0] ?? "");
                    const nroArticulo2 = limpiarTexto(mapaPorColindex[1] ?? "");
                    const descripcion = limpiarTexto(mapaPorColindex[2] ?? "");
                    const um = limpiarTexto(mapaPorColindex[14] ?? mapaPorColindex[15] ?? mapaPorColindex[13] ?? "");
                    const cantidadTotalRaw = resolverCantidadEnFila(mapaPorColindex, 14);

                    if (nivel !== "1") continue;

                    const esFilaEspuria =
                        nroArticulo2 === "1" &&
                        descripcion === "2" &&
                        limpiarTexto(mapaPorColindex[10] ?? "") === "3" &&
                        um === "4";

                    if (!esFilaEspuria && (nroArticulo2 !== "" || descripcion !== "")) {
                        const idxNum = parseInt(subtabla.id.split(".")[1], 10);
                        const baseIdx = !Number.isNaN(idxNum) ? idxNum : mapaFilas.size;
                        const clave = \`fila_\${baseIdx}_\${nroArticulo2}_\${um}\`;

                        mapaFilas.set(clave, {
                            "2º nº artículo": nroArticulo2,
                            "Descripción": descripcion,
                            "Cantidad total": convertirANegativoTexto(cantidadTotalRaw),
                            "Cantidad total positiva": convertirAPositivoTexto(cantidadTotalRaw),
                            "UM": um,
                            "Lote": "",
                            "Ubicación": ubicacionBase,
                            "WO": woLinea,
                            _indice: baseIdx
                        });
                    }
                }
                return null;
            });
        }

        function buscarDivScrollGrilla() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const el = doc.querySelector('div#jdeGridBack0_1, div.JSGridBack[gridid="0_1"], div.JSGridBack');
                return el && esElementoVisible(el) ? { elemento: el, win } : null;
            });
        }

        async function recorrerScrollDelTramoActual(mapaFilas, ubicacionBase, woLinea) {
            comprobarCancelacion();
            extraerFilasActualesEnMapa(mapaFilas, ubicacionBase, woLinea);

            const hallazgoScroll = buscarDivScrollGrilla();
            if (hallazgoScroll && hallazgoScroll.elemento) {
                const scroller = hallazgoScroll.elemento;
                const paso = 85;
                let seguridad = 0;

                scroller.scrollTop = 0;
                scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
                await esperar(CFG.scrollResetEsperaMs);
                extraerFilasActualesEnMapa(mapaFilas, ubicacionBase, woLinea);

                while (seguridad < 150) {
                    comprobarCancelacion();
                    const topAntes = scroller.scrollTop;
                    const maxScroll = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
                    if (topAntes >= maxScroll - 1) break;

                    scroller.scrollTop = Math.min(topAntes + paso, maxScroll);
                    scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
                    await esperar(CFG.scrollPasoEsperaMs);
                    extraerFilasActualesEnMapa(mapaFilas, ubicacionBase, woLinea);

                    if (scroller.scrollTop === topAntes && maxScroll <= topAntes + 1) break;
                    seguridad++;
                }

                scroller.scrollTop = 0;
                scroller.dispatchEvent(new Event("scroll", { bubbles: true }));
                await esperar(CFG.scrollResetEsperaMs);
                extraerFilasActualesEnMapa(mapaFilas, ubicacionBase, woLinea);
            }
        }

        async function esperarFilasGrillaMaterialesListas(timeoutMs = CFG.timeoutLargoMs) {
            return esperarCondicion((doc) => {
                const subtablas = Array.from(doc.querySelectorAll('table[id^="jdeGridData0_1."]'));
                for (const sub of subtablas) {
                    if (!/^jdeGridData0_1\\.\\d+$/.test(sub.id)) continue;
                    const tdNivel = sub.querySelector('td[colindex="0"]');
                    const tdArt = sub.querySelector('td[colindex="1"]');
                    if (tdNivel && tdArt && (limpiarTexto(tdNivel.textContent) !== "" || limpiarTexto(tdArt.textContent) !== "")) {
                        return sub;
                    }
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleGrillaMs
            });
        }

        async function extraerGrillaAvanzandoConSig(itemBase, onAvanceFraccion = null) {
            comprobarCancelacion();
            const nroItem = String(itemBase["Nro. Item"] || "").trim();
            const ubicacionBase = String(itemBase["Ubicación"] || "").trim();
            const loteBase = limpiarLoteExacto(itemBase["Lote"] || "");
            const cantidadSolicitada = String(itemBase["Stock"] ?? "").trim();
            const woLinea = obtenerWOAsignadaPorUbicacion(ubicacionBase);

            if (typeof onAvanceFraccion === "function") {
                onAvanceFraccion(0.45);
            }
            actualizarHUDEnPantalla({
                paso: \`Leyendo Lista de Materiales del ítem \${nroItem} (nivel 1)...\`
            });
            logDebug(\`Extrayendo grilla de Lista de Materiales para ítem \${nroItem} (Ubicación: \${ubicacionBase})...\`);
            await esperarFilasGrillaMaterialesListas(CFG.timeoutLargoMs);

            const mapaFilas = new Map();
            let clicNumero = 0;
            const maxClicsSig = 50;

            while (clicNumero < maxClicsSig) {
                comprobarCancelacion();
                await recorrerScrollDelTramoActual(mapaFilas, ubicacionBase, woLinea);

                const hallazgoSig = buscarBotonSiguiente();
                if (!hallazgoSig) break;

                clicNumero++;
                logDebug(\`Avanzando en grilla de Lista de Materiales con "Sig" (clic #\${clicNumero})...\`);
                const rangoAntes = obtenerTextoRangoActual();
                await dispararClicIzquierdoElemento(hallazgoSig.enlace, hallazgoSig.win);
                if (hallazgoSig.elemento !== hallazgoSig.enlace) {
                    await dispararClicIzquierdoElemento(hallazgoSig.elemento, hallazgoSig.win);
                }

                await esperarCondicion(() => {
                    const rangoDespues = obtenerTextoRangoActual();
                    const sigueSig = buscarBotonSiguiente();
                    if (!sigueSig || (rangoDespues && rangoDespues !== rangoAntes)) return true;
                    return null;
                }, {
                    timeoutMs: CFG.timeoutMedioMs,
                    intervaloMs: CFG.pollNormalMs,
                    settleMs: CFG.settleGrillaMs
                });
            }

            await recorrerScrollDelTramoActual(mapaFilas, ubicacionBase, woLinea);

            const codigosABorrar = new Set(["61200502482", "63000100447"]);
            const articulos5030 = [];
            const filasPrincipales = [];

            const filasOrdenadas = Array.from(mapaFilas.values())
                .sort((a, b) => a._indice - b._indice);

            for (const fila of filasOrdenadas) {
                const { _indice, "Cantidad total positiva": cantPositiva, ...filaLimpia } = fila;
                const codigo = filaLimpia["2º nº artículo"];

                if (codigosABorrar.has(codigo)) continue;

                if (codigo.startsWith("5030")) {
                    articulos5030.push({
                        ...filaLimpia,
                        "Cantidad total": cantPositiva
                    });
                    continue;
                }

                filasPrincipales.push(filaLimpia);
            }

            if (nroItem || itemBase["Descripción"]) {
                filasPrincipales.push({
                    "2º nº artículo": nroItem,
                    "Descripción": limpiarTexto(itemBase["Descripción"] || ""),
                    "Cantidad total": convertirAPositivoTexto(cantidadSolicitada),
                    "UM": limpiarTexto(itemBase["UM"] || ""),
                    "Lote": loteBase,
                    "Ubicación": ubicacionBase,
                    "WO": woLinea
                });
            }

            if (typeof onAvanceFraccion === "function") {
                onAvanceFraccion(0.85);
            }
            logLimpio("BOM", \`Lista extraída (\${filasPrincipales.length} fila(s) · \${articulos5030.length} 5030 nivel 1)\`);
            logDebug(\`Extracción Lista de Materiales completa: \${filasPrincipales.length} fila(s) principal(es), \${articulos5030.length} artículo(s) 5030.\`);
            return { filasPrincipales, articulos5030 };
        }

        async function esperarFormularioCampos(timeoutMs = CFG.timeoutMedioMs) {
            return esperarCondicion((doc, win) => {
                const art = doc.querySelector('#C0_75, input[title="Artículo principal"], input[name="0_75"]');
                const suc = doc.querySelector('#C0_130, input[title="Sucursal"], input[name="0_130"]');
                const cant = doc.querySelector('#C0_77, input[title="Cantidad solicitada"], input[name="0_77"]');
                if (
                    art && suc && cant &&
                    esElementoVisible(art) && esElementoVisible(suc) && esElementoVisible(cant) &&
                    !art.disabled && !suc.disabled && !cant.disabled
                ) {
                    return { art: { el: art, win }, suc: { el: suc, win }, cant: { el: cant, win } };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });
        }

        async function expandirPanelMenuSiEstaColapsado() {
            comprobarCancelacion();
            const hallazgoExp = buscarEnTodasLasVentanas((doc, win) => {
                const candidatos = Array.from(doc.querySelectorAll(
                    'img[src*="expand"], img[title*="Abrir"], img[title*="Expand"], [id*="expand"], .treeExpand'
                ));
                for (const el of candidatos) {
                    if (!esElementoVisible(el)) continue;
                    const txt = limpiarTexto((el.getAttribute("title") || el.getAttribute("alt") || "")).toLowerCase();
                    if (txt.includes("abrir aplicaciones") || txt.includes("expand") || el.id.toLowerCase().includes("expand")) {
                        return { elemento: el, win };
                    }
                }
                return null;
            });

            if (hallazgoExp) {
                await dispararClicIzquierdoElemento(hallazgoExp.elemento, hallazgoExp.win);
                await esperar(CFG.settlePantallaMs);
            }
        }

        function buscarObjetivoListaMaterialesMenu() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const celdas = doc.querySelectorAll("td.listText, a, [role='link']");
                for (const el of celdas) {
                    if (!esElementoVisible(el)) continue;
                    const txt = limpiarTexto(el.textContent || el.innerText || "").toLowerCase();
                    if (txt.includes("consulta lista mate") || txt.includes("lista de materiales")) {
                        const td = el.tagName === "TD" ? el : el.querySelector("td.listText");
                        return { elemento: el.closest(".listItem") || td || el, td, win };
                    }
                }
                const porId = doc.getElementById("listOCL_1");
                if (porId && esElementoVisible(porId)) return { elemento: porId, td: porId.querySelector("td.listText"), win };
                return null;
            });
        }

        async function hacerSoloClicEnListaMateriales() {
            comprobarCancelacion();
            let hallazgoMenu = buscarObjetivoListaMaterialesMenu();
            if (!hallazgoMenu) {
                await expandirPanelMenuSiEstaColapsado();
                hallazgoMenu = await esperarCondicion(() => buscarObjetivoListaMaterialesMenu(), {
                    timeoutMs: 2000,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: 30
                });
            }
            if (!hallazgoMenu) return false;
            const clickTarget = hallazgoMenu.td || hallazgoMenu.elemento;
            await dispararClicIzquierdoElemento(clickTarget, hallazgoMenu.win);
            if (hallazgoMenu.elemento && hallazgoMenu.elemento !== clickTarget) {
                await dispararClicIzquierdoElemento(hallazgoMenu.elemento, hallazgoMenu.win);
            }
            return true;
        }

        async function hacerSoloClicEnScrap4S() {
            comprobarCancelacion();
            let hallazgoMenu = await esperarElementoVisible('#listOCL_3', {
                timeoutMs: 2500,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 30
            });
            if (!hallazgoMenu || !hallazgoMenu.el) {
                await expandirPanelMenuSiEstaColapsado();
                hallazgoMenu = await esperarElementoVisible('#listOCL_3', {
                    timeoutMs: 2500,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: 30
                });
            }
            if (!hallazgoMenu || !hallazgoMenu.el) return false;
            const { el: menuEl, win: menuWin } = hallazgoMenu;
            const tdText = menuEl.querySelector("td.listText");
            const enlace = menuEl.tagName === "A" ? menuEl : menuEl.querySelector("a");

            await dispararClicIzquierdoElemento(menuEl, menuWin);
            if (tdText && tdText !== menuEl) await dispararClicIzquierdoElemento(tdText, menuWin);
            if (enlace && enlace !== menuEl && enlace !== tdText) await dispararClicIzquierdoElemento(enlace, menuWin);
            return true;
        }

        function buscarBotonStopEnDOM() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const btn = doc.querySelector('input#STOP, input[name="STOP"], input.button[value*="Detenerse"]');
                if (btn && esElementoVisible(btn)) return { elemento: btn, win };
                return null;
            });
        }

        async function abrirConsultaListaMaterialesSiNoEstaAbierta() {
            comprobarCancelacion();
            actualizarHUDEnPantalla({ paso: "Abriendo Consulta lista materiales..." });
            logDebug("Verificando / abriendo 'Consulta lista materiales'...");
            await limpiarMenusYSeleccionesColgadas();
            const yaEnFormulario = await esperarFormularioCampos(350);
            if (yaEnFormulario) {
                logDebug("Ya se encuentra en el formulario de Consulta lista materiales.");
                return true;
            }

            for (let intento = 0; intento < 6; intento++) {
                comprobarCancelacion();
                const listoEnForm = await esperarFormularioCampos(250);
                if (listoEnForm) return true;

                if (intento === 1 || intento === 3) {
                    await expandirPanelMenuSiEstaColapsado();
                }

                const hallazgoMenu = await esperarCondicion(() => buscarObjetivoListaMaterialesMenu(), {
                    timeoutMs: 1800,
                    intervaloMs: CFG.pollNormalMs,
                    settleMs: 40
                });

                if (hallazgoMenu) {
                    const clickTarget = hallazgoMenu.td || hallazgoMenu.elemento;
                    await dispararClicIzquierdoElemento(clickTarget, hallazgoMenu.win);
                    if (hallazgoMenu.elemento && hallazgoMenu.elemento !== clickTarget) {
                        await dispararClicIzquierdoElemento(hallazgoMenu.elemento, hallazgoMenu.win);
                    }
                    const formAbierto = await esperarFormularioCampos(CFG.timeoutMedioMs);
                    if (formAbierto) {
                        logDebug("Formulario de Consulta lista materiales abierto.");
                        return true;
                    }
                }
            }

            console.error("No se encontró 'Consulta lista materiales' ni el formulario en la vista actual tras esperar.");
            return false;
        }

        function obtenerTextoEncabezadoApp() {
            const hallazgo = buscarEnTodasLasVentanas((doc) => {
                const titulos = Array.from(doc.querySelectorAll("h1, h2, .appTitle, .headerTitle, [id*='Title'], [id*='title']"));
                for (const el of titulos) {
                    if (!esElementoVisible(el)) continue;
                    const t = limpiarTexto(el.innerText || el.textContent);
                    if (t.length > 3 && t.length < 120) return t;
                }
                return null;
            });
            return hallazgo || "";
        }

        async function esperarCamposProgramacionOrdenes(timeoutMs = CFG.timeoutMedioMs) {
            return esperarCondicion((doc, win) => {
                const nroArt = doc.querySelector('#C0_39, input[name="0_39"]');
                const sucPlanta = doc.querySelector('#C0_149, input[name="0_149"], input[title="Sucursal/planta"]');
                if (
                    nroArt && sucPlanta &&
                    esElementoVisible(nroArt) && esElementoVisible(sucPlanta) &&
                    !nroArt.disabled && !sucPlanta.disabled
                ) {
                    return { nroArt: { el: nroArt, win }, sucPlanta: { el: sucPlanta, win } };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });
        }

        async function abrirTrabajoProgramacionOrdenes() {
            comprobarCancelacion();
            actualizarHUDEnPantalla({ paso: "Abriendo Retrabajo Industrial (7O)..." });
            logDebug("Abriendo 'Trabajo con programación de órdenes' (Retrabajo Industrial 7O)...");
            await limpiarMenusYSeleccionesColgadas();
            const yaEnProg = await esperarCamposProgramacionOrdenes(350);
            if (yaEnProg) {
                logDebug("Ya se encuentra en 'Trabajo con programación de órdenes'.");
                return true;
            }

            const tituloAntes = obtenerTextoEncabezadoApp();

            const hallazgoMenu = await esperarCondicion((doc, win) => {
                const porHrefId = doc.querySelector('a#OCLHREF_2, a[href*="RunOldApp(\\'2\\')"]');
                if (porHrefId && esElementoVisible(porHrefId)) {
                    const contenedor = porHrefId.closest('[id^="listOCL_"], .listItem, tr') || porHrefId;
                    return { elemento: contenedor, enlace: porHrefId, win };
                }

                const celdas = Array.from(doc.querySelectorAll("td.listText, a, [role='link']"));
                for (const el of celdas) {
                    if (!esElementoVisible(el)) continue;
                    const txt = limpiarTexto(el.textContent || el.innerText || "").toLowerCase();
                    if (txt.includes("trabajo con programación de órdenes") || txt.includes("programación de órdenes")) {
                        const enlace = el.closest("a") || el.querySelector("a") || el;
                        const contenedor = el.closest('[id^="listOCL_"], .listItem, tr, a') || el;
                        return { elemento: contenedor, enlace, win };
                    }
                }

                return null;
            }, {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: 50
            });

            if (!hallazgoMenu) {
                console.error("No se encontró 'Trabajo con programación de órdenes' en ninguna ventana/frame.");
                return false;
            }

            await dispararClicIzquierdoElemento(hallazgoMenu.enlace, hallazgoMenu.win);

            let camposListos = await esperarCamposProgramacionOrdenes(1200);
            if (!camposListos) {
                const hrefVal = hallazgoMenu.enlace && hallazgoMenu.enlace.getAttribute
                    ? String(hallazgoMenu.enlace.getAttribute("href") || "")
                    : "";
                if (hrefVal.toLowerCase().includes("runoldapp(") && typeof hallazgoMenu.win.RunOldApp === "function") {
                    try { hallazgoMenu.win.RunOldApp("2"); } catch (e) {}
                }
                camposListos = await esperarCamposProgramacionOrdenes(CFG.timeoutLargoMs);
            }

            if (camposListos) {
                logDebug("Pantalla 'Trabajo con programación de órdenes' lista.");
                return true;
            }

            const tituloAhora = obtenerTextoEncabezadoApp();
            return Boolean(tituloAhora && tituloAhora !== tituloAntes);
        }

        async function esperarCampoCantFinalizada(timeoutMs = CFG.timeoutLargoMs) {
            return esperarCondicion((doc, win) => {
                const cantFin = doc.querySelector('#C0_46, input[name="0_46"], input[title="Trans Qty Completed"]');
                if (cantFin && esElementoVisible(cantFin) && !cantFin.disabled) {
                    return { el: cantFin, win };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });
        }

        function buscarPestanaLoteUbicacionEnDOM() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const activa = doc.querySelector('span.ActiveTabLink[activetabindex$="_512.1"], span.ActiveTabLink');
                if (activa) {
                    const txtActiva = limpiarTexto(activa.innerText || activa.textContent || "").toLowerCase();
                    const idxActiva = String(activa.getAttribute("activetabindex") || "");
                    if (txtActiva.includes("lote/ubicación") || txtActiva.includes("lote/ubicacion") || idxActiva.endsWith("_512.1")) {
                        return { elemento: activa, win, yaActiva: true };
                    }
                }

                const candidatos = Array.from(doc.querySelectorAll(
                    'a.tablink, a[role="tab"], [role="tab"], span.tablink, td[tabid], [id$="_512.1"], [name$="_512.1"]'
                ));

                for (const el of candidatos) {
                    const enlace = el.tagName === "A" ? el : (el.closest("a") || el);
                    const idAttr = String(enlace.getAttribute("id") || el.getAttribute("id") || "");
                    const nameAttr = String(enlace.getAttribute("name") || el.getAttribute("name") || "");
                    const titleAttr = limpiarTexto(enlace.getAttribute("title") || el.getAttribute("title") || "").toLowerCase();
                    const ariaLabel = limpiarTexto(enlace.getAttribute("aria-label") || el.getAttribute("aria-label") || "").toLowerCase();
                    const texto = limpiarTexto(enlace.innerText || enlace.textContent || el.innerText || el.textContent || "").toLowerCase();

                    const coincideId = /(?:^|_)512\\.1$/.test(idAttr) || /(?:^|_)512\\.1$/.test(nameAttr);
                    const coincideTexto =
                        texto.includes("lote/ubicación") ||
                        texto.includes("lote/ubicacion") ||
                        titleAttr.includes("lote/ubicación") ||
                        titleAttr.includes("lote/ubicacion") ||
                        ariaLabel.includes("lote/ubicación") ||
                        ariaLabel.includes("lote/ubicacion");

                    if ((coincideId || coincideTexto) && esElementoVisible(enlace)) {
                        return { elemento: enlace, win, yaActiva: false };
                    }
                }

                return null;
            });
        }

        async function hacerClicEnPestanaLoteUbicacion() {
            comprobarCancelacion();
            const hallazgoPestana = await esperarCondicion(() => buscarPestanaLoteUbicacionEnDOM(), {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 40
            });

            if (!hallazgoPestana) return false;
            const enlace = hallazgoPestana.elemento;
            const win = hallazgoPestana.win;

            if (hallazgoPestana.yaActiva) return true;

            if (typeof enlace.scrollIntoView === "function") {
                try { enlace.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(30);
            }

            await dispararClicIzquierdoElemento(enlace, win);

            if (win.FCHandler && typeof win.FCHandler.onTabChange === "function") {
                try { win.FCHandler.onTabChange("0_512", "tab0_512.514", ""); } catch (err) {}
            }

            return true;
        }

        function buscarBotonGuardarYCerrarEnDOM() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const candidatos = [
                    doc.querySelector('button#C0_561, button[name="0_561"]'),
                    doc.querySelector('span[id^="outer0_561"] button, #outer0_561 button')
                ];

                for (const btn of candidatos) {
                    if (btn && esElementoVisible(btn)) return { elemento: btn, win };
                }

                const todosBotones = Array.from(doc.querySelectorAll("button"));
                for (const btn of todosBotones) {
                    if (!esElementoVisible(btn)) continue;
                    const txt = limpiarTexto(btn.innerText || btn.textContent || "").toLowerCase();
                    if (txt.includes("guardar y cerrar")) return { elemento: btn, win };
                }

                return null;
            });
        }

        async function dispararClicBotonGuardarYCerrar(btn, win) {
            comprobarCancelacion();
            if (!btn) return;
            if (typeof btn.scrollIntoView === "function") {
                try { btn.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(CFG.microEventoMs);
            }

            if (typeof win.FCHandler?.onMouseOverButton === "function") {
                try { win.FCHandler.onMouseOverButton(btn); } catch (e) {}
            }
            await esperar(CFG.microEventoMs);

            if (typeof win.FCHandler?.onMouseDownButton === "function") {
                try { win.FCHandler.onMouseDownButton(btn); } catch (e) {}
            }
            btn.dispatchEvent(new win.MouseEvent("mousedown", {
                view: win, bubbles: true, cancelable: true, button: 0, buttons: 1
            }));
            await esperar(CFG.microEventoMs);

            if (typeof win.FCHandler?.onMouseUpButton === "function") {
                try { win.FCHandler.onMouseUpButton(btn); } catch (e) {}
            }
            btn.dispatchEvent(new win.MouseEvent("mouseup", {
                view: win, bubbles: true, cancelable: true, button: 0, buttons: 0
            }));
            await esperar(CFG.microEventoMs);

            btn.dispatchEvent(new win.MouseEvent("click", {
                view: win, bubbles: true, cancelable: true, button: 0, buttons: 0
            }));
            if (typeof btn.click === "function") {
                try { btn.click(); } catch (e) {}
            }

            const attrOnclick = btn.getAttribute("onclick");
            if (attrOnclick) {
                try {
                    const codigoLimpio = attrOnclick.replace(/^javascript:/i, "");
                    const fn = new win.Function("event", codigoLimpio);
                    fn.call(btn, new win.Event("click", { bubbles: true, cancelable: true }));
                } catch (err) {}
            }
        }

        async function hacerClicEnGuardarYCerrarHastaDesaparecer(maxIntentos = 15) {
            comprobarCancelacion();
            const hallazgoInicial = await esperarCondicion(() => buscarBotonGuardarYCerrarEnDOM(), {
                timeoutMs: CFG.timeoutCortoMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 30
            });

            if (!hallazgoInicial) return false;

            for (let intento = 1; intento <= maxIntentos; intento++) {
                comprobarCancelacion();
                const actual = buscarBotonGuardarYCerrarEnDOM();
                if (!actual) {
                    await esperar(CFG.settleCierreModalMs);
                    return true;
                }

                await dispararClicBotonGuardarYCerrar(actual.elemento, actual.win);

                const desaparecio = await esperarDesaparicionElemento(() => buscarBotonGuardarYCerrarEnDOM(), {
                    timeoutMs: 1400,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: CFG.settleCierreModalMs
                });

                if (desaparecio) return true;
            }

            return false;
        }

        function obtenerLista5030Disponible() {
            if (Array.isArray(window.articulos5030JDE) && window.articulos5030JDE.length > 0) {
                return window.articulos5030JDE;
            }
            try {
                const raw = localStorage.getItem("json_articulos_5030_jde");
                if (raw) {
                    const parsed = JSON.parse(raw);
                    if (Array.isArray(parsed) && parsed.length > 0) return parsed;
                }
            } catch (e) {}
            return [];
        }

        function buscarFila5030ParaEntrada(entrada) {
            const codObjetivo = limpiarTexto(entrada.codigo5030);
            const ubicObjetivo = limpiarTexto(entrada.ubicacion);
            const nroItemPadre = limpiarTexto(entrada.nroItem);
            const lista5030 = obtenerLista5030Disponible();

            const exacta = lista5030.find(a =>
                limpiarTexto(a["2º nº artículo"]) === codObjetivo &&
                limpiarTexto(a["Ubicación"]) === ubicObjetivo &&
                (!nroItemPadre || !a["_origenNroItem"] || limpiarTexto(a["_origenNroItem"]) === nroItemPadre)
            );
            if (exacta) return exacta;

            const mismaUbic = lista5030.find(a =>
                limpiarTexto(a["2º nº artículo"]) === codObjetivo &&
                limpiarTexto(a["Ubicación"]) === ubicObjetivo
            );
            if (mismaUbic) return mismaUbic;

            return lista5030.find(a => limpiarTexto(a["2º nº artículo"]) === codObjetivo) || null;
        }

        function obtenerUbicacion5030ParaEntrada(entrada) {
            const fila5030 = buscarFila5030ParaEntrada(entrada);
            const ubic5030 = fila5030 ? limpiarTexto(fila5030["Ubicación"]) : "";
            return ubic5030 !== "" ? ubic5030 : limpiarTexto(entrada.ubicacion);
        }

        function obtenerStockConsolidadoFinalizacionOT(entrada) {
            if (limpiarTexto(entrada?.stockConsolidado) !== "") {
                return convertirAPositivoTexto(entrada.stockConsolidado);
            }
            const fila5030 = buscarFila5030ParaEntrada(entrada);
            if (fila5030 && limpiarTexto(fila5030["Cantidad total"]) !== "") {
                return convertirAPositivoTexto(fila5030["Cantidad total"]);
            }
            return "";
        }

        async function esperarCamposLoteUbicacion(timeoutMs = CFG.timeoutMedioMs) {
            return esperarCondicion((doc, win) => {
                const ubicInput = doc.querySelector('#C0_50, input[name="0_50"], input[title="Ubicación"]');
                const loteInput = doc.querySelector('#C0_391, input[name="0_391"], input[title="Nº lote/serie"]');
                if (
                    ubicInput && loteInput &&
                    esElementoVisible(ubicInput) && esElementoVisible(loteInput) &&
                    !ubicInput.disabled && !loteInput.disabled
                ) {
                    return {
                        ubic: { el: ubicInput, win },
                        lote: { el: loteInput, win }
                    };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });
        }

        async function completarUbicacionYLoteEnPestana(entrada) {
            comprobarCancelacion();
            const camposLoteUbic = await esperarCamposLoteUbicacion(CFG.timeoutMedioMs);
            if (!camposLoteUbic) return "";

            const ubic5030 = obtenerUbicacion5030ParaEntrada(entrada);
            if (ubic5030 !== "") {
                await asignarValorJDE(camposLoteUbic.ubic.el, camposLoteUbic.ubic.win, ubic5030);
            }

            const loteActual = limpiarLoteExacto(camposLoteUbic.lote.el.value || entrada.lote || "");
            let loteDECConfirmado = "";
            if (loteActual !== "") {
                loteDECConfirmado = formatearLoteConDEC(loteActual);
                await asignarValorJDE(camposLoteUbic.lote.el, camposLoteUbic.lote.win, loteDECConfirmado);
            }

            await hacerClicEnGuardarYCerrarHastaDesaparecer();

            if (loteDECConfirmado) {
                guardarLoteDECEn5030(
                    entrada.codigo5030,
                    ubic5030 || entrada.ubicacion,
                    loteDECConfirmado,
                    entrada.nroItem,
                    entrada.wo
                );
                logLimpio("DEC", \`Lote "\${loteDECConfirmado}" guardado y asignado a \${entrada.codigo5030}\`);
            }

            return loteDECConfirmado;
        }

        async function cargarCantidad5030EnFinalizacionOT(entrada) {
            comprobarCancelacion();
            const campoCant = await esperarCampoCantFinalizada(CFG.timeoutLargoMs);
            if (!campoCant) return "";

            const stockConsolidadoPositivo = obtenerStockConsolidadoFinalizacionOT(entrada);
            if (stockConsolidadoPositivo === "") return "";

            actualizarHUDEnPantalla({ paso: \`Finalizando OT \${entrada.wuAnioActual || ""} (\${entrada.codigo5030})...\` });
            logDebug(\`Finalización de OT — Ítem \${entrada?.nroItem || ""} | Ubicación: \${entrada?.ubicacion || ""} | Cantidad: \${stockConsolidadoPositivo}\`);
            await asignarValorJDE(campoCant.el, campoCant.win, stockConsolidadoPositivo);

            let loteDECAsignado = "";
            const pestanaOk = await hacerClicEnPestanaLoteUbicacion();
            if (pestanaOk) {
                loteDECAsignado = await completarUbicacionYLoteEnPestana(entrada);
            }
            return loteDECAsignado;
        }

        function obtenerMaterialesNegativosParaEntrada(entrada) {
            const listaGrilla = Array.isArray(window.jsonGrillaJDE)
                ? window.jsonGrillaJDE
                : (() => {
                    try { return JSON.parse(localStorage.getItem("json_grilla_jde") || "[]"); } catch (e) { return []; }
                })();

            const nroItemObj = limpiarTexto(entrada?.nroItem);
            const ubicObj = limpiarTexto(entrada?.ubicacion);
            const woObj = entrada?.wo ?? null;

            const grupos = listaGrilla.filter(g => {
                const mismoItem = !nroItemObj || limpiarTexto(g["Nro. Item"]) === nroItemObj;
                const mismaUbic = !ubicObj || limpiarTexto(g["Ubicación"]) === ubicObj;
                const mismoWo = woObj === null || g["WO"] === woObj;
                return mismoItem && mismaUbic && mismoWo;
            });

            const filasNegativas = [];
            for (const g of grupos) {
                const filas = Array.isArray(g["Filas"]) ? g["Filas"] : [];
                for (const f of filas) {
                    const cod = limpiarTexto(f["2º nº artículo"] ?? "");
                    if (!cod || cod === nroItemObj) continue;
                    filasNegativas.push({
                        "Nro. Item": cod,
                        "Cantidad": convertirANegativoTexto(f["Cantidad total"] ?? ""),
                        "Lote": limpiarLoteExacto(f["Lote"] ?? ""),
                        "UM": limpiarTexto(f["UM"] ?? ""),
                        "Ubicación": limpiarTexto(f["Ubicación"] ?? ubicObj),
                        "WO": woObj
                    });
                }
            }
            return filasNegativas;
        }

        function obtenerLotes7OParaEntrada(entrada) {
            const nroItemObj = limpiarTexto(entrada?.nroItem);
            const ubicObj = limpiarTexto(entrada?.ubicacion);
            const woObj = entrada?.wo ?? null;

            if (Array.isArray(entrada?.lotes) && entrada.lotes.length > 0) {
                return entrada.lotes.map(l => ({
                    "Nro. Item": limpiarTexto(l["Nro. Item"] || nroItemObj),
                    "Cantidad": convertirAPositivoTexto(l["Cantidad"] ?? l["Cantidad total"] ?? ""),
                    "Lote": limpiarLoteExacto(l["Lote"] ?? ""),
                    "UM": limpiarTexto(l["UM"] ?? entrada?.um ?? ""),
                    "Ubicación": limpiarTexto(l["Ubicación"] || ubicObj),
                    "WO": woObj
                }));
            }

            const origen7O = Array.isArray(window.datosRetrabajos7OJDE)
                ? window.datosRetrabajos7OJDE
                : (() => {
                    try { return JSON.parse(localStorage.getItem("json_retrabajos_7o_jde") || "[]"); } catch (e) { return []; }
                })();

            const filtrados = origen7O.filter(r => {
                const mismoItem = !nroItemObj || limpiarTexto(r["Nro. Item"]) === nroItemObj;
                const mismaUbic = !ubicObj || limpiarTexto(r["Ubicación"]) === ubicObj;
                const mismoWo = woObj === null || r["WO"] === woObj;
                return mismoItem && mismaUbic && mismoWo;
            });

            if (filtrados.length > 0) {
                return filtrados.map(r => ({
                    "Nro. Item": limpiarTexto(r["Nro. Item"] || nroItemObj),
                    "Cantidad": convertirAPositivoTexto(r["Cantidad"] ?? ""),
                    "Lote": limpiarLoteExacto(r["Lote"] ?? ""),
                    "UM": limpiarTexto(r["UM"] ?? entrada?.um ?? ""),
                    "Ubicación": limpiarTexto(r["Ubicación"] || ubicObj),
                    "WO": r["WO"] ?? woObj
                }));
            }

            return [{
                "Nro. Item": nroItemObj,
                "Cantidad": convertirAPositivoTexto(entrada?.stockConsolidado ?? ""),
                "Lote": limpiarLoteExacto(entrada?.lote ?? ""),
                "UM": limpiarTexto(entrada?.um ?? ""),
                "Ubicación": ubicObj,
                "WO": woObj
            }];
        }

        function obtenerFilasGrillaSalidasDOM() {
            const hallazgo = buscarEnTodasLasVentanas((doc, win) => {
                const filas = [];
                const subtablas = Array.from(doc.querySelectorAll('table[id^="jdeGridData0_1."]'))
                    .filter(t => /^jdeGridData0_1\\.\\d+$/.test(t.id))
                    .sort((a, b) => parseInt(a.id.split(".")[1], 10) - parseInt(b.id.split(".")[1], 10));

                for (const tabla of subtablas) {
                    const idxFila = parseInt(tabla.id.split(".")[1], 10);
                    const inputArt = tabla.querySelector('td[colindex="3"] input.JSTextfield, td[colindex="3"] input[type="text"]');
                    const inputSalidas = tabla.querySelector('td[colindex="6"] input.JSTextfield, td[colindex="6"] input[type="text"]');
                    const inputUM = tabla.querySelector('td[colindex="7"] input.JSTextfield, td[colindex="7"] input[type="text"]');
                    const inputLote = tabla.querySelector('td[colindex="8"] input.JSTextfield, td[colindex="8"] input[type="text"]');
                    const inputUbic = tabla.querySelector('td[colindex="9"] input.JSTextfield, td[colindex="9"] input[type="text"]');
                    const textoArtFijo = limpiarTexto(tabla.querySelector('td[colindex="3"] div, td[colindex="3"]')?.textContent || "");

                    filas.push({
                        tablaId: tabla.id,
                        idxFila,
                        inputArt: inputArt && esElementoVisible(inputArt) ? inputArt : null,
                        inputSalidas: inputSalidas && esElementoVisible(inputSalidas) ? inputSalidas : null,
                        inputUM: inputUM && esElementoVisible(inputUM) ? inputUM : null,
                        inputLote: inputLote && esElementoVisible(inputLote) ? inputLote : null,
                        inputUbic: inputUbic && esElementoVisible(inputUbic) ? inputUbic : null,
                        textoArtFijo,
                        win
                    });
                }
                return filas.length > 0 ? filas : null;
            });

            return hallazgo || [];
        }

        async function escribirEnCeldaSalidasJDE(inputEl, win, valor, teclaFinal = "Tab") {
            comprobarCancelacion();
            if (!inputEl) return false;

            if (typeof inputEl.scrollIntoView === "function") {
                try { inputEl.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(CFG.microEventoMs);
            }

            if (typeof inputEl.focus === "function") {
                try { inputEl.focus(); } catch (e) {}
            }
            await esperar(CFG.microEventoMs);

            inputEl.dispatchEvent(new win.MouseEvent("mousedown", { bubbles: true, cancelable: true, button: 0, buttons: 1 }));
            inputEl.dispatchEvent(new win.MouseEvent("mouseup", { bubbles: true, cancelable: true, button: 0, buttons: 0 }));
            inputEl.dispatchEvent(new win.MouseEvent("click", { bubbles: true, cancelable: true, button: 0, buttons: 0 }));
            await esperar(CFG.microEventoMs);

            inputEl.value = "";
            inputEl.dispatchEvent(new win.Event("input", { bubbles: true, cancelable: true }));
            await esperar(CFG.microEventoMs);

            inputEl.value = valor;
            const esEnter = teclaFinal === "Enter";
            const keyCode = esEnter ? 13 : 9;

            for (const tipo of ["keydown", "keypress", "input", "keyup", "change"]) {
                const ev = tipo.startsWith("key")
                    ? new win.KeyboardEvent(tipo, {
                        key: teclaFinal, code: teclaFinal, keyCode, which: keyCode,
                        bubbles: true, cancelable: true
                    })
                    : new win.Event(tipo, { bubbles: true, cancelable: true });
                inputEl.dispatchEvent(ev);
                await esperar(CFG.microEventoMs);
            }

            if (!esEnter) {
                inputEl.dispatchEvent(new win.FocusEvent("blur", { bubbles: true, cancelable: true }));
                await esperar(CFG.settleBlurCampoMs);
            } else {
                await esperar(CFG.settleGrillaMs);
            }
            return true;
        }

        async function esperarSiguienteFilaSalidasDisponible(idxFilaActual, timeoutMs = CFG.timeoutMedioMs) {
            const idxSiguienteEsperado = idxFilaActual + 1;
            return esperarCondicion(() => {
                const filas = obtenerFilasGrillaSalidasDOM();
                const siguiente = filas.find(f => f.idxFila === idxSiguienteEsperado && f.inputArt && !f.inputArt.disabled);
                if (siguiente) return siguiente;
                return [...filas].reverse().find(f => f.idxFila > idxFilaActual && f.inputArt && !f.inputArt.disabled) || null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 45
            });
        }

        function buscarBotonOKSalidasEnDOM() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const candidatos = [
                    doc.querySelector('img#hc_OK, img[name="hc_OK"]'),
                    doc.querySelector('td[id^="outer0_12"] img, #outer0_12 img')
                ];

                for (const img of candidatos) {
                    if (img && esElementoVisible(img)) {
                        const enlace = img.closest("a") || img;
                        return { img, enlace, win };
                    }
                }
                return null;
            });
        }

        async function hacerClicEnOKHastaDesaparecer(maxIntentos = 15) {
            comprobarCancelacion();
            for (let intento = 1; intento <= maxIntentos; intento++) {
                comprobarCancelacion();
                const hallazgoOK = buscarBotonOKSalidasEnDOM();
                if (!hallazgoOK) {
                    await esperar(CFG.settleCierreModalMs);
                    return true;
                }

                const { img, enlace, win } = hallazgoOK;
                await dispararClicIzquierdoElemento(img, win);
                if (enlace && enlace !== img) {
                    await dispararClicIzquierdoElemento(enlace, win);
                }

                const attrOnclick = (img.getAttribute && img.getAttribute("onclick")) ||
                                    (enlace && enlace.getAttribute && enlace.getAttribute("onclick")) || "";
                if (attrOnclick) {
                    try {
                        const codigoLimpio = attrOnclick.replace(/^javascript:/i, "");
                        const fn = new win.Function("event", codigoLimpio);
                        fn.call(img, new win.Event("click", { bubbles: true, cancelable: true }));
                    } catch (e) {}
                }

                const desaparecio = await esperarDesaparicionElemento(() => buscarBotonOKSalidasEnDOM(), {
                    timeoutMs: 1400,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: CFG.settleCierreModalMs
                });

                if (desaparecio) return true;
            }

            return false;
        }

        async function cargarSalidasInventarioDesdeListaMateriales(entrada) {
            comprobarCancelacion();
            const filasDom = await esperarCondicion(() => {
                const f = obtenerFilasGrillaSalidasDOM();
                return f.length > 0 ? f : null;
            }, {
                timeoutMs: CFG.timeoutConsultaJDEMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            }) || [];

            if (!filasDom.length) {
                warnDebug("No se encontraron filas en la grilla de salidas 7O; intentando guardar y cerrar.");
                await hacerClicEnGuardarYCerrarHastaDesaparecer();
                return [];
            }

            const materialesNegativos = obtenerMaterialesNegativosParaEntrada(entrada);
            const lotesIndividuales = obtenerLotes7OParaEntrada(entrada);
            const filasAPegar = [...materialesNegativos, ...lotesIndividuales];
            window.filasSalidasPendientesJDE = filasAPegar;

            logLimpio("7O", \`Cargando \${materialesNegativos.length} negativo(s) + \${lotesIndividuales.length} lote(s)\`);
            logDebug(\`Cargando en grilla 7O: \${materialesNegativos.length} componente(s) en negativo + \${lotesIndividuales.length} lote(s) individual(es).\`);

            if (!filasAPegar.length) {
                await hacerClicEnOKHastaDesaparecer();
                await hacerClicEnGuardarYCerrarHastaDesaparecer();
                return [];
            }

            let filaActual = filasDom.find(f => f.inputArt && !limpiarTexto(f.inputArt.value)) || filasDom.find(f => f.inputArt);
            if (!filaActual) {
                await hacerClicEnOKHastaDesaparecer();
                await hacerClicEnGuardarYCerrarHastaDesaparecer();
                return filasAPegar;
            }

            const totalLotes = lotesIndividuales.length;
            for (let idxLote = 0; idxLote < totalLotes; idxLote++) {
                const lInfo = lotesIndividuales[idxLote];
                logLote(\`Lote \${idxLote + 1}/\${totalLotes}: \${lInfo["Lote"] || "(Sin lote)"} · Cant: \${lInfo["Cantidad"]} \${lInfo["UM"]} · Ubic: \${lInfo["Ubicación"]}\`);
            }

            for (let i = 0; i < filasAPegar.length; i++) {
                comprobarCancelacion();
                const filaData = filasAPegar[i];
                if (!filaActual || !filaActual.inputArt) {
                    warnDebug(\`No hay fila disponible en grilla 7O para el registro #\${i + 1}.\`);
                    break;
                }

                const esLoteExcel = i >= materialesNegativos.length;
                const nroLoteActual = esLoteExcel ? (i - materialesNegativos.length + 1) : null;

                const win = filaActual.win || window;
                const nroItem = limpiarTexto(filaData["Nro. Item"] ?? "");
                const cantidad = limpiarTexto(filaData["Cantidad"] ?? "");
                const lote = limpiarLoteExacto(filaData["Lote"] ?? "");
                const um = limpiarTexto(filaData["UM"] ?? "");
                const ubicacion = limpiarTexto(filaData["Ubicación"] ?? entrada?.ubicacion ?? "");
                let ultimoInput = filaActual.inputArt;

                if (esLoteExcel) {
                    actualizarHUDEnPantalla({
                        loteTexto: \`\${lote || "(Sin lote)"} (\${nroLoteActual}/\${totalLotes})\`,
                        paso: \`Cargando lote \${nroLoteActual}/\${totalLotes} en 7O (\${cantidad} \${um})...\`
                    });
                } else {
                    actualizarHUDEnPantalla({
                        paso: \`Cargando componente negativo \${nroItem} (\${cantidad} \${um})...\`
                    });
                }

                logDebug(\`Pegando fila #\${i + 1}/\${filasAPegar.length} en grilla 7O -> Ítem: \${nroItem}, Cant: \${cantidad}, Lote: \${lote || "-"}, UM: \${um}, Ubic: \${ubicacion}\`);

                if (nroItem !== "" && filaActual.inputArt) {
                    await escribirEnCeldaSalidasJDE(filaActual.inputArt, win, nroItem, "Tab");
                    ultimoInput = filaActual.inputArt;
                }
                if (cantidad !== "" && filaActual.inputSalidas) {
                    await escribirEnCeldaSalidasJDE(filaActual.inputSalidas, win, cantidad, "Tab");
                    ultimoInput = filaActual.inputSalidas;
                }
                if (lote !== "" && filaActual.inputLote) {
                    await escribirEnCeldaSalidasJDE(filaActual.inputLote, win, lote, "Tab");
                    ultimoInput = filaActual.inputLote;
                }
                if (um !== "" && filaActual.inputUM) {
                    await escribirEnCeldaSalidasJDE(filaActual.inputUM, win, um, "Tab");
                    ultimoInput = filaActual.inputUM;
                }
                if (ubicacion !== "" && filaActual.inputUbic) {
                    await escribirEnCeldaSalidasJDE(filaActual.inputUbic, win, ubicacion, "Enter");
                    ultimoInput = filaActual.inputUbic;
                } else if (ultimoInput) {
                    for (const tipo of ["keydown", "keypress", "keyup"]) {
                        ultimoInput.dispatchEvent(new win.KeyboardEvent(tipo, {
                            key: "Enter", code: "Enter", keyCode: 13, which: 13,
                            bubbles: true, cancelable: true
                        }));
                        await esperar(CFG.microEventoMs);
                    }
                    await esperar(CFG.settleGrillaMs);
                }

                if (esLoteExcel) {
                    logLote(\`Lote \${nroLoteActual}/\${totalLotes} (\${lote || "(Sin lote)"}) listo en grilla\`);
                }

                if (i < filasAPegar.length - 1) {
                    const siguienteFila = await esperarSiguienteFilaSalidasDisponible(filaActual.idxFila, CFG.timeoutMedioMs);
                    if (!siguienteFila) {
                        warnDebug(\`No apareció la siguiente fila en grilla 7O tras la fila #\${i + 1}.\`);
                        break;
                    }
                    filaActual = siguienteFila;
                }
            }

            actualizarHUDEnPantalla({ paso: "Guardando movimientos 7O..." });
            logDebug("Confirmando salidas en 7O (OK y Guardar y Cerrar)...");
            await hacerClicEnOKHastaDesaparecer();
            await hacerClicEnGuardarYCerrarHastaDesaparecer();
            logLimpio("7O", "Movimientos guardados correctamente");
            logDebug("Salidas en 7O guardadas.");
            return filasAPegar;
        }

        function extraerAnioDeFechaSolicitada(fechaTexto) {
            const limpio = limpiarTexto(fechaTexto);
            if (!limpio) return null;

            const match = limpio.match(/(\\d{1,2})[\\/\\-](\\d{1,2})[\\/\\-](\\d{2,4})/);
            if (match) {
                const anioRaw = match[3];
                return anioRaw.length === 2 ? 2000 + parseInt(anioRaw, 10) : parseInt(anioRaw, 10);
            }

            const anio4 = limpio.match(/\\b(20\\d{2})\\b/);
            return anio4 ? parseInt(anio4[1], 10) : null;
        }

        function esDelAnioEnCurso(fechaTexto) {
            const anioFecha = extraerAnioDeFechaSolicitada(fechaTexto);
            if (!anioFecha) return false;
            return anioFecha === new Date().getFullYear();
        }

        function leerFilasOrdenesTrabajoEnVista() {
            const filas = [];
            const vistas = new Set();

            buscarEnTodasLasVentanas((doc, win) => {
                const trs = Array.from(
                    doc.querySelectorAll('tr[id^="G0_1_R"], tr[gridid="0_1"], table[id^="jdeGridData0_1."] tr')
                );
                for (const tr of trs) {
                    if (!esElementoVisible(tr)) continue;
                    const subtabla = tr.closest('table[id^="jdeGridData0_1"]') || tr.closest("table");
                    const claveFila = tr.id || subtabla?.id || \`fila_\${filas.length}\`;
                    if (vistas.has(claveFila)) continue;

                    const celdas = Array.from(tr.querySelectorAll("td[colindex]"));
                    const porCol = {};
                    for (const td of celdas) {
                        const cIdx = parseInt(td.getAttribute("colindex"), 10);
                        if (!Number.isNaN(cIdx) && cIdx >= 0) {
                            porCol[cIdx] = obtenerTextoCelda(td);
                        }
                    }

                    const nroOrdenTrabajo = limpiarTexto(porCol[0] || "");
                    const fechaSolicitada = limpiarTexto(porCol[1] || "");
                    if (!nroOrdenTrabajo && !fechaSolicitada) continue;

                    vistas.add(claveFila);
                    const checkbox =
                        tr.querySelector('input[type="checkbox"][name="grs0_1"]') ||
                        tr.querySelector('td.JSSelectGrid[colindex="-1"] input[type="checkbox"]') ||
                        tr.querySelector('input[type="checkbox"]');
                    const celdaSelect = tr.querySelector('td.JSSelectGrid[colindex="-1"]') || checkbox?.closest("td") || tr;

                    filas.push({
                        filaId: claveFila,
                        nroOrdenTrabajo,
                        fechaSolicitada,
                        anio: extraerAnioDeFechaSolicitada(fechaSolicitada),
                        esAnioActual: esDelAnioEnCurso(fechaSolicitada),
                        checkbox,
                        celdaSelect,
                        tr,
                        subtabla,
                        win
                    });
                }
                return null;
            });

            return filas;
        }

        async function marcarCheckboxFilaWU(filaWU) {
            comprobarCancelacion();
            if (!filaWU) return { ok: false, objetivo: null, win: window };
            const cb = filaWU.checkbox;
            const win = filaWU.win || window;

            if (cb) {
                if (!cb.checked) {
                    cb.checked = true;
                    cb.dispatchEvent(new win.Event("change", { bubbles: true, cancelable: true }));
                    await esperar(CFG.microEventoMs * 2);
                }
                await dispararClicIzquierdoElemento(cb, win);
                if (!cb.checked) {
                    cb.checked = true;
                    cb.dispatchEvent(new win.Event("change", { bubbles: true, cancelable: true }));
                }
                await esperar(CFG.settleMenuMs);
                await esperar(200);
                return { ok: true, objetivo: filaWU.celdaSelect || cb, win };
            }

            const celdaSelect = filaWU.celdaSelect || (filaWU.subtabla && filaWU.subtabla.querySelector('td.JSSelectGrid[colindex="-1"]'));
            if (celdaSelect) {
                await dispararClicIzquierdoElemento(celdaSelect, win);
                await esperar(CFG.settleMenuMs);
                await esperar(200);
                return { ok: true, objetivo: celdaSelect, win };
            }

            await esperar(200);
            return { ok: false, objetivo: null, win };
        }

        async function desplazarMenuHastaElemento(tdItem, tablaMenu, divOuter, win) {
            comprobarCancelacion();
            const targetWin = win || (tdItem.ownerDocument && tdItem.ownerDocument.defaultView) || window;
            const doc = targetWin.document;
            const contenedorScroll =
                (divOuter && divOuter.closest && divOuter.closest('div.MenuDropdownBack, div[id$="hc_Row_Exit"]')) ||
                doc.querySelector('div[id$="hc_Row_Exit"].MenuDropdownBack, div.MenuDropdownBack');

            const objetivoVisual = divOuter || tablaMenu || tdItem;

            if (contenedorScroll && objetivoVisual) {
                const cRect = contenedorScroll.getBoundingClientRect();
                const oRect = objetivoVisual.getBoundingClientRect();
                const deltaY = (oRect.top - cRect.top) - (cRect.height * 0.35);
                contenedorScroll.scrollTop = Math.max(0, Math.min(contenedorScroll.scrollTop + deltaY, contenedorScroll.scrollHeight));
                contenedorScroll.dispatchEvent(new targetWin.Event("scroll", { bubbles: true }));
                await esperar(30);
            }

            if (objetivoVisual && typeof objetivoVisual.scrollIntoView === "function") {
                try { objetivoVisual.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(25);
            }
        }

        async function ejecutarAccionMenuItemJDE(tdItem, win) {
            comprobarCancelacion();
            const targetWin = win || (tdItem.ownerDocument && tdItem.ownerDocument.defaultView) || window;
            const tablaMenu = tdItem.closest("table[id^='HE0_'], table.HoverMenuItem, table.MenuNormal, table");
            const divOuter = tdItem.closest('div[id^="outerHE"]');
            const outerId = divOuter ? divOuter.id : "";
            const itemId = tablaMenu && tablaMenu.id ? tablaMenu.id : "";

            await desplazarMenuHastaElemento(tdItem, tablaMenu, divOuter, targetWin);

            const rect = (tablaMenu || tdItem).getBoundingClientRect
                ? (tablaMenu || tdItem).getBoundingClientRect()
                : { left: 100, top: 100, width: 140, height: 24 };

            const xInicio = Math.round(rect.left + Math.max(4, rect.width * 0.15));
            const xFin = Math.round(rect.left + Math.max(8, rect.width * 0.5));
            const yCentro = Math.round(rect.top + Math.max(4, rect.height * 0.5));

            for (const el of [divOuter, tablaMenu, tdItem]) {
                if (!el) continue;
                el.dispatchEvent(new targetWin.MouseEvent("mouseover", {
                    view: targetWin, bubbles: true, cancelable: true, button: 0, buttons: 0,
                    clientX: xInicio, clientY: yCentro
                }));
                await esperar(CFG.microEventoMs);
            }

            for (const idCandidato of [outerId, itemId].filter(Boolean)) {
                if (typeof targetWin.jdeWebGUIHighlightMenuItemById === "function") {
                    try { targetWin.jdeWebGUIHighlightMenuItemById(idCandidato); } catch (e) {}
                }
            }

            const pasos = 3;
            for (let p = 0; p <= pasos; p++) {
                comprobarCancelacion();
                const xPaso = Math.round(xInicio + ((xFin - xInicio) * p) / pasos);
                for (const el of [tablaMenu, tdItem]) {
                    if (!el) continue;
                    el.dispatchEvent(new targetWin.MouseEvent("mousemove", {
                        view: targetWin, bubbles: true, cancelable: true, button: 0, buttons: 0,
                        clientX: xPaso, clientY: yCentro
                    }));
                }
                await esperar(CFG.microEventoMs);
            }

            const optsClick = {
                view: targetWin, bubbles: true, cancelable: true, button: 0, buttons: 1,
                clientX: xFin, clientY: yCentro
            };

            if (typeof tdItem.focus === "function") {
                try { tdItem.focus(); } catch (e) {}
            }

            for (const el of [tdItem, tablaMenu]) {
                if (!el) continue;
                el.dispatchEvent(new targetWin.MouseEvent("mousedown", optsClick));
            }

            if (outerId && typeof targetWin.menuItemMouseDown === "function") {
                try { targetWin.menuItemMouseDown(outerId, new targetWin.MouseEvent("mousedown", optsClick)); } catch (e) {}
            }

            await esperar(CFG.microEventoMs * 2);

            const optsUp = { ...optsClick, buttons: 0 };
            for (const el of [tdItem, tablaMenu]) {
                if (!el) continue;
                el.dispatchEvent(new targetWin.MouseEvent("mouseup", optsUp));
                await esperar(CFG.microEventoMs);
                el.dispatchEvent(new targetWin.MouseEvent("click", optsUp));
            }

            if (typeof tdItem.click === "function") {
                try { tdItem.click(); } catch (e) {}
            }

            const portadorOnclick = [tablaMenu, divOuter, tdItem].find(el => el && el.getAttribute && el.getAttribute("onclick"));
            if (portadorOnclick) {
                const rawOnclick = portadorOnclick.getAttribute("onclick");
                try {
                    let expr = rawOnclick;
                    const matchEval = rawOnclick.match(/^eval\\(\\s*(['"])([\\s\\S]*)\\1\\s*\\)\\s*;?$/i);
                    if (matchEval) {
                        expr = matchEval[2].replace(/\\\\'/g, "'").replace(/\\\\"/g, '"');
                    }
                    if (expr.toLowerCase().startsWith("javascript:")) {
                        expr = expr.slice("javascript:".length);
                    }
                    const fn = new targetWin.Function("event", expr);
                    fn.call(portadorOnclick, new targetWin.MouseEvent("click", optsUp));
                } catch (err) {}
            }

            await esperar(CFG.settleMenuMs);
        }

        function buscarOpcionFinalizacionEnDOM() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const porIdConocido = doc.querySelector('#outerHE0_89 td.MenuItem, #HE0_89 td.MenuItem');
                if (porIdConocido && esElementoVisible(porIdConocido)) {
                    return { tdItem: porIdConocido, win };
                }

                const candidatos = Array.from(doc.querySelectorAll("td.MenuItem, td, div, span, nobr, a"));
                for (const el of candidatos) {
                    if (!esElementoVisible(el)) continue;
                    const txt = limpiarTexto(el.textContent || el.innerText || "").toLowerCase();
                    if (txt === "finalización de ot" || txt === "finalizacion de ot") {
                        const tdItem = el.tagName === "TD" ? el : (el.closest("td.MenuItem") || el.closest("td") || el);
                        return { tdItem, win };
                    }
                }
                return null;
            });
        }

        async function abrirFinalizacionDeOT(objetivoCheckbox, winReferencia) {
            comprobarCancelacion();
            logDebug("Abriendo 'Finalización de OT' desde menú contextual...");
            for (let intento = 1; intento <= 3; intento++) {
                comprobarCancelacion();
                const targetEl = objetivoCheckbox || buscarEnTodasLasVentanas((doc) =>
                    doc.querySelector('td.JSSelectGrid[colindex="-1"] input[type="checkbox"][name="grs0_1"]:checked')?.closest("td.JSSelectGrid") ||
                    doc.querySelector('td.JSSelectGrid[colindex="-1"] input[type="checkbox"]:checked')?.closest("td.JSSelectGrid") ||
                    doc.querySelector('td.JSSelectGrid[colindex="-1"] input[type="checkbox"]:checked') ||
                    doc.querySelector('input[type="checkbox"][name^="grs0_1"]:checked') ||
                    doc.querySelector('td.JSSelectGrid[colindex="-1"] input[type="checkbox"]')
                );

                if (!targetEl) return false;

                const dispararObjetivo = intento === 1
                    ? targetEl
                    : ((targetEl.closest && targetEl.closest("td.JSSelectGrid")) || targetEl);

                await dispararClicDerechoElemento(dispararObjetivo, winReferencia);

                const hallazgoOpcion = await esperarCondicion(() => buscarOpcionFinalizacionEnDOM(), {
                    timeoutMs: 2200,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: 35
                });

                if (hallazgoOpcion) {
                    await ejecutarAccionMenuItemJDE(hallazgoOpcion.tdItem, hallazgoOpcion.win);
                    const abrioPantalla = await esperarCampoCantFinalizada(2500);
                    if (abrioPantalla) {
                        logDebug("Pantalla 'Finalización de OT' abierta.");
                        return true;
                    }
                }
            }

            return false;
        }

        async function buscarWUDelAnioEnCursoEnGrilla() {
            comprobarCancelacion();
            const anioActual = new Date().getFullYear();
            const evaluadas = [];
            let clicSig = 0;
            const maxClics = 20;

            logDebug(\`Buscando OT/WU del año en curso (\${anioActual}) en la grilla...\`);
            await esperarCondicion(() => {
                const filas = leerFilasOrdenesTrabajoEnVista();
                return filas.length > 0 ? filas : null;
            }, {
                timeoutMs: CFG.timeoutLargoMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleGrillaMs
            });

            while (clicSig < maxClics) {
                comprobarCancelacion();
                const filasActuales = leerFilasOrdenesTrabajoEnVista();

                for (const f of filasActuales) {
                    const clave = \`\${f.filaId}|\${f.nroOrdenTrabajo}|\${f.fechaSolicitada}\`;
                    if (!evaluadas.some(x => x._clave === clave)) {
                        evaluadas.push({ ...f, _clave: clave });
                    }

                    if (f.esAnioActual) {
                        logLimpio("OT", \`OT \${f.nroOrdenTrabajo} (\${f.fechaSolicitada}) seleccionada\`);
                        logDebug(\`OT encontrada del año \${anioActual}: \${f.nroOrdenTrabajo} (Fecha: \${f.fechaSolicitada}).\`);
                        const sel = await marcarCheckboxFilaWU(f);
                        await abrirFinalizacionDeOT(sel.objetivo, sel.win);
                        return {
                            encontrada: true,
                            wu: f.nroOrdenTrabajo,
                            fechaSolicitada: f.fechaSolicitada,
                            anio: f.anio,
                            evaluadas
                        };
                    }
                }

                const sig = buscarBotonSiguiente();
                if (!sig) break;

                clicSig++;
                const rangoAntes = obtenerTextoRangoActual();
                await dispararClicIzquierdoElemento(sig.enlace, sig.win);
                if (sig.elemento !== sig.enlace) await dispararClicIzquierdoElemento(sig.elemento, sig.win);

                await esperarCondicion(() => {
                    const rangoDespues = obtenerTextoRangoActual();
                    const sigueSig = buscarBotonSiguiente();
                    if (!sigueSig || (rangoDespues && rangoDespues !== rangoAntes)) return true;
                    return null;
                }, {
                    timeoutMs: CFG.timeoutMedioMs,
                    intervaloMs: CFG.pollNormalMs,
                    settleMs: CFG.settleGrillaMs
                });
            }

            warnDebug(\`No hay OT del año en curso (\${anioActual}) en los resultados mostrados.\`);
            return { encontrada: false, wu: null, fechaSolicitada: null, anio: null, evaluadas };
        }

        async function comprobarSoloExistenciaWUAnioActualEnGrilla() {
            comprobarCancelacion();
            const anioActual = new Date().getFullYear();
            let clicSig = 0;
            const maxClics = 20;

            const hayFilas = await esperarCondicion(() => {
                const filas = leerFilasOrdenesTrabajoEnVista();
                return filas.length > 0 ? filas : null;
            }, {
                timeoutMs: 3500,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleGrillaMs
            });

            if (!hayFilas) {
                return { tieneWU: false, wu: null, fechaSolicitada: null, motivo: "Sin registros en Retrabajo Industrial (7O)" };
            }

            while (clicSig < maxClics) {
                comprobarCancelacion();
                const filasActuales = leerFilasOrdenesTrabajoEnVista();

                for (const f of filasActuales) {
                    if (f.esAnioActual) {
                        return {
                            tieneWU: true,
                            wu: f.nroOrdenTrabajo,
                            fechaSolicitada: f.fechaSolicitada,
                            motivo: ""
                        };
                    }
                }

                const sig = buscarBotonSiguiente();
                if (!sig) break;

                clicSig++;
                const rangoAntes = obtenerTextoRangoActual();
                await dispararClicIzquierdoElemento(sig.enlace, sig.win);
                if (sig.elemento !== sig.enlace) await dispararClicIzquierdoElemento(sig.elemento, sig.win);

                await esperarCondicion(() => {
                    const rangoDespues = obtenerTextoRangoActual();
                    const sigueSig = buscarBotonSiguiente();
                    if (!sigueSig || (rangoDespues && rangoDespues !== rangoAntes)) return true;
                    return null;
                }, {
                    timeoutMs: CFG.timeoutMedioMs,
                    intervaloMs: CFG.pollNormalMs,
                    settleMs: CFG.settleGrillaMs
                });
            }

            return {
                tieneWU: false,
                wu: null,
                fechaSolicitada: null,
                motivo: \`Sin WU del año en curso (\${anioActual})\`
            };
        }

        function construirColaProgramacion5030DeGrupo(grupoResultado, articulos5030Grupo) {
            const cola = [];
            const vistos = new Set();

            const nroItem = limpiarTexto(grupoResultado["Nro. Item"]);
            const ubic = limpiarTexto(grupoResultado["Ubicación"]);
            const wo = obtenerWOAsignadaPorUbicacion(ubic) ?? grupoResultado["WO"] ?? null;
            const stockTotal = grupoResultado["Stock Total"];
            const lotesGrupo = Array.isArray(grupoResultado["Lotes"]) ? grupoResultado["Lotes"] : [];
            const filas = Array.isArray(grupoResultado["Filas"]) ? grupoResultado["Filas"] : [];
            const filaItem = filas.find(f => limpiarTexto(f["2º nº artículo"]) === nroItem) || {};
            const um = limpiarTexto(filaItem["UM"] || lotesGrupo[0]?.["UM"] || "");
            const lote = limpiarLoteExacto(filaItem["Lote"] || lotesGrupo[0]?.["Lote"] || "");
            const descripcion = limpiarTexto(filaItem["Descripción"] || "");

            const filas5030DelGrupo = articulos5030Grupo.filter(a => {
                const cod = limpiarTexto(a["2º nº artículo"]);
                if (!cod.startsWith("5030")) return false;
                return limpiarTexto(a["Ubicación"]) === ubic && (a["WO"] ?? null) === wo;
            });

            const codigosUnicos = Array.from(new Set(filas5030DelGrupo.map(a => limpiarTexto(a["2º nº artículo"]))));
            for (const codigo5030 of codigosUnicos) {
                const clave = \`\${nroItem}||\${ubic}||\${wo ?? ""}||\${codigo5030}\`;
                if (vistos.has(clave)) continue;
                vistos.add(clave);

                const fila5030 = filas5030DelGrupo.find(a => limpiarTexto(a["2º nº artículo"]) === codigo5030) || {};
                const stock5030 = convertirAPositivoTexto(fila5030["Cantidad total"] ?? stockTotal);
                const ubic5030 = limpiarTexto(fila5030["Ubicación"] || ubic);

                cola.push({
                    orden: cola.length + 1,
                    nroItem,
                    descripcion,
                    stockConsolidado: stockTotal,
                    stock5030,
                    um: limpiarTexto(fila5030["UM"] || um),
                    lote,
                    lotes: lotesGrupo,
                    ubicacion: ubic5030,
                    wo,
                    codigo5030,
                    wuAnioActual: null,
                    fechaSolicitadaWU: null,
                    loteDECAsignado: "",
                    sinWUAnioActual: false,
                    estado: "pendiente"
                });
            }

            return cola;
        }

        function guardarColaEnEstado(cola) {
            const str = JSON.stringify(cola, null, 2);
            localStorage.setItem("cola_programacion_5030_jde", str);
            window.cola5030JDE = cola;
        }

        function obtenerColaActual() {
            if (Array.isArray(window.cola5030JDE)) return window.cola5030JDE;
            try {
                const saved = localStorage.getItem("cola_programacion_5030_jde");
                if (saved) {
                    const parsed = JSON.parse(saved);
                    if (Array.isArray(parsed)) {
                        window.cola5030JDE = parsed;
                        return parsed;
                    }
                }
            } catch (e) {}
            return [];
        }

        async function buscarEntradaEnFormulario(entrada) {
            comprobarCancelacion();
            const campos = await esperarCamposProgramacionOrdenes(CFG.timeoutMedioMs);
            if (!campos) return false;

            actualizarHUDEnPantalla({ paso: \`Buscando OT del código \${entrada.codigo5030} en 7O...\` });
            logDebug(\`Buscando en Programación de Órdenes (7O) código 5030: \${entrada.codigo5030} en sucursal \${sucursalValor}...\`);
            await asignarValorJDE(campos.nroArt.el, campos.nroArt.win, entrada.codigo5030);
            await asignarValorJDE(campos.sucPlanta.el, campos.sucPlanta.win, sucursalValor);
            await hacerClicEnLupa();

            const resultadoWU = await buscarWUDelAnioEnCursoEnGrilla();
            const cola = obtenerColaActual();
            const itemEnCola = cola.find(c => c.orden === entrada.orden);

            if (resultadoWU.encontrada) {
                entrada.wuAnioActual = resultadoWU.wu;
                entrada.fechaSolicitadaWU = resultadoWU.fechaSolicitada;
                entrada.sinWUAnioActual = false;
                window.wuActualJDE = resultadoWU.wu;
                if (itemEnCola) {
                    itemEnCola.wuAnioActual = resultadoWU.wu;
                    itemEnCola.fechaSolicitadaWU = resultadoWU.fechaSolicitada;
                    itemEnCola.sinWUAnioActual = false;
                }

                const loteDECConfirmado = await cargarCantidad5030EnFinalizacionOT(entrada);
                const loteDECFinal = loteDECConfirmado || obtenerLoteDECGuardadoPara5030(
                    entrada.codigo5030,
                    entrada.ubicacion,
                    entrada.nroItem,
                    entrada.lote
                );
                if (loteDECFinal) {
                    guardarLoteDECEn5030(
                        entrada.codigo5030,
                        entrada.ubicacion,
                        loteDECFinal,
                        entrada.nroItem,
                        entrada.wo
                    );
                    entrada.loteDECAsignado = loteDECFinal;
                    if (itemEnCola) itemEnCola.loteDECAsignado = loteDECFinal;
                }

                await cargarSalidasInventarioDesdeListaMateriales(entrada);
            } else {
                entrada.wuAnioActual = null;
                entrada.fechaSolicitadaWU = null;
                entrada.sinWUAnioActual = true;
                window.wuActualJDE = null;
                if (itemEnCola) {
                    itemEnCola.wuAnioActual = null;
                    itemEnCola.fechaSolicitadaWU = null;
                    itemEnCola.sinWUAnioActual = true;
                }
            }
            guardarColaEnEstado(cola);
            return true;
        }

        async function procesarSiguienteEnCola() {
            comprobarCancelacion();
            const cola = obtenerColaActual();
            const actualEnProceso = cola.find(c => c.estado === "en_proceso");
            if (actualEnProceso) {
                await buscarEntradaEnFormulario(actualEnProceso);
                actualEnProceso.estado = "completado";
                guardarColaEnEstado(cola);
            }

            const siguiente = cola.find(c => c.estado === "pendiente");
            if (!siguiente) return null;

            siguiente.estado = "en_proceso";
            guardarColaEnEstado(cola);
            await buscarEntradaEnFormulario(siguiente);
            siguiente.estado = "completado";
            guardarColaEnEstado(cola);
            return siguiente;
        }

        async function procesarColaCompleta5030(idxItem = 0) {
            comprobarCancelacion();
            let procesados = 0;
            while (true) {
                comprobarCancelacion();
                const cola = obtenerColaActual();
                const totalCola = Math.max(1, cola.length);
                const completadosCola = cola.filter(c => c.estado === "completado").length;
                const fraccionCola = 0.35 + (completadosCola / totalCola) * 0.35;
                actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(idxItem, fraccionCola) * 0.92 });

                const hayPendiente = cola.some(c => c.estado === "pendiente" || c.estado === "en_proceso");
                if (!hayPendiente) break;
                const res = await procesarSiguienteEnCola();
                if (!res) break;
                procesados++;
            }
            actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(idxItem, 0.70) * 0.92 });
            return procesados;
        }

        function prepararItemsScrap4SDesdeGrupoUnico(grupoUnico) {
            if (!grupoUnico || typeof grupoUnico !== "object") {
                return { wo: null, nroItem: "", ubicacion: "", items: [] };
            }

            const nroItemGrupo = limpiarTexto(grupoUnico["Nro. Item"] ?? "");
            const ubicacionGrupo = limpiarTexto(grupoUnico["Ubicación"] ?? grupoUnico["Ubicacion"] ?? "");
            const woAsignadaGrupo = obtenerWOAsignadaPorUbicacion(ubicacionGrupo) ?? grupoUnico["WO"] ?? null;

            if (!woAsignadaGrupo) {
                return { wo: null, nroItem: nroItemGrupo, ubicacion: ubicacionGrupo, items: [] };
            }

            const filasGrupo = Array.isArray(grupoUnico["Filas"]) ? grupoUnico["Filas"] : [];
            const items = [];

            for (const fila of filasGrupo) {
                if (!fila || typeof fila !== "object") continue;

                const ubicacionFila = limpiarTexto(fila["Ubicación"] ?? fila["Ubicacion"] ?? ubicacionGrupo);
                if (ubicacionFila && ubicacionFila !== ubicacionGrupo) continue;

                const woFila = obtenerWOAsignadaPorUbicacion(ubicacionFila) ?? woAsignadaGrupo;
                if (woFila !== woAsignadaGrupo) continue;

                const segundoNroArticulo = limpiarTexto(
                    fila["2º nº artículo"] ??
                    fila["2° nº artículo"] ??
                    fila["2º n° artículo"] ??
                    fila["2° n° articulo"] ??
                    ""
                );

                if (!segundoNroArticulo) continue;
                if (segundoNroArticulo.startsWith("90")) {
                    logDebug(\`Scrap 4S: omitido código iniciado con 90: "\${segundoNroArticulo}"\`);
                    continue;
                }

                const cantidadTotalPositiva = convertirCantidadAPositivoNumero(fila["Cantidad total"]);
                const um = limpiarTexto(fila["UM"] ?? fila["um"] ?? "");

                items.push({
                    nroItemPadre: nroItemGrupo,
                    segundoNroArticulo,
                    cantidadTotalPositiva,
                    um,
                    ubicacion: ubicacionGrupo,
                    wo: woAsignadaGrupo,
                    lote: limpiarLoteExacto(fila["Lote"] || "")
                });
            }

            return {
                wo: woAsignadaGrupo,
                nroItem: nroItemGrupo,
                ubicacion: ubicacionGrupo,
                items
            };
        }

        function buscarCampoNroOrdenTrabajoScrap4S() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const selectores = [
                    'input[title="Nº orden trabajo"]',
                    'input[title="N° orden trabajo"]',
                    'input[name="qbe0_1.0"]',
                    'tr#qbeRow0_1 td[colindex="0"] input[type="text"]',
                    'tr[id^="qbeRow"] td[colindex="0"] input[type="text"]'
                ];
                for (const sel of selectores) {
                    const el = doc.querySelector(sel);
                    if (el && esElementoVisible(el) && !el.disabled) {
                        return { el, win };
                    }
                }
                return null;
            });
        }

        function buscarCheckboxFilaResultadoScrap4S() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const cbs = Array.from(doc.querySelectorAll('input[type="checkbox"][name="grs0_1"], input[type="checkbox"][name^="grs0_1"]'));
                if (cbs.length > 0) {
                    const cb = cbs.find(el => !el.disabled && esElementoVisible(el)) || cbs.find(el => !el.disabled) || cbs[0];
                    const tr = cb.closest('tr[id^="G0_1_R"], tr[gridid="0_1"]') || cb.closest("tr");
                    const subtabla = cb.closest('table[id^="jdeGridData0_1"]') || cb.closest("table");
                    const celda = cb.closest("td.JSSelectGrid") || cb.closest("td") || cb;
                    const nroOrdenTrabajo = tr ? obtenerTextoCelda(tr.querySelector('td[colindex="0"]')) : "";
                    return {
                        fila: {
                            filaId: tr?.id || subtabla?.id || "G0_1_R0",
                            nroOrdenTrabajo,
                            checkbox: cb,
                            celdaSelect: celda,
                            tr,
                            subtabla,
                            win
                        },
                        cb,
                        celda,
                        win
                    };
                }

                const celdaDirecta = doc.querySelector('td.JSSelectGrid[colindex="-1"]');
                if (celdaDirecta && esElementoVisible(celdaDirecta)) {
                    const cbEnCelda = celdaDirecta.querySelector('input[type="checkbox"]');
                    const tr = celdaDirecta.closest("tr");
                    const subtabla = celdaDirecta.closest("table");
                    return {
                        fila: {
                            filaId: tr?.id || subtabla?.id || "G0_1_R0",
                            nroOrdenTrabajo: tr ? obtenerTextoCelda(tr.querySelector('td[colindex="0"]')) : "",
                            checkbox: cbEnCelda || null,
                            celdaSelect: celdaDirecta,
                            tr,
                            subtabla,
                            win
                        },
                        cb: cbEnCelda || celdaDirecta,
                        celda: celdaDirecta,
                        win
                    };
                }

                return null;
            });
        }

        function buscarOpcionSalidasOTScrap4S() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const celdasMenu = Array.from(doc.querySelectorAll("td.MenuItem, nobr, span.MenuItem"));
                for (const node of celdasMenu) {
                    if (!esElementoVisible(node)) continue;
                    const txt = limpiarTexto(node.textContent || node.innerText || "").toLowerCase();
                    if (txt === "salidas de ot" || txt === "salidas ot" || txt.includes("salidas de ot")) {
                        const tdMenu = node.tagName === "TD" ? node : node.closest("td.MenuItem");
                        const nobr = (tdMenu && tdMenu.querySelector("nobr")) || (node.tagName === "NOBR" ? node : null);
                        const span = (tdMenu && tdMenu.querySelector("span.MenuItem")) || (node.tagName === "SPAN" ? node : null);
                        const tablaMenu = node.closest("table.MenuNormal");
                        return { tdMenu, nobr, span, tablaMenu, win };
                    }
                }
                return null;
            });
        }

        async function dispararAccionSalidasOT(hallazgo) {
            comprobarCancelacion();
            const { tdMenu, nobr, span, tablaMenu, win } = hallazgo;
            const objetivoPrincipal = tdMenu || span || nobr;

            if (tablaMenu) {
                const attrMouseOver = tablaMenu.getAttribute("onmouseover");
                if (attrMouseOver) {
                    try {
                        const fnOver = new win.Function("event", attrMouseOver.replace(/^javascript:/i, ""));
                        fnOver.call(tablaMenu, new win.Event("mouseover", { bubbles: true, cancelable: true }));
                        await esperar(40);
                    } catch (e) {}
                }
            }

            await dispararClicIzquierdoElemento(objetivoPrincipal, win);
            if (nobr && nobr !== objetivoPrincipal) {
                await dispararClicIzquierdoElemento(nobr, win);
            }

            const attrOnclick = tablaMenu && tablaMenu.getAttribute("onclick");
            if (attrOnclick) {
                try {
                    const fnClick = new win.Function("event", attrOnclick.replace(/^javascript:/i, ""));
                    fnClick.call(tablaMenu, new win.Event("click", { bubbles: true, cancelable: true }));
                } catch (e) {}
            }
        }

        async function esperarYClickearSalidasOTScrap4S() {
            comprobarCancelacion();
            logDebug("Esperando y haciendo clic en 'Salidas de OT' para Scrap 4S...");
            const hallazgo = await esperarCondicion(() => {
                const h = buscarOpcionSalidasOTScrap4S();
                return h && (h.tdMenu || h.nobr || h.span) ? h : null;
            }, {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 35
            });

            if (!hallazgo) {
                console.error("[SCRAP 4S - SALIDAS DE OT] No apareció 'Salidas de OT' en el DOM.");
                return false;
            }

            await dispararAccionSalidasOT(hallazgo);
            await esperar(2500);
            await esperar(200);
            return true;
        }

        function obtenerFilasGrillaSalidasScrap4S() {
            const filas = [];
            buscarEnTodasLasVentanas((doc, win) => {
                const trs = Array.from(doc.querySelectorAll('table[id^="jdeGridData0_1"] tr[id^="G0_1_R"], table[id^="jdeGridData0_1."] tr'));
                const vistos = new Set();

                for (const tr of trs) {
                    if (vistos.has(tr)) continue;
                    vistos.add(tr);
                    if (!esElementoVisible(tr)) continue;

                    const realRowAttr = tr.getAttribute("realrow");
                    const matchId = tr.id ? tr.id.match(/R(\\d+)$/) : null;
                    const indiceOrden = realRowAttr !== null
                        ? parseInt(realRowAttr, 10)
                        : (matchId ? parseInt(matchId[1], 10) : filas.length);

                    const celdaArticulo = tr.querySelector('td[colindex="3"]') || null;
                    if (!celdaArticulo) continue;

                    const inputArticulo =
                        celdaArticulo.querySelector('input.JStextfield[type="text"], input.JSTextfield[type="text"], input[type="text"]') ||
                        null;

                    const divTextoArticulo = celdaArticulo.querySelector("div");
                    const textoEnDiv = divTextoArticulo
                        ? limpiarTexto(Array.from(divTextoArticulo.childNodes)
                            .filter(n => n.nodeType === 3)
                            .map(n => n.textContent)
                            .join(" "))
                        : "";

                    const valorActualArticulo = limpiarTexto(
                        (inputArticulo && inputArticulo.value) || textoEnDiv || ""
                    );

                    const celdaSalidas = tr.querySelector('td[colindex="6"]') || null;
                    const inputSalidas =
                        (celdaSalidas && celdaSalidas.querySelector('input.JStextfield[type="text"], input.JSTextfield[type="text"], input[type="text"]')) ||
                        null;

                    const celdaUM = tr.querySelector('td[colindex="7"]') || null;
                    const inputUM =
                        (celdaUM && celdaUM.querySelector('input.JStextfield[type="text"], input.JSTextfield[type="text"], input[type="text"]')) ||
                        null;

                    const celdaUbicacion = tr.querySelector('td[colindex="8"]') || null;
                    const inputUbicacion =
                        (celdaUbicacion && celdaUbicacion.querySelector('input.JStextfield[type="text"], input.JSTextfield[type="text"], input[type="text"]')) ||
                        null;

                    filas.push({
                        tr,
                        win,
                        indiceOrden: Number.isNaN(indiceOrden) ? filas.length : indiceOrden,
                        celdaArticulo,
                        inputArticulo,
                        valorActualArticulo,
                        celdaSalidas,
                        inputSalidas,
                        celdaUM,
                        inputUM,
                        celdaUbicacion,
                        inputUbicacion
                    });
                }
                return null;
            });

            filas.sort((a, b) => a.indiceOrden - b.indiceOrden);
            return filas;
        }

        async function esperarGrillaSalidasConRecuperacionSTOP(maxReintentosSTOP = 5) {
            comprobarCancelacion();
            for (let ciclo = 1; ciclo <= maxReintentosSTOP; ciclo++) {
                comprobarCancelacion();
                const inicioCiclo = performance.now();
                let detectoSTOP = false;

                while (performance.now() - inicioCiclo < CFG.timeoutConsultaJDEMs) {
                    comprobarCancelacion();
                    if (buscarCampoNroOrdenTrabajoScrap4S()) break;

                    if (buscarBotonStopEnDOM()) {
                        detectoSTOP = true;
                        warnDebug("Botón STOP detectado en Scrap 4S; reintentando navegación...");
                        await hacerSoloClicEnListaMateriales();
                        await esperar(350);
                        await hacerSoloClicEnScrap4S();
                        await esperar(450);
                        break;
                    }

                    const fg = obtenerFilasGrillaSalidasScrap4S();
                    if (fg.length > 0 && fg.some(f => f.valorActualArticulo === "")) {
                        await esperar(140);
                        const fgConfirm = obtenerFilasGrillaSalidasScrap4S();
                        if (fgConfirm.length > 0 && fgConfirm.some(f => f.valorActualArticulo === "")) {
                            return fgConfirm;
                        }
                    }

                    await esperar(150);
                }

                if (!detectoSTOP) {
                    const fgFinal = obtenerFilasGrillaSalidasScrap4S();
                    if (fgFinal.length > 0 && fgFinal.some(f => f.valorActualArticulo === "")) return fgFinal;
                    return [];
                }
            }

            const fgUltimo = obtenerFilasGrillaSalidasScrap4S();
            return fgUltimo.length > 0 && fgUltimo.some(f => f.valorActualArticulo === "") ? fgUltimo : [];
        }

        async function asegurarInputEnCeldaScrap4S(filaId, colIndex, celdaInicial, inputInicial, winInicial) {
            comprobarCancelacion();
            let inputActual = inputInicial || null;
            if (inputActual && esElementoVisible(inputActual)) {
                return { input: inputActual, win: winInicial };
            }

            const celdaObj = celdaInicial || null;
            const targetWin = winInicial || (celdaObj && celdaObj.ownerDocument && celdaObj.ownerDocument.defaultView) || window;

            if (celdaObj) {
                if (typeof celdaObj.scrollIntoView === "function") {
                    try { celdaObj.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                }
                const objetivoClic = celdaObj.querySelector("div") || celdaObj;
                await dispararClicIzquierdoElemento(objetivoClic, targetWin);
            }

            const hallado = await esperarCondicion((doc, win) => {
                const tr = filaId ? doc.getElementById(filaId) : null;
                const td = tr ? tr.querySelector(\`td[colindex="\${colIndex}"]\`) : celdaObj;
                if (!td) return null;
                const inp = td.querySelector('input.JStextfield[type="text"], input.JSTextfield[type="text"], input[type="text"]');
                if (inp && esElementoVisible(inp)) return { input: inp, win };
                return null;
            }, {
                timeoutMs: 1200,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 25
            });

            return hallado || { input: null, win: targetWin };
        }

        async function escribirEnInputScrap4S(inputEl, win, valorStr, teclaFin = "Tab", codigoFin = 9) {
            comprobarCancelacion();
            if (!inputEl || valorStr === null || valorStr === undefined) return false;
            const texto = String(valorStr);

            if (typeof inputEl.scrollIntoView === "function") {
                try { inputEl.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(CFG.microEventoMs);
            }

            inputEl.focus();
            await esperar(CFG.microEventoMs);

            inputEl.value = "";
            inputEl.dispatchEvent(new Event("input", { bubbles: true, cancelable: true }));
            await esperar(CFG.microEventoMs);

            inputEl.value = texto;

            for (const tipoEvento of ["keydown", "keypress", "input", "keyup", "change"]) {
                const ev = tipoEvento.startsWith("key")
                    ? new KeyboardEvent(tipoEvento, {
                        key: teclaFin, code: teclaFin, keyCode: codigoFin, which: codigoFin,
                        view: win, bubbles: true, cancelable: true
                    })
                    : new Event(tipoEvento, { bubbles: true, cancelable: true });
                inputEl.dispatchEvent(ev);
                await esperar(CFG.microEventoMs);
            }

            if (teclaFin === "Enter") {
                await esperar(CFG.settleGrillaMs);
            } else {
                inputEl.dispatchEvent(new FocusEvent("blur", { bubbles: true, cancelable: true }));
                await esperar(CFG.settleBlurCampoMs);
            }
            return true;
        }

        function buscarBotonOKScrap4S() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const img = doc.querySelector('img#hc_OK, img[name="hc_OK"], td#outer0_12 img, #outer0_12 img') || null;
                if (img && esElementoVisible(img)) {
                    const link = img.closest("a") || doc.querySelector("a#C0_12");
                    return { img, link, win };
                }
                const linkDirecto = doc.querySelector("a#C0_12");
                if (linkDirecto && esElementoVisible(linkDirecto)) {
                    return { img: linkDirecto.querySelector("img") || linkDirecto, link: linkDirecto, win };
                }
                return null;
            });
        }

        async function clickearOKScrap4SHastaQueDesaparezca(maxIntentos = 15) {
            comprobarCancelacion();
            let intentos = 0;

            while (intentos < maxIntentos) {
                comprobarCancelacion();
                const hallazgoOK = buscarBotonOKScrap4S();
                if (!hallazgoOK) {
                    await esperar(CFG.settleCierreModalMs);
                    return { desaparecio: true, intentos };
                }

                intentos++;
                const { img, link, win } = hallazgoOK;
                await dispararClicIzquierdoElemento(img, win);
                if (link && link !== img) await dispararClicIzquierdoElemento(link, win);

                const attrOnclick = (img && img.getAttribute && img.getAttribute("onclick")) ||
                                    (link && link.getAttribute && link.getAttribute("onclick")) || "";
                if (attrOnclick) {
                    try {
                        const fn = new win.Function("event", attrOnclick.replace(/^javascript:/i, ""));
                        fn.call(img, new win.Event("click", { bubbles: true, cancelable: true }));
                    } catch (e) {}
                }

                const desaparecio = await esperarDesaparicionElemento(() => buscarBotonOKScrap4S(), {
                    timeoutMs: 1400,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: CFG.settleCierreModalMs
                });

                if (desaparecio) return { desaparecio: true, intentos };
            }

            return { desaparecio: !buscarBotonOKScrap4S(), intentos };
        }

        async function ejecutarScrap4SParaGrupoUnico(grupoUnico, idxItem = 0) {
            comprobarCancelacion();
            const { wo: woScrap, nroItem: itemPadre, ubicacion: ubiPadre, items } = prepararItemsScrap4SDesdeGrupoUnico(grupoUnico);

            actualizarHUDEnPantalla({
                paso: \`Ejecutando Scrap 4S en WO \${woScrap ?? "-"}...\`,
                progresoPct: calcularPorcentajeTotal(idxItem, 0.75) * 0.92
            });
            logDebug(\`Iniciando Scrap 4S — Ítem: \${itemPadre} | Ubicación: \${ubiPadre} | WO: \${woScrap ?? "N/A"} | Artículos: \${items.length}\`);

            if (!woScrap) {
                warnDebug(\`Sin WO válida para ubicación "\${ubiPadre}" del ítem \${itemPadre}. Se omite Scrap 4S.\`);
                return { ok: false, paso: "sin_wo", nroItem: itemPadre, ubicacion: ubiPadre };
            }
            if (!items.length) {
                warnDebug(\`Sin filas válidas de materiales para ítem \${itemPadre} en ubicación "\${ubiPadre}". Se omite Scrap 4S.\`);
                return { ok: false, paso: "sin_items", wo: woScrap, nroItem: itemPadre, ubicacion: ubiPadre };
            }

            const hallazgoMenu = await esperarElementoVisible('#listOCL_3', {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: 40
            });

            if (!hallazgoMenu || !hallazgoMenu.el) {
                console.error("[SCRAP 4S] No se encontró #listOCL_3.");
                return { ok: false, paso: "listOCL_3", wo: woScrap, nroItem: itemPadre };
            }

            const { el: menuEl, win: menuWin } = hallazgoMenu;
            const tdText = menuEl.querySelector("td.listText");
            const enlace = menuEl.tagName === "A" ? menuEl : menuEl.querySelector("a");

            await dispararClicIzquierdoElemento(menuEl, menuWin);
            if (tdText && tdText !== menuEl) await dispararClicIzquierdoElemento(tdText, menuWin);
            if (enlace && enlace !== menuEl && enlace !== tdText) await dispararClicIzquierdoElemento(enlace, menuWin);

            const campoWO = await esperarCondicion(() => buscarCampoNroOrdenTrabajoScrap4S(), {
                timeoutMs: CFG.timeoutLargoMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });

            if (!campoWO) {
                console.error("[SCRAP 4S] No se encontró el campo 'Nº orden trabajo'.");
                return { ok: false, paso: "campo_wo", wo: woScrap, nroItem: itemPadre };
            }

            logDebug(\`Filtrando Scrap 4S por WO \${woScrap}...\`);
            await asignarValorJDE(campoWO.el, campoWO.win, String(woScrap));

            const lupaOk = await hacerClicEnLupa();
            if (!lupaOk) return { ok: false, paso: "lupa_buscar", wo: woScrap, nroItem: itemPadre };

            await esperar(200);
            const hallazgoCb = await esperarCondicion(() => buscarCheckboxFilaResultadoScrap4S(), {
                timeoutMs: CFG.timeoutLargoMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleGrillaMs
            });

            if (!hallazgoCb || !hallazgoCb.cb) {
                console.error(\`[SCRAP 4S] No apareció el checkbox en resultados para WO \${woScrap}.\`);
                return { ok: false, paso: "checkbox", wo: woScrap, nroItem: itemPadre };
            }

            const { fila: filaResultado, cb, celda, win: winCb } = hallazgoCb;
            await esperar(200);
            const sel = await marcarCheckboxFilaWU(
                filaResultado || {
                    filaId: celda?.id || "G0_1_R0",
                    nroOrdenTrabajo: String(woScrap),
                    checkbox: cb,
                    celdaSelect: celda,
                    win: winCb
                }
            );
            await esperar(200);
            await dispararClicDerechoElemento(sel.objetivo || cb || celda, sel.win || winCb);
            await esperar(200);

            const salidasOk = await esperarYClickearSalidasOTScrap4S();
            if (!salidasOk) return { ok: false, paso: "salidas_de_ot", wo: woScrap, nroItem: itemPadre };

            await esperar(200);

            const filasGrilla = await esperarGrillaSalidasConRecuperacionSTOP();
            if (!filasGrilla.length) {
                console.error("[SCRAP 4S] No apareció la grilla de salidas tras esperar.");
                return { ok: false, paso: "grilla_salidas", wo: woScrap, nroItem: itemPadre };
            }

            const cargados = [];
            for (let idxS = 0; idxS < items.length; idxS++) {
                comprobarCancelacion();
                const item = items[idxS];
                const actuales = await esperarCondicion(() => {
                    const f = obtenerFilasGrillaSalidasScrap4S();
                    return f.some(x => x.valorActualArticulo === "") ? f : null;
                }, {
                    timeoutMs: CFG.timeoutMedioMs,
                    intervaloMs: CFG.pollRapidoMs,
                    settleMs: 40
                }) || [];

                let idxUltimaVacia = -1;
                for (let i = actuales.length - 1; i >= 0; i--) {
                    if (actuales[i].valorActualArticulo === "") {
                        idxUltimaVacia = i;
                        break;
                    }
                }
                if (idxUltimaVacia === -1) break;

                const filaObjetivo = actuales[idxUltimaVacia];
                const resueltoArt = await asegurarInputEnCeldaScrap4S(
                    filaObjetivo.tr.id, 3, filaObjetivo.celdaArticulo, filaObjetivo.inputArticulo, filaObjetivo.win
                );
                if (!resueltoArt.input) continue;

                const fracScrap = 0.75 + ((idxS + 1) / Math.max(1, items.length)) * 0.22;
                actualizarHUDEnPantalla({
                    paso: \`Scrap 4S (\${idxS + 1}/\${items.length}): \${item.segundoNroArticulo} (\${item.cantidadTotalPositiva} \${item.um})...\`,
                    progresoPct: calcularPorcentajeTotal(idxItem, fracScrap) * 0.92
                });
                logDebug(\`Scrap 4S cargando artículo \${item.segundoNroArticulo} (Cant: \${item.cantidadTotalPositiva}, UM: \${item.um}, Ubic: \${item.ubicacion})...\`);
                await escribirEnInputScrap4S(resueltoArt.input, resueltoArt.win, item.segundoNroArticulo, "Tab", 9);

                if (item.cantidadTotalPositiva !== null) {
                    const resueltoSal = await asegurarInputEnCeldaScrap4S(
                        filaObjetivo.tr.id, 6, filaObjetivo.celdaSalidas, filaObjetivo.inputSalidas, filaObjetivo.win
                    );
                    if (resueltoSal.input) {
                        await escribirEnInputScrap4S(resueltoSal.input, resueltoSal.win, String(item.cantidadTotalPositiva), "Tab", 9);
                    }
                }

                const hayUbicacion = Boolean(item.ubicacion);
                const hayUM = Boolean(item.um);

                if (hayUM) {
                    const resueltoUM = await asegurarInputEnCeldaScrap4S(
                        filaObjetivo.tr.id, 7, filaObjetivo.celdaUM, filaObjetivo.inputUM, filaObjetivo.win
                    );
                    if (resueltoUM.input) {
                        const teclaUM = hayUbicacion ? "Tab" : "Enter";
                        const codUM = hayUbicacion ? 9 : 13;
                        await escribirEnInputScrap4S(resueltoUM.input, resueltoUM.win, item.um, teclaUM, codUM);
                    }
                }

                if (hayUbicacion) {
                    const resueltoUbi = await asegurarInputEnCeldaScrap4S(
                        filaObjetivo.tr.id, 8, filaObjetivo.celdaUbicacion, filaObjetivo.inputUbicacion, filaObjetivo.win
                    );
                    if (resueltoUbi.input) {
                        await escribirEnInputScrap4S(resueltoUbi.input, resueltoUbi.win, item.ubicacion, "Enter", 13);
                    }
                }

                cargados.push({
                    nroItemPadre: item.nroItemPadre,
                    filaId: filaObjetivo.tr.id,
                    segundoNroArticulo: item.segundoNroArticulo,
                    cantidadTotalPositiva: item.cantidadTotalPositiva,
                    um: item.um,
                    ubicacion: item.ubicacion,
                    wo: item.wo
                });
            }

            const estadoOK = await clickearOKScrap4SHastaQueDesaparezca();
            actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(idxItem + 1, 0) * 0.92 });
            logLimpio("4S", \`Completado para WO \${woScrap} (\${cargados.length} ítem(s))\`);
            logDebug(\`Scrap 4S completado para ítem \${itemPadre} (\${cargados.length} fila(s) cargada(s)).\`);
            return { ok: true, paso: "scrap_4s_completado", wo: woScrap, nroItem: itemPadre, ubicacion: ubiPadre, cargados, estadoOK };
        }

        function buscarObjetivoAjustesInventario() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const porIdPos = doc.querySelector('#listOCL_4.listItem, #listOCL_4');
                if (porIdPos && esElementoVisible(porIdPos)) {
                    const td = porIdPos.querySelector("td.listText");
                    return { elemento: porIdPos, td, win, via: "#listOCL_4" };
                }

                const celdas = Array.from(doc.querySelectorAll("td.listText, a, [role='link']"));
                for (const el of celdas) {
                    if (!esElementoVisible(el)) continue;
                    const txt = limpiarTexto(el.textContent || el.innerText || "").toLowerCase();
                    if (txt.includes("trabajo con ajustes de inventario") || txt.includes("ajustes de inventario")) {
                        const itemContenedor = el.closest(".listItem") || el;
                        const td = el.tagName === "TD" ? el : el.querySelector("td.listText");
                        return { elemento: itemContenedor, td, win, via: "texto-menu" };
                    }
                }
                return null;
            });
        }

        function buscarBotonAgregarAjuste4D() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const candidatos = [
                    doc.querySelector('img#hc_Add[name="hc_Add"]'),
                    doc.querySelector('img#hc_Add'),
                    doc.querySelector('img[name="hc_Add"]'),
                    doc.querySelector('a#C0_6[name="0_6"]'),
                    doc.querySelector('a#C0_6'),
                    doc.querySelector('td[id^="outer0_6"] img, #outer0_6 img, td[id^="outer0_6"] a, #outer0_6 a')
                ];

                for (const el of candidatos) {
                    if (!el || !esElementoVisible(el)) continue;
                    const img = el.tagName === "IMG" ? el : el.querySelector("img");
                    const enlace = el.tagName === "A" ? el : (el.closest("a") || doc.querySelector('a#C0_6, a[name="0_6"]'));
                    if (img || enlace) {
                        return { img: img || el, enlace: enlace || el, win };
                    }
                }

                return null;
            });
        }

        async function clickearBotonAgregarAjuste4D() {
            comprobarCancelacion();
            const hallazgo = await esperarCondicion(() => buscarBotonAgregarAjuste4D(), {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 35
            });

            if (!hallazgo) {
                warnDebug("[DECOMISO 4D] No se encontró el botón Añadir (+) en la pantalla de consulta.");
                return false;
            }

            const { img, enlace, win } = hallazgo;
            if (img) {
                await dispararClicIzquierdoElemento(img, win);
            }
            if (enlace && enlace !== img) {
                await dispararClicIzquierdoElemento(enlace, win);
            }

            const attrOnclick = (img && img.getAttribute && img.getAttribute("onclick")) ||
                                (enlace && enlace.getAttribute && enlace.getAttribute("onclick")) || "";
            if (attrOnclick) {
                try {
                    const codigo = attrOnclick.replace(/^javascript:/i, "");
                    const fn = new (win || window).Function("event", codigo);
                    fn.call(img || enlace, new (win || window).Event("click", { bubbles: true, cancelable: true }));
                } catch (e) {}
            }

            return true;
        }

        async function esperarCamposCabeceraAjuste4D(timeoutMs = CFG.timeoutLargoMs) {
            return esperarCondicion((doc, win) => {
                const explicacion = doc.querySelector('#C0_171, input[name="0_171"], input[title="Explicación"]');
                const sucPlanta = doc.querySelector('#C0_173, input[name="0_173"], input[title="Suc/planta"]');
                if (
                    explicacion && sucPlanta &&
                    esElementoVisible(explicacion) && esElementoVisible(sucPlanta) &&
                    !explicacion.disabled && !sucPlanta.disabled
                ) {
                    return {
                        explicacion: { el: explicacion, win },
                        sucPlanta: { el: sucPlanta, win }
                    };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settlePantallaMs
            });
        }

        async function esperarCampoCeldaFila4D(filaRealIdx, colIndex, timeoutMs = CFG.timeoutLargoMs) {
            return esperarCondicion((doc, win) => {
                const filaTr = doc.querySelector(\`tr#G0_1_R\${filaRealIdx}, tr[realrow="\${filaRealIdx}"]\`);
                if (!filaTr) return null;

                const celda = filaTr.querySelector(\`td[colindex="\${colIndex}"].JSGridCell, td[colindex="\${colIndex}"]\`);
                if (!celda) return null;

                const inputEl = celda.querySelector('input.JSTextfield, input[type="text"]:not([type="hidden"])');
                if (inputEl && !inputEl.disabled) {
                    return { el: inputEl, celda, filaTr, win };
                }
                return null;
            }, {
                timeoutMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleGrillaMs
            });
        }

        // CAMBIO APLICADO: función dedicada para escribir en celdas JSGrid de Decomiso 4D
        // Vuelve a consultar el DOM fresco, hace foco/clic real y usa nativeInputValueSetter
        async function escribirCeldaGrilla4DJDE(filaRealIdx, colIndex, valor, teclaFin = "Tab") {
            comprobarCancelacion();
            const hallazgo = await esperarCondicion((doc, win) => {
                const filaTr = doc.querySelector(\`tr#G0_1_R\${filaRealIdx}, tr[realrow="\${filaRealIdx}"]\`);
                if (!filaTr) return null;
                const celda = filaTr.querySelector(\`td[colindex="\${colIndex}"].JSGridCell, td[colindex="\${colIndex}"]\`);
                if (!celda) return null;
                const inputEl = celda.querySelector('input.JSTextfield, input[type="text"]:not([type="hidden"])');
                if (inputEl && !inputEl.disabled) return { el: inputEl, celda, win };
                return null;
            }, { timeoutMs: CFG.timeoutMedioMs, intervaloMs: CFG.pollRapidoMs, settleMs: 40 });

            if (!hallazgo) return null;
            const { el, celda, win } = hallazgo;
            if (celda && typeof celda.scrollIntoView === "function") {
                try { celda.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
            }
            el.focus();
            el.dispatchEvent(new win.MouseEvent("mousedown", { bubbles: true, cancelable: true, button: 0, buttons: 1 }));
            el.dispatchEvent(new win.MouseEvent("mouseup", { bubbles: true, cancelable: true, button: 0, buttons: 0 }));
            el.dispatchEvent(new win.MouseEvent("click", { bubbles: true, cancelable: true, button: 0, buttons: 0 }));
            await esperar(CFG.microEventoMs * 2);

            const proto = (win.HTMLInputElement && win.HTMLInputElement.prototype) || window.HTMLInputElement.prototype;
            const nativeSetter = Object.getOwnPropertyDescriptor(proto, "value")?.set;
            const texto = String(valor ?? "");
            if (nativeSetter) {
                nativeSetter.call(el, "");
                el.dispatchEvent(new win.Event("input", { bubbles: true, cancelable: true }));
                await esperar(CFG.microEventoMs);
                nativeSetter.call(el, texto);
            } else {
                el.value = "";
                el.value = texto;
            }

            const esEnter = teclaFin === "Enter";
            const keyCode = esEnter ? 13 : 9;
            for (const tipo of ["keydown", "keypress", "input", "keyup", "change"]) {
                const ev = tipo.startsWith("key")
                    ? new win.KeyboardEvent(tipo, { key: teclaFin, code: teclaFin, keyCode, which: keyCode, view: win, bubbles: true, cancelable: true })
                    : new win.Event(tipo, { bubbles: true, cancelable: true });
                el.dispatchEvent(ev);
                await esperar(CFG.microEventoMs);
            }
            if (!esEnter) {
                el.dispatchEvent(new win.FocusEvent("blur", { bubbles: true, cancelable: true }));
                await esperar(CFG.settleBlurCampoMs);
            } else {
                await esperar(CFG.settleGrillaMs);
            }
            return { el, win };
        }

        async function asegurarFilaDisponible4D(filaRealIdx, ultimoInputFilaAnterior, ultimaWinAnterior) {
            comprobarCancelacion();
            let campoInicial = await esperarCampoCeldaFila4D(filaRealIdx, 0, 1200);
            if (campoInicial) {
                return { campoArt: campoInicial, saltoAutomatico: "ya-existia" };
            }

            if (ultimoInputFilaAnterior) {
                try {
                    ultimoInputFilaAnterior.focus();
                    for (const evName of ["keydown", "keypress", "keyup"]) {
                        ultimoInputFilaAnterior.dispatchEvent(new KeyboardEvent(evName, {
                            key: "Enter",
                            code: "Enter",
                            keyCode: 13,
                            which: 13,
                            view: ultimaWinAnterior || window,
                            bubbles: true,
                            cancelable: true
                        }));
                        await esperar(CFG.microEventoMs);
                    }
                    ultimoInputFilaAnterior.dispatchEvent(new FocusEvent("blur", { bubbles: true, cancelable: true }));
                } catch (e) {}

                campoInicial = await esperarCampoCeldaFila4D(filaRealIdx, 0, 1800);
                if (campoInicial) {
                    return { campoArt: campoInicial, saltoAutomatico: "enter-en-lote" };
                }
            }

            const hallazgoFila = buscarEnTodasLasVentanas((doc, win) => {
                const filaTr = doc.querySelector(\`tr#G0_1_R\${filaRealIdx}, tr[realrow="\${filaRealIdx}"]\`);
                if (!filaTr) return null;
                const celda0 = filaTr.querySelector('td[colindex="0"]');
                return { filaTr, celda0, win };
            });

            if (hallazgoFila) {
                if (hallazgoFila.celda0) {
                    await dispararClicIzquierdoElemento(hallazgoFila.celda0, hallazgoFila.win);
                } else {
                    await dispararClicIzquierdoElemento(hallazgoFila.filaTr, hallazgoFila.win);
                }
                campoInicial = await esperarCampoCeldaFila4D(filaRealIdx, 0, 2000);
                if (campoInicial) {
                    return { campoArt: campoInicial, saltoAutomatico: "clic-en-fila-nueva" };
                }
            }

            return { campoArt: null, saltoAutomatico: "no-disponible" };
        }

        function buscarBotonOKAjuste4DFinal() {
            return buscarEnTodasLasVentanas((doc, win) => {
                const candidatosImg = [
                    doc.querySelector('img#hc_OK[name="hc_OK"]'),
                    doc.querySelector('img#hc_OK'),
                    doc.querySelector('img[name="hc_OK"]'),
                    doc.querySelector('a#C0_4 img'),
                    doc.querySelector('td#outer0_4 img, [id^="outer0_4"] img')
                ];

                for (const img of candidatosImg) {
                    if (img && esElementoVisible(img)) {
                        const enlace = img.closest("a") || doc.querySelector("a#C0_4") || img;
                        return { img, enlace, win };
                    }
                }

                const enlaceDirecto = doc.querySelector('a#C0_4, [id^="outer0_4"] a');
                if (enlaceDirecto && esElementoVisible(enlaceDirecto)) {
                    const imgHija = enlaceDirecto.querySelector("img") || enlaceDirecto;
                    return { img: imgHija, enlace: enlaceDirecto, win };
                }

                return null;
            });
        }

        function invocarPostJDEDTAFactory04(win, img, enlace) {
            const ventanas = [];
            const vistas = new Set();
            for (const w of [win, window, ...obtenerVentanasAccesibles()]) {
                if (w && !vistas.has(w)) {
                    vistas.add(w);
                    ventanas.push(w);
                }
            }

            for (const w of ventanas) {
                try {
                    if (w.JDEDTAFactory && typeof w.JDEDTAFactory.getInstance === "function") {
                        const inst = w.JDEDTAFactory.getInstance("");
                        if (inst && typeof inst.post === "function") {
                            inst.post("0_4");
                            return true;
                        }
                    }
                } catch (e) {}
            }

            const portador = [img, enlace].find(el => el && el.getAttribute && el.getAttribute("onclick"));
            if (portador) {
                const rawOnclick = portador.getAttribute("onclick");
                try {
                    const codigo = rawOnclick.replace(/^javascript:/i, "");
                    const fn = new (win || window).Function("event", codigo);
                    fn.call(portador, new (win || window).Event("click", { bubbles: true, cancelable: true }));
                    return true;
                } catch (e) {}
            }

            return false;
        }

        async function hacerClicFinalBotonOKAjuste4D() {
            comprobarCancelacion();
            actualizarHUDEnPantalla({ paso: "Confirmando Decomiso 4D con clic final en OK...", progresoPct: 98 });
            logDebug("Ejecutando clic final en botón OK (#hc_OK / a#C0_4) de Decomiso (4D) sin WO - Ajustes de inventario...");

            const hallazgo = await esperarCondicion(() => buscarBotonOKAjuste4DFinal(), {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollRapidoMs,
                settleMs: 40
            });

            if (!hallazgo) {
                warnDebug("No se encontró el botón OK final (#hc_OK / a#C0_4) en Ajustes de inventario.");
                return false;
            }

            const { img, enlace, win } = hallazgo;
            if (img && typeof img.scrollIntoView === "function") {
                try { img.scrollIntoView({ block: "nearest", inline: "nearest" }); } catch (e) {}
                await esperar(CFG.microEventoMs);
            }

            if (img) {
                await dispararClicIzquierdoElemento(img, win);
            }
            if (enlace && enlace !== img) {
                await dispararClicIzquierdoElemento(enlace, win);
            }

            invocarPostJDEDTAFactory04(win, img, enlace);

            await esperarCondicion(() => !buscarBotonOKAjuste4DFinal() && !jdeEstaOcupado(), {
                timeoutMs: CFG.timeoutMedioMs,
                intervaloMs: CFG.pollNormalMs,
                settleMs: CFG.settleCierreModalMs
            });

            await esperar(CFG.settlePantallaMs);
            logLimpio("4D", "Clic final en OK ejecutado");
            logDebug("Clic final en botón OK (#hc_OK) completado.");
            return true;
        }

        async function ejecutarDecomiso4DAlFinal() {
            comprobarCancelacion();
            const registros4D = [...colaDecomiso4D];
            window.datosDecomiso4DJDE = registros4D;
            try {
                localStorage.setItem("json_decomiso_4d_jde", JSON.stringify(registros4D, null, 2));
            } catch (e) {}

            actualizarHUDEnPantalla({ paso: "Abriendo Ajustes de inventario (Decomiso 4D)...", progresoPct: 92 });
            logDebug(\`Iniciando Decomiso (4D) sin WO - Ajustes de inventario con \${registros4D.length} registro(s)...\`);

            if (!registros4D.length) {
                warnDebug("No hay registros 5030 en colaDecomiso4D para cargar en Decomiso (4D) sin WO.");
                return { ok: false, motivo: "sin_registros_5030", cargados: 0 };
            }

            let objetivoMenu = buscarObjetivoAjustesInventario();
            if (!objetivoMenu) {
                await expandirPanelMenuSiEstaColapsado();
                objetivoMenu = await esperarCondicion(() => buscarObjetivoAjustesInventario(), {
                    timeoutMs: CFG.timeoutMedioMs,
                    intervaloMs: CFG.pollNormalMs,
                    settleMs: 40
                });
            }

            if (!objetivoMenu || !objetivoMenu.elemento) {
                console.error("[DECOMISO 4D] No se encontró 'Trabajo con ajustes de inventario' (#listOCL_4) en el menú.");
                return { ok: false, motivo: "menu_no_encontrado", cargados: 0 };
            }

            const clickTarget = objetivoMenu.td || objetivoMenu.elemento;
            await dispararClicIzquierdoElemento(clickTarget, objetivoMenu.win);
            if (objetivoMenu.elemento && objetivoMenu.elemento !== clickTarget) {
                await dispararClicIzquierdoElemento(objetivoMenu.elemento, objetivoMenu.win);
            }

            let cabecera = await esperarCamposCabeceraAjuste4D(1800);
            if (!cabecera) {
                actualizarHUDEnPantalla({ paso: "Comprobando y clickeando botón Añadir (+) en Ajustes 4D...", progresoPct: 93 });
                const clickAddOk = await clickearBotonAgregarAjuste4D();
                if (!clickAddOk) {
                    console.error("[DECOMISO 4D] No se encontró el botón Añadir (+) ni cargó la cabecera de Ajustes de inventario.");
                    return { ok: false, motivo: "boton_add_no_encontrado", cargados: 0 };
                }
                cabecera = await esperarCamposCabeceraAjuste4D(CFG.timeoutLargoMs);
            }

            if (!cabecera) {
                console.error("[DECOMISO 4D] No cargaron los campos de cabecera Explicación (#C0_171) y Suc/planta (#C0_173).");
                return { ok: false, motivo: "cabecera_no_disponible", cargados: 0 };
            }

            actualizarHUDEnPantalla({ paso: "Cargando cabecera de Decomiso 4D (Explicación y Sucursal)...", progresoPct: 94 });
            await asignarValorJDE(cabecera.explicacion.el, cabecera.explicacion.win, NUMERO_DE_REMITO_4D);
            await asignarValorJDE(cabecera.sucPlanta.el, cabecera.sucPlanta.win, SUCURSAL_4D);

            let ultimoInputFilaAnterior = null;
            let ultimaWinAnterior = cabecera.explicacion.win;
            const cargados4D = [];

            for (let idx = 0; idx < registros4D.length; idx++) {
                comprobarCancelacion();
                const reg = registros4D[idx];
                const loteFinal = obtenerLoteDECGuardadoPara5030(
                    reg.numeroArticulo,
                    reg.ubicacion,
                    reg.nroItemPadre || "",
                    reg.numeroLoteSerie || reg.loteDEC || ""
                );
                const cantidadFinal = convertirANegativoTexto(reg.cantidad);
                const umFinal = limpiarTexto(reg.um || "");
                const ubicFinal = limpiarTexto(reg.ubicacion || "");

                actualizarHUDEnPantalla({
                    paso: \`Decomiso 4D (\${idx + 1}/\${registros4D.length}): \${reg.numeroArticulo} (\${cantidadFinal} \${umFinal})...\`,
                    progresoPct: 94 + ((idx + 1) / Math.max(1, registros4D.length)) * 4
                });

                const dispFila = await asegurarFilaDisponible4D(idx, ultimoInputFilaAnterior, ultimaWinAnterior);
                if (!dispFila.campoArt) {
                    warnDebug(\`No se pudo obtener fila #\${idx} en grilla de Decomiso 4D.\`);
                    break;
                }

                // Artículo -> colindex="0"
                const resArt = await escribirCeldaGrilla4DJDE(idx, 0, reg.numeroArticulo, "Tab");

                // Cantidad (en negativo) -> colindex="4"
                const resCant = cantidadFinal !== ""
                    ? await escribirCeldaGrilla4DJDE(idx, 4, cantidadFinal, "Tab")
                    : null;

                // UM -> colindex="5"
                const resUM = umFinal !== ""
                    ? await escribirCeldaGrilla4DJDE(idx, 5, umFinal, "Tab")
                    : null;

                // Ubicación -> colindex="6"
                const resUbic = ubicFinal !== ""
                    ? await escribirCeldaGrilla4DJDE(idx, 6, ubicFinal, "Tab")
                    : null;

                // Número lote/serie (con DEC) -> colindex="7"
                const resLote = loteFinal !== ""
                    ? await escribirCeldaGrilla4DJDE(idx, 7, loteFinal, "Enter")
                    : null;

                const ultimoRes = resLote || resUbic || resUM || resCant || resArt || { el: dispFila.campoArt.el, win: dispFila.campoArt.win };
                ultimoInputFilaAnterior = ultimoRes.el;
                ultimaWinAnterior = ultimoRes.win;

                cargados4D.push({
                    fila: idx,
                    numeroArticulo: reg.numeroArticulo,
                    cantidad: cantidadFinal,
                    um: umFinal,
                    ubicacion: ubicFinal,
                    numeroLoteSerie: loteFinal
                });
            }

            const okClicFinal = await hacerClicFinalBotonOKAjuste4D();
            logLimpio("4D", \`Decomiso 4D completado (\${cargados4D.length} fila(s))\`);
            logDebug(\`Decomiso 4D completado con \${cargados4D.length} fila(s) cargada(s) y clic final OK: \${okClicFinal}.\`);
            return { ok: true, cargados: cargados4D.length, items: cargados4D, clicFinalOK: okClicFinal };
        }

        async function ejecutarComprobacionSoloWU() {
            comprobarCancelacion();
            const resultadosComprobacionWU = [];
            const codigosSinWU = [];
            const vistosSinWU = new Set();

            const totalItems = datosStock.length;
            actualizarHUDEnPantalla({
                totalItems,
                itemActual: totalItems > 0 ? 1 : 0,
                progresoPct: 0,
                paso: "Iniciando comprobación de WU del año en curso..."
            });

            for (let i = 0; i < totalItems; i++) {
                comprobarCancelacion();
                const itemActual = datosStock[i];
                const nroItem = String(itemActual["Nro. Item"] ?? "").trim();
                const descripcion = String(itemActual["Descripción"] ?? "").trim();
                const stockTotal = itemActual["Stock"] ?? "";
                const um = String(itemActual["UM"] ?? "").trim();
                const ubicacion = String(itemActual["Ubicación"] ?? "").trim();
                const lote = limpiarLoteExacto(itemActual["Lote"] ?? "");
                const lotes = Array.isArray(itemActual["Lotes"]) ? itemActual["Lotes"] : [];
                const woAsignada = obtenerWOAsignadaPorUbicacion(ubicacion);

                actualizarHUDEnPantalla({
                    itemActual: i + 1,
                    totalItems,
                    nroItem: nroItem || "-",
                    ubicacion: ubicacion || "-",
                    wo: woAsignada !== null ? String(woAsignada) : "-",
                    loteTexto: lote || (lotes.length > 1 ? \`\${lotes.length} lotes\` : "-"),
                    progresoPct: calcularPorcentajeTotal(i, 0.05),
                    paso: \`Comprobando BOM e ítems 5030 del ítem \${nroItem}...\`,
                    finalizado: false,
                    error: false,
                    detenido: false
                });

                const abiertoConsulta = await abrirConsultaListaMaterialesSiNoEstaAbierta();
                if (!abiertoConsulta) {
                    actualizarHUDEnPantalla({
                        error: true,
                        paso: \`Error al abrir Consulta lista materiales para ítem \${nroItem}\`
                    });
                    console.error(\`[COMPROBACIÓN WU] No se pudo abrir 'Consulta lista materiales' para el ítem \${nroItem}.\`);
                    return;
                }

                const camposForm = await esperarFormularioCampos(CFG.timeoutMedioMs);
                if (!camposForm) {
                    actualizarHUDEnPantalla({
                        error: true,
                        paso: \`Campos no disponibles en Consulta lista materiales para ítem \${nroItem}\`
                    });
                    console.error(\`[COMPROBACIÓN WU] Campos no disponibles para el ítem \${nroItem}.\`);
                    return;
                }

                await asignarValorJDE(camposForm.art.el, camposForm.art.win, nroItem);
                await asignarValorJDE(camposForm.suc.el, camposForm.suc.win, sucursalValor);
                await asignarValorJDE(camposForm.cant.el, camposForm.cant.win, String(stockTotal));
                await hacerClicEnLupa();

                const { filasPrincipales, articulos5030 } = await extraerGrillaAvanzandoConSig(itemActual, (frac) => {
                    actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(i, frac * 0.45) });
                });

                const articulos5030ConOrigen = articulos5030.map(a => ({
                    ...a,
                    "Ubicación": ubicacion,
                    "WO": woAsignada,
                    "_origenNroItem": nroItem,
                    "_origenUbicacion": ubicacion,
                    "_origenWO": woAsignada
                }));

                const grupoObj = {
                    "Nro. Item": nroItem,
                    "Descripción": descripcion,
                    "Stock Total": stockTotal,
                    "UM": um,
                    "Lote": lote,
                    "Lotes": lotes,
                    "Ubicación": ubicacion,
                    "WO": woAsignada,
                    "Filas": filasPrincipales
                };

                const colaGrupo5030 = construirColaProgramacion5030DeGrupo(grupoObj, articulos5030ConOrigen);

                const abierto7O = await abrirTrabajoProgramacionOrdenes();
                if (!abierto7O) {
                    actualizarHUDEnPantalla({
                        error: true,
                        paso: \`Error al abrir Retrabajo Industrial (7O) para ítem \${nroItem}\`
                    });
                    console.error(\`[COMPROBACIÓN WU] No se pudo abrir 'Trabajo con programación de órdenes' para el ítem \${nroItem}.\`);
                    return;
                }

                for (let idx5030 = 0; idx5030 < colaGrupo5030.length; idx5030++) {
                    comprobarCancelacion();
                    const entrada5030 = colaGrupo5030[idx5030];
                    const campos7O = await esperarCamposProgramacionOrdenes(CFG.timeoutMedioMs);
                    if (!campos7O) {
                        console.error(\`[COMPROBACIÓN WU] Campos de 7O no disponibles para \${entrada5030.codigo5030}.\`);
                        break;
                    }

                    const fracActual = 0.45 + ((idx5030 + 0.5) / Math.max(1, colaGrupo5030.length)) * 0.50;
                    actualizarHUDEnPantalla({
                        progresoPct: calcularPorcentajeTotal(i, fracActual),
                        paso: \`Comprobando WU del año \${new Date().getFullYear()} para \${entrada5030.codigo5030} (\${idx5030 + 1}/\${colaGrupo5030.length})...\`
                    });

                    await asignarValorJDE(campos7O.nroArt.el, campos7O.nroArt.win, entrada5030.codigo5030);
                    await asignarValorJDE(campos7O.sucPlanta.el, campos7O.sucPlanta.win, sucursalValor);
                    await hacerClicEnLupa();

                    const estadoWU = await comprobarSoloExistenciaWUAnioActualEnGrilla();

                    const registroEval = {
                        nroItemPadre: nroItem,
                        ubicacion,
                        wo: woAsignada,
                        codigo5030: entrada5030.codigo5030,
                        descripcion: entrada5030.descripcion || "",
                        um: entrada5030.um || "",
                        tieneWUAnioActual: estadoWU.tieneWU,
                        wu: estadoWU.wu,
                        fechaSolicitada: estadoWU.fechaSolicitada,
                        motivo: estadoWU.motivo || ""
                    };
                    resultadosComprobacionWU.push(registroEval);

                    if (!estadoWU.tieneWU) {
                        const claveUnicaSinWU = \`\${nroItem}||\${ubicacion}||\${woAsignada ?? ""}||\${entrada5030.codigo5030}\`;
                        if (!vistosSinWU.has(claveUnicaSinWU)) {
                            vistosSinWU.add(claveUnicaSinWU);
                            codigosSinWU.push({
                                nroItemPadre: nroItem,
                                ubicacion,
                                wo: woAsignada,
                                codigo: entrada5030.codigo5030,
                                descripcion: entrada5030.descripcion || "",
                                um: entrada5030.um || "",
                                motivo: estadoWU.motivo || \`Sin WU del año en curso (\${new Date().getFullYear()})\`
                            });
                        }
                    }
                }

                actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(i + 1, 0) });
            }

            window.resultadosComprobacionWUJDE = resultadosComprobacionWU;
            window.codigos5030SinWUJDE = codigosSinWU;
            try {
                localStorage.setItem("json_comprobacion_wu_jde", JSON.stringify(resultadosComprobacionWU, null, 2));
                localStorage.setItem("json_codigos_5030_sin_wu_jde", JSON.stringify(codigosSinWU, null, 2));
            } catch (e) {}

            if (codigosSinWU.length > 0) {
                asegurarSheetJSYExportarExcelSinWU(codigosSinWU);
            }

            actualizarHUDEnPantalla({
                finalizado: true,
                error: false,
                detenido: false,
                progresoPct: 100,
                paso: codigosSinWU.length > 0
                    ? \`Comprobación finalizada: \${codigosSinWU.length} código(s) de semielaborado sin WU del año en curso (Excel descargado).\`
                    : \`Comprobación finalizada: todos los códigos de semielaborado poseen WU del año en curso.\`
            });

            console.log("%c[COMPROBACIÓN WU]%c Proceso finalizado (solo consulta; no se modificaron datos en JDE).", "background:#0f766e;color:#fff;font-weight:700;padding:2px 6px;border-radius:4px;", "color:#5eead4;font-weight:700;");
            console.log("Resumen comprobación WU:", resultadosComprobacionWU);
            if (codigosSinWU.length > 0) {
                console.warn("Códigos 5030 sin WU del año en curso:", codigosSinWU);
            }
        }

        if (MODO_COMPROBACION_WU) {
            await ejecutarComprobacionSoloWU();
            return;
        }

        const resultadosGrilla = [];
        const articulos5030Acumulados = [];
        const cola5030Acumulada = [];

        const totalItems = datosStock.length;
        actualizarHUDEnPantalla({
            totalItems,
            itemActual: totalItems > 0 ? 1 : 0,
            progresoPct: 0,
            paso: "Iniciando recorrido de ítems consolidados..."
        });

        for (let i = 0; i < totalItems; i++) {
            comprobarCancelacion();
            const itemActual = datosStock[i];
            const nroItem = String(itemActual["Nro. Item"] ?? "").trim();
            const descripcion = String(itemActual["Descripción"] ?? "").trim();
            const stockTotal = itemActual["Stock"] ?? "";
            const um = String(itemActual["UM"] ?? "").trim();
            const ubicacion = String(itemActual["Ubicación"] ?? "").trim();
            const lote = limpiarLoteExacto(itemActual["Lote"] ?? "");
            const lotes = Array.isArray(itemActual["Lotes"]) ? itemActual["Lotes"] : [];
            const woAsignada = obtenerWOAsignadaPorUbicacion(ubicacion);

            actualizarHUDEnPantalla({
                itemActual: i + 1,
                totalItems,
                nroItem: nroItem || "-",
                ubicacion: ubicacion || "-",
                wo: woAsignada !== null ? String(woAsignada) : "-",
                loteTexto: lote || (lotes.length > 1 ? \`\${lotes.length} lotes\` : "-"),
                progresoPct: calcularPorcentajeTotal(i, 0.05) * 0.92,
                paso: \`Consultando Lista de Materiales del ítem \${nroItem}...\`,
                finalizado: false,
                error: false,
                detenido: false
            });
            logLimpio("ITEM", \`\${i + 1}/\${totalItems} · Ítem \${nroItem} · Ubicación: \${ubicacion} · WO: \${woAsignada} · Stock: \${stockTotal} \${um}\`);
            logDebug(\`=== Procesando ítem \${i + 1}/\${totalItems}: \${nroItem} | Ubicación: \${ubicacion} | WO: \${woAsignada} | Stock: \${stockTotal} \${um} ===\`);

            const abiertoConsulta = await abrirConsultaListaMaterialesSiNoEstaAbierta();
            if (!abiertoConsulta) {
                actualizarHUDEnPantalla({
                    error: true,
                    paso: \`Error al abrir Consulta lista materiales para ítem \${nroItem}\`
                });
                console.error(\`No se pudo abrir 'Consulta lista materiales' para el ítem \${nroItem}. Proceso detenido.\`);
                return;
            }

            const camposForm = await esperarFormularioCampos(CFG.timeoutMedioMs);
            if (!camposForm) {
                actualizarHUDEnPantalla({
                    error: true,
                    paso: \`Campos no disponibles para ítem \${nroItem}\`
                });
                console.error(\`No se encontraron los campos del formulario para el ítem \${nroItem}. Proceso detenido.\`);
                return;
            }

            logDebug(\`Completando formulario Consulta lista materiales (Artículo: \${nroItem}, Sucursal: \${sucursalValor}, Cantidad: \${stockTotal})...\`);
            await asignarValorJDE(camposForm.art.el, camposForm.art.win, nroItem);
            await asignarValorJDE(camposForm.suc.el, camposForm.suc.win, sucursalValor);
            await asignarValorJDE(camposForm.cant.el, camposForm.cant.win, String(stockTotal));

            const lupaOk = await hacerClicEnLupa();
            if (!lupaOk) {
                actualizarHUDEnPantalla({
                    error: true,
                    paso: \`Error al buscar con lupa para ítem \${nroItem}\`
                });
                console.error(\`No se pudo ejecutar la búsqueda con lupa para el ítem \${nroItem}. Proceso detenido.\`);
                return;
            }

            const { filasPrincipales, articulos5030 } = await extraerGrillaAvanzandoConSig(itemActual, (frac) => {
                actualizarHUDEnPantalla({ progresoPct: calcularPorcentajeTotal(i, frac * 0.30) * 0.92 });
            });

            const articulos5030ConOrigen = articulos5030.map(a => ({
                ...a,
                "Ubicación": ubicacion,
                "WO": woAsignada,
                "_origenNroItem": nroItem,
                "_origenUbicacion": ubicacion,
                "_origenWO": woAsignada
            }));

            articulos5030Acumulados.push(...articulos5030ConOrigen);
            window.articulos5030JDE = articulos5030Acumulados;
            localStorage.setItem("json_articulos_5030_jde", JSON.stringify(articulos5030Acumulados, null, 2));

            const grupoResultado = {
                "Nro. Item": nroItem,
                "Descripción": descripcion,
                "Stock Total": stockTotal,
                "UM": um,
                "Lote": lote,
                "Lotes": lotes,
                "Ubicación": ubicacion,
                "WO": woAsignada,
                "Filas": filasPrincipales
            };

            resultadosGrilla.push(grupoResultado);
            window.jsonGrillaJDE = resultadosGrilla;
            localStorage.setItem("json_grilla_jde", JSON.stringify(resultadosGrilla, null, 2));

            const colaGrupo5030 = construirColaProgramacion5030DeGrupo(grupoResultado, articulos5030ConOrigen);
            for (const entrada of colaGrupo5030) {
                entrada.orden = cola5030Acumulada.length + 1;
                cola5030Acumulada.push(entrada);
            }
            guardarColaEnEstado(cola5030Acumulada);

            const abiertoProgramacion = await abrirTrabajoProgramacionOrdenes();
            if (!abiertoProgramacion) {
                actualizarHUDEnPantalla({
                    error: true,
                    paso: \`Error al abrir Retrabajo Industrial (7O) para ítem \${nroItem}\`
                });
                console.error(\`No se pudo abrir 'Trabajo con programación de órdenes' para el ítem \${nroItem}. Proceso detenido.\`);
                return;
            }

            await procesarColaCompleta5030(i);

            for (const entrada5030 of colaGrupo5030) {
                const loteDECRescatado = obtenerLoteDECGuardadoPara5030(
                    entrada5030.codigo5030,
                    entrada5030.ubicacion,
                    entrada5030.nroItem,
                    entrada5030.loteDECAsignado || entrada5030.lote
                );
                registrarEnColaDecomiso4D({
                    numeroArticulo: entrada5030.codigo5030,
                    cantidad: entrada5030.stock5030 || entrada5030.stockConsolidado,
                    um: entrada5030.um,
                    ubicacion: entrada5030.ubicacion,
                    numeroLoteSerie: loteDECRescatado,
                    nroItemPadre: entrada5030.nroItem,
                    wo: entrada5030.wo
                });
            }

            await ejecutarScrap4SParaGrupoUnico(grupoResultado, i);
        }

        await ejecutarDecomiso4DAlFinal();

        actualizarHUDEnPantalla({
            finalizado: true,
            error: false,
            detenido: false,
            progresoPct: 100,
            paso: \`Proceso completado (\${totalItems} ítem(s) procesado(s)).\`
        });
        console.log(\`%c7O%c %cCOMPLETADO%c \${totalItems} ítem(s) consolidado(s) procesado(s) correctamente\`, estiloBadgeLimpio, "", estiloOkLimpio, "");
        logDebug("Automatización completa finalizada.", {
            resultadosGrilla,
            articulos5030Acumulados,
            cola5030Acumulada,
            lotesDECAsignadosPor5030,
            colaDecomiso4D
        });
    } catch (err) {
        if (err && err.name === "EjecucionDetenidaError") {
            actualizarHUDEnPantalla({
                detenido: true,
                error: false,
                finalizado: false,
                paso: "Detenido por el usuario."
            });
            return;
        }
        actualizarHUDEnPantalla({
            error: true,
            paso: \`Error inesperado: \${err && err.message ? err.message : String(err)}\`
        });
        console.error("Error durante la ejecución de la automatización:", err);
    }
})();`;
    }

    function sincronizarEstadoBotones(modoPreferido = modoActualGenerado) {
      modoActualGenerado = modoPreferido;
      const validacion = renderizarValidacionWO(ultimoConsolidado);
      const habilitado = Boolean(validacion.ok);

      btnCopiarLimpio.disabled = !habilitado;
      btnCopiarDebug.disabled = !habilitado;
      btnCopiarWU.disabled = !habilitado;

      if (!habilitado) {
        resetearBotonesCopiar();
      }
    }

    async function copiarScriptPorModo(modo, botonTrigger) {
      const validacion = renderizarValidacionWO(ultimoConsolidado);
      if (!validacion.ok) {
        if (validacion.faltantes.length > 0) {
          alert(`Falta cargar el número de WO para: ${validacion.faltantes.join(", ")}.`);
        } else if (!validacion.remitoValido) {
          alert("Falta ingresar el Número de Remito en el paso 3.");
        }
        return;
      }

      modoActualGenerado = modo;
      const scriptGenerado = construirScriptChrome(
        ultimoConsolidado,
        validacion.mapaWO,
        validacion.remitoActual,
        modo
      );

      try {
        await navigator.clipboard.writeText(scriptGenerado);
      } catch (e) {
        const ta = document.createElement("textarea");
        ta.value = scriptGenerado;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        document.body.removeChild(ta);
      }

      resetearBotonesCopiar();
      const textoOriginal = botonTrigger.textContent;
      botonTrigger.textContent = "✓ Copiado";
      botonTrigger.classList.add("copied");
      setTimeout(() => {
        botonTrigger.textContent = textoOriginal;
        botonTrigger.classList.remove("copied");
      }, 1800);
    }

    btnCopiarLimpio.addEventListener("click", () => copiarScriptPorModo("limpio", btnCopiarLimpio));
    btnCopiarDebug.addEventListener("click", () => copiarScriptPorModo("debug", btnCopiarDebug));
    btnCopiarWU.addEventListener("click", () => copiarScriptPorModo("wu", btnCopiarWU));

    inputNumeroRemito.addEventListener("input", () => {
      sincronizarEstadoBotones(modoActualGenerado);
    });

    inputArchivo.addEventListener("change", async (e) => {
      const file = e.target.files && e.target.files[0];
      resetearBotonesCopiar();
      alertasEl.innerHTML = "";
      validacionWOEl.innerHTML = "";
      ultimoConsolidado = [];
      conteoUbicacionesExcel = {};
      renderizarTabla([]);
      renderizarTarjetasWODinamicas([]);
      sincronizarEstadoBotones(modoActualGenerado);

      if (!file) {
        nombreArchivoEl.textContent = "Ningún archivo seleccionado (.xlsx / .xls / .csv)";
        nombreArchivoEl.classList.remove("cargado");
        return;
      }

      nombreArchivoEl.textContent = `Archivo: ${file.name}`;
      nombreArchivoEl.classList.add("cargado");

      try {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: "array" });
        const primeraHoja = workbook.SheetNames[0];
        const hoja = workbook.Sheets[primeraHoja];
        const filasRaw = XLSX.utils.sheet_to_json(hoja, { defval: "" });

        const excluidos = [];
        const grupos = new Map();
        const conteoUbi = {};
        const ubicacionesOrdenadas = [];

        for (const row of filasRaw) {
          const estadoLote = limpiarTexto(row["Estado Lote"]);
          const stock = parsearNumero(row["Stock"]);
          const nroItem = limpiarTexto(row["Nro. Item"]);
          const descripcion = limpiarTexto(row["Descripción"]);
          const um = limpiarTexto(row["UM"]);
          const ubicacion = limpiarTexto(row["Ubicación"]);
          const lote = limpiarLoteExacto(row["Lote"]);

          if (ubicacion) {
            conteoUbi[ubicacion] = (conteoUbi[ubicacion] || 0) + 1;
            if (!ubicacionesOrdenadas.includes(ubicacion)) {
              ubicacionesOrdenadas.push(ubicacion);
            }
          }

          if (estadoLote !== "" || stock < 0) {
            excluidos.push({
              "Nro. Item": nroItem,
              "Ubicación": ubicacion,
              "Lote": lote,
              "Estado Lote": estadoLote,
              "Stock": stock
            });
            continue;
          }

          const claveGrupo = `${nroItem}||${ubicacion}`;
          if (!grupos.has(claveGrupo)) {
            grupos.set(claveGrupo, {
              "Nro. Item": nroItem,
              "Descripción": descripcion,
              "Stock": 0,
              "UM": um,
              "Ubicación": ubicacion,
              "Lote": lote,
              _lotes: []
            });
          }

          const grupo = grupos.get(claveGrupo);
          grupo["Stock"] = redondearStock(grupo["Stock"] + stock);
          if (!grupo["UM"] && um) grupo["UM"] = um;
          if (!grupo["Descripción"] && descripcion) grupo["Descripción"] = descripcion;
          if (!grupo["Lote"] && lote) grupo["Lote"] = lote;

          grupo._lotes.push({
            lote: lote,
            stock: redondearStock(stock),
            um: um || grupo["UM"]
          });
        }

        conteoUbicacionesExcel = conteoUbi;
        const consolidado = Array.from(grupos.values()).map(g => ({
          ...g,
          "Lote": g._lotes.length === 1 ? g._lotes[0].lote : ""
        }));

        ultimoConsolidado = consolidado;
        renderizarTarjetasWODinamicas(consolidado);
        renderizarTabla(consolidado);
        mostrarAlertas(excluidos, filasRaw.length, consolidado.length);
        sincronizarEstadoBotones(modoActualGenerado);
      } catch (err) {
        alertasEl.innerHTML = `<div class="alert-err"><strong>Error al leer el archivo:</strong> ${escapeHtml(err.message || String(err))}</div>`;
        sincronizarEstadoBotones(modoActualGenerado);
      }
    });

    renderizarTarjetasWODinamicas([]);
    sincronizarEstadoBotones("limpio");