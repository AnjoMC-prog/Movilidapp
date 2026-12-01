/* ==========================================================================
   Lógica de Cliente (Front-end MVC) — Sistema de Movilidad Académica UPIICSA
   Implementa todas las vistas por rol (Alumno, Coordinación y Administrador):
     - Promedio diferenciado por carrera (Ingeniería 8.0 / Licenciatura 8.5)
     - 4 documentos de nominación del alumno
     - Tabla de equivalencias con el formato de FormatoTablaEquivalencias.xlsx
     - Enlaces a convocatorias configurables por Coordinación
     - Sin nombre personal para el Administrador y sin pestañas de Convocatorias/Consejos en su vista
     - Ordenamiento de cuentas (fecha asc/desc y rol alfabético) y filtros de bitácora (fecha, hora, usuario, buscador, orden asc/desc)
   ========================================================================== */

const AppState = {
  session: null,
  publicData: {
    modalidades: [],
    convocatorias: [],
    avisos: [],
    recursos: [],
    carreras: [],
  },
  curriculares: {},
  selectedModFilter: "TODAS",
  alumnoDashboard: null,
  equivalenciasDraft: [],
  coordDashboard: null,
  coordSelectedExpediente: null,
  adminDashboard: null,
};

function esc(val) {
  if (val === null || val === undefined) return "";
  return String(val)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function obtenerPromedioMinimoCarrera(carrera) {
  const c = String(carrera || "").toLowerCase();
  return c.includes("licenciatura") ? 8.5 : 8.0;
}

function showToast(msg, isError = false) {
  const container = document.getElementById("toastContainer");
  if (!container) return;
  const el = document.createElement("div");
  el.className = "toast" + (isError ? " toast-error" : "");
  el.textContent = msg;
  container.appendChild(el);
  setTimeout(() => {
    el.remove();
  }, 4500);
}

async function apiGet(url) {
  const res = await fetch(url, { credentials: "same-origin" });
  return res.json();
}

async function apiPost(url, payload) {
  const res = await fetch(url, {
    method: "POST",
    credentials: "same-origin",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload || {}),
  });
  return res.json();
}

function openModal(title, bodyHtml, footerHtml) {
  document.getElementById("modalTitle").textContent = title;
  document.getElementById("modalBody").innerHTML = bodyHtml;
  document.getElementById("modalFooter").innerHTML = footerHtml || "";
  document.getElementById("modalOverlay").classList.remove("hidden");
}

function closeModal() {
  document.getElementById("modalOverlay").classList.add("hidden");
}

function statusBadgeHtml(estado) {
  const st = (estado || "pendiente").toLowerCase();
  const label = st.toUpperCase();
  return `<span class="status-badge status-${esc(st)}">${esc(label)}</span>`;
}

/* --------------------------------------------------------------------------
   Navegación entre vistas y Control de Acceso Basado en Roles
   -------------------------------------------------------------------------- */
function navigateTo(viewName) {
  // Si el administrador está en sesión, su única vista principal es 'admin' (sin pestañas de Convocatorias ni Consejos)
  if (AppState.session && AppState.session.rol === "administrador" && (viewName === "convocatorias" || viewName === "consejos" || viewName === "nominacion")) {
    viewName = "admin";
  }

  if (viewName === "nominacion") {
    if (!AppState.session) {
      showToast("Inicia sesión con tu número de boleta para acceder al módulo de Nominación.");
      viewName = "login";
    } else if (AppState.session.rol === "coordinador") {
      viewName = "coordinacion";
    } else if (AppState.session.rol === "administrador") {
      viewName = "admin";
    }
  }

  if (viewName === "coordinacion" && (!AppState.session || AppState.session.rol !== "coordinador")) {
    showToast("Acceso reservado a la Coordinación de Movilidad Académica.", true);
    return;
  }
  if (viewName === "admin" && (!AppState.session || AppState.session.rol !== "administrador")) {
    showToast("Acceso reservado al Administrador del Sistema.", true);
    return;
  }

  document.querySelectorAll(".view-section").forEach((sec) => sec.classList.add("hidden"));
  const target = document.getElementById(`view-${viewName}`);
  if (target) target.classList.remove("hidden");

  document.querySelectorAll(".main-nav .nav-link").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === viewName);
  });

  if (viewName === "nominacion" && AppState.session && AppState.session.rol === "alumno") {
    loadAlumnoDashboard();
  } else if (viewName === "coordinacion" && AppState.session && AppState.session.rol === "coordinador") {
    loadCoordinacionDashboard();
  } else if (viewName === "admin" && AppState.session && AppState.session.rol === "administrador") {
    loadAdminDashboard();
  } else if (viewName === "consejos") {
    renderMapaCurricularTable();
  }
}

function updateHeaderSessionUI() {
  const guestActions = document.getElementById("guestActions");
  const userActions = document.getElementById("userActions");
  const notifWrapper = document.getElementById("notifWrapper");
  const navConvocatorias = document.getElementById("navConvocatorias");
  const navConsejos = document.getElementById("navConsejos");
  const navNominacion = document.getElementById("navNominacion");
  const navCoordinacion = document.getElementById("navCoordinacion");
  const navAdmin = document.getElementById("navAdmin");

  if (!AppState.session) {
    guestActions.classList.remove("hidden");
    userActions.classList.add("hidden");
    notifWrapper.classList.add("hidden");
    navConvocatorias.classList.remove("hidden");
    navConsejos.classList.remove("hidden");
    navNominacion.classList.remove("hidden");
    navCoordinacion.classList.add("hidden");
    navAdmin.classList.add("hidden");
    return;
  }

  guestActions.classList.add("hidden");
  userActions.classList.remove("hidden");
  notifWrapper.classList.remove("hidden");

  const u = AppState.session;
  document.getElementById("sessionRoleTag").textContent = u.rol.toUpperCase();

  // El administrador no muestra ningún nombre personal; los demás roles muestran su nombre y usuario/boleta
  if (u.rol === "administrador") {
    document.getElementById("sessionUserName").textContent = "";
  } else {
    const fullName = `${u.nombre || ""} ${u.apellidos || ""}`.trim();
    document.getElementById("sessionUserName").textContent = fullName ? `${fullName} (${u.username})` : u.username;
  }

  // Ocultar "Convocatorias y Avisos" y "Consejos y Mapas Curriculares" de la vista del Administrador
  const isAdmin = u.rol === "administrador";
  const isCoord = u.rol === "coordinador";
  navConvocatorias.classList.toggle("hidden", isAdmin);
  navConsejos.classList.toggle("hidden", isAdmin);
  navNominacion.classList.toggle("hidden", u.rol !== "alumno");
  navCoordinacion.classList.toggle("hidden", !isCoord);
  navAdmin.classList.toggle("hidden", !isAdmin);

  applyRoleSpecificViews();
  refreshNotifications();
}

function applyRoleSpecificViews() {
  const isCoord = Boolean(AppState.session && AppState.session.rol === "coordinador");

  // En "Convocatorias y Avisos": cambiar el botón "Postularme / Mi Nominación" por "Nominaciones" para Coordinación
  const btnHero = document.getElementById("btnHeroNominarme");
  if (btnHero) {
    btnHero.textContent = isCoord ? "Nominaciones" : "Postularme / Mi Nominación";
  }

  // En "Consejos y Mapas Curriculares" para Coordinación:
  // - Quitar la primera parte del Formato Oficial de Equivalencias Académicas
  // - Eliminar de su vista la pestaña de Mapas Curriculares UPIICSA
  // - Mostrar botones para agregar pasos a la guía y agregar preguntas frecuentes
  const calloutFormato = document.getElementById("calloutFormatoEquivalencias");
  if (calloutFormato) {
    calloutFormato.classList.toggle("hidden", isCoord);
  }

  const btnTabMapas = document.getElementById("btnTabMapas");
  const paneMapas = document.getElementById("tab-mapas");
  const btnTabFaq = document.getElementById("btnTabFaq");
  if (btnTabMapas) {
    btnTabMapas.classList.toggle("hidden", isCoord);
    if (isCoord && paneMapas && !paneMapas.classList.contains("hidden")) {
      paneMapas.classList.add("hidden");
      document.getElementById("tab-institucion").classList.remove("hidden");
      btnTabMapas.classList.remove("active");
      document.getElementById("btnTabInstitucion").classList.add("active");
    }
  }
  if (btnTabFaq) {
    btnTabFaq.textContent = isCoord ? "2. Preguntas Frecuentes (FAQ)" : "3. Preguntas Frecuentes (FAQ)";
  }

  const btnAddGuia = document.getElementById("btnAgregarPasoGuia");
  if (btnAddGuia) btnAddGuia.classList.toggle("hidden", !isCoord);

  const btnAddFaq = document.getElementById("btnAgregarFaq");
  if (btnAddFaq) btnAddFaq.classList.toggle("hidden", !isCoord);
}

async function refreshNotifications() {
  if (!AppState.session) return;
  const data = await apiGet("/api/notificaciones");
  if (!data.ok) return;
  const list = data.notificaciones || [];
  const unread = list.filter((n) => !n.leida).length;
  const badge = document.getElementById("notifBadge");
  if (unread > 0) {
    badge.textContent = unread;
    badge.classList.remove("hidden");
  } else {
    badge.classList.add("hidden");
  }

  const container = document.getElementById("notifList");
  if (list.length === 0) {
    container.innerHTML = `<div class="notif-item text-muted">No tienes notificaciones internas registradas.</div>`;
    return;
  }
  container.innerHTML = list
    .map(
      (n) => `
      <div class="notif-item ${n.leida ? "" : "unread"}">
        <div>${esc(n.mensaje)}</div>
        <span class="notif-item-time">${esc(n.fecha_envio)}</span>
      </div>
    `
    )
    .join("");
}

/* --------------------------------------------------------------------------
   Carga de Información Pública (Convocatorias, Avisos, Consejos y Mapas)
   -------------------------------------------------------------------------- */
async function loadPublicInitialData() {
  const [pubRes, currRes, sessRes] = await Promise.all([
    apiGet("/api/public/initial"),
    apiGet("/api/public/curriculares"),
    apiGet("/api/session"),
  ]);

  if (pubRes.ok) {
    AppState.publicData = pubRes;
  }
  if (currRes.ok && currRes.mapas) {
    AppState.curriculares = currRes.mapas;
  }
  if (sessRes.ok && sessRes.autenticado) {
    AppState.session = sessRes.usuario;
  } else {
    AppState.session = null;
  }

  populateCarreraSelects();
  renderAvisosPublicos();
  renderConvocatoriasPublicas();
  renderConsejosContent();
  renderMapaCurricularTable();
  updateHeaderSessionUI();

  if (AppState.session && AppState.session.rol === "administrador") {
    navigateTo("admin");
  }
}

function populateCarreraSelects() {
  const carreras = Object.keys(AppState.curriculares);
  const regSelect = document.getElementById("regCarrera");
  const mapaSelect = document.getElementById("selectCarreraMapa");

  if (regSelect) {
    regSelect.innerHTML = carreras
      .map((c) => {
        const pMin = obtenerPromedioMinimoCarrera(c).toFixed(1);
        return `<option value="${esc(c)}">${esc(c)} (Promedio mín. ${pMin})</option>`;
      })
      .join("");
    updateRegistroPromedioHint();
  }
  if (mapaSelect) {
    mapaSelect.innerHTML = carreras.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
  }
}

function updateRegistroPromedioHint() {
  const regSelect = document.getElementById("regCarrera");
  const hint = document.getElementById("regCarreraPromedioHint");
  if (!regSelect || !hint) return;
  const carrera = regSelect.value;
  const pMin = obtenerPromedioMinimoCarrera(carrera);
  const tipo = pMin === 8.5 ? "Licenciatura" : "Ingeniería";
  hint.textContent = `Para ${carrera} (${tipo}), el promedio general mínimo requerido es ${pMin.toFixed(1)}.`;
}

function renderAvisosPublicos() {
  const grid = document.getElementById("avisosPublicosGrid");
  const avisos = AppState.publicData.avisos || [];
  if (avisos.length === 0) {
    grid.innerHTML = `<div class="card text-muted">No hay avisos vigentes publicados en este momento.</div>`;
    return;
  }
  grid.innerHTML = avisos
    .map(
      (a) => `
      <article class="aviso-card">
        <h4>${esc(a.titulo)}</h4>
        <p>${esc(a.contenido)}</p>
        <div class="aviso-meta">Publicado por ${esc(a.autor || "Coordinación de Movilidad")} · ${esc(a.fecha_publicacion)}</div>
      </article>
    `
    )
    .join("");
}

function renderConvocatoriasPublicas() {
  const grid = document.getElementById("convocatoriasGrid");
  const isCoord = Boolean(AppState.session && AppState.session.rol === "coordinador");
  const list = (AppState.publicData.convocatorias || []).filter(
    (c) => AppState.selectedModFilter === "TODAS" || c.modalidad_clave === AppState.selectedModFilter
  );

  if (list.length === 0) {
    grid.innerHTML = `<div class="card text-muted">No se encontraron convocatorias para el filtro seleccionado.</div>`;
    return;
  }

  grid.innerHTML = list
    .map((c) => {
      const reqItems = (c.requisitos || [])
        .map(
          (r) =>
            `<li><span><strong>${esc(r.nombre)}</strong> ${
              r.obligatorio ? '<small class="text-muted">(Obligatorio)</small>' : '<small class="text-muted">(Opcional)</small>'
            }</span></li>`
        )
        .join("");

      const estaActiva = c.estado === "abierta";
      const primaryActionBtn = isCoord
        ? `<button type="button" class="btn btn-primary btn-coord-goto-edit-conv" data-conv-id="${c.id_convocatoria}">
             Editar Convocatoria
           </button>`
        : `<button type="button" class="btn ${estaActiva ? "btn-primary" : "btn-outline"} btn-postular-conv" data-conv-id="${c.id_convocatoria}">
             ${estaActiva ? `Iniciar Nominación en ${esc(c.modalidad_clave)}` : "Convocatoria No Disponible"}
           </button>`;

      return `
        <article class="conv-card">
          <div>
            <div class="conv-top-tags">
              <span class="mod-tag">${esc(c.modalidad_clave)} · ${esc(c.periodo)}</span>
              ${statusBadgeHtml(c.estado)}
            </div>
            <h4>${esc(c.titulo)}</h4>
            <p class="text-muted">${esc(c.descripcion || "")}</p>

            <div class="conv-dates-box">
              <div>
                <span>Fecha de Apertura</span>
                <strong>${esc(c.fecha_apertura)}</strong>
              </div>
              <div>
                <span>Fecha Límite Entrega</span>
                <strong>${esc(c.fecha_cierre)}</strong>
              </div>
              <div>
                <span>Promedio por Carrera</span>
                <strong>Ing. ≥ 8.0 · Lic. ≥ 8.5</strong>
              </div>
            </div>

            <div class="conv-reqs-box">
              <strong>Requisitos de elegibilidad de la convocatoria:</strong>
              <ul>
                <li>Ser alumno(a) en situación académica <strong>regular</strong> (sin adeudos).</li>
                <li>Contar con más del <strong>${esc(c.creditos_minimos)}% de créditos</strong> aprobados.</li>
                <li>Promedio general mínimo: <strong>8.0 para Ingeniería</strong> y <strong>8.5 para Licenciatura</strong>.</li>
                <li>Propuesta de equivalencias académicas a partir del 4.º semestre.</li>
              </ul>
            </div>

            <strong>Documentos de nominación solicitados al alumno:</strong>
            <ul class="req-mini-list">${reqItems}</ul>
          </div>

          <div class="form-actions">
            ${primaryActionBtn}
            ${
              c.enlace_convocatoria
                ? `<a href="${esc(c.enlace_convocatoria)}" target="_blank" rel="noopener" class="btn btn-gold">
                     Ver Convocatoria Oficial &rarr;
                   </a>`
                : ""
            }
            <button type="button" class="btn btn-outline btn-go-consejos">
              Ver Guía y Equivalencias
            </button>
          </div>
        </article>
      `;
    })
    .join("");

  grid.querySelectorAll(".btn-postular-conv").forEach((btn) => {
    btn.addEventListener("click", () => {
      const convId = Number(btn.dataset.convId);
      handlePostularDesdeConvocatoria(convId);
    });
  });

  grid.querySelectorAll(".btn-coord-goto-edit-conv").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const convId = Number(btn.dataset.convId);
      navigateTo("coordinacion");
      await loadCoordinacionDashboard();
      // Activar la pestaña 2 de Gestión de Convocatorias y pre-cargar la convocatoria seleccionada
      document.querySelectorAll("#coordTabs .tab-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.tab === "coord-tab-convocatorias");
      });
      document.querySelectorAll(".coord-pane").forEach((p) => p.classList.add("hidden"));
      document.getElementById("coord-tab-convocatorias").classList.remove("hidden");

      const conv = (AppState.coordDashboard && AppState.coordDashboard.convocatorias || []).find(
        (x) => x.id_convocatoria === convId
      );
      if (conv) {
        document.getElementById("convId").value = conv.id_convocatoria;
        document.getElementById("convModalidad").value = conv.id_modalidad;
        document.getElementById("convPeriodo").value = conv.periodo;
        document.getElementById("convTitulo").value = conv.titulo;
        document.getElementById("convApertura").value = conv.fecha_apertura;
        document.getElementById("convCierre").value = conv.fecha_cierre;
        document.getElementById("convPromedio").value = conv.promedio_minimo;
        document.getElementById("convEstado").value = conv.estado;
        document.getElementById("convEnlace").value = conv.enlace_convocatoria || "";
        document.getElementById("convDescripcion").value = conv.descripcion || "";
        document.getElementById("formConvTitle").textContent = `Editando Convocatoria #${conv.id_convocatoria}`;
        document.getElementById("formConvocatoria").scrollIntoView({ behavior: "smooth", block: "start" });
      }
    });
  });

  grid.querySelectorAll(".btn-go-consejos").forEach((btn) => {
    btn.addEventListener("click", () => navigateTo("consejos"));
  });
}

function renderConsejosContent() {
  const recursos = AppState.publicData.recursos || [];
  const guias = recursos.filter((r) => r.categoria === "guia");
  const faqs = recursos.filter((r) => r.categoria === "faq");
  const isCoord = Boolean(AppState.session && AppState.session.rol === "coordinador");

  const guiasContainer = document.getElementById("guiasEquivalenciasList");
  guiasContainer.innerHTML = guias
    .map(
      (g) => `
      <div class="info-item-card">
        <div class="card-header-flex">
          <h4>${esc(g.titulo)}</h4>
          ${
            isCoord
              ? `<div class="controls-inline">
                   <button type="button" class="btn btn-outline btn-sm btn-edit-recurso" data-id="${g.id_recurso}" data-cat="guia">
                     Editar Paso
                   </button>
                   <button type="button" class="btn btn-danger btn-sm btn-delete-recurso" data-id="${g.id_recurso}" data-cat="guia" data-title="${esc(g.titulo)}">
                     Quitar Paso
                   </button>
                 </div>`
              : ""
          }
        </div>
        <p class="text-muted mt-sm">${esc(g.contenido)}</p>
      </div>
    `
    )
    .join("");

  const faqContainer = document.getElementById("faqList");
  faqContainer.innerHTML = faqs
    .map(
      (f) => `
      <div class="faq-item">
        <div class="card-header-flex">
          <h4>${esc(f.titulo)}</h4>
          ${
            isCoord
              ? `<div class="controls-inline">
                   <button type="button" class="btn btn-outline btn-sm btn-edit-recurso" data-id="${f.id_recurso}" data-cat="faq">
                     Editar FAQ
                   </button>
                   <button type="button" class="btn btn-danger btn-sm btn-delete-recurso" data-id="${f.id_recurso}" data-cat="faq" data-title="${esc(f.titulo)}">
                     Eliminar FAQ
                   </button>
                 </div>`
              : ""
          }
        </div>
        <p class="mt-sm">${esc(f.contenido)}</p>
      </div>
    `
    )
    .join("");

  document.querySelectorAll(".btn-edit-recurso").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idRec = Number(btn.dataset.id);
      const cat = btn.dataset.cat;
      const item = recursos.find((x) => x.id_recurso === idRec);
      openRecursoModal(cat, item);
    });
  });

  document.querySelectorAll(".btn-delete-recurso").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idRec = Number(btn.dataset.id);
      const cat = btn.dataset.cat;
      const itemTitle = btn.dataset.title || "";
      const esGuia = cat === "guia";

      openModal(
        esGuia ? "Quitar Paso de la Guía" : "Eliminar Pregunta Frecuente (FAQ)",
        `<p>¿Confirmas que deseas eliminar ${esGuia ? "el siguiente paso de la guía" : "la siguiente pregunta frecuente"}?</p>
         <div class="info-item-card mt-sm"><strong>${esc(itemTitle)}</strong></div>`,
        `
          <button type="button" class="btn btn-outline" id="btnCancelDeleteRec">Cancelar</button>
          <button type="button" class="btn btn-danger" id="btnConfirmDeleteRec">Confirmar Eliminación</button>
        `
      );

      document.getElementById("btnCancelDeleteRec").addEventListener("click", closeModal);
      document.getElementById("btnConfirmDeleteRec").addEventListener("click", async () => {
        const res = await apiPost("/api/coordinacion/recurso/eliminar", { id_recurso: idRec });
        closeModal();
        if (!res.ok) {
          showToast(res.error || "No se pudo eliminar el elemento.", true);
          return;
        }
        showToast(res.mensaje);
        await loadPublicInitialData();
      });
    });
  });
}

function openRecursoModal(categoria, item = null) {
  const isGuia = categoria === "guia";
  const title = item
    ? isGuia
      ? "Editar Paso de la Guía de Equivalencias"
      : "Modificar Pregunta Frecuente (FAQ)"
    : isGuia
    ? "Agregar Nuevo Paso a la Guía de Equivalencias"
    : "Agregar Nueva Pregunta Frecuente (FAQ)";

  openModal(
    title,
    `
      <div class="form-group">
        <label for="modalRecTitulo">${isGuia ? "Título del Paso *" : "Pregunta Frecuente *"}</label>
        <input type="text" id="modalRecTitulo" class="form-input" value="${esc(item ? item.titulo : "")}" placeholder="${
      isGuia ? "Ej. Paso 4: Seguimiento de dictamen..." : "Ej. ¿Qué formato deben tener mis capturas?"
    }" />
      </div>
      <div class="form-group mt-sm">
        <label for="modalRecContenido">${isGuia ? "Descripción del Paso *" : "Respuesta Oficial *"}</label>
        <textarea id="modalRecContenido" class="form-textarea" rows="4" placeholder="Escribe el contenido detallado...">${esc(
          item ? item.contenido : ""
        )}</textarea>
      </div>
    `,
    `
      <button type="button" class="btn btn-outline" id="btnCancelRecursoModal">Cancelar</button>
      <button type="button" class="btn btn-primary" id="btnSaveRecursoModal">Guardar Cambios</button>
    `
  );

  document.getElementById("btnCancelRecursoModal").addEventListener("click", closeModal);
  document.getElementById("btnSaveRecursoModal").addEventListener("click", async () => {
    const titulo = document.getElementById("modalRecTitulo").value.trim();
    const contenido = document.getElementById("modalRecContenido").value.trim();
    if (!titulo || !contenido) {
      showToast("Completa el título y el contenido.", true);
      return;
    }
    const res = await apiPost("/api/coordinacion/recurso/guardar", {
      id_recurso: item ? item.id_recurso : 0,
      categoria,
      titulo,
      contenido,
    });
    if (!res.ok) {
      showToast(res.error || "No se pudo guardar.", true);
      return;
    }
    closeModal();
    showToast(res.mensaje);
    await loadPublicInitialData();
  });
}

function renderMapaCurricularTable() {
  const selectCarrera = document.getElementById("selectCarreraMapa");
  const selectSem = document.getElementById("selectSemestreMapa");
  const tbody = document.getElementById("tablaMapaCurricularBody");
  const pdfLink = document.getElementById("linkMapaPdfOficial");
  if (!selectCarrera || !tbody) return;

  const carrera = selectCarrera.value || Object.keys(AppState.curriculares)[0];
  const semFilter = selectSem.value || "TODOS";
  const mapa = AppState.curriculares[carrera];
  if (!mapa) return;

  if (pdfLink && mapa.archivo_pdf) {
    pdfLink.href = `/mapascurriculares/${encodeURIComponent(mapa.archivo_pdf)}`;
  }

  const materias = (mapa.materias || []).filter(
    (m) => semFilter === "TODOS" || String(m.semestre) === String(semFilter)
  );

  tbody.innerHTML = materias
    .map(
      (m) => `
      <tr>
        <td><strong>${esc(m.clave)}</strong></td>
        <td><span class="badge-green">${esc(m.semestre)}.º Semestre</span></td>
        <td><strong>${esc(m.nombre)}</strong></td>
        <td>${esc(m.teoria.toFixed(1))}</td>
        <td>${esc(m.practica.toFixed(1))}</td>
        <td>${esc(m.th.toFixed(1))}</td>
        <td><strong>${esc(m.creditos)} TEPIC</strong></td>
      </tr>
    `
    )
    .join("");
}

/* --------------------------------------------------------------------------
   Panel de Nominación del Alumno
   -------------------------------------------------------------------------- */
async function handlePostularDesdeConvocatoria(idConvocatoria) {
  if (!AppState.session) {
    showToast("Inicia sesión con tu boleta o crea tu cuenta para elegir tu convocatoria y postularte.");
    navigateTo("login");
    return;
  }
  if (AppState.session.rol !== "alumno") {
    showToast("Solo las cuentas de perfil Alumno pueden iniciar una postulación de movilidad.", true);
    return;
  }

  const convObj = (AppState.publicData.convocatorias || []).find((c) => c.id_convocatoria === idConvocatoria);
  if (convObj && convObj.estado !== "abierta") {
    const avisoBox = document.getElementById("boxAvisoConvNoDisponible");
    if (avisoBox) {
      avisoBox.innerHTML = `<strong>Convocatoria no disponible:</strong> La convocatoria <strong>${esc(convObj.titulo)}</strong> no se encuentra activa en este momento y no puede seleccionarse.`;
      avisoBox.classList.remove("hidden");
    }
    showToast("La convocatoria seleccionada no está disponible porque no se encuentra activa.", true);
    return;
  }

  const res = await apiPost("/api/alumno/postular", { id_convocatoria: idConvocatoria });
  if (!res.ok) {
    const avisoBox = document.getElementById("boxAvisoConvNoDisponible");
    if (avisoBox) {
      avisoBox.innerHTML = `<strong>Aviso:</strong> ${esc(res.error)}`;
      avisoBox.classList.remove("hidden");
    }
    showToast(res.error || "No fue posible iniciar la postulación.", true);
    return;
  }
  showToast(res.mensaje);
  navigateTo("nominacion");
}

async function loadAlumnoDashboard() {
  const container = document.getElementById("alumnoNominacionContent");
  const summaryEl = document.getElementById("alumnoProfileSummary");
  container.innerHTML = `<div class="card">Cargando expediente de nominación...</div>`;

  const res = await apiGet("/api/alumno/dashboard");
  if (!res.ok) {
    container.innerHTML = `<div class="alert-box alert-danger">${esc(res.error)}</div>`;
    return;
  }

  AppState.alumnoDashboard = res;
  const al = res.alumno;
  const pMinCarrera = obtenerPromedioMinimoCarrera(al.carrera).toFixed(1);
  summaryEl.innerHTML = `
    <div><strong>Alumno(a):</strong> ${esc(al.nombre)} ${esc(al.apellidos)}</div>
    <div><strong>Boleta:</strong> <code>${esc(al.boleta)}</code></div>
    <div><strong>Carrera:</strong> ${esc(al.carrera)} <small class="text-muted">(Mín. ${pMinCarrera})</small></div>
    <div><strong>Avance Créditos:</strong> ${esc(al.porcentaje_creditos)}%</div>
    <div><strong>Promedio:</strong> ${esc(al.promedio)}</div>
    <div><strong>Estatus:</strong> ${al.es_regular ? '<span class="status-badge status-aceptado">REGULAR</span>' : "Irregular"}</div>
  `;

  const postulaciones = res.postulaciones || [];
  const activa = postulaciones.find((p) => p.activa);

  if (!activa) {
    const todasConvs = AppState.publicData.convocatorias || [];
    container.innerHTML = `
      <div class="card">
        <h3>Selecciona tu Convocatoria de Movilidad Académica</h3>
        <p class="text-muted mt-sm">
          Elige una de las convocatorias activas (PROMAI, PROMAN o PFL) para habilitar la carga de tus documentos de nominación
          y tu tabla interactiva de equivalencias académicas. Si una convocatoria no está activa, no podrá seleccionarse.
        </p>
        <div id="boxAvisoConvNoDisponible" class="alert-box alert-danger hidden mt-sm"></div>
        <div class="convocatorias-grid mt-md">
          ${todasConvs
            .map((c) => {
              const estaActiva = c.estado === "abierta";
              return `
              <div class="conv-card" style="${estaActiva ? "" : "opacity:0.78;border-top-color:#9b1c1c"}">
                <div>
                  <div class="conv-top-tags">
                    <span class="mod-tag">${esc(c.modalidad_clave)} · ${esc(c.periodo)}</span>
                    ${statusBadgeHtml(c.estado)}
                  </div>
                  <h4 class="mt-sm">${esc(c.titulo)}</h4>
                  <p class="text-muted">${esc(c.descripcion)}</p>
                  <p class="mt-sm"><small><strong>Cierre:</strong> ${esc(c.fecha_cierre)} · <strong>Promedio mín. tu carrera:</strong> ${pMinCarrera}</small></p>
                  ${
                    !estaActiva
                      ? `<div class="alert-box alert-danger mt-sm" style="padding:0.5rem 0.7rem;font-size:0.78rem">
                           Esta convocatoria no está disponible actualmente.
                         </div>`
                      : ""
                  }
                </div>
                <div class="form-actions mt-md">
                  <button type="button" class="btn ${estaActiva ? "btn-primary" : "btn-outline"} btn-init-post" data-id="${c.id_convocatoria}" data-activa="${estaActiva ? "1" : "0"}">
                    ${estaActiva ? "Elegir esta Convocatoria e Iniciar Nominación" : "Convocatoria No Disponible"}
                  </button>
                  ${
                    c.enlace_convocatoria
                      ? `<a href="${esc(c.enlace_convocatoria)}" target="_blank" rel="noopener" class="btn btn-outline">Ver Convocatoria</a>`
                      : ""
                  }
                </div>
              </div>
            `;
            })
            .join("")}
        </div>
      </div>
    `;

    container.querySelectorAll(".btn-init-post").forEach((btn) => {
      btn.addEventListener("click", () => handlePostularDesdeConvocatoria(Number(btn.dataset.id)));
    });
    return;
  }

  const prop = activa.propuesta_equivalencia;
  AppState.equivalenciasDraft = prop && prop.detalles ? prop.detalles.map((d) => ({ ...d })) : [];

  renderPostulacionActivaAlumno(activa, res.mapa_curricular);
}

function renderPostulacionActivaAlumno(post, mapaCurricular) {
  const container = document.getElementById("alumnoNominacionContent");
  const resCheck = post.resumen_checklist;
  const prop = post.propuesta_equivalencia || { institucion_destino: "", programa_destino: "" };
  const materiasCarrera = (mapaCurricular && mapaCurricular.materias) || [];

  const checklistRows = (post.checklist || [])
    .map((item) => {
      const hasDoc = Boolean(item.id_documento);
      const isRechazado = item.estado_revision === "rechazado";
      const isAceptado = item.estado_revision === "aceptado";
      const fmtUpper = String(item.formato_permitido || "PDF").toUpperCase();
      const esCapturaForm = fmtUpper.includes("JPEG") || fmtUpper.includes("PNG") || String(item.nombre || "").toUpperCase().includes("CAPTURA");
      const acceptAttr = esCapturaForm ? ".pdf,.jpg,.jpeg,.png" : ".pdf,.xlsx";

      return `
        <tr>
          <td>
            <strong>${esc(item.nombre)}</strong>
            ${item.obligatorio ? '<span class="badge-green">Obligatorio</span>' : '<span class="badge-green" style="background:#f3f4f6;color:#374151;border-color:#d1d5db">Opcional</span>'}
            <div class="text-muted" style="font-size:0.78rem">${esc(item.descripcion || "")}</div>
            <small class="text-muted">Formato aceptado: ${esc(item.formato_permitido)}</small>
          </td>
          <td>${hasDoc ? statusBadgeHtml(item.estado_revision) : (item.obligatorio ? statusBadgeHtml("pendiente") : '<span class="text-muted">Opcional (Sin cargar)</span>')}</td>
          <td>
            ${
              hasDoc
                ? `
                  <div><strong>${esc(item.nombre_original)}</strong></div>
                  <small class="text-muted">Cargado: ${esc(item.fecha_carga)}</small>
                  <div class="mt-sm">
                    <a href="/api/documentos/ver?id_documento=${item.id_documento}" target="_blank" rel="noopener" class="btn btn-outline btn-sm">Visualizar Archivo</a>
                    <a href="/api/documentos/descargar?id_documento=${item.id_documento}" class="btn btn-outline btn-sm">Descargar</a>
                  </div>
                `
                : `<span class="text-muted">Sin archivo cargado</span>`
            }
            ${
              isRechazado && item.observacion_rechazo
                ? `<div class="alert-box alert-danger mt-sm"><strong>Motivo de rechazo (Coordinación):</strong> ${esc(item.observacion_rechazo)}</div>`
                : ""
            }
          </td>
          <td>
            ${
              isAceptado
                ? `<span class="text-muted">Documento validado ✓</span>`
                : `
                  <label class="btn btn-primary btn-sm" style="cursor:pointer">
                    ${hasDoc ? (isRechazado ? "Corregir y Reemplazar Archivo" : "Reemplazar Archivo") : "Subir Archivo"}
                    <input type="file" accept="${acceptAttr}" class="hidden input-file-req" data-nom="${post.id_nominacion}" data-req="${item.id_conv_req}" />
                  </label>
                `
            }
          </td>
        </tr>
      `;
    })
    .join("");

  const buildOpcionesMateriasPorSemestre = (semFilter) => {
    const semestres = [4, 5, 6, 7, 8];
    const filtradas = materiasCarrera.filter(
      (m) => semFilter === "TODOS" || String(m.semestre) === String(semFilter)
    );
    const htmlGroups = [];
    for (const sem of semestres) {
      const matsSem = filtradas.filter((m) => Number(m.semestre) === sem);
      if (matsSem.length === 0) continue;
      const opts = matsSem
        .map(
          (m) =>
            `<option value="${esc(m.clave)}" data-semestre="${esc(m.semestre)}" data-nombre="${esc(m.nombre)}" data-creditos="${esc(m.creditos)}">[${esc(m.clave)}] ${esc(m.nombre)} (${esc(m.creditos)} créd. TEPIC)</option>`
        )
        .join("");
      htmlGroups.push(`<optgroup label="${sem}.º Semestre">${opts}</optgroup>`);
    }
    return htmlGroups.join("");
  };

  const opcionesMaterias = buildOpcionesMateriasPorSemestre("TODOS");

  container.innerHTML = `
    <!-- Resumen de Estado General de la Postulación -->
    <div class="card">
      <div class="card-header-flex">
        <div>
          <span class="mod-tag">${esc(post.modalidad_clave)} · Folio #${post.id_nominacion}</span>
          <h3 class="mt-sm">${esc(post.convocatoria_titulo)}</h3>
          <p class="text-muted">
            Fecha de apertura: <strong>${esc(post.fecha_apertura)}</strong> · Fecha límite de entrega: <strong>${esc(post.fecha_cierre)}</strong>
            ${
              post.enlace_convocatoria
                ? ` · <a href="${esc(post.enlace_convocatoria)}" target="_blank" rel="noopener" class="btn-link-sm">Abrir enlace oficial de la convocatoria &rarr;</a>`
                : ""
            }
          </p>
        </div>
        <div style="text-align:right">
          <div class="text-muted" style="font-size:0.78rem">Estado General de la Postulación:</div>
          <div class="mt-sm">${statusBadgeHtml(post.estado_general)}</div>
        </div>
      </div>

      <div class="mt-md">
        <div class="card-header-flex" style="font-size:0.84rem">
          <span><strong>Avance de Documentos de Nominación:</strong> ${resCheck.aceptados} aceptado(s) (${resCheck.cargados} cargado(s) de ${resCheck.obligatorios_total} obligatorios, ${resCheck.rechazados} rechazado(s))</span>
          <strong>${resCheck.porcentaje_avance}%</strong>
        </div>
        <div class="progress-track">
          <div class="progress-fill" style="width:${resCheck.porcentaje_avance}%"></div>
        </div>
      </div>

      ${
        post.observacion_general
          ? `<div class="alert-box ${post.estado_general === "rechazado" ? "alert-danger" : "alert-success"} mt-sm">
               <strong>Observación de la Coordinación de Movilidad:</strong> ${esc(post.observacion_general)}
             </div>`
          : ""
      }

      <div class="form-actions mt-md">
        <button type="button" class="btn btn-gold" id="btnEnviarRegistroNominacion" data-nom="${post.id_nominacion}">
          ${post.enviada_revision ? "Actualizar / Reenviar Registro de Nominación a Coordinación" : "Enviar Registro de Nominación a Revisión"}
        </button>
        ${
          post.enviada_revision
            ? `<span class="badge-green">✓ Registro enviado formalmente a la Coordinación</span>`
            : ""
        }
      </div>
    </div>

    <!-- Lista de Verificación y Carga de los 4 Documentos de Nominación -->
    <div class="card mt-md">
      <div class="card-header-flex">
        <div>
          <h3>1. Documentos de Nominación</h3>
          <p class="text-muted">
            Carga tus documentos solicitados: <strong>Certificado de inglés</strong>, <strong>Certificado adicional de idioma (opcional)</strong>,
            <strong>Captura de formulario UPIICSA</strong> y <strong>Captura de formulario IPN</strong>.
          </p>
        </div>
      </div>

      <div class="table-responsive mt-sm">
        <table class="data-table">
          <thead>
            <tr>
              <th>Documento de Nominación</th>
              <th>Estado de Revisión</th>
              <th>Archivo en Expediente y Observaciones</th>
              <th>Acción</th>
            </tr>
          </thead>
          <tbody>${checklistRows}</tbody>
        </table>
      </div>
    </div>

    <!-- Tabla de Equivalencias conforme a FormatoTablaEquivalencias.xlsx -->
    <div class="card mt-md">
      <div class="card-header-flex">
        <div>
          <h3>2. Tabla de Equivalencias Académicas (Formato Oficial UPIICSA · 4.º a 8.º Semestre)</h3>
          <p class="text-muted">
            Elabora tu tabla con el mismo formato del archivo oficial <code>FormatoTablaEquivalencias.xlsx</code> a partir de las unidades de aprendizaje de 4.º semestre en adelante de <strong>${esc(AppState.alumnoDashboard.alumno.carrera)}</strong>.
          </p>
        </div>
        <div class="controls-inline">
          <a href="/api/consejos/plantilla-equivalencias.xlsx" class="btn btn-outline btn-sm" download="FormatoTablaEquivalencias.xlsx">
            Descargar Formato en Blanco (.xlsx)
          </a>
          <a href="/api/equivalencias/exportar.xlsx?id_nominacion=${post.id_nominacion}" class="btn btn-gold" download>
            Exportar Mi Tabla a Excel (.xlsx)
          </a>
        </div>
      </div>

      <p class="disclaimer-text">
        Nota: Esta tabla organiza la propuesta del alumno conforme al formato oficial de equivalencias y permite su descarga en Excel (.xlsx).
        No constituye una equivalencia aprobada; el dictamen definitivo corresponde a las autoridades académicas autorizadas.
      </p>

      <div class="form-grid mt-md">
        <div class="form-group">
          <label for="eqInstDestino">Universidad Destino *</label>
          <input type="text" id="eqInstDestino" class="form-input" value="${esc(prop.institucion_destino)}" placeholder="Ej. Universidad Politécnica de Madrid / UNAM / UdeG" />
        </div>
        <div class="form-group">
          <label for="eqProgDestino">Programa Académico en Universidad Destino *</label>
          <input type="text" id="eqProgDestino" class="form-input" value="${esc(prop.programa_destino)}" placeholder="Ej. Grado en Ingeniería Informática" />
        </div>
      </div>

      <!-- Formulario alineado con las columnas de FormatoTablaEquivalencias.xlsx -->
      <div class="card mt-md" style="background:#f8fbf9">
        <h4>Agregar Fila al Formato de Tabla de Equivalencias</h4>
        <div class="form-grid mt-sm">
          <div class="form-group">
            <label for="eqFilterSemestre">Filtrar Materias por Semestre (4.º a 8.º)</label>
            <select id="eqFilterSemestre" class="form-select">
              <option value="TODOS">Todos los semestres (4.º a 8.º)</option>
              <option value="4">4.º Semestre</option>
              <option value="5">5.º Semestre</option>
              <option value="6">6.º Semestre</option>
              <option value="7">7.º Semestre</option>
              <option value="8">8.º Semestre</option>
            </select>
          </div>
          <div class="form-group">
            <label for="eqSelectMateriaUpiicsa">1. ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA) *</label>
            <select id="eqSelectMateriaUpiicsa" class="form-select">${opcionesMaterias}</select>
          </div>
          <div class="form-group">
            <label for="eqClaveDestino">2. Código (si existe) en Universidad Destino</label>
            <input type="text" id="eqClaveDestino" class="form-input" placeholder="Escribe aquí el código de la materia en la uni destino" />
          </div>
          <div class="form-group">
            <label for="eqMateriaDestino">3. Materia en Universidad Destino *</label>
            <input type="text" id="eqMateriaDestino" class="form-input" placeholder="Nombre de la materia en la Universidad Destino" />
          </div>
          <div class="form-group full-width">
            <label for="eqSugerencia">4. Sugerencia de Equivalencia (Materia de la UPIICSA que consideras equivalente en tu universidad destino)</label>
            <input type="text" id="eqSugerencia" class="form-input" placeholder="Listado de materias de la UPIICSA que consideres tienen equivalencia (no es necesario ordenarlas 1 a 1)" />
          </div>
          <div class="form-actions full-width">
            <button type="button" class="btn btn-outline" id="btnAddRowEquivalencia">
              + Agregar Fila a la Tabla de Equivalencias
            </button>
          </div>
        </div>
      </div>

      <div class="table-responsive mt-md">
        <table class="data-table excel-format-table">
          <thead>
            <tr>
              <th class="th-upiicsa-yellow">Semestre</th>
              <th class="th-upiicsa-yellow">ME FALTAN CURSAR ESTAS MATERIAS (UPIICSA):</th>
              <th class="th-destino-blue">Código Uni Destino</th>
              <th class="th-destino-blue">Materias en Universidad Destino</th>
              <th class="th-sugerencia-green">Sugerencia de Equivalencia</th>
              <th>Acción</th>
            </tr>
          </thead>
          <tbody id="eqDraftTableBody"></tbody>
        </table>
      </div>

      <div class="form-actions mt-md">
        <button type="button" class="btn btn-primary" id="btnGuardarPropuestaEq" data-nom="${post.id_nominacion}">
          Guardar Tabla de Equivalencias
        </button>
        <a href="/api/equivalencias/exportar.xlsx?id_nominacion=${post.id_nominacion}" class="btn btn-outline" download>
          Descargar Mi Tabla en Formato Excel (.xlsx)
        </a>
      </div>
    </div>
  `;

  // Filtro por semestre y sincronización de sugerencia en tabla de equivalencias
  const selFilterSem = document.getElementById("eqFilterSemestre");
  const selMateria = document.getElementById("eqSelectMateriaUpiicsa");
  const inpSugerencia = document.getElementById("eqSugerencia");
  if (selMateria && inpSugerencia) {
    const syncSug = () => {
      const opt = selMateria.options[selMateria.selectedIndex];
      if (opt && !inpSugerencia.value.trim()) {
        inpSugerencia.placeholder = `Ej. ${opt.dataset.nombre}`;
      }
    };
    if (selFilterSem) {
      selFilterSem.addEventListener("change", () => {
        selMateria.innerHTML = buildOpcionesMateriasPorSemestre(selFilterSem.value);
        syncSug();
      });
    }
    selMateria.addEventListener("change", syncSug);
    syncSug();
  }

  renderEquivalenciasDraftRows();

  // Eventos de carga de archivos
  container.querySelectorAll(".input-file-req").forEach((inp) => {
    inp.addEventListener("change", async (ev) => {
      const file = ev.target.files[0];
      if (!file) return;
      const idNom = Number(inp.dataset.nom);
      const idReq = Number(inp.dataset.req);

      if (file.size > 10 * 1024 * 1024) {
        showToast("El archivo supera el límite máximo permitido de 10 MB.", true);
        return;
      }

      const reader = new FileReader();
      reader.onload = async () => {
        const b64 = reader.result;
        const res = await apiPost("/api/alumno/documento/cargar", {
          id_nominacion: idNom,
          id_conv_req: idReq,
          nombre_archivo: file.name,
          contenido_base64: b64,
        });
        if (!res.ok) {
          showToast(res.error || "Error al subir el documento.", true);
          return;
        }
        showToast(res.mensaje);
        loadAlumnoDashboard();
      };
      reader.readAsDataURL(file);
    });
  });

  // Agregar fila a la tabla de equivalencias
  document.getElementById("btnAddRowEquivalencia").addEventListener("click", () => {
    const sel = document.getElementById("eqSelectMateriaUpiicsa");
    const opt = sel.options[sel.selectedIndex];
    if (!opt) return;

    const claveUp = opt.value;
    const semUp = Number(opt.dataset.semestre || 7);
    const matUp = opt.dataset.nombre;
    const credUp = Number(opt.dataset.creditos || 0);
    const claveDest = document.getElementById("eqClaveDestino").value.trim() || "S/C";
    const matDest = document.getElementById("eqMateriaDestino").value.trim();
    const sug = document.getElementById("eqSugerencia").value.trim() || matUp;

    if (!matDest) {
      showToast("Ingresa el nombre de la materia en la Universidad Destino.", true);
      return;
    }

    AppState.equivalenciasDraft.push({
      semestre_upiicsa: semUp,
      clave_upiicsa: claveUp,
      materia_upiicsa: matUp,
      creditos_upiicsa: credUp,
      clave_destino: claveDest,
      materia_destino: matDest,
      sugerencia_equivalencia: sug,
      observaciones: sug,
    });

    document.getElementById("eqClaveDestino").value = "";
    document.getElementById("eqMateriaDestino").value = "";
    document.getElementById("eqSugerencia").value = "";
    renderEquivalenciasDraftRows();
  });

  // Guardar tabla de equivalencias
  document.getElementById("btnGuardarPropuestaEq").addEventListener("click", async (ev) => {
    const idNom = Number(ev.currentTarget.dataset.nom);
    const instDestino = document.getElementById("eqInstDestino").value.trim();
    const progDestino = document.getElementById("eqProgDestino").value.trim();

    const res = await apiPost("/api/alumno/equivalencias/guardar", {
      id_nominacion: idNom,
      institucion_destino: instDestino,
      programa_destino: progDestino,
      detalles: AppState.equivalenciasDraft,
    });
    if (!res.ok) {
      showToast(res.error || "No se pudo guardar la tabla.", true);
      return;
    }
    showToast(res.mensaje);
  });

  // Enviar registro final de nominación
  document.getElementById("btnEnviarRegistroNominacion").addEventListener("click", async (ev) => {
    const idNom = Number(ev.currentTarget.dataset.nom);
    const res = await apiPost("/api/alumno/enviar-nominacion", { id_nominacion: idNom });
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    loadAlumnoDashboard();
    refreshNotifications();
  });
}

function renderEquivalenciasDraftRows() {
  const tbody = document.getElementById("eqDraftTableBody");
  if (!tbody) return;

  if (AppState.equivalenciasDraft.length === 0) {
    tbody.innerHTML = `<tr><td colspan="6" class="text-muted">No has agregado filas a tu tabla de equivalencias. Selecciona una unidad de aprendizaje de 4.º semestre en adelante arriba y pulsa "+ Agregar Fila a la Tabla de Equivalencias".</td></tr>`;
    return;
  }

  // Ordenar por semestre y separar visualmente cada bloque por semestre
  AppState.equivalenciasDraft.sort((a, b) => Number(a.semestre_upiicsa || 7) - Number(b.semestre_upiicsa || 7));

  let lastSem = null;
  const rowsHtml = [];
  AppState.equivalenciasDraft.forEach((d, idx) => {
    const sem = Number(d.semestre_upiicsa || 7);
    if (sem !== lastSem) {
      rowsHtml.push(
        `<tr style="background:#e6f4ed">
           <td colspan="6" style="font-weight:800;color:#004222;padding:0.45rem 0.85rem;border-top:2px solid #006837">
             ${esc(sem)}.º Semestre
           </td>
         </tr>`
      );
      lastSem = sem;
    }
    rowsHtml.push(`
      <tr>
        <td><span class="badge-green">${esc(sem)}.º Semestre</span></td>
        <td><strong>${esc(d.materia_upiicsa)}</strong> <small class="text-muted">(${esc(d.clave_upiicsa)})</small></td>
        <td><code>${esc(d.clave_destino)}</code></td>
        <td><strong>${esc(d.materia_destino)}</strong></td>
        <td>${esc(d.sugerencia_equivalencia || d.observaciones || d.materia_upiicsa)}</td>
        <td>
          <button type="button" class="btn btn-danger btn-sm btn-remove-eq" data-idx="${idx}">Quitar</button>
        </td>
      </tr>
    `);
  });

  tbody.innerHTML = rowsHtml.join("");

  tbody.querySelectorAll(".btn-remove-eq").forEach((btn) => {
    btn.addEventListener("click", () => {
      const i = Number(btn.dataset.idx);
      AppState.equivalenciasDraft.splice(i, 1);
      renderEquivalenciasDraftRows();
    });
  });
}

/* --------------------------------------------------------------------------
   Perfil Coordinación de Movilidad Académica
   -------------------------------------------------------------------------- */
async function loadCoordinacionDashboard() {
  const res = await apiGet("/api/coordinacion/dashboard");
  if (!res.ok) {
    showToast(res.error || "Error al cargar el panel de coordinación.", true);
    return;
  }
  AppState.coordDashboard = res;
  renderCoordPostulacionesTable();
  renderCoordConvocatoriasList();
  renderCoordAvisosList();
}

function renderCoordPostulacionesTable() {
  const tbody = document.getElementById("coordPostulacionesBody");
  if (!tbody || !AppState.coordDashboard) return;

  const estadoFilter = document.getElementById("coordFilterEstado").value || "TODOS";
  const searchQ = (document.getElementById("coordSearchBoleta").value || "").trim().toLowerCase();

  const rows = (AppState.coordDashboard.postulaciones || []).filter((p) => {
    if (estadoFilter !== "TODOS" && p.estado_general !== estadoFilter) return false;
    if (searchQ) {
      const hay = `${p.boleta} ${p.alumno_nombre} ${p.alumno_apellidos} ${p.carrera}`.toLowerCase();
      if (!hay.includes(searchQ)) return false;
    }
    return true;
  });

  if (rows.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" class="text-muted">No se encontraron expedientes con los criterios seleccionados.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows
    .map(
      (p) => `
      <tr>
        <td><strong>#${p.id_nominacion}</strong></td>
        <td>
          <strong>${esc(p.alumno_nombre)} ${esc(p.alumno_apellidos)}</strong>
          <div><code>Boleta: ${esc(p.boleta)}</code> · Prom: ${esc(p.promedio)} (${esc(p.porcentaje_creditos)}%)</div>
          <small class="text-muted">${esc(p.alumno_correo)}</small>
        </td>
        <td>${esc(p.carrera)}</td>
        <td>
          <span class="mod-tag">${esc(p.modalidad_clave)}</span>
          <div style="font-size:0.78rem">${esc(p.convocatoria_titulo)}</div>
        </td>
        <td>
          <strong>${p.docs_aceptados} aceptado(s)</strong>
          <div class="text-muted" style="font-size:0.76rem">
            Cargados: ${p.docs_cargados} · Pendientes rev.: ${p.docs_pendientes_revision} · Rechazados: ${p.docs_rechazados}
          </div>
        </td>
        <td>${statusBadgeHtml(p.estado_general)}</td>
        <td>${p.activa ? '<span class="status-badge status-activa">ACTIVA</span>' : '<span class="status-badge status-inactiva">CONCLUIDA</span>'}</td>
        <td>
          <div class="controls-inline">
            <button type="button" class="btn btn-primary btn-sm btn-open-exp" data-id="${p.id_nominacion}">
              Revisar Expediente
            </button>
            <a href="/api/coordinacion/respaldo-postulacion.zip?id_nominacion=${p.id_nominacion}" class="btn btn-outline btn-sm" download>
              Descargar ZIP
            </a>
          </div>
        </td>
      </tr>
    `
    )
    .join("");

  tbody.querySelectorAll(".btn-open-exp").forEach((btn) => {
    btn.addEventListener("click", () => openCoordinacionExpediente(Number(btn.dataset.id)));
  });
}

async function openCoordinacionExpediente(idNominacion) {
  const detailCard = document.getElementById("coordExpedienteDetail");
  detailCard.classList.remove("hidden");
  detailCard.innerHTML = `<p>Cargando detalle del expediente #${idNominacion}...</p>`;

  const res = await apiGet(`/api/coordinacion/expediente?id_nominacion=${idNominacion}`);
  if (!res.ok) {
    detailCard.innerHTML = `<div class="alert-box alert-danger">${esc(res.error)}</div>`;
    return;
  }

  const exp = res.expediente;
  AppState.coordSelectedExpediente = exp;

  const docsRows = (exp.checklist || [])
    .map((item) => {
      const hasDoc = Boolean(item.id_documento);
      const st = item.estado_revision || "pendiente";

      return `
        <tr>
          <td>
            <strong>${esc(item.nombre)}</strong>
            ${item.obligatorio ? '<span class="badge-green">Obligatorio</span>' : '<span class="badge-green" style="background:#f3f4f6;color:#374151;border-color:#d1d5db">Opcional</span>'}
            <div class="text-muted" style="font-size:0.78rem">${esc(item.descripcion || "")}</div>
          </td>
          <td>${hasDoc ? statusBadgeHtml(st) : '<span class="text-muted">No entregado</span>'}</td>
          <td>
            ${
              hasDoc
                ? `
                  <strong>${esc(item.nombre_original)}</strong>
                  <div class="mt-sm">
                    <a href="/api/documentos/ver?id_documento=${item.id_documento}" target="_blank" rel="noopener" class="btn btn-outline btn-sm">Visualizar PDF</a>
                    <a href="/api/documentos/descargar?id_documento=${item.id_documento}" class="btn btn-outline btn-sm">Descargar</a>
                  </div>
                `
                : `<span class="text-muted">Sin archivo adjunto</span>`
            }
            ${
              item.observacion_rechazo
                ? `<div class="alert-box alert-danger mt-sm"><strong>Observación registrada:</strong> ${esc(item.observacion_rechazo)}</div>`
                : ""
            }
          </td>
          <td>
            ${
              hasDoc
                ? `
                  <div class="controls-inline">
                    <button type="button" class="btn btn-primary btn-sm btn-coord-accept-doc" data-doc="${item.id_documento}">
                      Aceptar Documento
                    </button>
                    <button type="button" class="btn btn-danger btn-sm btn-coord-reject-doc" data-doc="${item.id_documento}" data-name="${esc(item.nombre)}">
                      Rechazar con Observación
                    </button>
                  </div>
                `
                : `<span class="text-muted">Esperando carga del alumno</span>`
            }
          </td>
        </tr>
      `;
    })
    .join("");

  const prop = exp.propuesta_equivalencia;
  const numMateriasPropuestas = prop && prop.detalles ? prop.detalles.length : 0;
  const mencionEquivalenciasHtml =
    numMateriasPropuestas > 0
      ? `<div class="alert-box alert-success mt-sm">
           <strong>El alumno ya cuenta con una propuesta de equivalencias registrada</strong>
           (${numMateriasPropuestas} materia(s) propuesta(s) para <strong>${esc(prop.institucion_destino || "Universidad Destino")}</strong> — ${esc(
          prop.programa_destino || "Programa Destino"
        )}).
         </div>`
      : `<div class="info-item-card mt-sm text-muted">
           El alumno aún no ha registrado materias en su propuesta de equivalencias académicas.
         </div>`;

  detailCard.innerHTML = `
    <div class="card-header-flex">
      <div>
        <span class="badge-green">Revisión Documental · Folio #${exp.id_nominacion}</span>
        <h3>${esc(exp.alumno_nombre)} ${esc(exp.alumno_apellidos)} — Boleta ${esc(exp.boleta)}</h3>
        <p class="text-muted">
          Carrera: <strong>${esc(exp.carrera)}</strong> · Promedio: <strong>${esc(exp.promedio)}</strong>
          · Créditos: <strong>${esc(exp.porcentaje_creditos)}%</strong> · Correo: <strong>${esc(exp.alumno_correo)}</strong>
        </p>
      </div>
      <div class="controls-inline">
        <a href="/api/equivalencias/exportar.xlsx?id_nominacion=${exp.id_nominacion}" class="btn btn-gold btn-sm" download>
          Descargar Propuesta Equivalencias (.xlsx)
        </a>
        <a href="/api/coordinacion/respaldo-postulacion.zip?id_nominacion=${exp.id_nominacion}" class="btn btn-outline btn-sm" download>
          Descargar Expediente Completo (.zip)
        </a>
      </div>
    </div>

    <h4 class="mt-md">Documentos de Nominación Cargados en el Expediente</h4>
    <div class="table-responsive mt-sm">
      <table class="data-table">
        <thead>
          <tr>
            <th>Documento de Nominación</th>
            <th>Estado</th>
            <th>Archivo y Observaciones</th>
            <th>Dictamen Documental</th>
          </tr>
        </thead>
        <tbody>${docsRows}</tbody>
      </table>
    </div>

    <h4 class="mt-lg">Propuesta de Equivalencias Académicas</h4>
    ${mencionEquivalenciasHtml}

    <h4 class="mt-lg">Estado General de la Nominación</h4>
    <form id="formDictamenGeneral" class="form-grid mt-sm">
      <div class="form-group">
        <label for="dictEstadoGen">Estado General de la Nominación *</label>
        <select id="dictEstadoGen" class="form-select">
          <option value="pendiente" ${exp.estado_general === "pendiente" ? "selected" : ""}>Pendiente</option>
          <option value="aceptado" ${exp.estado_general === "aceptado" ? "selected" : ""}>Aceptado (Expediente de Nominación Validado)</option>
          <option value="rechazado" ${exp.estado_general === "rechazado" ? "selected" : ""}>Rechazado / Con Observaciones</option>
        </select>
      </div>

      <div class="form-group">
        <label for="dictActiva">Vigencia de Postulación Activa *</label>
        <select id="dictActiva" class="form-select">
          <option value="1" ${exp.activa ? "selected" : ""}>Postulación Activa (en curso)</option>
          <option value="0" ${!exp.activa ? "selected" : ""}>Postulación Concluida (libera al alumno para otra convocatoria)</option>
        </select>
      </div>

      <div class="form-group full-width">
        <label for="dictObsGeneral">Observaciones generales para el alumno</label>
        <textarea id="dictObsGeneral" class="form-textarea" rows="2" placeholder="Observaciones sobre la revisión del expediente...">${esc(exp.observacion_general || "")}</textarea>
      </div>

      <div class="form-actions full-width">
        <button type="submit" class="btn btn-primary">Guardar Estado General y Enviar Alerta al Correo</button>
      </div>
    </form>
  `;

  detailCard.scrollIntoView({ behavior: "smooth", block: "start" });

  detailCard.querySelectorAll(".btn-coord-accept-doc").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const idDoc = Number(btn.dataset.doc);
      const r = await apiPost("/api/coordinacion/revisar-documento", {
        id_documento: idDoc,
        estado_revision: "aceptado",
        observacion_rechazo: "",
      });
      if (!r.ok) {
        showToast(r.error, true);
        return;
      }
      showToast(r.mensaje);
      openCoordinacionExpediente(idNominacion);
      loadCoordinacionDashboard();
    });
  });

  detailCard.querySelectorAll(".btn-coord-reject-doc").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idDoc = Number(btn.dataset.doc);
      const reqName = btn.dataset.name;
      openModal(
        `Rechazar Documento: ${reqName}`,
        `
          <p class="text-muted">Indica el motivo del rechazo o las correcciones que el alumno debe realizar para que reciba la alerta en su correo y notificación interna:</p>
          <div class="form-group mt-sm">
            <label for="modalRejectReason">Motivo del rechazo / Observación *</label>
            <textarea id="modalRejectReason" class="form-textarea" rows="3" placeholder="Ej. El documento no cuenta con sello legible o falta el folio completo..."></textarea>
          </div>
        `,
        `
          <button type="button" class="btn btn-outline" id="btnCancelReject">Cancelar</button>
          <button type="button" class="btn btn-danger" id="btnConfirmReject">Confirmar Rechazo y Enviar Alerta al Correo</button>
        `
      );

      document.getElementById("btnCancelReject").addEventListener("click", closeModal);
      document.getElementById("btnConfirmReject").addEventListener("click", async () => {
        const motivo = document.getElementById("modalRejectReason").value.trim();
        if (!motivo) {
          showToast("Debes escribir el motivo del rechazo para orientar al alumno.", true);
          return;
        }
        const r = await apiPost("/api/coordinacion/revisar-documento", {
          id_documento: idDoc,
          estado_revision: "rechazado",
          observacion_rechazo: motivo,
        });
        if (!r.ok) {
          showToast(r.error, true);
          return;
        }
        closeModal();
        showToast(r.mensaje);
        openCoordinacionExpediente(idNominacion);
        loadCoordinacionDashboard();
      });
    });
  });

  document.getElementById("formDictamenGeneral").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const estadoGen = document.getElementById("dictEstadoGen").value;
    const activa = document.getElementById("dictActiva").value === "1";
    const obsGen = document.getElementById("dictObsGeneral").value.trim();

    const r = await apiPost("/api/coordinacion/dictaminar-postulacion", {
      id_nominacion: idNominacion,
      estado_general: estadoGen,
      observacion_general: obsGen,
      activa: activa,
    });
    if (!r.ok) {
      showToast(r.error, true);
      return;
    }
    showToast(r.mensaje);
    openCoordinacionExpediente(idNominacion);
    loadCoordinacionDashboard();
  });
}

function renderCoordConvocatoriasList() {
  const container = document.getElementById("coordConvocatoriasList");
  if (!container || !AppState.coordDashboard) return;

  const list = AppState.coordDashboard.convocatorias || [];
  container.innerHTML = list
    .map(
      (c) => `
      <div class="info-item-card">
        <div class="card-header-flex">
          <span class="mod-tag">${esc(c.modalidad_clave)} · ${esc(c.periodo)}</span>
          ${statusBadgeHtml(c.estado)}
        </div>
        <h4 class="mt-sm">${esc(c.titulo)}</h4>
        <p class="text-muted">Apertura: ${esc(c.fecha_apertura)} · Cierre: ${esc(c.fecha_cierre)}</p>
        ${
          c.enlace_convocatoria
            ? `<p class="mt-sm"><a href="${esc(c.enlace_convocatoria)}" target="_blank" rel="noopener" class="btn-link-sm">Enlace: ${esc(c.enlace_convocatoria)}</a></p>`
            : `<p class="text-muted mt-sm"><small>Sin enlace externo asignado</small></p>`
        }
        <div class="mt-sm">
          <button type="button" class="btn btn-outline btn-sm btn-edit-conv" data-id="${c.id_convocatoria}">
            Editar Convocatoria / Enlace
          </button>
        </div>
      </div>
    `
    )
    .join("");

  container.querySelectorAll(".btn-edit-conv").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idC = Number(btn.dataset.id);
      const conv = list.find((x) => x.id_convocatoria === idC);
      if (!conv) return;
      document.getElementById("convId").value = conv.id_convocatoria;
      document.getElementById("convModalidad").value = conv.id_modalidad;
      document.getElementById("convPeriodo").value = conv.periodo;
      document.getElementById("convTitulo").value = conv.titulo;
      document.getElementById("convApertura").value = conv.fecha_apertura;
      document.getElementById("convCierre").value = conv.fecha_cierre;
      document.getElementById("convPromedio").value = conv.promedio_minimo;
      document.getElementById("convEstado").value = conv.estado;
      document.getElementById("convEnlace").value = conv.enlace_convocatoria || "";
      document.getElementById("convDescripcion").value = conv.descripcion || "";
      document.getElementById("formConvTitle").textContent = `Editando Convocatoria #${conv.id_convocatoria}`;
    });
  });
}

function renderCoordAvisosList() {
  const container = document.getElementById("coordAvisosList");
  if (!container || !AppState.coordDashboard) return;

  const list = AppState.coordDashboard.avisos || [];
  container.innerHTML = list
    .map(
      (a) => `
      <div class="info-item-card">
        <div class="card-header-flex">
          <strong>${esc(a.titulo)}</strong>
          ${a.vigente ? '<span class="status-badge status-activa">VIGENTE</span>' : '<span class="status-badge status-inactiva">OCULTO</span>'}
        </div>
        <p class="text-muted mt-sm">${esc(a.contenido)}</p>
        <div class="card-header-flex mt-sm">
          <small class="text-muted">${esc(a.fecha_publicacion)}</small>
          <button type="button" class="btn btn-outline btn-sm btn-toggle-aviso" data-id="${a.id_aviso}" data-vig="${a.vigente ? 0 : 1}">
            ${a.vigente ? "Ocultar Aviso" : "Reactivar Aviso"}
          </button>
        </div>
      </div>
    `
    )
    .join("");

  container.querySelectorAll(".btn-toggle-aviso").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const idA = Number(btn.dataset.id);
      const vig = Number(btn.dataset.vig) === 1;
      await apiPost("/api/coordinacion/aviso/estado", { id_aviso: idA, vigente: vig });
      loadCoordinacionDashboard();
      loadPublicInitialData();
    });
  });
}

/* --------------------------------------------------------------------------
   Panel del Administrador (Gestión de Cuentas con Ordenamiento, Respaldos y Trazabilidad con Filtros)
   -------------------------------------------------------------------------- */
async function loadAdminDashboard() {
  const res = await apiGet("/api/admin/dashboard");
  if (!res.ok) {
    showToast(res.error || "Error al cargar el panel de administración.", true);
    return;
  }
  AppState.adminDashboard = res;
  populateBitacoraUserFilter();
  renderAdminUsuariosTable();
  renderAdminRespaldosList();
  renderAdminBitacoraTable();
}

function populateBitacoraUserFilter() {
  const sel = document.getElementById("bitacoraUsuario");
  if (!sel || !AppState.adminDashboard) return;
  const currentVal = sel.value || "TODOS";
  const usersSet = new Set();
  (AppState.adminDashboard.bitacora || []).forEach((b) => {
    if (b.username) usersSet.add(b.username);
  });
  (AppState.adminDashboard.usuarios || []).forEach((u) => {
    if (u.username) usersSet.add(u.username);
  });
  const sortedUsers = Array.from(usersSet).sort((a, b) => a.localeCompare(b));
  sel.innerHTML =
    `<option value="TODOS">Todos los usuarios</option>` +
    sortedUsers.map((u) => `<option value="${esc(u)}">${esc(u)}</option>`).join("");
  if (sortedUsers.includes(currentVal)) {
    sel.value = currentVal;
  }
}

function renderAdminUsuariosTable() {
  const tbody = document.getElementById("adminUsuariosBody");
  if (!tbody || !AppState.adminDashboard) return;

  const sortMode = (document.getElementById("adminSortUsuarios") && document.getElementById("adminSortUsuarios").value) || "fecha_desc";
  const searchQ = ((document.getElementById("adminSearchUsuarios") && document.getElementById("adminSearchUsuarios").value) || "").trim().toLowerCase();

  const usuarios = (AppState.adminDashboard.usuarios || []).filter((u) => {
    if (!searchQ) return true;
    const text = `${u.username || ""} ${u.boleta || ""} ${u.nombre || ""} ${u.apellidos || ""} ${u.correo || ""} ${u.rol || ""} ${u.carrera || ""} ${u.cargo || ""} ${u.fecha_creacion || ""}`.toLowerCase();
    return text.includes(searchQ);
  });

  usuarios.sort((a, b) => {
    const fa = String(a.fecha_creacion || "");
    const fb = String(b.fecha_creacion || "");
    const ra = String(a.rol || "").toLowerCase();
    const rb = String(b.rol || "").toLowerCase();

    if (sortMode === "fecha_asc") {
      return fa.localeCompare(fb) || a.id_usuario - b.id_usuario;
    }
    if (sortMode === "fecha_desc") {
      return fb.localeCompare(fa) || b.id_usuario - a.id_usuario;
    }
    if (sortMode === "rol_asc") {
      return ra.localeCompare(rb) || fa.localeCompare(fb);
    }
    if (sortMode === "rol_desc") {
      return rb.localeCompare(ra) || fb.localeCompare(fa);
    }
    return 0;
  });

  if (usuarios.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" class="text-muted">No se encontraron cuentas registradas con el criterio de búsqueda ingresado.</td></tr>`;
    return;
  }

  tbody.innerHTML = usuarios
    .map((u) => {
      const detalle =
        u.rol === "alumno"
          ? `Boleta: ${u.boleta || u.username} · ${u.carrera || ""}`
          : u.rol === "coordinador"
          ? u.cargo || "Coordinación Movilidad"
          : "Administrador del Sistema";

      const isSelf = AppState.session && AppState.session.id_usuario === u.id_usuario;
      const nombreCompleto = u.rol === "administrador" ? "—" : `${u.nombre || ""} ${u.apellidos || ""}`.trim() || "—";

      return `
        <tr>
          <td>#${u.id_usuario}</td>
          <td><strong>${esc(u.username)}</strong></td>
          <td>${esc(nombreCompleto)}</td>
          <td>${esc(u.correo)}</td>
          <td><span class="mod-tag">${esc(u.rol.toUpperCase())}</span></td>
          <td><code>${esc(u.fecha_creacion || "—")}</code></td>
          <td>${esc(detalle)}</td>
          <td>${u.activo ? '<span class="status-badge status-activa">ACTIVA</span>' : '<span class="status-badge status-inactiva">INACTIVA</span>'}</td>
          <td>
            ${
              isSelf
                ? `<span class="text-muted">Sesión actual</span>`
                : `
                  <button type="button" class="btn ${u.activo ? "btn-danger" : "btn-primary"} btn-sm btn-toggle-user"
                          data-id="${u.id_usuario}" data-user="${esc(u.username)}" data-next="${u.activo ? 0 : 1}">
                    ${u.activo ? "Desactivar Cuenta" : "Reactivar Cuenta"}
                  </button>
                `
            }
          </td>
        </tr>
      `;
    })
    .join("");

  tbody.querySelectorAll(".btn-toggle-user").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idU = Number(btn.dataset.id);
      const uname = btn.dataset.user;
      const nextState = Number(btn.dataset.next) === 1;
      const verbo = nextState ? "reactivar" : "desactivar";

      openModal(
        `Confirmar ${nextState ? "Reactivación" : "Desactivación"} de Cuenta`,
        `<p>¿Confirmas que deseas <strong>${verbo}</strong> la cuenta del usuario <code>${esc(uname)}</code>?</p>
         <p class="text-muted mt-sm">Esta acción actualizará el estado de acceso inmediatamente y quedará registrada en la bitácora de trazabilidad.</p>`,
        `
          <button type="button" class="btn btn-outline" id="btnCancelToggleUser">Cancelar</button>
          <button type="button" class="btn ${nextState ? "btn-primary" : "btn-danger"}" id="btnConfirmToggleUser">
            Confirmar ${nextState ? "Reactivación" : "Desactivación"}
          </button>
        `
      );

      document.getElementById("btnCancelToggleUser").addEventListener("click", closeModal);
      document.getElementById("btnConfirmToggleUser").addEventListener("click", async () => {
        const r = await apiPost("/api/admin/cuentas/cambiar-estado", { id_usuario: idU, activo: nextState });
        closeModal();
        if (!r.ok) {
          showToast(r.error, true);
          return;
        }
        showToast(r.mensaje);
        loadAdminDashboard();
      });
    });
  });
}

function renderAdminRespaldosList() {
  const container = document.getElementById("adminRespaldosList");
  if (!container || !AppState.adminDashboard) return;

  const respaldos = AppState.adminDashboard.respaldos || [];
  if (respaldos.length === 0) {
    container.innerHTML = `<div class="alert-box alert-danger">No hay respaldos disponibles actualmente. Pulsa "Generar Nuevo Respaldo Ahora".</div>`;
    return;
  }

  container.innerHTML = `
    <div class="table-responsive">
      <table class="data-table">
        <thead>
          <tr>
            <th>Nombre del Archivo de Respaldo</th>
            <th>Fecha de Generación</th>
            <th>Ubicación en Servidor</th>
            <th>Tamaño</th>
            <th>Acción</th>
          </tr>
        </thead>
        <tbody>
          ${respaldos
            .map(
              (r) => `
              <tr>
                <td><strong>${esc(r.nombre)}</strong></td>
                <td>${esc(r.fecha)}</td>
                <td><code>${esc(r.ubicacion)}</code></td>
                <td>${(r.tamano_bytes / 1024).toFixed(1)} KB</td>
                <td>
                  <button type="button" class="btn btn-gold btn-sm btn-select-backup"
                          data-name="${esc(r.nombre)}" data-date="${esc(r.fecha)}" data-loc="${esc(r.ubicacion)}">
                    Seleccionar y Descargar Respaldo
                  </button>
                </td>
              </tr>
            `
            )
            .join("")}
        </tbody>
      </table>
    </div>
  `;

  container.querySelectorAll(".btn-select-backup").forEach((btn) => {
    btn.addEventListener("click", () => {
      const name = btn.dataset.name;
      const date = btn.dataset.date;
      const loc = btn.dataset.loc;

      openModal(
        "Confirmar Descarga de Respaldo del Sistema",
        `
          <p>Has seleccionado el siguiente respaldo integral (Base de datos + Repositorio de expedientes):</p>
          <div class="info-item-card mt-sm">
            <div><strong>Archivo:</strong> <code>${esc(name)}</code></div>
            <div><strong>Fecha de creación:</strong> ${esc(date)}</div>
            <div><strong>Ubicación local:</strong> <code>${esc(loc)}</code></div>
          </div>
          <p class="text-muted mt-sm">¿Confirmas la descarga del archivo de respaldo en tu dispositivo?</p>
        `,
        `
          <button type="button" class="btn btn-outline" id="btnCancelBackupDl">Cancelar</button>
          <a href="/api/admin/respaldos/descargar?archivo=${encodeURIComponent(name)}"
             class="btn btn-primary" id="btnConfirmBackupDl" download>
            Confirmar Descarga (.zip)
          </a>
        `
      );

      document.getElementById("btnCancelBackupDl").addEventListener("click", closeModal);
      document.getElementById("btnConfirmBackupDl").addEventListener("click", () => {
        setTimeout(() => {
          closeModal();
          showToast(`Descarga de respaldo '${name}' iniciada correctamente.`);
          loadAdminDashboard();
        }, 400);
      });
    });
  });
}

function renderAdminBitacoraTable() {
  const tbody = document.getElementById("adminBitacoraBody");
  if (!tbody || !AppState.adminDashboard) return;

  const fFecha = (document.getElementById("bitacoraFecha") && document.getElementById("bitacoraFecha").value) || "";
  const fHora = ((document.getElementById("bitacoraHora") && document.getElementById("bitacoraHora").value) || "").trim();
  const fUser = (document.getElementById("bitacoraUsuario") && document.getElementById("bitacoraUsuario").value) || "TODOS";
  const q = ((document.getElementById("bitacoraSearch") && document.getElementById("bitacoraSearch").value) || "").trim().toLowerCase();
  const orden = (document.getElementById("bitacoraOrden") && document.getElementById("bitacoraOrden").value) || "desc";

  const list = (AppState.adminDashboard.bitacora || []).filter((b) => {
    const fh = String(b.fecha_hora || "");
    const parts = fh.split(" ");
    const fechaPart = parts[0] || "";
    const horaPart = parts[1] || "";

    if (fFecha && fechaPart !== fFecha) return false;
    if (fHora && !horaPart.startsWith(fHora) && !horaPart.includes(fHora)) return false;
    if (fUser !== "TODOS" && (b.username || "") !== fUser) return false;
    if (q) {
      const text = `${b.accion} ${b.username || ""} ${b.rol || ""} ${b.entidad_afectada} ${b.detalle || ""} ${fh}`.toLowerCase();
      if (!text.includes(q)) return false;
    }
    return true;
  });

  list.sort((a, b) => {
    const fha = String(a.fecha_hora || "");
    const fhb = String(b.fecha_hora || "");
    if (orden === "asc") {
      return fha.localeCompare(fhb) || a.id_registro - b.id_registro;
    }
    return fhb.localeCompare(fha) || b.id_registro - a.id_registro;
  });

  if (list.length === 0) {
    tbody.innerHTML = `<tr><td colspan="8" class="text-muted">No se encontraron registros en la bitácora con los filtros seleccionados.</td></tr>`;
    return;
  }

  tbody.innerHTML = list
    .map((b) => {
      const fh = String(b.fecha_hora || "");
      const [fechaPart, horaPart] = fh.split(" ");
      return `
        <tr>
          <td>#${b.id_registro}</td>
          <td><code>${esc(fechaPart || fh)}</code></td>
          <td><code>${esc(horaPart || "—")}</code></td>
          <td><strong>${esc(b.username || "Sistema")}</strong></td>
          <td>${esc(b.rol || "—")}</td>
          <td><span class="badge-green">${esc(b.accion)}</span></td>
          <td>${esc(b.entidad_afectada)} ${b.id_entidad ? `#${b.id_entidad}` : ""}</td>
          <td>${esc(b.detalle || "")}</td>
        </tr>
      `;
    })
    .join("");
}

/* --------------------------------------------------------------------------
   Inicialización de Eventos del DOM
   -------------------------------------------------------------------------- */
document.addEventListener("DOMContentLoaded", () => {
  loadPublicInitialData();

  document.body.addEventListener("click", (ev) => {
    const viewBtn = ev.target.closest("[data-view]");
    if (viewBtn) {
      ev.preventDefault();
      navigateTo(viewBtn.dataset.view);
    }
  });

  document.getElementById("brandHome").addEventListener("click", () => {
    if (AppState.session && AppState.session.rol === "administrador") {
      navigateTo("admin");
    } else {
      navigateTo("convocatorias");
    }
  });
  document.getElementById("btnHeroNominarme").addEventListener("click", () => {
    if (AppState.session && AppState.session.rol === "coordinador") {
      navigateTo("coordinacion");
      document.querySelectorAll("#coordTabs .tab-btn").forEach((b) => {
        b.classList.toggle("active", b.dataset.tab === "coord-tab-expedientes");
      });
      document.querySelectorAll(".coord-pane").forEach((p) => p.classList.add("hidden"));
      document.getElementById("coord-tab-expedientes").classList.remove("hidden");
    } else {
      navigateTo("nominacion");
    }
  });
  document.getElementById("btnModalClose").addEventListener("click", closeModal);

  // Actualizar indicación de promedio mínimo cuando cambia la carrera en registro
  document.getElementById("regCarrera").addEventListener("change", updateRegistroPromedioHint);

  // Botones de Coordinación en Consejos para agregar paso a la guía o agregar FAQ
  document.getElementById("btnAgregarPasoGuia").addEventListener("click", () => openRecursoModal("guia", null));
  document.getElementById("btnAgregarFaq").addEventListener("click", () => openRecursoModal("faq", null));

  // Filtro de modalidades en convocatorias
  document.querySelectorAll("#modalidadFilters .pill-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#modalidadFilters .pill-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      AppState.selectedModFilter = btn.dataset.mod;
      renderConvocatoriasPublicas();
    });
  });

  // Pestañas del Módulo Consejos
  document.querySelectorAll("#consejosTabs .tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#consejosTabs .tab-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      document.querySelectorAll(".consejos-pane").forEach((p) => p.classList.add("hidden"));
      document.getElementById(btn.dataset.tab).classList.remove("hidden");
      if (btn.dataset.tab === "tab-mapas") {
        renderMapaCurricularTable();
      }
    });
  });

  document.getElementById("selectCarreraMapa").addEventListener("change", renderMapaCurricularTable);
  document.getElementById("selectSemestreMapa").addEventListener("change", renderMapaCurricularTable);

  // Pestañas de Coordinación
  document.querySelectorAll("#coordTabs .tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#coordTabs .tab-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      document.querySelectorAll(".coord-pane").forEach((p) => p.classList.add("hidden"));
      document.getElementById(btn.dataset.tab).classList.remove("hidden");
    });
  });

  document.getElementById("coordFilterEstado").addEventListener("change", renderCoordPostulacionesTable);
  document.getElementById("coordSearchBoleta").addEventListener("input", renderCoordPostulacionesTable);

  // Pestañas de Administración
  document.querySelectorAll("#adminTabs .tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("#adminTabs .tab-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      document.querySelectorAll(".admin-pane").forEach((p) => p.classList.add("hidden"));
      document.getElementById(btn.dataset.tab).classList.remove("hidden");
    });
  });

  // Ordenamiento y Buscador General de Cuentas Registradas (Administrador)
  document.getElementById("adminSortUsuarios").addEventListener("change", renderAdminUsuariosTable);
  document.getElementById("adminSearchUsuarios").addEventListener("input", renderAdminUsuariosTable);

  // Filtros de Bitácora de Auditoría y Registro de Trazabilidad
  ["bitacoraFecha", "bitacoraHora", "bitacoraUsuario", "bitacoraSearch", "bitacoraOrden"].forEach((id) => {
    const el = document.getElementById(id);
    if (el) {
      el.addEventListener("input", renderAdminBitacoraTable);
      el.addEventListener("change", renderAdminBitacoraTable);
    }
  });

  document.getElementById("btnLimpiarFiltrosBitacora").addEventListener("click", () => {
    document.getElementById("bitacoraFecha").value = "";
    document.getElementById("bitacoraHora").value = "";
    document.getElementById("bitacoraUsuario").value = "TODOS";
    document.getElementById("bitacoraSearch").value = "";
    document.getElementById("bitacoraOrden").value = "desc";
    renderAdminBitacoraTable();
  });

  // Campana de Notificaciones Internas
  document.getElementById("btnNotifToggle").addEventListener("click", (ev) => {
    ev.stopPropagation();
    document.getElementById("notifDropdown").classList.toggle("hidden");
  });

  document.addEventListener("click", (ev) => {
    const dd = document.getElementById("notifDropdown");
    const wrapper = document.getElementById("notifWrapper");
    if (dd && !dd.classList.contains("hidden") && !wrapper.contains(ev.target)) {
      dd.classList.add("hidden");
    }
  });

  document.getElementById("btnMarkAllRead").addEventListener("click", async () => {
    await apiPost("/api/notificaciones/marcar-leida", { id_notificacion: "todas" });
    refreshNotifications();
  });

  // Registro de Cuenta — Fase 1 (Validar Requisitos Académicos con distinción Ing. 8.0 / Lic. 8.5)
  document.getElementById("formFase1Requisitos").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const carrera = document.getElementById("regCarrera").value;
    const creditos = parseFloat(document.getElementById("regCreditos").value || "0");
    const promedio = parseFloat(document.getElementById("regPromedio").value || "0");
    const regularRadio = document.querySelector('input[name="regRegular"]:checked');
    const esRegular = regularRadio ? regularRadio.value === "si" : false;

    const boxRechazo = document.getElementById("boxRechazoRequisitos");
    const boxExito = document.getElementById("boxExitoRequisitos");
    boxRechazo.classList.add("hidden");
    boxExito.classList.add("hidden");

    const res = await apiPost("/api/auth/validar-requisitos", {
      carrera,
      porcentaje_creditos: creditos,
      promedio,
      es_regular: esRegular,
    });

    if (!res.autorizado) {
      boxRechazo.innerHTML = `
        <strong>Rechazo de validación de requisitos:</strong>
        <ul style="margin-top:0.4rem;padding-left:1.2rem">
          ${(res.motivos || []).map((m) => `<li>${esc(m)}</li>`).join("")}
        </ul>
      `;
      boxRechazo.classList.remove("hidden");
      return;
    }

    boxExito.textContent = res.mensaje;
    boxExito.classList.remove("hidden");
    document.getElementById("formFase2Datos").classList.remove("hidden");
    document.getElementById("stepInd1").classList.remove("active");
    document.getElementById("stepInd2").classList.add("active");
  });

  document.getElementById("btnVolverFase1").addEventListener("click", () => {
    document.getElementById("formFase2Datos").classList.add("hidden");
    document.getElementById("stepInd2").classList.remove("active");
    document.getElementById("stepInd1").classList.add("active");
  });

  // Registro de Cuenta — Fase 2
  document.getElementById("formFase2Datos").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const boxErr = document.getElementById("boxErrorRegistro");
    boxErr.classList.add("hidden");

    const carrera = document.getElementById("regCarrera").value;
    const creditos = parseFloat(document.getElementById("regCreditos").value || "0");
    const promedio = parseFloat(document.getElementById("regPromedio").value || "0");
    const regularRadio = document.querySelector('input[name="regRegular"]:checked');
    const esRegular = regularRadio ? regularRadio.value === "si" : false;

    const payload = {
      carrera,
      porcentaje_creditos: creditos,
      promedio,
      es_regular: esRegular,
      nombre: document.getElementById("regNombre").value.trim(),
      apellidos: document.getElementById("regApellidos").value.trim(),
      boleta: document.getElementById("regBoleta").value.trim(),
      correo: document.getElementById("regCorreo").value.trim(),
      contrasena: document.getElementById("regPassword").value,
    };

    const res = await apiPost("/api/auth/registro", payload);
    if (!res.ok) {
      boxErr.textContent = res.error || "Error al registrar la cuenta.";
      boxErr.classList.remove("hidden");
      return;
    }

    showToast(res.mensaje);
    await loadPublicInitialData();
    navigateTo("nominacion");
  });

  // Inicio de Sesión
  document.getElementById("formLogin").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const boxErr = document.getElementById("boxErrorLogin");
    boxErr.classList.add("hidden");

    const usuario = document.getElementById("loginUsuario").value.trim();
    const contrasena = document.getElementById("loginPassword").value;

    const res = await apiPost("/api/auth/login", { usuario, contrasena });
    if (!res.ok) {
      boxErr.textContent = res.error;
      boxErr.classList.remove("hidden");
      return;
    }

    const displayWelcome =
      res.usuario.rol === "administrador"
        ? "Sesión iniciada como Administrador del Sistema"
        : `Bienvenido(a), ${res.usuario.nombre} ${res.usuario.apellidos}`;
    showToast(displayWelcome);
    await loadPublicInitialData();

    if (res.usuario.rol === "alumno") {
      navigateTo("nominacion");
    } else if (res.usuario.rol === "coordinador") {
      navigateTo("coordinacion");
    } else if (res.usuario.rol === "administrador") {
      navigateTo("admin");
    }
  });

  // Cerrar Sesión
  document.getElementById("btnLogout").addEventListener("click", async () => {
    await apiPost("/api/auth/logout", {});
    AppState.session = null;
    updateHeaderSessionUI();
    showToast("Sesión cerrada correctamente.");
    navigateTo("convocatorias");
  });

  // Coordinación: Guardar Convocatoria con Enlace Oficial y Alerta al Correo
  document.getElementById("formConvocatoria").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const payload = {
      id_convocatoria: Number(document.getElementById("convId").value || 0),
      id_modalidad: Number(document.getElementById("convModalidad").value),
      periodo: document.getElementById("convPeriodo").value.trim(),
      titulo: document.getElementById("convTitulo").value.trim(),
      fecha_apertura: document.getElementById("convApertura").value,
      fecha_cierre: document.getElementById("convCierre").value,
      promedio_minimo: parseFloat(document.getElementById("convPromedio").value || "8.0"),
      estado: document.getElementById("convEstado").value,
      enlace_convocatoria: document.getElementById("convEnlace").value.trim(),
      descripcion: document.getElementById("convDescripcion").value.trim(),
    };
    const res = await apiPost("/api/coordinacion/convocatoria/guardar", payload);
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    document.getElementById("formConvocatoria").reset();
    document.getElementById("convId").value = "0";
    document.getElementById("formConvTitle").textContent = "Registrar / Actualizar Convocatoria";
    loadCoordinacionDashboard();
    loadPublicInitialData();
  });

  document.getElementById("btnResetConvForm").addEventListener("click", () => {
    document.getElementById("formConvocatoria").reset();
    document.getElementById("convId").value = "0";
    document.getElementById("formConvTitle").textContent = "Registrar / Actualizar Convocatoria";
  });

  // Coordinación: Publicar Aviso
  document.getElementById("formNuevoAviso").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const titulo = document.getElementById("avisoTitulo").value.trim();
    const contenido = document.getElementById("avisoContenido").value.trim();
    const res = await apiPost("/api/coordinacion/aviso/publicar", { titulo, contenido });
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    document.getElementById("formNuevoAviso").reset();
    loadCoordinacionDashboard();
    loadPublicInitialData();
  });

  // Administrador: Crear Cuenta de Coordinador
  document.getElementById("formCrearCoordinador").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const payload = {
      usuario: document.getElementById("coordNewUser").value.trim(),
      contrasena: document.getElementById("coordNewPass").value,
      nombre: document.getElementById("coordNewNombre").value.trim(),
      apellidos: document.getElementById("coordNewApellidos").value.trim(),
      cargo: document.getElementById("coordNewCargo").value.trim(),
    };
    const res = await apiPost("/api/admin/cuentas/crear-coordinador", payload);
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    document.getElementById("formCrearCoordinador").reset();
    loadAdminDashboard();
  });

  // Administrador: Cambiar Contraseña
  document.getElementById("formCambiarPasswordAdmin").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const usuario = document.getElementById("adminTargetUser").value.trim();
    const nueva_contrasena = document.getElementById("adminNewPassword").value;
    const res = await apiPost("/api/admin/cuentas/cambiar-contrasena", { usuario, nueva_contrasena });
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    document.getElementById("formCambiarPasswordAdmin").reset();
    loadAdminDashboard();
  });

  // Administrador: Generar Nuevo Respaldo
  document.getElementById("btnGenerarRespaldoAhora").addEventListener("click", async () => {
    const res = await apiPost("/api/admin/respaldos/generar", {});
    if (!res.ok) {
      showToast(res.error, true);
      return;
    }
    showToast(res.mensaje);
    loadAdminDashboard();
  });
});
