// =========================================================
// Registro Financiero Offline (Dexie + SheetJS)
// app.js COMPLETO (compatible con tus IDs actuales)
// - Perfiles (crear/cambiar/renombrar/eliminar)
// - Registro con categorías dinámicas
// - Tabla con filtros + eliminar
// - Exportar Excel (todo / rango)
// - Backup JSON + Restaurar (Fusionar SIN duplicar / Reemplazar)
// - Funciona offline (IndexedDB)
// =========================================================

// ----------------------------
// DB (Dexie / IndexedDB)
// ----------------------------
const db = new Dexie("RegistroFinancieroDB");

db.version(1).stores({
  perfiles: "++id,nombre",
  movimientos: "id,perfilId,fecha,tipo,categoria,subcategoria,metodoPago,monto,detalle,createdAt"
  // Nota: usamos "id" (string) para poder hacer UPSERT estable y evitar duplicados al fusionar
});

// ----------------------------
// Catálogos
// ----------------------------
const INGRESO = {
  Fijo: ["Sueldo", "Gratificación", "Otros"],
  Variable: ["Bonos", "Utilidades", "Interés", "Otros"]
};

const GASTO = {
  Fijo: ["Alimentación", "Transporte", "Luz", "Gas", "Celular", "Servicios Online", "Hipoteca", "Seguros", "Otros"],
  Variable: ["Entretenimiento", "Vestimenta", "Viajes", "Salud", "Educación", "Otros"]
};

// ----------------------------
// Estado global
// ----------------------------
let perfilActualId = null;

// ----------------------------
// Helpers
// ----------------------------
const norm = (v) => (v ?? "").toString().trim().toLowerCase();
const money2 = (v) => {
  const n = Number(v);
  if (!Number.isFinite(n)) return null;
  return Math.round(n * 100) / 100;
};

// Huella estable: misma data => mismo id => no se duplica en "Fusionar"
function fingerprintMov(m) {
  return [
    norm(m.perfilId),
    norm(m.fecha),
    norm(m.tipo),
    norm(m.categoria),
    norm(m.subcategoria),
    norm(m.metodoPago),
    Number(m.monto ?? 0).toFixed(2),
    norm(m.detalle)
  ].join("|");
}

function resetSelect(select, placeholder) {
  if (!select) return;
  select.innerHTML = "";
  const opt = document.createElement("option");
  opt.value = "";
  opt.disabled = true;
  opt.selected = true;
  opt.textContent = placeholder;
  select.appendChild(opt);
}

function fillSelect(select, items, placeholder = "Selecciona…") {
  resetSelect(select, placeholder);
  (items || []).forEach((v) => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    select.appendChild(opt);
  });
}

// =========================================================
// Referencias UI (IDs que tú ya venías usando)
// =========================================================
const profileSelect = document.getElementById("profileSelect");
const btnNewProfile = document.getElementById("btnNewProfile");
const btnRenameProfile = document.getElementById("btnRenameProfile");
const btnDeleteProfile = document.getElementById("btnDeleteProfile");
const btnBorrarDatos = document.getElementById("btnBorrarDatos");

const form = document.getElementById("movementForm");
const msg = document.getElementById("msg");

const fechaEl = document.getElementById("fecha");
const tipoEl = document.getElementById("tipo");
const categoriaEl = document.getElementById("categoria");
const subcategoriaEl = document.getElementById("subcategoria");

const groupIngreso = document.getElementById("groupIngreso");
const ingresoGrupoEl = document.getElementById("ingresoGrupo");

const groupGasto = document.getElementById("groupGasto");
const gastoGrupoEl = document.getElementById("gastoGrupo");

const groupMetodoPago = document.getElementById("groupMetodoPago");
const metodoPagoEl = document.getElementById("metodoPago");

const montoEl = document.getElementById("monto");
const detalleEl = document.getElementById("detalle");
const btnLimpiar = document.getElementById("btnLimpiar");

// Tabla / filtros
const tbodyReg = document.getElementById("tbodyReg");
const btnFiltrar = document.getElementById("btnFiltrar");
const fDesde = document.getElementById("fDesde");
const fHasta = document.getElementById("fHasta");
const fTexto = document.getElementById("fTexto");
const countReg = document.getElementById("countReg");

// Excel
const btnExcelTodo = document.getElementById("btnExcelTodo");
const btnExcelRango = document.getElementById("btnExcelRango");
const xDesde = document.getElementById("xDesde");
const xHasta = document.getElementById("xHasta");
const msgExcel = document.getElementById("msgExcel");

// Backup JSON
const btnBackup = document.getElementById("btnBackup");
const fileRestore = document.getElementById("fileRestore");
const msgBackup = document.getElementById("msgBackup");

// ----------------------------
// UI helpers (mostrar/ocultar)
// ----------------------------
function show(el) { if (el) el.hidden = false; }
function hide(el) { if (el) el.hidden = true; }
function setMsg(el, text, ms = 2000) {
  if (!el) return;
  el.textContent = text || "";
  if (text && ms) setTimeout(() => (el.textContent = ""), ms);
}

// =========================================================
// INIT
// =========================================================
document.addEventListener("DOMContentLoaded", async () => {
  try {
    configurarFormulario();
    configurarTabla();
    configurarExcel();
    configurarBackupRestore();
    configurarPerfiles();

    await asegurarPerfilInicial();
    await refrescarSelectPerfiles();
    await cargarRegistrosTabla();

    // valores por defecto
    if (fechaEl && !fechaEl.value) {
      fechaEl.value = new Date().toISOString().slice(0, 10);
    }
  } catch (e) {
    console.error("Init error:", e);
    alert("Error al iniciar. Abre F12 > Console y revisa el error.");
  }
});

// =========================================================
// Perfiles
// =========================================================
async function asegurarPerfilInicial() {
  const perfiles = await db.perfiles.toArray();
  if (perfiles.length === 0) {
    const id = await db.perfiles.add({ nombre: "Yo" });
    perfilActualId = id;
  } else {
    perfilActualId = perfiles[0].id;
  }
}

async function refrescarSelectPerfiles() {
  const perfiles = await db.perfiles.toArray();
  if (!profileSelect) return;

  profileSelect.innerHTML = "";
  perfiles.forEach((p) => {
    const opt = document.createElement("option");
    opt.value = p.id;
    opt.textContent = p.nombre;
    profileSelect.appendChild(opt);
  });

  // si perfilActualId ya no existe, setea al primero
  const existe = perfiles.some((p) => p.id === perfilActualId);
  if (!existe) perfilActualId = perfiles[0]?.id ?? null;

  if (perfilActualId != null) profileSelect.value = String(perfilActualId);
}

function configurarPerfiles() {
  if (profileSelect) {
    profileSelect.addEventListener("change", async (e) => {
      perfilActualId = Number(e.target.value);
      await cargarRegistrosTabla();
    });
  }

  if (btnNewProfile) {
    btnNewProfile.addEventListener("click", async () => {
      const nombre = prompt("Nombre del nuevo perfil (ej: Yo, Novia):");
      if (!nombre) return;

      const clean = nombre.trim();
      if (!clean) return;

      const existente = await db.perfiles.where("nombre").equals(clean).first();
      if (existente) {
        alert("Ya existe un perfil con ese nombre.");
        return;
      }

      const id = await db.perfiles.add({ nombre: clean });
      perfilActualId = id;
      await refrescarSelectPerfiles();
      await cargarRegistrosTabla();
    });
  }

  if (btnRenameProfile) {
    btnRenameProfile.addEventListener("click", async () => {
      if (!perfilActualId) return;

      const actual = profileSelect?.selectedOptions?.[0]?.textContent || "";
      const nuevo = prompt("Nuevo nombre de perfil:", actual);
      if (!nuevo) return;

      const clean = nuevo.trim();
      if (!clean) return;

      const dup = await db.perfiles.where("nombre").equals(clean).first();
      if (dup && dup.id !== perfilActualId) {
        alert("Ya existe otro perfil con ese nombre.");
        return;
      }

      await db.perfiles.update(perfilActualId, { nombre: clean });
      await refrescarSelectPerfiles();
    });
  }

  if (btnDeleteProfile) {
    btnDeleteProfile.addEventListener("click", async () => {
      if (!perfilActualId) return;

      const nombre = profileSelect?.selectedOptions?.[0]?.textContent || "este perfil";
      const ok = confirm(`¿Eliminar el perfil "${nombre}" y TODOS sus registros?`);
      if (!ok) return;

      await db.transaction("rw", db.perfiles, db.movimientos, async () => {
        await db.movimientos.where("perfilId").equals(perfilActualId).delete();
        await db.perfiles.delete(perfilActualId);
      });

      await asegurarPerfilInicial();
      await refrescarSelectPerfiles();
      await cargarRegistrosTabla();
    });
  }

  if (btnBorrarDatos) {
    btnBorrarDatos.addEventListener("click", async () => {
      if (!perfilActualId) return;

      const ok = confirm("¿Borrar TODOS los registros del perfil actual? (No se puede deshacer)");
      if (!ok) return;

      await db.movimientos.where("perfilId").equals(perfilActualId).delete();
      await cargarRegistrosTabla();
      alert("Datos del perfil borrados.");
    });
  }
}

// =========================================================
// Formulario: categorías dinámicas
// =========================================================
function configurarFormulario() {
  resetSelect(categoriaEl, "Selecciona primero el Tipo…");
  resetSelect(subcategoriaEl, "Selecciona una Categoría…");

  hide(groupIngreso);
  hide(groupGasto);
  hide(groupMetodoPago);

  if (!tipoEl) return;

  tipoEl.addEventListener("change", () => {
    const tipo = tipoEl.value;

    // reset
    resetSelect(categoriaEl, "Selecciona…");
    resetSelect(subcategoriaEl, "Selecciona una Categoría…");
    if (ingresoGrupoEl) ingresoGrupoEl.value = "";
    if (gastoGrupoEl) gastoGrupoEl.value = "";
    if (metodoPagoEl) metodoPagoEl.value = "";

    if (tipo === "Ahorro") {
      hide(groupIngreso);
      hide(groupGasto);
      hide(groupMetodoPago);

      // Para Ahorro: categoría/subcategoría fijas
      fillSelect(categoriaEl, ["Ahorro"], "Selecciona…");
      fillSelect(subcategoriaEl, ["Ahorro"], "Selecciona…");
      categoriaEl.value = "Ahorro";
      subcategoriaEl.value = "Ahorro";
      return;
    }

    if (tipo === "Ingreso") {
      show(groupIngreso);
      hide(groupGasto);
      hide(groupMetodoPago);

      resetSelect(categoriaEl, "Selecciona si es Fijo o Variable…");
      resetSelect(subcategoriaEl, "Selecciona una Categoría…");
      return;
    }

    if (tipo === "Gasto") {
      hide(groupIngreso);
      show(groupGasto);
      show(groupMetodoPago);

      resetSelect(categoriaEl, "Selecciona si es Fijo o Variable…");
      resetSelect(subcategoriaEl, "Selecciona una Categoría…");
      return;
    }
  });

  if (ingresoGrupoEl) {
    ingresoGrupoEl.addEventListener("change", () => {
      const g = ingresoGrupoEl.value; // Fijo/Variable
      if (!g) return;

      fillSelect(categoriaEl, [g], "Selecciona…");
      categoriaEl.value = g;

      fillSelect(subcategoriaEl, INGRESO[g] || [], "Selecciona…");
      subcategoriaEl.value = "";
    });
  }

  if (gastoGrupoEl) {
    gastoGrupoEl.addEventListener("change", () => {
      const g = gastoGrupoEl.value; // Fijo/Variable
      if (!g) return;

      fillSelect(categoriaEl, [g], "Selecciona…");
      categoriaEl.value = g;

      fillSelect(subcategoriaEl, GASTO[g] || [], "Selecciona…");
      subcategoriaEl.value = "";
    });
  }

  if (btnLimpiar) {
    btnLimpiar.addEventListener("click", () => {
      form?.reset();
      setMsg(msg, "", 0);
      resetSelect(categoriaEl, "Selecciona primero el Tipo…");
      resetSelect(subcategoriaEl, "Selecciona una Categoría…");
      hide(groupIngreso);
      hide(groupGasto);
      hide(groupMetodoPago);
    });
  }

  if (form) {
    form.addEventListener("submit", async (e) => {
      e.preventDefault();

      if (!perfilActualId) {
        alert("Selecciona o crea un perfil primero.");
        return;
      }

      const fecha = fechaEl?.value || "";
      const tipo = tipoEl?.value || "";
      const categoria = categoriaEl?.value || "";
      const subcategoria = subcategoriaEl?.value || "";
      const metodoPago = (metodoPagoEl?.value || "").trim();
      const monto = money2(montoEl?.value);
      const detalle = (detalleEl?.value || "").trim();

      if (!fecha || !tipo || !categoria || !subcategoria || monto === null) {
        alert("Completa todos los campos obligatorios (Fecha, Tipo, Categoría, Subcategoría, Monto).");
        return;
      }

      if (tipo === "Gasto" && !metodoPago) {
        alert("En Gasto debes seleccionar Método de pago.");
        return;
      }

      const mov = {
        perfilId: perfilActualId,
        fecha,
        tipo,
        categoria,
        subcategoria,
        metodoPago: tipo === "Gasto" ? metodoPago : "",
        monto,
        detalle
      };

      // id estable => evita duplicados en import fusionar
      const id = fingerprintMov(mov);

      await db.movimientos.put({
        id,
        ...mov,
        createdAt: Date.now()
      });

      setMsg(msg, "Guardado correctamente ✅", 2000);

      // reset
      form.reset();
      resetSelect(categoriaEl, "Selecciona primero el Tipo…");
      resetSelect(subcategoriaEl, "Selecciona una Categoría…");
      hide(groupIngreso);
      hide(groupGasto);
      hide(groupMetodoPago);

      await cargarRegistrosTabla();
    });
  }
}

// =========================================================
// Tabla: ver registros + filtros + eliminar
// =========================================================
function configurarTabla() {
  if (!tbodyReg) return;

  if (btnFiltrar) btnFiltrar.addEventListener("click", cargarRegistrosTabla);

  tbodyReg.addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-del]");
    if (!btn) return;

    const id = btn.dataset.del;
    const ok = confirm("¿Eliminar este registro? (No se puede deshacer)");
    if (!ok) return;

    await db.movimientos.delete(id);
    await cargarRegistrosTabla();
  });
}

async function cargarRegistrosTabla() {
  if (!tbodyReg || !countReg) return;

  if (!perfilActualId) {
    tbodyReg.innerHTML = "";
    countReg.textContent = "0 registro(s)";
    return;
  }

  let movs = await db.movimientos.where("perfilId").equals(perfilActualId).toArray();

  const desde = (fDesde?.value || "").trim();
  const hasta = (fHasta?.value || "").trim();
  const texto = (fTexto?.value || "").toLowerCase().trim();

  if (desde) movs = movs.filter((m) => (m.fecha || "") >= desde);
  if (hasta) movs = movs.filter((m) => (m.fecha || "") <= hasta);

  if (texto) {
    movs = movs.filter((m) => {
      const blob = [m.tipo, m.categoria, m.subcategoria, m.metodoPago, m.detalle]
        .join(" ")
        .toLowerCase();
      return blob.includes(texto);
    });
  }

  movs.sort((a, b) => (b.fecha || "").localeCompare(a.fecha || ""));

  tbodyReg.innerHTML = "";
  movs.forEach((m) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td>${m.fecha || ""}</td>
      <td>${m.tipo || ""}</td>
      <td>${m.categoria || ""}</td>
      <td>${m.subcategoria || ""}</td>
      <td>${m.metodoPago ? m.metodoPago : "-"}</td>
      <td class="right">${Number(m.monto || 0).toFixed(2)}</td>
      <td>${m.detalle || ""}</td>
      <td><button class="btn btnDanger" type="button" data-del="${m.id}">Eliminar</button></td>
    `;
    tbodyReg.appendChild(tr);
  });

  countReg.textContent = `${movs.length} registro(s)`;
}

// =========================================================
// Excel export (SheetJS)
// =========================================================
function configurarExcel() {
  if (!btnExcelTodo || !btnExcelRango) return;

  btnExcelTodo.addEventListener("click", async () => exportarExcel("todo"));
  btnExcelRango.addEventListener("click", async () => exportarExcel("rango"));

  async function exportarExcel(modo) {
    try {
      if (!perfilActualId) {
        setMsg(msgExcel, "Selecciona un perfil.", 2500);
        return;
      }

      let datos = await db.movimientos.where("perfilId").equals(perfilActualId).toArray();

      if (modo === "rango") {
        const desde = xDesde?.value || "";
        const hasta = xHasta?.value || "";
        if (!desde || !hasta) {
          setMsg(msgExcel, "Selecciona Desde y Hasta.", 2500);
          return;
        }
        datos = datos.filter((m) => (m.fecha || "") >= desde && (m.fecha || "") <= hasta);
      }

      if (!datos.length) {
        setMsg(msgExcel, "No hay registros para exportar.", 2500);
        return;
      }

      const rows = datos.map((m) => ({
        Fecha: m.fecha,
        Tipo: m.tipo,
        Categoría: m.categoria,
        Subcategoría: m.subcategoria,
        MetodoPago: m.metodoPago || "",
        Monto: m.monto,
        Detalle: m.detalle || ""
      }));

      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Registros");

      const nombrePerfil = profileSelect?.selectedOptions?.[0]?.textContent || "Perfil";
      const hoy = new Date().toISOString().slice(0, 10);
      const nombreArchivo = `Registros_${nombrePerfil}_${hoy}.xlsx`;

      XLSX.writeFile(wb, nombreArchivo);
      setMsg(msgExcel, `Excel generado (${rows.length} registros).`, 2500);
    } catch (err) {
      console.error("Excel error:", err);
      setMsg(msgExcel, "Error al exportar Excel.", 3000);
    }
  }
}

// =========================================================
// Backup JSON + Restore (Fusionar SIN duplicar / Reemplazar)
// =========================================================
function configurarBackupRestore() {
  if (!btnBackup || !fileRestore) return;

  // Exportar backup completo
  btnBackup.addEventListener("click", async () => {
    try {
      const perfiles = await db.perfiles.toArray();
      const movimientos = await db.movimientos.toArray();

      const backup = {
        version: 2,
        exportedAt: new Date().toISOString(),
        perfiles,
        movimientos
      };

      const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);

      const a = document.createElement("a");
      a.href = url;
      a.download = `Backup_RegistroFinanciero_${new Date().toISOString().slice(0, 10)}.json`;
      document.body.appendChild(a);
      a.click();
      a.remove();

      URL.revokeObjectURL(url);
      setMsg(msgBackup, "Backup exportado correctamente.", 2500);
    } catch (err) {
      console.error("Backup export error:", err);
      setMsg(msgBackup, "Error al exportar backup.", 3000);
    }
  });

  // Importar backup
  fileRestore.addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const text = await file.text();
      const data = JSON.parse(text);

      if (!data || !Array.isArray(data.perfiles) || !Array.isArray(data.movimientos)) {
        alert("Archivo inválido: no contiene perfiles y movimientos.");
        return;
      }

      const modoFusionar = confirm(
        "Aceptar = FUSIONAR (no duplica)\nCancelar = REEMPLAZAR (borra todo y restaura)"
      );

      if (!modoFusionar) {
        const ok = confirm("REEMPLAZAR borrará TODOS los datos actuales. ¿Continuar?");
        if (!ok) return;

        // Reemplazar: limpiar y poner exactamente lo del backup
        await db.transaction("rw", db.perfiles, db.movimientos, async () => {
          await db.movimientos.clear();
          await db.perfiles.clear();

          // Perfiles: respetamos ids autoincrementales del backup
          await db.perfiles.bulkAdd(data.perfiles);

          // Movimientos: garantizamos id estable (si el backup lo trae, úsalo; si no, créalo)
          const movs = data.movimientos.map((m) => {
            const mov = {
              perfilId: m.perfilId,
              fecha: m.fecha || "",
              tipo: m.tipo || "",
              categoria: m.categoria || "",
              subcategoria: m.subcategoria || "",
              metodoPago: m.metodoPago || "",
              monto: Number(m.monto || 0),
              detalle: m.detalle || ""
            };
            return {
              id: m.id || fingerprintMov(mov),
              ...mov,
              createdAt: m.createdAt || Date.now()
            };
          });

          await db.movimientos.bulkPut(movs);
        });

        await asegurarPerfilInicial();
        await refrescarSelectPerfiles();
        await cargarRegistrosTabla();
        setMsg(msgBackup, "Restauración completada (reemplazado).", 3000);
        return;
      }

      // Fusionar SIN duplicar:
      // - Perfiles: por nombre => map oldId -> newId
      // - Movimientos: id estable por fingerprint => put() (upsert)
      await db.transaction("rw", db.perfiles, db.movimientos, async () => {
        const existentes = await db.perfiles.toArray();
        const mapNombreId = new Map(existentes.map((p) => [p.nombre, p.id]));
        const mapOldToNew = new Map();

        // 1) Upsert perfiles por nombre
        for (const p of data.perfiles) {
          const nombre = (p.nombre || "").trim();
          if (!nombre) continue;

          if (mapNombreId.has(nombre)) {
            mapOldToNew.set(p.id, mapNombreId.get(nombre));
          } else {
            const newId = await db.perfiles.add({ nombre });
            mapNombreId.set(nombre, newId);
            mapOldToNew.set(p.id, newId);
          }
        }

        // 2) Upsert movimientos por id estable (fingerprint)
        for (const m of data.movimientos) {
          const newPerfilId = mapOldToNew.get(m.perfilId) ?? m.perfilId;

          const mov = {
            perfilId: newPerfilId,
            fecha: m.fecha || "",
            tipo: m.tipo || "",
            categoria: m.categoria || "",
            subcategoria: m.subcategoria || "",
            metodoPago: m.metodoPago || "",
            monto: Number(m.monto || 0),
            detalle: m.detalle || ""
          };

          const id = m.id || fingerprintMov(mov);

          await db.movimientos.put({
            id,
            ...mov,
            createdAt: m.createdAt || Date.now()
          });
        }
      });

      await refrescarSelectPerfiles();
      await cargarRegistrosTabla();
      setMsg(msgBackup, "Importación completada (fusionado sin duplicar).", 3000);
    } catch (err) {
      console.error("Import error real:", err);
      alert("Error al importar: el archivo no es válido o está dañado.");
      setMsg(msgBackup, "Error al importar archivo.", 3500);
    } finally {
      fileRestore.value = "";
    }
  });
}// =========================================================
// TABS / NAVEGACIÓN DE PESTAÑAS
// =========================================================
(function configurarTabs() {
  const tabs = document.querySelectorAll(".tab");
  const panels = document.querySelectorAll(".panel");

  if (!tabs.length || !panels.length) {
    console.warn("No se encontraron tabs o panels en el HTML.");
    return;
  }

  tabs.forEach((tab) => {
    tab.addEventListener("click", () => {
      tabs.forEach((t) => t.classList.remove("active"));
      panels.forEach((p) => p.classList.remove("active"));

      tab.classList.add("active");

      const targetId = tab.dataset.tab;
      const targetPanel = document.getElementById(targetId);

      if (targetPanel) {
        targetPanel.classList.add("active");
      }
    });
  });
})();