"use strict";

/* ==========================================================================
   SOLAR COST · Control de costos por proyecto para empresas de energía solar
   Politécnico Superior Cafetero · Pereira, Risaralda · 2026

   Organización del archivo
     1. Utilidades y formatos
     2. Almacén (localStorage) y datos de demostración
     3. Sesión, roles y permisos
     4. Auditoría
     5. Motor de cálculo (funciones puras, sin acceso al DOM)
     6. Interfaz común: toasts, modales, formularios, exportación
     7. Navegación
     8. Vistas
     9. Arranque
   ========================================================================== */

(function () {

    /* ======================================================================
       1. UTILIDADES Y FORMATOS
    ====================================================================== */

    const $ = (selector, contexto) => (contexto || document).querySelector(selector);
    const $$ = (selector, contexto) => Array.from((contexto || document).querySelectorAll(selector));

    const ESCAPES = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
    const esc = (v) => String(v === null || v === undefined ? "" : v).replace(/[&<>"']/g, (c) => ESCAPES[c]);

    const uid = (prefijo) => prefijo + "_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
    const suma = (lista, fn) => lista.reduce((t, x) => t + (fn ? fn(x) : x), 0);
    const num = (v) => (Number.isFinite(Number(v)) ? Number(v) : 0);

    const FORMATO_MONEDA = new Intl.NumberFormat("es-CO", { style: "currency", currency: "COP", maximumFractionDigits: 0 });

    function fmtM(v) {
        return FORMATO_MONEDA.format(Math.round(num(v))).replace(/\$\s/, "$");
    }

    function fmtMSigno(v) {
        const r = Math.round(num(v));
        return (r > 0 ? "+" : "") + FORMATO_MONEDA.format(r).replace(/\$\s/, "$");
    }

    function fmtN(v, dec) {
        return num(v).toLocaleString("es-CO", { maximumFractionDigits: dec === undefined ? 4 : dec });
    }

    function fmtP(v, conSigno) {
        if (v === null || v === undefined || !Number.isFinite(v)) { return "—"; }
        const t = v.toLocaleString("es-CO", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " %";
        return conSigno && v > 0 ? "+" + t : t;
    }

    function fmtFecha(iso) {
        if (!iso) { return "—"; }
        const p = String(iso).slice(0, 10).split("-");
        return p.length === 3 ? p[2] + "/" + p[1] + "/" + p[0] : iso;
    }

    function fmtFechaHora(iso) {
        const d = new Date(iso);
        return Number.isNaN(d.getTime()) ? "—" : d.toLocaleString("es-CO", { dateStyle: "short", timeStyle: "medium" });
    }

    function hoy() {
        const d = new Date();
        return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
    }

    function norm(texto) {
        return String(texto === null || texto === undefined ? "" : texto)
            .normalize("NFD").replace(/[̀-ͯ]/g, "")
            .toLowerCase().replace(/\s+/g, " ").trim();
    }

    function periodoTexto(p) {
        if (!p) { return "—"; }
        const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
        const [a, m] = p.split("-");
        return (meses[Number(m) - 1] || m) + " de " + a;
    }

    /* ---- CSV compatible con Excel (UTF-8 con BOM) ---- */
    function celdaCSV(v, sep) {
        if (v === null || v === undefined) { return ""; }
        let t;
        if (typeof v === "number") {
            t = Number.isInteger(v) ? String(v) : String(Math.round(v * 100) / 100);
            if (sep === ";") { t = t.replace(".", ","); }
            return t;
        }
        t = String(v);
        if (/^[=+@]/.test(t)) { t = "'" + t; }
        if (t.indexOf(sep) !== -1 || /["\n\r]/.test(t)) { t = '"' + t.replace(/"/g, '""') + '"'; }
        return t;
    }

    function generarCSV(columnas, filas, sep) {
        const lineas = [columnas.map((c) => celdaCSV(c, sep)).join(sep)];
        filas.forEach((f) => lineas.push(f.map((v) => celdaCSV(v, sep)).join(sep)));
        return lineas.join("\r\n");
    }

    function descargar(nombre, contenido, mime) {
        const blob = new Blob([contenido], { type: mime || "text/plain;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = nombre;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);
    }

    function nombreArchivo(base, ext) {
        return "solarcost_" + base + "_" + hoy() + "." + ext;
    }

    /* ======================================================================
       2. ALMACÉN (localStorage) Y DATOS DE DEMOSTRACIÓN
    ====================================================================== */

    const CLAVE_DATOS = "solarcost.datos.v1";
    const CLAVE_SESION = "solarcost.sesion.v1";
    const CLAVE_TEMA = "tema";
    const VERSION_DATOS = 1;
    const CLAVE_DEMO = "Solar2026";

    let avisoAlmacenMostrado = false;

    function leerAlmacen(clave) {
        try {
            return localStorage.getItem(clave);
        } catch (e) {
            return null;
        }
    }

    function escribirAlmacen(clave, valor) {
        try {
            localStorage.setItem(clave, valor);
            return true;
        } catch (e) {
            if (!avisoAlmacenMostrado) {
                avisoAlmacenMostrado = true;
                setTimeout(() => aviso("No se pudo guardar en el navegador (almacenamiento lleno o bloqueado). Exporta una copia JSON para no perder los datos.", "error"), 0);
            }
            return false;
        }
    }

    function borrarAlmacen(clave) {
        try { localStorage.removeItem(clave); } catch (e) { /* sin almacenamiento */ }
    }

    let S = null;              // estado completo de la aplicación
    let sesion = null;         // { usuarioId, desde }

    function guardar() {
        S.actualizado = new Date().toISOString();
        escribirAlmacen(CLAVE_DATOS, JSON.stringify(S));
    }

    function esEstadoValido(o) {
        const listas = ["usuarios", "proyectos", "centros", "categorias", "presupuestos", "costos", "bolsas", "auditoria", "cuestionarios", "soporte"];
        return !!o && typeof o === "object" && !Array.isArray(o)
            && listas.every((k) => Array.isArray(o[k]))
            && o.empresa && typeof o.empresa === "object"
            && o.config && typeof o.config === "object"
            && o.usuarios.length > 0;
    }

    function completarEstado(o) {
        o.contadores = o.contadores || { proyecto: o.proyectos.length };
        o.version = VERSION_DATOS;
        o.config = Object.assign({ limiteDesviacion: 5, margenMinimo: 15, avisoEjecucion: 90, separadorCsv: ";", gastosOperativos: 950000, ivaDescontable: true }, o.config);
        o.empresa = Object.assign({ nombre: "", nit: "", ciudad: "", plan: "empresarial", vigencia: "" }, o.empresa);
        o.costos.forEach((c) => { if (!c.estado) { c.estado = "activo"; } });
        return o;
    }

    function cargarEstado() {
        const crudo = leerAlmacen(CLAVE_DATOS);
        if (crudo) {
            try {
                const o = JSON.parse(crudo);
                if (esEstadoValido(o)) { return completarEstado(o); }
            } catch (e) { /* datos dañados: se vuelve a la demostración */ }
        }
        const demo = crearDatosDemo();
        return demo;
    }

    /* ---- Datos de demostración (supuestos del grupo, numeral 8.7 del anteproyecto) ---- */
    function crearDatosDemo() {
        const centros = [
            { id: "cc1", codigo: "CC-01", nombre: "Compras y abastecimiento", tipo: "Actividad", activo: true },
            { id: "cc2", codigo: "CC-02", nombre: "Transporte y logística", tipo: "Actividad", activo: true },
            { id: "cc3", codigo: "CC-03", nombre: "Mano de obra e instalación", tipo: "Actividad", activo: true },
            { id: "cc4", codigo: "CC-04", nombre: "Viáticos y desplazamientos", tipo: "Actividad", activo: true },
            { id: "cc5", codigo: "CC-05", nombre: "Supervisión técnica", tipo: "Área", activo: true },
            { id: "cc6", codigo: "CC-06", nombre: "Administración y soporte", tipo: "Área", activo: true }
        ];
        const G_MAT = "Materiales e insumos";
        const categorias = [
            { id: "ct1", nombre: "Paneles solares", grupo: G_MAT, tipo: "directo", activa: true },
            { id: "ct2", nombre: "Inversor", grupo: G_MAT, tipo: "directo", activa: true },
            { id: "ct3", nombre: "Estructura y accesorios", grupo: G_MAT, tipo: "directo", activa: true },
            { id: "ct4", nombre: "Cableado y protecciones", grupo: G_MAT, tipo: "directo", activa: true },
            { id: "ct5", nombre: "Mano de obra", grupo: "Mano de obra", tipo: "directo", activa: true },
            { id: "ct6", nombre: "Transporte y viáticos", grupo: "Transporte y viáticos", tipo: "directo", activa: true },
            { id: "ct7", nombre: "Costos indirectos asignados", grupo: "Costos indirectos", tipo: "indirecto", activa: true }
        ];
        const proyectos = [
            { id: "p1", codigo: "PRY-001", nombre: "Instalación residencial 5,5 kWp", cliente: "Cliente residencial (caso demostrativo)", descripcion: "Sistema solar residencial de 5,5 kWp: 10 paneles de 550 W, inversor, estructura, cableado y protecciones. Caso del numeral 8.7 del anteproyecto.", inicio: "2026-11-03", fin: "2026-11-21", estado: "En ejecución", presupuestoInicial: 9750000, precioVenta: 13000000, limiteAlerta: null },
            { id: "p2", codigo: "PRY-002", nombre: "Instalación comercial 12 kWp", cliente: "Cafetería del centro (ejemplo supuesto)", descripcion: "Proyecto de ejemplo para mostrar varios proyectos compartiendo una bolsa de costos indirectos.", inicio: "2026-11-10", fin: "2026-12-12", estado: "En ejecución", presupuestoInicial: 26600000, precioVenta: 34000000, limiteAlerta: null },
            { id: "p3", codigo: "PRY-003", nombre: "Instalación residencial 3 kWp", cliente: "Vivienda campestre (ejemplo supuesto)", descripcion: "Proyecto de ejemplo ya cerrado.", inicio: "2026-10-12", fin: "2026-10-30", estado: "Finalizado", presupuestoInicial: 6100000, precioVenta: 7800000, limiteAlerta: null }
        ];
        const lineas = {
            p1: { ct1: 4200000, ct2: 2300000, ct3: 950000, ct4: 650000, ct5: 900000, ct6: 350000, ct7: 400000 },
            p2: { ct1: 13000000, ct2: 5200000, ct3: 2400000, ct4: 1800000, ct5: 2800000, ct6: 900000, ct7: 500000 },
            p3: { ct1: 2300000, ct2: 1600000, ct3: 600000, ct4: 450000, ct5: 700000, ct6: 250000, ct7: 200000 }
        };
        const presupuestos = [];
        Object.keys(lineas).forEach((pid) => {
            Object.keys(lineas[pid]).forEach((cid) => {
                presupuestos.push({ id: "pb_" + pid + "_" + cid, proyectoId: pid, categoriaId: cid, valor: lineas[pid][cid] });
            });
        });

        let n = 0;
        const costos = [];
        const c = (fecha, proyectoId, centroId, categoriaId, descripcion, cantidad, valorUnitario, proveedor, soporte) => {
            n += 1;
            costos.push({ id: "c" + n, fecha, proyectoId, centroId, categoriaId, descripcion, cantidad, valorUnitario, valorTotal: Math.round(cantidad * valorUnitario), proveedor, soporte, estado: "activo", creadoPor: "u2", creado: fecha + "T09:00:00.000Z" });
        };
        // Proyecto 1: costos reales del caso demostrativo (total directo $10.000.000)
        c("2026-11-03", "p1", "cc1", "ct1", "Paneles solares de 550 W", 10, 420000, "Proveedor A (supuesto)", "FC-0101");
        c("2026-11-03", "p1", "cc1", "ct2", "Inversor residencial", 1, 2300000, "Proveedor A (supuesto)", "FC-0102");
        c("2026-11-04", "p1", "cc1", "ct3", "Estructura de aluminio para techo", 1, 780000, "Proveedor B (supuesto)", "FC-0230");
        c("2026-11-04", "p1", "cc1", "ct3", "Tornillería y accesorios de fijación", 1, 270000, "Proveedor B (supuesto)", "FC-0231");
        c("2026-11-05", "p1", "cc1", "ct4", "Cable solar (metros)", 100, 4000, "Proveedor C (supuesto)", "FC-0615");
        c("2026-11-05", "p1", "cc1", "ct4", "Protecciones DC/AC", 1, 300000, "Proveedor C (supuesto)", "FC-0616");
        c("2026-11-07", "p1", "cc2", "ct6", "Transporte de materiales a la obra", 1, 350000, "Transportes locales (supuesto)", "RC-0045");
        c("2026-11-12", "p1", "cc3", "ct5", "Jornadas de instalación (3 técnicos × 2 días)", 6, 200000, "Nómina del proyecto", "PL-1105");
        c("2026-11-12", "p1", "cc4", "ct6", "Alimentación y desplazamiento del equipo", 4, 50000, "Gastos de viaje", "LG-0311");
        // Proyecto 2 (en ejecución)
        c("2026-11-10", "p2", "cc1", "ct1", "Paneles solares (20 unidades)", 20, 650000, "Proveedor A (supuesto)", "FC-0140");
        c("2026-11-10", "p2", "cc1", "ct2", "Inversor trifásico", 1, 5200000, "Proveedor A (supuesto)", "FC-0141");
        c("2026-11-13", "p2", "cc1", "ct3", "Estructura y accesorios cubierta comercial", 1, 2550000, "Proveedor B (supuesto)", "FC-0244");
        c("2026-11-24", "p2", "cc3", "ct5", "Jornadas de instalación (primera etapa)", 7.5, 200000, "Nómina del proyecto", "PL-1124");
        // Proyecto 3 (finalizado)
        c("2026-10-12", "p3", "cc1", "ct1", "Paneles solares (5 unidades)", 5, 460000, "Proveedor A (supuesto)", "FC-0088");
        c("2026-10-12", "p3", "cc1", "ct2", "Inversor residencial", 1, 1600000, "Proveedor A (supuesto)", "FC-0089");
        c("2026-10-14", "p3", "cc1", "ct3", "Estructura y accesorios", 1, 600000, "Proveedor B (supuesto)", "FC-0190");
        c("2026-10-14", "p3", "cc1", "ct4", "Cableado y protecciones", 1, 450000, "Proveedor C (supuesto)", "FC-0590");
        c("2026-10-20", "p3", "cc3", "ct5", "Jornadas de instalación", 3.4, 200000, "Nómina del proyecto", "PL-1020");
        c("2026-10-20", "p3", "cc2", "ct6", "Transporte y viáticos", 1, 250000, "Transportes locales (supuesto)", "RC-0030");

        const bolsas = [{
            id: "b1", nombre: "Supervisión técnica mensual", periodo: "2026-11", valor: 1200000,
            baseNombre: "Horas trabajadas", baseUnidad: "h", baseTotal: 60,
            documentacion: "Planilla de horas de supervisión técnica del mes (supuesto de demostración).",
            centroId: "cc5", categoriaId: "ct7",
            asignaciones: [{ proyectoId: "p1", cantidad: 20 }, { proyectoId: "p2", cantidad: 25 }, { proyectoId: "p3", cantidad: 10 }],
            aplicada: true
        }];

        const usuarios = [
            { id: "u1", nombre: "Administrador demo", correo: "admin@solarcost.demo", clave: CLAVE_DEMO, rol: "admin", activo: true },
            { id: "u2", nombre: "Contador demo", correo: "contador@solarcost.demo", clave: CLAVE_DEMO, rol: "contador", activo: true },
            { id: "u3", nombre: "Técnico demo", correo: "operador@solarcost.demo", clave: CLAVE_DEMO, rol: "operador", activo: true }
        ];

        const ahora = new Date();
        const vigencia = new Date(ahora.getFullYear() + 1, ahora.getMonth(), ahora.getDate());
        const estado = {
            version: VERSION_DATOS,
            creado: ahora.toISOString(),
            empresa: {
                nombre: "Empresa solar de demostración",
                nit: "900.000.000-0 (ejemplo)",
                ciudad: "Pereira, Risaralda",
                plan: "empresarial",
                vigencia: vigencia.getFullYear() + "-" + String(vigencia.getMonth() + 1).padStart(2, "0") + "-" + String(vigencia.getDate()).padStart(2, "0")
            },
            usuarios, proyectos, centros, categorias, presupuestos, costos, bolsas,
            config: { limiteDesviacion: 5, margenMinimo: 15, avisoEjecucion: 90, separadorCsv: ";", gastosOperativos: 950000, ivaDescontable: true },
            auditoria: [{
                id: uid("aud"), fecha: ahora.toISOString(), usuarioId: "sistema", usuario: "Sistema", rol: "sistema",
                entidad: "Sistema", entidadId: "demo", etiqueta: "Datos de demostración", accion: "Crear",
                campo: "Carga inicial", anterior: "—", nuevo: "Caso demostrativo 5,5 kWp y datos de apoyo (supuestos del grupo)"
            }],
            cuestionarios: [],
            soporte: [],
            contadores: { proyecto: 3 }
        };
        return estado;
    }

    /* ======================================================================
       3. SESIÓN, ROLES Y PERMISOS
    ====================================================================== */

    const ROLES = { admin: "Administrador", contador: "Contador/Analista", operador: "Operador/Técnico" };

    const PERMISOS = {
        admin: new Set(["*"]),
        contador: new Set([
            "ver.finanzas", "ver.informes", "ver.auditoria", "ver.indirectos",
            "proyectos.escribir", "centros.escribir", "costos.escribir", "costos.editar", "costos.eliminar",
            "costos.excluir", "indirectos.escribir", "presupuesto.escribir", "config.escribir",
            "cuestionario.gestionar", "soporte.gestionar"
        ]),
        operador: new Set(["costos.escribir"])
    };

    function usuarioActual() {
        if (!sesion || !S) { return null; }
        return S.usuarios.find((u) => u.id === sesion.usuarioId && u.activo) || null;
    }

    function can(permiso) {
        const u = usuarioActual();
        if (!u) { return false; }
        const set = PERMISOS[u.rol];
        return !!set && (set.has("*") || set.has(permiso));
    }

    function leerSesion() {
        const crudo = leerAlmacen(CLAVE_SESION);
        if (!crudo) { return null; }
        try { return JSON.parse(crudo); } catch (e) { return null; }
    }

    function iniciarSesion(usuario) {
        sesion = { usuarioId: usuario.id, desde: new Date().toISOString() };
        escribirAlmacen(CLAVE_SESION, JSON.stringify(sesion));
    }

    function cerrarSesion() {
        sesion = null;
        borrarAlmacen(CLAVE_SESION);
    }

    /* ======================================================================
       4. AUDITORÍA
       Cada creación, modificación o eliminación guarda: usuario, fecha y hora,
       entidad, campo/acción, valor anterior y valor nuevo.
    ====================================================================== */

    function textoAud(v) {
        if (v === null || v === undefined || v === "") { return "—"; }
        if (typeof v === "boolean") { return v ? "Sí" : "No"; }
        return String(v);
    }

    function auditar(entidad, entidadId, etiqueta, accion, campo, anterior, nuevo) {
        const u = usuarioActual() || { id: "sistema", nombre: "Sistema", rol: "sistema" };
        S.auditoria.unshift({
            id: uid("aud"), fecha: new Date().toISOString(),
            usuarioId: u.id, usuario: u.nombre, rol: u.rol,
            entidad, entidadId, etiqueta, accion, campo,
            anterior: textoAud(anterior), nuevo: textoAud(nuevo)
        });
        if (S.auditoria.length > 3000) { S.auditoria.length = 3000; }
    }

    /* campos: { clave: ["Etiqueta", formateador?] } */
    function auditarCambios(entidad, antes, despues, campos, etiqueta) {
        let n = 0;
        Object.keys(campos).forEach((k) => {
            const a = antes[k];
            const d = despues[k];
            if (String(a === undefined || a === null ? "" : a) !== String(d === undefined || d === null ? "" : d)) {
                const f = campos[k][1];
                auditar(entidad, despues.id, etiqueta, "Modificar", campos[k][0], f ? f(a) : a, f ? f(d) : d);
                n += 1;
            }
        });
        return n;
    }

    function auditarCrear(entidad, obj, etiqueta, resumen) {
        auditar(entidad, obj.id, etiqueta, "Crear", "Registro completo", "—", resumen);
    }

    function auditarEliminar(entidad, obj, etiqueta, resumen) {
        auditar(entidad, obj.id, etiqueta, "Eliminar", "Registro completo", resumen, "—");
    }

    /* ======================================================================
       5. MOTOR DE CÁLCULO
       Funciones puras: reciben el estado y devuelven resultados.
       Se usan tanto en las vistas como en los casos de prueba (Tabla 7).
    ====================================================================== */

    const Motor = {

        costosActivos(E, proyectoId) {
            return E.costos.filter((c) => c.proyectoId === proyectoId && c.estado !== "excluido");
        },

        /* Reparto de una bolsa de costos indirectos según su base documentada */
        distribucion(bolsa) {
            const valor = num(bolsa.valor);
            const filas = (bolsa.asignaciones || []).map((a) => ({ proyectoId: a.proyectoId, cantidad: num(a.cantidad) }));
            const sumaCant = suma(filas, (f) => f.cantidad);
            const base = Math.max(num(bolsa.baseTotal), sumaCant);
            filas.forEach((f) => {
                f.pct = base > 0 ? (f.cantidad / base) * 100 : 0;
                f.valor = base > 0 ? Math.round((valor * f.cantidad) / base) : 0;
            });
            const asignado = suma(filas, (f) => f.valor);
            const resto = Math.max(base - sumaCant, 0);
            const sinAsignar = { cantidad: resto, pct: base > 0 ? (resto / base) * 100 : 0, valor: valor - asignado };
            if (resto === 0 && filas.length) {
                // Reparto completo: la diferencia de redondeo se suma a la fila mayor
                const dif = valor - asignado;
                if (dif !== 0) {
                    const mayor = filas.reduce((m, f) => (f.valor > m.valor ? f : m), filas[0]);
                    mayor.valor += dif;
                }
                sinAsignar.valor = 0;
            }
            filas.forEach((f) => {
                f.formula = fmtM(valor) + " × (" + fmtN(f.cantidad) + " ÷ " + fmtN(base) + ") = " + fmtM(f.valor);
            });
            return { base, filas, sinAsignar, valor, sumaCant };
        },

        /* Indirectos aplicados a un proyecto (solo bolsas aplicadas) */
        indirectosProyecto(E, proyectoId) {
            const items = [];
            let total = 0;
            E.bolsas.filter((b) => b.aplicada).forEach((b) => {
                const d = Motor.distribucion(b);
                d.filas.filter((f) => f.proyectoId === proyectoId).forEach((f) => {
                    items.push({ bolsa: b, fila: f, base: d.base });
                    total += f.valor;
                });
            });
            return { total, items };
        },

        presupuestoTotal(E, p) {
            const lineas = E.presupuestos.filter((x) => x.proyectoId === p.id);
            return lineas.length ? suma(lineas, (x) => num(x.valor)) : num(p.presupuestoInicial);
        },

        limite(E, p) {
            return p.limiteAlerta === null || p.limiteAlerta === undefined || p.limiteAlerta === "" ? num(E.config.limiteDesviacion) : num(p.limiteAlerta);
        },

        /* Detalle presupuesto vs real por categoría */
        porCategoria(E, p) {
            const ppto = {};
            E.presupuestos.filter((x) => x.proyectoId === p.id).forEach((x) => { ppto[x.categoriaId] = (ppto[x.categoriaId] || 0) + num(x.valor); });
            const real = {};
            Motor.costosActivos(E, p.id).forEach((c) => { real[c.categoriaId] = (real[c.categoriaId] || 0) + num(c.valorTotal); });
            Motor.indirectosProyecto(E, p.id).items.forEach((i) => { real[i.bolsa.categoriaId] = (real[i.bolsa.categoriaId] || 0) + i.fila.valor; });
            const ids = new Set(Object.keys(ppto).concat(Object.keys(real)));
            const filas = [];
            E.categorias.forEach((cat) => {
                if (ids.has(cat.id)) {
                    const pr = ppto[cat.id] || 0;
                    const re = real[cat.id] || 0;
                    filas.push({ categoria: cat, ppto: pr, real: re, desv: re - pr, pct: pr > 0 ? ((re - pr) / pr) * 100 : null });
                    ids.delete(cat.id);
                }
            });
            ids.forEach((id) => {
                const pr = ppto[id] || 0;
                const re = real[id] || 0;
                filas.push({ categoria: { id, nombre: "(categoría eliminada)", grupo: "Sin grupo", tipo: "directo" }, ppto: pr, real: re, desv: re - pr, pct: pr > 0 ? ((re - pr) / pr) * 100 : null });
            });
            return filas;
        },

        /* Resumen completo de un proyecto */
        resumen(E, p) {
            const directo = suma(Motor.costosActivos(E, p.id), (c) => num(c.valorTotal));
            const indirecto = Motor.indirectosProyecto(E, p.id).total;
            const real = directo + indirecto;
            const ppto = Motor.presupuestoTotal(E, p);
            const precio = num(p.precioVenta);
            const desv = real - ppto;
            const desvPct = ppto > 0 ? (desv / ppto) * 100 : null;
            const utilidad = precio - real;
            const margen = precio > 0 ? (utilidad / precio) * 100 : null;
            const utilPpto = precio - ppto;
            const margenPpto = precio > 0 ? (utilPpto / precio) * 100 : null;
            const r = {
                proyecto: p, presupuesto: ppto, directo, indirecto, real, desv, desvPct,
                precio, utilidad, margen, utilPpto, margenPpto,
                limite: Motor.limite(E, p),
                ejecucion: ppto > 0 ? (real / ppto) * 100 : null,
                porCategoria: Motor.porCategoria(E, p)
            };
            r.alertas = Motor.alertas(E, r);
            return r;
        },

        /* Alertas automáticas: desviación sobre el límite, costo sobre el presupuesto, margen bajo */
        alertas(E, r) {
            const out = [];
            const p = r.proyecto;
            const lim = r.limite;
            const add = (nivel, texto) => out.push({ nivel, texto, proyectoId: p.id, proyecto: p.nombre });
            if (r.real === 0) {
                add("info", "Aún no hay costos reales registrados para este proyecto. Regístralos en «Registro de costos» (y los indirectos en «Costos indirectos»); hasta entonces la desviación, la utilidad y el margen no son representativos.");
            }
            if (r.presupuesto <= 0) {
                add("aviso", "El proyecto no tiene presupuesto definido; no se puede medir la desviación.");
            } else if (r.desvPct > lim) {
                add("critica", "La desviación (" + fmtP(r.desvPct, true) + ", " + fmtMSigno(r.desv) + ") supera el límite configurado de " + fmtP(lim) + ".");
            } else if (r.real > r.presupuesto) {
                add("aviso", "El costo real superó el presupuesto en " + fmtM(r.desv) + " (" + fmtP(r.desvPct, true) + "), aún dentro del límite de " + fmtP(lim) + ".");
            } else if (p.estado === "En ejecución" && r.ejecucion !== null && r.ejecucion >= num(E.config.avisoEjecucion)) {
                add("info", "La ejecución llegó al " + fmtP(r.ejecucion) + " del presupuesto.");
            }
            if (r.presupuesto > 0 || r.real > 0) {
                r.porCategoria.forEach((f) => {
                    if (f.real > 0 && f.ppto === 0) {
                        add("aviso", "«" + f.categoria.nombre + "» tiene costos reales (" + fmtM(f.real) + ") y ningún valor presupuestado.");
                    } else if (f.pct !== null && f.pct > lim) {
                        add("aviso", "«" + f.categoria.nombre + "» supera su presupuesto en " + fmtP(f.pct, true) + " (" + fmtMSigno(f.desv) + ").");
                    }
                });
            }
            if (r.precio > 0 && r.real > 0) {
                if (r.utilidad < 0) {
                    add("critica", "El proyecto genera pérdida: costo real " + fmtM(r.real) + " frente a un precio de venta de " + fmtM(r.precio) + ".");
                } else if (r.margen < num(E.config.margenMinimo)) {
                    add("aviso", "El margen real (" + fmtP(r.margen) + ") está por debajo del mínimo configurado (" + fmtP(num(E.config.margenMinimo)) + ").");
                }
            }
            return out;
        },

        /* ---- Control de duplicados ---- */
        claveDuplicado(c) {
            return [c.fecha, norm(c.descripcion), Math.round(num(c.valorTotal)), norm(c.proveedor)].join("|");
        },

        /* dura: mismo soporte + proveedor + descripción + valor (mismo comprobante contado dos veces)
           probable: misma fecha, descripción, valor y proveedor, aunque cambie centro o proyecto */
        buscarDuplicado(E, nuevo, ignorarId) {
            const otros = E.costos.filter((c) => c.id !== ignorarId && c.estado !== "excluido");
            const sop = norm(nuevo.soporte);
            const dura = sop
                ? otros.find((c) => norm(c.soporte) === sop && norm(c.proveedor) === norm(nuevo.proveedor)
                    && norm(c.descripcion) === norm(nuevo.descripcion) && Math.round(num(c.valorTotal)) === Math.round(num(nuevo.valorTotal)))
                : null;
            const clave = Motor.claveDuplicado(nuevo);
            const probable = otros.find((c) => Motor.claveDuplicado(c) === clave) || null;
            return { dura: dura || null, probable };
        },

        gruposDuplicados(E) {
            const mapa = {};
            E.costos.filter((c) => c.estado !== "excluido").forEach((c) => {
                const k = Motor.claveDuplicado(c);
                (mapa[k] = mapa[k] || []).push(c);
            });
            return Object.keys(mapa).filter((k) => mapa[k].length > 1).map((k) => mapa[k]);
        }
    };

    /* ======================================================================
       6. INTERFAZ COMÚN: toasts, modales, formularios, exportación
    ====================================================================== */

    const ACCIONES = {};   // data-accion="nombre"  → clic
    const FORMS = {};      // data-form="nombre"    → envío de formulario
    const FILTROS = {};    // data-filtro="nombre"  → evento input
    const CAMBIOS = {};    // data-cambio="nombre"  → evento change

    const ui = {
        costos: { q: "", proyecto: "", centro: "", categoria: "", estado: "activo", desde: "", hasta: "" },
        proyectos: { q: "", estado: "" },
        panel: { estado: "" },
        informes: { tab: "proyectos", proyecto: "" },
        admin: { tab: "empresa" },
        auditoria: { q: "", entidad: "", usuario: "", accion: "", limite: 100 },
        pruebas: { resultados: null }
    };

    function aviso(mensaje, tipo) {
        const cont = $("#toasts");
        if (!cont) { return; }
        const t = document.createElement("div");
        t.className = "toast" + (tipo ? " " + tipo : "");
        t.textContent = mensaje;
        cont.appendChild(t);
        setTimeout(() => t.remove(), tipo === "error" ? 7000 : 4200);
    }

    /* ---- Modales apilables con control de foco ---- */
    const pilaModales = [];

    function abrirModal(op) {
        const previo = document.activeElement;
        const el = document.createElement("div");
        el.className = "modal";
        const tid = uid("mt");
        el.innerHTML =
            '<div class="modal-caja' + (op.ancho ? " ancho" : "") + '" role="dialog" aria-modal="true" aria-labelledby="' + tid + '">' +
            '<button type="button" class="cerrar" aria-label="Cerrar" data-cerrar-modal>×</button>' +
            '<h3 id="' + tid + '">' + esc(op.titulo) + "</h3>" +
            '<div class="modal-cuerpo">' + op.html + "</div></div>";
        document.body.appendChild(el);
        document.body.style.overflow = "hidden";
        const m = {
            el, previo, alCerrar: op.alCerrar, cerrarFondo: !!op.cerrarFondo,
            cerrar() {
                const i = pilaModales.indexOf(m);
                if (i === -1) { return; }
                pilaModales.splice(i, 1);
                el.remove();
                if (!pilaModales.length) { document.body.style.overflow = ""; }
                if (m.previo && document.body.contains(m.previo)) { m.previo.focus(); }
                if (m.alCerrar) { m.alCerrar(); }
            }
        };
        pilaModales.push(m);
        el.addEventListener("mousedown", (e) => {
            if (e.target === el && m.cerrarFondo) { m.cerrar(); }
        });
        const primero = $("input:not([type=hidden]):not([readonly]), select, textarea", el) || $(".cerrar", el);
        if (primero) { primero.focus(); }
        if (op.enAbrir) { op.enAbrir(m); }
        return m;
    }

    function modalDe(elemento) {
        const raiz = elemento.closest(".modal");
        return pilaModales.find((m) => m.el === raiz) || null;
    }

    function confirmar(op) {
        return new Promise((resolver) => {
            let listo = false;
            const m = abrirModal({
                titulo: op.titulo,
                html: "<div>" + op.mensaje + '</div><div class="modal-acciones">' +
                    '<button type="button" class="btn btn-borde-oscuro" data-r="no">' + esc(op.cancelar || "Cancelar") + "</button>" +
                    '<button type="button" class="btn ' + (op.peligro ? "btn-peligro" : "btn-primario") + '" data-r="si">' + esc(op.ok || "Aceptar") + "</button></div>",
                alCerrar: () => { if (!listo) { listo = true; resolver(false); } }
            });
            m.el.addEventListener("click", (e) => {
                const b = e.target.closest("[data-r]");
                if (!b) { return; }
                listo = true;
                m.cerrar();
                resolver(b.dataset.r === "si");
            });
            const botonOk = $('[data-r="si"]', m.el);
            if (botonOk) { botonOk.focus(); }
        });
    }

    function alerta(titulo, mensajeHTML) {
        abrirModal({ titulo, html: "<div>" + mensajeHTML + '</div><div class="modal-acciones"><button type="button" class="btn btn-primario" data-cerrar-modal>Entendido</button></div>', cerrarFondo: true });
    }

    /* ---- Campos de formulario accesibles ---- */
    function campo(o) {
        const id = o.id;
        const tipo = o.tipo || "text";
        const describe = (o.ayuda ? "ay-" + id + " " : "") + "er-" + id;
        let ctl;
        if (tipo === "select") {
            ctl = '<select id="' + id + '" name="' + (o.name || id) + '"' + (o.req ? ' required aria-required="true"' : "") + ' aria-describedby="' + describe + '"' + (o.attrs || "") + ">" +
                (o.opciones || []).map((x) => '<option value="' + esc(x[0]) + '"' + (String(x[0]) === String(o.valor === undefined ? "" : o.valor) ? " selected" : "") + ">" + esc(x[1]) + "</option>").join("") + "</select>";
        } else if (tipo === "textarea") {
            ctl = '<textarea id="' + id + '" name="' + (o.name || id) + '"' + (o.req ? ' required aria-required="true"' : "") + ' aria-describedby="' + describe + '"' + (o.attrs || "") + ">" + esc(o.valor === undefined ? "" : o.valor) + "</textarea>";
        } else {
            ctl = '<input id="' + id + '" name="' + (o.name || id) + '" type="' + tipo + '" value="' + esc(o.valor === undefined || o.valor === null ? "" : o.valor) + '"' +
                (o.req ? ' required aria-required="true"' : "") + (o.ph ? ' placeholder="' + esc(o.ph) + '"' : "") + ' aria-describedby="' + describe + '"' + (o.attrs || "") + ">";
        }
        return '<div class="campo' + (o.clase ? " " + o.clase : "") + '"><label for="' + id + '">' + esc(o.etiqueta) +
            (o.req ? ' <span class="req" aria-hidden="true">*</span>' : "") + "</label>" + ctl +
            (o.ayuda ? '<small class="ayuda" id="ay-' + id + '">' + esc(o.ayuda) + "</small>" : "") +
            '<small class="error" id="er-' + id + '" role="alert"></small></div>';
    }

    function mostrarError(form, id, mensaje) {
        const inp = form.querySelector("#" + id);
        const er = form.querySelector("#er-" + id);
        if (er) { er.textContent = mensaje || ""; }
        if (inp) {
            inp.classList.toggle("invalido", !!mensaje);
            inp.setAttribute("aria-invalid", mensaje ? "true" : "false");
        }
        return !mensaje;
    }

    function valorCampo(inp) {
        if (!inp) { return ""; }
        if (inp.type === "checkbox") { return inp.checked; }
        return String(inp.value).trim();
    }

    /* reglas: { idCampo: (valor, input, form) => "mensaje de error" | "" } */
    function validar(form, reglas) {
        form._reglas = reglas;
        let primero = null;
        Object.keys(reglas).forEach((id) => {
            const inp = form.querySelector("#" + id);
            if (!inp) { return; }
            const msg = reglas[id](valorCampo(inp), inp, form);
            mostrarError(form, id, msg);
            if (msg && !primero) { primero = inp; }
        });
        if (primero) { primero.focus(); }
        return !primero;
    }

    function registrarReglas(form, reglas) {
        form._reglas = reglas;
    }

    const R = {
        req: (msg) => (v) => (v === "" || v === false ? msg : ""),
        texto: (min, msg) => (v) => (String(v).length < min ? msg : ""),
        numeroMin: (min, msg, vacioMsg) => (v) => {
            if (v === "") { return vacioMsg || msg; }
            const n = Number(v);
            return Number.isFinite(n) && n >= min ? "" : msg;
        },
        numeroPos: (msg) => (v) => {
            if (v === "") { return msg; }
            const n = Number(v);
            return Number.isFinite(n) && n > 0 ? "" : msg;
        }
    };

    /* ---- Exportación de conjuntos de datos ---- */
    function exportarCSV(titulo, columnas, filas, base) {
        const sep = S.config.separadorCsv === "," ? "," : ";";
        const contenido = "﻿" + generarCSV(columnas, filas, sep);
        descargar(nombreArchivo(base, "csv"), contenido, "text/csv;charset=utf-8");
        aviso("Se descargó «" + titulo + "» en CSV (compatible con Excel).");
    }

    /* ---- Pequeños bloques de HTML reutilizables ---- */
    function badgeEstado(estado) {
        const clase = estado === "En ejecución" ? "ejecucion" : estado === "Pausado" ? "pausado" : "finalizado";
        return '<span class="badge ' + clase + '">' + esc(estado) + "</span>";
    }

    function kpi(titulo, valor, nota, clase) {
        return '<div class="kpi ' + (clase || "") + '"><span class="k-t">' + esc(titulo) + "</span><strong>" + valor + "</strong>" + (nota ? "<small>" + nota + "</small>" : "") + "</div>";
    }

    function barraEjecucion(real, ppto) {
        if (!(ppto > 0)) { return '<span class="ayuda">Sin presupuesto</span>'; }
        const pct = (real / ppto) * 100;
        const clase = pct > 100 ? "excede" : pct >= num(S.config.avisoEjecucion) ? "alta" : "";
        return '<div class="barra ' + clase + '" role="img" aria-label="Ejecución del ' + fmtP(pct) + '"><i style="width:' + Math.min(pct, 100).toFixed(1) + '%"></i></div>';
    }

    function claseDesv(v) {
        return v > 0 ? "pos" : v < 0 ? "neg" : "";
    }

    function htmlAlertas(lista, conEnlace) {
        if (!lista.length) { return '<div class="alertas"><div class="alerta ok">✔ Sin alertas: los costos reales están dentro de los límites configurados.</div></div>'; }
        const icono = { critica: "⛔", aviso: "⚠️", info: "ℹ️" };
        return '<div class="alertas" role="list">' + lista.map((a) =>
            '<div class="alerta ' + a.nivel + '" role="listitem"><span aria-hidden="true">' + icono[a.nivel] + "</span><span>" +
            (conEnlace ? "<strong>" + esc(a.proyecto) + ":</strong> " : "") + esc(a.texto) + "</span>" +
            (conEnlace ? '<a href="#/control/' + esc(a.proyectoId) + '">Ver análisis</a>' : "") + "</div>").join("") + "</div>";
    }

    const ORDEN_NIVEL = { critica: 0, aviso: 1, info: 2 };

    function todasLasAlertas(proyectos) {
        const out = [];
        proyectos.forEach((p) => Motor.resumen(S, p).alertas.forEach((a) => out.push(a)));
        return out.sort((a, b) => ORDEN_NIVEL[a.nivel] - ORDEN_NIVEL[b.nivel]);
    }

    function nombreDe(lista, id, campo) {
        const x = lista.find((e) => e.id === id);
        return x ? x[campo || "nombre"] : "(eliminado)";
    }

    const proyectoNombre = (id) => nombreDe(S.proyectos, id);
    const centroNombre = (id) => nombreDe(S.centros, id);
    const categoriaNombre = (id) => nombreDe(S.categorias, id);

    function opcionesProyectos(vacio, soloAbiertos) {
        const ops = vacio ? [["", vacio]] : [];
        S.proyectos.filter((p) => !soloAbiertos || p.estado !== "Finalizado").forEach((p) => ops.push([p.id, p.codigo + " · " + p.nombre]));
        return ops;
    }

    function opcionesCentros(vacio, soloActivos, incluirId) {
        const ops = vacio ? [["", vacio]] : [];
        S.centros.filter((c) => !soloActivos || c.activo || c.id === incluirId).forEach((c) => ops.push([c.id, c.codigo + " · " + c.nombre]));
        return ops;
    }

    function opcionesCategorias(vacio, tipo, incluirId) {
        const ops = vacio ? [["", vacio]] : [];
        S.categorias.filter((c) => (!tipo || c.tipo === tipo) && (c.activa || c.id === incluirId)).forEach((c) => ops.push([c.id, c.nombre + " (" + c.grupo + ")"]));
        return ops;
    }

    function cabecera(titulo, descripcion, accionesHTML) {
        return '<div class="pagina-titulo"><div><h1>' + esc(titulo) + "</h1>" + (descripcion ? "<p>" + descripcion + "</p>" : "") + "</div>" +
            (accionesHTML ? '<div class="acciones">' + accionesHTML + "</div>" : "") + "</div>";
    }

    function bloqueImpresion(titulo) {
        const u = usuarioActual();
        return '<div class="solo-impresion"><strong>SOLAR COST</strong> · ' + esc(S.empresa.nombre) + "<br>" + esc(titulo) +
            "<br>Generado el " + esc(fmtFechaHora(new Date().toISOString())) + " por " + esc(u ? u.nombre : "") +
            '<br><em>Herramienta de apoyo al control de costos; no reemplaza el sistema contable oficial. Datos de demostración = supuestos del grupo.</em></div>';
    }

    /* ======================================================================
       7. NAVEGACIÓN
    ====================================================================== */

    const VISTAS = {};   // se llena en la sección de vistas

    const MENU = [
        { grupo: "General", items: [["inicio", "🏠", "Inicio"], ["panel", "📊", "Panel"]] },
        { grupo: "Trabajo diario", items: [["proyectos", "📁", "Proyectos"], ["costos", "🧾", "Costos"], ["centros", "🏷️", "Centros y categorías"], ["indirectos", "🔀", "Indirectos"]] },
        { grupo: "Resultados", items: [["control", "⚖️", "Presupuesto y utilidad"], ["informes", "📈", "Informes"]] },
        { grupo: "Plataforma", items: [["planes", "💳", "Planes y soporte"], ["cuestionario", "📝", "Cuestionario"], ["normativa", "⚖️", "Normas tributarias"]] },
        { grupo: "Administración", items: [["auditoria", "🕵️", "Auditoría"], ["admin", "⚙️", "Administración"], ["pruebas", "✅", "Pruebas"]] }
    ];

    // La ruta se guarda también en memoria: así la navegación funciona aunque el navegador
    // o la vista previa no permita cambiar la dirección de la página.
    let rutaMem = "";

    function rutaActual() {
        const h = (rutaMem || location.hash).replace(/^#\/?/, "");
        const partes = h.split("/");
        return { vista: partes[0] || "inicio", param: partes[1] ? decodeURIComponent(partes[1]) : "" };
    }

    function navegar(vista, param) {
        irA("#/" + vista + (param ? "/" + encodeURIComponent(param) : ""));
    }

    function irA(destino) {
        if (rutaMem === destino || (!rutaMem && location.hash === destino)) { render(); return; }
        rutaMem = destino;
        try { history.pushState(null, "", destino); } catch (e) { /* la ruta queda solo en memoria */ }
        abrirMenu(false);
        render({ foco: true });
    }

    function puedeVer(vista) {
        const v = VISTAS[vista];
        return !!v && (!v.perm || can(v.perm));
    }

    function construirMenu() {
        const nav = $("#menu");
        let html = "";
        MENU.forEach((g) => {
            const items = g.items.filter((i) => puedeVer(i[0]));
            if (!items.length) { return; }
            html += '<div class="menu-grupo">' + esc(g.grupo) + "</div>";
            items.forEach((i) => { html += '<a href="#/' + i[0] + '" data-vista="' + i[0] + '"><span aria-hidden="true">' + i[1] + "</span>" + esc(i[2]) + "</a>"; });
        });
        nav.innerHTML = html;
    }

    function marcarMenu(vista) {
        $$("#menu a").forEach((a) => {
            const activo = a.dataset.vista === vista;
            a.classList.toggle("activo", activo);
            if (activo) { a.setAttribute("aria-current", "page"); } else { a.removeAttribute("aria-current"); }
        });
    }

    function abrirMenu(abrir) {
        $("#menu").classList.toggle("abierto", abrir);
        $("#velo").classList.toggle("visible", abrir);
        $("#velo").hidden = !abrir;
        const b = $("#btnMenu");
        b.classList.toggle("abierto", abrir);
        b.setAttribute("aria-expanded", String(abrir));
        b.setAttribute("aria-label", abrir ? "Cerrar menú" : "Abrir menú");
    }

    function render(opciones) {
        if (!usuarioActual()) { return; }
        const op = opciones || {};
        const r = rutaActual();
        let vista = VISTAS[r.vista];
        if (!vista) {
            navegar("inicio");
            return;
        }
        if (vista.perm && !can(vista.perm)) {
            aviso("Tu rol (" + ROLES[usuarioActual().rol] + ") no tiene acceso a «" + vista.titulo + "».", "aviso");
            navegar("inicio");
            return;
        }
        marcarMenu(r.vista);
        const y = window.scrollY;
        const cont = $("#contenido");
        cont.innerHTML = vista.html(r.param);
        if (vista.montar) { vista.montar(r.param); }
        document.title = vista.titulo + " | SOLAR COST";
        if (op.mantener) {
            window.scrollTo(0, y);
        } else {
            window.scrollTo(0, 0);
            if (op.foco) { cont.focus({ preventScroll: true }); }
        }
    }

    const refrescar = () => render({ mantener: true });

    /* Cada cambio de datos: guarda, y vuelve a pintar la vista actual */
    function persistirYRefrescar() {
        guardar();
        refrescar();
    }

    /* ======================================================================
       8. VISTAS
    ====================================================================== */

    const PLANES = {
        basico: { id: "basico", nombre: "Básico", usuarios: 2, proyectos: 5, precio: 100000, funciones: "Registro de costos por categoría, presupuesto frente a ejecución e informe de rentabilidad en PDF." },
        profesional: { id: "profesional", nombre: "Profesional", usuarios: 5, proyectos: 20, precio: 200000, funciones: "Todo lo del plan Básico, más distribución de costos indirectos con bases configurables, alertas de sobrecosto y exportación a Excel." },
        empresarial: { id: "empresarial", nombre: "Empresarial", usuarios: 15, proyectos: null, precio: 350000, funciones: "Todo lo del plan Profesional, más roles y permisos avanzados, registro de auditoría, capacitación inicial y soporte prioritario." }
    };

    const planActual = () => PLANES[S.empresa.plan] || PLANES.empresarial;
    const limiteTexto = (v) => (v === null ? "sin límite definido" : String(v));

    /* ---------------------------------------------------------------- INICIO */
    VISTAS.inicio = {
        titulo: "Inicio",
        html() {
            const u = usuarioActual();
            const verFin = can("ver.finanzas");
            const nombre = u.nombre.split(" ")[0];
            const hora = new Date().getHours();
            const saludo = hora < 12 ? "Buenos días" : hora < 19 ? "Buenas tardes" : "Buenas noches";

            // Acciones rápidas según el rol
            const rapidas = [
                can("proyectos.escribir") && ["accion", "nuevoProyecto", "📁", "Nuevo proyecto", "Crea una instalación"],
                can("costos.escribir") && ["accion", "nuevoCosto", "🧾", "Registrar costo", "Anota un gasto real"],
                can("indirectos.escribir") && ["accion", "nuevaBolsa", "🔀", "Repartir indirectos", "Supervisión y otros"],
                verFin && ["enlace", "#/control", "⚖️", "Ver resultados", "Utilidad y alertas"],
                can("ver.informes") && ["enlace", "#/informes", "📈", "Informes", "Excel y PDF"]
            ].filter(Boolean).map((r) => (r[0] === "accion"
                ? '<button type="button" class="rapida" data-accion="' + r[1] + '">'
                : '<a class="rapida" href="' + r[1] + '">') +
                '<span class="rapida-ico" aria-hidden="true">' + r[2] + "</span><strong>" + r[3] + "</strong><small>" + r[4] + "</small>" + (r[0] === "accion" ? "</button>" : "</a>")).join("");

            // Resumen en vivo
            let resumen = "";
            if (verFin) {
                const res = S.proyectos.map((p) => Motor.resumen(S, p));
                const criticas = suma(res, (r) => r.alertas.filter((a) => a.nivel === "critica").length);
                const avisos = suma(res, (r) => r.alertas.filter((a) => a.nivel === "aviso").length);
                resumen = '<div class="kpis">' +
                    kpi("Proyectos en ejecución", String(S.proyectos.filter((p) => p.estado === "En ejecución").length), "de " + S.proyectos.length + " en total") +
                    kpi("Costo real acumulado", fmtM(suma(res, (r) => r.real)), "de " + fmtM(suma(res, (r) => r.presupuesto)) + " presupuestados") +
                    '<a class="kpi ' + (criticas ? "malo" : avisos ? "medio" : "bueno") + '" href="#/panel" style="text-decoration:none;color:inherit"><span class="k-t">Alertas</span><strong>' + (criticas + avisos) + "</strong><small>" + criticas + " críticas · " + avisos + " avisos. Ver detalle</small></a></div>";
            }

            // Paso a paso con estado real
            const hayPresupuesto = S.presupuestos.length > 0;
            const pasos = [
                can("proyectos.escribir") && [S.proyectos.length > 0, "Crea tu proyecto", S.proyectos.length + " creado(s)", "#/proyectos"],
                can("presupuesto.escribir") && [hayPresupuesto, "Define el presupuesto por categoría", hayPresupuesto ? "Listo" : "En «Presupuesto y utilidad» › Editar presupuesto", "#/control"],
                can("costos.escribir") && [S.costos.length > 0, "Registra los costos reales", S.costos.length + " registro(s)", "#/costos"],
                can("indirectos.escribir") && [S.bolsas.length > 0, "Reparte los costos indirectos (opcional)", S.bolsas.length + " bolsa(s)", "#/indirectos"],
                verFin && [false, "Revisa la utilidad, el margen y las alertas", "Se calcula solo", "#/control"]
            ].filter(Boolean);
            const htmlPasos = pasos.length ? '<h2 class="sub">Paso a paso</h2><ol class="pasos">' + pasos.map((p, i) =>
                '<li class="' + (p[0] ? "hecho" : "") + '"><a href="' + p[3] + '"><span class="paso-n" aria-hidden="true">' + (p[0] ? "✔" : i + 1) + "</span><span><strong>" + esc(p[1]) + "</strong><small>" + esc(p[2]) + "</small></span></a></li>").join("") + "</ol>" : "";

            // Accesos con contadores
            const accesos = [
                ["proyectos", "📁", "Proyectos", S.proyectos.length + " registrados"],
                ["costos", "🧾", "Costos", S.costos.filter((c) => c.estado !== "excluido").length + " registros"],
                ["centros", "🏷️", "Centros y categorías", S.centros.length + " centros · " + S.categorias.length + " categorías"],
                ["indirectos", "🔀", "Costos indirectos", S.bolsas.length + (S.bolsas.length === 1 ? " bolsa" : " bolsas")],
                ["control", "⚖️", "Presupuesto y utilidad", "Desviación, margen y alertas"],
                ["informes", "📈", "Informes", "6 informes · Excel y PDF"],
                ["planes", "💳", "Planes y soporte", "Planes y simulador"],
                ["cuestionario", "📝", "Cuestionario", S.cuestionarios.length + " respuestas"]
            ].filter((m) => puedeVer(m[0]));

            return '<div class="bienvenida"><div><h1>' + saludo + ", " + esc(nombre) + '</h1><p>' + esc(S.empresa.nombre) + " · " + esc(ROLES[u.rol]) + "</p></div>" +
                '<div class="acciones no-imprimir">' + (verFin && S.proyectos.some((p) => p.id === "p1") ? '<a class="btn btn-solar" href="#/control/p1">Ver caso demostrativo</a>' : "") + "</div></div>" +
                '<div class="rapidas">' + rapidas + "</div>" + resumen + htmlPasos +
                '<h2 class="sub">Ir a…</h2><div class="grid-4">' + accesos.map((m) =>
                    '<a class="card card-link acceso-card" href="#/' + m[0] + '"><div class="icono" aria-hidden="true">' + m[1] + "</div><h3>" + esc(m[2]) + "</h3><p>" + esc(m[3]) + "</p></a>").join("") + "</div>" +
                '<details class="mas-info"><summary>Sobre SOLAR COST, alcance y fórmulas</summary>' +
                '<div class="callout"><strong>Alcance.</strong> Es una herramienta de apoyo al control de costos: no reemplaza el sistema contable oficial ni el criterio del contador. Los datos iniciales son <strong>supuestos del grupo</strong> para validación con empresas del sector.</div>' +
                '<p style="margin-bottom:12px">Control de costos por proyecto para empresas que venden e instalan sistemas de energía solar en Pereira, Risaralda y su área de influencia. Cada valor queda asociado a un proyecto, un centro de costo, un responsable y una fecha.</p>' +
                '<div class="formulas">Costo real = costos directos + indirectos asignados<br>Desviación = costo real − costo presupuestado<br>Desviación % = (desviación ÷ presupuestado) × 100<br>Utilidad = precio de venta − costo real<br>Margen = (utilidad ÷ precio de venta) × 100<br>Indirecto asignado = valor de la bolsa × (base del proyecto ÷ base total)</div>' +
                '<div class="grid-2" style="margin-top:16px"><div class="card"><h3>Visión</h3><p>Ser, dentro de cinco años, una herramienta de referencia para el control de costos de las empresas de energía solar del Eje Cafetero, reconocida por la claridad de su información y su confiabilidad.</p></div>' +
                '<div class="card"><h3>Misión</h3><p>Ofrecer a las empresas del sector una plataforma web, por suscripción, para registrar, clasificar y analizar los costos de cada proyecto y conocer su rentabilidad real con información soportada.</p></div></div>' +
                '<p style="margin-top:14px"><strong>Equipo:</strong> Alexsander Bedoya Martínez · Brenda Lizeht Cardona Aristizabal · Karol Valeria Corredor Rodríguez. Contabilidad y Finanzas, Politécnico Superior Cafetero, Pereira, 2026.</p></details>';
        }
    };

    /* ---------------------------------------------------------------- PANEL */
    VISTAS.panel = {
        titulo: "Panel de control",
        perm: "ver.finanzas",
        html() {
            const lista = S.proyectos.filter((p) => !ui.panel.estado || p.estado === ui.panel.estado);
            const res = lista.map((p) => Motor.resumen(S, p));
            const tPpto = suma(res, (r) => r.presupuesto);
            const tReal = suma(res, (r) => r.real);
            const tPrecio = suma(res, (r) => r.precio);
            const tDesv = tReal - tPpto;
            const tDesvPct = tPpto > 0 ? (tDesv / tPpto) * 100 : null;
            const tUtil = tPrecio - tReal;
            const tMargen = tPrecio > 0 ? (tUtil / tPrecio) * 100 : null;
            const enEjec = S.proyectos.filter((p) => p.estado === "En ejecución").length;
            const alertas = todasLasAlertas(lista);

            // Costo real por grupo de categoría
            const grupos = {};
            res.forEach((r) => r.porCategoria.forEach((f) => { grupos[f.categoria.grupo] = (grupos[f.categoria.grupo] || 0) + f.real; }));
            const maxGrupo = Math.max.apply(null, Object.values(grupos).concat([1]));
            const barras = Object.keys(grupos).filter((g) => grupos[g] > 0).map((g) =>
                '<div class="barra-fila"><span>' + esc(g) + '</span><div class="barra"><i style="width:' + ((grupos[g] / maxGrupo) * 100).toFixed(1) + '%"></i></div><strong class="num">' + fmtM(grupos[g]) + "</strong></div>").join("");

            const plan = planActual();
            const usuariosActivos = S.usuarios.filter((u) => u.activo).length;
            const proyActivos = S.proyectos.filter((p) => p.estado !== "Finalizado").length;

            const filas = res.map((r) =>
                "<tr><td><a href=\"#/control/" + esc(r.proyecto.id) + "\"><strong>" + esc(r.proyecto.nombre) + "</strong></a><br><small class=\"ayuda\">" + esc(r.proyecto.codigo) + "</small></td>" +
                "<td>" + badgeEstado(r.proyecto.estado) + "</td>" +
                '<td class="num">' + fmtM(r.presupuesto) + '</td><td class="num">' + fmtM(r.real) + "</td>" +
                '<td class="num ' + claseDesv(r.desv) + '">' + fmtMSigno(r.desv) + '</td><td class="num ' + (r.desvPct > r.limite ? "pos" : "") + '">' + fmtP(r.desvPct, true) + "</td>" +
                '<td class="num">' + fmtP(r.margen) + "</td><td>" + barraEjecucion(r.real, r.presupuesto) + "</td></tr>").join("");

            const recientes = can("ver.auditoria") ? S.auditoria.slice(0, 5) : [];

            return cabecera("Panel de control", "Resumen del costeo de todos los proyectos de " + esc(S.empresa.nombre) + ".",
                '<div class="campo"><label for="pnEstado" class="sr-only">Filtrar por estado</label><select id="pnEstado" data-cambio="panelEstado" aria-label="Filtrar proyectos por estado">' +
                [["", "Todos los estados"], ["En ejecución", "En ejecución"], ["Pausado", "Pausado"], ["Finalizado", "Finalizado"]].map((o) => '<option value="' + o[0] + '"' + (ui.panel.estado === o[0] ? " selected" : "") + ">" + o[1] + "</option>").join("") + "</select></div>") +
                '<div class="kpis">' +
                kpi("Proyectos", String(lista.length), enEjec + " en ejecución") +
                kpi("Costo presupuestado", fmtM(tPpto), "Suma de los proyectos mostrados") +
                kpi("Costo real", fmtM(tReal), "Directos + indirectos asignados") +
                kpi("Desviación", fmtMSigno(tDesv), fmtP(tDesvPct, true) + " sobre lo presupuestado", tDesv > 0 ? "malo" : "bueno") +
                kpi("Utilidad real", fmtM(tUtil), "Parcial en proyectos en ejecución", tUtil < 0 ? "malo" : "") +
                kpi("Margen sobre ventas", fmtP(tMargen), "Mínimo configurado: " + fmtP(num(S.config.margenMinimo)), tMargen !== null && tMargen < num(S.config.margenMinimo) ? "malo" : "bueno") +
                "</div>" +

                '<h2 class="sub">Alertas</h2>' + htmlAlertas(alertas, true) +

                '<h2 class="sub">Proyectos</h2><div class="tabla-wrap"><table><thead><tr><th>Proyecto</th><th>Estado</th><th class="num">Presupuesto</th><th class="num">Costo real</th><th class="num">Desviación</th><th class="num">Desv. %</th><th class="num">Margen real</th><th>Ejecución</th></tr></thead><tbody>' +
                (filas || '<tr><td colspan="8" class="vacio">No hay proyectos con ese filtro.</td></tr>') + "</tbody></table></div>" +

                '<div class="grid-2" style="margin-top:24px"><div class="card"><h3>Costo real por grupo de categoría</h3><div class="barras-h">' + (barras || '<p class="vacio">Aún no hay costos registrados.</p>') + "</div></div>" +
                '<div class="card"><h3>Uso del plan ' + esc(plan.nombre) + "</h3><p>Usuarios activos: <strong>" + usuariosActivos + "</strong> de " + limiteTexto(plan.usuarios) + "<br>Proyectos abiertos (en ejecución o pausados): <strong>" + proyActivos + "</strong> de " + limiteTexto(plan.proyectos) +
                "<br>Vigencia hasta: <strong>" + esc(fmtFecha(S.empresa.vigencia)) + '</strong></p><p style="margin-top:8px"><a href="#/planes">Ver planes y simulador</a></p></div></div>' +

                (recientes.length ? '<h2 class="sub">Últimos movimientos de auditoría</h2><div class="tabla-wrap"><table><thead><tr><th>Fecha</th><th>Usuario</th><th>Entidad</th><th>Acción</th><th>Detalle</th></tr></thead><tbody>' +
                    recientes.map((a) => "<tr><td>" + esc(fmtFechaHora(a.fecha)) + "</td><td>" + esc(a.usuario) + "</td><td>" + esc(a.entidad) + "</td><td>" + esc(a.accion) + "</td><td>" + esc(a.etiqueta) + " · " + esc(a.campo) + "</td></tr>").join("") +
                    '</tbody></table></div><p style="margin-top:8px"><a href="#/auditoria">Ver toda la auditoría</a></p>' : "");
        }
    };

    CAMBIOS.panelEstado = (el) => { ui.panel.estado = el.value; refrescar(); };

    /* ---------------------------------------------------------------- PROYECTOS */
    const CAMPOS_PROYECTO = {
        nombre: ["Nombre"], cliente: ["Cliente"], descripcion: ["Descripción del servicio"],
        inicio: ["Fecha de inicio", fmtFecha], fin: ["Fecha de fin", fmtFecha], estado: ["Estado"],
        presupuestoInicial: ["Presupuesto inicial", fmtM], precioVenta: ["Precio de venta", fmtM],
        limiteAlerta: ["Límite de alerta (%)"]
    };

    function htmlListaProyectos() {
        const fin = can("ver.finanzas");
        const q = norm(ui.proyectos.q);
        const lista = S.proyectos.filter((p) =>
            (!ui.proyectos.estado || p.estado === ui.proyectos.estado) &&
            (!q || norm(p.nombre + " " + p.cliente + " " + p.codigo).indexOf(q) !== -1));
        if (!lista.length) { return '<div class="tabla-wrap"><p class="vacio">No hay proyectos que coincidan.' + (can("proyectos.escribir") ? " Crea el primero con «Nuevo proyecto»." : "") + "</p></div>"; }
        const filas = lista.map((p) => {
            const r = fin ? Motor.resumen(S, p) : null;
            const estado = can("proyectos.escribir")
                ? '<select data-cambio="estadoProyecto" data-id="' + esc(p.id) + '" aria-label="Estado de ' + esc(p.nombre) + '">' + ["En ejecución", "Pausado", "Finalizado"].map((e) => '<option' + (e === p.estado ? " selected" : "") + ">" + e + "</option>").join("") + "</select>"
                : badgeEstado(p.estado);
            return "<tr><td>" + esc(p.codigo) + "</td><td><strong>" + esc(p.nombre) + "</strong><br><small class=\"ayuda\">" + esc(p.cliente) + "</small></td>" +
                "<td>" + esc(fmtFecha(p.inicio)) + " → " + esc(fmtFecha(p.fin)) + "</td><td>" + estado + "</td>" +
                (fin ? '<td class="num">' + fmtM(r.presupuesto) + '</td><td class="num">' + fmtM(p.precioVenta) + '</td><td class="num">' + fmtM(r.real) + '</td><td class="num ' + (r.desvPct > r.limite ? "pos" : "") + '">' + fmtP(r.desvPct, true) + '</td><td class="num">' + fmtP(r.margen) + "</td>" : "") +
                '<td class="acc">' + (fin ? '<a class="btn btn-sm btn-borde-oscuro" href="#/control/' + esc(p.id) + '">Analizar</a>' : "") +
                (can("proyectos.escribir") ? '<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarProyecto" data-id="' + esc(p.id) + '">Editar</button>' : "") +
                (can("proyectos.eliminar") ? '<button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarProyecto" data-id="' + esc(p.id) + '">Eliminar</button>' : "") + "</td></tr>";
        }).join("");
        return '<div class="tabla-wrap"><table><thead><tr><th>Código</th><th>Proyecto y cliente</th><th>Fechas</th><th>Estado</th>' +
            (fin ? '<th class="num">Presupuesto</th><th class="num">Precio de venta</th><th class="num">Costo real</th><th class="num">Desv. %</th><th class="num">Margen real</th>' : "") +
            '<th class="acc">Acciones</th></tr></thead><tbody>' + filas + "</tbody></table></div>";
    }

    VISTAS.proyectos = {
        titulo: "Proyectos",
        html() {
            return cabecera("Proyectos", "Cada instalación es un objeto de costeo. Define el cliente, las fechas, el presupuesto inicial, el precio de venta y el estado.",
                can("proyectos.escribir") ? '<button type="button" class="btn btn-primario" data-accion="nuevoProyecto">+ Nuevo proyecto</button>' : "") +
                '<div class="toolbar"><div class="campo ancho"><label for="fpQ">Buscar</label><input type="search" id="fpQ" data-filtro="proyectosQ" placeholder="Nombre, cliente o código" value="' + esc(ui.proyectos.q) + '"></div>' +
                '<div class="campo"><label for="fpEstado">Estado</label><select id="fpEstado" data-cambio="proyectosEstado">' +
                [["", "Todos"], ["En ejecución", "En ejecución"], ["Pausado", "Pausado"], ["Finalizado", "Finalizado"]].map((o) => '<option value="' + o[0] + '"' + (ui.proyectos.estado === o[0] ? " selected" : "") + ">" + o[1] + "</option>").join("") + "</select></div></div>" +
                '<div id="listaProyectos">' + htmlListaProyectos() + "</div>" +
                (can("ver.finanzas") ? "" : '<p class="ayuda" style="margin-top:10px">Tu rol no muestra precios, utilidades ni márgenes.</p>');
        }
    };

    FILTROS.proyectosQ = (el) => { ui.proyectos.q = el.value; $("#listaProyectos").innerHTML = htmlListaProyectos(); };
    CAMBIOS.proyectosEstado = (el) => { ui.proyectos.estado = el.value; $("#listaProyectos").innerHTML = htmlListaProyectos(); };

    CAMBIOS.estadoProyecto = (el) => {
        if (!can("proyectos.escribir")) { return; }
        const p = S.proyectos.find((x) => x.id === el.dataset.id);
        if (!p || p.estado === el.value) { return; }
        const antes = Object.assign({}, p);
        p.estado = el.value;
        auditarCambios("Proyecto", antes, p, { estado: CAMPOS_PROYECTO.estado }, p.codigo + " · " + p.nombre);
        guardar();
        aviso("«" + p.nombre + "» ahora está " + p.estado.toLowerCase() + ".");
        avisarLimitePlan();
        refrescar();
    };

    function avisarLimitePlan() {
        const plan = planActual();
        const abiertos = S.proyectos.filter((p) => p.estado !== "Finalizado").length;
        if (plan.proyectos !== null && abiertos > plan.proyectos) {
            aviso("Tienes " + abiertos + " proyectos abiertos y el plan " + plan.nombre + " incluye hasta " + plan.proyectos + ". Revisa los planes.", "aviso");
        }
    }

    function abrirFormProyecto(id) {
        const p = id ? S.proyectos.find((x) => x.id === id) : null;
        const d = p || { nombre: "", cliente: "", descripcion: "", inicio: hoy(), fin: "", estado: "En ejecución", presupuestoInicial: "", precioVenta: "", limiteAlerta: "" };
        const lineas = p ? S.presupuestos.filter((x) => x.proyectoId === p.id).length : 0;
        const html = '<form data-form="proyecto" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
            campo({ id: "py-nombre", name: "nombre", etiqueta: "Nombre del proyecto", valor: d.nombre, req: true, clase: "completo", ph: "Ej.: Instalación residencial 5,5 kWp" }) +
            campo({ id: "py-cliente", name: "cliente", etiqueta: "Cliente", valor: d.cliente, req: true }) +
            campo({ id: "py-estado", name: "estado", etiqueta: "Estado", tipo: "select", valor: d.estado, req: true, opciones: [["En ejecución", "En ejecución"], ["Pausado", "Pausado"], ["Finalizado", "Finalizado"]] }) +
            campo({ id: "py-descripcion", name: "descripcion", etiqueta: "Descripción del servicio", tipo: "textarea", valor: d.descripcion, clase: "completo", attrs: ' maxlength="400"' }) +
            campo({ id: "py-inicio", name: "inicio", etiqueta: "Fecha de inicio", tipo: "date", valor: d.inicio, req: true }) +
            campo({ id: "py-fin", name: "fin", etiqueta: "Fecha estimada de fin", tipo: "date", valor: d.fin }) +
            campo({ id: "py-presupuesto", name: "presupuestoInicial", etiqueta: "Presupuesto inicial (COP)", tipo: "number", valor: d.presupuestoInicial, req: true, attrs: ' min="0" step="1" inputmode="numeric"', ayuda: lineas ? "Este proyecto ya tiene presupuesto detallado por categoría; el costo presupuestado usa ese detalle." : "Total de costos que se espera tener. Luego puedes detallarlo por categoría." }) +
            campo({ id: "py-precio", name: "precioVenta", etiqueta: "Precio de venta (COP)", tipo: "number", valor: d.precioVenta, req: true, attrs: ' min="0" step="1" inputmode="numeric"' }) +
            campo({ id: "py-limite", name: "limiteAlerta", etiqueta: "Límite de alerta de desviación (%)", tipo: "number", valor: d.limiteAlerta === null ? "" : d.limiteAlerta, attrs: ' min="0" max="100" step="0.01" inputmode="decimal"', ayuda: "Opcional. Si lo dejas vacío se usa el límite general (" + fmtP(num(S.config.limiteDesviacion)) + ").", clase: "completo" }) +
            '</div><div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">' + (p ? "Guardar cambios" : "Crear proyecto") + "</button></div></form>";
        abrirModal({ titulo: p ? "Editar proyecto" : "Nuevo proyecto", html, ancho: true });
    }

    ACCIONES.nuevoProyecto = () => abrirFormProyecto();
    ACCIONES.editarProyecto = (el) => abrirFormProyecto(el.dataset.id);

    FORMS.proyecto = (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        const nombreDup = (nombre) => S.proyectos.some((x) => x.id !== id && norm(x.nombre) === norm(nombre));
        const ok = validar(form, {
            "py-nombre": (x) => (x.length < 3 ? "Escribe el nombre del proyecto (mínimo 3 caracteres)." : nombreDup(x) ? "Ya existe un proyecto con ese nombre." : ""),
            "py-cliente": (x) => (x.length < 2 ? "Escribe el nombre del cliente." : ""),
            "py-estado": R.req("Selecciona el estado."),
            "py-inicio": R.req("Indica la fecha de inicio."),
            "py-fin": (x) => (x && x < v("inicio") ? "La fecha de fin no puede ser anterior a la de inicio." : ""),
            "py-presupuesto": R.numeroMin(0, "El presupuesto debe ser un valor igual o mayor que cero.", "Escribe el presupuesto inicial (puede ser 0)."),
            "py-precio": R.numeroPos("Escribe un precio de venta mayor que cero."),
            "py-limite": (x) => (x === "" || (Number(x) >= 0 && Number(x) <= 100) ? "" : "El límite debe estar entre 0 y 100.")
        });
        if (!ok) { return; }
        const datos = {
            nombre: v("nombre"), cliente: v("cliente"), descripcion: v("descripcion"), inicio: v("inicio"), fin: v("fin"), estado: v("estado"),
            presupuestoInicial: Math.round(Number(v("presupuestoInicial"))), precioVenta: Math.round(Number(v("precioVenta"))),
            limiteAlerta: v("limiteAlerta") === "" ? null : Number(v("limiteAlerta"))
        };
        if (id) {
            const p = S.proyectos.find((x) => x.id === id);
            const antes = Object.assign({}, p);
            Object.assign(p, datos);
            const n = auditarCambios("Proyecto", antes, p, CAMPOS_PROYECTO, p.codigo + " · " + p.nombre);
            aviso(n ? "Proyecto actualizado." : "No hubo cambios que guardar.");
        } else {
            S.contadores.proyecto += 1;
            const p = Object.assign({ id: uid("p"), codigo: "PRY-" + String(S.contadores.proyecto).padStart(3, "0"), creado: new Date().toISOString() }, datos);
            S.proyectos.push(p);
            auditarCrear("Proyecto", p, p.codigo + " · " + p.nombre, "Cliente: " + p.cliente + "; presupuesto " + fmtM(p.presupuestoInicial) + "; precio " + fmtM(p.precioVenta) + "; estado " + p.estado);
            aviso("Proyecto " + p.codigo + " creado.");
        }
        guardar();
        modalDe(form).cerrar();
        avisarLimitePlan();
        refrescar();
    };

    ACCIONES.eliminarProyecto = async (el) => {
        const p = S.proyectos.find((x) => x.id === el.dataset.id);
        if (!p) { return; }
        const nCostos = S.costos.filter((c) => c.proyectoId === p.id).length;
        const nPpto = S.presupuestos.filter((x) => x.proyectoId === p.id).length;
        const nAsig = suma(S.bolsas, (b) => b.asignaciones.filter((a) => a.proyectoId === p.id).length);
        const ok = await confirmar({
            titulo: "Eliminar proyecto", peligro: true, ok: "Eliminar definitivamente",
            mensaje: "<p>Vas a eliminar <strong>" + esc(p.codigo + " · " + p.nombre) + "</strong> junto con sus datos asociados:</p><ul style=\"margin:8px 0 8px 20px\"><li>" + nCostos + " registro(s) de costo</li><li>" + nPpto + " línea(s) de presupuesto</li><li>" + nAsig + " asignación(es) de costos indirectos</li></ul><p>La eliminación queda registrada en la auditoría. Si solo quieres cerrarlo, cambia su estado a «Finalizado».</p>"
        });
        if (!ok) { return; }
        S.costos.filter((c) => c.proyectoId === p.id).forEach((c) => auditar("Costo", c.id, p.codigo + " · " + c.descripcion, "Eliminar", "En cascada por eliminación del proyecto", fmtM(c.valorTotal), "—"));
        S.costos = S.costos.filter((c) => c.proyectoId !== p.id);
        S.presupuestos = S.presupuestos.filter((x) => x.proyectoId !== p.id);
        S.bolsas.forEach((b) => {
            const antes = b.asignaciones.length;
            b.asignaciones = b.asignaciones.filter((a) => a.proyectoId !== p.id);
            if (b.asignaciones.length !== antes) { auditar("Regla indirecta", b.id, b.nombre, "Modificar", "Asignaciones", "Incluía " + p.codigo, "Asignación retirada al eliminar el proyecto"); }
        });
        S.proyectos = S.proyectos.filter((x) => x.id !== p.id);
        auditarEliminar("Proyecto", p, p.codigo + " · " + p.nombre, "Cliente: " + p.cliente + "; presupuesto " + fmtM(p.presupuestoInicial) + "; precio " + fmtM(p.precioVenta));
        persistirYRefrescar();
        aviso("Proyecto eliminado.");
    };

    /* ---------------------------------------------------------------- CONTROL: PRESUPUESTO VS REAL Y RENTABILIDAD */
    function filasCategoriasProyecto(r) {
        const filas = r.porCategoria.map((f) => [f.categoria.grupo, f.categoria.nombre, f.ppto, f.real, f.desv, f.pct === null ? null : Math.round(f.pct * 100) / 100]);
        filas.push(["", "TOTAL", r.presupuesto, r.real, r.desv, r.desvPct === null ? null : Math.round(r.desvPct * 100) / 100]);
        return filas;
    }

    VISTAS.control = {
        titulo: "Presupuesto y rentabilidad",
        perm: "ver.finanzas",
        html(param) {
            if (!S.proyectos.length) {
                return cabecera("Presupuesto y rentabilidad", "") + '<div class="card"><p>Aún no hay proyectos. Crea uno en <a href="#/proyectos">Proyectos</a>.</p></div>';
            }
            const p = S.proyectos.find((x) => x.id === param) || S.proyectos[0];
            const r = Motor.resumen(S, p);
            const margenClase = r.margen === null ? "" : r.margen < 0 ? "malo" : r.margen < num(S.config.margenMinimo) ? "medio" : "bueno";
            const ind = Motor.indirectosProyecto(S, p.id);
            const costosP = S.costos.filter((c) => c.proyectoId === p.id).sort((a, b) => (a.fecha < b.fecha ? 1 : -1));
            const lineasPpto = S.presupuestos.filter((x) => x.proyectoId === p.id).length;

            const filas = r.porCategoria.map((f) =>
                "<tr><td>" + esc(f.categoria.nombre) + '<br><small class="ayuda">' + esc(f.categoria.grupo) + '</small></td><td class="num">' + fmtM(f.ppto) + '</td><td class="num">' + fmtM(f.real) +
                '</td><td class="num ' + claseDesv(f.desv) + '">' + fmtMSigno(f.desv) + '</td><td class="num ' + (f.pct !== null && f.pct > r.limite ? "pos" : claseDesv(f.desv)) + '">' + fmtP(f.pct, true) + "</td><td>" + barraEjecucion(f.real, f.ppto) + "</td></tr>").join("");

            const formulas =
                "Costo total presupuestado = " + (lineasPpto ? "suma del presupuesto por categoría" : "presupuesto inicial del proyecto") + " = " + fmtM(r.presupuesto) + "<br>" +
                "Costo total real = costos directos + indirectos asignados = " + fmtM(r.directo) + " + " + fmtM(r.indirecto) + " = " + fmtM(r.real) + "<br>" +
                "Desviación = costo real − costo presupuestado = " + fmtM(r.real) + " − " + fmtM(r.presupuesto) + " = " + fmtMSigno(r.desv) + "<br>" +
                "Desviación % = (desviación ÷ costo presupuestado) × 100 = (" + fmtN(r.desv, 0) + " ÷ " + fmtN(r.presupuesto, 0) + ") × 100 = " + fmtP(r.desvPct, true) + "<br>" +
                "Utilidad = precio de venta − costo real = " + fmtM(r.precio) + " − " + fmtM(r.real) + " = " + fmtM(r.utilidad) + "<br>" +
                "Margen sobre ventas = (utilidad ÷ precio de venta) × 100 = (" + fmtN(r.utilidad, 0) + " ÷ " + fmtN(r.precio, 0) + ") × 100 = " + fmtP(r.margen);

            const htmlInd = ind.items.length
                ? '<div class="tabla-wrap"><table><thead><tr><th>Bolsa</th><th>Periodo</th><th>Base documentada</th><th class="num">Base del proyecto</th><th class="num">%</th><th>Cálculo</th><th class="num">Valor asignado</th></tr></thead><tbody>' +
                ind.items.map((i) => "<tr><td>" + esc(i.bolsa.nombre) + "</td><td>" + esc(periodoTexto(i.bolsa.periodo)) + "</td><td>" + esc(i.bolsa.baseNombre) + '</td><td class="num">' + fmtN(i.fila.cantidad) + " de " + fmtN(i.base) + " " + esc(i.bolsa.baseUnidad) + '</td><td class="num">' + fmtP(i.fila.pct) + '</td><td class="formula-txt">' + esc(i.fila.formula) + '</td><td class="num">' + fmtM(i.fila.valor) + "</td></tr>").join("") + "</tbody></table></div>"
                : '<div class="card"><p>Este proyecto no tiene costos indirectos asignados. Configúralos en <a href="#/indirectos">Costos indirectos</a>.</p></div>';

            const htmlCostos = costosP.length
                ? '<div class="tabla-wrap"><table><thead><tr><th>Fecha</th><th>Descripción</th><th>Centro</th><th>Categoría</th><th class="num">Total</th></tr></thead><tbody>' +
                costosP.slice(0, 12).map((c) => '<tr class="' + (c.estado === "excluido" ? "excluido" : "") + '"><td>' + esc(fmtFecha(c.fecha)) + "</td><td>" + esc(c.descripcion) + "</td><td>" + esc(centroNombre(c.centroId)) + "</td><td>" + esc(categoriaNombre(c.categoriaId)) + '</td><td class="num">' + fmtM(c.valorTotal) + "</td></tr>").join("") +
                "</tbody></table></div>" + (costosP.length > 12 ? '<p class="ayuda" style="margin-top:6px">Se muestran los 12 más recientes de ' + costosP.length + ". Verlos todos en el registro de costos.</p>" : "")
                : '<div class="card"><p>Todavía no hay costos reales registrados para este proyecto.</p></div>';

            return bloqueImpresion("Presupuesto vs. costo real y rentabilidad · " + p.codigo + " " + p.nombre) +
                cabecera("Presupuesto y rentabilidad", "Compara el presupuesto con el costo real y calcula la utilidad del proyecto.",
                    (can("proyectos.escribir") ? '<button type="button" class="btn btn-borde-oscuro" data-accion="editarProyecto" data-id="' + esc(p.id) + '">Editar proyecto</button>' : "") +
                    (can("presupuesto.escribir") ? '<button type="button" class="btn btn-primario" data-accion="editarPresupuesto" data-id="' + esc(p.id) + '">Editar presupuesto</button>' : "") +
                    '<button type="button" class="btn btn-borde-oscuro" data-accion="csvControl" data-id="' + esc(p.id) + '">Exportar CSV</button>' +
                    '<button type="button" class="btn btn-borde-oscuro" data-accion="imprimir">Imprimir / PDF</button>') +
                '<div class="toolbar no-imprimir"><div class="campo ancho"><label for="ctProyecto">Proyecto</label><select id="ctProyecto" data-cambio="controlProyecto">' +
                opcionesProyectos().map((o) => '<option value="' + esc(o[0]) + '"' + (o[0] === p.id ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div></div>" +
                '<p style="margin-bottom:16px"><strong>' + esc(p.nombre) + "</strong> · " + badgeEstado(p.estado) + " · Cliente: " + esc(p.cliente) + " · " + esc(fmtFecha(p.inicio)) + " → " + esc(fmtFecha(p.fin)) + " · Límite de alerta: " + fmtP(r.limite) + "</p>" +

                '<div class="kpis">' +
                kpi("Precio de venta", fmtM(r.precio)) +
                kpi("Costo total presupuestado", fmtM(r.presupuesto), lineasPpto ? "Detallado por categoría" : "Presupuesto inicial") +
                kpi("Costo total real", fmtM(r.real), "Directo " + fmtM(r.directo) + " + indirecto " + fmtM(r.indirecto)) +
                kpi("Desviación absoluta", fmtMSigno(r.desv), "Costo real − presupuestado", r.desv > 0 ? "malo" : "bueno") +
                kpi("Desviación porcentual", fmtP(r.desvPct, true), "Límite: " + fmtP(r.limite), r.desvPct !== null && r.desvPct > r.limite ? "malo" : "bueno") +
                kpi("Utilidad presupuestada", fmtM(r.utilPpto), "Margen " + fmtP(r.margenPpto)) +
                kpi("Utilidad real", fmtM(r.utilidad), "Precio de venta − costo real", r.utilidad < 0 ? "malo" : "") +
                kpi("Margen sobre ventas", fmtP(r.margen), "Mínimo configurado: " + fmtP(num(S.config.margenMinimo)), margenClase) +
                "</div>" +
                (p.estado === "En ejecución" ? '<p class="ayuda" style="margin:-8px 0 16px">Proyecto en ejecución: la utilidad y el margen son parciales mientras falten costos por registrar.</p>' : "") +

                '<h2 class="sub">Alertas</h2>' + htmlAlertas(r.alertas, false) +

                '<h2 class="sub">Presupuesto frente a costo real por categoría</h2>' +
                '<div class="tabla-wrap"><table><thead><tr><th>Categoría</th><th class="num">Presupuesto</th><th class="num">Real</th><th class="num">Desviación</th><th class="num">%</th><th>Ejecución</th></tr></thead><tbody>' +
                (filas || '<tr><td colspan="6" class="vacio">Sin presupuesto ni costos todavía.</td></tr>') +
                '<tr class="total"><td>Total</td><td class="num">' + fmtM(r.presupuesto) + '</td><td class="num">' + fmtM(r.real) + '</td><td class="num ' + claseDesv(r.desv) + '">' + fmtMSigno(r.desv) + '</td><td class="num">' + fmtP(r.desvPct, true) + "</td><td></td></tr></tbody></table></div>" +

                '<h2 class="sub">Cómo se calculó</h2><div class="formulas">' + formulas + "</div>" +
                '<h2 class="sub">Costos indirectos asignados</h2>' + htmlInd +
                '<h2 class="sub">Costos directos registrados</h2>' + htmlCostos +
                '<p class="no-imprimir" style="margin-top:8px"><a href="#/costos" data-accion="verCostosProyecto" data-id="' + esc(p.id) + '">Ver todos en el registro de costos</a></p>';
        }
    };

    CAMBIOS.controlProyecto = (el) => navegar("control", el.value);

    ACCIONES.verCostosProyecto = (el) => { ui.costos.proyecto = el.dataset.id; };

    ACCIONES.imprimir = () => window.print();

    ACCIONES.csvControl = (el) => {
        const p = S.proyectos.find((x) => x.id === el.dataset.id);
        if (!p) { return; }
        const r = Motor.resumen(S, p);
        const filas = filasCategoriasProyecto(r);
        filas.push([], ["", "Precio de venta", r.precio], ["", "Utilidad presupuestada", r.utilPpto], ["", "Utilidad real", r.utilidad], ["", "Margen real (%)", r.margen === null ? null : Math.round(r.margen * 100) / 100]);
        exportarCSV("Presupuesto vs. real de " + p.codigo, ["Grupo", "Categoría", "Presupuesto (COP)", "Costo real (COP)", "Desviación (COP)", "Desviación (%)"], filas, "control_" + p.codigo);
    };

    function abrirFormPresupuesto(pid) {
        const p = S.proyectos.find((x) => x.id === pid);
        if (!p) { return; }
        const lineas = S.presupuestos.filter((x) => x.proyectoId === pid);
        const cats = S.categorias.filter((c) => c.activa || lineas.some((l) => l.categoriaId === c.id));
        const filas = cats.map((c) => {
            const l = lineas.find((x) => x.categoriaId === c.id);
            return "<tr><td><label for=\"pp-" + esc(c.id) + '">' + esc(c.nombre) + '</label><br><small class="ayuda">' + esc(c.grupo) + '</small></td><td><input type="number" id="pp-' + esc(c.id) + '" name="' + esc(c.id) + '" min="0" step="1" inputmode="numeric" value="' + (l ? l.valor : "") + '" data-filtro="sumaPresupuesto"></td></tr>';
        }).join("");
        const html = '<form data-form="presupuesto" data-id="' + esc(pid) + '" novalidate><p style="margin-bottom:10px">Define cuánto se espera gastar en cada categoría de <strong>' + esc(p.nombre) + '</strong>. Deja vacío o en 0 lo que no aplique.</p>' +
            '<div class="tabla-wrap"><table><thead><tr><th>Categoría</th><th>Valor presupuestado (COP)</th></tr></thead><tbody>' + filas + "</tbody></table></div>" +
            '<p class="total-vivo" id="ppTotal" style="margin-top:12px" aria-live="polite"></p><p class="error" id="er-presupuesto" role="alert"></p>' +
            '<p class="ayuda">Presupuesto inicial registrado en el proyecto: ' + fmtM(p.presupuestoInicial) + ". Si defines detalle por categoría, el costo presupuestado usa la suma del detalle.</p>" +
            '<div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">Guardar presupuesto</button></div></form>';
        const m = abrirModal({ titulo: "Presupuesto por categoría · " + p.codigo, html, ancho: true });
        actualizarSumaPresupuesto(m.el);
    }

    function actualizarSumaPresupuesto(raiz) {
        const t = $("#ppTotal", raiz);
        if (!t) { return; }
        const total = suma($$('input[data-filtro="sumaPresupuesto"]', raiz), (i) => num(i.value));
        t.textContent = "Costo total presupuestado: " + fmtM(total);
    }

    FILTROS.sumaPresupuesto = (el) => actualizarSumaPresupuesto(el.closest("form"));
    ACCIONES.editarPresupuesto = (el) => abrirFormPresupuesto(el.dataset.id);

    FORMS.presupuesto = (form) => {
        const p = S.proyectos.find((x) => x.id === form.dataset.id);
        if (!p) { return; }
        const entradas = $$('input[data-filtro="sumaPresupuesto"]', form);
        const invalida = entradas.find((i) => i.value !== "" && !(Number(i.value) >= 0));
        if (invalida) {
            $("#er-presupuesto", form).textContent = "Todos los valores deben ser números iguales o mayores que cero.";
            invalida.focus();
            return;
        }
        let cambios = 0;
        entradas.forEach((i) => {
            const nuevo = i.value === "" ? 0 : Math.round(Number(i.value));
            const linea = S.presupuestos.find((x) => x.proyectoId === p.id && x.categoriaId === i.name);
            const anterior = linea ? num(linea.valor) : 0;
            if (nuevo === anterior) { return; }
            const etiqueta = p.codigo + " · " + categoriaNombre(i.name);
            if (linea && nuevo === 0) {
                S.presupuestos = S.presupuestos.filter((x) => x.id !== linea.id);
                auditar("Presupuesto", linea.id, etiqueta, "Eliminar", "Valor presupuestado", fmtM(anterior), "—");
            } else if (linea) {
                linea.valor = nuevo;
                auditar("Presupuesto", linea.id, etiqueta, "Modificar", "Valor presupuestado", fmtM(anterior), fmtM(nuevo));
            } else {
                const nueva = { id: uid("pb"), proyectoId: p.id, categoriaId: i.name, valor: nuevo };
                S.presupuestos.push(nueva);
                auditar("Presupuesto", nueva.id, etiqueta, "Crear", "Valor presupuestado", "—", fmtM(nuevo));
            }
            cambios += 1;
        });
        guardar();
        modalDe(form).cerrar();
        aviso(cambios ? "Presupuesto actualizado (" + cambios + " cambio(s))." : "No hubo cambios en el presupuesto.");
        refrescar();
    };

    /* ---------------------------------------------------------------- REGISTRO DE COSTOS */
    /* IVA de una compra (arts. 468, 488 y 490 ET): si el IVA es descontable no es costo; si no lo es, se suma al costo del proyecto.
       Cada valor se redondea al peso en su propia línea. */
    function calcularCosto(cantidad, unitario, ivaPct, descontable) {
        const base = Math.round(Math.round(num(cantidad) * num(unitario) * 1e6) / 1e6);
        const iva = Math.round(Math.round(base * num(ivaPct) / 100 * 1e6) / 1e6);
        return { base, iva, factura: base + iva, total: base + (descontable ? 0 : iva) };
    }
    function textoTotalCosto(cantidad, unitario, ivaPct) {
        const c = calcularCosto(cantidad, unitario, ivaPct, S.config.ivaDescontable !== false);
        if (!num(ivaPct)) { return "Valor total: " + fmtM(c.total); }
        return "Base " + fmtM(c.base) + " + IVA " + fmtM(c.iva) + " = factura " + fmtM(c.factura) + ". Costo para el proyecto: " + fmtM(c.total) + (S.config.ivaDescontable !== false ? " (el IVA es descontable)." : " (el IVA no es descontable: se suma al costo).");
    }

    const CAMPOS_COSTO = {
        ivaPct: ["IVA (%)"], ivaValor: ["IVA", fmtM], valorBase: ["Valor sin IVA", fmtM],
        fecha: ["Fecha", fmtFecha], proyectoId: ["Proyecto", (v) => proyectoNombre(v)], centroId: ["Centro de costo", (v) => centroNombre(v)],
        categoriaId: ["Categoría", (v) => categoriaNombre(v)], descripcion: ["Descripción"], cantidad: ["Cantidad", (v) => fmtN(v)],
        valorUnitario: ["Valor unitario", fmtM], valorTotal: ["Valor total", fmtM], proveedor: ["Proveedor"], soporte: ["Soporte / referencia"],
        estado: ["Estado"], motivo: ["Motivo"]
    };

    function puedeEditarCosto(c) {
        if (can("costos.editar")) { return true; }
        const u = usuarioActual();
        return !!u && u.rol === "operador" && c.creadoPor === u.id && c.estado !== "excluido";
    }

    function costosFiltrados() {
        const f = ui.costos;
        const q = norm(f.q);
        return S.costos.filter((c) =>
            (f.estado === "todos" || (f.estado === "excluido" ? c.estado === "excluido" : c.estado !== "excluido")) &&
            (!f.proyecto || c.proyectoId === f.proyecto) && (!f.centro || c.centroId === f.centro) && (!f.categoria || c.categoriaId === f.categoria) &&
            (!f.desde || c.fecha >= f.desde) && (!f.hasta || c.fecha <= f.hasta) &&
            (!q || norm(c.descripcion + " " + c.proveedor + " " + c.soporte).indexOf(q) !== -1))
            .sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : 0));
    }

    function clavesDuplicadas() {
        const claves = new Set();
        Motor.gruposDuplicados(S).forEach((g) => g.forEach((c) => claves.add(c.id)));
        return claves;
    }

    function htmlListaCostos() {
        const lista = costosFiltrados();
        const dup = clavesDuplicadas();
        const total = suma(lista.filter((c) => c.estado !== "excluido"), (c) => num(c.valorTotal));
        if (!lista.length) { return '<div class="tabla-wrap"><p class="vacio">No hay costos con esos filtros.</p></div>'; }
        const filas = lista.map((c) => {
            const acciones = [];
            if (puedeEditarCosto(c)) { acciones.push('<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarCosto" data-id="' + esc(c.id) + '">Editar</button>'); }
            if (can("costos.excluir")) {
                acciones.push('<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="alternarExclusion" data-id="' + esc(c.id) + '">' + (c.estado === "excluido" ? "Reincluir" : "Excluir") + "</button>");
            }
            if (can("costos.eliminar")) { acciones.push('<button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarCosto" data-id="' + esc(c.id) + '">Eliminar</button>'); }
            return '<tr class="' + (c.estado === "excluido" ? "excluido" : "") + '"><td>' + esc(fmtFecha(c.fecha)) + "</td><td>" + esc(proyectoNombre(c.proyectoId)) + "</td><td>" + esc(centroNombre(c.centroId)) + "</td><td>" + esc(categoriaNombre(c.categoriaId)) +
                "</td><td>" + esc(c.descripcion) + (dup.has(c.id) ? ' <span class="badge rojo sin-tachar" title="Hay otro registro con la misma fecha, descripción, valor y proveedor">Posible duplicado</span>' : "") +
                (c.estado === "excluido" ? '<br><small class="ayuda sin-tachar">Excluido del cálculo' + (c.motivo ? ": " + esc(c.motivo) : "") + "</small>" : "") +
                '</td><td class="num">' + fmtN(c.cantidad) + '</td><td class="num">' + fmtM(c.valorUnitario) + '</td><td class="num"><strong>' + fmtM(c.valorTotal) + "</strong>" + (num(c.ivaValor) ? '<br><small class="ayuda sin-tachar">IVA ' + fmtM(c.ivaValor) + (S.config.ivaDescontable !== false ? " descontable" : " al costo") + "</small>" : "") + "</td><td>" + esc(c.proveedor || "—") + "</td><td>" + esc(c.soporte || "—") + '</td><td class="acc sin-tachar">' + acciones.join("") + "</td></tr>";
        }).join("");
        return '<div class="tabla-wrap"><table><thead><tr><th>Fecha</th><th>Proyecto</th><th>Centro</th><th>Categoría</th><th>Descripción</th><th class="num">Cant.</th><th class="num">V. unitario</th><th class="num">Total</th><th>Proveedor</th><th>Soporte</th><th class="acc">Acciones</th></tr></thead><tbody>' + filas +
            '<tr class="total"><td colspan="7">Total de ' + lista.filter((c) => c.estado !== "excluido").length + " registro(s) que suman al costo</td><td class=\"num\">" + fmtM(total) + '</td><td colspan="3"></td></tr></tbody></table></div>';
    }

    VISTAS.costos = {
        titulo: "Registro de costos",
        html() {
            const nDup = Motor.gruposDuplicados(S).length;
            const f = ui.costos;
            return cabecera("Registro de costos", "Registra los costos reales de cada proyecto con su centro de costo, categoría, proveedor y soporte. Los costos indirectos se cargan desde la sección de distribución.",
                (nDup && can("costos.excluir") ? '<button type="button" class="btn btn-borde-oscuro" data-accion="revisarDuplicados">Revisar duplicados (' + nDup + ")</button>" : "") +
                '<button type="button" class="btn btn-borde-oscuro" data-accion="csvCostos">Exportar CSV</button>' +
                (can("costos.escribir") ? '<button type="button" class="btn btn-primario" data-accion="nuevoCosto">+ Registrar costo</button>' : "")) +
                '<div class="toolbar">' +
                '<div class="campo ancho"><label for="fcQ">Buscar</label><input type="search" id="fcQ" data-filtro="costosQ" placeholder="Descripción, proveedor o soporte" value="' + esc(f.q) + '"></div>' +
                '<div class="campo"><label for="fcProyecto">Proyecto</label><select id="fcProyecto" data-cambio="costosFiltro" data-campo="proyecto">' + opcionesProyectos("Todos").map((o) => '<option value="' + esc(o[0]) + '"' + (f.proyecto === o[0] ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div>" +
                '<div class="campo"><label for="fcCentro">Centro de costo</label><select id="fcCentro" data-cambio="costosFiltro" data-campo="centro">' + opcionesCentros("Todos").map((o) => '<option value="' + esc(o[0]) + '"' + (f.centro === o[0] ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div>" +
                '<div class="campo"><label for="fcCategoria">Categoría</label><select id="fcCategoria" data-cambio="costosFiltro" data-campo="categoria">' + opcionesCategorias("Todas").map((o) => '<option value="' + esc(o[0]) + '"' + (f.categoria === o[0] ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div>" +
                '<div class="campo"><label for="fcEstado">Mostrar</label><select id="fcEstado" data-cambio="costosFiltro" data-campo="estado">' + [["activo", "Que suman al costo"], ["excluido", "Excluidos"], ["todos", "Todos"]].map((o) => '<option value="' + o[0] + '"' + (f.estado === o[0] ? " selected" : "") + ">" + o[1] + "</option>").join("") + "</select></div>" +
                '<div class="campo"><label for="fcDesde">Desde</label><input type="date" id="fcDesde" data-cambio="costosFiltro" data-campo="desde" value="' + esc(f.desde) + '"></div>' +
                '<div class="campo"><label for="fcHasta">Hasta</label><input type="date" id="fcHasta" data-cambio="costosFiltro" data-campo="hasta" value="' + esc(f.hasta) + '"></div>' +
                '</div><div id="listaCostos">' + htmlListaCostos() + "</div>";
        }
    };

    FILTROS.costosQ = (el) => { ui.costos.q = el.value; $("#listaCostos").innerHTML = htmlListaCostos(); };
    CAMBIOS.costosFiltro = (el) => { ui.costos[el.dataset.campo] = el.value; $("#listaCostos").innerHTML = htmlListaCostos(); };

    ACCIONES.csvCostos = () => {
        const lista = costosFiltrados();
        exportarCSV("Registro de costos", ["Fecha", "Proyecto", "Centro de costo", "Categoría", "Descripción", "Cantidad", "Valor unitario (COP)", "IVA (%)", "IVA (COP)", "Costo para el proyecto (COP)", "Proveedor", "Soporte", "Estado"],
            lista.map((c) => [c.fecha, proyectoNombre(c.proyectoId), centroNombre(c.centroId), categoriaNombre(c.categoriaId), c.descripcion, num(c.cantidad), num(c.valorUnitario), num(c.ivaPct), num(c.ivaValor), num(c.valorTotal), c.proveedor, c.soporte, c.estado === "excluido" ? "Excluido" : "Activo"]), "costos");
    };

    function abrirFormCosto(id) {
        const c = id ? S.costos.find((x) => x.id === id) : null;
        const abiertos = opcionesProyectos("Selecciona un proyecto", true);
        const pidActual = c ? c.proyectoId : (ui.costos.proyecto && S.proyectos.find((p) => p.id === ui.costos.proyecto && p.estado !== "Finalizado") ? ui.costos.proyecto : "");
        const d = c || { fecha: hoy(), proyectoId: pidActual, centroId: "", categoriaId: "", descripcion: "", cantidad: 1, valorUnitario: "", ivaPct: 0, proveedor: "", soporte: "" };
        // Si el proyecto del registro está finalizado, se mantiene como opción para poder editarlo
        if (c && !abiertos.some((o) => o[0] === c.proyectoId)) { abiertos.push([c.proyectoId, proyectoNombre(c.proyectoId) + " (finalizado)"]); }
        const html = '<form data-form="costo" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
            campo({ id: "co-fecha", name: "fecha", etiqueta: "Fecha", tipo: "date", valor: d.fecha, req: true }) +
            campo({ id: "co-proyecto", name: "proyectoId", etiqueta: "Proyecto", tipo: "select", valor: d.proyectoId, req: true, opciones: abiertos, ayuda: "Solo aparecen proyectos que no están finalizados." }) +
            campo({ id: "co-centro", name: "centroId", etiqueta: "Centro de costo", tipo: "select", valor: d.centroId, req: true, opciones: opcionesCentros("Selecciona un centro", true, d.centroId) }) +
            campo({ id: "co-categoria", name: "categoriaId", etiqueta: "Categoría", tipo: "select", valor: d.categoriaId, req: true, opciones: opcionesCategorias("Selecciona una categoría", "directo", d.categoriaId), ayuda: "Los costos indirectos no se registran aquí: se reparten desde «Costos indirectos»." }) +
            campo({ id: "co-descripcion", name: "descripcion", etiqueta: "Descripción", valor: d.descripcion, req: true, clase: "completo", attrs: ' maxlength="160"', ph: "Ej.: Paneles solares de 550 W" }) +
            campo({ id: "co-cantidad", name: "cantidad", etiqueta: "Cantidad", tipo: "number", valor: d.cantidad, req: true, attrs: ' min="0" step="any" inputmode="decimal" data-filtro="totalCosto"' }) +
            campo({ id: "co-unitario", name: "valorUnitario", etiqueta: "Valor unitario (COP)", tipo: "number", valor: d.valorUnitario, req: true, attrs: ' min="0" step="any" inputmode="decimal" data-filtro="totalCosto"' }) +
            campo({ id: "co-iva", name: "ivaPct", etiqueta: "IVA de la factura", tipo: "select", valor: String(num(d.ivaPct)), opciones: [["0", "0 % (excluido, exento o sin IVA)"], ["5", "5 %"], ["19", "19 % (tarifa general)"]], attrs: ' data-filtro="totalCosto"', ayuda: "Escribe el valor unitario SIN IVA. Si el IVA es descontable en tu declaración, no es costo del proyecto (art. 488 ET)." }) +
            '<div class="campo completo"><span class="total-vivo" id="coTotal" aria-live="polite">' + textoTotalCosto(d.cantidad, d.valorUnitario, d.ivaPct) + "</span></div>" +
            campo({ id: "co-proveedor", name: "proveedor", etiqueta: "Proveedor", valor: d.proveedor, attrs: ' maxlength="100"' }) +
            campo({ id: "co-soporte", name: "soporte", etiqueta: "Soporte / referencia", valor: d.soporte, attrs: ' maxlength="60"', ayuda: "Número de factura, recibo o planilla." }) +
            '</div><div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">' + (c ? "Guardar cambios" : "Registrar costo") + "</button></div></form>";
        abrirModal({ titulo: c ? "Editar costo" : "Registrar costo", html, ancho: true });
    }

    FILTROS.totalCosto = (el) => {
        const f = el.closest("form");
        const t = $("#coTotal", f);
        if (t) { t.textContent = textoTotalCosto($("#co-cantidad", f).value, $("#co-unitario", f).value, $("#co-iva", f).value); }
    };

    ACCIONES.nuevoCosto = () => abrirFormCosto();
    ACCIONES.editarCosto = (el) => abrirFormCosto(el.dataset.id);

    /* Diálogo de confirmación cuando se detecta un posible duplicado */
    function dialogoDuplicado(dup, nuevo) {
        const otro = dup.dura || dup.probable;
        const bloqueado = !!dup.dura || !can("costos.excluir");
        return new Promise((resolver) => {
            let listo = false;
            const detalle = "<p>Ya existe este registro:</p><div class=\"card\" style=\"margin:10px 0\"><strong>" + esc(otro.descripcion) + "</strong><br>" + esc(fmtFecha(otro.fecha)) + " · " + fmtM(otro.valorTotal) + " · " + esc(otro.proveedor || "sin proveedor") +
                "<br>Proyecto: " + esc(proyectoNombre(otro.proyectoId)) + " · Centro: " + esc(centroNombre(otro.centroId)) + " · Soporte: " + esc(otro.soporte || "—") + "</div>";
            const intro = dup.dura
                ? "<p><strong>Este comprobante ya está registrado</strong> (mismo soporte, proveedor, descripción y valor). Para que el costo no se sume dos veces, el registro está bloqueado.</p>"
                : "<p><strong>Posible duplicado:</strong> coincide la fecha, la descripción, el valor y el proveedor, aunque cambie el centro de costo o el proyecto.</p>";
            const forzar = bloqueado ? (dup.dura ? "" : '<p class="ayuda">Un contador o administrador puede aprobar el registro si de verdad es un gasto distinto.</p>')
                : '<div class="campo"><label for="dupMotivo">Si es un gasto distinto, explica por qué (obligatorio)</label><textarea id="dupMotivo" maxlength="200"></textarea><small class="error" id="er-dupMotivo" role="alert"></small></div>';
            const m = abrirModal({
                titulo: "Revisión de duplicados",
                html: intro + detalle + forzar + '<div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-r="no">No registrar</button>' +
                    (bloqueado ? "" : '<button type="button" class="btn btn-solar" data-r="si">Registrar de todos modos</button>') + "</div>",
                alCerrar: () => { if (!listo) { listo = true; resolver(null); } }
            });
            m.el.addEventListener("click", (e) => {
                const b = e.target.closest("[data-r]");
                if (!b) { return; }
                if (b.dataset.r === "si") {
                    const area = $("#dupMotivo", m.el);
                    if (area.value.trim().length < 10) {
                        mostrarError(m.el, "dupMotivo", "Escribe una justificación de al menos 10 caracteres.");
                        area.focus();
                        return;
                    }
                    listo = true;
                    const motivo = area.value.trim();
                    m.cerrar();
                    resolver({ motivo });
                } else {
                    listo = true;
                    m.cerrar();
                    resolver(null);
                }
            });
        });
    }

    FORMS.costo = async (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        const ok = validar(form, {
            "co-fecha": R.req("Indica la fecha del costo."),
            "co-proyecto": R.req("Selecciona el proyecto."),
            "co-centro": R.req("Selecciona el centro de costo."),
            "co-categoria": R.req("Selecciona la categoría."),
            "co-descripcion": (x) => (x.length < 3 ? "Describe el costo (mínimo 3 caracteres)." : ""),
            "co-cantidad": R.numeroPos("La cantidad debe ser mayor que cero."),
            "co-unitario": R.numeroMin(0, "El valor unitario no puede ser negativo.", "Escribe el valor unitario.")
        });
        if (!ok) { return; }
        const registro = {
            fecha: v("fecha"), proyectoId: v("proyectoId"), centroId: v("centroId"), categoriaId: v("categoriaId"), descripcion: v("descripcion"),
            cantidad: Number(v("cantidad")), valorUnitario: Number(v("valorUnitario")), ivaPct: Number(v("ivaPct") || 0), proveedor: v("proveedor"), soporte: v("soporte")
        };
        const cc = calcularCosto(registro.cantidad, registro.valorUnitario, registro.ivaPct, S.config.ivaDescontable !== false);
        registro.valorBase = cc.base;
        registro.ivaValor = cc.iva;
        registro.valorTotal = cc.total;

        const dup = Motor.buscarDuplicado(S, registro, id);
        let motivoForzado = null;
        if (dup.dura || dup.probable) {
            const r = await dialogoDuplicado(dup, registro);
            if (!r) {
                aviso("Registro cancelado para evitar un duplicado.", "aviso");
                return;
            }
            motivoForzado = r.motivo;
        }

        if (id) {
            const c = S.costos.find((x) => x.id === id);
            const antes = Object.assign({}, c);
            Object.assign(c, registro);
            const etiqueta = proyectoNombre(c.proyectoId) + " · " + c.descripcion;
            auditarCambios("Costo", antes, c, CAMPOS_COSTO, etiqueta);
            if (motivoForzado) { auditar("Costo", c.id, etiqueta, "Modificar", "Duplicado confirmado", "—", motivoForzado); }
            aviso("Costo actualizado.");
        } else {
            const u = usuarioActual();
            const c = Object.assign({ id: uid("c"), estado: "activo", creadoPor: u.id, creado: new Date().toISOString() }, registro);
            S.costos.push(c);
            const etiqueta = proyectoNombre(c.proyectoId) + " · " + c.descripcion;
            auditarCrear("Costo", c, etiqueta, fmtM(c.valorTotal) + " (" + categoriaNombre(c.categoriaId) + ", " + centroNombre(c.centroId) + ")");
            if (motivoForzado) { auditar("Costo", c.id, etiqueta, "Crear", "Duplicado confirmado", "—", motivoForzado); }
            aviso("Costo registrado: " + fmtM(c.valorTotal) + ".");
        }
        guardar();
        modalDe(form).cerrar();
        refrescar();
    };

    ACCIONES.eliminarCosto = async (el) => {
        const c = S.costos.find((x) => x.id === el.dataset.id);
        if (!c) { return; }
        const ok = await confirmar({ titulo: "Eliminar costo", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar «<strong>" + esc(c.descripcion) + "</strong>» por " + fmtM(c.valorTotal) + "? Quedará registrado en la auditoría.</p><p class=\"ayuda\">Si es un duplicado, también puedes <em>excluirlo</em> y conservar el rastro.</p>" });
        if (!ok) { return; }
        S.costos = S.costos.filter((x) => x.id !== c.id);
        auditarEliminar("Costo", c, proyectoNombre(c.proyectoId) + " · " + c.descripcion, fmtM(c.valorTotal) + " · " + categoriaNombre(c.categoriaId));
        persistirYRefrescar();
        aviso("Costo eliminado.");
    };

    ACCIONES.alternarExclusion = async (el) => {
        const c = S.costos.find((x) => x.id === el.dataset.id);
        if (!c) { return; }
        const etiqueta = proyectoNombre(c.proyectoId) + " · " + c.descripcion;
        if (c.estado === "excluido") {
            c.estado = "activo";
            delete c.motivo;
            auditar("Costo", c.id, etiqueta, "Modificar", "Estado", "Excluido", "Activo");
            persistirYRefrescar();
            aviso("El costo vuelve a sumar al total.");
            return;
        }
        const m = abrirModal({
            titulo: "Excluir del cálculo",
            html: '<form data-form="exclusion" data-id="' + esc(c.id) + '" novalidate><p>«' + esc(c.descripcion) + '» ya no sumará al costo del proyecto, pero se conserva para consulta.</p>' +
                campo({ id: "ex-motivo", name: "motivo", etiqueta: "Motivo", valor: "Duplicado de otro registro", req: true, attrs: ' maxlength="120"' }) +
                '<div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">Excluir</button></div></form>'
        });
        return m;
    };

    FORMS.exclusion = (form) => {
        if (!validar(form, { "ex-motivo": (x) => (x.length < 4 ? "Escribe el motivo (mínimo 4 caracteres)." : "") })) { return; }
        const c = S.costos.find((x) => x.id === form.dataset.id);
        c.estado = "excluido";
        c.motivo = valorCampo($("#ex-motivo", form));
        auditar("Costo", c.id, proyectoNombre(c.proyectoId) + " · " + c.descripcion, "Modificar", "Estado", "Activo", "Excluido (" + c.motivo + ")");
        guardar();
        modalDe(form).cerrar();
        refrescar();
        aviso("Costo excluido del cálculo.");
    };

    ACCIONES.revisarDuplicados = () => {
        const grupos = Motor.gruposDuplicados(S);
        const html = grupos.length
            ? "<p>Estos registros coinciden en fecha, descripción, valor y proveedor. Excluye el que sobre para que el costo no se sume dos veces.</p>" +
            grupos.map((g) => '<div class="tabla-wrap" style="margin-bottom:12px"><table><tbody>' + g.map((c) => "<tr><td>" + esc(fmtFecha(c.fecha)) + "</td><td>" + esc(c.descripcion) + "</td><td>" + esc(proyectoNombre(c.proyectoId)) + "<br><small class=\"ayuda\">" + esc(centroNombre(c.centroId)) + '</small></td><td class="num">' + fmtM(c.valorTotal) + '</td><td class="acc"><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="alternarExclusion" data-id="' + esc(c.id) + '" data-cerrar-modal>Excluir este</button></td></tr>').join("") + "</tbody></table></div>").join("")
            : '<p class="vacio">No se encontraron posibles duplicados.</p>';
        abrirModal({ titulo: "Posibles duplicados (" + grupos.length + ")", html, ancho: true, cerrarFondo: true });
    };

    /* ---------------------------------------------------------------- CENTROS DE COSTO Y CATEGORÍAS */
    VISTAS.centros = {
        titulo: "Centros y categorías",
        html() {
            const w = can("centros.escribir");
            const filasC = S.centros.map((c) => {
                const nCostos = S.costos.filter((x) => x.centroId === c.id).length;
                const nBolsas = S.bolsas.filter((x) => x.centroId === c.id).length;
                return "<tr><td>" + esc(c.codigo) + "</td><td><strong>" + esc(c.nombre) + "</strong></td><td>" + esc(c.tipo) + "</td><td>" + (c.activo ? '<span class="badge finalizado">Activo</span>' : '<span class="badge neutro">Inactivo</span>') +
                    '</td><td class="num">' + nCostos + " costos · " + nBolsas + ' bolsas</td><td class="acc">' + (w ? '<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarCentro" data-id="' + esc(c.id) + '">Editar</button><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="alternarCentro" data-id="' + esc(c.id) + '">' + (c.activo ? "Desactivar" : "Activar") + '</button><button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarCentro" data-id="' + esc(c.id) + '">Eliminar</button>' : "") + "</td></tr>";
            }).join("");
            const filasK = S.categorias.map((k) => {
                const n = S.costos.filter((x) => x.categoriaId === k.id).length + S.presupuestos.filter((x) => x.categoriaId === k.id).length + S.bolsas.filter((x) => x.categoriaId === k.id).length;
                return "<tr><td><strong>" + esc(k.nombre) + "</strong></td><td>" + esc(k.grupo) + "</td><td>" + (k.tipo === "directo" ? "Directo" : "Indirecto") + "</td><td>" + (k.activa ? '<span class="badge finalizado">Activa</span>' : '<span class="badge neutro">Inactiva</span>') +
                    '</td><td class="num">' + n + ' usos</td><td class="acc">' + (w ? '<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarCategoria" data-id="' + esc(k.id) + '">Editar</button><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="alternarCategoria" data-id="' + esc(k.id) + '">' + (k.activa ? "Desactivar" : "Activar") + '</button><button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarCategoria" data-id="' + esc(k.id) + '">Eliminar</button>' : "") + "</td></tr>";
            }).join("");
            return cabecera("Centros de costo y categorías", "Los centros indican dónde o para qué se genera el costo; las categorías, de qué tipo es. Cada costo se asigna a un proyecto, un centro y una categoría, y se cuenta una sola vez.") +
                '<h2 class="sub">Centros de costo</h2>' + (w ? '<p style="margin-bottom:10px"><button type="button" class="btn btn-primario" data-accion="nuevoCentro">+ Nuevo centro de costo</button></p>' : "") +
                '<div class="tabla-wrap"><table><thead><tr><th>Código</th><th>Nombre</th><th>Tipo</th><th>Estado</th><th class="num">Uso</th><th class="acc">Acciones</th></tr></thead><tbody>' + (filasC || '<tr><td colspan="6" class="vacio">Sin centros de costo.</td></tr>') + "</tbody></table></div>" +
                '<h2 class="sub">Categorías de costo</h2>' + (w ? '<p style="margin-bottom:10px"><button type="button" class="btn btn-primario" data-accion="nuevaCategoria">+ Nueva categoría</button></p>' : "") +
                '<div class="tabla-wrap"><table><thead><tr><th>Categoría</th><th>Grupo</th><th>Naturaleza</th><th>Estado</th><th class="num">Uso</th><th class="acc">Acciones</th></tr></thead><tbody>' + (filasK || '<tr><td colspan="6" class="vacio">Sin categorías.</td></tr>') + "</tbody></table></div>" +
                '<p class="ayuda" style="margin-top:10px">Grupos del anteproyecto: Materiales e insumos, Mano de obra, Transporte y viáticos y Costos indirectos. También puedes crear categorías y grupos propios.</p>';
        }
    };

    const CAMPOS_CENTRO = { codigo: ["Código"], nombre: ["Nombre"], tipo: ["Tipo"], activo: ["Activo"] };
    const CAMPOS_CATEGORIA = { nombre: ["Nombre"], grupo: ["Grupo"], tipo: ["Naturaleza"], activa: ["Activa"] };

    function abrirFormCentro(id) {
        const c = id ? S.centros.find((x) => x.id === id) : null;
        const sig = "CC-" + String(S.centros.length + 1).padStart(2, "0");
        const d = c || { codigo: sig, nombre: "", tipo: "Actividad", activo: true };
        abrirModal({
            titulo: c ? "Editar centro de costo" : "Nuevo centro de costo",
            html: '<form data-form="centro" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
                campo({ id: "ce-codigo", name: "codigo", etiqueta: "Código", valor: d.codigo, req: true, attrs: ' maxlength="12"' }) +
                campo({ id: "ce-tipo", name: "tipo", etiqueta: "Tipo", tipo: "select", valor: d.tipo, opciones: [["Actividad", "Actividad"], ["Área", "Área"], ["Recurso", "Recurso"]] }) +
                campo({ id: "ce-nombre", name: "nombre", etiqueta: "Nombre", valor: d.nombre, req: true, clase: "completo", attrs: ' maxlength="80"' }) +
                '</div><div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">Guardar</button></div></form>'
        });
    }

    ACCIONES.nuevoCentro = () => abrirFormCentro();
    ACCIONES.editarCentro = (el) => abrirFormCentro(el.dataset.id);

    FORMS.centro = (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        if (!validar(form, {
            "ce-codigo": (x) => (x.length < 2 ? "Escribe un código." : S.centros.some((c) => c.id !== id && norm(c.codigo) === norm(x)) ? "Ese código ya existe." : ""),
            "ce-nombre": (x) => (x.length < 3 ? "Escribe el nombre (mínimo 3 caracteres)." : S.centros.some((c) => c.id !== id && norm(c.nombre) === norm(x)) ? "Ya existe un centro con ese nombre." : "")
        })) { return; }
        const datos = { codigo: v("codigo"), nombre: v("nombre"), tipo: v("tipo") };
        if (id) {
            const c = S.centros.find((x) => x.id === id);
            const antes = Object.assign({}, c);
            Object.assign(c, datos);
            auditarCambios("Centro de costo", antes, c, CAMPOS_CENTRO, c.codigo + " · " + c.nombre);
        } else {
            const c = Object.assign({ id: uid("cc"), activo: true }, datos);
            S.centros.push(c);
            auditarCrear("Centro de costo", c, c.codigo + " · " + c.nombre, "Tipo: " + c.tipo);
        }
        guardar();
        modalDe(form).cerrar();
        refrescar();
        aviso("Centro de costo guardado.");
    };

    ACCIONES.alternarCentro = (el) => {
        const c = S.centros.find((x) => x.id === el.dataset.id);
        if (!c) { return; }
        const antes = Object.assign({}, c);
        c.activo = !c.activo;
        auditarCambios("Centro de costo", antes, c, { activo: CAMPOS_CENTRO.activo }, c.codigo + " · " + c.nombre);
        persistirYRefrescar();
    };

    ACCIONES.eliminarCentro = async (el) => {
        const c = S.centros.find((x) => x.id === el.dataset.id);
        if (!c) { return; }
        const usos = S.costos.filter((x) => x.centroId === c.id).length + S.bolsas.filter((x) => x.centroId === c.id).length;
        if (usos) {
            alerta("No se puede eliminar", "<p>«" + esc(c.nombre) + "» tiene " + usos + " registro(s) asociados. Para no perder trazabilidad, desactívalo: dejará de aparecer en los formularios nuevos.</p>");
            return;
        }
        if (!(await confirmar({ titulo: "Eliminar centro de costo", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar «" + esc(c.nombre) + "»?</p>" }))) { return; }
        S.centros = S.centros.filter((x) => x.id !== c.id);
        auditarEliminar("Centro de costo", c, c.codigo + " · " + c.nombre, "Tipo: " + c.tipo);
        persistirYRefrescar();
        aviso("Centro de costo eliminado.");
    };

    function abrirFormCategoria(id) {
        const k = id ? S.categorias.find((x) => x.id === id) : null;
        const d = k || { nombre: "", grupo: "Materiales e insumos", tipo: "directo", activa: true };
        const grupos = Array.from(new Set(["Materiales e insumos", "Mano de obra", "Transporte y viáticos", "Costos indirectos"].concat(S.categorias.map((x) => x.grupo))));
        abrirModal({
            titulo: k ? "Editar categoría" : "Nueva categoría",
            html: '<form data-form="categoria" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
                campo({ id: "ca-nombre", name: "nombre", etiqueta: "Nombre", valor: d.nombre, req: true, clase: "completo", attrs: ' maxlength="80"' }) +
                campo({ id: "ca-grupo", name: "grupo", etiqueta: "Grupo", valor: d.grupo, req: true, attrs: ' list="gruposCat" maxlength="60"', ayuda: "Elige uno existente o escribe uno nuevo." }) +
                campo({ id: "ca-tipo", name: "tipo", etiqueta: "Naturaleza", tipo: "select", valor: d.tipo, opciones: [["directo", "Costo directo (se registra por proyecto)"], ["indirecto", "Costo indirecto (se reparte con una base)"]] }) +
                '</div><datalist id="gruposCat">' + grupos.map((g) => '<option value="' + esc(g) + '"></option>').join("") + '</datalist><div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">Guardar</button></div></form>'
        });
    }

    ACCIONES.nuevaCategoria = () => abrirFormCategoria();
    ACCIONES.editarCategoria = (el) => abrirFormCategoria(el.dataset.id);

    FORMS.categoria = (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        if (!validar(form, {
            "ca-nombre": (x) => (x.length < 3 ? "Escribe el nombre (mínimo 3 caracteres)." : S.categorias.some((c) => c.id !== id && norm(c.nombre) === norm(x)) ? "Ya existe una categoría con ese nombre." : ""),
            "ca-grupo": (x) => (x.length < 3 ? "Indica el grupo de la categoría." : "")
        })) { return; }
        const datos = { nombre: v("nombre"), grupo: v("grupo"), tipo: v("tipo") };
        if (id) {
            const k = S.categorias.find((x) => x.id === id);
            const usada = S.costos.some((c) => c.categoriaId === k.id) && datos.tipo !== k.tipo;
            if (usada) { mostrarError(form, "ca-tipo", "No puedes cambiar la naturaleza de una categoría que ya tiene costos registrados."); return; }
            const antes = Object.assign({}, k);
            Object.assign(k, datos);
            auditarCambios("Categoría", antes, k, CAMPOS_CATEGORIA, k.nombre);
        } else {
            const k = Object.assign({ id: uid("ct"), activa: true }, datos);
            S.categorias.push(k);
            auditarCrear("Categoría", k, k.nombre, "Grupo: " + k.grupo + "; " + k.tipo);
        }
        guardar();
        modalDe(form).cerrar();
        refrescar();
        aviso("Categoría guardada.");
    };

    ACCIONES.alternarCategoria = (el) => {
        const k = S.categorias.find((x) => x.id === el.dataset.id);
        if (!k) { return; }
        const antes = Object.assign({}, k);
        k.activa = !k.activa;
        auditarCambios("Categoría", antes, k, { activa: CAMPOS_CATEGORIA.activa }, k.nombre);
        persistirYRefrescar();
    };

    ACCIONES.eliminarCategoria = async (el) => {
        const k = S.categorias.find((x) => x.id === el.dataset.id);
        if (!k) { return; }
        const usos = S.costos.filter((x) => x.categoriaId === k.id).length + S.presupuestos.filter((x) => x.categoriaId === k.id).length + S.bolsas.filter((x) => x.categoriaId === k.id).length;
        if (usos) {
            alerta("No se puede eliminar", "<p>«" + esc(k.nombre) + "» se usa en " + usos + " registro(s) (costos, presupuestos o reglas de indirectos). Desactívala para que no aparezca en formularios nuevos.</p>");
            return;
        }
        if (!(await confirmar({ titulo: "Eliminar categoría", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar «" + esc(k.nombre) + "»?</p>" }))) { return; }
        S.categorias = S.categorias.filter((x) => x.id !== k.id);
        auditarEliminar("Categoría", k, k.nombre, "Grupo: " + k.grupo);
        persistirYRefrescar();
        aviso("Categoría eliminada.");
    };

    /* ---------------------------------------------------------------- COSTOS INDIRECTOS (BOLSAS Y BASES DOCUMENTADAS) */
    const BASES_SUGERIDAS = [["Horas trabajadas", "h"], ["Tiempo de uso de equipos", "h"], ["Número de instalaciones", "und"], ["Potencia instalada", "kWp"]];

    const textoAsignaciones = (b) => b.asignaciones.map((a) => proyectoNombre(a.proyectoId) + ": " + fmtN(a.cantidad)).join("; ") || "(sin asignaciones)";

    const CAMPOS_BOLSA = {
        nombre: ["Nombre de la bolsa"], periodo: ["Periodo", periodoTexto], valor: ["Valor de la bolsa", fmtM],
        baseNombre: ["Base de distribución"], baseUnidad: ["Unidad de la base"], baseTotal: ["Base total", (v) => fmtN(v)],
        documentacion: ["Documentación de la base"], centroId: ["Centro de costo", (v) => centroNombre(v)],
        categoriaId: ["Categoría", (v) => categoriaNombre(v)], asignacionesTxt: ["Asignación por proyecto"],
        aplicada: ["Aplicada al costo de los proyectos", (v) => (v ? "Sí" : "No")]
    };

    const conTextoBolsa = (b) => Object.assign({}, b, { asignacionesTxt: textoAsignaciones(b) });

    function htmlBolsa(b) {
        const d = Motor.distribucion(b);
        const w = can("indirectos.escribir");
        const filas = d.filas.map((f) =>
            "<tr><td>" + esc(proyectoNombre(f.proyectoId)) + '</td><td class="num">' + fmtN(f.cantidad) + " " + esc(b.baseUnidad) + '</td><td class="num">' + fmtP(f.pct) + '</td><td class="formula-txt">' + esc(f.formula) + '</td><td class="num"><strong>' + fmtM(f.valor) + "</strong></td></tr>").join("");
        const sin = d.sinAsignar.cantidad > 0
            ? '<tr><td><em>Sin asignar a proyectos</em></td><td class="num">' + fmtN(d.sinAsignar.cantidad) + " " + esc(b.baseUnidad) + '</td><td class="num">' + fmtP(d.sinAsignar.pct) + '</td><td class="formula-txt">Se mantiene como costo del periodo, fuera de los proyectos.</td><td class="num">' + fmtM(d.sinAsignar.valor) + "</td></tr>" : "";
        return '<div class="card bolsa"><div class="bolsa-cab"><div><h3>' + esc(b.nombre) + "</h3><p>" + esc(periodoTexto(b.periodo)) + " · Centro: " + esc(centroNombre(b.centroId)) + " · Categoría: " + esc(categoriaNombre(b.categoriaId)) + "</p></div>" +
            '<div class="acciones">' + (b.aplicada ? '<span class="badge finalizado">Aplicada al costo</span>' : '<span class="badge pausado">Borrador (no suma aún)</span>') +
            (w ? '<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarBolsa" data-id="' + esc(b.id) + '">Editar</button><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="alternarBolsa" data-id="' + esc(b.id) + '">' + (b.aplicada ? "Quitar del costo" : "Aplicar al costo") + '</button><button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarBolsa" data-id="' + esc(b.id) + '">Eliminar</button>' : "") + "</div></div>" +
            "<p><strong>Valor de la bolsa: " + fmtM(b.valor) + "</strong> · Base: " + esc(b.baseNombre) + " (" + fmtN(d.base) + " " + esc(b.baseUnidad) + " en total)<br><small class=\"ayuda\">Documentación de la base: " + esc(b.documentacion) + "</small></p>" +
            '<div class="tabla-wrap" style="margin-top:10px"><table><thead><tr><th>Proyecto</th><th class="num">Base</th><th class="num">Porcentaje</th><th>Cálculo explícito</th><th class="num">Valor asignado</th></tr></thead><tbody>' +
            (filas || '<tr><td colspan="5" class="vacio">Sin proyectos asignados.</td></tr>') + sin +
            '<tr class="total"><td colspan="4">Total de la bolsa</td><td class="num">' + fmtM(b.valor) + "</td></tr></tbody></table></div></div>";
    }

    VISTAS.indirectos = {
        titulo: "Costos indirectos",
        perm: "ver.indirectos",
        html() {
            const w = can("indirectos.escribir");
            const bolsas = S.bolsas.slice().sort((a, b) => (a.periodo < b.periodo ? 1 : -1));
            return cabecera("Distribución de costos indirectos", "Los costos compartidos entre varios proyectos (por ejemplo, la supervisión técnica) se reparten con una base documentada. El sistema muestra la base, el porcentaje y el cálculo, y aplica el valor asignado al costo de cada proyecto.",
                w ? '<button type="button" class="btn btn-primario" data-accion="nuevaBolsa">+ Nueva bolsa de indirectos</button>' : "") +
                (bolsas.length ? bolsas.map(htmlBolsa).join("") : '<div class="card"><p>Aún no hay bolsas de costos indirectos.</p></div>') +
                '<h2 class="sub">Calculadora rápida de asignación</h2><div class="card"><div class="form-grid" id="calcInd">' +
                campo({ id: "ci-valor", etiqueta: "Valor del costo indirecto (COP)", tipo: "number", valor: 1200000, attrs: ' min="0" step="1" data-filtro="calcInd"' }) +
                campo({ id: "ci-total", etiqueta: "Base total (por ejemplo, horas del mes)", tipo: "number", valor: 60, attrs: ' min="0" step="any" data-filtro="calcInd"' }) +
                campo({ id: "ci-proy", etiqueta: "Base del proyecto", tipo: "number", valor: 20, attrs: ' min="0" step="any" data-filtro="calcInd"' }) +
                '<div class="campo"><span class="total-vivo" id="ci-res" aria-live="polite"></span></div></div></div>';
        },
        montar() { FILTROS.calcInd(); }
    };

    FILTROS.calcInd = () => {
        const cont = $("#calcInd");
        if (!cont) { return; }
        const valor = num($("#ci-valor").value);
        const total = num($("#ci-total").value);
        const proy = num($("#ci-proy").value);
        const res = $("#ci-res");
        if (total <= 0) { res.textContent = "Escribe una base total mayor que cero."; return; }
        if (proy > total) { res.textContent = "La base del proyecto no puede superar la base total."; return; }
        res.textContent = fmtM(valor) + " × (" + fmtN(proy) + " ÷ " + fmtN(total) + ") = " + fmtM(Math.round((valor * proy) / total)) + " (" + fmtP((proy / total) * 100) + ")";
    };

    function filaAsignacion(a) {
        return '<div class="fila-asig" data-fila><select name="asigProyecto" aria-label="Proyecto" data-filtro="resumenBolsa">' +
            opcionesProyectos("Selecciona un proyecto").map((o) => '<option value="' + esc(o[0]) + '"' + (o[0] === a.proyectoId ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select>" +
            '<input type="number" name="asigCantidad" aria-label="Base del proyecto" min="0" step="any" inputmode="decimal" value="' + esc(a.cantidad) + '" data-filtro="resumenBolsa">' +
            '<button type="button" class="btn btn-sm btn-peligro" data-accion="quitarAsignacion" aria-label="Quitar este proyecto">×</button></div>';
    }

    function abrirFormBolsa(id) {
        const b = id ? S.bolsas.find((x) => x.id === id) : null;
        const centroSup = S.centros.find((c) => norm(c.nombre).indexOf("supervision") !== -1) || S.centros[0];
        const catInd = S.categorias.find((c) => c.tipo === "indirecto");
        const d = b || {
            nombre: "", periodo: hoy().slice(0, 7), valor: "", baseNombre: "Horas trabajadas", baseUnidad: "h", baseTotal: "", documentacion: "",
            centroId: centroSup ? centroSup.id : "", categoriaId: catInd ? catInd.id : "", asignaciones: [{ proyectoId: "", cantidad: "" }], aplicada: true
        };
        const html = '<form data-form="bolsa" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
            campo({ id: "bo-nombre", name: "nombre", etiqueta: "Nombre de la bolsa", valor: d.nombre, req: true, clase: "completo", ph: "Ej.: Supervisión técnica mensual", attrs: ' maxlength="80"' }) +
            campo({ id: "bo-periodo", name: "periodo", etiqueta: "Periodo", tipo: "month", valor: d.periodo, req: true }) +
            campo({ id: "bo-valor", name: "valor", etiqueta: "Valor de la bolsa (COP)", tipo: "number", valor: d.valor, req: true, attrs: ' min="0" step="1" inputmode="numeric" data-filtro="resumenBolsa"' }) +
            campo({ id: "bo-base", name: "baseNombre", etiqueta: "Base de distribución", valor: d.baseNombre, req: true, attrs: ' list="basesSug" maxlength="60"', ayuda: "Horas trabajadas, tiempo de uso de equipos u otra base numérica." }) +
            campo({ id: "bo-unidad", name: "baseUnidad", etiqueta: "Unidad de la base", valor: d.baseUnidad, req: true, attrs: ' maxlength="12" data-filtro="resumenBolsa"' }) +
            campo({ id: "bo-total", name: "baseTotal", etiqueta: "Base total del periodo", tipo: "number", valor: d.baseTotal, req: true, attrs: ' min="0" step="any" inputmode="decimal" data-filtro="resumenBolsa"', ayuda: "Ej.: 60 horas de supervisión en el mes, incluyendo las que no fueron a proyectos." }) +
            campo({ id: "bo-centro", name: "centroId", etiqueta: "Centro de costo de origen", tipo: "select", valor: d.centroId, req: true, opciones: opcionesCentros("Selecciona un centro", true, d.centroId) }) +
            campo({ id: "bo-categoria", name: "categoriaId", etiqueta: "Categoría de costo indirecto", tipo: "select", valor: d.categoriaId, req: true, opciones: opcionesCategorias("Selecciona una categoría", "indirecto", d.categoriaId), ayuda: "Si no hay ninguna, crea una categoría indirecta en «Centros y categorías»." }) +
            campo({ id: "bo-doc", name: "documentacion", etiqueta: "Documentación de la base", tipo: "textarea", valor: d.documentacion, req: true, clase: "completo", attrs: ' maxlength="300"', ayuda: "De dónde sale la base: planilla de horas, bitácora de equipos, acta, etc. (mínimo 10 caracteres)." }) +
            '</div><datalist id="basesSug">' + BASES_SUGERIDAS.map((x) => '<option value="' + esc(x[0]) + '"></option>').join("") + "</datalist>" +
            '<fieldset style="margin-top:14px"><legend>Reparto entre proyectos</legend><div id="asigLista">' + d.asignaciones.map(filaAsignacion).join("") + '</div><p class="error" id="er-asig" role="alert"></p>' +
            '<button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="agregarAsignacion">+ Agregar proyecto</button><div id="asigResumen" class="formulas" style="margin-top:12px" aria-live="polite"></div></fieldset>' +
            '<div class="campo" style="margin-top:12px"><label style="font-weight:400;display:flex;gap:8px;align-items:center"><input type="checkbox" id="bo-aplicada" name="aplicada"' + (d.aplicada ? " checked" : "") + '> Aplicar el valor asignado al costo de los proyectos al guardar</label></div>' +
            '<div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">' + (b ? "Guardar cambios" : "Crear bolsa") + "</button></div></form>";
        const m = abrirModal({ titulo: b ? "Editar bolsa de indirectos" : "Nueva bolsa de indirectos", html, ancho: true });
        FILTROS.resumenBolsa({ closest: () => $("form", m.el) });
    }

    ACCIONES.nuevaBolsa = () => abrirFormBolsa();
    ACCIONES.editarBolsa = (el) => abrirFormBolsa(el.dataset.id);

    function leerAsignaciones(form) {
        return $$("[data-fila]", form).map((f) => ({ proyectoId: $('[name="asigProyecto"]', f).value, cantidad: $('[name="asigCantidad"]', f).value }));
    }

    FILTROS.resumenBolsa = (el) => {
        const form = el.closest("form");
        const out = $("#asigResumen", form);
        if (!out) { return; }
        const unidad = $("#bo-unidad", form).value || "";
        const temp = { valor: num($("#bo-valor", form).value), baseTotal: num($("#bo-total", form).value), asignaciones: leerAsignaciones(form).filter((a) => a.proyectoId && num(a.cantidad) > 0) };
        if (!temp.asignaciones.length) { out.textContent = "Agrega proyectos y su base para ver el cálculo."; return; }
        const d = Motor.distribucion(temp);
        out.innerHTML = d.filas.map((f) => esc(proyectoNombre(f.proyectoId)) + ": " + esc(f.formula) + " (" + esc(fmtP(f.pct)) + ")").join("<br>") +
            "<br>" + (d.sinAsignar.cantidad > 0 ? "Sin asignar a proyectos: " + esc(fmtN(d.sinAsignar.cantidad)) + " " + esc(unidad) + " = " + esc(fmtM(d.sinAsignar.valor)) : "Reparto completo de la base.");
    };

    ACCIONES.agregarAsignacion = (el) => {
        const form = el.closest("form");
        $("#asigLista", form).insertAdjacentHTML("beforeend", filaAsignacion({ proyectoId: "", cantidad: "" }));
        const ult = $$("[data-fila]", form).pop();
        if (ult) { $("select", ult).focus(); }
    };

    ACCIONES.quitarAsignacion = (el) => {
        const form = el.closest("form");
        el.closest("[data-fila]").remove();
        FILTROS.resumenBolsa({ closest: () => form });
    };

    FORMS.bolsa = (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        let ok = validar(form, {
            "bo-nombre": (x) => (x.length < 3 ? "Escribe el nombre de la bolsa." : ""),
            "bo-periodo": R.req("Indica el periodo."),
            "bo-valor": R.numeroPos("El valor de la bolsa debe ser mayor que cero."),
            "bo-base": (x) => (x.length < 3 ? "Indica la base de distribución." : ""),
            "bo-unidad": R.req("Indica la unidad."),
            "bo-total": R.numeroPos("La base total debe ser mayor que cero."),
            "bo-centro": R.req("Selecciona el centro de costo."),
            "bo-categoria": R.req("Selecciona la categoría."),
            "bo-doc": (x) => (x.length < 10 ? "Documenta la base (mínimo 10 caracteres): sin soporte no se puede revisar el reparto." : "")
        });
        const asig = leerAsignaciones(form);
        let msgAsig = "";
        if (!asig.length) {
            msgAsig = "Agrega al menos un proyecto.";
        } else if (asig.some((a) => !a.proyectoId)) {
            msgAsig = "Selecciona el proyecto en cada fila.";
        } else if (asig.some((a) => !(Number(a.cantidad) > 0))) {
            msgAsig = "La base de cada proyecto debe ser mayor que cero.";
        } else if (new Set(asig.map((a) => a.proyectoId)).size !== asig.length) {
            msgAsig = "Un proyecto no puede aparecer dos veces en la misma bolsa.";
        } else if (suma(asig, (a) => Number(a.cantidad)) > Number(v("baseTotal")) + 1e-9) {
            msgAsig = "La suma de las bases de los proyectos (" + fmtN(suma(asig, (a) => Number(a.cantidad))) + ") supera la base total (" + fmtN(Number(v("baseTotal"))) + ").";
        }
        $("#er-asig", form).textContent = msgAsig;
        if (msgAsig && ok) { const p = $("[data-fila] select, [data-accion=agregarAsignacion]", form); if (p) { p.focus(); } }
        if (!ok || msgAsig) { return; }
        const datos = {
            nombre: v("nombre"), periodo: v("periodo"), valor: Math.round(Number(v("valor"))), baseNombre: v("baseNombre"), baseUnidad: v("baseUnidad"),
            baseTotal: Number(v("baseTotal")), documentacion: v("documentacion"), centroId: v("centroId"), categoriaId: v("categoriaId"),
            asignaciones: asig.map((a) => ({ proyectoId: a.proyectoId, cantidad: Number(a.cantidad) })), aplicada: form.querySelector("#bo-aplicada").checked
        };
        if (id) {
            const b = S.bolsas.find((x) => x.id === id);
            const antes = conTextoBolsa(b);
            Object.assign(b, datos);
            const n = auditarCambios("Regla indirecta", antes, conTextoBolsa(b), CAMPOS_BOLSA, b.nombre);
            aviso(n ? "Bolsa actualizada." : "No hubo cambios que guardar.");
        } else {
            const b = Object.assign({ id: uid("b") }, datos);
            S.bolsas.push(b);
            auditarCrear("Regla indirecta", b, b.nombre, fmtM(b.valor) + " · base " + b.baseNombre + " · " + textoAsignaciones(b));
            aviso("Bolsa creada.");
        }
        guardar();
        modalDe(form).cerrar();
        refrescar();
    };

    ACCIONES.alternarBolsa = (el) => {
        const b = S.bolsas.find((x) => x.id === el.dataset.id);
        if (!b) { return; }
        const antes = conTextoBolsa(b);
        b.aplicada = !b.aplicada;
        auditarCambios("Regla indirecta", antes, conTextoBolsa(b), { aplicada: CAMPOS_BOLSA.aplicada }, b.nombre);
        persistirYRefrescar();
        aviso(b.aplicada ? "El valor asignado ahora suma al costo de los proyectos." : "La bolsa ya no suma al costo de los proyectos.");
    };

    ACCIONES.eliminarBolsa = async (el) => {
        const b = S.bolsas.find((x) => x.id === el.dataset.id);
        if (!b) { return; }
        if (!(await confirmar({ titulo: "Eliminar bolsa", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar «" + esc(b.nombre) + "»? Los proyectos dejarán de recibir " + fmtM(b.valor) + " de costos indirectos de esta bolsa.</p>" }))) { return; }
        S.bolsas = S.bolsas.filter((x) => x.id !== b.id);
        auditarEliminar("Regla indirecta", b, b.nombre, fmtM(b.valor) + " · " + textoAsignaciones(b));
        persistirYRefrescar();
        aviso("Bolsa eliminada.");
    };

    /* ---------------------------------------------------------------- INFORMES Y EXPORTACIÓN */
    const Informes = {
        lista(E, pid) { return E.proyectos.filter((p) => !pid || p.id === pid); },

        proyectos(E, pid) {
            const res = Informes.lista(E, pid).map((p) => Motor.resumen(E, p));
            const t = { ppto: suma(res, (r) => r.presupuesto), dir: suma(res, (r) => r.directo), ind: suma(res, (r) => r.indirecto), real: suma(res, (r) => r.real) };
            return {
                titulo: "Costo total por proyecto",
                columnas: [["Código", "t"], ["Proyecto", "t"], ["Estado", "t"], ["Presupuesto", "m"], ["Costo directo", "m"], ["Indirecto asignado", "m"], ["Costo real total", "m"], ["Desviación", "ms"], ["Desv. %", "ps"]],
                filas: res.map((r) => [r.proyecto.codigo, r.proyecto.nombre, r.proyecto.estado, r.presupuesto, r.directo, r.indirecto, r.real, r.desv, r.desvPct]),
                total: ["", "Total", "", t.ppto, t.dir, t.ind, t.real, t.real - t.ppto, t.ppto > 0 ? ((t.real - t.ppto) / t.ppto) * 100 : null]
            };
        },

        categorias(E, pid) {
            const agg = {};
            Informes.lista(E, pid).forEach((p) => Motor.porCategoria(E, p).forEach((f) => {
                const a = agg[f.categoria.id] || (agg[f.categoria.id] = { cat: f.categoria, ppto: 0, real: 0 });
                a.ppto += f.ppto;
                a.real += f.real;
            }));
            const lista = Object.values(agg);
            const totalReal = suma(lista, (a) => a.real);
            const totalPpto = suma(lista, (a) => a.ppto);
            return {
                titulo: "Desglose de costos por categoría",
                columnas: [["Grupo", "t"], ["Categoría", "t"], ["Presupuesto", "m"], ["Costo real", "m"], ["Desviación", "ms"], ["Desv. %", "ps"], ["% del costo real", "p"]],
                filas: lista.map((a) => [a.cat.grupo, a.cat.nombre, a.ppto, a.real, a.real - a.ppto, a.ppto > 0 ? ((a.real - a.ppto) / a.ppto) * 100 : null, totalReal > 0 ? (a.real / totalReal) * 100 : 0]),
                total: ["", "Total", totalPpto, totalReal, totalReal - totalPpto, totalPpto > 0 ? ((totalReal - totalPpto) / totalPpto) * 100 : null, totalReal > 0 ? 100 : 0]
            };
        },

        centros(E, pid) {
            const ids = new Set(Informes.lista(E, pid).map((p) => p.id));
            const filas = E.centros.map((c) => {
                const costos = E.costos.filter((x) => x.centroId === c.id && x.estado !== "excluido" && ids.has(x.proyectoId));
                const dir = suma(costos, (x) => num(x.valorTotal));
                let ind = 0;
                E.bolsas.filter((b) => b.aplicada && b.centroId === c.id).forEach((b) => Motor.distribucion(b).filas.filter((f) => ids.has(f.proyectoId)).forEach((f) => { ind += f.valor; }));
                return { c, dir, ind, n: costos.length };
            });
            const total = suma(filas, (f) => f.dir + f.ind);
            return {
                titulo: "Costos acumulados por centro de costo",
                columnas: [["Código", "t"], ["Centro de costo", "t"], ["Costos directos", "m"], ["Indirectos asignados", "m"], ["Total", "m"], ["% del total", "p"], ["Registros", "n"]],
                filas: filas.map((f) => [f.c.codigo, f.c.nombre, f.dir, f.ind, f.dir + f.ind, total > 0 ? ((f.dir + f.ind) / total) * 100 : 0, f.n]),
                total: ["", "Total", suma(filas, (f) => f.dir), suma(filas, (f) => f.ind), total, total > 0 ? 100 : 0, suma(filas, (f) => f.n)],
                nota: "Los indirectos corresponden a la parte de cada bolsa asignada a proyectos; lo no asignado se muestra en la sección de costos indirectos."
            };
        },

        ejecucion(E, pid) {
            const res = Informes.lista(E, pid).map((p) => Motor.resumen(E, p));
            const estado = (r) => (r.presupuesto <= 0 ? "Sin presupuesto" : r.desvPct > r.limite ? "Supera el límite" : r.real > r.presupuesto ? "Sobre el presupuesto" : "Dentro del presupuesto");
            const t = { ppto: suma(res, (r) => r.presupuesto), real: suma(res, (r) => r.real) };
            return {
                titulo: "Presupuesto frente a ejecución",
                columnas: [["Código", "t"], ["Proyecto", "t"], ["Presupuesto", "m"], ["Costo real", "m"], ["Ejecución %", "p"], ["Desviación", "ms"], ["Desv. %", "ps"], ["Límite %", "p"], ["Estado", "t"]],
                filas: res.map((r) => [r.proyecto.codigo, r.proyecto.nombre, r.presupuesto, r.real, r.ejecucion, r.desv, r.desvPct, r.limite, estado(r)]),
                total: ["", "Total", t.ppto, t.real, t.ppto > 0 ? (t.real / t.ppto) * 100 : null, t.real - t.ppto, t.ppto > 0 ? ((t.real - t.ppto) / t.ppto) * 100 : null, null, ""]
            };
        },

        indirectos(E, pid) {
            const filas = [];
            E.bolsas.slice().sort((a, b) => (a.periodo < b.periodo ? 1 : -1)).forEach((b) => {
                const d = Motor.distribucion(b);
                d.filas.filter((f) => !pid || f.proyectoId === pid).forEach((f) => {
                    const p = E.proyectos.find((x) => x.id === f.proyectoId);
                    filas.push([b.nombre, periodoTexto(b.periodo), b.aplicada ? "Aplicada" : "Borrador", p ? p.codigo + " · " + p.nombre : "(eliminado)", b.baseNombre, f.cantidad, d.base, f.pct, f.valor, f.formula]);
                });
                if (!pid && d.sinAsignar.cantidad > 0) {
                    filas.push([b.nombre, periodoTexto(b.periodo), b.aplicada ? "Aplicada" : "Borrador", "Sin asignar a proyectos", b.baseNombre, d.sinAsignar.cantidad, d.base, d.sinAsignar.pct, d.sinAsignar.valor, "—"]);
                }
            });
            return {
                titulo: "Distribución de costos indirectos",
                columnas: [["Bolsa", "t"], ["Periodo", "t"], ["Estado", "t"], ["Proyecto", "t"], ["Base", "t"], ["Base del proyecto", "n"], ["Base total", "n"], ["%", "p"], ["Valor asignado", "m"], ["Cálculo", "t"]],
                filas,
                total: null
            };
        },

        rentabilidad(E, pid) {
            const res = Informes.lista(E, pid).map((p) => Motor.resumen(E, p));
            const t = { precio: suma(res, (r) => r.precio), ppto: suma(res, (r) => r.presupuesto), real: suma(res, (r) => r.real) };
            const mp = t.precio > 0 ? ((t.precio - t.ppto) / t.precio) * 100 : null;
            const mr = t.precio > 0 ? ((t.precio - t.real) / t.precio) * 100 : null;
            return {
                titulo: "Rentabilidad por proyecto",
                columnas: [["Código", "t"], ["Proyecto", "t"], ["Precio de venta", "m"], ["Costo presupuestado", "m"], ["Utilidad presupuestada", "m"], ["Margen presup. %", "p"], ["Costo real", "m"], ["Utilidad real", "m"], ["Margen real %", "p"], ["Variación del margen (pp)", "ps"]],
                filas: res.map((r) => [r.proyecto.codigo, r.proyecto.nombre, r.precio, r.presupuesto, r.utilPpto, r.margenPpto, r.real, r.utilidad, r.margen, r.margen !== null && r.margenPpto !== null ? r.margen - r.margenPpto : null]),
                total: ["", "Total", t.precio, t.ppto, t.precio - t.ppto, mp, t.real, t.precio - t.real, mr, mp !== null && mr !== null ? mr - mp : null],
                nota: "En proyectos en ejecución la utilidad es parcial: faltan costos por registrar."
            };
        }
    };

    const PESTANAS_INFORME = [["proyectos", "Costo por proyecto"], ["categorias", "Por categoría"], ["centros", "Por centro de costo"], ["ejecucion", "Presupuesto vs. ejecución"], ["indirectos", "Costos indirectos"], ["rentabilidad", "Rentabilidad"]];

    function celdaReporte(v, tipo) {
        if (v === null || v === undefined) { return "—"; }
        switch (tipo) {
            case "m": return fmtM(v);
            case "ms": return '<span class="' + claseDesv(v) + '">' + fmtMSigno(v) + "</span>";
            case "p": return fmtP(v);
            case "ps": return '<span class="' + claseDesv(v) + '">' + fmtP(v, true) + "</span>";
            case "n": return fmtN(v);
            default: return esc(v);
        }
    }

    function htmlReporte(ds) {
        const num = (t) => (t === "t" ? "" : ' class="num"');
        return '<div class="tabla-wrap"><table><thead><tr>' + ds.columnas.map((c) => "<th" + num(c[1]) + ">" + esc(c[0]) + "</th>").join("") + "</tr></thead><tbody>" +
            (ds.filas.length ? ds.filas.map((f) => "<tr>" + f.map((v, i) => "<td" + num(ds.columnas[i][1]) + ">" + celdaReporte(v, ds.columnas[i][1]) + "</td>").join("") + "</tr>").join("") : '<tr><td colspan="' + ds.columnas.length + '" class="vacio">No hay datos para este informe.</td></tr>') +
            (ds.total ? '<tr class="total">' + ds.total.map((v, i) => "<td" + num(ds.columnas[i][1]) + ">" + (v === "" ? "" : celdaReporte(v, ds.columnas[i][1])) + "</td>").join("") + "</tr>" : "") +
            "</tbody></table></div>" + (ds.nota ? '<p class="ayuda" style="margin-top:8px">' + esc(ds.nota) + "</p>" : "");
    }

    function datasetActual() {
        return Informes[ui.informes.tab](S, ui.informes.proyecto);
    }

    VISTAS.informes = {
        titulo: "Informes y exportación",
        perm: "ver.informes",
        html() {
            const ds = datasetActual();
            const alcance = ui.informes.proyecto ? proyectoNombre(ui.informes.proyecto) : "Todos los proyectos";
            return bloqueImpresion("Informe: " + ds.titulo + " · " + alcance) +
                cabecera("Informes y exportación", "Consulta los informes del anteproyecto y descárgalos en CSV (compatible con Excel) o imprímelos para guardarlos como PDF.",
                    '<button type="button" class="btn btn-borde-oscuro" data-accion="csvInforme">Exportar CSV</button><button type="button" class="btn btn-primario" data-accion="imprimir">Imprimir / PDF</button>') +
                '<div class="tabs" role="tablist" aria-label="Informes">' + PESTANAS_INFORME.map((t) => '<button type="button" role="tab" aria-selected="' + (ui.informes.tab === t[0]) + '" class="' + (ui.informes.tab === t[0] ? "activa" : "") + '" data-accion="tabInforme" data-tab="' + t[0] + '">' + t[1] + "</button>").join("") + "</div>" +
                '<div class="toolbar no-imprimir"><div class="campo ancho"><label for="inProyecto">Proyecto</label><select id="inProyecto" data-cambio="informeProyecto">' +
                opcionesProyectos("Todos los proyectos").map((o) => '<option value="' + esc(o[0]) + '"' + (ui.informes.proyecto === o[0] ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div></div>" +
                "<h2 class=\"sub\">" + esc(ds.titulo) + " <small class=\"ayuda\">· " + esc(alcance) + "</small></h2>" + htmlReporte(ds) +
                '<p class="ayuda" style="margin-top:12px">Separador del CSV: «' + esc(S.config.separadorCsv) + '» (se cambia en Administración › Configuración). Los valores se exportan como números para poder sumarlos en Excel.</p>';
        }
    };

    ACCIONES.tabInforme = (el) => { ui.informes.tab = el.dataset.tab; refrescar(); };
    CAMBIOS.informeProyecto = (el) => { ui.informes.proyecto = el.value; refrescar(); };

    ACCIONES.csvInforme = () => {
        const ds = datasetActual();
        const filas = ds.filas.map((f) => f.map((v, i) => (typeof v === "number" && /p/.test(ds.columnas[i][1]) ? Math.round(v * 100) / 100 : v)));
        if (ds.total) { filas.push(ds.total.map((v, i) => (typeof v === "number" && /p/.test(ds.columnas[i][1]) ? Math.round(v * 100) / 100 : v))); }
        exportarCSV(ds.titulo, ds.columnas.map((c) => c[0]), filas, "informe_" + ui.informes.tab);
    };

    /* ---------------------------------------------------------------- PLANES, SIMULADOR Y SOPORTE */
    function simulador() {
        if (!S.simulador) { S.simulador = { usuarios: 3, proyectos: 5, plan: "profesional", clientes: 10 }; }
        return S.simulador;
    }

    function recomendarPlan(usuarios, proyectos) {
        return Object.values(PLANES).find((p) => usuarios <= p.usuarios && (p.proyectos === null || proyectos <= p.proyectos)) || null;
    }

    function htmlResultadoPlan(usuarios, proyectos) {
        if (!(usuarios >= 1) || !(proyectos >= 0) || !Number.isInteger(usuarios) || !Number.isInteger(proyectos)) {
            return '<span class="mensaje-error">Escribe números enteros: al menos 1 usuario y 0 o más proyectos.</span>';
        }
        const plan = recomendarPlan(usuarios, proyectos);
        if (!plan) { return "Tus necesidades superan los límites del plan Empresarial (hasta 15 usuarios). Se requeriría una cotización a medida."; }
        return "Plan recomendado: <strong>" + esc(plan.nombre) + "</strong> · " + fmtM(plan.precio) + " al mes (" + fmtM(plan.precio * 12) + " al año)" +
            (proyectos > 0 ? " · " + fmtM(plan.precio / proyectos) + " por proyecto abierto al mes" : "");
    }

    function htmlResultadoIngresos(planId, clientes, gastos) {
        const plan = PLANES[planId];
        if (!plan || !Number.isInteger(clientes) || clientes < 0 || !(gastos >= 0)) { return '<span class="mensaje-error">Revisa los datos: el número de clientes debe ser un entero de 0 o más.</span>'; }
        const ingreso = plan.precio * clientes;
        const resultado = ingreso - gastos;
        const eq = plan.precio > 0 ? Math.ceil(gastos / plan.precio) : 0;
        return "Ingreso mensual: <strong>" + fmtM(ingreso) + "</strong> (" + fmtM(ingreso * 12) + " al año)<br>Gastos operativos: " + fmtM(gastos) +
            '<br>Resultado mensual antes de impuestos: <strong class="' + (resultado < 0 ? "pos" : "neg") + '">' + fmtMSigno(resultado) + "</strong><br>" +
            "Punto de equilibrio con el plan " + esc(plan.nombre) + ": <strong>" + eq + " suscripciones activas</strong> (" + fmtM(gastos) + " ÷ " + fmtM(plan.precio) + ")" +
            (clientes >= eq ? " — con " + clientes + " cliente(s) se cubren los gastos." : " — con " + clientes + " cliente(s) aún no se cubren.");
    }

    const ESTADOS_SOPORTE = ["Abierta", "En proceso", "Resuelta"];

    VISTAS.planes = {
        titulo: "Planes y soporte",
        html() {
            const plan = planActual();
            const sim = simulador();
            const usuariosActivos = S.usuarios.filter((u) => u.activo).length;
            const abiertos = S.proyectos.filter((p) => p.estado !== "Finalizado").length;
            const gestiona = can("soporte.gestionar");
            const u = usuarioActual();
            const tickets = S.soporte.filter((t) => gestiona || t.usuarioId === u.id);
            const tarjetas = Object.values(PLANES).map((p) =>
                '<div class="card"><h3>' + esc(p.nombre) + (p.id === plan.id ? ' <span class="badge finalizado">Plan actual</span>' : "") + '</h3><p style="font-size:1.6rem;font-weight:800;color:var(--texto)">' + fmtM(p.precio) + ' <small style="font-size:.85rem;font-weight:400">/ mes</small></p>' +
                "<p>Hasta <strong>" + p.usuarios + "</strong> usuarios · <strong>" + (p.proyectos === null ? "sin límite definido" : "hasta " + p.proyectos) + "</strong> proyectos activos</p><p style=\"margin-top:8px\">" + esc(p.funciones) + "</p>" +
                (can("plan.cambiar") && p.id !== plan.id ? '<p style="margin-top:12px"><button type="button" class="btn btn-sm btn-primario" data-accion="cambiarPlan" data-plan="' + p.id + '">Cambiar a este plan</button></p>' : "") + "</div>").join("");

            return cabecera("Planes de suscripción y soporte", "Planes referenciales en pesos colombianos. Son supuestos del grupo para la proyección financiera: los precios no se fijarán de forma definitiva hasta validar la disposición a pagar de las empresas.") +
                '<div class="grid-3">' + tarjetas + "</div>" +
                '<p class="ayuda" style="margin-top:10px">Plan contratado: <strong>' + esc(plan.nombre) + "</strong> · vigencia hasta " + esc(fmtFecha(S.empresa.vigencia)) + " · usuarios activos: " + usuariosActivos + " de " + plan.usuarios + " · proyectos abiertos: " + abiertos + " de " + limiteTexto(plan.proyectos) + ".</p>" +

                '<h2 class="sub">Simulador 1: ¿qué plan necesito?</h2><div class="card"><div class="form-grid" id="simPlan">' +
                campo({ id: "sp-usuarios", etiqueta: "Número de usuarios", tipo: "number", valor: sim.usuarios, attrs: ' min="1" step="1" data-filtro="simPlan"' }) +
                campo({ id: "sp-proyectos", etiqueta: "Proyectos activos al mismo tiempo", tipo: "number", valor: sim.proyectos, attrs: ' min="0" step="1" data-filtro="simPlan"' }) +
                '<div class="campo completo"><span class="total-vivo" id="sp-res" aria-live="polite"></span></div></div></div>' +

                '<h2 class="sub">Simulador 2: ingresos por suscripciones y punto de equilibrio</h2><div class="card"><div class="form-grid" id="simIng">' +
                campo({ id: "si-plan", etiqueta: "Plan", tipo: "select", valor: sim.plan, opciones: Object.values(PLANES).map((p) => [p.id, p.nombre + " (" + fmtM(p.precio) + ")"]), attrs: ' data-filtro="simIng"' }) +
                campo({ id: "si-clientes", etiqueta: "Número de empresas clientes", tipo: "number", valor: sim.clientes, attrs: ' min="0" step="1" data-filtro="simIng"' }) +
                campo({ id: "si-gastos", etiqueta: "Gastos operativos mensuales (COP)", tipo: "number", valor: S.config.gastosOperativos, attrs: ' min="0" step="1" data-filtro="simIng" data-cambio="gastosOp"' + (can("config.escribir") ? "" : " readonly"), ayuda: "Punto medio de la Tabla 8 del anteproyecto: $950.000." }) +
                '<div class="campo completo"><span class="total-vivo" id="si-res" aria-live="polite" style="font-weight:400"></span></div></div></div>' +

                '<h2 class="sub">Soporte técnico</h2><div class="grid-2"><div class="card"><h3>Nueva solicitud</h3>' +
                '<form data-form="soporte" novalidate>' +
                campo({ id: "so-asunto", name: "asunto", etiqueta: "Asunto", req: true, attrs: ' maxlength="100"' }) +
                campo({ id: "so-mensaje", name: "mensaje", etiqueta: "Mensaje", tipo: "textarea", req: true, attrs: ' maxlength="600"' }) +
                '<p style="margin-top:12px"><button type="submit" class="btn btn-primario">Enviar solicitud</button></p><p id="so-estado" class="neg" role="status" aria-live="polite"></p></form></div>' +
                '<div class="card"><h3>' + (gestiona ? "Solicitudes recibidas" : "Mis solicitudes") + "</h3>" +
                (tickets.length ? '<div class="tabla-wrap"><table><thead><tr><th>Fecha</th><th>Asunto</th><th>Estado</th></tr></thead><tbody>' + tickets.map((t) => "<tr><td>" + esc(fmtFecha(t.fecha)) + "</td><td><strong>" + esc(t.asunto) + "</strong><br><small class=\"ayuda\">" + esc(t.usuario) + " · " + esc(t.mensaje) + "</small></td><td>" +
                    (gestiona ? '<select data-cambio="estadoSoporte" data-id="' + esc(t.id) + '" aria-label="Estado de la solicitud ' + esc(t.asunto) + '">' + ESTADOS_SOPORTE.map((e) => "<option" + (e === t.estado ? " selected" : "") + ">" + e + "</option>").join("") + "</select>" : '<span class="badge neutro">' + esc(t.estado) + "</span>") + "</td></tr>").join("") + "</tbody></table></div>" : "<p>No hay solicitudes todavía.</p>") + "</div></div>";
        },
        montar() { FILTROS.simPlan(); FILTROS.simIng(); }
    };

    FILTROS.simPlan = () => {
        if (!$("#simPlan")) { return; }
        const usuarios = Number($("#sp-usuarios").value);
        const proyectos = Number($("#sp-proyectos").value);
        $("#sp-res").innerHTML = htmlResultadoPlan(usuarios, proyectos);
        if (Number.isInteger(usuarios) && Number.isInteger(proyectos)) {
            const s = simulador();
            s.usuarios = usuarios;
            s.proyectos = proyectos;
            guardar();
        }
    };

    FILTROS.simIng = () => {
        if (!$("#simIng")) { return; }
        const plan = $("#si-plan").value;
        const clientes = Number($("#si-clientes").value);
        const gastos = Number($("#si-gastos").value);
        $("#si-res").innerHTML = htmlResultadoIngresos(plan, clientes, gastos);
        if (PLANES[plan] && Number.isInteger(clientes) && clientes >= 0) {
            const s = simulador();
            s.plan = plan;
            s.clientes = clientes;
            guardar();
        }
    };

    CAMBIOS.gastosOp = (el) => {
        if (!can("config.escribir")) { return; }
        const nuevo = Math.round(Number(el.value));
        if (!(nuevo >= 0) || nuevo === S.config.gastosOperativos) { return; }
        auditar("Configuración", "config", "Gastos operativos mensuales", "Modificar", "Gastos operativos mensuales", fmtM(S.config.gastosOperativos), fmtM(nuevo));
        S.config.gastosOperativos = nuevo;
        guardar();
        aviso("Gastos operativos actualizados.");
    };

    ACCIONES.cambiarPlan = async (el) => {
        const nuevo = PLANES[el.dataset.plan];
        const actual = planActual();
        if (!nuevo || nuevo.id === actual.id) { return; }
        const usuarios = S.usuarios.filter((u) => u.activo).length;
        const abiertos = S.proyectos.filter((p) => p.estado !== "Finalizado").length;
        let nota = "";
        if (usuarios > nuevo.usuarios) { nota += "<p class=\"alerta aviso\">Hoy hay " + usuarios + " usuarios activos y el plan " + esc(nuevo.nombre) + " incluye " + nuevo.usuarios + ".</p>"; }
        if (nuevo.proyectos !== null && abiertos > nuevo.proyectos) { nota += "<p class=\"alerta aviso\">Hoy hay " + abiertos + " proyectos abiertos y el plan " + esc(nuevo.nombre) + " incluye " + nuevo.proyectos + ".</p>"; }
        const ok = await confirmar({ titulo: "Cambiar de plan", ok: "Cambiar plan", mensaje: "<p>¿Pasar del plan <strong>" + esc(actual.nombre) + "</strong> (" + fmtM(actual.precio) + ") al plan <strong>" + esc(nuevo.nombre) + "</strong> (" + fmtM(nuevo.precio) + " al mes)?</p>" + nota + '<p class="ayuda">Es una simulación: no hay cobro ni pasarela de pagos.</p>' });
        if (!ok) { return; }
        auditar("Plan", "plan", "Plan de suscripción", "Modificar", "Plan contratado", actual.nombre, nuevo.nombre);
        S.empresa.plan = nuevo.id;
        persistirYRefrescar();
        aviso("Plan actualizado a " + nuevo.nombre + ".");
    };

    FORMS.soporte = (form) => {
        if (!validar(form, {
            "so-asunto": (x) => (x.length < 4 ? "Escribe un asunto (mínimo 4 caracteres)." : ""),
            "so-mensaje": (x) => (x.length < 10 ? "Describe tu solicitud (mínimo 10 caracteres)." : "")
        })) { return; }
        const u = usuarioActual();
        S.soporte.unshift({ id: uid("so"), fecha: hoy(), usuarioId: u.id, usuario: u.nombre, asunto: valorCampo($("#so-asunto", form)), mensaje: valorCampo($("#so-mensaje", form)), estado: "Abierta" });
        guardar();
        refrescar();
        aviso("Solicitud de soporte enviada.");
    };

    CAMBIOS.estadoSoporte = (el) => {
        const t = S.soporte.find((x) => x.id === el.dataset.id);
        if (!t || !can("soporte.gestionar")) { return; }
        t.estado = el.value;
        guardar();
        aviso("Estado de la solicitud actualizado.");
    };

    /* ---------------------------------------------------------------- CUESTIONARIO DE VALIDACIÓN (ANEXO A) */
    const Q2_OPCIONES = ["Hoja de cálculo", "Programa contable", "ERP", "Cuaderno o papel", "No llevo un registro formal"];
    const Q5_OPCIONES = ["Costo total por proyecto", "Utilidad por proyecto", "Presupuesto frente a ejecución", "Costos por centro de costo", "Alertas de sobrecostos", "Desglose por categoría"];

    function grupoRadio(nombre, legenda, opciones, valor) {
        return '<fieldset><legend>' + esc(legenda) + ' <span class="req" aria-hidden="true">*</span></legend><div class="opciones" role="radiogroup" aria-describedby="er-' + nombre + '">' +
            opciones.map((o, i) => '<label><input type="radio" name="' + nombre + '" id="' + nombre + i + '" value="' + esc(o) + '"' + (valor === o ? " checked" : "") + "> " + esc(o) + "</label>").join("") +
            '</div><small class="error" id="er-' + nombre + '" role="alert"></small></fieldset>';
    }

    function grupoChecks(nombre, legenda, opciones) {
        return '<fieldset><legend>' + esc(legenda) + '</legend><div class="opciones">' + opciones.map((o, i) => '<label><input type="checkbox" name="' + nombre + '" id="' + nombre + i + '" value="' + esc(o) + '"> ' + esc(o) + "</label>").join("") + "</div></fieldset>";
    }

    const NORMAS_P1 = [
        ["Impuesto a las ventas", "IVA tarifa general 19 %", "Art. 468 ET", "", "c", "La emergencia económica de dic-2025 (Decreto 1390/2025) fue declarada inexequible; la tarifa general no cambió. Hay anuncio de nueva ley de financiamiento."],
        ["Impuesto a las ventas", "IVA descontable y prorrateo", "Arts. 488 y 490 ET", "", "c", "Solo es descontable el IVA de compras destinadas a ventas gravadas o exentas. Se controla en Administración › Configuración y en cada costo."],
        ["Impuesto a las ventas", "Exclusión de IVA y exención de arancel para energías renovables", "Arts. 12 y 13 Ley 1715 de 2014; Ley 2099 de 2021; Decreto 829 de 2020", "https://normograma.dian.gov.co/dian/compilacion/docs/decreto_0829_2020.htm", "v", "El beneficio es del inversionista con certificado UPME que lista cada bien."],
        ["Importación", "Arancel de paneles (8541.43.00.00) e inversores (8504.40): 0 %", "Decreto 1881 de 2021", "https://normograma.dian.gov.co/dian/compilacion/docs/decreto_1881_2021.htm", "v", "El IVA de importación se liquida sobre valor en aduana + arancel (art. 459 ET). Para costear una importación completa usa SOLAR COST Total."],
        ["Renta", "Tarifa general de renta de sociedades 35 %", "Art. 240 ET (Ley 2277 de 2022)", "", "c", "La utilidad que muestra esta aplicación es ANTES de impuesto de renta. Supone que el precio de venta del proyecto está sin IVA."],
        ["Retenciones", "UVT 2026: $52.374", "Resolución DIAN 000238 de 2025", "https://normograma.dian.gov.co/dian/compilacion/docs/resolucion_dian_0238_2025.htm", "v", ""],
        ["Retenciones", "Base mínima de retención: compras 10 UVT y servicios 2 UVT", "Decreto 572 de 2025, reactivado desde el 1-jul-2026", "https://www.forvismazars.com/co/es/acerca-de-nosotros/noticias-publicaciones-y-media/nuestras-publicaciones/tax-legal/revocatoria-suspension-decreto-572-de-2025", "v", "Estas bases cambiaron varias veces en 2026 por decisiones del Consejo de Estado. Confirma con tu contador."],
        ["Facturación y soportes", "Factura electrónica de venta", "Art. 616-1 ET y Resolución DIAN 000165 de 2023", "", "c", "El campo «Soporte» de cada costo debe apuntar a la factura electrónica o al documento soporte."],
        ["Facturación y soportes", "Soporte de costos y pagos en efectivo", "Arts. 771-2 y 771-5 ET", "", "c", "Sin soporte válido el costo puede perder su deducibilidad."],
        ["Nómina (costos indirectos)", "Salario mínimo 2026: $1.750.905 y auxilio de transporte $249.095", "Decreto 0159 de 2026 (transitorio)", "https://www.larepublica.co/economia/mintrabajo-publico-decreto-transitorio-que-mantiene-minimo-de-1-75-millones-en-2026-4331878", "v", "Vigencia sujeta a la sentencia de nulidad pendiente en el Consejo de Estado."],
        ["Nómina (costos indirectos)", "Aportes, prestaciones, ARL y exoneración (art. 114-1 ET)", "Ley 100 de 1993, Ley 797 de 2003, CST arts. 186, 249, 306, Decreto 1295 de 1994", "https://actualicese.com/estatutotributario/114-1/", "c", "El cálculo detallado de nómina está en SOLAR COST Total."],
        ["Nómina (costos indirectos)", "Jornada de 42 horas y recargo dominical del 90 %", "Ley 2101 de 2021 y Ley 2466 de 2025", "https://www.bloomberglinea.com/latinoamerica/colombia/pago-de-domingos-y-festivos-sube-al-90-desde-hoy-1-de-julio-de-2026-en-colombia/", "v", "El recargo sube a 100 % el 1-jul-2027."],
        ["Industria y comercio", "ICA y retención de ICA", "Ley 14 de 1983 y Estatuto de Rentas de Pereira (Acuerdo 036 de 2025)", "", "p", "No pude leer la tarifa de tu actividad. Consúltala en la Secretaría de Hacienda de Pereira."],
        ["Datos personales", "Autorización para tratar datos de clientes y encuestados", "Ley 1581 de 2012 y Decreto 1377 de 2013", "", "c", "El cuestionario del Anexo A pide el consentimiento antes de guardar datos."]
    ];
    VISTAS.normativa = {
        titulo: "Normas tributarias",
        html() {
            const est = { v: ["Verificado", "finalizado"], c: ["Confirmar", "pausado"], p: ["Por confirmar", "rojo"] };
            const grupos = [];
            NORMAS_P1.forEach((n) => { if (grupos.indexOf(n[0]) < 0) { grupos.push(n[0]); } });
            return cabecera("Normas tributarias y laborales", "Qué normas toca este sistema y en qué estado está cada una. Verificadas el 04/12/2026 en las fuentes enlazadas; confirma todo con tu contador antes de declarar.") +
                '<div class="alertas"><div class="alerta aviso" role="note"><strong>Estados.</strong> «Verificado»: leído en una fuente oficial o especializada. «Confirmar»: norma conocida; revisa su texto vigente. «Por confirmar»: depende de tu caso o no hallé fuente oficial. Las normas tributarias de Colombia cambiaron varias veces en 2026.</div></div>' +
                '<div class="tabla-wrap"><table><thead><tr><th>Tema</th><th>Norma</th><th>Estado</th></tr></thead><tbody>' +
                grupos.map((g) => '<tr><td colspan="3"><strong>' + esc(g) + "</strong></td></tr>" + NORMAS_P1.filter((n) => n[0] === g).map((n) => "<tr><td><strong>" + esc(n[1]) + "</strong>" + (n[5] ? '<br><small class="ayuda">' + esc(n[5]) + "</small>" : "") + "</td><td>" + esc(n[2]) + (n[3] ? ' · <a href="' + esc(n[3]) + '" target="_blank" rel="noopener noreferrer">fuente</a>' : "") + '</td><td><span class="badge ' + est[n[4]][1] + '">' + est[n[4]][0] + "</span></td></tr>").join("")).join("") + "</tbody></table></div>";
        }
    };

    VISTAS.cuestionario = {
        titulo: "Cuestionario de validación",
        html() {
            const gestiona = can("cuestionario.gestionar");
            const lista = S.cuestionarios;
            const interesadas = lista.filter((q) => q.q6 === "Sí").length;
            const valores = lista.map((q) => q.q7).filter((n) => Number.isFinite(n));
            const prom = valores.length ? suma(valores) / valores.length : null;
            const resumen = gestiona ? '<div class="kpis">' + kpi("Respuestas guardadas", String(lista.length)) + kpi("Usarían una plataforma", lista.length ? fmtP((interesadas / lista.length) * 100) : "—", interesadas + " de " + lista.length + " respondieron «Sí»") + kpi("Valor mensual promedio", prom === null ? "—" : fmtM(prom), "Lo que dicen estar dispuestos a pagar") + "</div>" : "";
            const tabla = gestiona ? '<h2 class="sub">Respuestas guardadas en este navegador</h2>' + (lista.length ? '<div class="tabla-wrap"><table><thead><tr><th>Fecha</th><th>Empresa</th><th>Cargo</th><th>¿Usaría la plataforma?</th><th class="num">Valor mensual</th><th class="acc">Acciones</th></tr></thead><tbody>' +
                lista.map((q) => "<tr><td>" + esc(fmtFecha(q.fecha)) + "</td><td>" + esc(q.empresa) + "</td><td>" + esc(q.cargo) + "</td><td>" + esc(q.q6) + '</td><td class="num">' + fmtM(q.q7) + '</td><td class="acc"><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="verCuestionario" data-id="' + esc(q.id) + '">Ver</button><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="descargarCuestionario" data-id="' + esc(q.id) + '">JSON</button><button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarCuestionario" data-id="' + esc(q.id) + '">Eliminar</button></td></tr>').join("") + "</tbody></table></div>" : '<div class="card"><p>Todavía no hay respuestas.</p></div>') : "";
            return cabecera("Cuestionario de validación", "Anexo A del anteproyecto: entrevista a empresas del sector para saber cómo calculan hoy el costo de una instalación, qué herramientas usan y qué valor mensual pagarían.",
                gestiona && lista.length ? '<button type="button" class="btn btn-borde-oscuro" data-accion="descargarCuestionariosCSV">Descargar todo (CSV)</button><button type="button" class="btn btn-borde-oscuro" data-accion="descargarCuestionariosJSON">Descargar todo (JSON)</button>' : "") +
                resumen +
                '<div class="card"><form data-form="cuestionario" novalidate>' +
                '<fieldset><legend>Autorización de tratamiento de datos <span class="req" aria-hidden="true">*</span></legend><p class="ayuda" style="margin-bottom:8px">El participante autoriza el uso de sus respuestas con fines académicos y el tratamiento de sus datos de contacto, conforme a la Ley 1581 de 2012. Sin autorización no se guarda la respuesta.</p>' +
                '<div class="opciones" role="radiogroup" aria-describedby="er-autoriza"><label><input type="radio" name="autoriza" id="autoriza0" value="Sí"> Sí autorizo</label><label><input type="radio" name="autoriza" id="autoriza1" value="No"> No autorizo</label></div><small class="error" id="er-autoriza" role="alert"></small></fieldset>' +
                '<h2 class="sub">Datos generales</h2><div class="form-grid">' +
                campo({ id: "qu-empresa", name: "empresa", etiqueta: "Nombre de la empresa", req: true, attrs: ' maxlength="100"' }) +
                campo({ id: "qu-cargo", name: "cargo", etiqueta: "Cargo de quien responde", req: true, attrs: ' maxlength="80"' }) +
                campo({ id: "qu-anios", name: "anios", etiqueta: "Años de operación", tipo: "number", attrs: ' min="0" step="1"' }) +
                campo({ id: "qu-personas", name: "personas", etiqueta: "Personas que trabajan en la empresa", tipo: "number", attrs: ' min="0" step="1"' }) +
                campo({ id: "qu-instal", name: "instalaciones", etiqueta: "Instalaciones aproximadas al año", tipo: "number", attrs: ' min="0" step="1"' }) +
                '</div><h2 class="sub">Preguntas</h2><div style="display:grid;gap:16px">' +
                campo({ id: "qu-q1", name: "q1", etiqueta: "1. ¿Cómo calcula actualmente el costo total de una instalación solar?", tipo: "textarea", req: true }) +
                grupoChecks("q2", "2. ¿Qué herramientas utiliza para registrar materiales, mano de obra, transporte y otros costos?", Q2_OPCIONES) +
                campo({ id: "qu-q2otro", name: "q2otro", etiqueta: "Otra herramienta (opcional)", attrs: ' maxlength="100"' }) +
                grupoRadio("q3", "3. ¿Puede identificar fácilmente la utilidad obtenida en cada proyecto?", ["Sí, con facilidad", "Con dificultad", "No"]) +
                grupoRadio("q4", "4. ¿Ha tenido sobrecostos o pérdidas por errores en presupuestos o registros?", ["Sí", "No"]) +
                campo({ id: "qu-q4d", name: "q4detalle", etiqueta: "Si respondió «Sí», cuéntenos brevemente qué pasó (opcional)", tipo: "textarea" }) +
                grupoChecks("q5", "5. ¿Qué información le gustaría consultar en un tablero o informe?", Q5_OPCIONES) +
                grupoRadio("q6", "6. ¿Consideraría utilizar una plataforma especializada para gestionar estos procesos?", ["Sí", "Tal vez", "No"]) +
                campo({ id: "qu-q7", name: "q7", etiqueta: "7. ¿Qué valor mensual estaría dispuesto a pagar por una herramienta de este tipo? (COP)", tipo: "number", req: true, attrs: ' min="0" step="1000" inputmode="numeric"', ayuda: "Escribe 0 si no pagaría." }) +
                '</div><p style="margin-top:16px"><button type="submit" class="btn btn-primario">Guardar respuesta</button></p></form></div>' + tabla;
        }
    };

    function leerCuestionario(form) {
        const fd = new FormData(form);
        const g = (n) => String(fd.get(n) || "").trim();
        const n = (k) => (g(k) === "" ? null : Number(g(k)));
        return {
            autoriza: g("autoriza"), empresa: g("empresa"), cargo: g("cargo"), anios: n("anios"), personas: n("personas"), instalaciones: n("instalaciones"),
            q1: g("q1"), q2: fd.getAll("q2"), q2otro: g("q2otro"), q3: g("q3"), q4: g("q4"), q4detalle: g("q4detalle"), q5: fd.getAll("q5"), q6: g("q6"), q7: n("q7")
        };
    }

    FORMS.cuestionario = (form) => {
        const d = leerCuestionario(form);
        let ok = true;
        const radio = (nombre, msg, valida) => {
            const bad = valida ? !valida(d[nombre]) : !d[nombre];
            mostrarError(form, nombre, bad ? msg : "");
            if (bad && ok) { const p = $('[name="' + nombre + '"]', form); if (p) { p.focus(); } }
            if (bad) { ok = false; }
        };
        $$('[name="autoriza"]', form).forEach((i) => i.classList.remove("invalido"));
        radio("autoriza", "Debes autorizar el tratamiento de datos para guardar la respuesta (Ley 1581 de 2012).", (v) => v === "Sí");
        const camposOk = validar(form, {
            "qu-empresa": (x) => (x.length < 2 ? "Escribe el nombre de la empresa." : ""),
            "qu-cargo": (x) => (x.length < 2 ? "Escribe tu cargo." : ""),
            "qu-q1": (x) => (x.length < 10 ? "Cuéntanos cómo lo calculas (mínimo 10 caracteres)." : ""),
            "qu-q7": R.numeroMin(0, "Escribe un valor igual o mayor que cero.", "Escribe el valor mensual (0 si no pagaría).")
        });
        radio("q3", "Selecciona una opción.");
        radio("q4", "Selecciona una opción.");
        radio("q6", "Selecciona una opción.");
        if (!ok || !camposOk) {
            if (!camposOk) { return; }
            return;
        }
        const u = usuarioActual();
        const reg = Object.assign({ id: uid("q"), fecha: hoy(), usuarioId: u.id }, d);
        reg.autoriza = true;
        S.cuestionarios.unshift(reg);
        auditar("Cuestionario", reg.id, reg.empresa, "Crear", "Respuesta del Anexo A", "—", "Respuesta registrada con autorización de datos");
        guardar();
        form.reset();
        refrescar();
        abrirModal({
            titulo: "Respuesta guardada",
            html: "<p>Gracias. La respuesta de <strong>" + esc(reg.empresa) + "</strong> quedó guardada en este navegador. Puedes descargar una copia.</p>" +
                '<div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-accion="descargarCuestionario" data-id="' + esc(reg.id) + '">Descargar JSON</button><button type="button" class="btn btn-primario" data-cerrar-modal>Cerrar</button></div>',
            cerrarFondo: true
        });
    };

    const aTextoCuestionario = (q) => ({ "Fecha": q.fecha, "Empresa": q.empresa, "Cargo": q.cargo, "Años de operación": q.anios, "Personas": q.personas, "Instalaciones por año": q.instalaciones, "P1 Cómo calcula el costo": q.q1, "P2 Herramientas": q.q2.concat(q.q2otro ? [q.q2otro] : []).join(" | "), "P3 Identifica la utilidad": q.q3, "P4 Sobrecostos": q.q4 + (q.q4detalle ? ": " + q.q4detalle : ""), "P5 Información deseada": q.q5.join(" | "), "P6 Usaría plataforma": q.q6, "P7 Valor mensual (COP)": q.q7 });

    ACCIONES.verCuestionario = (el) => {
        const q = S.cuestionarios.find((x) => x.id === el.dataset.id);
        if (!q) { return; }
        const t = aTextoCuestionario(q);
        abrirModal({ titulo: "Respuesta de " + q.empresa, ancho: true, cerrarFondo: true, html: '<div class="tabla-wrap"><table><tbody>' + Object.keys(t).map((k) => "<tr><th>" + esc(k) + "</th><td>" + esc(t[k] === null || t[k] === "" ? "—" : t[k]) + "</td></tr>").join("") + "</tbody></table></div>" });
    };

    ACCIONES.descargarCuestionario = (el) => {
        const q = S.cuestionarios.find((x) => x.id === el.dataset.id);
        if (q) { descargar(nombreArchivo("cuestionario_" + norm(q.empresa).replace(/[^a-z0-9]+/g, "-").slice(0, 24), "json"), JSON.stringify(q, null, 2), "application/json"); }
    };

    ACCIONES.descargarCuestionariosJSON = () => descargar(nombreArchivo("cuestionarios", "json"), JSON.stringify(S.cuestionarios, null, 2), "application/json");

    ACCIONES.descargarCuestionariosCSV = () => {
        const filas = S.cuestionarios.map((q) => Object.values(aTextoCuestionario(q)));
        exportarCSV("Cuestionarios", Object.keys(aTextoCuestionario(S.cuestionarios[0])), filas, "cuestionarios");
    };

    ACCIONES.eliminarCuestionario = async (el) => {
        const q = S.cuestionarios.find((x) => x.id === el.dataset.id);
        if (!q || !(await confirmar({ titulo: "Eliminar respuesta", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar la respuesta de «" + esc(q.empresa) + "»?</p>" }))) { return; }
        S.cuestionarios = S.cuestionarios.filter((x) => x.id !== q.id);
        auditar("Cuestionario", q.id, q.empresa, "Eliminar", "Respuesta del Anexo A", "Respuesta registrada", "—");
        persistirYRefrescar();
        aviso("Respuesta eliminada.");
    };

    /* ---------------------------------------------------------------- AUDITORÍA */
    function auditoriaFiltrada() {
        const f = ui.auditoria;
        const q = norm(f.q);
        return S.auditoria.filter((a) =>
            (!f.entidad || a.entidad === f.entidad) && (!f.usuario || a.usuarioId === f.usuario) && (!f.accion || a.accion === f.accion) &&
            (!q || norm([a.etiqueta, a.campo, a.anterior, a.nuevo].join(" ")).indexOf(q) !== -1));
    }

    function htmlListaAuditoria() {
        const lista = auditoriaFiltrada();
        const mostrar = lista.slice(0, ui.auditoria.limite);
        if (!lista.length) { return '<div class="tabla-wrap"><p class="vacio">No hay movimientos con esos filtros.</p></div>'; }
        return '<p class="ayuda" style="margin-bottom:6px">' + lista.length + " movimiento(s). Mostrando " + mostrar.length + '.</p><div class="tabla-wrap"><table><thead><tr><th>Fecha y hora</th><th>Usuario</th><th>Entidad</th><th>Registro</th><th>Acción</th><th>Campo</th><th>Valor anterior</th><th>Valor nuevo</th></tr></thead><tbody>' +
            mostrar.map((a) => "<tr><td>" + esc(fmtFechaHora(a.fecha)) + "</td><td>" + esc(a.usuario) + '<br><small class="ayuda">' + esc(ROLES[a.rol] || a.rol) + "</small></td><td>" + esc(a.entidad) + "</td><td>" + esc(a.etiqueta) + '</td><td><span class="badge ' + (a.accion === "Eliminar" ? "rojo" : a.accion === "Crear" ? "finalizado" : "ejecucion") + '">' + esc(a.accion) + "</span></td><td>" + esc(a.campo) + "</td><td>" + esc(a.anterior) + "</td><td>" + esc(a.nuevo) + "</td></tr>").join("") +
            "</tbody></table></div>" + (lista.length > mostrar.length ? '<p style="margin-top:10px"><button type="button" class="btn btn-borde-oscuro" data-accion="masAuditoria">Mostrar más</button></p>' : "");
    }

    VISTAS.auditoria = {
        titulo: "Auditoría",
        perm: "ver.auditoria",
        html() {
            const f = ui.auditoria;
            const entidades = Array.from(new Set(S.auditoria.map((a) => a.entidad))).sort();
            const usuarios = Array.from(new Map(S.auditoria.map((a) => [a.usuarioId, a.usuario])).entries());
            const sel = (id, campoN, ops, valor, etiqueta) => '<div class="campo"><label for="' + id + '">' + etiqueta + '</label><select id="' + id + '" data-cambio="auditoriaFiltro" data-campo="' + campoN + '">' + ops.map((o) => '<option value="' + esc(o[0]) + '"' + (valor === o[0] ? " selected" : "") + ">" + esc(o[1]) + "</option>").join("") + "</select></div>";
            return cabecera("Registro de auditoría", "Cada creación, modificación o eliminación de proyectos, presupuestos, costos, centros y reglas de indirectos guarda quién lo hizo, cuándo, qué cambió y cuál era el valor anterior. Este registro no se puede editar.",
                '<button type="button" class="btn btn-borde-oscuro" data-accion="csvAuditoria">Exportar CSV</button>') +
                '<div class="toolbar"><div class="campo ancho"><label for="auQ">Buscar</label><input type="search" id="auQ" data-filtro="auditoriaQ" placeholder="Registro, campo o valor" value="' + esc(f.q) + '"></div>' +
                sel("auEntidad", "entidad", [["", "Todas"]].concat(entidades.map((e) => [e, e])), f.entidad, "Entidad") +
                sel("auUsuario", "usuario", [["", "Todos"]].concat(usuarios.map((u) => [u[0], u[1]])), f.usuario, "Usuario") +
                sel("auAccion", "accion", [["", "Todas"], ["Crear", "Crear"], ["Modificar", "Modificar"], ["Eliminar", "Eliminar"]], f.accion, "Acción") + '</div><div id="listaAuditoria">' + htmlListaAuditoria() + "</div>";
        }
    };

    FILTROS.auditoriaQ = (el) => { ui.auditoria.q = el.value; ui.auditoria.limite = 100; $("#listaAuditoria").innerHTML = htmlListaAuditoria(); };
    CAMBIOS.auditoriaFiltro = (el) => { ui.auditoria[el.dataset.campo] = el.value; ui.auditoria.limite = 100; $("#listaAuditoria").innerHTML = htmlListaAuditoria(); };
    ACCIONES.masAuditoria = () => { ui.auditoria.limite += 200; $("#listaAuditoria").innerHTML = htmlListaAuditoria(); };

    ACCIONES.csvAuditoria = () => {
        exportarCSV("Auditoría", ["Fecha y hora", "Usuario", "Rol", "Entidad", "Registro", "Acción", "Campo", "Valor anterior", "Valor nuevo"],
            auditoriaFiltrada().map((a) => [fmtFechaHora(a.fecha), a.usuario, ROLES[a.rol] || a.rol, a.entidad, a.etiqueta, a.accion, a.campo, a.anterior, a.nuevo]), "auditoria");
    };

    /* ---------------------------------------------------------------- ADMINISTRACIÓN: EMPRESA, USUARIOS, CONFIGURACIÓN Y DATOS */
    function pestanasAdmin() {
        const t = [["empresa", "Empresa"]];
        if (can("usuarios.gestionar")) { t.push(["usuarios", "Usuarios y roles"]); }
        if (can("config.escribir")) { t.push(["config", "Configuración"]); }
        if (can("datos.gestionar")) { t.push(["datos", "Datos y copias"]); }
        return t;
    }

    const CAMPOS_USUARIO = { nombre: ["Nombre"], correo: ["Correo"], rol: ["Rol", (v) => ROLES[v] || v], activo: ["Activo", (v) => (v ? "Sí" : "No")] };
    const CAMPOS_EMPRESA = { nombre: ["Nombre de la empresa"], nit: ["NIT"], ciudad: ["Ciudad"], vigencia: ["Vigencia de la suscripción", fmtFecha] };
    const CAMPOS_CONFIG = {
        limiteDesviacion: ["Límite general de desviación (%)"], margenMinimo: ["Margen mínimo sobre ventas (%)"],
        avisoEjecucion: ["Aviso de ejecución del presupuesto (%)"], separadorCsv: ["Separador de CSV"], ivaDescontable: ["IVA de las compras descontable", (v) => (v ? "Sí" : "No")]
    };

    VISTAS.admin = {
        titulo: "Administración y datos",
        perm: "config.escribir",
        html() {
            const tabs = pestanasAdmin();
            if (!tabs.some((t) => t[0] === ui.admin.tab)) { ui.admin.tab = tabs[0][0]; }
            return cabecera("Administración y datos", "Datos de la empresa, usuarios y roles, parámetros de las alertas y copias de seguridad.") +
                '<div class="tabs" role="tablist">' + tabs.map((t) => '<button type="button" role="tab" aria-selected="' + (ui.admin.tab === t[0]) + '" class="' + (ui.admin.tab === t[0] ? "activa" : "") + '" data-accion="tabAdmin" data-tab="' + t[0] + '">' + t[1] + "</button>").join("") + "</div>" +
                htmlAdmin[ui.admin.tab]();
        }
    };

    ACCIONES.tabAdmin = (el) => { ui.admin.tab = el.dataset.tab; refrescar(); };

    const htmlAdmin = {
        empresa() {
            const e = S.empresa;
            const w = can("usuarios.gestionar");
            return '<div class="card"><form data-form="empresa" novalidate><div class="form-grid">' +
                campo({ id: "em-nombre", name: "nombre", etiqueta: "Nombre de la empresa", valor: e.nombre, req: true, attrs: w ? ' maxlength="100"' : " readonly" }) +
                campo({ id: "em-nit", name: "nit", etiqueta: "NIT", valor: e.nit, attrs: w ? ' maxlength="40"' : " readonly" }) +
                campo({ id: "em-ciudad", name: "ciudad", etiqueta: "Ciudad", valor: e.ciudad, attrs: w ? ' maxlength="80"' : " readonly" }) +
                campo({ id: "em-vigencia", name: "vigencia", etiqueta: "Vigencia de la suscripción", tipo: "date", valor: e.vigencia, attrs: w ? "" : " readonly" }) +
                '</div>' + (w ? '<p style="margin-top:14px"><button type="submit" class="btn btn-primario">Guardar datos de la empresa</button></p>' : '<p class="ayuda" style="margin-top:10px">Solo el administrador puede modificar estos datos.</p>') + "</form></div>" +
                '<div class="card" style="margin-top:18px"><h3>Roles de la demostración</h3><div class="tabla-wrap"><table><thead><tr><th>Rol</th><th>Qué puede hacer</th></tr></thead><tbody>' +
                "<tr><td><strong>Administrador</strong></td><td>Todo: usuarios, plan, datos y copias, eliminación de proyectos y configuración.</td></tr>" +
                "<tr><td><strong>Contador/Analista</strong></td><td>Proyectos, centros, categorías, costos, indirectos, presupuestos, informes, auditoría y parámetros de alertas.</td></tr>" +
                "<tr><td><strong>Operador/Técnico</strong></td><td>Registrar y corregir sus propios costos. No ve precios, utilidades ni márgenes.</td></tr></tbody></table></div></div>";
        },

        usuarios() {
            const plan = planActual();
            const activos = S.usuarios.filter((u) => u.activo).length;
            return '<p style="margin-bottom:12px"><button type="button" class="btn btn-primario" data-accion="nuevoUsuario">+ Nuevo usuario</button> <span class="ayuda">Usuarios activos: ' + activos + " de " + plan.usuarios + " (plan " + esc(plan.nombre) + ")</span></p>" +
                '<div class="tabla-wrap"><table><thead><tr><th>Nombre</th><th>Correo</th><th>Rol</th><th>Estado</th><th class="acc">Acciones</th></tr></thead><tbody>' +
                S.usuarios.map((u) => "<tr><td><strong>" + esc(u.nombre) + "</strong>" + (usuarioActual().id === u.id ? ' <span class="badge neutro">tú</span>' : "") + "</td><td>" + esc(u.correo) + "</td><td>" + esc(ROLES[u.rol]) + "</td><td>" + (u.activo ? '<span class="badge finalizado">Activo</span>' : '<span class="badge neutro">Inactivo</span>') +
                    '</td><td class="acc"><button type="button" class="btn btn-sm btn-borde-oscuro" data-accion="editarUsuario" data-id="' + esc(u.id) + '">Editar</button><button type="button" class="btn btn-sm btn-peligro" data-accion="eliminarUsuario" data-id="' + esc(u.id) + '">Eliminar</button></td></tr>').join("") + "</tbody></table></div>" +
                '<p class="ayuda" style="margin-top:10px">Las contraseñas de esta demostración se guardan en el navegador sin cifrar. Un sistema real usaría un servidor con contraseñas protegidas.</p>';
        },

        config() {
            const c = S.config;
            return '<div class="card"><form data-form="config" novalidate><div class="form-grid">' +
                campo({ id: "cf-limite", name: "limiteDesviacion", etiqueta: "Límite general de desviación (%)", tipo: "number", valor: c.limiteDesviacion, req: true, attrs: ' min="0" max="1000" step="0.01"', ayuda: "Se genera una alerta crítica cuando la desviación del proyecto supera este porcentaje. Cada proyecto puede tener su propio límite." }) +
                campo({ id: "cf-margen", name: "margenMinimo", etiqueta: "Margen mínimo sobre ventas (%)", tipo: "number", valor: c.margenMinimo, req: true, attrs: ' min="0" max="100" step="0.01"', ayuda: "Por debajo de este margen se muestra una alerta." }) +
                campo({ id: "cf-aviso", name: "avisoEjecucion", etiqueta: "Aviso de ejecución del presupuesto (%)", tipo: "number", valor: c.avisoEjecucion, req: true, attrs: ' min="1" max="100" step="1"', ayuda: "Informa cuando un proyecto en ejecución ya usó este porcentaje del presupuesto." }) +
                campo({ id: "cf-sep", name: "separadorCsv", etiqueta: "Separador de los archivos CSV", tipo: "select", valor: c.separadorCsv, opciones: [[";", "Punto y coma (Excel en español)"], [",", "Coma (Excel en inglés)"]] }) +
                campo({ id: "cf-iva", name: "ivaDescontable", etiqueta: "IVA de las compras", tipo: "select", valor: c.ivaDescontable !== false ? "si" : "no", opciones: [["si", "Descontable: no es costo (empresa responsable de IVA con ventas gravadas)"], ["no", "No descontable: se suma al costo (ventas excluidas o no responsable de IVA)"]], ayuda: "Arts. 488 y 490 ET. Si cambias esta opción, se recalcula el costo de todas las compras con IVA." }) +
                '</div><p style="margin-top:14px"><button type="submit" class="btn btn-primario">Guardar configuración</button></p></form></div>';
        },

        datos() {
            const bytes = new Blob([JSON.stringify(S)]).size;
            const conteo = [["Proyectos", S.proyectos.length], ["Costos", S.costos.length], ["Centros", S.centros.length], ["Categorías", S.categorias.length], ["Bolsas de indirectos", S.bolsas.length], ["Movimientos de auditoría", S.auditoria.length], ["Respuestas del cuestionario", S.cuestionarios.length]];
            return '<div class="grid-2"><div class="card"><h3>Copia de seguridad</h3><p>Todo se guarda en este navegador (localStorage), usando ' + fmtN(bytes / 1024, 1) + " KB. Descarga un JSON para conservar o mover los datos.</p>" +
                '<p style="margin-top:12px"><button type="button" class="btn btn-primario" data-accion="exportarJSON">Exportar datos (JSON)</button></p>' +
                '<div class="campo" style="margin-top:14px"><label for="archivoImportar">Importar datos (JSON exportado por SOLAR COST)</label><input type="file" id="archivoImportar" accept="application/json,.json" data-cambio="archivoImportar"><small class="error" id="er-archivoImportar" role="alert"></small></div></div>' +
                '<div class="card"><h3>Restablecer</h3><p>Vuelve al caso demostrativo del anteproyecto o empieza con la estructura vacía.</p>' +
                '<p style="margin-top:12px"><button type="button" class="btn btn-borde-oscuro" data-accion="restablecerDemo">Restablecer datos de demostración</button></p>' +
                '<p style="margin-top:10px"><button type="button" class="btn btn-peligro" data-accion="vaciarDatos">Empezar sin proyectos ni costos</button></p>' +
                '<p class="ayuda" style="margin-top:8px">Ambas acciones reemplazan los datos actuales y reinician el registro de auditoría.</p></div></div>' +
                '<h2 class="sub">Contenido guardado</h2><div class="kpis">' + conteo.map((c) => kpi(c[0], String(c[1]))).join("") + "</div>";
        }
    };

    FORMS.empresa = (form) => {
        if (!can("usuarios.gestionar")) { return; }
        if (!validar(form, { "em-nombre": (x) => (x.length < 3 ? "Escribe el nombre de la empresa." : "") })) { return; }
        const antes = Object.assign({ id: "empresa" }, S.empresa);
        Object.assign(S.empresa, { nombre: valorCampo($("#em-nombre", form)), nit: valorCampo($("#em-nit", form)), ciudad: valorCampo($("#em-ciudad", form)), vigencia: valorCampo($("#em-vigencia", form)) });
        const n = auditarCambios("Empresa", antes, Object.assign({ id: "empresa" }, S.empresa), CAMPOS_EMPRESA, S.empresa.nombre);
        guardar();
        refrescar();
        aviso(n ? "Datos de la empresa guardados." : "No hubo cambios.");
    };

    FORMS.config = (form) => {
        if (!validar(form, {
            "cf-limite": R.numeroMin(0, "Escribe un porcentaje igual o mayor que cero."),
            "cf-margen": (x) => (x !== "" && Number(x) >= 0 && Number(x) <= 100 ? "" : "Escribe un porcentaje entre 0 y 100."),
            "cf-aviso": (x) => (x !== "" && Number(x) >= 1 && Number(x) <= 100 ? "" : "Escribe un porcentaje entre 1 y 100.")
        })) { return; }
        const antes = Object.assign({ id: "config" }, S.config);
        S.config.limiteDesviacion = Number(valorCampo($("#cf-limite", form)));
        S.config.margenMinimo = Number(valorCampo($("#cf-margen", form)));
        S.config.avisoEjecucion = Number(valorCampo($("#cf-aviso", form)));
        S.config.separadorCsv = valorCampo($("#cf-sep", form)) === "," ? "," : ";";
        S.config.ivaDescontable = valorCampo($("#cf-iva", form)) !== "no";
        if (antes.ivaDescontable !== S.config.ivaDescontable) {
            S.costos.forEach((c) => { if (num(c.ivaPct) > 0) { c.valorTotal = calcularCosto(c.cantidad, c.valorUnitario, c.ivaPct, S.config.ivaDescontable).total; } });
        }
        const n = auditarCambios("Configuración", antes, Object.assign({ id: "config" }, S.config), CAMPOS_CONFIG, "Parámetros de alertas");
        guardar();
        refrescar();
        aviso(n ? "Configuración guardada. Las alertas se recalcularon." : "No hubo cambios.");
    };

    function abrirFormUsuario(id) {
        const u = id ? S.usuarios.find((x) => x.id === id) : null;
        const d = u || { nombre: "", correo: "", rol: "operador", activo: true };
        abrirModal({
            titulo: u ? "Editar usuario" : "Nuevo usuario",
            html: '<form data-form="usuario" data-id="' + esc(id || "") + '" novalidate><div class="form-grid">' +
                campo({ id: "us-nombre", name: "nombre", etiqueta: "Nombre", valor: d.nombre, req: true, attrs: ' maxlength="80"' }) +
                campo({ id: "us-correo", name: "correo", etiqueta: "Correo electrónico", tipo: "email", valor: d.correo, req: true, attrs: ' autocomplete="off"' }) +
                campo({ id: "us-rol", name: "rol", etiqueta: "Rol", tipo: "select", valor: d.rol, opciones: Object.keys(ROLES).map((r) => [r, ROLES[r]]) }) +
                campo({ id: "us-clave", name: "clave", etiqueta: u ? "Nueva contraseña (opcional)" : "Contraseña", tipo: "password", req: !u, attrs: ' autocomplete="new-password"', ayuda: "Mínimo 6 caracteres." }) +
                '<div class="campo completo"><label style="font-weight:400;display:flex;gap:8px;align-items:center"><input type="checkbox" id="us-activo" name="activo"' + (d.activo ? " checked" : "") + "> Usuario activo</label></div>" +
                '</div><div class="modal-acciones"><button type="button" class="btn btn-borde-oscuro" data-cerrar-modal>Cancelar</button><button type="submit" class="btn btn-primario">Guardar</button></div></form>'
        });
    }

    ACCIONES.nuevoUsuario = () => abrirFormUsuario();
    ACCIONES.editarUsuario = (el) => abrirFormUsuario(el.dataset.id);

    const adminsActivos = (excluirId) => S.usuarios.filter((u) => u.activo && u.rol === "admin" && u.id !== excluirId).length;

    FORMS.usuario = (form) => {
        const id = form.dataset.id;
        const v = (n) => valorCampo(form.querySelector('[name="' + n + '"]'));
        if (!validar(form, {
            "us-nombre": (x) => (x.length < 3 ? "Escribe el nombre (mínimo 3 caracteres)." : ""),
            "us-correo": (x) => (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(x) ? (S.usuarios.some((u) => u.id !== id && norm(u.correo) === norm(x)) ? "Ya existe un usuario con ese correo." : "") : "Escribe un correo válido, por ejemplo nombre@dominio.com."),
            "us-clave": (x) => ((id && x === "") || x.length >= 6 ? "" : "La contraseña debe tener al menos 6 caracteres.")
        })) { return; }
        const datos = { nombre: v("nombre"), correo: v("correo"), rol: v("rol"), activo: form.querySelector("#us-activo").checked };
        const eraAdmin = id ? S.usuarios.find((x) => x.id === id).rol === "admin" : false;
        if (id && eraAdmin && (datos.rol !== "admin" || !datos.activo) && adminsActivos(id) === 0) {
            mostrarError(form, "us-rol", "Debe quedar al menos un administrador activo.");
            return;
        }
        if (id && usuarioActual().id === id && !datos.activo) {
            mostrarError(form, "us-correo", "No puedes desactivar tu propio usuario.");
            return;
        }
        const clave = v("clave");
        if (id) {
            const u = S.usuarios.find((x) => x.id === id);
            const antes = Object.assign({}, u);
            Object.assign(u, datos);
            if (clave) { u.clave = clave; auditar("Usuario", u.id, u.correo, "Modificar", "Contraseña", "(anterior)", "(actualizada)"); }
            auditarCambios("Usuario", antes, u, CAMPOS_USUARIO, u.correo);
        } else {
            const u = Object.assign({ id: uid("u"), clave }, datos);
            S.usuarios.push(u);
            auditarCrear("Usuario", u, u.correo, ROLES[u.rol]);
            const plan = planActual();
            if (S.usuarios.filter((x) => x.activo).length > plan.usuarios) { aviso("Ya hay más usuarios activos que los incluidos en el plan " + plan.nombre + " (" + plan.usuarios + ").", "aviso"); }
        }
        guardar();
        modalDe(form).cerrar();
        construirMenu();
        pintarUsuario();
        refrescar();
        aviso("Usuario guardado.");
    };

    ACCIONES.eliminarUsuario = async (el) => {
        const u = S.usuarios.find((x) => x.id === el.dataset.id);
        if (!u) { return; }
        if (u.id === usuarioActual().id) { alerta("No se puede eliminar", "<p>No puedes eliminar tu propio usuario mientras tienes la sesión abierta.</p>"); return; }
        if (u.rol === "admin" && adminsActivos(u.id) === 0) { alerta("No se puede eliminar", "<p>Debe quedar al menos un administrador activo.</p>"); return; }
        if (!(await confirmar({ titulo: "Eliminar usuario", peligro: true, ok: "Eliminar", mensaje: "<p>¿Eliminar a <strong>" + esc(u.nombre) + "</strong>? Sus movimientos en la auditoría se conservan.</p>" }))) { return; }
        S.usuarios = S.usuarios.filter((x) => x.id !== u.id);
        auditarEliminar("Usuario", u, u.correo, ROLES[u.rol]);
        persistirYRefrescar();
        aviso("Usuario eliminado.");
    };

    ACCIONES.exportarJSON = () => {
        const paquete = { aplicacion: "SOLAR COST", version: VERSION_DATOS, exportado: new Date().toISOString(), datos: S };
        descargar(nombreArchivo("copia", "json"), JSON.stringify(paquete, null, 2), "application/json");
        aviso("Copia de seguridad descargada.");
    };

    CAMBIOS.archivoImportar = (el) => {
        const archivo = el.files && el.files[0];
        if (!archivo) { return; }
        const error = (m) => { $("#er-archivoImportar").textContent = m; el.value = ""; };
        $("#er-archivoImportar").textContent = "";
        if (archivo.size > 8 * 1024 * 1024) { error("El archivo supera 8 MB."); return; }
        const lector = new FileReader();
        lector.onerror = () => error("No se pudo leer el archivo.");
        lector.onload = async () => {
            let nuevo;
            try {
                const o = JSON.parse(String(lector.result));
                nuevo = o && o.datos ? o.datos : o;
            } catch (e) { error("El archivo no es un JSON válido."); return; }
            if (!esEstadoValido(nuevo)) { error("El archivo no tiene la estructura de una copia de SOLAR COST."); return; }
            const ok = await confirmar({
                titulo: "Importar datos", peligro: true, ok: "Reemplazar datos",
                mensaje: "<p>El archivo trae " + nuevo.proyectos.length + " proyecto(s), " + nuevo.costos.length + " costo(s) y " + nuevo.usuarios.length + " usuario(s). <strong>Reemplazará todos los datos actuales</strong> de este navegador.</p>"
            });
            el.value = "";
            if (!ok) { return; }
            const yo = usuarioActual();
            S = completarEstado(nuevo);
            if (!S.usuarios.some((u) => u.id === yo.id && u.activo && u.rol === "admin")) {
                // El archivo no incluye al usuario actual como administrador: se conserva la sesión como administrador importado o se cierra
                const admin = S.usuarios.find((u) => u.activo && u.rol === "admin");
                if (!admin) { S.usuarios.push({ id: yo.id, nombre: yo.nombre, correo: yo.correo, clave: yo.clave, rol: "admin", activo: true }); }
            }
            auditar("Sistema", "importar", "Importación de datos", "Crear", "Importación", "—", "Datos importados desde «" + archivo.name + "»");
            guardar();
            if (!usuarioActual()) { aviso("Datos importados. Vuelve a iniciar sesión.", "aviso"); cerrarSesionYMostrarAcceso(); return; }
            construirMenu();
            pintarUsuario();
            refrescar();
            aviso("Datos importados correctamente.");
        };
        lector.readAsText(archivo);
    };

    ACCIONES.restablecerDemo = async () => {
        if (!(await confirmar({ titulo: "Restablecer demostración", peligro: true, ok: "Restablecer", mensaje: "<p>Se reemplazarán todos los datos por el caso demostrativo del anteproyecto (instalación residencial de 5,5 kWp y datos de apoyo). <strong>Se perderán los cambios y el registro de auditoría actual.</strong></p>" }))) { return; }
        const yoId = usuarioActual().id;
        S = crearDatosDemo();
        if (!S.usuarios.some((u) => u.id === yoId)) { cerrarSesionYMostrarAcceso(); guardar(); return; }
        auditar("Sistema", "demo", "Datos de demostración", "Modificar", "Restablecimiento", "Datos anteriores", "Caso demostrativo de 5,5 kWp");
        ui.costos = { q: "", proyecto: "", centro: "", categoria: "", estado: "activo", desde: "", hasta: "" };
        guardar();
        navegar("admin");
        refrescar();
        aviso("Datos de demostración restablecidos.");
    };

    ACCIONES.vaciarDatos = async () => {
        if (!(await confirmar({ titulo: "Empezar sin datos", peligro: true, ok: "Vaciar datos", mensaje: "<p>Se eliminarán proyectos, costos, presupuestos, bolsas de indirectos, solicitudes y respuestas del cuestionario. Se conservan usuarios, centros de costo, categorías y configuración. <strong>La auditoría se reinicia.</strong></p>" }))) { return; }
        S.proyectos = []; S.costos = []; S.presupuestos = []; S.bolsas = []; S.soporte = []; S.cuestionarios = [];
        S.contadores = { proyecto: 0 };
        S.auditoria = [];
        auditar("Sistema", "vaciar", "Datos de trabajo", "Eliminar", "Datos de proyectos y costos", "Datos anteriores", "Sin proyectos ni costos");
        guardar();
        refrescar();
        aviso("Listo: puedes empezar a registrar tus propios proyectos.");
    };

    /* ---------------------------------------------------------------- CASOS DE PRUEBA (TABLA 7 DEL ANTEPROYECTO) */
    function estadoDePrueba() {
        const E = JSON.parse(JSON.stringify(crearDatosDemo()));
        E.proyectos = [{ id: "t1", codigo: "T-001", nombre: "Caso de prueba 5,5 kWp", cliente: "Prueba", estado: "En ejecución", presupuestoInicial: 0, precioVenta: 13000000, limiteAlerta: null }];
        E.presupuestos = []; E.costos = []; E.bolsas = [];
        E.config.limiteDesviacion = 5;
        return E;
    }

    const cerca = (a, b, tol) => Math.abs(a - b) <= (tol === undefined ? 0.005 : tol);

    function ejecutarPruebas() {
        const resultados = [];
        const anotar = (n, entrada, esperado, obtenido, ok) => resultados.push({ n, entrada, esperado, obtenido, ok });
        const TABLA5 = [["ct1", 4200000], ["ct2", 2300000], ["ct3", 950000], ["ct4", 650000], ["ct5", 900000], ["ct6", 350000], ["ct7", 400000]];

        // 1. Suma por categorías
        let E = estadoDePrueba();
        TABLA5.forEach((l) => E.presupuestos.push({ id: "x" + l[0], proyectoId: "t1", categoriaId: l[0], valor: l[1] }));
        const total1 = Motor.presupuestoTotal(E, E.proyectos[0]);
        anotar("1", "Siete conceptos de costo del caso demostrativo.", "Costo total presupuestado de $9.750.000.", "Total calculado: " + fmtM(total1), total1 === 9750000);

        // 2. Utilidad y margen
        const r2 = Motor.resumen(E, E.proyectos[0]);
        anotar("2", "Precio de venta de $13.000.000 y costo de $9.750.000.", "Utilidad de $3.250.000 y margen de 25 %.", "Utilidad " + fmtM(r2.utilPpto) + " · margen " + fmtP(r2.margenPpto), r2.utilPpto === 3250000 && cerca(r2.margenPpto, 25));

        // 3. Distribución por horas
        const d3 = Motor.distribucion({ valor: 1200000, baseTotal: 60, asignaciones: [{ proyectoId: "t1", cantidad: 20 }] });
        anotar("3", "Costo indirecto de $1.200.000 y 20 de 60 horas.", "Asignación de $400.000 (33,33 %).", "Asignación " + fmtM(d3.filas[0].valor) + " (" + fmtP(d3.filas[0].pct) + ") · " + d3.filas[0].formula, d3.filas[0].valor === 400000 && cerca(d3.filas[0].pct, 33.33));

        // 4. Desviación y alertas
        E.bolsas.push({ id: "bt", nombre: "Supervisión", periodo: "2026-11", valor: 1200000, baseNombre: "Horas", baseUnidad: "h", baseTotal: 60, documentacion: "prueba", centroId: "cc5", categoriaId: "ct7", asignaciones: [{ proyectoId: "t1", cantidad: 20 }], aplicada: true });
        [["ct1", 4200000], ["ct2", 2300000], ["ct3", 1050000], ["ct4", 700000], ["ct5", 1200000], ["ct6", 550000]].forEach((l, i) => {
            E.costos.push({ id: "k" + i, fecha: "2026-11-05", proyectoId: "t1", centroId: "cc1", categoriaId: l[0], descripcion: "Costo " + l[0], cantidad: 1, valorUnitario: l[1], valorTotal: l[1], proveedor: "P" + i, soporte: "S" + i, estado: "activo" });
        });
        const r4 = Motor.resumen(E, E.proyectos[0]);
        const conAlerta = r4.alertas.some((a) => a.nivel === "critica" && /desviación/i.test(a.texto));
        E.config.limiteDesviacion = 10;
        const sinAlerta = !Motor.resumen(E, E.proyectos[0]).alertas.some((a) => a.nivel === "critica" && /desviación/i.test(a.texto));
        E.config.limiteDesviacion = 5;
        anotar("4", "Presupuesto de $9.750.000 y costo real de $10.400.000.", "Desviación de $650.000 (6,67 %) y alerta si el límite configurado es menor.",
            "Real " + fmtM(r4.real) + " · desviación " + fmtMSigno(r4.desv) + " (" + fmtP(r4.desvPct, true) + "). Con límite 5 %: " + (conAlerta ? "alerta" : "sin alerta") + "; con límite 10 %: " + (sinAlerta ? "sin alerta" : "alerta"),
            r4.real === 10400000 && r4.desv === 650000 && cerca(r4.desvPct, 6.67) && conAlerta && sinAlerta);

        // 4b. Utilidad real del caso
        anotar("4b", "Caso demostrativo con costo real de $10.400.000.", "Utilidad real de $2.600.000 y margen de 20 %.", "Utilidad " + fmtM(r4.utilidad) + " · margen " + fmtP(r4.margen), r4.utilidad === 2600000 && cerca(r4.margen, 20));

        // 5. Duplicados en centros distintos
        const duplicado = { fecha: "2026-11-05", proyectoId: "t1", centroId: "cc2", categoriaId: "ct1", descripcion: "costo ct1", cantidad: 1, valorUnitario: 4200000, valorTotal: 4200000, proveedor: "p0", soporte: "" };
        const hallado = Motor.buscarDuplicado(E, duplicado);
        const antes = Motor.resumen(E, E.proyectos[0]).real;
        // El registro duplicado no se agrega (bloqueado) y, si existiera, al excluirlo no suma dos veces
        const copia = Object.assign({ id: "dup", estado: "activo" }, duplicado);
        E.costos.push(copia);
        const grupos = Motor.gruposDuplicados(E).length;
        const conDup = Motor.resumen(E, E.proyectos[0]).real;
        copia.estado = "excluido";
        const sinDup = Motor.resumen(E, E.proyectos[0]).real;
        anotar("5", "Un mismo costo registrado dos veces en centros distintos.", "El sistema avisa y no lo suma dos veces.",
            "Aviso al registrar: " + (hallado.probable ? "sí" : "no") + " · grupos duplicados: " + grupos + " · total sin excluir " + fmtM(conDup) + ", excluido " + fmtM(sinDup),
            !!hallado.probable && grupos === 1 && sinDup === antes && conDup === antes + 4200000);

        // 6. Reparto completo sin diferencias de redondeo
        const d6 = Motor.distribucion({ valor: 1000000, baseTotal: 3, asignaciones: [{ proyectoId: "a", cantidad: 1 }, { proyectoId: "b", cantidad: 1 }, { proyectoId: "c", cantidad: 1 }] });
        const s6 = suma(d6.filas, (f) => f.valor);
        anotar("6", "Bolsa de $1.000.000 repartida en 3 partes iguales.", "La suma de lo asignado es exactamente $1.000.000.", "Suma asignada: " + fmtM(s6), s6 === 1000000);

        // Comprobaciones sobre los datos que hay cargados en el navegador
        const recon = S.bolsas.every((b) => { const d = Motor.distribucion(b); return suma(d.filas, (f) => f.valor) + d.sinAsignar.valor === num(b.valor); });
        anotar("7", "Todas las bolsas de indirectos cargadas en la aplicación.", "Lo asignado a proyectos + lo no asignado = valor de la bolsa.", S.bolsas.length + " bolsa(s) revisadas", recon);

        const porProyecto = suma(S.proyectos, (p) => Motor.resumen(S, p).real);
        const porCentro = suma(Informes.centros(S, "").filas, (f) => f[4]);
        anotar("8", "Costo real de todos los proyectos frente al acumulado por centro de costo.", "Ambos totales coinciden (cada costo se cuenta una sola vez).", "Proyectos " + fmtM(porProyecto) + " · centros " + fmtM(porCentro), porProyecto === porCentro);

        const caso = S.proyectos.find((p) => p.id === "p1");
        if (caso) {
            const r = Motor.resumen(S, caso);
            const igual = r.presupuesto === 9750000 && r.real === 10400000 && r.desv === 650000 && r.indirecto === 400000 && r.utilidad === 2600000;
            anotar("9", "Caso demostrativo cargado en la aplicación (si no se ha modificado).", "Presupuesto $9.750.000, real $10.400.000, desviación +$650.000, indirecto $400.000, utilidad $2.600.000.", "Presupuesto " + fmtM(r.presupuesto) + " · real " + fmtM(r.real) + " · desviación " + fmtMSigno(r.desv) + " · utilidad " + fmtM(r.utilidad), igual ? true : null);
        }
        const a1 = calcularCosto(2, 1000000, 19, true), a2 = calcularCosto(2, 1000000, 19, false), a3 = calcularCosto(3, 333333.33, 19, false);
        anotar("10", "Compra de 2 unidades a $1.000.000 sin IVA, con IVA 19 % descontable.", "Factura $2.380.000; costo del proyecto $2.000.000 (el IVA de $380.000 no es costo).", "Factura " + fmtM(a1.factura) + " · costo " + fmtM(a1.total), a1.factura === 2380000 && a1.total === 2000000 && a1.iva === 380000);
        anotar("11", "La misma compra con IVA NO descontable.", "El costo del proyecto es $2.380.000.", "Costo " + fmtM(a2.total), a2.total === 2380000);
        anotar("12", "3 unidades a $333.333,33 con IVA 19 % no descontable (redondeo al peso por línea).", "Base $1.000.000, IVA $190.000, costo $1.190.000.", "Base " + fmtM(a3.base) + " · IVA " + fmtM(a3.iva) + " · costo " + fmtM(a3.total), a3.base === 1000000 && a3.iva === 190000 && a3.total === 1190000);
        return resultados;
    }

    VISTAS.pruebas = {
        titulo: "Casos de prueba",
        perm: "ver.finanzas",
        html() {
            const res = ui.pruebas.resultados || (ui.pruebas.resultados = ejecutarPruebas());
            const ok = res.filter((r) => r.ok === true).length;
            const fallas = res.filter((r) => r.ok === false).length;
            return cabecera("Casos de prueba", "Verifican que los cálculos del sistema coincidan con los cálculos manuales del anteproyecto (Tabla 7) y que los datos cargados sean consistentes.",
                '<button type="button" class="btn btn-primario" data-accion="correrPruebas">Ejecutar de nuevo</button>') +
                '<div class="alertas"><div class="alerta ' + (fallas ? "critica" : "ok") + '" role="status">' + (fallas ? "⛔ " + fallas + " prueba(s) no coinciden." : "✔ " + ok + " de " + res.length + " pruebas coinciden con el resultado esperado.") + "</div></div>" +
                '<div class="tabla-wrap"><table><thead><tr><th>N.º</th><th>Datos de entrada</th><th>Resultado esperado</th><th>Resultado obtenido</th><th>Estado</th></tr></thead><tbody>' +
                res.map((r) => "<tr><td>" + esc(r.n) + "</td><td>" + esc(r.entrada) + "</td><td>" + esc(r.esperado) + "</td><td>" + esc(r.obtenido) + "</td><td>" + (r.ok === true ? '<span class="badge finalizado">✔ Coincide</span>' : r.ok === false ? '<span class="badge rojo">✖ No coincide</span>' : '<span class="badge pausado">Datos modificados</span>') + "</td></tr>").join("") + "</tbody></table></div>" +
                '<p class="ayuda" style="margin-top:10px">Las pruebas 1 a 6 usan datos propios y no dependen de lo que hayas registrado. Las pruebas 7 a 9 revisan los datos actuales.</p>';
        }
    };

    ACCIONES.correrPruebas = () => { ui.pruebas.resultados = ejecutarPruebas(); refrescar(); aviso("Pruebas ejecutadas."); };

    /* ======================================================================
       9. ARRANQUE: acceso, tema, menú, eventos globales
    ====================================================================== */

    function pintarUsuario() {
        const u = usuarioActual();
        if (!u) { return; }
        $("#chipUsuario").innerHTML = esc(u.nombre) + "<small>" + esc(ROLES[u.rol]) + "</small>";
        $("#btnRapido").hidden = !can("costos.escribir");
    }

    function mostrarAcceso() {
        $("#app").hidden = true;
        $("#acceso").hidden = false;
        document.title = "Ingresar | SOLAR COST";
        const demos = S.usuarios.filter((u) => u.activo && u.clave === CLAVE_DEMO);
        $("#accRoles").innerHTML = demos.map((u) => '<button type="button" data-accion="usarDemo" data-correo="' + esc(u.correo) + '">' + esc(ROLES[u.rol]) + "<small>" + esc(u.correo) + "</small></button>").join("") || '<small>No hay usuarios con la contraseña de demostración. Restablece los datos desde un usuario administrador.</small>';
        const correo = $("#accCorreo");
        if (correo) { correo.focus(); }
    }

    function mostrarApp() {
        $("#acceso").hidden = true;
        $("#app").hidden = false;
        construirMenu();
        pintarUsuario();
        abrirMenu(false);
        const h = rutaMem || location.hash;
        if (!h || h === "#") { navegar("inicio"); } else { render({ foco: false }); }
    }

    function cerrarSesionYMostrarAcceso() {
        cerrarSesion();
        while (pilaModales.length) { pilaModales[pilaModales.length - 1].cerrar(); }
        rutaMem = "";
        try { history.replaceState(null, "", location.pathname + location.search); } catch (e) { /* sin acceso al historial */ }
        mostrarAcceso();
    }

    ACCIONES.usarDemo = (el) => {
        $("#accCorreo").value = el.dataset.correo;
        $("#accClave").value = CLAVE_DEMO;
        $("#accClave").focus();
    };

    function intentarAcceso(form) {
        const correo = $("#accCorreo").value.trim();
        const clave = $("#accClave").value;
        $("#accError").textContent = "";
        const okCorreo = mostrarError(form, "accCorreo", /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(correo) ? "" : "Escribe un correo válido, por ejemplo admin@solarcost.demo.");
        const okClave = mostrarError(form, "accClave", clave ? "" : "Escribe tu contraseña.");
        if (!okCorreo) { $("#accCorreo").focus(); return; }
        if (!okClave) { $("#accClave").focus(); return; }
        const u = S.usuarios.find((x) => norm(x.correo) === norm(correo));
        if (!u || u.clave !== clave) {
            $("#accError").textContent = "Correo o contraseña incorrectos.";
            return;
        }
        if (!u.activo) {
            $("#accError").textContent = "Este usuario está inactivo. Pide al administrador que lo active.";
            return;
        }
        iniciarSesion(u);
        form.reset();
        mostrarApp();
        aviso("Bienvenido, " + u.nombre + ".");
    }

    /* ---- Tema claro / oscuro persistente ---- */
    function aplicarTema(tema) {
        const raiz = document.documentElement;
        const boton = $("#btnTema");
        if (tema === "oscuro") {
            raiz.setAttribute("data-tema", "oscuro");
            if (boton) { boton.textContent = "☀️"; }
        } else {
            raiz.removeAttribute("data-tema");
            if (boton) { boton.textContent = "🌙"; }
        }
    }

    function iniciarTema() {
        const guardado = leerAlmacen(CLAVE_TEMA);
        const prefiere = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
        aplicarTema(guardado || (prefiere ? "oscuro" : "claro"));
        $("#btnTema").addEventListener("click", () => {
            const nuevo = document.documentElement.getAttribute("data-tema") === "oscuro" ? "claro" : "oscuro";
            aplicarTema(nuevo);
            escribirAlmacen(CLAVE_TEMA, nuevo);
        });
    }

    /* ---- Eventos globales (delegación) ---- */
    function ejecutar(fn, elemento, evento) {
        try {
            const r = fn(elemento, evento);
            if (r && typeof r.catch === "function") { r.catch(errorInterno); }
        } catch (e) {
            errorInterno(e);
        }
    }

    function errorInterno(e) {
        console.error(e);
        aviso("Ocurrió un error inesperado: " + (e && e.message ? e.message : e), "error");
    }

    function iniciarEventos() {
        // Los botones «enviar» se atienden con el clic, sin depender del envío nativo del formulario
        // (algunas vistas previas bloquean los formularios y dejarían los botones sin acción).
        document.addEventListener("click", (e) => {
            const boton = e.target.closest('button[type="submit"]');
            const f = boton ? boton.form : null;
            if (!f) { return; }
            if (f.id === "formAcceso") {
                e.preventDefault();
                intentarAcceso(f);
            } else if (f.dataset && f.dataset.form && FORMS[f.dataset.form]) {
                e.preventDefault();
                ejecutar(FORMS[f.dataset.form], f, e);
            }
        });

        document.addEventListener("click", (e) => {
            const cierre = e.target.closest("[data-cerrar-modal]");
            if (cierre) {
                const m = modalDe(cierre);
                if (m) { m.cerrar(); }
            }
            const a = e.target.closest("[data-accion]");
            if (a && ACCIONES[a.dataset.accion]) { ejecutar(ACCIONES[a.dataset.accion], a, e); }
        });

        document.addEventListener("submit", (e) => {
            const f = e.target;
            const nombre = f.dataset ? f.dataset.form : "";
            if (nombre && FORMS[nombre]) {
                e.preventDefault();
                ejecutar(FORMS[nombre], f, e);
            }
        });

        document.addEventListener("input", (e) => {
            const el = e.target;
            if (el.dataset && el.dataset.filtro && FILTROS[el.dataset.filtro]) { ejecutar(FILTROS[el.dataset.filtro], el, e); }
            const f = el.form;
            if (el.classList && el.classList.contains("invalido") && f && f._reglas && f._reglas[el.id]) {
                mostrarError(f, el.id, f._reglas[el.id](valorCampo(el), el, f));
            }
        });

        document.addEventListener("change", (e) => {
            const el = e.target;
            if (el.dataset && el.dataset.cambio && CAMBIOS[el.dataset.cambio]) { ejecutar(CAMBIOS[el.dataset.cambio], el, e); }
            if (el.type === "radio" || el.type === "checkbox") {
                const er = document.getElementById("er-" + el.name);
                if (er) { er.textContent = ""; }
            }
        });

        document.addEventListener("focusout", (e) => {
            const el = e.target;
            const f = el.form;
            if (f && f._reglas && el.id && f._reglas[el.id]) {
                mostrarError(f, el.id, f._reglas[el.id](valorCampo(el), el, f));
            }
        });

        document.addEventListener("keydown", (e) => {
            if (e.key === "Escape") {
                if (pilaModales.length) {
                    pilaModales[pilaModales.length - 1].cerrar();
                } else {
                    abrirMenu(false);
                }
                return;
            }
            if (e.key === "Tab" && pilaModales.length) {
                const caja = pilaModales[pilaModales.length - 1].el;
                const foco = $$("a[href], button:not([disabled]), input:not([disabled]):not([type=hidden]), select:not([disabled]), textarea:not([disabled])", caja).filter((x) => x.offsetParent !== null);
                if (!foco.length) { return; }
                const primero = foco[0];
                const ultimo = foco[foco.length - 1];
                if (e.shiftKey && document.activeElement === primero) { e.preventDefault(); ultimo.focus(); }
                else if (!e.shiftKey && document.activeElement === ultimo) { e.preventDefault(); primero.focus(); }
                else if (!caja.contains(document.activeElement)) { e.preventDefault(); primero.focus(); }
            }
        });

        document.addEventListener("click", (e) => {
            const enlace = e.target.closest('a[href^="#/"]');
            if (enlace && !e.defaultPrevented && !e.ctrlKey && !e.metaKey && e.button === 0) {
                e.preventDefault();
                irA(enlace.getAttribute("href"));
            }
        });

        window.addEventListener("popstate", () => {
            rutaMem = "";
            if (usuarioActual()) { render({ foco: true }); }
        });

        window.addEventListener("hashchange", () => {
            rutaMem = "";
            abrirMenu(false);
            if (usuarioActual()) { render({ foco: true }); }
        });

        window.addEventListener("resize", () => { if (window.innerWidth > 900) { abrirMenu(false); } });

        window.addEventListener("scroll", () => $("#btnSubir").classList.toggle("visible", window.scrollY > 500), { passive: true });
        $("#btnSubir").addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));

        $("#btnMenu").addEventListener("click", () => abrirMenu(!$("#menu").classList.contains("abierto")));
        $("#velo").addEventListener("click", () => abrirMenu(false));
        $("#menu").addEventListener("click", (e) => { if (e.target.closest("a")) { abrirMenu(false); } });

        $("#btnSalir").addEventListener("click", () => {
            cerrarSesionYMostrarAcceso();
            aviso("Sesión cerrada.");
        });

        $("#formAcceso").addEventListener("submit", (e) => {
            e.preventDefault();
            intentarAcceso(e.target);
        });

        // Sincroniza varias pestañas abiertas
        window.addEventListener("storage", (e) => {
            if (e.key === CLAVE_DATOS && e.newValue) {
                try {
                    const o = JSON.parse(e.newValue);
                    if (esEstadoValido(o)) {
                        S = completarEstado(o);
                        ui.pruebas.resultados = null;
                        if (usuarioActual()) { construirMenu(); pintarUsuario(); refrescar(); } else if (sesion) { cerrarSesionYMostrarAcceso(); }
                    }
                } catch (err) { /* se ignora un valor dañado */ }
            }
            if (e.key === CLAVE_SESION && !e.newValue && sesion) {
                sesion = null;
                cerrarSesionYMostrarAcceso();
            }
        });
    }

    function iniciar() {
        const carga = document.getElementById("cargando");
        try {
            arrancar();
            if (carga) { carga.remove(); }
        } catch (e) {
            console.error(e);
            if (carga) { carga.innerHTML = "<strong>No se pudo iniciar SOLAR COST.</strong><br>Detalle técnico: " + esc(e && e.message ? e.message : e) + "<br>Prueba abrir el archivo en Chrome o Edge actualizado."; }
        }
    }

    function arrancar() {
        S = cargarEstado();
        if (!leerAlmacen(CLAVE_DATOS)) { guardar(); }
        iniciarTema();
        iniciarEventos();
        const guardada = leerSesion();
        sesion = guardada;
        if (usuarioActual()) { mostrarApp(); } else { sesion = null; mostrarAcceso(); }
    }

    // Ganchos de solo lectura para revisar los cálculos desde la consola del navegador
    window.SolarCost = { calcularCosto, Motor, Informes, ejecutarPruebas, estado: () => S };

    iniciar();

})();
