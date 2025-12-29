// ============================
// FORM-LOGIC.JS
// Versión optimizada para Excel en SharePoint
// ============================

// ============================
// VARIABLES GLOBALES
// ============================
let registroEnEdicion = null;
let registrosPeriodo = [];

// ============================
// INICIALIZACIÓN
// ============================
document.addEventListener("DOMContentLoaded", () => {
    initTabs();
    initTab1Handlers();
    initTab2Handlers();
    initValidations();
    enhanceUX();
    console.log("✅ Aplicación inicializada correctamente");
    console.log("📊 Modo: Excel en SharePoint");
});

// ============================
// SISTEMA DE PESTAÑAS
// ============================
function initTabs() {
    const tabButtons = document.querySelectorAll(".tab-button");
    
    tabButtons.forEach(btn => {
        btn.addEventListener("click", () => {
            // Desactivar todas las pestañas
            document.querySelectorAll(".tab-button").forEach(b => {
                b.classList.remove("active");
                b.setAttribute("aria-selected", "false");
            });
            
            // Activar pestaña clickeada
            btn.classList.add("active");
            btn.setAttribute("aria-selected", "true");

            // Ocultar todos los paneles
            document.querySelectorAll(".tab-pane").forEach(p => {
                p.classList.remove("active");
            });
            
            // Mostrar panel correspondiente
            const target = document.getElementById(btn.dataset.tab);
            if (target) {
                target.classList.add("active");
            }
            
            console.log(`📂 Pestaña activa: ${btn.dataset.tab}`);
        });
    });
}

// ============================
// TAB 1 - CREAR ORDEN DE COMPRA
// ============================
function initTab1Handlers() {
    const form = document.getElementById("ordenCompraForm");
    const btnRegistrar = document.getElementById("btnRegistrar");
    const btnLimpiar = document.getElementById("btnLimpiar");

    if (!form || !btnRegistrar || !btnLimpiar) {
        console.warn("⚠️ Elementos del TAB 1 no encontrados");
        return;
    }

    // Botón Registrar
    btnRegistrar.addEventListener("click", async () => {
        await handleEnviarTab1(form, btnRegistrar);
    });

    // Botón Limpiar
    btnLimpiar.addEventListener("click", () => {
        limpiarFormularioTab1(form);
    });

    console.log("✅ TAB 1 inicializado");
}

// Limpiar formulario TAB 1
function limpiarFormularioTab1(form) {
    form.reset();
    
    const estado = document.getElementById("estadoEnvio");
    if (estado) {
        estado.innerText = "";
        estado.className = "estado-envio";
    }
    
    // Quitar validaciones visuales
    form.querySelectorAll('[required]').forEach(quitarResaltadoCampo);
    
    console.log("🧹 Formulario TAB 1 limpiado");
}

// Validar y enviar TAB 1
async function handleEnviarTab1(form, boton) {
    const estado = document.getElementById("estadoEnvio");

    // Limpiar validaciones previas
    form.querySelectorAll('[required]').forEach(quitarResaltadoCampo);

    // Validar formulario
    if (!validarFormulario(form)) {
        estado.innerText = "❌ Por favor complete todos los campos obligatorios correctamente.";
        estado.className = "estado-envio error";
        
        const primerInvalido = form.querySelector('[required]:invalid, [required][style*="border-color: rgb(220, 53, 69)"]');
        if (primerInvalido) {
            primerInvalido.scrollIntoView({ behavior: 'smooth', block: 'center' });
            primerInvalido.focus();
        }
        return;
    }

    // Recopilar datos
    const payload = {
        "ordenCompra": document.getElementById("ordenCompra").value.trim(),
        "zona": document.getElementById("zona").value.trim(),
        "nit": document.getElementById("nit").value.trim(),
        "territorial": document.getElementById("territorial").value,
        "fechaInicio": document.getElementById("fechaInicio").value,
        "fechaTerminacion": document.getElementById("fechaTerminacion").value,
        "objeto": document.getElementById("objeto").value.trim(),
        "proveedor": document.getElementById("proveedor").value.trim(),
        "supervisor": document.getElementById("supervisor").value.trim(),
        "apoyoSupervision": document.getElementById("apoyoSupervision").value.trim(),
        "linkColombiaCompra": document.getElementById("linkColombiaCompra").value.trim(),
        "periodoSelect": document.getElementById("periodoSelect").value
    };

    console.log("📤 TAB 1 - Enviando payload:", payload);

    // Deshabilitar botón y mostrar cargando
    boton.disabled = true;
    const originalText = boton.innerText;
    boton.innerText = "Enviando...";
    estado.innerText = "⏳ Enviando información...";
    estado.className = "estado-envio cargando";

    try {
        // Llamar a Power Automate
        const result = await PowerAutomate.crearOrdenCompra(payload);
        
        console.log("✅ Respuesta del servidor:", result);
        
        estado.innerText = "✔ Registro enviado correctamente.";
        estado.className = "estado-envio exito";
        
        // Limpiar formulario después de 2 segundos
        setTimeout(() => {
            limpiarFormularioTab1(form);
        }, 2000);

    } catch (err) {
        console.error("❌ Error enviando datos:", err);
        estado.innerText = `❌ Error: ${err.message}`;
        estado.className = "estado-envio error";
    } finally {
        boton.disabled = false;
        boton.innerText = originalText;
    }
}

// ============================
// TAB 2 - EDITAR/ELIMINAR
// ============================
function initTab2Handlers() {
    const periodoSelect = document.getElementById("periodoSelectTab2");
    const apoyoSelect = document.getElementById("apoyoSelectTab2");
    const ordenSelect = document.getElementById("ordenCompraSelectTab2");
    const btnActualizar = document.getElementById("btnActualizar");
    const btnEliminar = document.getElementById("btnEliminar");
    const btnLimpiar = document.getElementById("btnLimpiarTab2");

    if (!periodoSelect || !apoyoSelect || !ordenSelect) {
        console.warn("⚠️ Elementos del TAB 2 no encontrados");
        return;
    }

    // Evento 1: Cambio de Período
    periodoSelect.addEventListener("change", onCambioPeriodoTab2);

    // Evento 2: Cambio de Apoyo a la Supervisión
    apoyoSelect.addEventListener("change", onCambioApoyoTab2);

    // Evento 3: Cambio de Orden de Compra
    ordenSelect.addEventListener("change", onCambioOrdenTab2);

    // Botones
    if (btnActualizar) btnActualizar.addEventListener("click", handleActualizarTab2);
    if (btnEliminar) btnEliminar.addEventListener("click", handleEliminarTab2);
    if (btnLimpiar) btnLimpiar.addEventListener("click", limpiarFormularioTab2);

    console.log("✅ TAB 2 inicializado");
}

// 1. Cuando cambia el período
async function onCambioPeriodoTab2() {
    const periodoSelect = document.getElementById("periodoSelectTab2");
    const apoyoSelect = document.getElementById("apoyoSelectTab2");
    const ordenSelect = document.getElementById("ordenCompraSelectTab2");
    const estado = document.getElementById("estadoTab2");
    const periodo = periodoSelect.value;

    // Resetear selects dependientes
    apoyoSelect.innerHTML = `<option value="">Cargando apoyos...</option>`;
    apoyoSelect.disabled = true;
    ordenSelect.innerHTML = `<option value="">Primero selecciona período y apoyo</option>`;
    ordenSelect.disabled = true;
    limpiarFormularioTab2();

    if (!periodo) {
        apoyoSelect.innerHTML = `<option value="">Primero selecciona un período</option>`;
        return;
    }

    console.log("🔄 Cargando registros para período:", periodo);

    try {
        // Obtener registros desde Power Automate
        registrosPeriodo = await PowerAutomate.obtenerRegistrosPorPeriodo(periodo);

        if (registrosPeriodo.length === 0) {
            apoyoSelect.innerHTML = `<option value="">No hay registros para este período</option>`;
            estado.innerText = "⚠️ No se encontraron registros";
            estado.className = "estado-envio error";
            return;
        }

        console.log(`📊 ${registrosPeriodo.length} registros obtenidos del Excel`);

        // Extraer lista única de "Apoyo a la Supervisión"
        const apoyosUnicos = [...new Set(
            registrosPeriodo
                .map(reg => reg["APOYO A LA SUPERVISION"])
                .filter(apoyo => apoyo && apoyo.trim() !== "")
        )].sort();

        console.log("📋 Apoyos únicos encontrados:", apoyosUnicos);

        if (apoyosUnicos.length === 0) {
            apoyoSelect.innerHTML = `<option value="">No hay apoyos registrados</option>`;
            estado.innerText = "⚠️ No hay apoyos a la supervisión";
            estado.className = "estado-envio error";
            return;
        }

        // Llenar select de apoyo
        apoyoSelect.innerHTML = `<option value="">Seleccione apoyo a la supervisión</option>`;
        apoyosUnicos.forEach(apoyo => {
            const option = document.createElement("option");
            option.value = apoyo;
            option.textContent = apoyo;
            apoyoSelect.appendChild(option);
        });

        apoyoSelect.disabled = false;
        estado.innerText = "";
        estado.className = "estado-envio";

    } catch (error) {
        console.error("❌ Error al cargar período:", error);
        estado.innerText = `❌ Error: ${error.message}`;
        estado.className = "estado-envio error";
    }
}

// 2. Cuando cambia apoyo a la supervisión
function onCambioApoyoTab2() {
    const apoyoSelect = document.getElementById("apoyoSelectTab2");
    const ordenSelect = document.getElementById("ordenCompraSelectTab2");
    const estado = document.getElementById("estadoTab2");
    const apoyoSeleccionado = apoyoSelect.value;

    // Resetear orden y formulario
    ordenSelect.innerHTML = `<option value="">Seleccione orden de compra</option>`;
    ordenSelect.disabled = true;
    limpiarFormularioTab2();

    if (!apoyoSeleccionado) {
        ordenSelect.innerHTML = `<option value="">Primero selecciona apoyo</option>`;
        return;
    }

    console.log("🔍 Filtrando por apoyo:", apoyoSeleccionado);

    // Filtrar registros por apoyo seleccionado
    const registrosFiltrados = registrosPeriodo.filter(
        reg => reg["APOYO A LA SUPERVISION"] === apoyoSeleccionado
    );

    console.log(`📊 ${registrosFiltrados.length} órdenes encontradas para este apoyo`);

    if (registrosFiltrados.length === 0) {
        ordenSelect.innerHTML = `<option value="">No hay órdenes para este apoyo</option>`;
        estado.innerText = "⚠️ No hay órdenes para este apoyo";
        estado.className = "estado-envio error";
        return;
    }

    // Llenar select de órdenes
    registrosFiltrados.forEach(reg => {
        const oc = reg["ORDEN DE COMPRA"];
        if (oc) {
            const option = document.createElement("option");
            option.value = oc;
            option.textContent = oc;
            ordenSelect.appendChild(option);
        }
    });

    ordenSelect.disabled = false;
    estado.innerText = "";
    estado.className = "estado-envio";
}

// 3. Cuando cambia orden de compra - ✅ OPTIMIZADO PARA EXCEL
function onCambioOrdenTab2() {
    const ordenSelect = document.getElementById("ordenCompraSelectTab2");
    const apoyoSelect = document.getElementById("apoyoSelectTab2");
    const btnActualizar = document.getElementById("btnActualizar");
    const btnEliminar = document.getElementById("btnEliminar");
    const sharePointIdHidden = document.getElementById("sharePointIdHidden");
    const ocSeleccionada = ordenSelect.value;

    if (!ocSeleccionada) {
        limpiarFormularioTab2();
        if (btnActualizar) btnActualizar.disabled = true;
        if (btnEliminar) btnEliminar.disabled = true;
        if (sharePointIdHidden) sharePointIdHidden.value = "";
        return;
    }

    console.log("📝 Orden seleccionada:", ocSeleccionada);

    // Buscar el registro completo
    const apoyoSeleccionado = apoyoSelect.value;
    const registro = registrosPeriodo.find(
        r => r["ORDEN DE COMPRA"] === ocSeleccionada && 
             r["APOYO A LA SUPERVISION"] === apoyoSeleccionado
    );

    if (!registro) {
        console.error("⚠️ No se encontró el registro en el Excel");
        return;
    }

    // ✅ PARA EXCEL: Guardar Orden de Compra (identificador único)
    if (sharePointIdHidden && registro["ORDEN DE COMPRA"]) {
        sharePointIdHidden.value = registro["ORDEN DE COMPRA"];
        console.log("🔑 Orden de Compra guardada (Key):", registro["ORDEN DE COMPRA"]);
    } else {
        console.error("⚠️ No se pudo guardar la Orden de Compra:", { 
            campo: !!sharePointIdHidden, 
            ordenCompra: registro["ORDEN DE COMPRA"] 
        });
    }

    // Guardar registro en edición
    registroEnEdicion = registro;

    // Llenar formulario
    llenarFormularioEdicionTab2(registro);

    // Habilitar botones
    if (btnActualizar) btnActualizar.disabled = false;
    if (btnEliminar) btnEliminar.disabled = false;
}

// Llenar formulario con datos
function llenarFormularioEdicionTab2(registro) {
    console.log("📝 Autocompletando formulario con datos del Excel:", registro);

    document.getElementById("edicionOrdenCompra").value = registro["ORDEN DE COMPRA"] || "";
    document.getElementById("edicionZona").value = registro["ZONAS"] || "";
    document.getElementById("edicionNit").value = registro["NIT"] || "";
    document.getElementById("edicionTerritorial").value = registro["TERRITORIAL"] || "";
    document.getElementById("edicionFechaInicio").value = excelSerialToDate(registro['FECHA DE INICIO']);
    document.getElementById("edicionFechaTerminacion").value = excelSerialToDate(registro['FECHA DE TERMINACION']);
    document.getElementById("edicionObjeto").value = registro["OBJETO"] || "";
    document.getElementById("edicionProveedor").value = registro["PROVEEDOR"] || "";
    document.getElementById("edicionSupervisor").value = registro["SUPERVISOR"] || "";
    document.getElementById("edicionApoyoSupervision").value = registro["APOYO A LA SUPERVISION"] || "";
    document.getElementById("edicionLinkColombiaCompra").value = registro["LINK DE COLOMBIA COMPRA"] || "";

    console.log("✅ Formulario llenado correctamente");
}

// Limpiar formulario TAB 2
function limpiarFormularioTab2() {
    const form = document.getElementById("formularioEdicionTab2");
    const estado = document.getElementById("estadoTab2");
    const btnActualizar = document.getElementById("btnActualizar");
    const btnEliminar = document.getElementById("btnEliminar");
    const sharePointIdHidden = document.getElementById("sharePointIdHidden");

    if (form) form.reset();
    registroEnEdicion = null;
    
    // Limpiar campo oculto
    if (sharePointIdHidden) sharePointIdHidden.value = "";
    
    if (btnActualizar) btnActualizar.disabled = true;
    if (btnEliminar) btnEliminar.disabled = true;
    
    if (estado) {
        estado.innerText = "";
        estado.className = "estado-envio";
    }

    console.log("🧹 Formulario TAB 2 limpiado");
}

// Actualizar registro - ✅ OPTIMIZADO PARA EXCEL
async function handleActualizarTab2() {
    const estado = document.getElementById("estadoTab2");
    const btnActualizar = document.getElementById("btnActualizar");
    const form = document.getElementById("formularioEdicionTab2");
    const sharePointIdHidden = document.getElementById("sharePointIdHidden");

    if (!validarFormulario(form)) {
        estado.innerText = "❌ Por favor completa todos los campos obligatorios";
        estado.className = "estado-envio error";
        return;
    }

    // ✅ PARA EXCEL: Validar que exista la Orden de Compra (Key)
    const ordenCompraKey = sharePointIdHidden ? sharePointIdHidden.value : null;
    
    if (!ordenCompraKey || !registroEnEdicion) {
        estado.innerText = "❌ Error: No se encontró la orden de compra";
        estado.className = "estado-envio error";
        console.error("⚠️ Orden de Compra faltante:", { 
            campoOculto: ordenCompraKey, 
            registroEnEdicion: registroEnEdicion?.["ORDEN DE COMPRA"] 
        });
        return;
    }

    // ✅ PAYLOAD PARA EXCEL (sin campo 'id')
    const payload = {
        "ordenCompra": document.getElementById("edicionOrdenCompra").value.trim(),
        "zona": document.getElementById("edicionZona").value.trim(),
        "nit": document.getElementById("edicionNit").value.trim(),
        "territorial": document.getElementById("edicionTerritorial").value,
        "fechaInicio": document.getElementById("edicionFechaInicio").value,
        "fechaTerminacion": document.getElementById("edicionFechaTerminacion").value,
        "objeto": document.getElementById("edicionObjeto").value.trim(),
        "proveedor": document.getElementById("edicionProveedor").value.trim(),
        "supervisor": document.getElementById("edicionSupervisor").value.trim(),
        "apoyoSupervision": document.getElementById("edicionApoyoSupervision").value.trim(),
        "linkColombiaCompra": document.getElementById("edicionLinkColombiaCompra").value.trim(),
        "periodoSelect": document.getElementById("periodoSelectTab2").value,
        "accion": "EDITAR"
    };

    console.log("📤 TAB 2 - Enviando actualización (Excel):", payload);
    console.log("🔑 Key Column usada:", ordenCompraKey);

    btnActualizar.disabled = true;
    const originalText = btnActualizar.innerText;
    btnActualizar.innerText = "Actualizando...";
    estado.innerText = "⏳ Actualizando registro en Excel...";
    estado.className = "estado-envio cargando";

    try {
        const result = await PowerAutomate.editarOrdenCompra(payload);
        
        console.log("✅ Respuesta actualización:", result);
        
        estado.innerText = "✔ Registro actualizado correctamente en Excel";
        estado.className = "estado-envio exito";

        setTimeout(() => {
            onCambioPeriodoTab2();
            estado.innerText = "";
        }, 2000);

    } catch (err) {
        console.error("❌ Error actualizando:", err);
        estado.innerText = `❌ Error: ${err.message}`;
        estado.className = "estado-envio error";
    } finally {
        btnActualizar.disabled = false;
        btnActualizar.innerText = originalText;
    }
}

// Eliminar registro - ✅ OPTIMIZADO PARA EXCEL
async function handleEliminarTab2() {
    const estado = document.getElementById("estadoTab2");
    const btnEliminar = document.getElementById("btnEliminar");
    const ordenCompra = document.getElementById("edicionOrdenCompra").value;
    const sharePointIdHidden = document.getElementById("sharePointIdHidden");

    // ✅ PARA EXCEL: Validar que exista la Orden de Compra (Key)
    const ordenCompraKey = sharePointIdHidden ? sharePointIdHidden.value : null;
    
    if (!ordenCompraKey || !registroEnEdicion) {
        estado.innerText = "❌ Error: No se encontró la orden de compra";
        estado.className = "estado-envio error";
        console.error("⚠️ Orden de Compra faltante:", { 
            campoOculto: ordenCompraKey, 
            registroEnEdicion: registroEnEdicion?.["ORDEN DE COMPRA"] 
        });
        return;
    }

    if (!confirm(`⚠️ ¿Seguro que deseas ELIMINAR la orden: ${ordenCompra}?\n\nEsta acción NO SE PUEDE DESHACER`)) {
        return;
    }

    // ✅ PAYLOAD PARA EXCEL (sin campo 'id')
    const payload = {
        "ordenCompra": ordenCompra,
        "accion": "ELIMINAR"
    };

    console.log("📤 TAB 2 - Enviando eliminación (Excel):", payload);
    console.log("🔑 Key Column usada:", ordenCompraKey);

    btnEliminar.disabled = true;
    const originalText = btnEliminar.innerText;
    btnEliminar.innerText = "Eliminando...";
    estado.innerText = "⏳ Eliminando registro del Excel...";
    estado.className = "estado-envio cargando";

    try {
        const result = await PowerAutomate.eliminarOrdenCompra(payload);
        
        console.log("✅ Respuesta eliminación:", result);
        
        estado.innerText = "✔ Registro eliminado correctamente del Excel";
        estado.className = "estado-envio exito";

        setTimeout(() => {
            limpiarFormularioTab2();
            onCambioPeriodoTab2();
            estado.innerText = "";
        }, 2000);

    } catch (err) {
        console.error("❌ Error eliminando:", err);
        estado.innerText = `❌ Error: ${err.message}`;
        estado.className = "estado-envio error";
    } finally {
        btnEliminar.disabled = false;
        btnEliminar.innerText = originalText;
    }
}

// ============================
// VALIDACIONES
// ============================
function initValidations() {
    // NIT solo números
    const nitInputs = document.querySelectorAll("#nit, #edicionNit");
    nitInputs.forEach(input => {
        if (input) {
            input.addEventListener("input", function () {
                this.value = this.value.replace(/[^0-9]/g, "");
            });
        }
    });

    // Validación de fechas - TAB 1
    const fechaInicio = document.getElementById("fechaInicio");
    const fechaTerm = document.getElementById("fechaTerminacion");

    if (fechaInicio && fechaTerm) {
        fechaInicio.addEventListener("change", function () {
            if (fechaTerm.value && new Date(this.value) > new Date(fechaTerm.value)) {
                alert("La fecha de inicio no puede ser posterior a la fecha de terminación");
                this.value = "";
            }
        });

        fechaTerm.addEventListener("change", function () {
            if (fechaInicio.value && new Date(this.value) < new Date(fechaInicio.value)) {
                alert("La fecha de terminación no puede ser anterior a la fecha de inicio");
                this.value = "";
            }
        });
    }

    // Validación de fechas - TAB 2
    const edicionFechaInicio = document.getElementById("edicionFechaInicio");
    const edicionFechaTerm = document.getElementById("edicionFechaTerminacion");

    if (edicionFechaInicio && edicionFechaTerm) {
        edicionFechaInicio.addEventListener("change", function () {
            if (edicionFechaTerm.value && new Date(this.value) > new Date(edicionFechaTerm.value)) {
                alert("La fecha de inicio no puede ser posterior a la fecha de terminación");
                this.value = "";
            }
        });

        edicionFechaTerm.addEventListener("change", function () {
            if (edicionFechaInicio.value && new Date(this.value) < new Date(edicionFechaInicio.value)) {
                alert("La fecha de terminación no puede ser anterior a la fecha de inicio");
                this.value = "";
            }
        });
    }

    // URL: agregar https:// si falta
    const linkInputs = document.querySelectorAll("#linkColombiaCompra, #edicionLinkColombiaCompra");
    linkInputs.forEach(input => {
        if (input) {
            input.addEventListener("blur", function () {
                if (this.value && !/^(http|https):\/\//i.test(this.value)) {
                    this.value = "https://" + this.value;
                }
            });
        }
    });

    console.log("✅ Validaciones inicializadas");
}

// Validar formulario genérico
function validarFormulario(form) {
    let valido = true;
    const requireds = form.querySelectorAll("[required]");
    
    requireds.forEach(field => {
        if (!field.value || !String(field.value).trim()) {
            valido = false;
            resaltarCampoInvalido(field);
        }
        else if (field.tagName === 'SELECT' && field.value === '') {
            valido = false;
            resaltarCampoInvalido(field);
        }
        else {
            quitarResaltadoCampo(field);
        }
    });
    
    return valido;
}

function resaltarCampoInvalido(campo) {
    campo.style.borderColor = '#dc3545';
    campo.style.boxShadow = '0 0 0 2px rgba(220, 53, 69, 0.1)';
    
    let tooltip = campo.parentNode.querySelector('.error-tooltip');
    if (!tooltip) {
        tooltip = document.createElement('div');
        tooltip.className = 'error-tooltip';
        tooltip.innerText = 'Este campo es obligatorio';
        campo.parentNode.appendChild(tooltip);
    }
}

function quitarResaltadoCampo(campo) {
    campo.style.borderColor = '';
    campo.style.boxShadow = '';
    
    const tooltip = campo.parentNode.querySelector('.error-tooltip');
    if (tooltip) {
        tooltip.remove();
    }
}

// ============================
// UX: MEJORAS DE EXPERIENCIA
// ============================
function enhanceUX() {
    // Focus en campos
    document.querySelectorAll(".form-group input, .form-group textarea, .form-group select").forEach(el => {
        el.addEventListener("focus", function () {
            this.parentElement.classList.add("focused");
        });
        el.addEventListener("blur", function () {
            this.parentElement.classList.remove("focused");
        });
    });

    console.log("✅ Mejoras de UX aplicadas");
}

// ============================
// UTILIDADES
// ============================

// Convertir fecha serial de Excel a formato ISO
function excelSerialToDate(serial) {
    if (!serial || isNaN(serial)) return "";

    const excelEpoch = new Date(1899, 11, 30);
    const fecha = new Date(excelEpoch.getTime() + serial * 86400000);

    const year = fecha.getFullYear();
    const month = String(fecha.getMonth() + 1).padStart(2, "0");
    const day = String(fecha.getDate()).padStart(2, "0");

    return `${year}-${month}-${day}`;
}