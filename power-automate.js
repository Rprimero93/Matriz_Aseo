// ============================
// POWER-AUTOMATE.JS
// Gestión de comunicación con Power Automate / SharePoint
// ============================

// ============================
// CONFIGURACIÓN DE URLs
// ============================
const POWER_AUTOMATE_URLS = {
    CREAR: "https://defaultb24f0388e61b43e0b9e7baa5b0d512.1e.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/903ebf87d1c0465fafca73e8dd0e9c8a/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=ySYS6pVeRxRvD_AV6XQlRehosw7yEiCuFo_lp-HWi5A",
    OBTENER: "https://defaultb24f0388e61b43e0b9e7baa5b0d512.1e.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/e2224ca35609450db004b0a4ec687431/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=WSc99eZxjj9T0GpcxE8abOcC3h3XSZnuPwhmI3-c9Io",
    EDITAR: "https://defaultb24f0388e61b43e0b9e7baa5b0d512.1e.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/bdb5b27bfaf646ea93dd1d565b4dc76c/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=pdjTok9R3g_tYmRhcicXDVoy-CgJ7UcpGfCpMdzBRkY",
    ELIMINAR: "https://defaultb24f0388e61b43e0b9e7baa5b0d512.1e.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/69fafb50d7b44d65a043212f44332c40/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=39mPi4BFMP3MctUnyLqamrVZU0i9ulkB7-5SI48UyCo"
};

// Configuración de timeouts
const REQUEST_TIMEOUT = 30000; // 30 segundos
const MAX_RETRIES = 2; // Número máximo de reintentos

// ============================
// OBJETO PRINCIPAL
// ============================
const PowerAutomate = {
    
    /**
     * Crear una nueva orden de compra
     * @param {Object} payload - Datos de la orden de compra
     * @returns {Promise<Object>} - Respuesta del servidor
     */
    async crearOrdenCompra(payload) {
        console.log("📤 PowerAutomate.crearOrdenCompra() - Iniciando...");
        
        if (!this._validarPayload(payload, ['ordenCompra', 'periodo'])) {
            throw new Error("Datos incompletos para crear orden de compra");
        }

        return await this._enviarRequest(
            POWER_AUTOMATE_URLS.CREAR,
            payload,
            "CREAR"
        );
    },

    /**
     * Obtener registros por período
     * @param {string} periodo - Período a consultar (ej: "2024-2025")
     * @returns {Promise<Array>} - Array de registros
     */
    async obtenerRegistrosPorPeriodo(periodo) {
        console.log("📥 PowerAutomate.obtenerRegistrosPorPeriodo() - Periodo:", periodo);

        if (!periodo || periodo.trim() === '') {
            throw new Error("Debe especificar un período");
        }

        const payload = {
            "periodo": periodo,
            "accion": "OBTENER_POR_PERIODO"
        };

        const result = await this._enviarRequest(
            POWER_AUTOMATE_URLS.OBTENER,
            payload,
            "OBTENER"
        );

        // Extraer array de registros
        const registros = result.value || result.data || result || [];
        
        if (!Array.isArray(registros)) {
            console.warn("⚠️ La respuesta no es un array:", registros);
            return [];
        }

        console.log(`📊 ${registros.length} registros obtenidos`);
        return registros;
    },

    /**
     * Editar una orden de compra existente
     * @param {Object} payload - Datos actualizados con ID del registro
     * @returns {Promise<Object>} - Respuesta del servidor
     */
    async editarOrdenCompra(payload) {
        console.log("✏️ PowerAutomate.editarOrdenCompra() - ID:", payload.id);

        if (!payload.id) {
            throw new Error("Se requiere el ID del registro para editar");
        }

        if (!this._validarPayload(payload, ['id', 'ordenCompra'])) {
            throw new Error("Datos incompletos para editar orden de compra");
        }

        return await this._enviarRequest(
            POWER_AUTOMATE_URLS.EDITAR,
            payload,
            "EDITAR"
        );
    },

    /**
     * Eliminar una orden de compra
     * @param {Object} payload - Datos con ID del registro
     * @returns {Promise<Object>} - Respuesta del servidor
     */
    async eliminarOrdenCompra(payload) {
        console.log("🗑️ PowerAutomate.eliminarOrdenCompra() - ID:", payload.id);

        if (!payload.id) {
            throw new Error("Se requiere el ID del registro para eliminar");
        }

        return await this._enviarRequest(
            POWER_AUTOMATE_URLS.ELIMINAR,
            payload,
            "ELIMINAR"
        );
    },

    // ============================
    // MÉTODOS INTERNOS
    // ============================

    /**
     * Enviar request a Power Automate con manejo de errores y reintentos
     * @private
     */
    async _enviarRequest(url, payload, accion, intentoActual = 1) {
        console.log(`🔄 Intento ${intentoActual}/${MAX_RETRIES + 1} - Acción: ${accion}`);
        console.log("📦 Payload:", payload);

        try {
            // Crear controlador de timeout
            const controller = new AbortController();
            const timeoutId = setTimeout(() => controller.abort(), REQUEST_TIMEOUT);

            // Realizar petición
            const response = await fetch(url, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                },
                body: JSON.stringify(payload),
                signal: controller.signal
            });

            clearTimeout(timeoutId);

            // Validar respuesta HTTP
            if (!response.ok) {
                const errorText = await response.text().catch(() => 'Sin detalles del error');
                throw new Error(`HTTP ${response.status}: ${errorText}`);
            }

            // Procesar respuesta
            let result;
            try {
                const responseText = await response.text();
                
                if (!responseText || responseText.trim() === '') {
                    // Respuesta vacía es considerada éxito
                    result = { 
                        success: true, 
                        message: 'Operación completada',
                        accion: accion
                    };
                } else {
                    result = JSON.parse(responseText);
                }
            } catch (parseError) {
                console.warn("⚠️ Respuesta no es JSON válido, asumiendo éxito");
                result = { 
                    success: true, 
                    message: 'Respuesta no JSON pero exitosa',
                    accion: accion
                };
            }

            // Validar resultado
            if (!this._esRespuestaExitosa(result)) {
                throw new Error(result.message || result.error || 'Error desconocido en la operación');
            }

            console.log("✅ Operación exitosa:", accion);
            return result;

        } catch (error) {
            console.error(`❌ Error en ${accion}:`, error);

            // Manejar errores específicos
            if (error.name === 'AbortError') {
                throw new Error(`⏱️ Tiempo de espera agotado (${REQUEST_TIMEOUT/1000}s)`);
            }

            if (error.message.includes('Failed to fetch')) {
                throw new Error('🌐 Error de conexión. Verifica CORS en Power Automate');
            }

            if (error.message.includes('NetworkError')) {
                throw new Error('🌐 Error de red. Verifica tu conexión a internet');
            }

            // Reintentar si es posible
            if (intentoActual < MAX_RETRIES + 1 && this._esErrorRetryable(error)) {
                console.log(`🔄 Reintentando en 2 segundos...`);
                await this._esperar(2000);
                return await this._enviarRequest(url, payload, accion, intentoActual + 1);
            }

            // Error no recuperable
            throw error;
        }
    },

    /**
     * Validar si el payload tiene los campos requeridos
     * @private
     */
    _validarPayload(payload, camposRequeridos) {
        if (!payload || typeof payload !== 'object') {
            return false;
        }

        for (const campo of camposRequeridos) {
            if (!payload.hasOwnProperty(campo) || payload[campo] === null || payload[campo] === undefined) {
                console.error(`❌ Campo requerido faltante: ${campo}`);
                return false;
            }
        }

        return true;
    },

    /**
     * Verificar si la respuesta indica éxito
     * @private
     */
    _esRespuestaExitosa(response) {
        if (!response) return false;

        return (
            response.success === true ||
            response.status === 'success' ||
            response.StatusCode === 200 ||
            (response.message && (
                response.message.toLowerCase().includes('éxito') ||
                response.message.toLowerCase().includes('success') ||
                response.message.toLowerCase().includes('completada')
            ))
        );
    },

    /**
     * Determinar si un error es retryable
     * @private
     */
    _esErrorRetryable(error) {
        const mensajeError = error.message.toLowerCase();
        
        return (
            mensajeError.includes('timeout') ||
            mensajeError.includes('network') ||
            mensajeError.includes('conexión') ||
            mensajeError.includes('503') ||
            mensajeError.includes('502')
        );
    },

    /**
     * Función auxiliar para esperar
     * @private
     */
    _esperar(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    },

    // ============================
    // MODO DE PRUEBA (OPCIONAL)
    // ============================

    /**
     * Simular respuesta de Power Automate (para testing)
     */
    async simularRespuesta(accion, payload) {
        console.log("🧪 MODO PRUEBA - Simulando:", accion);
        console.log("📦 Datos:", payload);

        await this._esperar(1000); // Simular latencia

        return {
            success: true,
            message: `Simulación exitosa: ${accion}`,
            data: {
                id: Math.random().toString(36).substr(2, 9),
                timestamp: new Date().toISOString(),
                ...payload
            }
        };
    },

    /**
     * Verificar conectividad con Power Automate
     */
    async verificarConexion() {
        console.log("🔍 Verificando conexión con Power Automate...");
        
        try {
            const testPayload = {
                periodo: "TEST",
                accion: "PING"
            };

            const response = await fetch(POWER_AUTOMATE_URLS.OBTENER, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(testPayload),
                signal: AbortSignal.timeout(5000)
            });

            if (response.ok) {
                console.log("✅ Conexión exitosa con Power Automate");
                return true;
            } else {
                console.warn("⚠️ Power Automate respondió con error:", response.status);
                return false;
            }
        } catch (error) {
            console.error("❌ Error verificando conexión:", error.message);
            return false;
        }
    },

    /**
     * Obtener información de configuración
     */
    getInfo() {
        return {
            urls: POWER_AUTOMATE_URLS,
            timeout: REQUEST_TIMEOUT,
            maxRetries: MAX_RETRIES,
            version: "1.0.0"
        };
    }
};

// ============================
// EXPORTAR
// ============================
console.log("✅ Power Automate Module cargado");
console.log("📊 Configuración:", {
    timeout: `${REQUEST_TIMEOUT/1000}s`,
    maxRetries: MAX_RETRIES,
    endpoints: Object.keys(POWER_AUTOMATE_URLS).length
});

// Hacer disponible globalmente
window.PowerAutomate = PowerAutomate;

// ============================
// UTILIDADES DE DEPURACIÓN
// ============================

// Activar modo debug (opcional)
window.PowerAutomate.debug = {
    /**
     * Ver todas las URLs configuradas
     */
    verURLs() {
        console.table(POWER_AUTOMATE_URLS);
    },

    /**
     * Probar conexión
     */
    async testConexion() {
        return await PowerAutomate.verificarConexion();
    },

    /**
     * Ver información del módulo
     */
    info() {
        console.log(PowerAutomate.getInfo());
    }
};

// Log de bienvenida
console.log("💡 Tip: Usa 'PowerAutomate.debug.info()' para ver la configuración");
console.log("💡 Tip: Usa 'PowerAutomate.debug.testConexion()' para probar la conexión");