require('dotenv').config();
const { default: makeWASocket, useMultiFileAuthState, DisconnectReason, downloadContentFromMessage } = require('@whiskeysockets/baileys');
const qrcode = require('qrcode-terminal');
const pino = require('pino');
const fs = require('fs');
const path = require('path');
const { DeviceCodeCredential } = require('@azure/identity');
const { Client } = require('@microsoft/microsoft-graph-client');
require('isomorphic-fetch');

let sock;
let graphClient = null;

// Carpeta intermedia local en Codespaces (Se crea sola)
const CARPETA_TEMP = path.join(__dirname, 'temp_fotos');
if (!fs.existsSync(CARPETA_TEMP)) {
    fs.mkdirSync(CARPETA_TEMP);
}

// Estructura en memoria para agrupar las ráfagas de fotos de un mismo usuario
const colaReportes = {};

// 1. Configuración de Autenticación de Microsoft Graph
async function inicializarMicrosoftGraph() {
    console.log('⏳ Inicializando credenciales de Microsoft Graph...');
    try {
        const credential = new DeviceCodeCredential({
            tenantId: "luzdelsur.com.pe", 
            clientId: "04b07795-8ddb-461a-bbee-02f9e1bf7b46", 
            userPromptCallback: (info) => {
                console.log('\n======================================================');
                console.log('🔒 AUTENTICACIÓN DE MICROSOFT SHAREPOINT REQUIRED');
                console.log(`1. Entra a: ${info.verificationUri}`);
                console.log(`2. Introduce este código: ${info.userCode}`);
                console.log('======================================================\n');
            }
        });

        graphClient = Client.initWithMiddleware({
            authProvider: {
                getAccessToken: async () => {
                    const tokenResponse = await credential.getToken("https://graph.microsoft.com/.default");
                    return tokenResponse.token;
                }
            }
        });
        console.log('🔹 Cliente de Microsoft Graph preparado.');
    } catch (err) {
        console.error('❌ Error al preparar Microsoft Graph:', err.message);
    }
}

// 2. Función para cargar archivos binarios a carpetas específicas en SharePoint Documentos
async function subirFotoABiblioteca(siteId, sed, rutaLocal, indice) {
    try {
        const fotoBuffer = fs.readFileSync(rutaLocal);
        const nombreArchivo = `Foto_${indice}_${Date.now()}.jpeg`;
        
        // Ruta destino organizada: Documentos / 16. Fotos de Inspección WhatsApp / SED_XXXX
        const carpetaDestino = `16. Fotos de Inspección WhatsApp/SED_${sed || 'GENERAL'}`;
        const uploadUrl = `/sites/${siteId}/drive/root:/${carpetaDestino}/${nombreArchivo}:/content`;
        
        await graphClient.api(uploadUrl).put(fotoBuffer);
        console.log(`💾 Archivo subido con éxito a: Documentos/${carpetaDestino}/${nombreArchivo}`);
        return true;
    } catch (error) {
        console.error(`❌ Error al subir archivo ${indice} a la biblioteca:`, error.message);
        return false;
    }
}

// 3. Función unificada para registrar datos de texto en la Lista y subir el lote de fotos a Documentos
async function procesarYSubirTodoSharePoint(remitente, datosReporte) {
    if (!graphClient) await inicializarMicrosoftGraph();

    const { titulo, item, alimentador, sed, zona, observacion, rutasFotos } = datosReporte;

    try {
        const siteUrl = `https://graph.microsoft.com/v1.0/sites/${process.env.SHAREPOINT_HOST}:/sites/${process.env.SHAREPOINT_SITE_NAME}`;
        const site = await graphClient.api(siteUrl).get();

        // A. GUARDAR EN LA LISTA DE SEGUIMIENTO (COLUMNAS DE TEXTO)
        const listasResponse = await graphClient.api(`/sites/${site.id}/lists`).get();
        const listaCorrecta = listasResponse.value.find(l => 
            l.name === process.env.SHAREPOINT_LIST_NAME || 
            l.displayName === process.env.SHAREPOINT_LIST_NAME
        );

        if (listaCorrecta) {
            const nuevaFila = {
                fields: {
                    Title: titulo,
                    item: item,                
                    ALIMENTADOR: alimentador,  
                    SED: sed,                  
                    zona: zona,                
                    OBservacion: observacion   
                }
            };
            await graphClient.api(`/sites/${site.id}/lists/${listaCorrecta.id}/items`).post(nuevaFila);
            console.log(`✅ Registro de texto creado en la lista.`);
        }

        // B. SUBIR CADA FOTO ACUMULADA A LA CARPETA EN DOCUMENTOS
        let subidasExitosas = 0;
        for (let i = 0; i < rutasFotos.length; i++) {
            const rutaLocal = rutasFotos[i];
            if (fs.existsSync(rutaLocal)) {
                const ok = await subirFotoABiblioteca(site.id, sed, rutaLocal, i + 1);
                if (ok) subidasExitosas++;
                fs.unlinkSync(rutaLocal); // Borra la foto local de Codespaces para liberar espacio
            }
        }

        await sock.sendMessage(remitente, { 
            text: `✅ *¡Reporte y Álbum Procesados!*\n\n📝 Datos guardados en la lista.\n📁 *${subidasExitosas}* fotos guardadas en Documentos -> _16. Fotos de Inspección WhatsApp/SED_${sed || 'GENERAL'}_` 
        });

    } catch (error) {
        console.error('⚠️ Error en el proceso general de SharePoint:', error.message);
        await sock.sendMessage(remitente, { text: `❌ Error al sincronizar con SharePoint. Revisa la consola.` });
    }
}

// Helper para extraer el contenido de cada campo usando expresiones regulares (Soporta tildes)
function extraerCampo(texto, campo) {
    const regex = new RegExp(`${campo}\\s*:\\s*([^\\n]*)`, 'i');
    const match = texto.match(regex);
    return match ? match[1].trim() : '';
}

// 4. Módulo de Conexión de WhatsApp
async function connectToWhatsApp() {
    console.log('⏳ Iniciando módulo de WhatsApp...');
    const { state, saveCreds } = await useMultiFileAuthState('auth_info_baileys');

    sock = makeWASocket({
        auth: state,
        logger: pino({ level: 'silent' }),
        printQRInTerminal: false
    });

    sock.ev.on('connection.update', (update) => {
        const { connection, lastDisconnect, qr } = update;
        if (qr) {
            console.log('\n📸 --- ESCANEA EL CÓDIGO QR ---');
            qrcode.generate(qr, { small: true });
        }
        if (connection === 'open') {
            console.log('\n======================================================');
            console.log('✅ ¡Bot ONLINE! Guardando fotos ordenadas en Carpeta 16');
            console.log('======================================================\n');
        }
        if (connection === 'close') {
            const statusCode = lastDisconnect?.error?.output?.statusCode;
            if (statusCode !== DisconnectReason.loggedOut) connectToWhatsApp();
        }
    });

    sock.ev.on('messages.upsert', async (m) => {
        if (m.type !== 'notify') return;

        for (const msg of m.messages) {
            if (msg.key.fromMe) continue;

            const remitente = msg.key.remoteJid;
            const textoRecibido = msg.message?.conversation || 
                                  msg.message?.extendedTextMessage?.text || 
                                  msg.message?.imageMessage?.caption;

            // Caso A: Llega el mensaje principal con los datos del reporte (Debe tener Título y SED)
            if (textoRecibido && (textoRecibido.toLowerCase().includes('título:') || textoRecibido.toLowerCase().includes('titulo:')) && textoRecibido.toLowerCase().includes('sed:')) {
                
                console.log(`📩 Iniciando recopilación de álbum multimedia de inspección...`);

                // Inicializar la cola para agrupar imágenes de este usuario
                colaReportes[remitente] = {
                    titulo: extraerCampo(textoRecibido, 'título') || extraerCampo(textoRecibido, 'titulo'),
                    item: extraerCampo(textoRecibido, 'item'),
                    alimentador: extraerCampo(textoRecibido, 'alimentador'),
                    sed: extraerCampo(textoRecibido, 'sed'),
                    zona: extraerCampo(textoRecibido, 'zona'),
                    observacion: extraerCampo(textoRecibido, 'observación') || extraerCampo(textoRecibido, 'observacion'),
                    rutasFotos: [],
                    timer: null
                };

                // Si este mensaje con texto contiene la primera foto del álbum, la descargamos
                if (msg.message?.imageMessage) {
                    try {
                        const stream = await downloadContentFromMessage(msg.message.imageMessage, 'image');
                        let chunks = [];
                        for await (const chunk of stream) chunks.push(chunk);
                        
                        const rutaTemporal = path.join(CARPETA_TEMP, `temp_${Date.now()}_1.jpeg`);
                        fs.writeFileSync(rutaTemporal, Buffer.concat(chunks));
                        colaReportes[remitente].rutasFotos.push(rutaTemporal);
                    } catch (e) {
                        console.error("Error al bajar la primera foto:", e.message);
                    }
                }

                // Esperamos 5 segundos antes de procesar por si entran más fotos consecutivas
                colaReportes[remitente].timer = setTimeout(async () => {
                    const reporteFinalizar = colaReportes[remitente];
                    delete colaReportes[remitente]; // Corregido: delete limpio en vez de caracteres extraños
                    await procesarYSubirTodoSharePoint(remitente, reporteFinalizar);
                }, 5000);

                await sock.sendMessage(remitente, { text: `⏳ Recibiendo inspección. Creando y organizando carpetas en SharePoint...` });
                continue;
            }

            // Caso B: El bot detecta fotos adicionales sueltas que pertenecen a la ráfaga actual
            if (msg.message?.imageMessage && colaReportes[remitente]) {
                console.log(`📸 Foto adicional detectada en el álbum.`);
                
                // Resetear el temporizador para dar tiempo a que descargue la siguiente imagen de WhatsApp
                clearTimeout(colaReportes[remitente].timer);

                try {
                    const stream = await downloadContentFromMessage(msg.message.imageMessage, 'image');
                    let chunks = [];
                    for await (const chunk of stream) chunks.push(chunk);
                    
                    const rutaTemporal = path.join(CARPETA_TEMP, `temp_${Date.now()}_adj.jpeg`);
                    fs.writeFileSync(rutaTemporal, Buffer.concat(chunks));
                    
                    // Añadir la ruta de la nueva foto al lote del usuario
                    colaReportes[remitente].rutasFotos.push(rutaTemporal);
                } catch (e) {
                    console.error("Error al bajar foto adicional:", e.message);
                }

                // Volver a activar la espera de 5 segundos
                colaReportes[remitente].timer = setTimeout(async () => {
                    const reporteFinalizar = colaReportes[remitente];
                    delete colaReportes[remitente]; // Corregido: delete limpio
                    await procesarYSubirTodoSharePoint(remitente, reporteFinalizar);
                }, 5000);
            }
        }
    });

    sock.ev.on('creds.update', saveCreds);
}

connectToWhatsApp();