const { Client, LocalAuth } = require('whatsapp-web.js');
const qrcode = require('qrcode-terminal');

// Configuración usando el Chromium nativo de GitHub Codespaces
const client = new Client({
    authStrategy: new LocalAuth(),
    puppeteer: {
        headless: true,
        executablePath: '/usr/bin/chromium-browser', // Usa el navegador interno de la máquina virtual
        args: [
            '--no-sandbox',
            '--disable-setuid-sandbox',
            '--disable-dev-shm-usage',
            '--disable-gpu'
        ]
    }
});

// Generar el código QR en la terminal cuando esté listo
client.on('qr', (qr) => {
    console.log('\n--- ESCANEA ESTE CÓDIGO QR CON TU WHATSAPP ---\n');
    qrcode.generate(qr, { small: true });
});

// Mensaje cuando la sesión esté iniciada correctamente
client.on('ready', () => {
    console.log('¡Conexión exitosa! El bot de WhatsApp está activo.');
});

// Escuchar los mensajes que entran (Prueba básica)
client.on('message', async (msg) => {
    if (msg.body.toLowerCase() === 'hola') {
        await msg.reply('¡Hola! Soy un bot automatizado corriendo desde la nube.');
    }
});

// Iniciar el cliente
client.initialize();