const path = require('path');
const express = require('express');
const cors = require('cors');
require('dotenv').config({ path: path.join(__dirname, '.env') });
const contactRoutes = require('./routes/contactRoutes');

const app = express();
const PORT = Number(process.env.PORT) || 5005;
const CORS_ORIGIN = process.env.CORS_ORIGIN || '';
const SERVER_NAME = process.env.SERVER_NAME || `127.0.0.1:${PORT}`;
const allowedOrigins = CORS_ORIGIN.split(',').map((origin) => origin.trim()).filter(Boolean);

/**
 * Browsers only send these origins for pages served from the same machine.
 * Evil sites cannot spoof them, so it is safe to always allow (fixes local dev even if NODE_ENV=production).
 */
function isLoopbackBrowserOrigin(origin) {
    try {
        const u = new URL(origin);
        if (u.protocol !== 'http:' && u.protocol !== 'https:') {
            return false;
        }
        const h = u.hostname;
        return (
            h === 'localhost' ||
            h === '127.0.0.1' ||
            h === '[::1]' ||
            h === '::1'
        );
    } catch {
        return false;
    }
}

app.use(
    cors({
        origin: (origin, callback) => {
            if (!origin) {
                return callback(null, true);
            }

            if (allowedOrigins.length === 0 || allowedOrigins.includes(origin)) {
                return callback(null, true);
            }

            if (isLoopbackBrowserOrigin(origin)) {
                return callback(null, true);
            }

            // Do not throw — avoids a misleading 500; browser still blocks cross-origin reads.
            return callback(null, false);
        }
    })
);
app.use(express.json());

// PROFESSIONALLY ROUTED ENDPOINTS
app.use('/api', contactRoutes);
app.get('/api/health', (req, res) => {
    res.status(200).json({ success: true, status: 'ok' });
});

// Ensures async route errors return JSON instead of an empty 500 (Express 4 does not catch rejected promises).
app.use((err, req, res, next) => {
    if (res.headersSent) {
        return next(err);
    }
    console.error('Unhandled API error:', err);
    res.status(500).json({
        success: false,
        message: err.message || 'Internal server error'
    });
});

app.listen(PORT, () => {
    console.log(
        `VITS Corporate Backend running at ${SERVER_NAME.startsWith('http') ? SERVER_NAME : `http://${SERVER_NAME}`}`
    );
}).on('error', (err) => {
    if (err.code === 'EADDRINUSE') {
        console.error(`Port ${PORT} is already in use. Stop other instances and run again.`);
    } else {
        console.error('Server startup failed:', err.message);
    }
    process.exit(1);
});
