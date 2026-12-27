import fs from 'node:fs';
import { loadEnv } from 'vite';
import { defineConfig } from 'vitest/config';
import react from '@vitejs/plugin-react';

export default defineConfig(({ mode }) => {
    // aspnetcore-react.js writes the paths of the ASP.NET Core development certificate to .env.development.local.
    const { SSL_CRT_FILE: cert, SSL_KEY_FILE: key } = loadEnv(mode, process.cwd(), 'SSL_');
    const https = cert && key && fs.existsSync(cert) && fs.existsSync(key)
        ? { cert: fs.readFileSync(cert), key: fs.readFileSync(key) }
        : undefined;

    return {
        plugins: [react()],
        server: {
            port: 3000,
            strictPort: true,
            https,
            proxy: { '/powerpoint': { target: 'http://localhost:5269', secure: false } },
        },
        // The Azure Static Web Apps workflows and reactapp.esproj publish "build".
        build: { outDir: 'build' },
        test: { environment: 'jsdom', setupFiles: './src/test-setup.js' },
    };
});
