import { defineConfig } from 'vitest/config';
import react from '@vitejs/plugin-react';

export default defineConfig({
    plugins: [react()],
    server: {
        port: 3000,
        strictPort: true,
        // The PowerPoint template lives with the .NET version, in ../powerpointgenerator.
        fs: { allow: ['.', '../powerpointgenerator/Assets'] },
    },
    build: {
        // wrangler.jsonc and reactapp.esproj publish "build".
        outDir: 'build',
        // Everything in here has a hash in its name, so public/_headers lets browsers keep it.
        assetsDir: 'static',
    },
    test: { environment: 'jsdom', setupFiles: './src/test-setup.js' },
});
