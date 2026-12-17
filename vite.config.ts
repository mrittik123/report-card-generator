
import fs from 'fs';
import path from 'path';
import { defineConfig } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';

const rootDir = import.meta.dirname;

export default defineConfig(() => {
  return {
    plugins: [
      VitePWA({
        registerType: 'autoUpdate',

        includeAssets: [
          'icon.svg',
          'apple-touch-icon.png',
          'pwa-192x192.png',
          'pwa-512x512.png',
          'pwa-maskable-512x512.png',
          'assets/logo.svg',
        ],

        manifest: {
          id: '/',
          name: 'Sister Nivedita Model School — Report Card Generator',
          short_name: 'SNMS Reports',
          description:
            'Offline-first Student Report Card Generator for Sister Nivedita Model School.',
          theme_color: '#1e3a8a',
          background_color: '#f8fafc',
          display: 'standalone',
          start_url: '/',
          scope: '/',
          icons: [
            {
              src: '/pwa-192x192.png',
              sizes: '192x192',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/pwa-512x512.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'any',
            },
            {
              src: '/pwa-maskable-512x512.png',
              sizes: '512x512',
              type: 'image/png',
              purpose: 'maskable',
            },
          ],
        },

        workbox: {
          globPatterns: [
            '**/*.{js,css,html,ico,png,svg,json,woff,woff2}',
          ],
          maximumFileSizeToCacheInBytes: 6 * 1024 * 1024,
        },

        // Use production build + preview to test the PWA.
        devOptions: {
          enabled: false,
        },
      }),

      {
        name: 'copy-data-and-assets',
        apply: 'build',

        closeBundle(error?: Error): void {
          if (error) return;

          const distDir = path.resolve(rootDir, 'dist');
          const dataDir = path.resolve(rootDir, 'data');

          if (fs.existsSync(distDir) && fs.existsSync(dataDir)) {
            fs.cpSync(dataDir, path.resolve(distDir, 'data'), {
              recursive: true,
              force: true,
            });
          }
        },
      },
    ],

    resolve: {
      alias: {
        '@': path.resolve(rootDir, '.'),
      },
    },

    server: {
      hmr: process.env.DISABLE_HMR !== 'true',
      watch: process.env.DISABLE_HMR === 'true' ? null : {},
    },
  };
});
