import type { E2EConfig } from 'e2e';
import { web } from '@e2e-dev/web';

export default {
  tests: 'tests/**/*.e2e.ts',
  actionTimeout: 15_000,
  assertionTimeout: 8_000,
  targets: [
    {
      name: 'chromium',
      engine: web({ viewport: { width: 1280, height: 720 } }),
      app: {
        // Strictly local preview server on an ephemeral loopback port (no external traffic)
        url: 'http://127.0.0.1:0',
        command: {
          executable: 'node',
          args: [
            './node_modules/vite/bin/vite.js',
            'preview',
            '--port',
            '{port}',
            '--host',
            '127.0.0.1',
            '--strictPort',
          ],
          startupTimeout: 30_000,
          log: '.e2e/logs/app.log',
        },
      },
    },
  ],
} satisfies E2EConfig;
