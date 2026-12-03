import { serve } from '@hono/node-server';
import { createPdfRenderer } from '../pdf/pdf-renderer';
import { createApp } from './app';

const port = Number(process.env.PORT ?? 3000);

// Start Chromium once and use it for every request
const renderer = await createPdfRenderer();
const server = serve({ fetch: createApp({ renderer }).fetch, port }, (info) => {
  console.log(`http://localhost:${info.port}`);
});

const shutdown = () => {
  server.close(async () => {
    await renderer.close();
    process.exit(0);
  });
};
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
