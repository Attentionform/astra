/**
 * The server as a library, for a program that starts it itself (`astra mcp`, `astra --stdio-worker`). Unlike `index.ts` it never starts the server
 * on its own, even when it is bundled into the main script of a program.
 */
export * from './server';
export { startHttpServer, type HttpServerOptions, type RunningHttpServer } from './http';
