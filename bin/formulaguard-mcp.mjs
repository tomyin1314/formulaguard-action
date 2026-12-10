#!/usr/bin/env node
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';

const require = createRequire(import.meta.url);
const entryPath = require.resolve('formulaguard-mcp/bin/formulaguard-mcp.mjs');

await import(pathToFileURL(entryPath).href);
