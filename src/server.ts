/**
 * MCP server setup — registers all tools and starts the server.
 */

import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { createRequire } from 'node:module';
import { registerAuthTools } from './tools/auth-tools.js';
import { registerMailTools } from './tools/mail-tools.js';
import { registerCalendarTools } from './tools/calendar-tools.js';
import { registerContactTools } from './tools/contact-tools.js';
import { registerDirectoryTools } from './tools/directory-tools.js';

const { name, version } = createRequire(import.meta.url)('../package.json') as { name: string; version: string };

export function createServer(): McpServer {
  const server = new McpServer({
    name,
    version,
  });

  registerAuthTools(server);
  registerMailTools(server);
  registerCalendarTools(server);
  registerContactTools(server);
  registerDirectoryTools(server);

  return server;
}
