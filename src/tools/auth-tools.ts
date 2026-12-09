/**
 * Authentication MCP tools.
 */

import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod';
import { browserLogin, getAuthStatus, clearSession, getOwaToken, hasSessionState, isSessionLikelyExpired, getSessionGeneration } from '../auth/index.js';

export function registerAuthTools(server: McpServer): void {
  // ── outlook_login ────────────────────────────────────────────────────────
  server.tool(
    'outlook_login',
    'Sign in to Outlook Web. Reuses the running default browser profile when remote debugging is available, otherwise uses the saved MCP browser profile. Set force_new: true for a fresh login in the separate MCP browser profile.',
    {
      force_new: z.boolean().optional().describe(
        'Force a full re-login even if a session exists — clears the saved session first. Default: false.',
      ),
    },
    async ({ force_new }) => {
      const forceNew = force_new ?? false;
      const generation = forceNew ? undefined : getSessionGeneration();

      // Fast path: valid token and not forcing re-login
      if (!forceNew) {
        const existingToken = await getOwaToken();
        if (existingToken) {
          const status = getAuthStatus();
          const mins = status.owaTokenMinutesRemaining ?? 0;

          if (status.authenticated && mins > 0) {
            return {
              content: [{
                type: 'text',
                text: JSON.stringify({
                  success: true,
                  message: `Already authenticated. Token valid for ${mins} more minutes.`,
                  upn: status.upn,
                  tokenStatus: {
                    expiresAt: status.owaTokenExpiry,
                    minutesRemaining: mins,
                  },
                }, null, 2),
              }],
            };
          }
        }
      }
      if (!forceNew && getSessionGeneration() !== generation) {
        return {
          content: [{
            type: 'text',
            text: JSON.stringify({ success: false, message: 'Login cancelled because the saved session changed.' }),
          }],
        };
      }

      // Login may reuse the user's browser or open a separate MCP window.
      if (!forceNew) {
        process.stderr.write(
          '[msoutlook-mcp] Connecting to Outlook. Approve browser access if prompted. The login tab or MCP window closes automatically. Your existing browser stays open.\n',
        );
      }

      const result = await browserLogin(forceNew, generation);

      if (!result) {
        return {
          content: [{
            type: 'text',
            text: JSON.stringify({
              success: false,
              message: 'Login failed. Run outlook_login again, approve browser access if prompted, and leave the login tab or MCP window open until login finishes.',
            }, null, 2),
          }],
        };
      }

      // Return path-specific message (mirrors msteams-mcp)
      const messages: Record<typeof result.method, string> = {
        'token-cache':    'Already authenticated. Token valid.',
        'existing-browser': 'Login completed using your existing browser profile. Session has been saved.',
        'headless-sso':   'Login completed silently via SSO. Session has been saved.',
        'headed-browser': 'Login completed successfully. Session has been saved.',
      };

      return {
        content: [{
          type: 'text',
          text: JSON.stringify({
            success: true,
            message: messages[result.method],
            upn: result.upn,
          }, null, 2),
        }],
      };
    },
  );

  // ── outlook_status ───────────────────────────────────────────────────────
  server.tool(
    'outlook_status',
    'Check the current authentication status and token validity.',
    {},
    async () => {
      const token = await getOwaToken();

      if (!token) {
        return {
          content: [{
            type: 'text',
            text: JSON.stringify({ authenticated: false, message: 'Not authenticated. Run outlook_login to sign in.' }, null, 2),
          }],
        };
      }

      const status = getAuthStatus();
      return {
        content: [{
          type: 'text',
          text: JSON.stringify({
            authenticated: true,
            upn: status.upn,
            tenantId: status.tenantId,
            owaToken: {
              expiresAt: status.owaTokenExpiry,
              minutesRemaining: status.owaTokenMinutesRemaining,
            },
            graphToken: status.graphTokenExpiry ? {
              expiresAt: status.graphTokenExpiry,
            } : null,
            session: {
              exists: hasSessionState(),
              likelyExpired: isSessionLikelyExpired(),
            },
          }, null, 2),
        }],
      };
    },
  );

  // ── outlook_logout ───────────────────────────────────────────────────────
  server.tool(
    'outlook_logout',
    'Clear the saved Outlook session and tokens. You will need to run outlook_login again.',
    {},
    async () => {
      clearSession();
      return {
        content: [{
          type: 'text',
          text: JSON.stringify({ success: true, message: 'Session cleared. Run outlook_login to sign in again.' }, null, 2),
        }],
      };
    },
  );
}
