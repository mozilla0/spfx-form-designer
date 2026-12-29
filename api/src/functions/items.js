import { app } from '@azure/functions';
import { createAuthenticator } from '../lib/auth.js';
import { createGraphWriter } from '../lib/graph.js';
import { createHandler } from '../lib/handler.js';
import { parseTargets } from '../lib/targets.js';

app.http('items', {
  methods: ['POST'],
  // Die Anmeldung wird im Code geprüft (Entra-ID-Token), nicht über Function Keys.
  authLevel: 'anonymous',
  route: 'items',
  handler: createHandler({
    authenticate: createAuthenticator({ tenantId: process.env.TENANT_ID, clientId: process.env.API_CLIENT_ID }),
    targets: parseTargets(process.env.TARGETS),
    createItem: createGraphWriter()
  })
});
