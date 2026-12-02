import { msGraph } from "./env.js";

// Client-credentials (app-only) auth against Microsoft Graph, shared by
// everything that talks to Graph (SharePoint reads, mail sending).
let cachedToken = null;
let tokenExpiresAt = 0;

export const getGraphAccessToken = async () => {
  if (cachedToken && Date.now() < tokenExpiresAt - 60_000) {
    return cachedToken;
  }

  const { tenantId, clientId, clientSecret } = msGraph;
  if (!tenantId || !clientId || !clientSecret) {
    throw new Error(
      "Microsoft Graph is not configured: set MS_TENANT_ID, MS_CLIENT_ID and MS_CLIENT_SECRET"
    );
  }

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });

  const response = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body,
    }
  );

  if (!response.ok) {
    throw new Error(`Failed to get Microsoft Graph access token: ${await response.text()}`);
  }

  const data = await response.json();
  cachedToken = data.access_token;
  tokenExpiresAt = Date.now() + data.expires_in * 1000;
  return cachedToken;
};

// Client-credentials auth against SharePoint's own REST API (a different
// resource/audience than Graph — "https://<hostname>/.default" rather than
// "https://graph.microsoft.com/.default"), needed for endpoints Graph has no
// equivalent for, like _api/web/ensureuser (see ensureUserInSite in
// graphService.js). Uses the same app registration/client secret as Graph,
// but that app must *also* be granted an Application permission on the
// legacy "SharePoint" API (resource id 00000003-0000-0ff1-ce00-000000000000
// — e.g. Sites.FullControl.All) with admin consent; the Graph-side
// permission alone does not cover this. Cached per hostname since different
// SharePoint sites can live on different tenant hostnames.
const spTokenCache = new Map(); // hostname -> { token, expiresAt }

export const getSharePointAccessToken = async (hostname) => {
  const cached = spTokenCache.get(hostname);
  if (cached && Date.now() < cached.expiresAt - 60_000) {
    return cached.token;
  }

  const { tenantId, clientId, clientSecret } = msGraph;
  if (!tenantId || !clientId || !clientSecret) {
    throw new Error(
      "Microsoft Graph is not configured: set MS_TENANT_ID, MS_CLIENT_ID and MS_CLIENT_SECRET"
    );
  }

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: `https://${hostname}/.default`,
    grant_type: "client_credentials",
  });

  const response = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body,
    }
  );

  if (!response.ok) {
    throw new Error(`Failed to get SharePoint access token: ${await response.text()}`);
  }

  const data = await response.json();
  spTokenCache.set(hostname, {
    token: data.access_token,
    expiresAt: Date.now() + data.expires_in * 1000,
  });
  return data.access_token;
};
