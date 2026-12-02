import "dotenv/config";
import { randomBytes } from "node:crypto";

export const nodeEnv = process.env.NODE_ENV || "development";
export const port = Number(process.env.PORT) || 8000;
// Must include the target database name in its path (e.g. .../structurology_int_dev?ssl=...)
// so every environment writes to one explicit, named database instead of
// whatever Mongo defaults to when a connection string omits one.
export const mongoUri = process.env.A_FRAME_MONGODB_URI || process.env.MONGODB_URI || "mongodb://127.0.0.1:27017/aframe";
export const clientUrl = process.env.CLIENT_URL || "https://spileplus-frame.vercel.app";
// Dev-only convenience switch (see app.js CORS setup) - flips CORS from
// "localhost only" to also accepting the frontend over the home LAN (e.g.
// a phone hitting http://192.168.x.x:3000). Defaults off; only ever
// consulted when nodeEnv !== "production".
export const allowLanAccess = process.env.ALLOW_LAN_ACCESS === "true";
export const jwt = {
  // Random fallback => sessions reset on restart (never a guessable default).
  accessSecret:
    process.env.JWT_ACCESS_SECRET || process.env.JWT_SECRET || randomBytes(48).toString("base64url"),
  accessExpiresIn: process.env.JWT_ACCESS_EXPIRES_IN || "30d",
  refreshSecret: process.env.JWT_REFRESH_SECRET || "changeme-refresh-secret",
  refreshExpiresIn: process.env.JWT_REFRESH_EXPIRES_IN || "30d",
};
export const smtp = {
  host: process.env.SMTP_HOST || "smtp.gmail.com",
  port: Number(process.env.SMTP_PORT) || 465,
  username: process.env.SMTP_USERNAME,
  password: process.env.SMTP_PASSWORD,
  from: process.env.SMTP_FROM || process.env.SMTP_USERNAME,
};
export const msGraph = {
  tenantId: process.env.MS_TENANT_ID,
  clientId: process.env.MS_CLIENT_ID,
  clientSecret: process.env.MS_CLIENT_SECRET,
  siteUrl: process.env.MS_SITE_URL,
  listName: process.env.MS_LIST_NAME,
  mailUser: process.env.MS_MAIL_USER
};
export const msBuildingGraph = {
  siteUrl: process.env.MS_BUILDING_SITE_URL,
  listName: process.env.MS_BUILDING_LIST_NAME,
};
// Same SharePoint site as msBuildingGraph above, but a separate list ("the
// Building Finance table") holding one row per building's Proposal &
// Financial data, kept in sync both ways — see pushProposalFinancialToSharePoint
// and syncFinanceFromSharePoint in buildingController.js.
export const msBuildingFinanceGraph = {
  siteUrl: process.env.MS_BUILDING_SITE_URL,
  listName: process.env.MS_BUILDING_FINANCE_LIST_NAME,
};
// Teams "Workflows" incoming webhook URL - optional, Teams delivery no-ops
// when unset (see notifyAssignmentChangeTeams in notificationService.js).
export const teamsWebhookUrl = process.env.TEAMS_WEBHOOK_URL || "";
// The SW Plan Extractor's Python pipeline (see python_service/) - run as a
// short-lived child process per request, spawned directly by
// swplanController.js, rather than a separate always-on microservice.
// Overrides the interpreter used to run it; unset falls back to the
// service's own virtualenv when present, then to "python3"/"python" on
// PATH (see swplanController.js's resolvePythonExecutable).
export const pythonExecutable = process.env.PYTHON_EXECUTABLE || "";
