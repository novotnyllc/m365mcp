export const tid = "d1e0be85-f14a-4712-9cb3-cbda6abffec2";
export const oid = "9276dc60-b53a-4322-9060-9549eb71650a";
export const env = {
  PUBLIC_BASE_URL: "https://mcp.example.com",
  ALLOWED_HOSTS: "mcp.example.com",
  ALLOWED_TENANTS: "example.org,Partner.test",
  ENTRA_CLIENT_ID: "9bf956f0-fb27-49a3-b155-b104a9388a2b",
  UAMI_CLIENT_ID: "10c0459c-baaa-49ee-a65f-3b70c70557ab",
  COSMOS_ENDPOINT: "https://db.documents.azure.com/",
  COSMOS_DATABASE: "sessions",
  ALLOWED_SCOPES: "api://custom/access_as_user",
  MASTER_KEYS: JSON.stringify({ current: Buffer.alloc(32, 1).toString("base64") }),
  PRESETS: JSON.stringify([
    { name: "Read-Only", origin: "http://127.0.0.1:3001" },
    { name: "Full Access", origin: "http://127.0.0.1:3000" },
  ]),
};
