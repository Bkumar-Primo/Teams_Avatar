import Fastify from "fastify";
import cors from "@fastify/cors";
import staticPlugin from "@fastify/static";
import { config } from "dotenv";
import { resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { existsSync } from "node:fs";
import conversationRoutes from "./routes/conversation.js";

config(); // load .env

const __dirname = dirname(fileURLToPath(import.meta.url));
const isProd = process.env.NODE_ENV === "production";

const server = Fastify({ logger: true });

// CORS
await server.register(cors, { origin: "*" });

// In production: serve built React files from dist/client
if (isProd) {
  const clientDist = resolve(__dirname, "../../dist/client");
  if (existsSync(clientDist)) {
    await server.register(staticPlugin, {
      root: clientDist,
      prefix: "/",
    });

    // SPA fallback — serve index.html for all non-API routes
    server.setNotFoundHandler((req, reply) => {
      if (req.url.startsWith("/api")) {
        return reply.status(404).send({ error: "Not found" });
      }
      return reply.sendFile("index.html");
    });
  }
}

// Register API routes
await server.register(conversationRoutes);

// Start
try {
  const PORT = process.env.NODE_ENV === "production" ? 3000 : 3001;
  await server.listen({ port: PORT, host: "0.0.0.0" });
  console.log(`✅ Server running on http://localhost:${PORT}`);
} catch (err) {
  server.log.error(err);
  process.exit(1);
}