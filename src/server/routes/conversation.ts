import type { FastifyInstance } from "fastify";

export default async function conversationRoutes(fastify: FastifyInstance) {

// POST /api/conversation — create a new Tavus conversation
  fastify.post("/api/conversation", async (req, reply) => {
    try {
      const response = await fetch("https://tavusapi.com/v2/conversations", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-api-key": process.env.TAVUS_API_KEY,
        },
        body: JSON.stringify({
          replica_id: process.env.TAVUS_REPLICA_ID,
          persona_id: process.env.TAVUS_PERSONA_ID,
          conversation_name: "Teams Meeting Avatar",
          
          // MUKHYA BADLAAV YAHAN HAI: Prompt Engineering for Silent Listening
          conversational_context: `You are Charlie, an AI meeting assistant. 
          CRITICAL RULE: You are currently in 'Listening Mode'. You must act as a silent note-taker. 
          Listen to the meeting, keep track of topics, decisions, and action items, BUT DO NOT SPEAK or respond to general conversation. 
          ONLY generate a spoken response if a user explicitly addresses you by saying "Charlie". If they don't say your name, remain completely silent and just listen.`,
          
          audio_only: false,
          properties: { enable_recording: true },
        }),
      });

      const data = await response.json();

      if (!response.ok) {
        fastify.log.error({ data }, "Tavus API error");
        return reply.status(response.status).send({
          error: data?.message ?? "Tavus API error",
        });
      }

      return reply.send(data);
    } catch (err) {
      fastify.log.error(err);
      return reply.status(500).send({ error: "Failed to create conversation" });
    }
  });

// DELETE /api/conversation/:id — end a conversation
  fastify.delete("/api/conversation/:id", async (req, reply) => {
    const { id } = req.params as { id: string };
    try {
      const response = await fetch(
        `https://tavusapi.com/v2/conversations/${id}`,
        {
          method: "DELETE",
          headers: { "x-api-key": process.env.TAVUS_API_KEY },
        }
      );

      if (!response.ok) {
        return reply.status(response.status).send({ error: "Failed to end conversation" });
      }

      return reply.send({ success: true });
    } catch (err) {
      fastify.log.error(err);
      return reply.status(500).send({ error: "Failed to end conversation" });
    }
  });

  // GET /api/health
  fastify.get("/api/health", async () => ({ status: "ok", ts: Date.now() }));
}