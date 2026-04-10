import type { VercelRequest, VercelResponse } from '@vercel/node';

export default async function handler(req: VercelRequest, res: VercelResponse) {
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method Not Allowed' });
  }

  try {
    const response = await fetch("https://tavusapi.com/v2/conversations", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": process.env.TAVUS_API_KEY as string,
      },
      body: JSON.stringify({
        replica_id: process.env.TAVUS_REPLICA_ID,
        persona_id: process.env.TAVUS_PERSONA_ID,
        conversation_name: "Teams Meeting Avatar",
        
        // MUKHYA BADLAAV: Prompt Engineering for Silent Listening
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
      console.error("Tavus API error:", data);
      return res.status(response.status).json({
        // biome-ignore lint/suspicious/noExplicitAny: <explanation>
        error: (data as any)?.message ?? "Tavus API error",
      });
    }

    return res.status(200).json(data);
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: "Failed to create conversation" });
  }
}