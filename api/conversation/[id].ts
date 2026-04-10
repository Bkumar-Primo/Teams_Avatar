import type { VercelRequest, VercelResponse } from '@vercel/node';

export default async function handler(req: VercelRequest, res: VercelResponse) {
  if (req.method !== 'DELETE') {
    return res.status(405).json({ error: 'Method Not Allowed' });
  }

  const { id } = req.query;

  try {
    const response = await fetch(
      `https://tavusapi.com/v2/conversations/${id}`,
      {
        method: "DELETE",
        headers: { "x-api-key": process.env.TAVUS_API_KEY as string },
      }
    );

    if (!response.ok) {
      return res.status(response.status).json({ error: "Failed to end conversation" });
    }

    return res.status(200).json({ success: true });
  } catch (err) {
    console.error(err);
    return res.status(500).json({ error: "Failed to end conversation" });
  }
}