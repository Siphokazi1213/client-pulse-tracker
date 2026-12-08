import { NextRequest, NextResponse } from "next/server";

export async function POST(req: NextRequest) {
  try {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      return NextResponse.json(
        { error: "Missing GEMINI_API_KEY in server environment variables." },
        { status: 500 }
      );
    }

    const body = await req.json();
    const { imageBase64, mimeType, mode } = body as {
      imageBase64?: string;
      mimeType?: string;
      mode?: "clients" | "slip";
    };

    if (!imageBase64 || !mimeType || !mode) {
      return NextResponse.json(
        { error: "Missing imageBase64, mimeType, or mode." },
        { status: 400 }
      );
    }

    const prompt =
      mode === "clients"
        ? `You are a South African administrative assistant extracting client billing rows from a photo of a handwritten notebook, printed sheet, or WhatsApp screenshot.
Extract every client row visible in the image.
Rules:
- Normalize South African phone numbers to start with 27 (e.g. 082 123 4567 -> 27821234567). Leave empty string "" if missing.
- Extract numeric ZAR amounts only (e.g. "R 1,250.00" -> 1250). Use 0 if unclear.
- Set serviceType to "Ad-Hoc" if the row indicates once-off, tree felling, load removal, or ad-hoc; otherwise default to "Monthly".
Return ONLY valid JSON matching this exact structure:
{
  "clients": [
    {
      "name": "Client or Complex Name",
      "phone": "27820000000",
      "email": "",
      "expectedAmount": 850,
      "serviceType": "Monthly"
    }
  ]
}`
        : `You are a South African bookkeeper reading a till slip, fuel receipt, or supplier invoice photo.
Extract the merchant name, concise description of items purchased, total ZAR amount paid, receipt date (YYYY-MM-DD), and best matching category from:
["Fortnightly Wages", "Extra Staff Payment", "Rent & Premises", "Vehicle Service & Maintenance", "Fuel & Equipment", "Other"].
Also include the raw readable text lines from the receipt.
Return ONLY valid JSON matching this exact structure:
{
  "title": "Merchant - Main Item(s)",
  "amount": 345.5,
  "date": "2026-12-07",
  "category": "Fuel & Equipment",
  "rawText": "Full readable text lines from slip"
}`;

    const geminiResponse = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          contents: [
            {
              parts: [
                { text: prompt },
                {
                  inline_data: {
                    mime_type: mimeType,
                    data: imageBase64,
                  },
                },
              ],
            },
          ],
          generationConfig: {
            responseMimeType: "application/json",
            temperature: 0.1,
          },
        }),
      }
    );

    if (!geminiResponse.ok) {
      const errText = await geminiResponse.text();
      return NextResponse.json(
        { error: `Vision API error (${geminiResponse.status}): ${errText}` },
        { status: 502 }
      );
    }

    const result = await geminiResponse.json();
    const rawJsonText =
      result?.candidates?.[0]?.content?.parts?.[0]?.text || "{}";
    const parsed = JSON.parse(rawJsonText);

    return NextResponse.json(parsed);
  } catch (err: unknown) {
    const message =
      err instanceof Error ? err.message : "Failed to process receipt/list image.";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}