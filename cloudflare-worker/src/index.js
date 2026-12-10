const GAS_BRIDGE_URL = "https://script.google.com/macros/s/AKfycbxZb93NPL8KlzKYfMesRv_kG4Rhj6y7EH4OU60z0-B7hHPtx3ct8hONCtnh8k7ALSc/exec";

export default {
  async fetch(request, env, ctx) {
    if (request.method !== "POST") {
      return new Response("SeaTalk Bridge Worker is LIVE!", { status: 200 });
    }

    const rawBody = await request.text();
    let body = {};
    try {
      body = JSON.parse(rawBody);
    } catch (e) {}

    // 1. Direct HTTP 200 OK JSON response para sa SeaTalk Event Verification (walang 302 redirect)
    if (body.event_type === "event_verification" && body.event && body.event.seatalk_challenge) {
      return new Response(
        JSON.stringify({ seatalk_challenge: body.event.seatalk_challenge }),
        {
          status: 200,
          headers: { "Content-Type": "application/json" }
        }
      );
    }

    // 2. Ipasa sa Google Apps Script Bridge ang @Inbound Update group chat mentions
    ctx.waitUntil(
      fetch(GAS_BRIDGE_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: rawBody,
        redirect: "follow"
      })
    );

    return new Response(JSON.stringify({ code: 0 }), {
      status: 200,
      headers: { "Content-Type": "application/json" }
    });
  }
};
