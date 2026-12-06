/* 클로드AI.js — 모든 앱 공통 Claude 호출 (중계 서버 방식)
   키는 브라우저·Drive·GitHub 어디에도 두지 않는다. 앱은 공통 출입증(blue10kp.gauth)의 구글 토큰만 중계 서버에 보낸다.
   쓰는 법(앱 폴더에 복사해 <script src="클로드AI.js?v=1"></script>):
     const r = await ClaudeAI.ask({ app: "앱폴더명", prompt: "…" });            // r.text
     const r = await ClaudeAI.ask({ app, system, prompt, schema: {…} });       // r.data = JSON 결과
     const r = await ClaudeAI.ask({ app, messages: [{role:"user",content:[{type:"image",source:{type:"base64",media_type:"image/jpeg",data}},{type:"text",text:"…"}]}] });
   옵션: model(claude-opus-5-5 기본 / claude-sonnet-5-5 / claude-haiku-5-5), maxTokens(기본 4096), effort(medium 기본), timeoutMs(기본 90초)
   실패하면 Error를 던진다(err.message는 화면에 그대로 보여도 되는 한국어). 앱은 실패해도 멈추지 말고 직접 입력으로 넘어간다. */
(function (g) {
  var RELAY = "https://onething-claude-relay.blue10kp.workers.dev";

  function token() {
    try {
      var a = JSON.parse(localStorage.getItem("blue10kp.gauth") || "null");
      if (a && a.token && a.exp > Date.now() + 30000) return a.token;
    } catch (e) {}
    return "";
  }

  async function ask(opt) {
    opt = opt || {};
    var tok = opt.token || token();
    if (!tok) throw new Error("구글 로그인이 끝나 AI를 쓸 수 없어요. 다시 로그인해 주세요");
    var body = { app: opt.app || location.pathname.split("/")[1] || "" };
    ["prompt", "messages", "system", "schema", "model", "maxTokens", "effort"].forEach(function (k) {
      if (opt[k] != null) body[k] = opt[k];
    });
    var ac = new AbortController();
    var t = setTimeout(function () { ac.abort(); }, opt.timeoutMs || 90000);
    var res;
    try {
      res = await fetch(opt.relay || RELAY, {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: "Bearer " + tok },
        body: JSON.stringify(body),
        signal: ac.signal,
      });
    } catch (e) {
      throw new Error(e && e.name === "AbortError" ? "AI 응답이 너무 늦어요. 잠시 뒤 다시 해 주세요" : "AI 서버에 연결하지 못했어요");
    } finally {
      clearTimeout(t);
    }
    var j = null;
    try { j = await res.json(); } catch (e) {}
    if (!res.ok || !j) {
      var err = new Error((j && j.error) || "AI 요청 실패 (" + res.status + ")");
      err.status = res.status;
      err.why = j && j.why;
      throw err;
    }
    return j; // { text, data?, cut, stop, model, usage }
  }

  g.ClaudeAI = { ask: ask, relay: RELAY };
})(window);
