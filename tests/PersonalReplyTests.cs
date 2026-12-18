using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using KakaotalkBot;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

internal static partial class PersonalReplyTests
{
    private static int checks;
    private static DateTime now;
    private static void Check(bool value, string description) { if (!value) throw new Exception(description); checks++; }
    private static void Reject(Action action) { try { action(); } catch (InvalidOperationException) { checks++; return; } catch (ArgumentException) { checks++; return; } throw new Exception("Expected rejection"); }
    private static void Wait(Func<bool> ready, Action tick = null)
    {
        for (int i = 0; i < 300; i++) { if (tick != null) tick(); if (ready()) return; Thread.Sleep(10); }
        throw new Exception("Test timed out");
    }
    private static ChatRoomInfo Room(long chat, long user, string name)
    { return new ChatRoomInfo { ChatId = chat, DirectUserId = user, Name = name, Kind = "DirectChat", AccountPath = "synthetic-account", ProcessId = 99 }; }
    private static ChatMessage Message(long chat, long log, string text, bool own = false, bool history = false)
    { return new ChatMessage { ChatId = chat, LogId = log, AuthorId = own ? 1 : chat + 100, IsDirect = true, IsOwn = own, IsHistory = history, Message = text, SendAt = new DateTimeOffset(now).ToUnixTimeSeconds() }; }
    private static PersonalReplyDecision Reply(string text) { return new PersonalReplyDecision { Action = "reply", Text = text, Reason = "" }; }
    private static string Response(string action, string text)
    {
        return new JObject { { "status", "completed" }, { "output", new JArray(new JObject {
            { "type", "message" }, { "content", new JArray(new JObject { { "type", "output_text" },
                { "text", new JObject { { "action", action }, { "text", text }, { "reason", "확인 필요" } }.ToString(Formatting.None) } }) } }) } }.ToString();
    }
    private sealed class FakeAi : IPersonalReplyAi
    {
        internal sealed class Call { internal PersonalReplyPrompt Prompt; internal CancellationToken Token; internal TaskCompletionSource<PersonalReplyDecision> Result = new TaskCompletionSource<PersonalReplyDecision>(); }
        private readonly List<Call> calls = new List<Call>();
        internal int Count { get { lock (calls) return calls.Count; } }
        internal Call At(int index) { lock (calls) return calls[index]; }
        public Task<PersonalReplyDecision> Generate(PersonalReplyPrompt prompt, CancellationToken token)
        { lock (calls) { var call = new Call { Prompt = prompt, Token = token }; calls.Add(call); return call.Result.Task; } }
    }
    private sealed class Handler : HttpMessageHandler
    {
        internal string Url, Authorization, Json;
        internal HttpStatusCode Code = HttpStatusCode.OK;
        internal string ErrorBody = "secret-error-details";
        internal string SuccessBody;
        internal TimeSpan? RetryAfter;
        internal int Requests;
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
        {
            token.ThrowIfCancellationRequested(); Requests++; Url = request.RequestUri.ToString(); Authorization = request.Headers.Authorization.ToString();
            Json = await request.Content.ReadAsStringAsync();
            var result = new HttpResponseMessage(Code) { Content = new StringContent(Code == HttpStatusCode.OK ? SuccessBody ?? Response("reply", "응 ㅎㅎ") : ErrorBody) };
            if (RetryAfter.HasValue) result.Headers.RetryAfter = new System.Net.Http.Headers.RetryConditionHeaderValue(RetryAfter.Value);
            return result;
        }
    }
    [STAThread] private static int Main(string[] arguments)
    {
#if PERSONAL_AI_UI
        UiPreview(); return 0;
#else
        if (arguments.Contains("--ui")) { UiPreview(); return 0; }
        try { Run(); Console.WriteLine("PASS: " + checks + " personal AI checks (synthetic contacts, fake HTTP, no chat sends)"); return 0; }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
#endif
    }
    private static void Run()
    {
        ContactNoteSelection();
        GroupReplySelection();
        PersonMemoryChecks();
        InterruptedTextInput();
        ActionChoices();
        var config = new PersonalReplySettings();
        Reject(() => config.GetApiKey()); config.SetApiKey("test-only-secret");
        Check(config.GetApiKey() == "test-only-secret" && !JsonConvert.SerializeObject(config).Contains("test-only-secret"), "API key is encrypted at rest");
        Reject(() => config.SetApiKey("key\r\nheader"));
        var a = Room(10, 110, "친구 A"); var b = Room(20, 120, "직장 동료 B");
        Check(a.IsPersonalDirect && !new ChatRoomInfo { Kind = "OD", LinkId = 3, DirectUserId = 110 }.IsPersonalDirect, "Open direct chats excluded");
        Check(ChatDatabaseReceiver.MatchesPersonalRoom(a, new[] { a, b }), "Unique personal target matches");
        Reject(() => new ChatDatabaseReceiver(new[] { new ChatRoomInfo { Kind = "OD" } }, true));
        var duplicate = Room(30, 130, "친구 A");
        Check(!ChatDatabaseReceiver.MatchesPersonalRoom(a, new[] { a, duplicate }), "Duplicate room title blocked");
        var changed = Room(10, 999, "친구 A");
        Check(!ChatDatabaseReceiver.MatchesPersonalRoom(a, new[] { changed }), "Changed recipient blocked");
        changed = Room(10, 110, "이름 변경");
        Check(!ChatDatabaseReceiver.MatchesPersonalRoom(a, new[] { changed }), "Changed title blocked");
        var prompt = new PersonalReplyPrompt { OwnerNotes = "반말", ContactNotes = "오래된 친구", History = new List<PersonalTurn> {
            new PersonalTurn { Own = true, Text = "ㅋㅋ 그렇지", At = 1 }, new PersonalTurn { Own = false, Text = "안녕", At = 2 } } };
        JObject body = PersonalReplyAi.BuildRequest(config.Model, prompt);
        Check((bool)body["store"] == false && (string)body["text"]["format"]["type"] == "json_schema", "Stateless structured request");
        Check(!body.ContainsKey("tools") && !body.ContainsKey("previous_response_id"), "No tool access or cross-contact response state");
        Check(PersonalReplyAi.Parse(Response("reply", "안녕 ㅎㅎ")).Text == "안녕 ㅎㅎ", "Natural reply parsing");
        Check(PersonalReplyAi.Parse(Response("reply", "씨발")).Text == "**", "Existing profanity filter retained");
        Check(PersonalReplyAi.Parse(Response("hold", "")).Action == "hold", "Hold decision parsed");
        Reject(() => PersonalReplyAi.Parse(Response("reply", " ")));
        Reject(() => PersonalReplyAi.Parse(Response("reply", new string('가', 601))));
        Reject(() => PersonalReplyAi.Parse(Response("other", "hello")));
        Reject(() => PersonalReplyAi.Parse("{\"status\":\"incomplete\",\"output\":[]}"));
        Reject(() => PersonalReplyAi.Parse("not json"));
        Check(PersonalReplyAi.Parse("{\"status\":\"completed\",\"output\":[{\"type\":\"message\",\"content\":[{\"type\":\"refusal\"}]}]}").Action == "hold", "Refusal not sent");
        var handler = new Handler();
        using (var ai = new PersonalReplyAi("test-key", config.Model, handler))
        {
            Check(ai.Generate(prompt, CancellationToken.None).GetAwaiter().GetResult().Text == "응 ㅎㅎ", "HTTP reply round trip");
            Check(handler.Url == "https://api.openai.com/v1/responses" && handler.Authorization == "Bearer test-key", "Fixed official endpoint and auth");
            Check((bool)JObject.Parse(handler.Json)["store"] == false, "Storage disabled on wire");
            handler.Code = HttpStatusCode.Unauthorized;
            try { ai.Generate(prompt, CancellationToken.None).GetAwaiter().GetResult(); throw new Exception("Expected 401"); }
            catch (InvalidOperationException error) { Check(error.Message.Contains("401") && !error.Message.Contains("secret-error-details"), "HTTP error redacts response body"); }
            foreach (var pair in new[] {
                new[] { "credit_balance_exhausted", "크레딧이 소진" },
                new[] { "organization_spend_limit_exceeded", "조직의 API 지출 한도" },
                new[] { "project_spend_limit_exceeded", "프로젝트의 지출 한도" },
                new[] { "organization_usage_limit_exceeded", "승인된 API 사용 한도" },
                new[] { "insufficient_quota", "API 잔액 또는 사용 한도" } })
            {
                handler.Code = (HttpStatusCode)429;
                handler.ErrorBody = new JObject { { "error", new JObject { { "code", pair[0] }, { "type", "insufficient_quota" }, { "message", "secret-key-and-organization" } } } }.ToString();
                int previousRequests = handler.Requests;
                try { ai.Generate(prompt, CancellationToken.None).GetAwaiter().GetResult(); throw new Exception("Expected 429"); }
                catch (InvalidOperationException error) { Check(error.Message.Contains(pair[1]) && !error.Message.Contains("secret-key"), "Specific quota cause without private raw response"); }
                Check(handler.Requests == previousRequests + 1, "Quota failures are not retried");
            }
            handler.ErrorBody = "{\"error\":{\"type\":\"rate_limit_error\",\"code\":\"slow_down\"}}";
            handler.RetryAfter = TimeSpan.FromSeconds(37);
            try { ai.Generate(prompt, CancellationToken.None).GetAwaiter().GetResult(); throw new Exception("Expected rate limit"); }
            catch (InvalidOperationException error) { Check(error.Message.Contains("요청 속도") && error.Message.Contains("37초"), "Retry-After shown for rate limiting"); }
        }
        Check(PersonalReplyAi.DescribeError(429, "<html>secret</html>").Contains("상세 원인을 확인하지 못"), "Unknown 429 does not guess billing cause");
        Check(!PersonalReplyAi.DescribeError(429, "{\"error\":{\"code\":{\"secret\":\"key\"}}}").Contains("secret"), "Malformed error shape is safe");
        now = new DateTime(2026, 11, 24, 0, 0, 0, DateTimeKind.Utc);
        var fake = new FakeAi(); int sends = 0;
        var engine = new PersonalReplyCoordinator(new[] { a, b }, config, fake, false, (ticket, token) => { sends++; return Task.FromResult(0); }, () => now);
        engine.Receive(Message(10, 1, "A에게만 쓰는 말투 ㅋㅋ", true, true)); engine.Receive(Message(20, 1, "B의 비공개 내용", false, true));
        now = now.AddSeconds(20); engine.Tick(); Check(fake.Count == 0, "Imported history never triggers replies");
        var stale = Message(10, 99, "오래된 연락"); stale.SendAt -= 600; engine.Receive(stale); engine.Tick();
        Check(fake.Count == 0, "Old offline backlog does not trigger replies");
        engine.Receive(Message(10, 2, "첫 메시지")); engine.Receive(Message(10, 2, "중복"));
        now = now.AddMilliseconds(500); engine.Tick(); Check(fake.Count == 0, "Debounce before reply");
        engine.Receive(Message(10, 3, "두 번째 메시지")); now = now.AddMilliseconds(750); engine.Tick();
        Check(fake.Count == 0, "New inbound restarts the one-second batching window");
        now = now.AddMilliseconds(250); engine.Tick(); Wait(() => fake.Count == 1);
        Check(fake.At(0).Prompt.History.Count == 4 && fake.At(0).Prompt.History.All(t => !t.Text.Contains("B의")), "Batching, dedup and contact isolation");
        fake.At(0).Result.SetResult(Reply("응 뭐해 ㅎㅎ")); Wait(() => engine.View().First().Preview.Length > 0, engine.Tick);
        Check(sends == 0 && engine.View().First().Status.Contains("전송하지"), "Preview never sends"); engine.Stop().GetAwaiter().GetResult();

        fake = new FakeAi(); PersonalReplyTicket pendingTicket = null; var delivery = new TaskCompletionSource<int>();
        engine = new PersonalReplyCoordinator(new[] { a }, config, fake, true, (ticket, token) => { pendingTicket = ticket; sends++; return delivery.Task; }, () => now);
        engine.Receive(Message(10, 10, "안녕")); now = now.AddSeconds(9); engine.Tick(); Wait(() => fake.Count == 1);
        engine.Receive(Message(10, 11, "내가 직접 답할게", true));
        Check(fake.At(0).Token.IsCancellationRequested, "Manual reply cancels AI request");
        fake.At(0).Result.SetResult(Reply("낡은 답장")); Thread.Sleep(20); engine.Tick();
        engine.Receive(Message(10, 12, "추가 연락")); now = now.AddSeconds(30); engine.Tick();
        Check(sends == 0 && fake.Count == 1 && engine.View().First().Status.Contains("직접 답장"), "Manual takeover remains paused");
        engine.Resume(10); engine.Tick(); Check(fake.Count == 1, "Resume does not replay old messages");
        engine.Receive(Message(10, 13, "새 대화")); now = now.AddSeconds(9); engine.Tick(); Wait(() => fake.Count == 2);
        fake.At(1).Result.SetResult(Reply("좋아 ㅎㅎ")); Wait(() => engine.View().First().Preview == "좋아 ㅎㅎ", engine.Tick);
        now = now.AddSeconds(1); Wait(() => pendingTicket != null, engine.Tick);
        Check(engine.CanSend(pendingTicket), "Current reply ticket accepted");
        engine.Receive(Message(10, 14, "정정할게"));
        Check(!engine.CanSend(pendingTicket), "New inbound invalidates queued reply");
        Check(!engine.TryBeginSend(pendingTicket), "Revoked reply exits before sending");
        delivery.SetResult(0); Thread.Sleep(20); engine.Tick(); now = now.AddSeconds(9); engine.Tick(); Wait(() => fake.Count == 3);
        Check(fake.At(2).Prompt.History.Last().Text == "정정할게", "Cancelled queued send regenerates from newest message");
        fake.At(2).Result.SetResult(new PersonalReplyDecision { Action = "hold", Text = "", Reason = "일정 확인 필요" });
        Wait(() => engine.View().First().Status.Contains("직접 확인 필요"), engine.Tick);
        int beforeHold = sends; engine.Receive(Message(10, 15, "그래")); now = now.AddSeconds(20); engine.Tick(); Check(sends == beforeHold && fake.Count == 3, "Hold pauses automatic responses");
        engine.Stop().GetAwaiter().GetResult(); Check(!engine.CanSend(pendingTicket), "Stop revokes outstanding send tickets");

        fake = new FakeAi(); pendingTicket = null;
        engine = new PersonalReplyCoordinator(new[] { a }, config, fake, true, (ticket, token) => { pendingTicket = ticket; return Task.FromResult(0); }, () => now);
        engine.Receive(Message(10, 29, "그동안 많이 힘들었겠다", true, true));
        engine.Receive(Message(10, 30, "안녕")); now = now.AddSeconds(9); engine.Tick(); Wait(() => fake.Count == 1);
        fake.At(0).Result.SetResult(Reply("안녕\nㅎㅎ")); Wait(() => engine.View().First().Preview == "안녕\nㅎㅎ", engine.Tick);
        now = now.AddSeconds(1); Wait(() => pendingTicket != null, engine.Tick);
        Check(engine.TryBeginSend(pendingTicket), "Current reply can start sending"); engine.Receive(Message(10, 31, "안녕\r\nㅎㅎ", true)); engine.Tick();
        Check(engine.View().First().Status.Contains("전송 확인"), "Own AI echo is not manual takeover");
        engine.Receive(Message(10, 32, "장난은 그만하고 진짜 걱정돼 ㅋㅋ"));
        now = now.AddSeconds(1);
        Wait(() => fake.Count == 2, engine.Tick);
        var toneRequest = PersonalReplyAi.BuildRequest(config.Model, fake.At(1).Prompt);
        var toneContext = JObject.Parse((string)toneRequest["input"][0]["content"]);
        var turns = (JArray)toneContext["conversation"];
        Check((int)toneContext["owner_text_style"]["text_messages"] == 1 && (int)toneContext["owner_text_style"]["without_these_marks"] == 1 &&
            (int)toneContext["owner_text_style"]["with_ㅎ"] == 0 && (int)toneContext["owner_text_style"]["with_ㅋ"] == 0,
            "Neither the automated laugh nor the peer's laugh affects owner style on the next request");
        Check((string)turns[0]["text"] == "그동안 많이 힘들었겠다" && (bool)turns[2]["automatic_reply"] &&
            (bool)turns[3]["is_latest_message"] && (string)turns[3]["text"] == "장난은 그만하고 진짜 걱정돼 ㅋㅋ",
            "The model receives the change in tone, the actual words, and the automated reply in order");
        fake.At(1).Result.SetResult(Reply("어떤 게 제일 걱정돼?"));
        var unsupported = Message(10, 33, null); unsupported.IsUnsupported = true; engine.Receive(unsupported);
        Check(engine.View().First().Status.Contains("직접 확인"), "Unsupported media pauses instead of guessing"); engine.Stop().GetAwaiter().GetResult();

        fake = new FakeAi(); pendingTicket = null;
        engine = new PersonalReplyCoordinator(new[] { a }, config, fake, true, (ticket, token) => { pendingTicket = ticket; return Task.FromResult(0); }, () => now);
        engine.Receive(Message(10, 40, "테스트")); now = now.AddSeconds(9); engine.Tick(); Wait(() => fake.Count == 1);
        fake.At(0).Result.SetResult(Reply("응")); Wait(() => engine.View().First().Preview == "응", engine.Tick);
        now = now.AddSeconds(1); Wait(() => pendingTicket != null, engine.Tick); Check(engine.TryBeginSend(pendingTicket), "Current reply can start sending");
        now = now.AddSeconds(61); engine.Tick(); Check(engine.View().First().Status.Contains("전송 기록 미확인"), "Missing receipt pauses without repeat sends");
        engine.Stop().GetAwaiter().GetResult();
        ReplyTiming();
    }
    private static void PersonMemoryChecks()
    {
        now = DateTime.UtcNow;
        var room = Room(30, 0, "단톡방"); room.Kind = "MultiChat";
        var directory = Path.Combine(Path.GetTempPath(), "KakaoMemoryTest-" + Guid.NewGuid().ToString("N"));
        var path = Path.Combine(directory, "people.sqlite");
        int batches = 0;
        Func<JArray, CancellationToken, Task<JArray>> extract = (statements, token) =>
        {
            Interlocked.Increment(ref batches);
            var result = new JArray();
            foreach (JObject item in statements)
            {
                var quote = (string)item["text"];
                result.Add(new JObject { {"source", item["source"]}, {"quote", quote} });
                result.Add(new JObject { {"source", item["source"]}, {"quote", "invented by model"} });
            }
            return Task.FromResult(result);
        };
        try
        {
            var memory = new PersonalFactMemory(path, new[] { room }, extract);
            var ai = new FakeAi();
            var coordinator = new PersonalReplyCoordinator(new[] { room }, new PersonalReplySettings(), ai, false,
                (t, c) => Task.FromResult(0), () => now, memory: memory);
            var old = Message(30, 100, "나는 차를 좋아해", history: true);
            var live = Message(30, 101, "난 커피를 좋아해"); live.AuthorId = 200;
            live.Nickname = old.Nickname = "동명이인";
            coordinator.Receive(old); coordinator.Receive(live); coordinator.Receive(live);
            memory.Tick();
            Wait(() => memory.Recall(room, new long[] {130,200}).Count == 2);
            Check(ai.Count == 0 && batches == 1, "History and live facts are available in the running session before any reply");
            var update = Message(30, 103, "이제 커피 대신 보리차를 마셔"); update.AuthorId = 200;
            coordinator.Receive(update);
            var echo = Message(30, 102, "자동으로 보낸 답장", own: true);
            memory.Observe(room, echo, true);
            coordinator.Stop().GetAwaiter().GetResult();
            memory.Stop().GetAwaiter().GetResult();
            Check(batches == 1, "Stopping with a pending correction does not require another API call");

            memory = new PersonalFactMemory(path, new[] { room }, extract);
            memory.Observe(room, echo, false); // rediscovered in historical logs
            memory.Tick();
            Wait(() => memory.Recall(room, new long[] {200})[200].Count == 2);
            Check(batches == 2 && memory.Recall(room, new long[] {1}).Count == 0, "Restart resumes one batch and excludes known bot echoes");
            var recalled = memory.Recall(room, new long[] {130,200});
            Check(recalled[130].Count == 1 && (string)recalled[130][0]["quote"] == old.Message &&
                recalled[200].Count == 2 && (string)recalled[200][0]["quote"] == update.Message &&
                (string)recalled[200][1]["quote"] == live.Message, "Source-backed quotes stay with their sender and corrections are returned first");
            var otherRoom = Room(31, 130, "다른 방");
            var otherAccount = Room(30, 130, "같은 방 번호"); otherAccount.AccountPath = "another-account";
            Check(memory.Recall(otherRoom, new long[] {130}).Count == 0 && memory.Recall(otherAccount, new long[] {130}).Count == 0,
                "Facts stay in their source account and room");
            var nextAi = new FakeAi();
            var next = new PersonalReplyCoordinator(new[] { room }, new PersonalReplySettings(), nextAi, false,
                (t,c) => Task.FromResult(0), () => now, memory: memory);
            next.Receive(Message(30, 104, "뭐 마실까?")); now = now.AddSeconds(2);
            Wait(() => nextAi.Count == 1, next.Tick);
            var body = PersonalReplyAi.BuildRequest("test", nextAi.At(0).Prompt);
            var context = JObject.Parse((string)body["input"][0]["content"]);
            Check((string)context["speaker_memories"]["member_1"][0]["quote"] == old.Message &&
                !context.ToString().Contains(live.Message), "Next reply recalls the active speaker after a restart without including absent participants");
            nextAi.At(0).Result.SetResult(Reply("차 마실까?"));
            next.Stop().GetAwaiter().GetResult();
            memory.Stop().GetAwaiter().GetResult();
            using (var db = new ChatSqlite(path, false))
            {
                Check(db.Scalar("SELECT COUNT(*) FROM sources WHERE log IN (100,101,102) AND raw IS NULL") == 3 &&
                    !db.Query("SELECT facts FROM sources WHERE log=100")[0][0].ToString().Contains(old.Message),
                    "Processed source text is cleared and saved quotes are encrypted");
            }
            var handler = new Handler();
            var envelope = JObject.Parse(Response("reply", ""));
            envelope["output"][0]["content"][0]["text"] = "{\"facts\":[{\"source\":0,\"quote\":\"테스트\"}]}";
            handler.SuccessBody = envelope.ToString();
            using (var client = new PersonalReplyAi("fake", "test", handler))
                Check(client.ExtractMemories(new JArray(new JObject { {"source",0},{"text","테스트"} }), CancellationToken.None)
                    .GetAwaiter().GetResult().Count == 1 && (string)JObject.Parse(handler.Json)["text"]["format"]["name"] == "personal_memories",
                    "Memory extraction uses its structured response over the configured HTTP client");
        }
        finally { if (Directory.Exists(directory)) Directory.Delete(directory, true); }
    }

    private static void GroupReplySelection()
    {
        var group = Room(30, 0, "일반 단톡방");
        group.Kind = "MultiChat";
        Check(group.SupportsPersonalReply && ChatDatabaseReceiver.MatchesPersonalRoom(group, new[] { group }), "Ordinary group can be selected");
        var openGroup = Room(31, 0, "오픈 단톡방");
        openGroup.Kind = "OM";
        openGroup.LinkId = 1;
        Reject(() => new ChatDatabaseReceiver(new[] { openGroup }, false));

        now = DateTime.UtcNow;
        var ai = new FakeAi();
        var sent = new TaskCompletionSource<PersonalReplyTicket>();
        var replies = new PersonalReplyCoordinator(new[] { group }, new PersonalReplySettings(), ai, true,
            (ticket, token) => { sent.TrySetResult(ticket); return Task.FromResult(0); }, () => now);
        var history = Message(30, 1, "주말 이야기", history: true);
        history.AuthorId = 200;
        history.IsDirect = false;
        history.IsPersonal = true;
        replies.Receive(history);
        var latest = Message(30, 2, "나도 갈 수 있어");
        latest.IsDirect = false;
        latest.IsPersonal = true;
        replies.Receive(latest);
        now = now.AddSeconds(2);
        Wait(() => ai.Count == 1, replies.Tick);
        var prompt = ai.At(0).Prompt;
        var request = PersonalReplyAi.BuildRequest("test", prompt);
        var input = JObject.Parse((string)request["input"][0]["content"]);
        Check(prompt.IsGroup && (string)input["conversation"][0]["speaker"] != (string)input["conversation"][1]["speaker"] &&
            (bool)input["conversation"][1]["is_latest_message"], "Prompt distinguishes participants and marks the latest turn");
        Reject(() => PersonalReplyAi.Parse(Response("skip", "")));
        ai.At(0).Result.SetResult(new PersonalReplyDecision { Action = "reaction", Choice = "1200509_037", Text = "" });
        Wait(() => replies.View()[0].Preview == "[공감] 확인·알겠음", replies.Tick);
        now = now.AddSeconds(2);
        Wait(() => sent.Task.IsCompleted, replies.Tick);
        var reaction = sent.Task.Result;
        Check(reaction.Room == group && reaction.Action == "reaction" && reaction.Choice == "1200509_037" &&
            reaction.TargetAuthorId == latest.AuthorId && reaction.TargetLogId == latest.LogId && string.IsNullOrEmpty(reaction.Text),
            "Group acknowledgement reacts to the latest sender's message with no additional text");
        sent = new TaskCompletionSource<PersonalReplyTicket>();

        latest = Message(30, 3, "비 온다는데 이번 모임은 공원이랑 도서관 중에 어디가 좋을까?");
        latest.IsDirect = false;
        latest.IsPersonal = true;
        replies.Receive(latest);
        var pendingStatus = replies.View()[0].Status;
        replies.ReactionSelected(reaction);
        Check(replies.View()[0].Status == pendingStatus, "Confirmation of an earlier reaction preserves the newer pending turn");
        now = now.AddSeconds(2);
        Wait(() => ai.Count == 2, replies.Tick);
        var nextRequest = PersonalReplyAi.BuildRequest("test", ai.At(1).Prompt);
        var nextTurns = JObject.Parse((string)nextRequest["input"][0]["content"])["conversation"];
        Check((string)nextTurns[1]["owner_reaction"] == "확인·알겠음" && nextTurns[0]["owner_reaction"] == null &&
            nextTurns[2]["owner_reaction"] == null && input["conversation"][1]["owner_reaction"] == null,
            "Only the confirmed reaction appears on its original message in the next group request");
        ai.At(1).Result.SetResult(Reply("비 오면 도서관이 낫겠다"));
        Wait(() => replies.View()[0].Preview == "비 오면 도서관이 낫겠다", replies.Tick);
        now = now.AddSeconds(2);
        Wait(() => sent.Task.IsCompleted, replies.Tick);
        var delivered = sent.Task.Result;
        Check(delivered.Action == "reply" && delivered.Room == group && delivered.TargetLogId == latest.LogId && delivered.TargetAuthorId == latest.AuthorId,
            "Unmentioned group message can produce a reply for the correct room and author");
        replies.Stop().GetAwaiter().GetResult();
    }

    private sealed class TextInput : IMentionInput
    {
        internal int Sends, Clears;
        internal string Sent;
        private InputMentionSnapshot current = Snapshot("");
        private static InputMentionSnapshot Snapshot(string text)
        { return new InputMentionSnapshot { Text = text + "\r", Mentions = new InputMention[0] }; }
        internal void Edit(string text) { current = Snapshot(text); }
        public InputMentionSnapshot Read() { return current; }
        public void BeginMention(InputMentionSnapshot empty, string seed) { Edit(seed); }
        public InputMentionSnapshot Append(InputMentionSnapshot owned, string text)
        { Edit(owned.Text.TrimEnd('\r') + text); return current; }
        public void SendOnce(InputMentionSnapshot ready) { Sends++; Sent = ready.Text; Edit(""); }
        public void Clear(InputMentionSnapshot owned) { Clears++; Edit(""); }
        public void ChooseCandidate(InputMentionSnapshot seed) { throw new NotSupportedException(); }
        public InputMentionSnapshot Retarget(InputMentionSnapshot owned, long id) { throw new NotSupportedException(); }
    }

    private static void InterruptedTextInput()
    {
        var ticket = new PersonalReplyTicket { Text = "반가워" };
        Action<string> unexpectedPause = reason => { throw new Exception("Unexpected pause: " + reason); };
        for (int cancelAt = 1; cancelAt <= 4; cancelAt++)
        {
            var input = new TextInput();
            int stage = 0;
            Func<bool> current = () => ++stage != cancelAt;
            StaInputWorker.Instance.Invoke(() => PersonalReplyService.SendText(ticket, input, current, current, unexpectedPause));
            Check(input.Sends == 0 && input.Read().IsEmpty && input.Clears == (cancelAt == 1 ? 0 : 1),
                "Revocation during text preparation returns normally and clears only the owned draft");
        }
        var edited = new TextInput();
        int checksMade = 0;
        PersonalReplyService.SendText(ticket, edited, () =>
        {
            if (++checksMade == 1) return true;
            edited.Edit("내가 작성 중");
            return false;
        }, () => true, unexpectedPause);
        Check(edited.Sends == 0 && edited.Clears == 0 && edited.Read().Text == "내가 작성 중\r", "Manual edit survives cancellation");
        string pauseReason = null;
        PersonalReplyService.SendText(ticket, edited, () => true, () => true, reason => pauseReason = reason);
        Check(pauseReason != null && edited.Sends == 0 && edited.Clears == 0, "Existing manual draft pauses normally and remains intact");
        var next = new TextInput();
        StaInputWorker.Instance.Invoke(() => PersonalReplyService.SendText(ticket, next, () => true, () => true, unexpectedPause));
        Check(next.Sends == 1 && next.Sent == "반가워\r", "Next current reply sends once on the same worker");
    }

    private static void ReplyTiming()
    {
        // A legacy fixed delay must not slow down the new length-based timing.
        var config = JsonConvert.DeserializeObject<PersonalReplySettings>("{\"DelaySeconds\":60,\"OwnerNotes\":\"반말\",\"Contacts\":[]}");
        var room = Room(10, 110, "친구 A");
        foreach (var sample in new[] { new[] { 2, 1000 }, new[] { 40, 5000 }, new[] { 80, 10000 }, new[] { 600, 20000 } })
        {
            var fake = new FakeAi(); PersonalReplyTicket sent = null; int sends = 0;
            var engine = new PersonalReplyCoordinator(new[] { room }, config, fake, true,
                (ticket, token) => { Interlocked.Increment(ref sends); sent = ticket; return Task.FromResult(0); }, () => now);
            var incoming = Message(10, 100, "안녕");
            engine.Receive(incoming); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 1);
            var reply = new string('가', sample[0]); fake.At(0).Result.SetResult(Reply(reply));
            Wait(() => engine.View().First().Preview == reply, engine.Tick);
            now = now.AddMilliseconds(sample[1] - 1); engine.Tick(); Thread.Sleep(20);
            Check(sent == null && sends == 0, "No early send for " + sample[0] + " characters");
            now = now.AddMilliseconds(1); Wait(() => sent != null, engine.Tick);
            Check(sent.Text == reply && engine.CanSend(sent) && sent.Expires == DateTimeOffset.FromUnixTimeSeconds(incoming.SendAt).UtcDateTime.AddMinutes(5), "Send deadline follows the age of the incoming message");
            engine.Tick(); engine.Tick(); Thread.Sleep(20); Check(sends == 1, "Repeated ticks do not duplicate a delayed send");
            now = now.AddSeconds(31);
            Check(engine.CanSend(sent), "Queue delay over 30 seconds still allows a current reply");
            now = sent.Expires.AddSeconds(1);
            Check(!engine.TryBeginSend(sent) && engine.View().First().Status.Contains("새 메시지 대기"), "Expired input returns to waiting without throwing");
            engine.Stop().GetAwaiter().GetResult();
        }
        Check(PersonalReplyCoordinator.ReplyDelay(string.Concat(Enumerable.Repeat("\U0001F600", 16))) == TimeSpan.FromSeconds(2), "Emoji surrogate pairs count as visible characters");
        Check(PersonalReplyCoordinator.ReplyDelay(string.Concat(Enumerable.Repeat("e\u0301", 16))) == TimeSpan.FromSeconds(2), "Combining marks do not double typing time");

        foreach (var interruption in new[] { "incoming", "manual", "stop", "stale" })
        {
            var fake = new FakeAi(); PersonalReplyTicket sent = null; int sends = 0;
            var engine = new PersonalReplyCoordinator(new[] { room }, config, fake, true,
                (ticket, token) => { Interlocked.Increment(ref sends); sent = ticket; return Task.FromResult(0); }, () => now);
            engine.Receive(Message(10, 200, "긴 답장 질문")); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 1);
            var reply = new string('가', 160); fake.At(0).Result.SetResult(Reply(reply));
            Wait(() => engine.View().First().Preview == reply, engine.Tick); now = now.AddSeconds(2);
            if (interruption == "incoming")
            {
                engine.Receive(Message(10, 201, "정정한 새 질문")); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 2);
                Check(fake.At(1).Prompt.History.Last().Text == "정정한 새 질문", "New inbound replaces a reply waiting for its length deadline");
                fake.At(1).Result.SetResult(Reply("새 답장")); Wait(() => engine.View().First().Preview == "새 답장", engine.Tick);
                now = now.AddSeconds(1); Wait(() => sent != null, engine.Tick);
                now = now.AddSeconds(30); engine.Tick(); Thread.Sleep(20);
                Check(sends == 1 && sent.Text == "새 답장", "Only the replacement is sent after the old deadline passes");
            }
            else
            {
                if (interruption == "manual") engine.Receive(Message(10, 201, "내가 직접 답장", true));
                if (interruption == "stop") engine.Stop().GetAwaiter().GetResult();
                now = now.AddSeconds(interruption == "stale" ? 301 : 30); engine.Tick(); Thread.Sleep(20);
                Check(sends == 0 && sent == null, interruption + " cancels a delayed reply without sending it");
            }
            engine.Stop().GetAwaiter().GetResult();
        }

        var quickAi = new FakeAi(); PersonalReplyTicket quickSent = null;
        var quick = new PersonalReplyCoordinator(new[] { room }, config, quickAi, true,
            (ticket, token) => { quickSent = ticket; return Task.FromResult(0); }, () => now);
        quick.Receive(Message(10, 300, "안녕")); now = now.AddSeconds(1); quick.Tick(); Wait(() => quickAi.Count == 1);
        quickAi.At(0).Result.SetResult(Reply("응")); Wait(() => quick.View().First().Preview == "응", quick.Tick);
        now = now.AddSeconds(1); Wait(() => quickSent != null, quick.Tick); Check(quick.TryBeginSend(quickSent), "Quick reply can start sending");
        var firstSentAt = now; quick.Receive(Message(10, 301, "응", true)); quick.Tick();
        quick.Receive(Message(10, 302, "다음 질문")); now = now.AddSeconds(1); quick.Tick(); Wait(() => quickAi.Count == 2);
        Check(now - firstSentAt < TimeSpan.FromSeconds(15), "Short follow-up is not blocked by the removed fifteen-second cooldown");
        quickSent = null; quickAi.At(1).Result.SetResult(Reply("그래")); Wait(() => quick.View().First().Preview == "그래", quick.Tick);
        now = now.AddSeconds(1); Wait(() => quickSent != null, quick.Tick);
        Check(quickSent.Text == "그래" && now - firstSentAt == TimeSpan.FromSeconds(2), "Short follow-up sends after batching and its own short delay");
        quick.Stop().GetAwaiter().GetResult();
    }
    private static T PanelField<T>(PersonalReplyPanel panel, string name)
    {
        return (T)typeof(PersonalReplyPanel).GetField(name, System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).GetValue(panel);
    }
    private static void ContactNoteSelection()
    {
        var a = Room(10, 110, "친구 A"); var b = Room(20, 120, "직장 동료 B");
        var config = new PersonalReplySettings();
        config.Contacts.Add(new PersonalContactSettings { AccountPath = b.AccountPath, ChatId = b.ChatId, UserId = b.DirectUserId, Notes = "B에게는 존댓말" });
        var catalog = new ChatCatalog(); catalog.Rooms.Add(a); catalog.Rooms.Add(b);
        using (var panel = new PersonalReplyPanel(() => false, () => { }, config))
        {
            var list = PanelField<ListView>(panel, "people"); var editor = PanelField<TextBox>(panel, "contact");
            var handle = list.Handle; panel.SetCatalog(catalog);
            var first = list.Items.Cast<ListViewItem>().Single(i => ((ChatRoomInfo)i.Tag).ChatId == a.ChatId);
            var second = list.Items.Cast<ListViewItem>().Single(i => ((ChatRoomInfo)i.Tag).ChatId == b.ChatId);
            first.Checked = true; Application.DoEvents();
            Check(first.Selected && editor.Enabled, "Checking a recipient binds its note editor instead of accepting unbound text");
            editor.Text = "내 이름은 민수. A에게는 반말";
            first.Selected = false; second.Selected = true; Application.DoEvents();
            Check(editor.Text == "B에게는 존댓말", "Selecting B restores B's saved notes");
            editor.Text = "B에게만 공개하는 정보";
            second.Selected = false; first.Selected = true; Application.DoEvents();
            Check(editor.Text == "내 이름은 민수. A에게는 반말", "A's draft survives the A to B to A selection sequence");
            first.Checked = false; Application.DoEvents();
            Check(editor.Text == "내 이름은 민수. A에게는 반말", "Unchecking a reply target does not erase its notes");
            panel.SetCatalog(catalog); Application.DoEvents();
            Check(editor.Text == "내 이름은 민수. A에게는 반말", "Catalog refresh preserves the selected contact and draft");
            var restored = JsonConvert.DeserializeObject<PersonalReplySettings>(JsonConvert.SerializeObject(config));
            Check(restored.Contacts.Single(c => c.ChatId == a.ChatId).Notes == "내 이름은 민수. A에게는 반말" &&
                restored.Contacts.Single(c => c.ChatId == b.ChatId).Notes == "B에게만 공개하는 정보", "Distinct recipient notes survive settings serialization");
            second = list.Items.Cast<ListViewItem>().Single(i => ((ChatRoomInfo)i.Tag).ChatId == b.ChatId);
            second.Checked = true; Application.DoEvents();
            Check(second.Selected && editor.Text == "B에게만 공개하는 정보" && PanelField<Label>(panel, "contactTitle").Text.Contains(b.Name), "Checking another target displays that person's notes and name");
            panel.SetCatalog(new ChatCatalog()); Application.DoEvents();
            Check(!editor.Enabled && editor.Text == "" && !PanelField<Label>(panel, "contactTitle").Text.Contains(b.Name), "An empty recipient list does not accept notes without an owner");

            now = new DateTime(2026, 11, 24, 0, 0, 0, DateTimeKind.Utc);
            var fake = new FakeAi(); var engine = new PersonalReplyCoordinator(new[] { a, b }, restored, fake, false,
                (ticket, token) => { throw new Exception("Selection test must not send messages"); }, () => now);
            engine.Receive(Message(a.ChatId, 400, "너 이름 뭐야?")); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 1);
            Check(fake.At(0).Prompt.ContactNotes == "내 이름은 민수. A에게는 반말", "A's edited note reaches AI prompt creation");
            engine.Receive(Message(b.ChatId, 401, "안녕하세요")); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 2);
            var body = PersonalReplyAi.BuildRequest(restored.Model, fake.At(1).Prompt);
            var sentContext = JObject.Parse((string)body["input"][0]["content"]);
            Check((string)sentContext["contact_notes"] == "B에게만 공개하는 정보" && !sentContext.ToString().Contains("내 이름은 민수"), "B's API input includes B's note without leaking A's note");
            fake.At(0).Result.SetResult(Reply("민수야")); fake.At(1).Result.SetResult(Reply("안녕하세요"));
            engine.Stop().GetAwaiter().GetResult();
        }
    }
    private static void UiPreview()
    {
        Application.EnableVisualStyles();
        var form = new Form { Text = "Personal AI UI verification (synthetic data)", Width = 850, Height = 760 };
        var panel = new PersonalReplyPanel(() => false, () => { }, new PersonalReplySettings());
        var catalog = new ChatCatalog(); catalog.Rooms.Add(Room(10, 110, "친구 A")); catalog.Rooms.Add(Room(20, 120, "직장 동료 B"));
        form.Controls.Add(panel); panel.SetCatalog(catalog); Application.Run(form);
    }
}
