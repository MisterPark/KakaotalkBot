using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using KakaotalkBot;
using Newtonsoft.Json.Linq;

internal static partial class PersonalReplyTests
{
    private static string ActionResponse(string action, string choice, string text = "")
    {
        var response = JObject.Parse(Response(action, text)); var content = response["output"][0]["content"][0];
        var decision = JObject.Parse((string)content["text"]); decision["choice"] = choice; content["text"] = decision.ToString(); return response.ToString();
    }
    private static ChatMessage Sticker(long chat, long log, string id, bool own, bool history)
    { var m = Message(chat, log, "[카카오톡 이모티콘 " + id + "]", own, history); m.EmoticonId = id; return m; }
    private static void ActionChoices()
    {
        DraftMemoryChecks();
        PickerReuseChecks();
        ReactionSelectionChecks();
        PointerReadinessChecks();
        var item = new PersonalEmoticon { Pack = "2227359", Index = 1, Title = "테스트 팩", Meaning = "웃음" };
        var items = new[] { item };
        var reaction = PersonalReplyAi.Parse(ActionResponse("reaction", "1200509_021"));
        Check(PersonalReplyActions.Allowed(reaction, items, 25), "Known reaction requires a concrete incoming message");
        Check(!PersonalReplyActions.Allowed(reaction, items, 0), "No reaction without an incoming log id");
        var sticker = PersonalReplyAi.Parse(ActionResponse("emoticon", item.Id));
        Check(PersonalReplyActions.Allowed(sticker, items, 25), "Owned emoticon can be selected by stable id");
        Check(!PersonalReplyActions.Allowed(sticker, new PersonalEmoticon[0], 25), "Unowned or unavailable emoticon rejected");
        Check(!PersonalReplyActions.Allowed(new PersonalReplyDecision { Action = "reaction", Choice = "fake", Text = "" }, items, 25), "Unknown reaction rejected");
        Reject(() => PersonalReplyAi.Parse(ActionResponse("reaction", "1200509_021", "함께 보낼 텍스트")));
        Reject(() => PersonalReplyAi.Parse(ActionResponse("emoticon", "")));
        Reject(() => PersonalReplyAi.Parse(ActionResponse("reply", item.Id, "안녕")));
        var prompt = new PersonalReplyPrompt { History = new List<PersonalTurn>(), Emoticons = items.ToList(), ReactionTarget = 25 };
        var request = PersonalReplyAi.BuildRequest("test-model", prompt);
        var context = JObject.Parse((string)request["input"][0]["content"]);
        Check((string)context["available_emoticons"][0]["id"] == item.Id && context["available_reactions"].Count() == 6, "Model receives concrete permitted options");
        Check(request["text"]["format"]["schema"]["properties"]["action"]["enum"].Values<string>().Contains("emoticon"), "Structured output includes emoticon action");
        foreach (var type in new[] { 12, 20, 25 })
            Check(ChatMessageDecoder.EmoticonIdentity(type, "{\"path\":\"dw/2227359.emot_001.webp\"}") == item.Id, "Sticker formats retain stable identity " + type);
        Check(ChatMessageDecoder.EmoticonIdentity(2, "{\"path\":\"dw/2227359.emot_001.png\"}") == null, "Photo cannot impersonate an emoticon");
        Check(ChatMessageDecoder.EmoticonIdentity(12, "{\"path\":{}}") == null, "Malformed attachment does not crash receiver");
        Check(ChatMessageDecoder.EmoticonIdentity(12, "{\"path\":\"unrecognized.png\"}") == null, "Unknown paths are not invented ids");
        var labels = new Dictionary<long,string> { {1,"웃음"}, {2,"고마움"} };
        string emots = "[{\"itemCode\":\"2227359\",\"emotIdx\":1,\"soundPath\":\"\"},{\"itemCode\":\"2227359\",\"emotIdx\":2,\"soundPath\":\"audio\"}]";
        var row = new object[] { "2227359", "테스트 팩", "STICKER", 3, 99999L, emots, "[[1],[2]]" };
        var catalog = PersonalReplyActions.ReadCatalog(new[] {row,row}, labels, 10);
        Check(catalog.Count == 1 && catalog[0].Id == item.Id && catalog[0].Meaning == "웃음", "Catalog deduplicates and excludes sound items without losing tags");
        Check(PersonalReplyActions.ReadCatalog(new[] {row}, labels, 100000).Count == 0, "Expired items excluded");
        var malformed = (object[])row.Clone(); malformed[5] = "[{\"itemCode\":{},\"emotIdx\":999999999999999},{\"itemCode\":\"2227359\",\"emotIdx\":{}}]";
        Check(PersonalReplyActions.ReadCatalog(new[] {malformed,row}, labels, 10).Count == 1, "One malformed catalog entry does not discard valid choices");
        var many = Enumerable.Range(0, 1000).Select(n => new PersonalEmoticon { Pack = (1000000 + n / 10).ToString(), Index = n % 10 + 1, Title = "테스트 팩 " + n / 10, Meaning = n == 998 ? "감사·고마움" : "평소" }).ToList();
        var manyUsage = new JObject(new JProperty("owner_favorites", new JArray(new JObject(new JProperty("id", many[999].Id), new JProperty("count", 20)))));
        var candidates = PersonalReplyActions.Candidates(many, new[] { new PersonalTurn { Text = "정말 고마워", LogId = 91 } }, manyUsage);
        Check(candidates.Count == 240 && candidates.Select(e => e.Id).Distinct().Count() == 240, "Large catalog produces bounded unique AI choices");
        Check(candidates.Any(e => e.Id == many[999].Id) && candidates.Any(e => e.Id == many[998].Id), "Favorites and relevant meanings beyond the former 400-item cutoff remain selectable");
        Check(candidates.Select(e => e.Pack).Distinct().Count() == 100, "Many owned packs get candidate coverage instead of prefix truncation");
        now = new DateTime(2026, 11, 24, 0, 0, 0, DateTimeKind.Utc);
        var usage = new PersonalExpressionHistory();
        usage.Add(Sticker(10, 1, "1111111:2", false, true)); now = now.AddSeconds(10); usage.Add(Sticker(10, 2, item.Id, true, true));
        usage.Add(Sticker(10, 3, "1111111:2", false, true)); usage.Add(Message(10, 4, "다른 화제")); usage.Add(Sticker(10, 5, item.Id, true, true));
        usage.Add(Sticker(10, 6, "1111111:2", false, true)); now = now.AddSeconds(901); usage.Add(Sticker(10, 7, item.Id, true, true));
        var history = usage.EmoticonUsage(items);
        Check((int)history["owner_favorites"][0]["count"] == 3 && (int)history["contact_favorites"][0]["count"] == 3, "Own and contact frequencies stay separate");
        Check(history["reply_pairs"].Count() == 1 && (int)history["reply_pairs"][0]["count"] == 1, "Pairs exclude intervening messages and long time gaps");
        Check(usage.EmoticonUsage(new PersonalEmoticon[0])["reply_pairs"].Count() == 0, "Past pairs do not authorize unavailable stickers");
        usage.Add(Message(10, 8, "축하해ㅋㅋㅋㅋ", true));
        usage.Add(Message(10, 9, "고마워ㅠㅠㅎㅎ", true));
        usage.Add(Message(10, 10, "내일 보자", true));
        usage.Add(Message(10, 11, "다른 사람 ㅋㅋㅋㅋ"));
        usage.Add(Message(10, 12, "자동답장 ㅋㅋ", true), true);
        usage.Add(Sticker(10, 13, item.Id, true, false), true);
        var style = usage.TextStyle();
        Check((int)style["text_messages"] == 3 && (int)style["with_ㅋ"] == 1 && (int)style["with_ㅎ"] == 1 &&
            (int)style["with_ㅜ_or_ㅠ"] == 1 && (int)style["without_these_marks"] == 1,
            "Style counts messages, including unmarked replies, and excludes peers, stickers and known bot echoes");
        Check((int)usage.EmoticonUsage(items)["owner_favorites"][0]["count"] == 3, "Automated sticker does not reinforce favorites");
        var otherUsage = new PersonalExpressionHistory();
        Check(otherUsage.EmoticonUsage(items)["owner_favorites"].Count() == 0, "Usage statistics are per conversation");
        for (int n = 0; n < 1010; n++) usage.Add(Message(10, 100+n, "새 대화"));
        Check((int)usage.EmoticonUsage(items)["sample_messages"] == 1000 && usage.EmoticonUsage(items)["owner_favorites"].Count() == 0, "Statistics have a bounded rolling window");

        Check((int)usage.TextStyle()["text_messages"] == 0 && (int)otherUsage.TextStyle()["text_messages"] == 0, "Style evidence expires and stays local to its room");

        var fake = new FakeAi(); var room = Room(10,110,"테스트 상대"); PersonalReplyTicket sent = null;
        var engine = new PersonalReplyCoordinator(new[] {room}, new PersonalReplySettings(), fake, true,
            (ticket, token) => { sent = ticket; return Task.FromResult(0); }, () => now, () => items);
        engine.Receive(Sticker(10, 50, "1111111:2", false, true)); engine.Receive(Sticker(10, 51, item.Id, true, true));
        engine.Receive(Sticker(10, 52, "1111111:2", false, false)); now = now.AddSeconds(1); engine.Tick(); Wait(() => fake.Count == 1);
        Check(fake.At(0).Prompt.ReactionTarget == 52 && fake.At(0).Prompt.History.Last().EmoticonId == "1111111:2", "Incoming sticker reaches AI with exact reaction target");
        Check(fake.At(0).Prompt.EmoticonHistory["reply_pairs"].Count() == 1, "Observed sticker response pattern reaches this contact's AI prompt");
        fake.At(0).Result.SetResult(sticker); Wait(() => engine.View()[0].Preview.StartsWith("[이모티콘]"), engine.Tick);
        now = now.AddSeconds(1); engine.Tick(); Wait(() => sent != null);
        Check(sent.Action == "emoticon" && sent.Choice == item.Id && sent.TargetLogId == 52, "Only the chosen sticker and original incoming log are queued");
        Check(engine.TryBeginSend(sent), "Current sticker can start sending"); engine.Receive(Sticker(10, 53, item.Id, true, false)); engine.Tick();
        Check(engine.View()[0].Status.Contains("전송 확인"), "Sticker echo is not mistaken for manual takeover");
        engine.Receive(Sticker(10, 54, "2227359:9", true, false));
        Check(engine.View()[0].Status.Contains("직접 답장"), "Different manual sticker pauses automatic responses");
        engine.Stop().GetAwaiter().GetResult();
    }
    private sealed class ActionMemoryFixture
    {
        private readonly Dictionary<ulong, byte> data = new Dictionary<ulong, byte>();
        private ulong next = 0x100000;
        internal ulong Room, Vm, Floating, Controller, View, Model, Item;
        internal ulong Allocate(int size)
        { ulong at = next; next += (ulong)((size + 4095) / 4096) * 4096; Put(at, new byte[size]); return at; }
        internal void Put(ulong at, byte[] bytes) { for (int n = 0; n < bytes.Length; n++) data[at + (ulong)n] = bytes[n]; }
        internal void U(ulong at, ulong value) { Put(at, BitConverter.GetBytes(value)); }
        internal void I(ulong at, int value) { Put(at, BitConverter.GetBytes(value)); }
        internal byte[] Read(ulong at, int count)
        { var bytes = new byte[count]; for (int n = 0; n < count; n++) if (!data.TryGetValue(at + (ulong)n, out bytes[n])) return null; return bytes; }
        internal void Type(ulong at, string name)
        {
            ulong module = Allocate(4096), locator = module + 0x100, table = module + 0x300;
            U(table - 8, locator); I(locator, 1); I(locator + 12, 0x200); I(locator + 20, 0x100);
            Put(module + 0x210, System.Text.Encoding.ASCII.GetBytes(name + "\0")); U(at, table);
        }
        internal void Text(ulong field, string value)
        { ulong at = Allocate(128); Put(at, System.Text.Encoding.UTF8.GetBytes(value + "\0")); U(field, at); }
        internal ActionMemoryFixture()
        {
            Room = Allocate(4096); Vm = Allocate(4096); Floating = Allocate(4096);
            ulong shared = Allocate(512); Controller = shared + 16; View = Allocate(512); Model = Allocate(256); Item = Allocate(256);
            Type(Room, ".?AVCChatDlg@@"); Type(Vm, ".?AVChatRoom_ViewModel@@"); Type(Floating, ".?AVChatDelegate_Floating@@");
            Type(Floating + 0x580, ".?AVFloatingDecoView@@"); Type(shared, ".?AV?$_Ref_count_obj2@VChatLogEmoticonDecoController@@@std@@");
            Type(Controller, ".?AVChatLogEmoticonDecoController@@"); Type(View, ".?AVChatLogEmoticonDecoView@@");
            Type(Model, ".?AVEmoticonObjectModelImpl@@"); Type(Item, ".?AUEmoticonExItem@@");
            U(Room + 0x640, Vm); U(Vm + 0xE0, Room); U(Vm + 0xE8, 0xCAFE00); U(Vm + 0x2A8, Floating);
            U(Floating + 0x18, Room); U(Floating + 0x28, Vm); U(Floating + 0x38, Room + 0x650);
            U(Floating + 0x850, Room + 0x650); U(Floating + 0x870, Controller); U(Floating + 0x878, shared);
            U(Controller + 0x30, Room); U(Controller + 0x38, 0xCAFE00); U(Controller + 0x28, View);
            U(View + 0x18, Floating + 0x588); U(View + 0x28, Controller + 8); U(View + 0x40, Model);
            U(Controller + 0x50, Model); U(Controller + 0x58, Item); I(Item + 8, 4);
            Text(Item + 0x10, "4412206"); Text(Model + 0x40, "4412206"); Text(Model + 0x18, "4412206.emot_004.webp");
        }
        internal PersonalActionMemory Reader() { return new PersonalActionMemory(Read, (w, n) => IntPtr.Zero); }
    }
    private static void DraftMemoryChecks()
    {
        var f = new ActionMemoryFixture();
        using (var memory = f.Reader())
        {
            ulong instance;
            Check(memory.Draft(f.Room, out instance) == "4412206:4" && instance == f.Model, "Pending sticker identity comes from the chat-log preview controller");
            f.U(f.Controller + 0x50, 0); f.U(f.Controller + 0x58, 0);
            Check(memory.Draft(f.Room, out instance) == null && instance == 0, "Canceled preview's cached image is not a pending draft");
            f.U(f.Controller + 0x50, f.Model); f.U(f.Controller + 0x58, f.Item);
            f.Text(f.Model + 0x18, "4412206.emot_005.webp"); Reject(() => memory.Draft(f.Room));
            f.Text(f.Model + 0x18, "4412206.emot_004.webp"); f.Text(f.Model + 0x40, "2227359"); Reject(() => memory.Draft(f.Room));
            f.Text(f.Model + 0x40, "4412206"); f.U(f.Controller + 0x58, 0); Reject(() => memory.Draft(f.Room));
            f.U(f.Controller + 0x58, f.Item); f.U(f.Controller + 0x30, f.Room + 16); Reject(() => memory.Draft(f.Room));
            f.U(f.Controller + 0x30, f.Room); f.U(f.View + 0x40, f.Model + 16); Reject(() => memory.Draft(f.Room));
        }
    }
    private static void PointerReadinessChecks()
    {
        int waits = 0, focusRequests = 0, inputs = 0;
        string reason = null;
        bool ok = PersonalActionSender.TryPointerInput(() => true, () => waits >= 2, () => waits >= 4,
            () => { Check(waits >= 2, "Wait for key release before activating the room"); focusRequests++; },
            () => { Check(waits >= 4, "Wait for foreground confirmation before input"); inputs++; return true; },
            () => waits++, text => reason = text);
        Check(ok && focusRequests == 1 && inputs == 1 && reason == null, "Background room can become ready and receive input once");

        foreach (var blocked in new[] { "focus", "keys", "layout" })
        {
            focusRequests = inputs = 0; reason = null;
            ok = PersonalActionSender.TryPointerInput(() => true, () => blocked != "keys", () => blocked != "focus",
                () => focusRequests++, () => { inputs++; return false; }, () => { }, text => reason = text);
            string detail = blocked == "focus" ? "창" : blocked == "keys" ? "버튼" : "위치";
            Check(!ok && reason != null && reason.Contains(detail) && focusRequests == (blocked == "focus" ? 1 : 0) &&
                (blocked == "layout" || inputs == 0), "Persistent " + blocked + " is reported without throwing or sending");
        }
        bool current = true;
        inputs = 0; reason = null;
        ok = PersonalActionSender.TryPointerInput(() => current, () => false, () => true, () => { },
            () => { inputs++; return true; }, () => { current = false; }, text => reason = text);
        Check(!ok && inputs == 0 && reason == null, "A superseding message cancels the wait without pausing the new ticket");

        int layouts = 0;
        ok = PersonalActionSender.TryPointerInput(() => true, () => true, () => true, () => { },
            () => ++layouts == 3, () => { }, text => reason = text);
        Check(ok && layouts == 3 && reason == null, "A moving control is checked again before input");
    }

    private static void ReactionSelectionChecks()
    {
        var page = new PersonalActionSender.ReactionPage {
            View = new OpenChatRoomCleaner.Window { Bounds = new Rectangle(100, 100, 180, 100) },
            Matches = new List<Rectangle>(), ScrollY = 100 };
        var expected = new Rectangle(20, 10, 24, 24);
        int reads = 0, clicks = 0, wheels = 0;
        bool picked = PersonalActionSender.TryPickReaction(() =>
        {
            if (++reads == 3) page.Matches.AddRange(new[] { new Rectangle(0, -40, 24, 24), new Rectangle(60, 10, 24, 24), expected });
            return page;
        }, () => true, (p, button) => { clicks++; return button == expected; },
            (p, down) => { wheels++; return true; }, () => { });
        Check(picked && clicks == 1 && wheels == 0, "Delayed and repeated buttons select one visible copy before scrolling");

        clicks = wheels = 0;
        page.Matches.Clear();
        picked = PersonalActionSender.TryPickReaction(() => page, () => true, (p, button) => { clicks++; return button == expected; },
            (p, down) =>
            {
                wheels++;
                page.ScrollY = down ? page.ScrollY + 100 : 0;
                if (page.ScrollY == 200) page.Matches.Add(expected);
                return true;
            }, () => { });
        Check(picked && clicks == 1 && wheels == 3, "Search from a saved scroll position finds a later virtualized button");

        page.ScrollY = 0;
        page.Matches.Clear();
        clicks = wheels = 0;
        picked = PersonalActionSender.TryPickReaction(() => page, () => true, (p, button) => { clicks++; return true; },
            (p, down) => { wheels++; return true; }, () => { });
        Check(!picked && clicks == 0 && wheels == 1, "A missing button at the end of the list finishes without a click or exception");
        bool current = true;
        picked = PersonalActionSender.TryPickReaction(() => page, () => current, (p, button) => { clicks++; return true; },
            (p, down) => { wheels++; return true; }, () => { current = false; });
        Check(!picked && clicks == 0 && wheels == 1, "A revoked ticket stops the search before any input");
    }

    private static void PickerReuseChecks()
    {
        var existing = new object(); int opens = 0, waits = 0, validations = 0;
        var reused = PersonalActionSender.OpenOrReusePicker(() => existing, () => { opens++; return true; }, () => { waits++; return new object(); }, p => { Check(ReferenceEquals(p, existing), "Existing picker is the one validated"); validations++; });
        Check(ReferenceEquals(reused, existing) && opens == 0 && waits == 0 && validations == 1, "A picker left open after sending is reused without toggling the opener");
        var cancelled = PersonalActionSender.OpenOrReusePicker(() => (object)null, () => false, () => { waits++; return existing; }, p => validations++);
        Check(cancelled == null && waits == 0 && validations == 1, "Revoked picker open returns without waiting or validating");
        cancelled = PersonalActionSender.OpenOrReusePicker(() => (object)null, () => true, () => (object)null, p => validations++);
        Check(cancelled == null && validations == 1, "Cancellation while waiting for the popup returns without an exception");
        var opened = PersonalActionSender.OpenOrReusePicker(() => (object)null, () => { opens++; return true; }, () => { waits++; return existing; }, p => validations++);
        Check(ReferenceEquals(opened, existing) && opens == 1 && waits == 1 && validations == 2, "Closed picker is opened exactly once and validated");
        Reject(() => PersonalActionSender.OpenOrReusePicker(() => existing, () => { opens++; return true; }, () => existing, p => { throw new InvalidOperationException("Wrong room"); }));
        Check(opens == 1, "An unrelated existing picker is rejected without toggling or reopening it");
        var f = new ActionMemoryFixture();
        ulong popup = f.Allocate(4096), vm = f.Allocate(512); var roomWindow = new IntPtr(0x12345);
        f.Type(popup, ".?AVCEmoticonWnd@@"); f.Type(popup + 0x658, ".?AVCEmoticonSelectWnd@@"); f.Type(vm, ".?AVEmoticonViewModel@@");
        f.U(popup + 0x630, vm); f.U(vm + 0xE8, (ulong)roomWindow.ToInt64()); f.U(vm + 0xF0, (ulong)roomWindow.ToInt64());
        using (var memory = f.Reader())
        {
            memory.EmoticonPicker(popup, roomWindow); Check(true, "Reusable emoticon picker is bound to the intended chat window");
            f.U(vm + 0xF0, 0x22222); Reject(() => memory.EmoticonPicker(popup, roomWindow));
            f.U(vm + 0xF0, (ulong)roomWindow.ToInt64()); f.U(vm + 0xE8, 0x22222); Reject(() => memory.EmoticonPicker(popup, roomWindow));
            ulong reaction = f.Allocate(128), shared = f.Allocate(128), reactionPopup = f.Allocate(4096);
            f.Type(reactionPopup, ".?AVReactionPickerWnd@@"); f.U(f.Vm + 0x370, reaction); f.U(reaction + 0x60, shared);
            f.U(shared + 0x40, 10); f.U(reactionPopup + 0x638, 25); f.U(reactionPopup + 0x5E0, reaction); f.U(reactionPopup + 0x630, shared);
            Check(memory.MatchesReactionContext(reactionPopup, f.Room, 10, 25), "Existing reaction picker matches the intended message");
            Check(!memory.MatchesReactionContext(reactionPopup, f.Room, 10, 26), "Wrong message cannot supply a reaction button");
            Check(!memory.MatchesReactionContext(reactionPopup, f.Room, 11, 25), "Wrong chat cannot supply a reaction button");
            IntPtr handle;
            int scroll;
            ulong view = reactionPopup + 0x650, grid = f.Allocate(512), position = f.Allocate(256), head = f.Allocate(64);
            f.Type(view, ".?AVReactionPickerContentView@@"); f.U(view + 0x40, 123); f.U(view + 0x5C0, grid);
            f.Type(grid, ".?AVRecycleViewWidget@xp@@"); f.U(grid + 0x140, position);
            f.Type(position, ".?AVListViewPositionManager_SectionedGrid@xp@@"); f.U(position + 0x38, head);
            f.Put(head + 25, new byte[] { 1 }); f.U(head + 8, head);
            Check(memory.ReactionBounds(reactionPopup, f.Room, 10, 25, "1200509_037", out handle, out scroll).Count == 0,
                "An empty reaction grid returns no matches without throwing");
            Check(memory.ReactionBounds(reactionPopup, f.Room, 10, 26, "1200509_037", out handle, out scroll) == null,
                "A different message is never used even when the picker exists");
        }
    }
}
