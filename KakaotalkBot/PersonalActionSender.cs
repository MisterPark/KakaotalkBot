using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OpenChatRoomCleaner;

namespace KakaotalkBot
{
    internal static class PersonalActionSender
    {
        internal static bool HasEmoticonDraft(ChatRoomInfo target)
        {
            var room = Desktop.Windows().SingleOrDefault(w => w.Process == target.ProcessId && w.Title == target.Name && w.Root == w.Handle && w.Owner == IntPtr.Zero);
            PersonalActionMemory.Require(room != null);
            using (var memory = new PersonalActionMemory(target.ProcessId))
                return memory.Draft(memory.Room(room.Handle, target.ChatId)) != null;
        }
        private sealed class Target
        {
            internal Window Window;
            internal Rectangle Bounds;
        }
        private static Target At(IntPtr window, Rectangle bounds, int pid)
        {
            var w = Desktop.Windows(false, true).SingleOrDefault(x => x.Handle == window && x.Process == pid);
            return w == null ? null : new Target { Window = w, Bounds = bounds };
        }
        private static bool Visible(Target target)
        { return target != null && target.Bounds.Width > 1 && target.Bounds.Height > 1 && new Rectangle(Point.Empty, target.Window.Bounds.Size).Contains(target.Bounds); }
        private static readonly int[] PointerKeys = { 0x10, 0x11, 0x12, 0x01, 0x02 };
        private static bool KeysReleased() { return PointerKeys.All(k => (Desktop.GetAsyncKeyState(k) & 0x8000) == 0); }
        private static bool Foreground(Window window)
        { return Desktop.IsForegroundProcess(window.Process) && Desktop.OwnedBy(window.Root, Desktop.GetForegroundWindow()); }

        internal static bool TryPointerInput(Func<bool> canContinue, Func<bool> keysReleased, Func<bool> foreground,
            Action activate, Func<bool> apply, Action wait, Action<string> pause)
        {
            bool requestedFocus = false;
            string reason = "";
            for (int attempt = 0; attempt < 16; attempt++)
            {
                if (!canContinue()) return false;
                if (!keysReleased()) reason = "보조키 또는 마우스 버튼이 눌려 있습니다.";
                else if (!foreground())
                {
                    reason = "대상 카카오톡 창을 앞으로 가져오지 못했습니다.";
                    if (!requestedFocus) { requestedFocus = true; activate(); }
                }
                else if (apply()) return true;
                else reason = "대상 항목이 가려져 있거나 위치가 바뀌었습니다.";
                if (attempt < 15) wait();
            }
            if (canContinue()) pause(reason);
            return false;
        }

        private static bool WithPointer(Window window, Func<bool> canContinue, Func<bool> apply, Action<string> pause)
        {
            // When cleaning up an unsent draft, leave the user's foreground window alone.
            if (pause == null) return canContinue() && KeysReleased() && Foreground(window) && apply();
            return TryPointerInput(canContinue, KeysReleased, () => Foreground(window), () =>
            {
                if (Desktop.Windows().Any(w => w.Handle == window.Root && w.Process == window.Process) && canContinue() && KeysReleased())
                    Desktop.SetForegroundWindow(window.Root);
            }, apply, () => Thread.Sleep(100), pause);
        }

        private static bool TryAct(Func<Target> locate, Func<bool> canContinue, bool click, Action<string> pause = null)
        {
            if (!canContinue()) return false;
            var initial = locate();
            if (initial == null) { if (canContinue()) pause?.Invoke("대상 창을 확인하지 못했습니다."); return false; }
            return WithPointer(initial.Window, canContinue, () =>
            {
                var first = locate();
                if (!Visible(first) || first.Window.Root != initial.Window.Root) return false;
                Func<bool> ready = () =>
                {
                    if (!canContinue()) return false;
                    var current = locate();
                    return Visible(current) && first.Window.Handle == current.Window.Handle && first.Window.Bounds == current.Window.Bounds &&
                        first.Bounds == current.Bounds && current.Window.Root == initial.Window.Root &&
                        Desktop.IsExposed(current.Window, current.Bounds) && Foreground(current.Window) && KeysReleased();
                };
                var point = new Point(first.Bounds.Left + first.Bounds.Width / 2, first.Bounds.Top + first.Bounds.Height / 2);
                if (!click) return ready() && SetCursorPos(first.Window.Bounds.Left + point.X, first.Window.Bounds.Top + point.Y);
                using (var frame = new Frame { Handle = first.Window.Handle, Bounds = first.Window.Bounds })
                    return Desktop.Apply(frame, new Decision(ActionKind.Click, "개인 응답 항목 선택", point), () => !ready());
            }, pause);
        }
        private static Window Popup(Window room, PersonalActionMemory memory, string type)
        {
            var candidates = Desktop.Windows().Where(w => w.Process == room.Process && w.Owner == room.Handle && memory.Dialog(w.Handle, type) != 0).ToArray();
            PersonalActionMemory.Require(candidates.Length <= 1); return candidates.SingleOrDefault();
        }
        private static Window WaitPopup(Window room, PersonalActionMemory memory, string type, Func<bool> canContinue)
        {
            for (int i = 0; i < 20; i++)
            {
                if (!canContinue()) return null;
                var popup = Popup(room, memory, type);
                if (popup != null) return popup;
                Thread.Sleep(50);
            }
            return null;
        }
        internal static T OpenOrReusePicker<T>(Func<T> find, Func<bool> open, Func<T> wait, Action<T> validate) where T : class
        {
            // 같은 방의 열린 선택창은 다시 열기 버튼을 눌러 닫지 않고 재사용합니다.
            var picker = find();
            if (picker == null)
            {
                if (!open()) return null;
                picker = wait();
                if (picker == null) return null;
            }
            validate(picker);
            return picker;
        }
        private static bool TryReveal(Func<Target> locate, Func<bool> canContinue, Action<string> pause)
        {
            for (int i = 0; i < 24; i++)
            {
                if (!canContinue()) return false;
                var target = locate();
                if (Visible(target)) return true;
                if (target == null || target.Bounds.Width <= 1 || target.Bounds.Height <= 1) { Thread.Sleep(100); continue; }
                if (!WithPointer(target.Window, canContinue, () =>
                {
                    var current = locate();
                    if (current == null || current.Window.Root != target.Window.Root) return false;
                    if (Visible(current)) return true;
                    var point = new Point(current.Window.Bounds.Width / 2, current.Window.Bounds.Height / 2);
                    var direction = current.Bounds.Top < 0 || current.Bounds.Left < 0 ? ActionKind.ScrollUp : ActionKind.ScrollDown;
                    using (var frame = new Frame { Handle = current.Window.Handle, Bounds = current.Window.Bounds })
                        return Desktop.Apply(frame, new Decision(direction, "개인 응답 항목 찾기", point) { WheelDelta = 360 },
                            () => !canContinue() || !Foreground(current.Window) || !KeysReleased());
                }, pause)) return false;
                Thread.Sleep(100);
            }
            if (canContinue()) pause("응답 항목을 스크롤 범위 안에서 찾지 못했습니다.");
            return false;
        }
        internal sealed class ReactionPage
        {
            internal Window View;
            internal int ScrollY;
            internal List<Rectangle> Matches;
        }

        internal static bool TryPickReaction(Func<ReactionPage> read, Func<bool> canContinue,
            Func<ReactionPage, Rectangle, bool> click, Func<ReactionPage, bool, bool> scroll, Action wait)
        {
            bool down = false;
            int? beforeScroll = null;
            int stalled = 0;
            for (int attempt = 0; attempt < 48 && canContinue(); attempt++)
            {
                var page = read();
                if (page != null)
                {
                    var viewport = new Rectangle(Point.Empty, page.View.Bounds.Size);
                    var button = page.Matches.Where(r => r.Width > 1 && r.Height > 1 && viewport.Contains(r))
                        .OrderBy(r => r.Top).ThenBy(r => r.Left).FirstOrDefault();
                    if (!button.IsEmpty)
                    {
                        if (click(page, button)) return true;
                    }
                    else if (attempt >= 3)
                    {
                        if (beforeScroll == page.ScrollY)
                        {
                            // Give the virtual list time to update after a wheel event.
                            if (++stalled < 3) { wait(); continue; }
                            if (down) return false;
                            down = true;
                        }
                        if (page.ScrollY == 0) down = true;
                        beforeScroll = page.ScrollY;
                        if (!scroll(page, down)) return false;
                        stalled = 0;
                    }
                }
                wait();
            }
            return false;
        }

        internal static void Send(PersonalReplyTicket ticket, NativeMentionInput input, Func<bool> canContinue, Func<bool> tryBeginSend, Action discardUnsentEmoticon, Action reactionSelected, Action<string> pause)
        {
            if (!input.Read().IsEmpty) { pause("작성 중인 메시지가 있어 자동응답을 멈췄습니다."); return; }
            var room = Desktop.Windows().SingleOrDefault(w => w.Process == ticket.Room.ProcessId && w.Title == ticket.Room.Name && w.Root == w.Handle && w.Owner == IntPtr.Zero);
            PersonalActionMemory.Require(room != null);
            using (var memory = new PersonalActionMemory(ticket.Room.ProcessId))
            {
                Func<ulong> root = () => memory.Room(room.Handle, ticket.Room.ChatId);
                Func<bool> contentGuard = () =>
                {
                    if (!canContinue()) return false;
                    root();
                    if (!input.Read().IsEmpty) { pause("입력 중인 메시지를 확인해 주세요."); return false; }
                    return true;
                };
                Func<bool> emptyGuard = () =>
                {
                    if (!contentGuard()) return false;
                    if (memory.Draft(root()) != null) { pause("선택해 둔 이모티콘을 확인해 주세요."); return false; }
                    return true;
                };
                if (!emptyGuard()) return;
                if (ticket.Action == "reaction")
                {
                    PersonalActionMemory.Require(PersonalReplyActions.Reactions.ContainsKey(ticket.Choice ?? ""));
                    Func<Target> message = () => { IntPtr window; var bounds = memory.Message(root(), ticket.Room.ChatId, ticket.TargetLogId, ticket.TargetAuthorId, false, out window); return At(window, bounds, ticket.Room.ProcessId); };
                    Func<Target> opener = () => { IntPtr window; var bounds = memory.Message(root(), ticket.Room.ChatId, ticket.TargetLogId, ticket.TargetAuthorId, true, out window); return At(window, bounds, ticket.Room.ProcessId); };
                    var popup = Popup(room, memory, "ReactionPickerWnd");
                    if (popup == null)
                    {
                        if (!TryReveal(message, emptyGuard, pause) || !TryAct(message, emptyGuard, false, pause)) return;
                        Thread.Sleep(150);
                        if (!TryAct(opener, emptyGuard, true, pause)) return;
                        popup = WaitPopup(room, memory, "ReactionPickerWnd", emptyGuard);
                        if (popup == null)
                        {
                            if (canContinue()) pause("카카오톡 공감 선택창이 열리지 않았습니다.");
                            return;
                        }
                    }

                    Func<ReactionPage> read = () =>
                    {
                        IntPtr handle;
                        int scrollY;
                        var matches = memory.ReactionBounds(memory.Dialog(popup.Handle, "ReactionPickerWnd"), root(),
                            ticket.Room.ChatId, ticket.TargetLogId, ticket.Choice, out handle, out scrollY);
                        if (matches == null || handle == IntPtr.Zero) return null;
                        var view = Desktop.Windows(false, true).FirstOrDefault(w => w.Handle == handle && w.Root == popup.Handle && w.Process == room.Process);
                        return view == null ? null : new ReactionPage { View = view, ScrollY = scrollY, Matches = matches };
                    };
                    Func<bool> pickerReady = () => WithPointer(popup, emptyGuard, () => true, pause);
                    bool picked = TryPickReaction(read, pickerReady,
                        (page, button) =>
                        {
                            if (!tryBeginSend()) return false;
                            var point = new Point(button.Left + button.Width / 2, button.Top + button.Height / 2);
                            using (var frame = new Frame { Handle = page.View.Handle, Bounds = page.View.Bounds })
                                return Desktop.Apply(frame, new Decision(ActionKind.Click, "공감 선택", point), () =>
                                {
                                    if (!emptyGuard()) return true;
                                    var current = read();
                                    return current == null || current.View.Handle != page.View.Handle || current.View.Bounds != page.View.Bounds ||
                                        !current.Matches.Contains(button) || !Desktop.IsExposed(current.View, button) || !Foreground(current.View) || !KeysReleased();
                                });
                        },
                        (page, down) =>
                        {
                            var center = new Point(page.View.Bounds.Width / 2, page.View.Bounds.Height / 2);
                            using (var frame = new Frame { Handle = page.View.Handle, Bounds = page.View.Bounds })
                                return Desktop.Apply(frame, new Decision(down ? ActionKind.ScrollDown : ActionKind.ScrollUp, "공감 목록 탐색", center)
                                    { WheelDelta = 240 }, () => !emptyGuard() ||
                                        !memory.MatchesReactionContext(memory.Dialog(popup.Handle, "ReactionPickerWnd"), root(), ticket.Room.ChatId, ticket.TargetLogId) ||
                                        !Foreground(page.View) || !KeysReleased());
                        }, () => Thread.Sleep(100));
                    if (!picked)
                    {
                        if (canContinue()) pause("공감 선택창에서 ‘" + PersonalReplyActions.Reactions[ticket.Choice] + "’ 버튼을 확인하지 못했습니다. 선택창을 닫고 이 방을 재개해 주세요.");
                        return;
                    }
                    for (int i = 0; i < 20; i++)
                    {
                        if (Popup(room, memory, "ReactionPickerWnd") == null) { reactionSelected(); return; }
                        Thread.Sleep(50);
                    }
                    pause("공감 선택 결과를 확인하지 못했습니다. 해당 메시지를 직접 확인해 주세요.");
                    return;
                }
                PersonalActionMemory.Require(ticket.Action == "emoticon" && ticket.Emoticon != null && ticket.Emoticon.Id == ticket.Choice);
                var picker = OpenOrReusePicker(() => Popup(room, memory, "CEmoticonWnd"),
                    () => TryAct(() => At(room.Handle, memory.Button(root(), "btn_emoticon"), ticket.Room.ProcessId), emptyGuard, true, pause),
                    () => WaitPopup(room, memory, "CEmoticonWnd", emptyGuard),
                    w => memory.EmoticonPicker(memory.Dialog(w.Handle, "CEmoticonWnd"), room.Handle));
                if (picker == null)
                {
                    if (canContinue()) pause("카카오톡 이모티콘 선택창이 열리지 않았습니다.");
                    return;
                }
                Func<ulong> pickerRoot = () => { ulong value = memory.Dialog(picker.Handle, "CEmoticonWnd"); memory.EmoticonPicker(value, room.Handle); return value; };
                Func<Target> pack = () => { IntPtr window; var bounds = memory.Pack(pickerRoot(), ticket.Emoticon.Pack, out window); return At(window, bounds, ticket.Room.ProcessId); };
                if (!TryReveal(pack, emptyGuard, pause) || !TryAct(pack, emptyGuard, true, pause)) return;
                Thread.Sleep(150);
                Func<Target> emot = () => { IntPtr window; var bounds = memory.Emoticon(pickerRoot(), ticket.Emoticon, out window); return At(window, bounds, ticket.Room.ProcessId); };
                ulong owned = 0; bool attempted = false;
                try
                {
                    if (!TryReveal(emot, emptyGuard, pause) || !TryAct(emot, emptyGuard, true, pause)) return;
                    // After selection, identify the owned draft before honoring cancellation so it can be cleared.
                    for (int i = 0; i < 20 && memory.Draft(root()) == null; i++) Thread.Sleep(50);
                    if (memory.Draft(root()) == null && !canContinue()) return;
                    PersonalActionMemory.Require(memory.Draft(root(), out owned) == ticket.Choice && owned != 0);
                    Func<bool> draftGuard = () =>
                    {
                        if (!contentGuard()) return false;
                        ulong current;
                        PersonalActionMemory.Require(memory.Draft(root(), out current) == ticket.Choice && current == owned);
                        return true;
                    };
                    if (!draftGuard() || !tryBeginSend()) return;
                    // 클릭 직전부터는 전송 여부가 불확실할 수 있으므로 초안 삭제·재전송을 하지 않습니다.
                    attempted = true;
                    if (!TryAct(() => At(room.Handle, memory.Button(root(), "btn_chat_send"), ticket.Room.ProcessId), draftGuard, true, pause))
                    {
                        attempted = false;
                        discardUnsentEmoticon();
                        return;
                    }
                    for (int i = 0; i < 20; i++) { Thread.Sleep(50); if (memory.Draft(root()) == null && input.Read().IsEmpty) return; }
                    throw new InvalidOperationException("이모티콘 전송 결과가 불확실합니다. 자동 재전송하지 않습니다.");
                }
                finally
                {
                    if (!attempted && owned != 0)
                    {
                        try
                        {
                            Func<bool> ownDraft = () => { ulong current; return input.Read().IsEmpty && memory.Draft(root(), out current) == ticket.Choice && current == owned; };
                            TryAct(() => { IntPtr window; var bounds = memory.DraftCancel(root(), ticket.Choice, out window); return At(window, bounds, ticket.Room.ProcessId); }, ownDraft, true);
                        }
                        catch (Exception) { /* 사용자가 바꾼 미리보기나 가려진 창은 건드리지 않습니다. */ }
                    }
                }
            }
        }
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
    }
}
