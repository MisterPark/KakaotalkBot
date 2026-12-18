using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace KakaotalkBot
{
    internal sealed class PersonalFactMemory
    {
        private sealed class Source
        {
            internal string Room, Text;
            internal long Log, Author, At;
            internal bool Live;
        }

        private readonly string path;
        private readonly string[] rooms;
        private readonly Func<JArray, CancellationToken, Task<JArray>> extract;
        private readonly object gate = new object();
        private readonly List<Source> incoming = new List<Source>();
        private readonly CancellationTokenSource stop = new CancellationTokenSource();
        private Task worker = Task.CompletedTask;
        private DateTime nextRun;
        private int nextRoom;
        private volatile string error;
        private int saved;
        internal string Status { get { return " · " + (error ?? ("이번 실행 기억 저장 " + Volatile.Read(ref saved) + "건")); } }

        internal PersonalFactMemory(string path, IEnumerable<ChatRoomInfo> rooms, Func<JArray, CancellationToken, Task<JArray>> extract)
        {
            this.path = path;
            this.rooms = rooms.Select(r => r.Identity).Distinct().ToArray();
            this.extract = extract;
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            using (var db = Open())
            {
                db.Query("PRAGMA journal_mode=WAL");
                db.Query("CREATE TABLE IF NOT EXISTS sources(room TEXT NOT NULL, log INTEGER NOT NULL, author INTEGER NOT NULL, stamp INTEGER NOT NULL, live INTEGER NOT NULL, raw TEXT, facts TEXT, PRIMARY KEY(room,log))");
                db.Query("CREATE INDEX IF NOT EXISTS pending_sources ON sources(room,live DESC,log) WHERE raw IS NOT NULL");
                db.Query("CREATE INDEX IF NOT EXISTS author_facts ON sources(room,author,stamp DESC,log DESC) WHERE facts IS NOT NULL");
            }
        }

        private ChatSqlite Open()
        {
            var db = new ChatSqlite(path, false);
            try { db.Query("PRAGMA busy_timeout=3000"); return db; }
            catch { db.Dispose(); throw; }
        }
        private static string Protect(string text)
        {
            return Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(text), null, DataProtectionScope.CurrentUser));
        }
        private static string Unprotect(string text)
        {
            return Encoding.UTF8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(text), null, DataProtectionScope.CurrentUser));
        }

        internal void Observe(ChatRoomInfo room, ChatMessage message, bool automaticReply)
        {
            if (message.AuthorId <= 0 || message.LogId <= 0 || message.IsUnsupported || message.EmoticonId != null ||
                string.IsNullOrWhiteSpace(message.Message)) return;
            lock (gate) incoming.Add(new Source { Room = room.Identity, Log = message.LogId, Author = message.AuthorId,
                At = message.SendAt, Live = !message.IsHistory, Text = automaticReply ? null : PersonalReplyAi.Limit(message.Message, 2000) });
        }

        private void Flush()
        {
            List<Source> batch;
            lock (gate)
            {
                if (incoming.Count == 0) return;
                batch = new List<Source>(incoming);
                incoming.Clear();
            }
            try
            {
                using (var db = Open())
                {
                    db.Query("BEGIN IMMEDIATE");
                    foreach (var source in batch)
                    {
                        if (db.Scalar("SELECT COUNT(*) FROM sources WHERE room=? AND log=?", source.Room, source.Log) != 0) continue;
                        db.Query("INSERT INTO sources(room,log,author,stamp,live,raw) VALUES(?,?,?,?,?,?)",
                            source.Room, source.Log, source.Author, source.At, source.Live ? 1 : 0, source.Text == null ? null : Protect(source.Text));
                    }
                    db.Query("COMMIT");
                }
            }
            catch
            {
                lock (gate) incoming.InsertRange(0, batch);
                throw;
            }
        }

        // Only one extraction runs per service. A stopped or failed request leaves its batch pending.
        internal void Tick()
        {
            if (!worker.IsCompleted || DateTime.UtcNow < nextRun || stop.IsCancellationRequested) return;
            nextRun = DateTime.UtcNow.AddSeconds(3);
            worker = Task.Run(async () =>
            {
                try
                {
                    Flush();
                    if (error != null) return;
                    for (int i = 0; i < rooms.Length; i++)
                    {
                        var room = rooms[nextRoom];
                        nextRoom = (nextRoom + 1) % rooms.Length;
                        if (await ExtractBatch(room, stop.Token).ConfigureAwait(false)) break;
                    }
                }
                catch (OperationCanceledException) when (stop.IsCancellationRequested) { }
                catch (Exception failure)
                {
                    error = failure is InvalidOperationException ? "개인별 기억 갱신 보류 · " + failure.Message :
                        "개인별 기억 갱신 보류 · 저장소 또는 연결을 확인하고 다시 시작하세요.";
                }
            });
        }

        private async Task<bool> ExtractBatch(string room, CancellationToken token)
        {
            List<object[]> rows;
            using (var db = Open()) rows = db.Query("SELECT log,raw FROM sources WHERE room=? AND raw IS NOT NULL ORDER BY live DESC,log LIMIT 24", room);
            if (rows.Count == 0) return false;
            var statements = new JArray();
            var texts = new List<string>();
            int length = 0;
            foreach (var row in rows)
            {
                string value = Unprotect((string)row[1]);
                if (length + value.Length > 12000) break;
                statements.Add(new JObject { ["source"] = texts.Count, ["text"] = value });
                texts.Add(value);
                length += value.Length;
            }
            var result = await extract(statements, token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            var facts = texts.Select(t => new List<string>()).ToArray();
            foreach (var item in result.OfType<JObject>())
            {
                int n;
                if (item["source"]?.Type != JTokenType.Integer || !int.TryParse(item["source"].ToString(), out n) || n < 0 || n >= texts.Count ||
                    item["quote"]?.Type != JTokenType.String) continue;
                string quote = ((string)item["quote"]).Trim();
                if (quote.Length > 0 && quote.Length <= 200 && texts[n].Contains(quote) && !facts[n].Contains(quote) && facts[n].Count < 4)
                    facts[n].Add(quote);
            }
            using (var db = Open())
            {
                db.Query("BEGIN IMMEDIATE");
                for (int i = 0; i < texts.Count; i++)
                    db.Query("UPDATE sources SET raw=NULL,facts=? WHERE room=? AND log=? AND raw IS NOT NULL",
                        facts[i].Count == 0 ? null : Protect(JsonConvert.SerializeObject(facts[i])), room, rows[i][0]);
                db.Query("COMMIT");
            }
            Interlocked.Add(ref saved, facts.Sum(f => f.Count));
            return true;
        }

        internal Dictionary<long, JArray> Recall(ChatRoomInfo room, IEnumerable<long> authors)
        {
            var result = new Dictionary<long, JArray>();
            try
            {
                using (var db = Open())
                foreach (long author in authors.Distinct().Take(8))
                {
                    var facts = new JArray();
                    var seen = new HashSet<string>();
                    foreach (var row in db.Query("SELECT stamp,facts FROM sources WHERE room=? AND author=? AND facts IS NOT NULL ORDER BY stamp DESC,log DESC LIMIT 12", room.Identity, author))
                    foreach (string quote in JArray.Parse(Unprotect((string)row[1])).Values<string>())
                        if (facts.Count < 8 && seen.Add(quote)) facts.Add(new JObject { ["said_at"] = (long)row[0], ["quote"] = quote });
                    if (facts.Count > 0) result.Add(author, facts);
                }
            }
            catch (Exception failure) when (failure is IOException || failure is CryptographicException || failure is FormatException || failure is JsonException)
            { error = "개인별 기억 읽기 실패 · 저장소를 확인하세요."; }
            return result;
        }

        internal async Task Stop()
        {
            stop.Cancel();
            try { await worker.ConfigureAwait(false); await Task.Run((Action)Flush).ConfigureAwait(false); }
            catch (Exception failure) when (failure is IOException || failure is CryptographicException || failure is UnauthorizedAccessException)
            { error = "종료 중 개인별 기억 저장 실패 · 저장 공간과 접근 권한을 확인하세요."; }
            finally { stop.Dispose(); }
        }
    }
}
