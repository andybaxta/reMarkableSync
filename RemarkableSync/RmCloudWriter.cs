using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace RemarkableSync
{
    /// <summary>
    /// Writes new documents and folders to the reMarkable cloud (sync15 protocol).
    ///
    /// Port of ddvk/rmapi UploadDocument / CreateDir / Sync (Aug 2026):
    /// 1. upload each file as a content-addressed blob (sha256),
    /// 2. upload the document's index (schema 3; hash = sha256 of the files' binary hashes),
    /// 3. re-read the root index, add the document, write it back as schema 4 sorted by id
    ///    (hash = sha256 of the text) and move the root pointer with optimistic concurrency
    ///    on its generation, retrying when the tablet changed something in between.
    ///
    /// Blobs are immutable, so every root write logs the previous root hash; pointing the root
    /// back at it undoes the change.
    /// </summary>
    public class RmCloudWriter
    {
        private const string SyncHost = "https://internal.cloud.remarkable.com";
        private const string RootGetUrl = SyncHost + "/sync/v4/root";
        private const string RootPutUrl = SyncHost + "/sync/v3/root";
        private const string BlobUrl = SyncHost + "/sync/v3/files/";
        private const string FileType = "0";
        private const int MaxRootAttempts = 6;

        private readonly HttpClient _client;
        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();

        public RmCloudWriter(HttpClient client)
        {
            _client = client;
        }

        /// <summary>Uploads a PDF (or EPUB) as a new document. Returns the new document id.</summary>
        public async Task<RmUploadResult> UploadDocumentAsync(string name, string parentId, string fileType, byte[] data, CancellationToken cancellationToken)
        {
            string id = Guid.NewGuid().ToString();
            var files = new List<IndexEntry>
            {
                await PutFileAsync($"{id}.{fileType}", data, cancellationToken),
                await PutFileAsync($"{id}.metadata", Utf8(MetadataJson(name, parentId ?? "", "DocumentType")), cancellationToken),
                await PutFileAsync($"{id}.content", Utf8(PdfContentJson(fileType)), cancellationToken)
            };
            IndexEntry doc = await PutDocIndexAsync(id, files, cancellationToken);
            await AddToRootAsync(doc, cancellationToken);
            Logger.Info($"Uploaded \"{name}\" as {id} into parent \"{parentId}\"");
            return new RmUploadResult { Id = id, Hash = doc.Hash };
        }

        /// <summary>Creates a folder. Returns the new folder id.</summary>
        public async Task<string> CreateFolderAsync(string name, string parentId, CancellationToken cancellationToken)
        {
            string id = Guid.NewGuid().ToString();
            var files = new List<IndexEntry>
            {
                await PutFileAsync($"{id}.metadata", Utf8(MetadataJson(name, parentId ?? "", "CollectionType")), cancellationToken),
                await PutFileAsync($"{id}.content", Utf8("{}"), cancellationToken)
            };
            IndexEntry doc = await PutDocIndexAsync(id, files, cancellationToken);
            await AddToRootAsync(doc, cancellationToken);
            Logger.Info($"Created folder \"{name}\" as {id}");
            return id;
        }

        private class IndexEntry
        {
            public string Hash;
            public string Type;
            public string Id;
            public int Subfiles;
            public long Size;
        }

        private class RootPointer
        {
            public string hash { get; set; }
            public long generation { get; set; }
        }

        private async Task<IndexEntry> PutFileAsync(string fileName, byte[] data, CancellationToken cancellationToken)
        {
            string hash = Sha256Hex(data);
            await PutBlobAsync(hash, fileName, data, "application/octet-stream", cancellationToken);
            return new IndexEntry { Hash = hash, Type = FileType, Id = fileName, Subfiles = 0, Size = data.LongLength };
        }

        private async Task<IndexEntry> PutDocIndexAsync(string docId, List<IndexEntry> files, CancellationToken cancellationToken)
        {
            var sorted = files.OrderBy(f => f.Id, StringComparer.Ordinal).ToList();
            var text = new StringBuilder("3\n");
            foreach (var f in sorted)
            {
                text.Append($"{f.Hash}:{FileType}:{f.Id}:0:{f.Size.ToString(CultureInfo.InvariantCulture)}\n");
            }

            // Document index hash = sha256 over the concatenated binary file hashes (rmapi HashEntries)
            byte[] concatenated = sorted.SelectMany(f => HexToBytes(f.Hash)).ToArray();
            string docHash;
            using (var sha = SHA256.Create())
            {
                docHash = ToHex(sha.ComputeHash(concatenated));
            }

            await PutBlobAsync(docHash, $"{docId}.docSchema", Utf8(text.ToString()), "application/octet-stream", cancellationToken);
            return new IndexEntry
            {
                Hash = docHash,
                Type = FileType,
                Id = docId,
                Subfiles = sorted.Count,
                Size = sorted.Sum(f => f.Size)
            };
        }

        private async Task AddToRootAsync(IndexEntry doc, CancellationToken cancellationToken)
        {
            for (int attempt = 1; attempt <= MaxRootAttempts; attempt++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                RootPointer root = await GetJsonAsync<RootPointer>(RootGetUrl, cancellationToken);
                string rootText = await GetTextAsync(BlobUrl + root.hash, "root.docSchema", cancellationToken);
                List<IndexEntry> entries = ParseIndex(rootText);

                entries.RemoveAll(e => e.Id == doc.Id);
                entries.Add(doc);
                entries.Sort((a, b) => string.CompareOrdinal(a.Id, b.Id));

                var text = new StringBuilder("4\n");
                text.Append($"0:.:{entries.Count}:{entries.Sum(e => e.Size).ToString(CultureInfo.InvariantCulture)}\n");
                foreach (var e in entries)
                {
                    text.Append($"{e.Hash}:{FileType}:{e.Id}:{e.Subfiles}:{e.Size.ToString(CultureInfo.InvariantCulture)}\n");
                }
                byte[] rootBytes = Utf8(text.ToString());
                string newRootHash = Sha256Hex(rootBytes);
                await PutBlobAsync(newRootHash, "root.docSchema", rootBytes, "text/plain; charset=UTF-8", cancellationToken);

                var body = JsonSerializer.Serialize(new { broadcast = true, hash = newRootHash, generation = root.generation });
                var request = new HttpRequestMessage(HttpMethod.Put, RootPutUrl)
                {
                    Content = new StringContent(body, Encoding.UTF8, "application/json")
                };
                request.Headers.TryAddWithoutValidation("rm-filename", "roothash");
                using (HttpResponseMessage response = await _client.SendAsync(request, cancellationToken))
                {
                    if (response.StatusCode == HttpStatusCode.PreconditionFailed)
                    {
                        Logger.Info($"Root changed while writing (attempt {attempt}); retrying");
                        continue;
                    }
                    if (!response.IsSuccessStatusCode)
                    {
                        string reason = await response.Content.ReadAsStringAsync();
                        throw new Exception($"reMarkable cloud refused the update ({(int)response.StatusCode}): {Trim(reason)}");
                    }
                }

                // Recovery breadcrumb: pointing the root back at the previous hash undoes this write.
                Logger.Info($"Root updated: previous hash {root.hash} (generation {root.generation}) -> new hash {newRootHash}");
                return;
            }
            throw new Exception("The reMarkable cloud kept changing while uploading; please try again.");
        }

        private static List<IndexEntry> ParseIndex(string text)
        {
            var lines = text.Replace("\r", "").Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).ToList();
            if (lines.Count == 0)
            {
                return new List<IndexEntry>();
            }
            string schema = lines[0];
            lines.RemoveAt(0);
            if (schema == "4")
            {
                if (lines.Count > 0 && lines[0].StartsWith("0:.:"))
                {
                    lines.RemoveAt(0);
                }
            }
            else if (schema != "3")
            {
                throw new Exception($"Unsupported root index schema {schema}; not writing to avoid damaging the cloud.");
            }

            var entries = new List<IndexEntry>();
            foreach (string line in lines)
            {
                var f = line.Split(':');
                if (f.Length != 5)
                {
                    throw new Exception("Unexpected root index line; not writing to avoid damaging the cloud.");
                }
                entries.Add(new IndexEntry
                {
                    Hash = f[0],
                    Type = f[1],
                    Id = f[2],
                    Subfiles = int.Parse(f[3], CultureInfo.InvariantCulture),
                    Size = long.Parse(f[4], CultureInfo.InvariantCulture)
                });
            }
            return entries;
        }

        private async Task PutBlobAsync(string hash, string fileName, byte[] data, string contentType, CancellationToken cancellationToken)
        {
            var content = new ByteArrayContent(data);
            content.Headers.ContentType = MediaTypeHeaderValue.Parse(contentType);
            var request = new HttpRequestMessage(HttpMethod.Put, BlobUrl + hash) { Content = content };
            request.Headers.TryAddWithoutValidation("rm-filename", fileName);
            request.Headers.TryAddWithoutValidation("x-goog-hash", "crc32c=" + Crc32C.Base64BigEndian(data));
            using (HttpResponseMessage response = await _client.SendAsync(request, cancellationToken))
            {
                if (!response.IsSuccessStatusCode)
                {
                    string reason = await response.Content.ReadAsStringAsync();
                    throw new Exception($"Uploading {fileName} failed ({(int)response.StatusCode}): {Trim(reason)}");
                }
            }
            Logger.Debug($"Uploaded blob {fileName} ({data.Length} bytes) as {hash}");
        }

        private async Task<T> GetJsonAsync<T>(string url, CancellationToken cancellationToken)
        {
            using (HttpResponseMessage response = await _client.GetAsync(url, cancellationToken))
            {
                response.EnsureSuccessStatusCode();
                return JsonSerializer.Deserialize<T>(await response.Content.ReadAsStringAsync());
            }
        }

        private async Task<string> GetTextAsync(string url, string fileName, CancellationToken cancellationToken)
        {
            var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.TryAddWithoutValidation("rm-filename", fileName);
            using (HttpResponseMessage response = await _client.SendAsync(request, cancellationToken))
            {
                response.EnsureSuccessStatusCode();
                return await response.Content.ReadAsStringAsync();
            }
        }

        private static string MetadataJson(string name, string parentId, string type)
        {
            string now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds().ToString(CultureInfo.InvariantCulture);
            return JsonSerializer.Serialize(new
            {
                visibleName = name,
                type = type,
                parent = parentId,
                lastModified = now,
                lastOpened = "",
                lastOpenedPage = 0,
                version = 0,
                pinned = false,
                synced = true,
                modified = false,
                deleted = false,
                metadatamodified = false
            });
        }

        private static string PdfContentJson(string fileType)
        {
            return JsonSerializer.Serialize(new
            {
                dummyDocument = false,
                extraMetadata = new { LastPen = "Finelinerv2", LastTool = "Finelinerv2", LastFinelinerv2Size = "1" },
                fileType = fileType,
                fontName = "",
                lastOpenedPage = 0,
                lineHeight = -1,
                margins = 180,
                orientation = "",
                pageCount = 0,
                pages = (string[])null,
                textScale = 1
            });
        }

        private static byte[] Utf8(string s) => new UTF8Encoding(false).GetBytes(s);

        private static string Sha256Hex(byte[] data)
        {
            using (var sha = SHA256.Create())
            {
                return ToHex(sha.ComputeHash(data));
            }
        }

        private static string ToHex(byte[] bytes)
        {
            var sb = new StringBuilder(bytes.Length * 2);
            foreach (byte b in bytes)
            {
                sb.Append(b.ToString("x2"));
            }
            return sb.ToString();
        }

        private static byte[] HexToBytes(string hex)
        {
            var bytes = new byte[hex.Length / 2];
            for (int i = 0; i < bytes.Length; i++)
            {
                bytes[i] = Convert.ToByte(hex.Substring(i * 2, 2), 16);
            }
            return bytes;
        }

        private static string Trim(string s) => s == null ? "" : (s.Length > 200 ? s.Substring(0, 200) : s);
    }

    public class RmUploadResult
    {
        public string Id { get; set; }
        /** Index hash of the new document; the cloud tree reports a different hash once it changes. */
        public string Hash { get; set; }
    }

    /// <summary>CRC-32C (Castagnoli), as Google Cloud Storage expects in x-goog-hash.</summary>
    internal static class Crc32C
    {
        private static readonly uint[] Table = BuildTable();

        private static uint[] BuildTable()
        {
            const uint poly = 0x82F63B78;
            var table = new uint[256];
            for (uint i = 0; i < 256; i++)
            {
                uint c = i;
                for (int k = 0; k < 8; k++)
                {
                    c = (c & 1) != 0 ? (c >> 1) ^ poly : c >> 1;
                }
                table[i] = c;
            }
            return table;
        }

        public static uint Compute(byte[] data)
        {
            uint crc = 0xFFFFFFFF;
            foreach (byte b in data)
            {
                crc = Table[(crc ^ b) & 0xFF] ^ (crc >> 8);
            }
            return crc ^ 0xFFFFFFFF;
        }

        public static string Base64BigEndian(byte[] data)
        {
            uint crc = Compute(data);
            byte[] be = { (byte)(crc >> 24), (byte)(crc >> 16), (byte)(crc >> 8), (byte)crc };
            return Convert.ToBase64String(be);
        }
    }
}
