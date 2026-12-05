using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Json;
using System.Threading.Tasks;

namespace RemarkableSync
{
    /// <summary>
    /// Thin wrapper over the reMarkable "sync15" blob storage API.
    ///
    /// The cloud retired the old signed-URL flow (POST /api/v1/signed-urls/downloads, then GET the
    /// returned Google Storage URL, reading the generation from the x-goog-generation header).
    /// Blobs are now fetched directly with the user bearer token, and the root hash/generation
    /// come from a dedicated JSON endpoint. Endpoints mirror ddvk/rmapi (config/url.go).
    /// </summary>
    class V2HttpHelper
    {
        private static string SyncHost = "https://internal.cloud.remarkable.com";
        private static string RootUrl = SyncHost + "/sync/v4/root";
        private static string BlobUrl = SyncHost + "/sync/v3/files/";
        private static string FileNameHeader = "rm-filename";

        private HttpClient _client;

        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();

        public V2HttpHelper(HttpClient client)
        {
            _client = client;
        }

        /// <summary>
        /// Gets the current root index hash and generation.
        /// </summary>
        public async Task<RootInfo> GetRootAsync()
        {
            Logger.Debug("Entering: get root");
            try
            {
                HttpResponseMessage response = await _client.GetAsync(new Uri(RootUrl));
                if (!response.IsSuccessStatusCode)
                {
                    throw new Exception($"Request failed with status code {response.StatusCode}");
                }

                RootInfo root = await HttpContentJsonExtensions.ReadFromJsonAsync<RootInfo>(response.Content);
                if (root == null || string.IsNullOrEmpty(root.hash))
                {
                    throw new Exception("Root response did not contain a hash");
                }
                Logger.Debug($"Root hash: {root.hash}, generation: {root.generation}, schema: {root.schemaVersion}");
                return root;
            }
            catch (Exception err)
            {
                Logger.Error($"Failed to get root. err: {err} ");
                return null;
            }
        }

        public async Task<BlobStream> GetBlobStreamFromHashAsync(string hash, string fileName = null)
        {
            Logger.Debug($"Entering: ..  hash = {hash}");
            try
            {
                using (HttpResponseMessage response = await SendBlobGetAsync(hash, fileName))
                {
                    return new BlobStream
                    {
                        Blob = await response.Content.ReadAsStringAsync()
                    };
                }
            }
            catch (Exception err)
            {
                Logger.Error($"Failed to complete GET for hash: {hash}. err: {err} ");
                return null;
            }
        }

        public async Task<Stream> GetStreamFromHashAsync(string hash, string fileName = null)
        {
            Logger.Debug($"Entering: ..  hash = {hash}");
            try
            {
                HttpResponseMessage response = await SendBlobGetAsync(hash, fileName);
                return await response.Content.ReadAsStreamAsync();
            }
            catch (Exception err)
            {
                Logger.Error($"Failed to complete GET for hash: {hash}. err: {err} ");
                return null;
            }
        }

        private async Task<HttpResponseMessage> SendBlobGetAsync(string hash, string fileName)
        {
            var request = new HttpRequestMessage
            {
                RequestUri = new Uri(BlobUrl + hash),
                Method = HttpMethod.Get
            };
            if (!string.IsNullOrEmpty(fileName))
            {
                request.Headers.TryAddWithoutValidation(FileNameHeader, fileName);
            }

            HttpResponseMessage response = await _client.SendAsync(request);
            if (!response.IsSuccessStatusCode)
            {
                response.Dispose();
                throw new Exception($"Request failed with status code {response.StatusCode}");
            }
            return response;
        }
    }

    class BlobStream
    {
        public string Blob { get; set; }
    }

    class RootInfo
    {
        public string hash { get; set; }
        public long generation { get; set; }
        public long schemaVersion { get; set; }
    }
}
