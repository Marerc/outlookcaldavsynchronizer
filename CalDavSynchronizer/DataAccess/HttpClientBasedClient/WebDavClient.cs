// This file is Part of CalDavSynchronizer (http://outlookcaldavsynchronizer.sourceforge.net/)
// Copyright (c) 2015 Gerhard Zehetbauer
// Copyright (c) 2015 Alexander Nimmervoll
// 
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as
// published by the Free Software Foundation, either version 3 of the
// License, or (at your option) any later version.
// 
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
// 
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <http://www.gnu.org/licenses/>.

using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using CalDavSynchronizer.Implementation;
using log4net;

namespace CalDavSynchronizer.DataAccess.HttpClientBasedClient
{
    public class WebDavClient : WebDavClientBase, IWebDavClient
    {
        private static readonly ILog s_logger = LogManager.GetLogger(MethodInfo.GetCurrentMethod().DeclaringType);

        private readonly ProductInfoHeaderValue _productInfo;
        private readonly Func<Task<HttpClient>> _httpClientFactory;
        private HttpClient _httpClient;
        private readonly bool _closeConnectionAfterEachRequest;
        private readonly bool _sendEtagsWithoutQuote;

        public WebDavClient(
            Func<Task<HttpClient>> httpClientFactory,
            string productName,
            string productVersion,
            bool closeConnectionAfterEachRequest,
            bool acceptInvalidChars,
            bool sendEtagsWithoutQuote)
            : base(acceptInvalidChars)
        {
            if (httpClientFactory == null)
                throw new ArgumentNullException("httpClientFactory");

            _productInfo = new ProductInfoHeaderValue(productName, productVersion);
            _httpClientFactory = httpClientFactory;
            _closeConnectionAfterEachRequest = closeConnectionAfterEachRequest;
            _sendEtagsWithoutQuote = sendEtagsWithoutQuote;
        }

        public async Task<XmlDocumentWithNamespaceManager> ExecuteWebDavRequestAndReadResponse(
            Uri url,
            string httpMethod,
            int? depth,
            string ifMatch,
            string ifNoneMatch,
            string mediaType,
            string requestBody)
        {
            try
            {
                var response = await ExecuteWebDavRequest(url, httpMethod, depth, ifMatch, ifNoneMatch, mediaType, requestBody);
                using (response.Item2)
                {
                    using (var responseStream = await response.Item2.Content.ReadAsStreamAsync())
                    {
                        return CreateXmlDocument(responseStream, response.Item3);
                    }
                }
            }
            catch (HttpRequestException x)
            {
                throw WebExceptionMapper.Map(x);
            }
        }

        public async Task<IHttpHeaders> ExecuteWebDavRequestAndReturnResponseHeaders(
            Uri url,
            string httpMethod,
            int? depth,
            string ifMatch,
            string ifNoneMatch,
            string mediaType,
            string requestBody)
        {
            try
            {
                var result = await ExecuteWebDavRequest(url, httpMethod, depth, ifMatch, ifNoneMatch, mediaType, requestBody);
                using (var response = result.Item2)
                {
                    return new HttpResponseHeadersAdapter(result.Item1, response.Headers);
                }
            }
            catch (HttpRequestException x)
            {
                throw WebExceptionMapper.Map(x);
            }
        }

        public async Task<byte[]> GetManagedAttachment(Uri url, long maxBytes)
        {
            if (maxBytes <= 0)
                throw new ArgumentOutOfRangeException(nameof(maxBytes));
            if (_httpClient == null)
                _httpClient = await _httpClientFactory();
            using (var request = new HttpRequestMessage(HttpMethod.Get, url))
            using (var timeout = new System.Threading.CancellationTokenSource(TimeSpan.FromSeconds(30)))
            {
                request.Headers.UserAgent.Add(_productInfo);
                using (var response = await _httpClient.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, timeout.Token))
                {
                    await EnsureSuccessStatusCode(response);
                    if (response.Content.Headers.ContentLength > maxBytes)
                        throw new InvalidOperationException("Managed attachment exceeds the configured size limit.");
                    using (var stream = await response.Content.ReadAsStreamAsync())
                    using (var buffer = new MemoryStream())
                    {
                        var chunk = new byte[8192];
                        int count;
                        while ((count = await stream.ReadAsync(chunk, 0, chunk.Length, timeout.Token)) > 0)
                        {
                            if (buffer.Length + count > maxBytes)
                                throw new InvalidOperationException("Managed attachment exceeds the configured size limit.");
                            buffer.Write(chunk, 0, count);
                        }
                        return buffer.ToArray();
                    }
                }
            }
        }

        public async Task<(string Version, string ManagedId)> PostManagedAttachment(Uri url, string etag, string fileName, string mimeType, byte[] data)
        {
            if (_httpClient == null)
                _httpClient = await _httpClientFactory();
            using (var request = new HttpRequestMessage(HttpMethod.Post, url))
            {
                request.Headers.UserAgent.Add(_productInfo);
                if (!string.IsNullOrEmpty(etag))
                    request.Headers.TryAddWithoutValidation("If-Match", _sendEtagsWithoutQuote ? etag.Trim('"') : etag);

                if (data != null)
                {
                    request.Content = new ByteArrayContent(data);
                    MediaTypeHeaderValue contentType;
                    request.Content.Headers.ContentType = MediaTypeHeaderValue.TryParse(mimeType, out contentType) ? contentType : new MediaTypeHeaderValue("application/octet-stream");
                    request.Content.Headers.ContentDisposition = new ContentDispositionHeaderValue("attachment") { FileNameStar = fileName };
                }
                request.Headers.TryAddWithoutValidation("Prefer", "return=representation");
                using (var response = await _httpClient.SendAsync(request))
                {
                    await EnsureSuccessStatusCode(response);
                    System.Collections.Generic.IEnumerable<string> managedIds;
                    var managedId = response.Headers.TryGetValues("Cal-Managed-ID", out managedIds)
                        ? System.Linq.Enumerable.FirstOrDefault(managedIds) : null;
                    return (response.Headers.ETag == null ? null : response.Headers.ETag.ToString(), managedId);
                }
            }
        }

        private async Task<Tuple<HttpResponseHeaders, HttpResponseMessage, Uri>> ExecuteWebDavRequest(
            Uri url,
            string httpMethod,
            int? depth,
            string ifMatch,
            string ifNoneMatch,
            string mediaType,
            string requestBody,
            HttpResponseHeaders headersFromFirstCall = null)
        {
            HttpResponseMessage response;

            using (var requestMessage = new HttpRequestMessage())
            {
                requestMessage.RequestUri = url;
                requestMessage.Headers.UserAgent.Add(_productInfo);
                requestMessage.Method = new HttpMethod(httpMethod);

                if (depth != null)
                    requestMessage.Headers.Add("Depth", depth.ToString());

                if (!string.IsNullOrEmpty(ifMatch))
                {
                    if (_sendEtagsWithoutQuote)
                        requestMessage.Headers.TryAddWithoutValidation("If-Match", ifMatch.Trim('\"'));
                    else
                        requestMessage.Headers.Add("If-Match", ifMatch);
                }

                if (!string.IsNullOrEmpty(ifNoneMatch))
                    requestMessage.Headers.Add("If-None-Match", ifNoneMatch);

                if (!string.IsNullOrEmpty(requestBody))
                {
                    requestMessage.Content = new StringContent(requestBody, Encoding.UTF8, mediaType);
                }

                if (_httpClient == null)
                {
                    _httpClient = await _httpClientFactory();
                    if (_closeConnectionAfterEachRequest)
                        _httpClient.DefaultRequestHeaders.Add("Connection", "close");
                }

                response = await _httpClient.SendAsync(requestMessage);
            }

            try
            {
                if (response.StatusCode == HttpStatusCode.Moved || response.StatusCode == HttpStatusCode.Redirect || response.StatusCode == HttpStatusCode.TemporaryRedirect || response.StatusCode == HttpStatusCode.SeeOther)
                {
                    if (response.Headers.Location != null)
                    {
                        var location = response.Headers.Location;
                        response.Dispose();
                        var effectiveLocation = location.IsAbsoluteUri ? location : new Uri(url, location);
                        return await ExecuteWebDavRequest(effectiveLocation, httpMethod, depth, ifMatch, ifNoneMatch, mediaType, requestBody, headersFromFirstCall ?? response.Headers);
                    }
                    else
                    {
                        s_logger.Warn("Ignoring Redirection without Location header.");
                    }
                }

                await EnsureSuccessStatusCode(response);

                return Tuple.Create(headersFromFirstCall ?? response.Headers, response, url);
            }
            catch (Exception)
            {
                if (response != null)
                    response.Dispose();
                throw;
            }
        }

        private static async Task EnsureSuccessStatusCode(HttpResponseMessage response)
        {
            if (!response.IsSuccessStatusCode)
            {
                string responseMessage = null;

                try
                {
                    using (var responseStream = await response.Content.ReadAsStreamAsync())
                    {
                        using (var reader = new StreamReader(responseStream, Encoding.UTF8))
                        {
                            responseMessage = reader.ReadToEnd();
                        }
                    }
                }
                catch (Exception x)
                {
                    s_logger.Error("Exception while trying to read the error message.", x);
                }

                throw WebExceptionMapper.Map(
                    new WebDavClientException(
                        response.StatusCode,
                        response.ReasonPhrase ?? response.StatusCode.ToString(),
                        responseMessage,
                        response.Headers != null ? (IHttpHeaders) new HttpResponseHeadersAdapter(response.Headers, response.Headers) : new NullHeaders()));
            }
        }
    }
}