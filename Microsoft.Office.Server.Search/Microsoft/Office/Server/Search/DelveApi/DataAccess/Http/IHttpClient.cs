using System.IO;
using System.Net.Http;
using System.Threading.Tasks;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal interface IHttpClient
{
	Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, bool followRedirects = true);

	Task<Stream> SendAsync(string requestMethod, string url, string authenticationRealm, string jsonBody, int maxAttempts = 2);

	Task<HttpResponseMessage> SendAsyncAndWrapResponse(HttpRequestMessage requestMessage);

	void SetAuthorizationToken(string token);

	Task<HttpResponseMessage> GetAsync(string requestUrl);
}
