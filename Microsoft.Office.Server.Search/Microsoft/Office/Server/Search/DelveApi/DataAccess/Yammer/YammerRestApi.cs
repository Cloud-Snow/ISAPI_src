using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer;

internal class YammerRestApi : Microsoft.Office.Server.Search.DelveApi.DataAccess.Yammer.IYammerExecutor
{
	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient;

	public YammerRestApi(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient)
	{
		this.httpClient = httpClient;
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse> GetYammerCommentCountsAsync(IList<string> urls)
	{
		if (urls == null || urls.Count == 0)
		{
			ULS.SendTraceTag(7473355u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "No input data for fetching Yammer counts");
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse();
		}
		return await SendYammerPostRequest(new Uri("https://api.yammer.com/" + "api/v1/count_messages_by_ogos"), JsonConvert.SerializeObject(new Dictionary<string, string[]> { 
		{
			"urls",
			urls.ToArray()
		} }), JsonConvert.DeserializeObject<Microsoft.Office.Server.Search.DelveApi.DataModel.Yammer.YammerCommentCountResponse>);
	}

	private Task<T> SendYammerPostRequest<T>(Uri endpoint, string body, Func<string, T> responseDeserializer)
	{
		return SendYammerRequest(endpoint, HttpMethod.Post, body, responseDeserializer);
	}

	private async Task<T> SendYammerRequest<T>(Uri endpoint, HttpMethod method, string body, Func<string, T> responseDeserializer)
	{
		Guid originalCorrelationId = ULS.CorrelationGet();
		try
		{
			using HttpRequestMessage request = new HttpRequestMessage(method, endpoint);
			if (!string.IsNullOrEmpty(body))
			{
				request.Content = new StringContent(body);
				request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
			}
			ULS.SendTraceTag(7473356u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Sending request to Yammer");
			using HttpResponseMessage response = await httpClient.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
			if (response.IsSuccessStatusCode)
			{
				T r = responseDeserializer(await response.Content.ReadAsStringAsync());
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				originalCorrelationId = Guid.Empty;
				ULS.SendTraceTag(7473357u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Yammer request ended successfully");
				return r;
			}
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.YammerApiError, "Protocol error")
			{
				InnerRequestUri = endpoint,
				InnerRequestMethod = method
			};
		}
		catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
		{
			throw;
		}
		catch (Exception ex2)
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				originalCorrelationId = Guid.Empty;
			}
			ULS.SendTraceTag(7473358u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "Yammer request failed: " + ex2.Message);
			Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException ex3 = new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.YammerApiError, "Yammer request failed: " + ex2.Message);
			ex3.InnerRequestUri = endpoint;
			ex3.InnerRequestMethod = method;
			throw ex3;
		}
		finally
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			}
		}
	}
}
