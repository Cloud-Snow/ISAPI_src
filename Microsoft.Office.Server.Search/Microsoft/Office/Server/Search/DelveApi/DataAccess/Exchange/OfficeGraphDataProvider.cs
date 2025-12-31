using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Follow;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Exchange;

internal sealed class OfficeGraphDataProvider
{
	private const string FollowActionsEndPoint = "api/beta/me/followactions";

	private const string FollowActionsDocumentResourceType = "Document";

	private readonly string authorizationHeader;

	public OfficeGraphDataProvider(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		NameValueCollection requestHttpHeaders = apiContext.RequestHttpHeaders;
		authorizationHeader = requestHttpHeaders.Get("X-OfficeGraphBasicAuthHeader");
		if (string.IsNullOrEmpty(authorizationHeader))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveFollowingAuthorizationError, "Unable to extract the basic authentication header.");
		}
	}

	public async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem> SetDocumentFollowActions(string resourceId, string appUsed, string device, bool isFollow)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			if (isFollow)
			{
				ULS.SendTraceTag(8209223u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Follow a document. ResourceId:{0}, AppUsed:{1}, Device:{2}", resourceId, appUsed, device);
			}
			else
			{
				ULS.SendTraceTag(8209224u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Unfollow a document. ResourceId:{0}, AppUsed:{1}, Device:{2}", resourceId, appUsed, device);
			}
			using HttpRequestMessage request = new HttpRequestMessage(requestUri: "https://outlook.office365.com/" + "api/beta/me/followactions", method: HttpMethod.Post);
			StringBuilder requestJson = new StringBuilder();
			requestJson.Append("{");
			requestJson.AppendFormat(CultureInfo.InvariantCulture, "\"ResourceId\":\"{0}\",", new object[1] { resourceId });
			requestJson.AppendFormat(CultureInfo.InvariantCulture, "\"ResourceType\":\"{0}\",", new object[1] { "Document" });
			requestJson.AppendFormat(CultureInfo.InvariantCulture, "\"AppUsed\":\"{0}\",", new object[1] { appUsed });
			requestJson.AppendFormat(CultureInfo.InvariantCulture, "\"Device\":\"{0}\",", new object[1] { device });
			requestJson.Append("\"ResourceTitle\":\"\",");
			requestJson.AppendFormat(CultureInfo.InvariantCulture, "\"IsFollowed\":{0}", new object[1] { isFollow ? "true" : "false" });
			requestJson.Append("}");
			request.Content = new StringContent(requestJson.ToString());
			request.Content.Headers.ContentType = MediaTypeHeaderValue.Parse("application/json");
			request.Headers.Authorization = new AuthenticationHeaderValue("Basic", authorizationHeader);
			return await GetResponseAsync(request).ConfigureAwait(continueOnCapturedContext: false);
		}
		catch (Microsoft.Office.Server.Search.DelveApi.MiddleTierException)
		{
			throw;
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(8209225u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to execute the follow/unfollow action. exception:{0}", ex2);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveFollowingFailed, ex2.Message);
		}
	}

	private async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem> GetResponseAsync(HttpRequestMessage request)
	{
		using HttpClient httpClient = new HttpClient(new LoggingHttpClientHandler());
		using HttpResponseMessage response = await httpClient.SendAsync(request).ConfigureAwait(continueOnCapturedContext: false);
		if (response.IsSuccessStatusCode)
		{
			if (response.Headers.TryGetValues("request-id", out var officeGraphRequestId))
			{
				ULS.SendTraceTag(8209226u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Office Graph request id:{0}", officeGraphRequestId);
			}
			using Stream stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(continueOnCapturedContext: false);
			DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeof(Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem));
			Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem followItem = (Microsoft.Office.Server.Search.DelveApi.DataModel.Follow.FollowItem)dataContractJsonSerializer.ReadObject(stream);
			ULS.SendTraceTag(8209227u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Office Graph request success. ResourceId:{0}, ServerId:{1}", followItem.ResourceId, followItem.Id);
			return followItem;
		}
		string errorResponse = await response.Content.ReadAsStringAsync().ConfigureAwait(continueOnCapturedContext: false);
		ULS.SendTraceTag(8209228u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Office Graph request failed. Response:{0}, ResponseCode:{1}", errorResponse, response.StatusCode);
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveFollowingOfficeGraphError, "Request to the Office Graph failed.")
		{
			InnerRequestStatusCode = response.StatusCode
		};
	}
}
