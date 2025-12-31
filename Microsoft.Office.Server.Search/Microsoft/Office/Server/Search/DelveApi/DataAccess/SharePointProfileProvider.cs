using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess;

internal sealed class SharePointProfileProvider
{
	private const string LegacyBlogKey = "urn_x003a_schemas_x002d_microsoft_x002d_com_x003a_sharepoint_x003a_portal_x003a_profile_x003a_blogwebid";

	private const string WebPropertiesPath = "_api/web/allproperties";

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient sharePointHttpClient;

	public SharePointProfileProvider(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient sharePointHttpClient)
	{
		this.sharePointHttpClient = sharePointHttpClient;
	}

	public async Task<HttpResponseMessage> GetPersonProfileImage(string imageUrl)
	{
		Stopwatch stopwatch = Stopwatch.StartNew();
		try
		{
			int num = default(int);
			_ = num;
			_ = 0;
			try
			{
				using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, imageUrl);
				requestMessage.Headers.Add("Accept", "image/*");
				return await sharePointHttpClient.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch (Exception ex)
			{
				if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
				{
					throw;
				}
				ULS.SendTraceTag(8754572u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to fetch user's profile image: {0}", ex);
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch user's profile image.");
			}
		}
		finally
		{
			ULS.SendTraceTag(8754573u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "GetPersonProfileImage finished in {0} ms", stopwatch.ElapsedMilliseconds);
		}
	}

	public async Task<bool> GetHasLegacyBlog(string oneDriveUrl)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			string rootUri = oneDriveUrl.TrimEnd('/');
			string requestUri = string.Format("{0}/{1}", rootUri, "_api/web/allproperties");
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonResponseWrapper<Dictionary<string, object>>> requestHelper = new Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.HttpRequestExecutor<Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST.SearchResult.JsonResponseWrapper<Dictionary<string, object>>>(sharePointHttpClient, new Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorContext("GetHasLegacyBlog"));
			return (await requestHelper.PerformGetRequestAsync(new Uri(requestUri)).ConfigureAwait(continueOnCapturedContext: false)).D.ContainsKey("urn_x003a_schemas_x002d_microsoft_x002d_com_x003a_sharepoint_x003a_portal_x003a_profile_x003a_blogwebid");
		}
		catch (Exception ex)
		{
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierException || ex is HttpResponseException)
			{
				throw;
			}
			ULS.SendTraceTag(8754574u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed to fetch properties for a web: {0}", ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError, "Failed to fetch properties for a web.");
		}
	}
}
