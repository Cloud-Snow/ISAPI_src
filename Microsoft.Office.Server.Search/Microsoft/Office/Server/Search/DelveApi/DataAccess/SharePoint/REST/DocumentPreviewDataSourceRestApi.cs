using System;
using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.REST;

internal class DocumentPreviewDataSourceRestApi : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IDocumentPreviewDataSource
{
	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient sharePointHttpClient;

	public DocumentPreviewDataSourceRestApi(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient sharePointHttpClient)
	{
		this.apiContext = apiContext;
		this.sharePointHttpClient = sharePointHttpClient;
	}

	public async Task<HttpResponseMessage> GetPreviewAsync(string siteId, string webId, string uniqueId, string docId, string metadataToken, uint imageIndex, string resolution)
	{
		string requestUrl = string.Format(CultureInfo.InvariantCulture, "{0}_layouts/15/getpreview.ashx?guidSite={1}&guidWeb={2}&guidFile={3}&docId={4}&metadataToken={5}&clienttype={6}", apiContext.SharePointServerUrl, WebUtility.UrlEncode(siteId), WebUtility.UrlEncode(webId), WebUtility.UrlEncode(uniqueId), docId, WebUtility.UrlEncode(metadataToken), WebUtility.UrlEncode(apiContext.ClientType));
		if (imageIndex != 0)
		{
			requestUrl = requestUrl + "&index=" + imageIndex;
		}
		if (!string.IsNullOrEmpty(resolution))
		{
			requestUrl = requestUrl + "&resolution=" + WebUtility.UrlEncode(resolution);
		}
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-DocumentPreviewDataSourceRestApi-GetDocumentPreview", TaggingUtilities.ReserveTag(8714401u), TaggingUtilities.ReserveTag(8714402u), TaggingUtilities.ReserveTag(8714403u));
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			using HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl);
			requestMessage.Headers.Add("Accept", "image/*");
			HttpResponseMessage response = await sharePointHttpClient.SendAsyncAndWrapResponse(requestMessage).ConfigureAwait(continueOnCapturedContext: false);
			monitor.Success();
			return response;
		}
		catch (Exception e)
		{
			monitor.DelveApiFailure(e, TaggingUtilities.ReserveTag(8714432u), TaggingUtilities.ReserveTag(8714433u));
			throw;
		}
	}
}
