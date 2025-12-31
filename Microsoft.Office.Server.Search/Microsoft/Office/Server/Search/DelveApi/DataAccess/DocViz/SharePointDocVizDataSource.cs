using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;
using Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz;

internal class SharePointDocVizDataSource : Microsoft.Office.Server.Search.DelveApi.DataAccess.DocViz.DocVizBaseDataSource
{
	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory factory;

	public SharePointDocVizDataSource(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, Microsoft.Office.Server.Search.DelveApi.DataAccess.IDataAccessFactory factory)
	{
		this.apiContext = apiContext;
		this.factory = factory;
	}

	protected override async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> GetImage(HttpRequestMessage outgoingRequestMessage)
	{
		Stopwatch watch = Stopwatch.StartNew();
		ULS.SendTraceTag(7698242u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Requesting preview from docviz: {0}", outgoingRequestMessage.RequestUri);
		outgoingRequestMessage.Headers.Add("Accept", "image/*");
		string[] ifNoneMattchHeaders = apiContext.RequestHttpHeaders.GetValues("If-None-Match");
		if (ifNoneMattchHeaders != null)
		{
			string[] array = ifNoneMattchHeaders;
			foreach (string tag in array)
			{
				outgoingRequestMessage.Headers.IfNoneMatch.Add(new EntityTagHeaderValue(tag));
			}
		}
		Guid originalCorrelationId = ULS.CorrelationGet();
		try
		{
			Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient = factory.CreateSharePointHttpClient();
			using HttpResponseMessage outgoingResponseMessage = await httpClient.SendAsync(outgoingRequestMessage, followRedirects: false).ConfigureAwait(continueOnCapturedContext: false);
			if (outgoingResponseMessage.IsSuccessStatusCode)
			{
				using Stream stream = await outgoingResponseMessage.Content.ReadAsStreamAsync().ConfigureAwait(continueOnCapturedContext: false);
				byte[] array2 = new byte[stream.Length];
				if (stream.Read(array2, 0, array2.Length) > 0)
				{
					Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview preview = new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview();
					preview.Url = string.Empty;
					preview.ContentType = outgoingResponseMessage.Content.Headers.ContentType.MediaType;
					preview.ImageInBase64 = Convert.ToBase64String(array2);
					Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview result = preview;
					ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
					originalCorrelationId = Guid.Empty;
					watch.Stop();
					ULS.SendTraceTag(7698243u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Downloaded preview length {0}b; type: {1}; request took: {2}ms", stream.Length, outgoingResponseMessage.Content.Headers.ContentType.MediaType, watch.ElapsedMilliseconds);
					return result;
				}
			}
			watch.Stop();
			WriteLogsOnFailures(outgoingResponseMessage, watch.ElapsedMilliseconds);
			return new Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview();
		}
		catch (Exception ex)
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				originalCorrelationId = Guid.Empty;
			}
			ULS.SendTraceTag(7698244u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "Exception while requesting and downloading a preview: {0}", ex);
			return null;
		}
		finally
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			}
		}
	}

	private static void WriteLogsOnFailures(HttpResponseMessage outgoingResponseMessage, long elapsedMilliseconds)
	{
		HttpStatusCode statusCode = outgoingResponseMessage.StatusCode;
		ULS.SendTraceTag(output: (statusCode != HttpStatusCode.NotFound && statusCode != HttpStatusCode.NotModified) ? string.Format(CultureInfo.InvariantCulture, "Image download failed: {0}; and request took {1}ms", new object[2] { outgoingResponseMessage.ReasonPhrase, elapsedMilliseconds }) : string.Format(CultureInfo.InvariantCulture, "Status code from DocViz is {0}; and request took {1}ms", new object[2] { statusCode, elapsedMilliseconds }), tagID: 7698245u, categoryID: ULSCat.msoulscat_SEARCH_DelveMiddleTier, level: ULSTraceLevel.Medium);
	}

	protected override string ConstructDocVizRequestUrl(string index, string resolution, string[] queryParameters, string clientType)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0}_layouts/15/getpreview.ashx?guidSite={1}&guidWeb={2}&guidFile={3}&docId={4}&metadataToken={5}&clienttype={6}", apiContext.SharePointServerUrl, queryParameters[0], queryParameters[1], queryParameters[2], queryParameters[3], queryParameters[4], clientType);
		if (!string.IsNullOrEmpty(index))
		{
			stringBuilder.Append("&index=").Append(WebUtility.UrlEncode(index));
		}
		if (!string.IsNullOrEmpty(resolution))
		{
			stringBuilder.Append("&resolution=").Append(WebUtility.UrlEncode(resolution));
		}
		return stringBuilder.ToString();
	}

	public override async Task<Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview> GetDocVizPreview(string[] docvizData)
	{
		string clientType = apiContext.ClientType;
		string requestUrl = ConstructDocVizRequestUrl(null, null, docvizData, clientType);
		Microsoft.Office.Server.Search.DelveApi.DataModel.DelveEmbed.Preview preview;
		using (HttpRequestMessage outgoingRequestMessage = new HttpRequestMessage(HttpMethod.Get, requestUrl))
		{
			preview = await GetImage(outgoingRequestMessage).ConfigureAwait(continueOnCapturedContext: false);
		}
		if (preview != null)
		{
			preview.Url = requestUrl;
		}
		return preview;
	}
}
