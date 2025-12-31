using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.IdentityModel.OAuth2;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal class AadGraphHttpClient : Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.BaseHttpClient
{
	public AadGraphHttpClient(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
		: base(apiContext)
	{
	}

	internal AadGraphHttpClient()
	{
	}

	internal AadGraphHttpClient(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext, HttpMessageHandler messageHandler)
		: base(apiContext, messageHandler)
	{
	}

	public override Task<Stream> SendAsync(string requestMethod, string url, string authenticationRealm, string jsonBody, int maxAttempts = 2)
	{
		HttpWebRequest httpWebRequest = GetHttpWebRequest(requestMethod, url, authenticationRealm, jsonBody);
		return SendAsync(httpWebRequest, maxAttempts);
	}

	public async Task<Stream> SendAsync(HttpWebRequest request, int maxAttempts = 2)
	{
		return (await SendAsyncReturnResponse(request, maxAttempts).ConfigureAwait(continueOnCapturedContext: false)).GetResponseStream();
	}

	public async Task<WebResponse> SendAsyncReturnResponse(HttpWebRequest request, int maxAttempts = 2)
	{
		string url = request.RequestUri.AbsoluteUri;
		int attempt = 0;
		int baselineDelayMs = 500;
		Random random = new Random();
		using SPReliabilityMonitor monitor = new SPReliabilityMonitor("DelveApi-DelveEnabled-AzureADGetRequest", TaggingUtilities.ReserveTag(7444567u), TaggingUtilities.ReserveTag(7444568u), TaggingUtilities.ReserveTag(7444569u));
		while (true)
		{
			int num;
			attempt = (num = attempt + 1);
			if (num > maxAttempts)
			{
				break;
			}
			try
			{
				Guid originalCorrelationId = ULS.CorrelationGet();
				WebResponse responseStream;
				try
				{
					responseStream = await request.GetResponseAsync().ConfigureAwait(continueOnCapturedContext: false);
				}
				finally
				{
					ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
				}
				monitor.Success();
				return responseStream;
			}
			catch (Exception ex)
			{
				string logMessage;
				if (attempt == maxAttempts || !IsRetriableError(ex))
				{
					logMessage = string.Format(CultureInfo.InvariantCulture, "AadGraphHttpClient.SendAsync: Failed. Query to AAD Graph API failed. QueryURL: [{0}], Exception: msg[{1}] stackTrace=[{2}]", new object[3] { url, ex.Message, ex.StackTrace });
					ULS.SendTraceTag(7444572u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, logMessage);
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7444573u), logMessage);
					throw;
				}
				int num2 = baselineDelayMs + random.Next((int)((double)baselineDelayMs * 0.5), baselineDelayMs);
				logMessage = string.Format(CultureInfo.InvariantCulture, "AadGraphHttpClient.SendAsync: Failed, Retrying in {0}ms. Query to AAD Graph API failed. QueryURL: [{1}], Exception: msg[{2}] stackTrace=[{3}]", num2, url, ex.Message, ex.StackTrace);
				ULS.SendTraceTag(7444574u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, logMessage);
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7444575u), logMessage);
				Thread.Sleep(num2);
				baselineDelayMs *= 2;
			}
		}
		throw new InvalidOperationException("This should never be thrown.");
	}

	public static HttpWebRequest GetHttpWebRequest(string requestMethod, string url, string authenticationRealm, string jsonBody, SPReliabilityMonitor monitor = null)
	{
		HttpWebRequest httpWebRequest = (HttpWebRequest)SPWebRequest.SafeCreate(new Uri(url), SPContext.Current);
		SPOAuth2BearerCredentials tenantCredentials = null;
		httpWebRequest.Method = requestMethod;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				tenantCredentials = SPOAuth2BearerCredentials.Create(SPIdentityContext.Current, null, authenticationRealm);
			});
			httpWebRequest.Credentials = tenantCredentials;
		}
		catch (Exception ex)
		{
			string output = string.Format(CultureInfo.InvariantCulture, "GraphQuerySharePointOm.CallAadGraphApi: Failed. User info call to generate tenant S2S token failed. Exception:msg[{0}] stackTrace=[{1}]", new object[2] { ex.Message, ex.StackTrace });
			ULS.SendTraceTag(7444571u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, output);
			throw;
		}
		if (!string.IsNullOrEmpty(jsonBody))
		{
			using StreamWriter streamWriter = new StreamWriter(httpWebRequest.GetRequestStream());
			httpWebRequest.ContentType = "application/json";
			streamWriter.WriteLine(jsonBody);
			streamWriter.Close();
		}
		return httpWebRequest;
	}
}
