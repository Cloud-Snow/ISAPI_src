using System;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal sealed class HttpRequestExecutor<T>
{
	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient;

	private readonly Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorContext errorContext;

	public HttpRequestExecutor(Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.IHttpClient httpClient, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorContext errorContext)
	{
		this.httpClient = httpClient;
		this.errorContext = errorContext;
	}

	public Task<T> PerformPostRequestAsync(Uri requestUri, HttpContent content)
	{
		return ProcessRequestAsync(requestUri, HttpMethod.Post, delegate
		{
			HttpRequestMessage httpRequestMessage = new HttpRequestMessage(HttpMethod.Post, requestUri);
			httpRequestMessage.Headers.Add("Accept", "application/json;odata=verbose;charset=utf-8");
			httpRequestMessage.Content = content;
			httpRequestMessage.Content.Headers.ContentType = MediaTypeHeaderValue.Parse("application/json;odata=verbose");
			return httpRequestMessage;
		});
	}

	public Task<T> PerformGetRequestAsync(Uri requestUri)
	{
		return ProcessRequestAsync(requestUri, HttpMethod.Get, () => new HttpRequestMessage(HttpMethod.Get, requestUri)
		{
			Headers = { { "Accept", "application/json;odata=verbose;charset=utf-8" } }
		});
	}

	private async Task<T> ProcessRequestAsync(Uri requestUri, HttpMethod httpMethod, Func<HttpRequestMessage> requestMaker)
	{
		Guid originalCorrelationId = ULS.CorrelationGet();
		string errorCaseDescription = string.Empty;
		try
		{
			using HttpResponseMessage response = await Microsoft.Office.Server.Search.DelveApi.DataAccess.Http.BaseHttpClient.SendAsync(httpClient, requestUri, requestMaker).ConfigureAwait(continueOnCapturedContext: false);
			if (response.IsSuccessStatusCode)
			{
				return await response.Content.ReadAsAsync<T>().ConfigureAwait(continueOnCapturedContext: false);
			}
			if (response.StatusCode == HttpStatusCode.Unauthorized)
			{
				string methodName = errorContext.MethodName;
				errorCaseDescription = GetScenarioDescription(null, "External endpoint returned 'Unauthorized'.", methodName, requestUri.AbsoluteUri);
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(errorContext.AuthError, "External endpoint returned 'Unauthorized'.", response.StatusCode);
			}
			if (response.StatusCode == HttpStatusCode.Forbidden)
			{
				string methodName2 = errorContext.MethodName;
				errorCaseDescription = GetScenarioDescription(null, "External endpoint returned 'Forbidden'.", methodName2, requestUri.AbsoluteUri);
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(errorContext.ForbiddenError, "External endpoint returned 'Forbidden'.", response.StatusCode);
			}
			errorCaseDescription = GetScenarioDescription(await response.Content.ReadAsStringAsync().ConfigureAwait(continueOnCapturedContext: false), "Internal error.", errorContext.MethodName, requestUri.AbsoluteUri);
			throw CreateInternalException(requestUri, httpMethod, errorContext.InternalServerErrorCode, response);
		}
		catch (Exception ex)
		{
			ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			originalCorrelationId = Guid.Empty;
			ULS.SendTraceTag(8754582u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "External request for [{0}] failed with the following description: {1}. Exception: {2}", errorContext.MethodName, errorCaseDescription, ex);
			if (ex is Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException)
			{
				throw;
			}
			throw CreateInternalException(requestUri, httpMethod, errorContext.InternalServerErrorCode, null, ex.Message);
		}
		finally
		{
			if (originalCorrelationId != Guid.Empty)
			{
				ULS.CorrelationCloseExistingAndStartNew(originalCorrelationId);
			}
		}
	}

	private static Microsoft.Office.Server.Search.DelveApi.MiddleTierException CreateInternalException(Uri requestUri, HttpMethod httpMethod, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode errorCode, HttpResponseMessage response = null, string exceptionMessage = null)
	{
		string text = "Failed to call external endpoint.";
		if (!string.IsNullOrEmpty(exceptionMessage))
		{
			text = text + " Exception: " + exceptionMessage;
		}
		Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException ex = new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(errorCode, text);
		ex.InnerRequestMethod = httpMethod;
		ex.InnerRequestUri = requestUri;
		ex.InnerRequestStatusCode = response?.StatusCode;
		return ex;
	}

	private static string GetScenarioDescription(string content = null, string exceptionMessage = null, string method = null, string requestUri = null)
	{
		string text = "Failed to call external endpoint.";
		if (!string.IsNullOrEmpty(requestUri))
		{
			text = text + " Uri: " + requestUri;
		}
		if (!string.IsNullOrEmpty(method))
		{
			text = text + " Method: " + method;
		}
		if (!string.IsNullOrEmpty(exceptionMessage))
		{
			text = text + " Exception: " + exceptionMessage;
		}
		if (!string.IsNullOrEmpty(content))
		{
			text = text + " Server returned: " + content;
		}
		return text;
	}
}
