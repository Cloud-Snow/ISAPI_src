using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Web.Http;
using System.Web.Http.Controllers;
using System.Web.Http.Dispatcher;
using System.Web.Http.Filters;
using System.Web.Http.Hosting;
using System.Web.Http.Routing;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.DelveApi.DataAccess;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebServices;

public sealed class DelveApiService : HttpTaskAsyncHandler
{
	private static readonly HttpConfiguration httpConfiguration;

	private static readonly Task CompletedTask;

	public override bool IsReusable => true;

	static DelveApiService()
	{
		CompletedTask = Task.FromResult(0);
		using (new SPMonitoredScope("DelveApi_InitializeHttpConfig", TraceSeverity.Medium))
		{
			httpConfiguration = new HttpConfiguration();
			IFilter filter = new Microsoft.Office.Server.Search.DelveApi.REST.DelveApiExceptionFilterAttribute();
			if (!httpConfiguration.Filters.Contains(filter))
			{
				httpConfiguration.Filters.Add(filter);
			}
			httpConfiguration.Services.Replace(typeof(IHttpControllerSelector), new DelveApiControllerSelector(httpConfiguration));
			httpConfiguration.Initializer = CustomInitializerWithoutTracemanager;
			httpConfiguration.MapHttpAttributeRoutes();
			httpConfiguration.EnsureInitialized();
		}
	}

	private static void CustomInitializerWithoutTracemanager(HttpConfiguration httpConfiguration)
	{
		httpConfiguration.Formatters.XmlFormatter.SupportedMediaTypes.Clear();
	}

	public override async Task ProcessRequestAsync(HttpContext context)
	{
		using (new SPMonitoredScope("DelveApi_ProcessRequest", TraceSeverity.Medium))
		{
			ThrowIfNotFlighted();
			ThrowIfNotAuthorized();
			try
			{
				await ProcessRequestCoreAsync(context).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7123478u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "DelveApi unexpected exception {0}.", ex);
				throw;
			}
		}
	}

	private async Task ProcessRequestCoreAsync(HttpContext context)
	{
		Exception exception = null;
		HttpResponseMessage response = null;
		HttpContextBase contextBase = new HttpContextWrapper(context);
		HttpRequestMessage message = ConvertRequest(contextBase);
		try
		{
			message.SetConfiguration(httpConfiguration);
			IHttpRouteData routeData = httpConfiguration.Routes.GetRouteData(message);
			message.SetRouteData(routeData);
			HttpControllerDescriptor descriptor = new DelveApiControllerSelector(httpConfiguration).SelectController(message);
			DelveApiController controller = (DelveApiController)descriptor.CreateController(message);
			controller.DataAccessFactory = new Microsoft.Office.Server.Search.DelveApi.DataAccess.DataAccessFactory(context);
			HttpControllerContext controllerContext = new HttpControllerContext(httpConfiguration, routeData, message)
			{
				ControllerDescriptor = descriptor,
				RequestContext = new HttpRequestContext
				{
					Configuration = httpConfiguration
				},
				Controller = controller,
				RouteData = routeData,
				Configuration = httpConfiguration
			};
			response = await controller.ExecuteAsync(controllerContext, CancellationToken.None).ConfigureAwait(continueOnCapturedContext: false);
			await WriteResponseContentAsync(contextBase, response, message).ConfigureAwait(continueOnCapturedContext: false);
		}
		catch (Exception ex)
		{
			exception = ((ex is AggregateException && ex.InnerException != null) ? ex.InnerException : ex);
			if (!(exception is HttpResponseException))
			{
				ULS.SendTraceTag(7123480u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Unexpected, "DelveApi exception {0}.", exception);
			}
		}
		if (exception != null)
		{
			await CreateErrorResponseAsync(contextBase, response?.Content, message, exception).ConfigureAwait(continueOnCapturedContext: false);
		}
	}

	internal static HttpRequestMessage ConvertRequest(HttpContextBase httpContextBase)
	{
		HttpRequestBase requestBase = httpContextBase.Request;
		HttpMethod method = new HttpMethod(httpContextBase.Request.HttpMethod);
		Uri url = requestBase.Url;
		HttpRequestMessage httpRequestMessage = new HttpRequestMessage(method, url);
		Stream inputStream = requestBase.InputStream;
		httpRequestMessage.Content = new StreamContent(inputStream);
		foreach (string header in requestBase.Headers)
		{
			string[] values = requestBase.Headers.GetValues(header);
			AddHeaderToHttpRequestMessage(httpRequestMessage, header, values);
		}
		httpRequestMessage.Properties.Add("MS_HttpContext", httpContextBase);
		httpRequestMessage.Properties.Add(HttpPropertyKeys.IsLocalKey, new Lazy<bool>(() => requestBase.IsLocal));
		httpRequestMessage.Properties.Add(HttpPropertyKeys.IncludeErrorDetailKey, new Lazy<bool>(() => !httpContextBase.IsCustomErrorEnabled));
		return httpRequestMessage;
	}

	private static Task WriteResponseContentAsync(HttpContextBase httpContextBase, HttpResponseMessage response, HttpRequestMessage request)
	{
		HttpResponseBase response2 = httpContextBase.Response;
		HttpContent content = response.Content;
		CopyHeaders(response.Headers, httpContextBase);
		if (content != null)
		{
			_ = response.Content.Headers.ContentLength;
			CopyHeaders(response.Content.Headers, httpContextBase);
			response2.BufferOutput = true;
			return WriteBufferedResponseContentAsync(httpContextBase, content, request);
		}
		httpContextBase.Response.StatusCode = (int)response.StatusCode;
		httpContextBase.Response.StatusDescription = response.ReasonPhrase;
		httpContextBase.Response.Write(string.Empty);
		return CompletedTask;
	}

	private static void AddHeaderToHttpRequestMessage(HttpRequestMessage httpRequestMessage, string headerName, string[] headerValues)
	{
		if (!httpRequestMessage.Headers.TryAddWithoutValidation(headerName, headerValues))
		{
			httpRequestMessage.Content.Headers.TryAddWithoutValidation(headerName, headerValues);
		}
	}

	private static void CopyHeaders(HttpHeaders from, HttpContextBase to)
	{
		foreach (KeyValuePair<string, IEnumerable<string>> item in from)
		{
			string key = item.Key;
			foreach (string item2 in item.Value)
			{
				to.Response.AppendHeader(key, item2);
			}
		}
	}

	internal static async Task WriteBufferedResponseContentAsync(HttpContextBase httpContextBase, HttpContent responseContent, HttpRequestMessage request)
	{
		HttpResponseBase httpResponseBase = httpContextBase.Response;
		Exception exception = null;
		try
		{
			await responseContent.CopyToAsync(httpResponseBase.OutputStream).ConfigureAwait(continueOnCapturedContext: false);
		}
		catch (Exception ex)
		{
			exception = ex;
		}
		if (exception != null)
		{
			await CreateErrorResponseAsync(httpContextBase, responseContent, request, exception).ConfigureAwait(continueOnCapturedContext: false);
		}
	}

	internal static Task CreateErrorResponseAsync(HttpContextBase httpContextBase, HttpContent responseContent, HttpRequestMessage request, Exception exception)
	{
		HttpResponseBase response = httpContextBase.Response;
		HttpResponseException ex = exception as HttpResponseException;
		ClearContentAndHeaders(response);
		HttpResponseMessage httpResponseMessage;
		if (ex != null)
		{
			httpResponseMessage = ex.Response;
		}
		else
		{
			try
			{
				MediaTypeHeaderValue mediaTypeHeaderValue = null;
				if (responseContent != null && responseContent.Headers != null)
				{
					mediaTypeHeaderValue = responseContent.Headers.ContentType;
				}
				string message = ((mediaTypeHeaderValue != null) ? string.Format(CultureInfo.CurrentCulture, "The '{0}' type failed to serialize the response body for content type '{1}'.", new object[2]
				{
					responseContent.GetType().Name,
					mediaTypeHeaderValue
				}) : ((responseContent == null) ? "Internal error." : string.Format(CultureInfo.CurrentCulture, "The '{0}' type failed to serialize the response body.", new object[1] { responseContent.GetType().Name })));
				httpResponseMessage = request.CreateErrorResponse(HttpStatusCode.InternalServerError, new InvalidOperationException(message, exception));
				httpResponseMessage.StatusCode = HttpStatusCode.InternalServerError;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(7123481u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Failed creating an HttpResponseMessage for the error response: {0}. Original exception was: {1}", ex2, exception);
				CreateEmptyErrorResponse(response);
				return CompletedTask;
			}
		}
		CopyResponseStatusAndHeaders(httpContextBase, httpResponseMessage);
		if (httpResponseMessage.Content == null)
		{
			httpResponseMessage.Dispose();
			return CompletedTask;
		}
		_ = httpResponseMessage.Content.Headers.ContentLength;
		CopyHeaders(httpResponseMessage.Content.Headers, httpContextBase);
		return CreateErrorResponseAsyncCore(httpResponseMessage, response);
	}

	private static async Task CreateErrorResponseAsyncCore(HttpResponseMessage errorResponse, HttpResponseBase httpResponseBase)
	{
		int num = default(int);
		_ = num;
		_ = 0;
		try
		{
			_ = num;
			_ = 0;
			try
			{
				await errorResponse.Content.CopyToAsync(httpResponseBase.OutputStream).ConfigureAwait(continueOnCapturedContext: false);
			}
			catch
			{
				CreateEmptyErrorResponse(httpResponseBase);
			}
		}
		finally
		{
			errorResponse.Dispose();
		}
	}

	private static void CreateEmptyErrorResponse(HttpResponseBase httpResponseBase)
	{
		ClearContentAndHeaders(httpResponseBase);
		httpResponseBase.StatusCode = 500;
		httpResponseBase.SuppressContent = true;
	}

	private static void ClearContentAndHeaders(HttpResponseBase httpResponseBase)
	{
		httpResponseBase.Clear();
		httpResponseBase.ClearHeaders();
	}

	private static void CopyResponseStatusAndHeaders(HttpContextBase httpContextBase, HttpResponseMessage response)
	{
		HttpResponseBase response2 = httpContextBase.Response;
		response2.StatusCode = (int)response.StatusCode;
		response2.StatusDescription = response.ReasonPhrase;
		response2.TrySkipIisCustomErrors = true;
		CopyHeaders(response.Headers, httpContextBase);
	}

	private void ThrowIfNotFlighted()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new NullReferenceException("spContext");
		}
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveMiddleTier))
		{
			throw new NotImplementedException();
		}
	}

	private static void ThrowIfNotAuthorized()
	{
		SPContext current = SPContext.Current;
		if (current == null)
		{
			throw new NullReferenceException("spContext");
		}
		if (current.Web.CurrentUser == null)
		{
			ULS.SendTraceTag(7123482u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Access denied calling DelveApi");
			throw new UnauthorizedAccessException();
		}
	}
}
