using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.ServiceModel.Web;
using System.Web;
using Microsoft.Data.Edm;
using Microsoft.Data.OData;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Client.Rest;

internal class RestService : IRESTfulService
{
	public Stream ProcessQuery(ClientServiceHost serviceHost, Stream inputStream, IList<IDisposable> pendingDisposableContainer)
	{
		if (serviceHost == null)
		{
			throw new ArgumentNullException("serviceHost");
		}
		serviceHost.SendTraceTag(2185097u, TraceLevel.Verbose, "Processing RESTful queries");
		if (Utility.ShouldForceAuthentication(HttpContext.Current))
		{
			serviceHost.SendTraceTag(2185098u, TraceLevel.Warning, "The user is not authenticated, send access denied. NullUser={0}, NullIdentity={1}, IsAuthenticated={2}", HttpContext.Current.User == null, HttpContext.Current.User != null && HttpContext.Current.User.Identity == null, HttpContext.Current.User != null && HttpContext.Current.User.Identity != null && HttpContext.Current.User.Identity.IsAuthenticated);
			serviceHost.SendAccessDeniedHeader();
			return new MemoryStream();
		}
		WebOperationContext.Current.OutgoingResponse.ContentType = "application/atom+xml; charset=utf-8";
		Utility.SetBrowserCacheHeaders(HttpContext.Current);
		if (inputStream == null)
		{
			inputStream = new MemoryStream();
		}
		string text = WebOperationContext.Current.IncomingRequest.Method;
		if (text != null)
		{
			text = text.ToUpperInvariant();
		}
		long? num = 0L;
		switch (text)
		{
		case "POST":
		case "PUT":
		case "MERGE":
		case "PATCH":
			num = Utility.GetWebOperationContextIncomingRequestContentLength(serviceHost);
			break;
		}
		string etagIfMatch = null;
		if (WebOperationContext.Current.IncomingRequest.IfMatch != null)
		{
			etagIfMatch = WebOperationContext.Current.IncomingRequest.IfMatch.FirstOrDefault();
		}
		string etagIfNoneMatch = null;
		if (WebOperationContext.Current.IncomingRequest.IfNoneMatch != null)
		{
			etagIfNoneMatch = WebOperationContext.Current.IncomingRequest.IfNoneMatch.FirstOrDefault();
		}
		inputStream = new RestInputStream(inputStream, hasStreamOwnership: false, num);
		Utility.SetIsClientQuery(HttpContext.Current);
		Stream result = null;
		try
		{
			string path = Utility.GetWebOperationContextIncomingRequestQueryPath();
			serviceHost.InitRESTfulRequestPath(path);
			if (!serviceHost.OnBeginRequest())
			{
				return new MemoryStream();
			}
			try
			{
				InitUrlPathPartitionAndAdjustPath(serviceHost, ref path);
				int num2 = path.IndexOf('/');
				string urlSegment;
				string path2;
				if (num2 >= 0)
				{
					urlSegment = path.Substring(0, num2);
					path2 = ((num2 == path.Length) ? string.Empty : path.Substring(num2 + 1));
				}
				else
				{
					urlSegment = path;
					path2 = string.Empty;
				}
				if (num.HasValue && num > serviceHost.ClientRequestServiceSettings.MaxReceivedMessageSizeOrDefault)
				{
					throw new InvalidClientQueryException(Resources.GetString("RequestMessageSizeTooBig", serviceHost.ClientRequestServiceSettings.MaxReceivedMessageSizeOrDefault));
				}
				IRESTfulRequestHandler iRESTfulRequestHandler = ProxyMap.TryGetRequestHandler(urlSegment, serviceHost);
				if (iRESTfulRequestHandler != null)
				{
					using IClientServiceMonitoredScope clientServiceMonitoredScope = serviceHost.CreateMonitoredScope(iRESTfulRequestHandler.GetType(), "ProcessRequest");
					try
					{
						result = iRESTfulRequestHandler.ProcessRequest(path2, inputStream);
					}
					catch (Exception exception)
					{
						clientServiceMonitoredScope.LogException(exception);
						throw;
					}
				}
				else
				{
					if (text == "POST")
					{
						string text2 = WebOperationContext.Current.IncomingRequest.Headers["X-HTTP-Method"];
						switch (text2)
						{
						case "PUT":
						case "DELETE":
						case "MERGE":
						case "PATCH":
							text = text2;
							break;
						}
					}
					Dictionary<string, string> dictionary = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
					string[] allKeys = WebOperationContext.Current.IncomingRequest.Headers.AllKeys;
					foreach (string text3 in allKeys)
					{
						dictionary[text3] = WebOperationContext.Current.IncomingRequest.Headers[text3];
					}
					serviceHost.SendTraceTag(4535068u, TraceLevel.Warning, "Accept Header: {0}", WebOperationContext.Current.IncomingRequest.Headers[HttpRequestHeader.Accept]);
					serviceHost.SendTraceTag(4535069u, TraceLevel.Warning, "Content-Type Header: {0}", WebOperationContext.Current.IncomingRequest.Headers[HttpRequestHeader.ContentType]);
					NameValueCollection queryParameters = WebOperationContext.Current.IncomingRequest.UriTemplateMatch.QueryParameters;
					using RestRequestProcessorBase restRequestProcessorBase = CreateRestRequestProcessor(serviceHost, text, path, queryParameters, dictionary, etagIfMatch, etagIfNoneMatch, inputStream, pendingDisposableContainer);
					using (RESTfulOperationContext.InitCurrent(restRequestProcessorBase))
					{
						try
						{
							using RestRequestResult result2 = restRequestProcessorBase.ProcessRequest();
							result = HandleRestRequestResult(serviceHost, result2);
						}
						catch (Exception ex)
						{
							if (Utility.FIsFatalException(ex))
							{
								throw;
							}
							RestRequestResult result3 = HandleRestException(serviceHost, ex);
							result = HandleRestRequestResult(serviceHost, result3);
						}
					}
				}
			}
			finally
			{
				serviceHost.OnEndRequest();
			}
		}
		catch (Exception ex2)
		{
			if (Utility.FIsFatalException(ex2))
			{
				serviceHost.SendTraceTag(1406337u, TraceLevel.Error, ex2.ToString());
				throw;
			}
			RestRequestResult result4 = HandleRestException(serviceHost, ex2);
			result = HandleRestRequestResult(serviceHost, result4);
		}
		finally
		{
			inputStream?.Close();
		}
		return result;
	}

	private static RestRequestProcessorBase CreateRestRequestProcessor(ClientServiceHost serviceHost, string httpMethod, string path, NameValueCollection queryStrings, Dictionary<string, string> headers, string etagIfMatch, string etagIfNoneMatch, Stream inputStream, IList<IDisposable> pendingDisposableContainer)
	{
		if (httpMethod == "POST" && string.Equals(path, "$batch", StringComparison.OrdinalIgnoreCase))
		{
			serviceHost.SendTraceTag(5890591u, TraceLevel.Warning, "Batch request");
			return new RestBatchRequestProcessor(inputStream, serviceHost, headers, httpMethod, pendingDisposableContainer);
		}
		return new RestRequestProcessor(inputStream, serviceHost, null, httpMethod, WebOperationContext.Current.IncomingRequest.Headers[HttpRequestHeader.Accept], path, queryStrings, etagIfMatch, etagIfNoneMatch, headers, pendingDisposableContainer);
	}

	private Stream HandleRestRequestResult(ClientServiceHost serviceHost, RestRequestResult result)
	{
		WebOperationContext.Current.OutgoingResponse.ContentType = result.ContentType;
		if (RESTfulOperationContext.Current != null && RESTfulOperationContext.Current.StatusCode.HasValue)
		{
			WebOperationContext.Current.OutgoingResponse.StatusCode = RESTfulOperationContext.Current.StatusCode.Value;
		}
		else if (result.StatusCode.HasValue)
		{
			WebOperationContext.Current.OutgoingResponse.StatusCode = result.StatusCode.Value;
		}
		switch (WebOperationContext.Current.OutgoingResponse.StatusCode)
		{
		case HttpStatusCode.NoContent:
			result.SuppressEntityBody = true;
			break;
		case HttpStatusCode.NotModified:
			result.SuppressEntityBody = true;
			break;
		case HttpStatusCode.Unauthorized:
			serviceHost.SendAccessDeniedHeader();
			break;
		}
		if (result.SuppressEntityBody.HasValue)
		{
			WebOperationContext.Current.OutgoingResponse.SuppressEntityBody = result.SuppressEntityBody.Value;
		}
		if (!string.IsNullOrEmpty(result.ETag))
		{
			WebOperationContext.Current.OutgoingResponse.ETag = result.ETag;
		}
		if (RESTfulOperationContext.Current != null && RESTfulOperationContext.Current.Location != null)
		{
			WebOperationContext.Current.OutgoingResponse.Headers["LOCATION"] = RESTfulOperationContext.Current.Location.AbsoluteUri;
		}
		else if (result.Location != null)
		{
			WebOperationContext.Current.OutgoingResponse.Headers["LOCATION"] = result.Location.AbsoluteUri;
		}
		WebOperationContext.Current.OutgoingResponse.Headers["DATASERVICEVERSION"] = "3.0";
		Stream result2 = ((result.StreamBuilder == null) ? result.DetachRawStream() : result.DetachStreamBuilder().CreateReadonlyStream());
		AddDownloadOptionsIfNecessary(WebOperationContext.Current.OutgoingResponse.ContentType, result.ContentDispositionFileNameQuotedString);
		return result2;
	}

	internal static RestRequestResult HandleRestException(ClientServiceHost serviceHost, Exception ex)
	{
		serviceHost.SendTraceTag(5890592u, TraceLevel.Warning, "RestException={0}", ex);
		ErrorInformation errorInformation = ClientMethodsProcessor.GetErrorInformation(ex, serviceHost);
		Uri serviceBaseUriWithPathPartition = serviceHost.ServiceBaseUriWithPathPartition;
		ChunkStreamBuilder chunkStreamBuilder = new ChunkStreamBuilder();
		Stream stream = new OutputChunkStream(chunkStreamBuilder);
		ODataMessageWriter oDataMessageWriter;
		RestResponseMessage responseMessage;
		try
		{
			oDataMessageWriter = CreateODataMessageWriter(stream, WebOperationContext.Current.IncomingRequest.Headers[HttpRequestHeader.Accept], serviceBaseUriWithPathPartition, null, ODataPayloadKind.Error, serviceHost, null, out responseMessage);
		}
		catch (Exception e)
		{
			if (Utility.FIsFatalException(e))
			{
				throw;
			}
			oDataMessageWriter = CreateODataMessageWriter(stream, "application/xml", serviceBaseUriWithPathPartition, null, ODataPayloadKind.Error, serviceHost, null, out responseMessage);
		}
		string message = errorInformation.Message;
		ODataError oDataError = new ODataError();
		oDataError.Message = message;
		oDataError.MessageLanguage = CultureInfo.CurrentUICulture.Name;
		oDataError.InnerError = new ODataInnerError(ex);
		if (!string.IsNullOrEmpty(errorInformation.RESTfulErrorCode))
		{
			oDataError.ErrorCode = errorInformation.RESTfulErrorCode;
		}
		else
		{
			oDataError.ErrorCode = errorInformation.ErrorCode.ToString(CultureInfo.InvariantCulture) + ", " + errorInformation.ErrorTypeName;
		}
		oDataMessageWriter.WriteError(oDataError, serviceHost.ClientCallableSettings.EnableStackTrace);
		stream.Close();
		RestRequestResult restRequestResult = new RestRequestResult(responseMessage.GetContentType(), chunkStreamBuilder);
		restRequestResult.StatusCode = errorInformation.HttpStatusCode.Value;
		return restRequestResult;
	}

	internal static ODataMessageWriter CreateODataMessageWriter(Stream stream, string acceptHeaderValue, Uri serviceBaseUri, ODataPayloadKind payloadKind, ClientServiceHost serviceHost, RESTfulQuery query, out RestResponseMessage responseMessage)
	{
		return CreateODataMessageWriter(stream, acceptHeaderValue, serviceBaseUri, null, payloadKind, serviceHost, query, out responseMessage);
	}

	internal static ODataMessageWriter CreateODataMessageWriter(Stream stream, string orginalAcceptHeaderValue, Uri serviceBaseUri, IEdmModel edmModel, ODataPayloadKind payloadKind, ClientServiceHost serviceHost, RESTfulQuery query, out RestResponseMessage responseMessage)
	{
		string text = AdjustAccpetHeader(orginalAcceptHeaderValue, payloadKind, serviceHost);
		responseMessage = new RestResponseMessage(stream);
		responseMessage.PreferenceAppliedHeader().AnnotationFilter = "*";
		ODataMessageWriterSettings oDataMessageWriterSettings = new ODataMessageWriterSettings();
		oDataMessageWriterSettings.Indent = false;
		oDataMessageWriterSettings.CheckCharacters = false;
		oDataMessageWriterSettings.BaseUri = serviceBaseUri;
		oDataMessageWriterSettings.Version = ODataVersion.V3;
		ODataMessageWriterSettings oDataMessageWriterSettings2 = oDataMessageWriterSettings;
		oDataMessageWriterSettings2.SetContentType(text, null);
		string selectClause = null;
		if (query != null && query.Select != null && !string.IsNullOrEmpty(query.Select.SelectQuery))
		{
			selectClause = query.Select.SelectQuery;
		}
		oDataMessageWriterSettings2.SetMetadataDocumentUri(new Uri(string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2] { serviceBaseUri, "$metadata" })), selectClause);
		oDataMessageWriterSettings2.AutoComputePayloadMetadataInJson = true;
		ODataMessageWriter oDataMessageWriter = new ODataMessageWriter(responseMessage, oDataMessageWriterSettings2, edmModel);
		try
		{
			ODataUtils.SetHeadersForPayload(oDataMessageWriter, payloadKind);
			return oDataMessageWriter;
		}
		catch (ODataContentTypeException ex)
		{
			serviceHost.SendTraceTag(5805406u, TraceLevel.Error, "Invalid Accept: {0}. Exception: {1}", text, ex.ToString());
			ClientServiceException ex2 = new ClientServiceException(Resources.GetString("InvalidHttpHeader", "ACCEPT"));
			ex2.ErrorInformation = new ErrorInformation
			{
				HttpStatusCode = HttpStatusCode.NotAcceptable
			};
			throw ex2;
		}
	}

	private static string AdjustAccpetHeader(string originalAcceptHeader, ODataPayloadKind payloadKind, ClientServiceHost serviceHost)
	{
		try
		{
			ValidateAcceptHeader(originalAcceptHeader, payloadKind);
			return originalAcceptHeader;
		}
		catch (Exception ex)
		{
			serviceHost.SendTraceTag(5841300u, TraceLevel.Warning, "The accept header {0} is invalid.", originalAcceptHeader, ex.ToString());
			try
			{
				string text = originalAcceptHeader.Replace(" ", string.Empty);
				ValidateAcceptHeader(text, payloadKind);
				return text;
			}
			catch (Exception ex2)
			{
				serviceHost.SendTraceTag(5841301u, TraceLevel.Warning, "The accept header {0} is invalid after trimming space.", originalAcceptHeader, ex2.ToString());
				return "*/*";
			}
		}
	}

	private static void ValidateAcceptHeader(string accept, ODataPayloadKind payloadKind)
	{
		MemoryStream stream = new MemoryStream();
		RestResponseMessage restResponseMessage = new RestResponseMessage(stream);
		ODataMessageWriterSettings oDataMessageWriterSettings = new ODataMessageWriterSettings();
		oDataMessageWriterSettings.SetContentType(accept, null);
		using ODataMessageWriter messageWriter = new ODataMessageWriter(restResponseMessage, oDataMessageWriterSettings);
		ODataUtils.SetHeadersForPayload(messageWriter, payloadKind);
		restResponseMessage.GetHeader("Content-Type");
	}

	private void AddDownloadOptionsIfNecessary(string contentType, string contentDispositonFileNameQuotedString)
	{
		if (contentType.IndexOf("xml", StringComparison.OrdinalIgnoreCase) < 0 && contentType.IndexOf("json", StringComparison.OrdinalIgnoreCase) < 0 && contentType.IndexOf("jpeg", StringComparison.OrdinalIgnoreCase) < 0 && contentType.IndexOf("png", StringComparison.OrdinalIgnoreCase) < 0)
		{
			WebOperationContext.Current.OutgoingResponse.Headers["X-Download-Options"] = "noopen";
			string text = "attachment";
			if (!string.IsNullOrWhiteSpace(contentDispositonFileNameQuotedString))
			{
				text = text + "; filename=" + contentDispositonFileNameQuotedString;
			}
			WebOperationContext.Current.OutgoingResponse.Headers["Content-Disposition"] = text;
		}
	}

	private void InitUrlPathPartitionAndAdjustPath(ClientServiceHost serviceHost, ref string path)
	{
		ProxyMap.GetUrlPathPartitionAndAdjustedPath(serviceHost, path, out var partition, out var newPath);
		serviceHost.SendTraceTag(6604116u, TraceLevel.Info, "Set partition='{0}' and adjust path from '{1}' to '{2}'", partition, path, newPath);
		serviceHost.RESTfulRequestPathPartition = partition;
		path = newPath;
	}
}
