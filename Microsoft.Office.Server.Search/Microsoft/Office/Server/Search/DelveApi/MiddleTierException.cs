using System;
using System.Net;
using System.Net.Http;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal class MiddleTierException : Exception
{
	public HttpStatusCode HttpStatusCode { get; private set; }

	public Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode ErrorCode { get; private set; }

	public Uri InnerRequestUri { get; set; }

	public HttpMethod InnerRequestMethod { get; set; }

	public HttpStatusCode? InnerRequestStatusCode { get; set; }

	public MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode errorCode, string message, HttpStatusCode httpStatusCode)
		: base(message)
	{
		HttpStatusCode = httpStatusCode;
		ErrorCode = errorCode;
	}
}
