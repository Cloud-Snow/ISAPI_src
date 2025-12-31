using System;
using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal class DelveEmbedException : Exception
{
	public HttpStatusCode HttpStatusCode { get; private set; }

	public Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode ErrorCode { get; private set; }

	public DelveEmbedException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode errorCode, string message, HttpStatusCode httpStatusCode)
		: base(message)
	{
		HttpStatusCode = httpStatusCode;
		ErrorCode = errorCode;
	}
}
