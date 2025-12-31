using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal sealed class DelveEmbedNotFoundException : Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException
{
	public DelveEmbedNotFoundException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode errorCode, string message)
		: base(errorCode, message, HttpStatusCode.NotFound)
	{
	}
}
