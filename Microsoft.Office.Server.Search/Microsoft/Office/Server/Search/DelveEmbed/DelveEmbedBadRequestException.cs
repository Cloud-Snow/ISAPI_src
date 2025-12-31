using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal class DelveEmbedBadRequestException : Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException
{
	public DelveEmbedBadRequestException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode errorCode, string message)
		: base(errorCode, message, HttpStatusCode.BadRequest)
	{
	}
}
