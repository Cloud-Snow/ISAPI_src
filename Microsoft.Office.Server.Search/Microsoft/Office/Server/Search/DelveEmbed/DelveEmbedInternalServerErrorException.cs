using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal sealed class DelveEmbedInternalServerErrorException : Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException
{
	public DelveEmbedInternalServerErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode errorCode, string message)
		: base(errorCode, message, HttpStatusCode.InternalServerError)
	{
	}
}
