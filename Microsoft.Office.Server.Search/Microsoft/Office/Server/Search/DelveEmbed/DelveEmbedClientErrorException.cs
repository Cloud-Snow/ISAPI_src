using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal sealed class DelveEmbedClientErrorException : Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException
{
	public DelveEmbedClientErrorException(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode errorCode, string message)
		: base(errorCode, message, HttpStatusCode.NotAcceptable)
	{
	}
}
