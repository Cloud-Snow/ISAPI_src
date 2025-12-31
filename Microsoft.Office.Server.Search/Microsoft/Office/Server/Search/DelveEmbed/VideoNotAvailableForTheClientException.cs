using System.Net;

namespace Microsoft.Office.Server.Search.DelveEmbed;

internal sealed class VideoNotAvailableForTheClientException : Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedException
{
	public VideoNotAvailableForTheClientException()
		: base(Microsoft.Office.Server.Search.DelveEmbed.DelveEmbedErrorCode.VideoNotAvailableForTheClient, "Video is not available for the client", HttpStatusCode.NotFound)
	{
	}
}
