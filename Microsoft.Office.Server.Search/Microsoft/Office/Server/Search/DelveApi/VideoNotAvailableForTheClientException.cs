using System.Net;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class VideoNotAvailableForTheClientException : Microsoft.Office.Server.Search.DelveApi.MiddleTierException
{
	public VideoNotAvailableForTheClientException()
		: base(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.VideoNotAvailableForTheClient, "Video is not available for the client", HttpStatusCode.NotFound)
	{
	}
}
