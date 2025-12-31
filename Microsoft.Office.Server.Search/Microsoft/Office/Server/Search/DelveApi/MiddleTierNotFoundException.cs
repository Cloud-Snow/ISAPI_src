using System.Net;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class MiddleTierNotFoundException : Microsoft.Office.Server.Search.DelveApi.MiddleTierException
{
	public MiddleTierNotFoundException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode errorCode, string message)
		: base(errorCode, message, HttpStatusCode.NotFound)
	{
	}
}
