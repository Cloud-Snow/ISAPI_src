using System.Net;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class MiddleTierMeNotInIndexException : Microsoft.Office.Server.Search.DelveApi.MiddleTierException
{
	public MiddleTierMeNotInIndexException()
		: base(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UserNotInIndex, "Current user not found in the index.", HttpStatusCode.NotFound)
	{
	}
}
