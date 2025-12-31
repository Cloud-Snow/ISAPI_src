using System.Globalization;
using System.Net;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi;

internal class MiddleTierBadRequestException : Microsoft.Office.Server.Search.DelveApi.MiddleTierException
{
	public MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode errorCode, string message, params object[] args)
		: base(errorCode, string.Format(CultureInfo.InvariantCulture, message, args), HttpStatusCode.BadRequest)
	{
	}
}
