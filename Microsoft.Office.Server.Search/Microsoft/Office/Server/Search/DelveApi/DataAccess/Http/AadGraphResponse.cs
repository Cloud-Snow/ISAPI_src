using System.Globalization;
using System.Net;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Http;

internal sealed class AadGraphResponse<T>
{
	private readonly T content;

	private readonly HttpStatusCode statusCode;

	private readonly bool isSuccessStatusCode;

	public T Content => content;

	public HttpStatusCode StatusCode => statusCode;

	public AadGraphResponse(T content, HttpStatusCode statusCode, bool isSuccessStatusCode)
	{
		this.content = content;
		this.statusCode = statusCode;
		this.isSuccessStatusCode = isSuccessStatusCode;
	}

	public void ValidateResponseAndThrow(string graphQuery)
	{
		string message = string.Format(CultureInfo.InvariantCulture, "Failed to execute AAD query: {0}", new object[1] { graphQuery });
		if (!isSuccessStatusCode)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.AadQueryFailed, message, statusCode);
		}
	}
}
