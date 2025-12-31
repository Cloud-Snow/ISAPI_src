namespace Microsoft.Office.Server.Search.DelveApi.REST;

internal sealed class DelveApiErrorContext
{
	private const Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode DefaultAuthError = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SharePointUnauthorizedError;

	private const Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode DefaultForbiddenError = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SharePointForbiddenError;

	private const Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode DefaultInternalServerError = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError;

	public Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode AuthError { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode ForbiddenError { get; set; }

	public Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode InternalServerErrorCode { get; set; }

	public string MethodName { get; set; }

	public DelveApiErrorContext(string methodName, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode authError = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SharePointUnauthorizedError, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode forbiddenError = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SharePointForbiddenError, Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode internalServerErrorCode = Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InternalApiError)
	{
		AuthError = authError;
		ForbiddenError = forbiddenError;
		InternalServerErrorCode = internalServerErrorCode;
		MethodName = methodName;
	}
}
