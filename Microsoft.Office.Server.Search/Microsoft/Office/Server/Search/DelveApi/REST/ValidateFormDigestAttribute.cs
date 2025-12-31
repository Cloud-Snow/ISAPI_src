using System;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Http.Controllers;
using System.Web.Http.Filters;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

public sealed class ValidateFormDigestAttribute : FilterAttribute, IAuthorizationFilter, IFilter
{
	public Task<HttpResponseMessage> ExecuteAuthorizationFilterAsync(HttpActionContext actionContext, CancellationToken cancellationToken, Func<Task<HttpResponseMessage>> continuation)
	{
		bool flag = false;
		try
		{
			flag = SPUtility.ValidateFormDigest();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(8422939u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Form digest validation failed: {0}", ex.Message);
			flag = false;
		}
		if (!flag)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.FormDigestMissingOrInvalid, "The security validation for this request is invalid.");
		}
		return continuation();
	}
}
