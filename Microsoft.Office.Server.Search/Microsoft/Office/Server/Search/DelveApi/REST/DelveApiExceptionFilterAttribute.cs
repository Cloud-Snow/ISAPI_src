using System.Web.Http;
using System.Web.Http.Filters;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

internal class DelveApiExceptionFilterAttribute : ExceptionFilterAttribute
{
	public override void OnException(HttpActionExecutedContext context)
	{
		throw new HttpResponseException(context.Request.CreateExceptionResponseMessage(context.Exception));
	}
}
