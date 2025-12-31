using System.Web.Http.Controllers;
using System.Web.Http.Filters;

namespace Microsoft.Office.Server.Search.DelveApi.REST;

public sealed class ValidateHeaderAttribute : ActionFilterAttribute
{
	public bool RequirePlatformHeader { get; set; }

	public ValidateHeaderAttribute()
	{
		RequirePlatformHeader = true;
	}

	public override void OnActionExecuting(HttpActionContext actionContext)
	{
		if (actionContext.ControllerContext.Controller is DelveApiController delveApiController)
		{
			delveApiController.ApiContext.ValidateHeader(actionContext.Request, RequirePlatformHeader);
		}
		base.OnActionExecuting(actionContext);
	}
}
