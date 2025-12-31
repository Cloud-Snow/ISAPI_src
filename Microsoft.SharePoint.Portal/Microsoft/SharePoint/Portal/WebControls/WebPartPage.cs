using System;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[Obsolete("This class is obsolete.")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class WebPartPage : Microsoft.SharePoint.WebPartPages.WebPartPage
{
	public WebPartPage()
	{
		base.Error += ErrorHandler;
	}

	private void ErrorHandler(object sender, EventArgs e)
	{
		Exception lastError = base.Server.GetLastError();
		ErrorUtils.ReportUnhandledPageLevelException(lastError, "Microsoft.SharePoint.Portal.PageBase::ErrorHandler()");
	}

	protected void StopProcessingRequestIfNotNeeded()
	{
		SPSCommon.StopProcessingRequestIfNotNeeded(Page);
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		SiteInfo.RedirectToErrorPageIfProductHasExpired();
		base.OnInit(e);
	}

	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		base.OnLoad(e);
	}

	protected override void CreateChildControls()
	{
		StopProcessingRequestIfNotNeeded();
		base.CreateChildControls();
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		PortalLog.EnterFunctionTag(926036594u, ULSCat.msoulscat_webpartpage_cs, "WebPartPage:OnPreRender");
		StopProcessingRequestIfNotNeeded();
		base.OnPreRender(e);
		PortalLog.LeaveFunctionTag(926036595u, ULSCat.msoulscat_webpartpage_cs, "WebPartPage:OnPreRender");
	}

	/// <param name="writer"></param>
	protected override void RenderChildren(HtmlTextWriter writer)
	{
		StopProcessingRequestIfNotNeeded();
		base.RenderChildren(writer);
	}

	/// <param name="writer"></param>
	protected override void Render(HtmlTextWriter writer)
	{
		PortalLog.EnterFunctionTag(926036596u, ULSCat.msoulscat_webpartpage_cs, "WebPartPage:Render");
		StopProcessingRequestIfNotNeeded();
		base.Render(writer);
		PortalLog.EnterFunctionTag(926036597u, ULSCat.msoulscat_webpartpage_cs, "WebPartPage:Render");
	}
}
