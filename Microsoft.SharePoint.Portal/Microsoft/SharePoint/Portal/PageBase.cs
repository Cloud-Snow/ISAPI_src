using System;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Portal.Infrastructure;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class PageBase : Page
{
	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	public bool IsPostBackIgnoreCrossPost
	{
		get
		{
			bool flag = Page.IsPostBack;
			if (flag && string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(Page.Request, "__VIEWSTATE", SPRequestParameterSource.Form)))
			{
				flag = false;
			}
			return flag;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	public bool IsPageValidDoValidation
	{
		get
		{
			try
			{
				return base.IsValid;
			}
			catch
			{
				base.Validate();
				return base.IsValid;
			}
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	public PageBase()
	{
		base.Error += ErrorHandler;
	}

	private void ErrorHandler(object sender, EventArgs e)
	{
		Exception lastError = base.Server.GetLastError();
		ErrorUtils.ReportUnhandledPageLevelException(lastError, "Microsoft.SharePoint.Portal.PageBase::ErrorHandler()");
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	protected void StopProcessingRequestIfNotNeeded()
	{
		SPSCommon.StopProcessingRequestIfNotNeeded(Page);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		base.OnInit(e);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		string disableButtonsOnPostScript = StringUtils.GetDisableButtonsOnPostScript();
		SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "SiteAdminDisableButtonScript", disableButtonsOnPostScript);
		StopProcessingRequestIfNotNeeded();
		disableButtonsOnPostScript = "\r\n\t\t\tAttachEvent('submit', Sharepoint_CheckForExistingPost, document.forms[0]);\r\n\t\t\tvar PostInProgress = false;\r\n\t\t\tvar bDisable=true;\r\n\t\t\tfunction Sharepoint_CheckForExistingPost()\r\n\t\t\t{\r\n\t\t\t\tif(!bDisable)\t//Used for buttons that submit, but don't redraw page\r\n\t\t\t\t\treturn;\r\n\r\n\t\t\t\tif (PostInProgress) \r\n\t\t\t\t{\r\n\t\t\t\t\tevent.returnValue = false;\r\n\t\t\t\t\twindow.status = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.MultiPage_ErrorMessage_PostInProgress)) + "';\r\n\t\t\t\t}\r\n\t\t\t\telse \r\n\t\t\t\t{\r\n\t\t\t\t\tPostInProgress = true;\r\n\t\t\t\t}\r\n\t\t\t}\r\n\t\t\t";
		SPPageContentManager.RegisterClientScriptBlock(this, GetType(), "PageBaseCheckPostCheck", disableButtonsOnPostScript);
		base.OnLoad(e);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	protected override void CreateChildControls()
	{
		StopProcessingRequestIfNotNeeded();
		base.CreateChildControls();
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		base.OnPreRender(e);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="writer"></param>
	protected override void RenderChildren(HtmlTextWriter writer)
	{
		StopProcessingRequestIfNotNeeded();
		base.RenderChildren(writer);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="writer"></param>
	protected override void Render(HtmlTextWriter writer)
	{
		StopProcessingRequestIfNotNeeded();
		base.Render(writer);
	}
}
