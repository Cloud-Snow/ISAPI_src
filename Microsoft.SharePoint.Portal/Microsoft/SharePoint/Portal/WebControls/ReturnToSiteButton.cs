using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ReturnToSiteButton : SPLinkButton
{
	private void AddSTSReturnToSiteLink()
	{
		if (DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
		{
			Visible = false;
			return;
		}
		bool flag = false;
		HttpRequest request = Page.Request;
		if (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, "Source")))
		{
			base.NavigateUrl = SPRequestParameterUtility.GetValue<string>(request, "Source");
			string text = SPRequestParameterUtility.GetValue<string>(request, "Title");
			if (text == null)
			{
				text = string.Empty;
			}
			base.Text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.UserProfileViewer_ActionBar_STSLinks_ReturnToProfile_Text), new object[1] { text });
			flag = true;
		}
		if (!flag)
		{
			Visible = false;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		AddSTSReturnToSiteLink();
		base.OnPreRender(e);
	}
}
