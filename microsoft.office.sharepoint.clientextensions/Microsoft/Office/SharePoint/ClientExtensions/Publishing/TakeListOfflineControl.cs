using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.SharePoint.ClientExtensions.Publishing;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TakeListOfflineControl : WebControl
{
	internal const string PackageGenerationPagePath = "/_layouts/PackageGeneration.aspx";

	protected override void CreateChildControls()
	{
		if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.List != null)
		{
			SPList list = SPContext.Current.List;
			SPWeb web = SPContext.Current.Web;
			if (list.HasExternalDataSource && !list.ExcludeFromOfflineClient)
			{
				MenuItemTemplate menuItemTemplate = new MenuItemTemplate();
				menuItemTemplate.Text = Resources.ResourceManager.GetString("TakeListOfflineText");
				menuItemTemplate.ID = "TakeListOffline";
				menuItemTemplate.ClientOnClickNavigateUrl = string.Format(CultureInfo.InvariantCulture, "{0}{1}?ListId={2}", new object[3] { web.Url, "/_layouts/PackageGeneration.aspx", list.ID });
				menuItemTemplate.Description = Resources.ResourceManager.GetString("TakeListOfflineDescription");
				menuItemTemplate.ImageUrl = "/_layouts/images/ToOutlookHH.png";
				menuItemTemplate.Sequence = 175;
				Controls.Add(menuItemTemplate);
			}
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	public TakeListOfflineControl()
	{
	}
}
