using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents the WikiIncomingLinksButton component.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WikiIncomingLinksButton : FormButton
{
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Visible && string.IsNullOrEmpty(base.NavigateUrl))
		{
			base.NavigateUrl = base.Web.GetServerRelativeUrlFromUrl(SPUtility.ContextLayoutsFolder + "/BackLinks.aspx") + "?List=" + base.ListIdForUrlKeyValue + "&ID=" + SPHttpUtility.UrlKeyValueEncode(Convert.ToString(base.ItemId, CultureInfo.InvariantCulture));
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.WikiIncomingLinksButton" /> class.</summary>
	public WikiIncomingLinksButton()
	{
	}
}
