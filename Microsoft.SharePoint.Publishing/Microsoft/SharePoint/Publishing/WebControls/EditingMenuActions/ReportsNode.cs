using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>A <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object that supports SiteAction objects that allow displaying one or more reports without also closing the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object. Reports appear when the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object has the focus.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ReportsNode : ConsoleNode
{
	private const string Key = "CachedReports";

	/// <summary>Gets the SPBasePermissions required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.BrowseDirectories;

	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.SiteManager) + "?rptmode=1&Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery));

	/// <summary>Initializes a new <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ReportsNode" /> object with null as its parent.</summary>
	public ReportsNode()
	{
		if (SPContext.Current.Web.UIVersion >= 4)
		{
			base.DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsViewSiteContentReportsDisplayText"));
		}
		else
		{
			base.DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsViewReportsDisplayText"));
		}
		base.Description = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("SiteActionsViewReportsDescription"));
	}

	/// <summary>Initializes a new <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ReportsNode" /> object with the specified <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object as its parent.</summary>
	/// <param name="node">Parent <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object for this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ReportsNode" /> object.</param>
	public ReportsNode(ConsoleNode node)
		: base(node)
	{
	}
}
