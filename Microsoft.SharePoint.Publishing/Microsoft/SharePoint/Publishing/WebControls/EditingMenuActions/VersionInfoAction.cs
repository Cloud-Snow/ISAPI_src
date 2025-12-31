using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.VersionInfoAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class VersionInfoAction : ConsoleAction
{
	/// <summary>Gets the SPBasePermissions object required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string result = "javascript:";
			if (ConsoleUtilities.ContextualFile != null)
			{
				string text = SiteAdminUrls.GetUrl(SiteAdminPages.PageVersionInfo) + "?FileName=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.ContextualFile.ServerRelativeUrl);
				result = "javascript:window.commonShowModalDialog('" + text + "', 'dialogHeight: 380px; status: no; scroll: no; help: no', null, null)";
			}
			return result;
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public VersionInfoAction()
	{
	}
}
