using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.PreviewExistingPublishingPageAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PreviewExistingPublishingPageAction : ConsoleAction
{
	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ViewListItems;

	/// <summary>Gets or sets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string scriptLiteralToEncode = ConsoleUtilities.PreviewUrl(CommonUtilities.CurrentUri);
			return "javascript:window.top.open('" + SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode) + "', '_blank');";
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public PreviewExistingPublishingPageAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("PreviewExistingPageVersion"));
	}
}
