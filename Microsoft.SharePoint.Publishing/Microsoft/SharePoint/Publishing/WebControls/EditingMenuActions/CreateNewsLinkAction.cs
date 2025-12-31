using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Create News Link console action, which creates a news link on the Web page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[MdsCompliant(IsCompliant = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CreateNewsLinkAction : ConsoleAction
{
	private const int NewsCategoryTemplateId = 32;

	private const int NewsHomeTemplateId = 33;

	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.AddListItems;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.CreatePage) + "?LayoutName=RedirectPageLayout&CancelSource=" + SPHttpUtility.UrlKeyValueEncode(CommonUtilities.CurrentUri.PathAndQuery);

	/// <summary>Initializes this specific console action. </summary>
	public CreateNewsLinkAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CreateNewsLinkAction"));
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration. </summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			return false;
		}
		if (contextWeb.WebTemplateId == 33 || contextWeb.WebTemplateId == 32)
		{
			return true;
		}
		return false;
	}
}
