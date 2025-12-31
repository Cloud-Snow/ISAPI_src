using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Create Site Variation console action, which creates a variation PublishingWeb page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CreateSiteVariationAction : ConsoleAction
{
	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsPublishingSiteTrue;

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ManageWeb;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl => SiteAdminUrls.GetUrl(SiteAdminPages.NewVariationSite);

	/// <summary>Initializes this specific console action. </summary>
	public CreateSiteVariationAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CreateSiteVariation"));
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
		if (!PublishingWeb.IsPublishingWeb(contextualWeb))
		{
			return false;
		}
		PublishingWeb currentArea = PublishingWeb.GetPublishingWeb(contextualWeb);
		try
		{
			if (!currentArea.IsMarkedAsInVariationSourceHierarchy)
			{
				return false;
			}
		}
		catch (SPException)
		{
			return false;
		}
		bool multipleLabelsExisting = false;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(currentArea.Url, elevatedSite: true);
			multipleLabelsExisting = variationSettings.Labels.Count >= 2;
		});
		if (!multipleLabelsExisting)
		{
			return false;
		}
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}
}
