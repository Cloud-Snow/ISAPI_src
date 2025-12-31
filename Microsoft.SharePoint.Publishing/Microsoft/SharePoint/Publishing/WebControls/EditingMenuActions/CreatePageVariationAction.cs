using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Creates a Variations page.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CreatePageVariationAction : ConsoleAction
{
	[DataContract]
	internal class JsonCreatePageVariation
	{
		[DataMember]
		internal string url;
	}

	private static string createVariationPageQueryString = "?VariationsPageBase={0}&RootFolder={1}&Source={2}";

	/// <summary>Gets the states required to enable this action.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.InEditModeFalse | AuthoringStates.IsPublishingSiteTrue | AuthoringStates.CheckedInVersionExistsTrue;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.AddListItems;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null || !ConsoleUtilities.IsDocLibListItem())
			{
				return ConsoleUtilities.DeadLink;
			}
			ObjectSerializer objectSerializer = null;
			try
			{
				objectSerializer = ObjectSerializer.GetObjectSerializer(contextualListItemCached);
			}
			catch (NullReferenceException)
			{
				return ConsoleUtilities.DeadLink;
			}
			string serverRelativeFolderUrlFromServerRelativePageUrl = PublishingPage.getServerRelativeFolderUrlFromServerRelativePageUrl(contextualListItemCached.FileServerRelativeUrl);
			string pathAndQuery = CommonUtilities.CurrentUri.PathAndQuery;
			string empty = string.Empty;
			empty = ((SPContext.Current.Site.CompatibilityLevel < 15) ? SiteAdminUrls.GetUrl(SiteAdminPages.CreatePage) : SiteAdminUrls.GetUrl(SiteAdminPages.CreateVariation));
			return empty + string.Format(CultureInfo.InvariantCulture, createVariationPageQueryString, new object[3]
			{
				SPHttpUtility.UrlKeyValueEncode(objectSerializer.Id),
				SPHttpUtility.UrlKeyValueEncode(serverRelativeFolderUrlFromServerRelativePageUrl),
				SPHttpUtility.UrlKeyValueEncode(pathAndQuery)
			});
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public CreatePageVariationAction()
	{
		DisplayText = string.Format(CultureInfo.CurrentUICulture, Resources.GetString("CreatePageVariation"));
	}

	/// <summary>Use to allow the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.CreatePageVariationAction" /> object to specify whether it should be enabled or disabled without being restricted to what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.CreatePageVariationAction" /> object should be enabled.The default return value for this method checks the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property against the current state of the page.</returns>
	/// <param name="currentState">The bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (!ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			return false;
		}
		if (!(ConsoleUtilities.ContextualListItemCached is ICachedPage cachedPage))
		{
			return false;
		}
		try
		{
			if (!cachedPage.IsMarkedAsInVariationSourceHierarchy)
			{
				return false;
			}
		}
		catch (ArgumentException)
		{
			return false;
		}
		catch (SPException)
		{
			return false;
		}
		AuthoringStates currentState2 = ConsoleNode.CurrentState(Page);
		return ConsoleNode.IsValidStateForNode(RequiredStates, currentState2);
	}

	/// <summary>Returns an array of tab IDs where console actions are displayed.</summary>
	/// <returns>A string array that contains the tab IDs where console actions are displayed.</returns>
	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	/// <summary>Overrides the  ConsoleAction.RegisterClientData() virtual method.</summary>
	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonCreatePageVariation jsonCreatePageVariation = new JsonCreatePageVariation();
		jsonCreatePageVariation.url = NavigateUrl;
		jsonCreatePageVariation.OutputJson(Page, "createPageVariation");
	}
}
