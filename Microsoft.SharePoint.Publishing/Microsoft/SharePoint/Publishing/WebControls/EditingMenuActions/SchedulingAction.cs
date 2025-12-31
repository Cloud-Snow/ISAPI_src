using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SchedulingAction : ConsoleAction
{
	[DataContract]
	internal class JsonScheduling
	{
		[DataMember]
		internal string url;
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" />
	/// .</returns>
	public override AuthoringStates RequiredStates => AuthoringStates.IsPublishingPageTrue | AuthoringStates.IsCheckedOutToOtherUserFalse | AuthoringStates.InSharedView | AuthoringStates.SaveConflictExistsFalse;

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPBasePermissions" />
	/// .</returns>
	public override SPBasePermissions UserRights => SPBasePermissions.EditListItems;

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.SchedulingAction" /> object.</summary>
	public SchedulingAction()
	{
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		JsonScheduling schedulingInfo = GetSchedulingInfo();
		schedulingInfo.OutputJson(Page, "scheduling");
		RegisterDefaultScript();
	}

	internal static JsonScheduling GetSchedulingInfo()
	{
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualList == null || !ScheduledItem.GetIsSchedulingEnabledOnList(contextualList))
		{
			return null;
		}
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null)
		{
			return null;
		}
		JsonScheduling jsonScheduling = new JsonScheduling();
		jsonScheduling.url = SiteAdminUrls.GetUrl(SiteAdminPages.PageSettings) + "?Region=Scheduling&Page=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.ListItemId.ToString(CultureInfo.InvariantCulture));
		return jsonScheduling;
	}
}
