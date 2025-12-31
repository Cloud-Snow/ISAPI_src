using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Represents a Workflow Start console action, which provides access to workflow start options.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WorkflowStartAction : ConsoleAction
{
	[DataContract]
	internal class JsonStartWorkflow
	{
		[DataMember]
		internal string startWorkflowFn;
	}

	private const string StartWorkflowPostBackEventArgument = "startWorkflow";

	/// <summary>Gets the built-in permissions from the <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> enumeration that are required to perform this console action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the states required for this console action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.IsCheckedOutToOtherUserFalse;

	/// <summary>Gets the URL to navigate to for this console action.</summary>
	public override string NavigateUrl
	{
		get
		{
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null)
			{
				return ConsoleUtilities.DeadLink;
			}
			ICachedList parentList = contextualListItemCached.ParentList;
			return SiteAdminUrls.GetUrl(SiteAdminPages.WorkflowStartAndStatus) + "?List=" + SPHttpUtility.UrlKeyValueEncode(parentList.UniqueId.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.ListItemId.ToString(CultureInfo.InvariantCulture)) + "&ShowStatus=0&Source=" + SPHttpUtility.UrlKeyValueEncode(CommonUtilities.CurrentUri.PathAndQuery);
		}
	}

	/// <summary>Initializes this specific console action. </summary>
	public WorkflowStartAction()
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		RedirectToNavigateUrl(eventArgument, "startWorkflow");
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonStartWorkflow jsonStartWorkflow = new JsonStartWorkflow();
		jsonStartWorkflow.startWorkflowFn = Page.ClientScript.GetPostBackEventReference(this, "startWorkflow");
		jsonStartWorkflow.OutputJson(Page, "startWorkflow");
	}
}
