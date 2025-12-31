using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.WorkflowStatusAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WorkflowStatusAction : ConsoleAction
{
	[DataContract]
	internal class JsonWorkflowStatus
	{
		[DataMember]
		internal string workflowStatusFn;
	}

	private const string WorkflowStatusPostBackEventArgument = "workflowStatus";

	private int runningWorkflowCount;

	private CachedWorkflow singleWorkflow;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.EmptyMask;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string text = "";
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached != null)
			{
				ICachedList parentList = contextualListItemCached.ParentList;
				if (runningWorkflowCount == 1)
				{
					return GetWorkflowStatusUrl(singleWorkflow);
				}
				return SiteAdminUrls.GetUrl(SiteAdminPages.WorkflowStartAndStatus) + "?List=" + SPHttpUtility.UrlKeyValueEncode(parentList.UniqueId.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(contextualListItemCached.ListItemId.ToString(CultureInfo.InvariantCulture)) + "&ShowStart=0&Source=" + SPHttpUtility.UrlKeyValueEncode(CommonUtilities.CurrentUri.PathAndQuery);
			}
			return ConsoleUtilities.DeadLink;
		}
	}

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.EmptyMask;

	/// <summary>Initializes this specific console action. </summary>
	public WorkflowStatusAction()
	{
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached != null)
		{
			IList<CachedWorkflow> workflows = contextualListItemCached.Workflows;
			runningWorkflowCount = workflows.Count;
			if (runningWorkflowCount == 1)
			{
				singleWorkflow = workflows[0];
			}
		}
	}

	internal static string GetWorkflowStatusUrl(CachedWorkflow workflow)
	{
		return SiteAdminUrls.GetUrl(SiteAdminPages.WorkflowStatus) + "?List=" + SPHttpUtility.UrlKeyValueEncode(workflow.ListId.ToString()) + "&WorkflowInstanceID=" + SPHttpUtility.UrlKeyValueEncode(workflow.InstanceId.ToString());
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		RedirectToNavigateUrl(eventArgument, "workflowStatus");
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonWorkflowStatus jsonWorkflowStatus = new JsonWorkflowStatus();
		jsonWorkflowStatus.workflowStatusFn = Page.ClientScript.GetPostBackEventReference(this, "workflowStatus");
		jsonWorkflowStatus.OutputJson(Page, "workflowStatus");
	}
}
