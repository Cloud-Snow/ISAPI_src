using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides methods and properties required by the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.WorkflowTasksAction" /> console action.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class WorkflowTasksAction : ConsoleAction
{
	[DataContract]
	internal class JsonWorkflowTasks
	{
		[DataMember]
		internal string workflowTasksFn;
	}

	private const string WorkflowTasksPostBackEventArgument = "workflowTasks";

	private int taskCount;

	private ICachedWorkflowTask singleTask;

	private List<ICachedWorkflowTask> userTasks;

	/// <summary>Gets the URL to navigate to for this action.</summary>
	public override string NavigateUrl
	{
		get
		{
			string text = "";
			ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
			if (contextualListItemCached == null || taskCount == 0)
			{
				return ConsoleUtilities.DeadLink;
			}
			if (taskCount == 1)
			{
				return WorkflowUtilities.GetTaskNavigationUrl(singleTask);
			}
			return userTasks[0].ParentList.DefaultViewUrl;
		}
	}

	/// <summary>Gets the states required for this action to be enabled.</summary>
	public override AuthoringStates RequiredStates => AuthoringStates.UserWorkflowTaskExistsTrue;

	/// <summary>Gets the SPBasePermissions enumeration required to perform this action.</summary>
	public override SPBasePermissions UserRights => SPBasePermissions.ViewListItems;

	/// <summary>Initializes this specific console action. </summary>
	public WorkflowTasksAction()
	{
		DisplayText = Resources.GetString("ConsoleViewTasks");
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null)
		{
			return;
		}
		userTasks = WorkflowUtilities.GetCurrentUserWorkflowTasks(contextualListItemCached);
		taskCount = userTasks.Count;
		if (taskCount == 1)
		{
			singleTask = userTasks[0];
			DisplayText = Resources.GetString("ConsoleViewSingleTask");
			return;
		}
		ICachedWorkflowTask currentUserApprovalTask = WorkflowUtilities.GetCurrentUserApprovalTask(contextualListItemCached);
		if (taskCount == 2 && currentUserApprovalTask != null)
		{
			DisplayText = Resources.GetString("ConsoleViewSingleTask");
			{
				foreach (ICachedWorkflowTask userTask in userTasks)
				{
					if (userTask.UniqueId != currentUserApprovalTask.UniqueId)
					{
						singleTask = userTask;
						break;
					}
				}
				return;
			}
		}
		DisplayText = Resources.GetFormattedString("ConsoleViewManyTasks", taskCount.ToString(CultureInfo.InvariantCulture));
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void RaisePostBackEvent(string eventArgument)
	{
		RedirectToNavigateUrl(eventArgument, "workflowTasks");
	}

	public override string[] GetRibbonTabIdsWhereConsoleActionIsShown()
	{
		return new string[1] { "Ribbon.WikiPageTab" };
	}

	public override void RegisterClientData()
	{
		RegisterDefaultScript();
		JsonWorkflowTasks jsonWorkflowTasks = new JsonWorkflowTasks();
		jsonWorkflowTasks.workflowTasksFn = Page.ClientScript.GetPostBackEventReference(this, "workflowTasks");
		jsonWorkflowTasks.OutputJson(Page, "workflowTasks");
	}
}
