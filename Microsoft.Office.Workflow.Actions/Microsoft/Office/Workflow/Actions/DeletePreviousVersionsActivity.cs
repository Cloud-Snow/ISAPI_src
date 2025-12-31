using System;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

public class DeletePreviousVersionsActivity : Activity
{
	public static readonly DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(DeletePreviousVersionsActivity));

	public static readonly DependencyProperty __ListIdProperty = DependencyProperty.Register("__ListId", typeof(string), typeof(DeletePreviousVersionsActivity));

	public static readonly DependencyProperty __ListItemProperty = DependencyProperty.Register("__ListItem", typeof(SPItemKey), typeof(DeletePreviousVersionsActivity));

	[ValidationOption(ValidationOption.Required)]
	public WorkflowContext __Context
	{
		get
		{
			return (WorkflowContext)GetValue(__ContextProperty);
		}
		set
		{
			SetValue(__ContextProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string __ListId
	{
		get
		{
			return (string)GetValue(__ListIdProperty);
		}
		set
		{
			SetValue(__ListIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public SPItemKey __ListItem
	{
		get
		{
			return (SPItemKey)GetValue(__ListItemProperty);
		}
		set
		{
			SetValue(__ListItemProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		SPWeb sPWeb = ((__Context != null) ? __Context.Web : null);
		SPListItem sPListItem = null;
		if (sPWeb != null)
		{
			SPList list = sPWeb.Lists[new Guid(__ListId)];
			sPListItem = __Context.GetListItem(list, __ListItem);
		}
		if (sPListItem != null)
		{
			Records.DeleteAllPreviousVersionsOfListItem(sPListItem, deleteMajorVersions: true);
		}
		return ActivityExecutionStatus.Closed;
	}
}
