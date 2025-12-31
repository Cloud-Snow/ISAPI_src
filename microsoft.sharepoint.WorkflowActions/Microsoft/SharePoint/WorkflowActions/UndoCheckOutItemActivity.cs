using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Undoes the check-out of a document from its document library.</summary>
[ActivityValidator(typeof(UndoCheckOutItemActivityValidator))]
[ToolboxItem(false)]
public class UndoCheckOutItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(UndoCheckOutItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(UndoCheckOutItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(int), typeof(UndoCheckOutItemActivity));

	[ValidationOption(ValidationOption.Optional)]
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
	public string ListId
	{
		get
		{
			return (string)GetValue(ListIdProperty);
		}
		set
		{
			SetValue(ListIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public int ListItem
	{
		get
		{
			return (int)GetValue(ListItemProperty);
		}
		set
		{
			SetValue(ListItemProperty, value);
		}
	}

	/// <param name="context"></param>
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		IListItemService listItemService = (IListItemService)context.GetService(typeof(IListItemService));
		if (listItemService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		int listItem = ListItem;
		listItemService.UndoCheckOutListItem(Guid.Empty, listGuid, listItem);
		__Context.SetCheckOutType(__Context.Web.Lists[listGuid], new SPItemKey(ListItem), SPFile.SPCheckOutType.None);
		return ActivityExecutionStatus.Closed;
	}

	public UndoCheckOutItemActivity()
	{
	}
}
