using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Checks in the specified document into its document library.</summary>
[ActivityToolboxDisplay("VSTTSharePointItem", false)]
[ActivityValidator(typeof(CheckInItemActivityValidator))]
[ToolboxBitmap(typeof(CheckInItemActivity), "Resources.CheckInItemActivity.bmp")]
[ToolboxItem(false)]
public class CheckInItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CheckInItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CheckInItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(int), typeof(CheckInItemActivity));

	public static DependencyProperty CommentProperty = DependencyProperty.Register("Comment", typeof(string), typeof(CheckInItemActivity));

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

	[ValidationOption(ValidationOption.Required)]
	public string Comment
	{
		get
		{
			return (string)GetValue(CommentProperty);
		}
		set
		{
			SetValue(CommentProperty, value);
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
		listItemService.CheckInListItem(Guid.Empty, listGuid, listItem, Comment);
		__Context.SetCheckOutType(__Context.Web.Lists[listGuid], new SPItemKey(ListItem), SPFile.SPCheckOutType.None);
		return ActivityExecutionStatus.Closed;
	}

	public CheckInItemActivity()
	{
	}
}
