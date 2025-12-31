using System;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(CheckInItemActivityValidator))]
[ToolboxBitmap(typeof(CheckInItemActivity), "Resources.CheckInItemActivity.bmp")]
public class CheckInItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CheckInItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CheckInItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(SPItemKey), typeof(CheckInItemActivity));

	public static DependencyProperty CommentProperty = DependencyProperty.Register("Comment", typeof(string), typeof(CheckInItemActivity));

	[SRDescription("ContextDesc")]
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

	[SRDescription("CheckInListIdDesc")]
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

	[SRDescription("CheckInListItemDesc")]
	[ValidationOption(ValidationOption.Required)]
	public SPItemKey ListItem
	{
		get
		{
			return (SPItemKey)GetValue(ListItemProperty);
		}
		set
		{
			SetValue(ListItemProperty, value);
		}
	}

	[SRDescription("CheckInCommentDesc")]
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

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		IListItemService listItemService = (IListItemService)context.GetService(typeof(IListItemService));
		if (listItemService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		if (!__Context.Web.Lists[listGuid].HasExternalDataSource)
		{
			listItemService.CheckInListItem(Guid.Empty, listGuid, ListItem.Id, Comment);
			__Context.SetCheckOutType(__Context.Web.Lists[listGuid], ListItem, SPFile.SPCheckOutType.None);
			return ActivityExecutionStatus.Closed;
		}
		throw new NotSupportedException();
	}

	public CheckInItemActivity()
	{
	}
}
