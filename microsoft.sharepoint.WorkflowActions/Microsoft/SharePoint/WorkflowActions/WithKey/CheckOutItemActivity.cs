using System;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(CheckOutItemActivityValidator))]
[ToolboxBitmap(typeof(CheckOutItemActivity), "Resources.CheckOutItemActivity.bmp")]
public class CheckOutItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CheckOutItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CheckOutItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(SPItemKey), typeof(CheckOutItemActivity));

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

	[SRDescription("CheckOutListIdDesc")]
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

	[SRDescription("CheckOutListItemDesc")]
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
			listItemService.CheckOutListItem(Guid.Empty, listGuid, ListItem.Id);
			__Context.SetCheckOutType(__Context.Web.Lists[listGuid], ListItem, SPFile.SPCheckOutType.Online);
			return ActivityExecutionStatus.Closed;
		}
		throw new NotSupportedException();
	}

	public CheckOutItemActivity()
	{
	}
}
