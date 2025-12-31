using System;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(DeleteItemActivityValidator))]
[ToolboxBitmap(typeof(DeleteItemActivity), "Resources.DeleteItemActivity.bmp")]
public class DeleteItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(DeleteItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(DeleteItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(SPItemKey), typeof(DeleteItemActivity));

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

	[SRDescription("DeleteItemListIdDesc")]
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

	[SRDescription("DeleteItemListItemDesc")]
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
		IListItemByKeyService listItemByKeyService = (IListItemByKeyService)context.GetService(typeof(IListItemByKeyService));
		if (listItemByKeyService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		SPList sPList = __Context.Web.Lists[listGuid];
		if (sPList.HasExternalDataSource)
		{
			base.UserData[typeof(PersistOnCloseAttribute)] = true;
		}
		listItemByKeyService.DeleteListItem(Guid.Empty, listGuid, ListItem);
		return ActivityExecutionStatus.Closed;
	}

	public DeleteItemActivity()
	{
	}
}
