using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(CopyItemActivityValidator))]
[PersistOnClose]
[ToolboxBitmap(typeof(CopyItemActivity), "Resources.CopyItemActivity.bmp")]
public class CopyItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CopyItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CopyItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(SPItemKey), typeof(CopyItemActivity));

	public static DependencyProperty ToListIdProperty = DependencyProperty.Register("ToListId", typeof(string), typeof(CopyItemActivity));

	public static DependencyProperty OverwriteProperty = DependencyProperty.Register("Overwrite", typeof(bool), typeof(CopyItemActivity));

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

	[SRDescription("CopyItemListIdDesc")]
	[ValidationOption(ValidationOption.Required)]
	public string ListId
	{
		get
		{
			return GetValue(ListIdProperty) as string;
		}
		set
		{
			SetValue(ListIdProperty, value);
		}
	}

	[SRDescription("CopyItemListItemDesc")]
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

	[SRDescription("CopyItemToListIdDesc")]
	[ValidationOption(ValidationOption.Required)]
	public string ToListId
	{
		get
		{
			return GetValue(ToListIdProperty) as string;
		}
		set
		{
			SetValue(ToListIdProperty, value);
		}
	}

	[SRDescription("OverwriteDesc")]
	[ValidationOption(ValidationOption.Required)]
	public bool Overwrite
	{
		get
		{
			return (bool)GetValue(OverwriteProperty);
		}
		set
		{
			SetValue(OverwriteProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		Helper.CopyListItem(Helper.GetHostInterface<IListItemService>(context), __Context, ListId, ToListId, ListItem, Overwrite);
		return ActivityExecutionStatus.Closed;
	}

	public CopyItemActivity()
	{
	}
}
