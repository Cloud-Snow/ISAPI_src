using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ToolboxItem(false)]
public class DocSetSnapshotActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(DocSetSnapshotActivity));

	public static DependencyProperty __ListIdProperty = DependencyProperty.Register("__ListId", typeof(string), typeof(DocSetSnapshotActivity));

	public static DependencyProperty __ListItemProperty = DependencyProperty.Register("__ListItem", typeof(SPItemKey), typeof(DocSetSnapshotActivity));

	public static DependencyProperty CommentsProperty = DependencyProperty.Register("Comments", typeof(string), typeof(DocSetSnapshotActivity));

	public static DependencyProperty MajorMinorProperty = DependencyProperty.Register("MajorMinor", typeof(string), typeof(DocSetSnapshotActivity));

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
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

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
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

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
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

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public string Comments
	{
		get
		{
			return (string)GetValue(CommentsProperty);
		}
		set
		{
			SetValue(CommentsProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Required)]
	public string MajorMinor
	{
		get
		{
			return (string)GetValue(MajorMinorProperty);
		}
		set
		{
			SetValue(MajorMinorProperty, value);
		}
	}

	private bool DoMajor => MajorMinor == "Major";

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext provider)
	{
		if (provider == null)
		{
			throw new ArgumentNullException("provider");
		}
		if (__Context == null)
		{
			throw new InvalidOperationException();
		}
		SPWeb web = __Context.Web;
		Guid listGuid = Helper.GetListGuid(__Context, __ListId);
		SPList list = web.Lists[listGuid];
		SPListItem listItem = __Context.GetListItem(list, __ListItem);
		SPContentType contentType = listItem.ContentType;
		if (!contentType.Id.IsChildOf(DocumentSetTemplate.Id))
		{
			return ActivityExecutionStatus.Closed;
		}
		IListItemService service = provider.GetService<IListItemService>();
		if (service == null)
		{
			throw new InvalidOperationException();
		}
		SPFolder folder = web.GetFolder(listItem.Url);
		DocumentSet documentSet = DocumentSet.GetDocumentSet(folder, listItem);
		documentSet.VersionCollection.Add(DoMajor, Comments);
		return ActivityExecutionStatus.Closed;
	}
}
