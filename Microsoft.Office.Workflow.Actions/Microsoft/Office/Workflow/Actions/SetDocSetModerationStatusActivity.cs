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
public class SetDocSetModerationStatusActivity : Activity
{
	private const string strModerationStatus = "_ModerationStatus";

	private const string strModerationComments = "_ModerationComments";

	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(SetDocSetModerationStatusActivity));

	public static DependencyProperty __ListIdProperty = DependencyProperty.Register("__ListId", typeof(string), typeof(SetDocSetModerationStatusActivity));

	public static DependencyProperty __ListItemProperty = DependencyProperty.Register("__ListItem", typeof(SPItemKey), typeof(SetDocSetModerationStatusActivity));

	public static DependencyProperty ModerationStatusProperty = DependencyProperty.Register("ModerationStatus", typeof(string), typeof(SetDocSetModerationStatusActivity));

	public static DependencyProperty CommentsProperty = DependencyProperty.Register("Comments", typeof(string), typeof(SetDocSetModerationStatusActivity));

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
	public string ModerationStatus
	{
		get
		{
			return (string)GetValue(ModerationStatusProperty);
		}
		set
		{
			SetValue(ModerationStatusProperty, value);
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

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext aec)
	{
		if (aec == null)
		{
			throw new ArgumentNullException("aec");
		}
		if (__Context == null)
		{
			throw new InvalidOperationException();
		}
		SPWeb web = __Context.Web;
		Guid listGuid = Helper.GetListGuid(__Context, __ListId);
		SPList sPList = web.Lists[listGuid];
		SPListItem listItem = __Context.GetListItem(sPList, __ListItem);
		if (listItem.FileSystemObjectType != SPFileSystemObjectType.Folder)
		{
			return ActivityExecutionStatus.Closed;
		}
		IListItemByKeyService service = aec.GetService<IListItemByKeyService>();
		if (service == null)
		{
			throw new InvalidOperationException();
		}
		SPModerationStatusType sPModerationStatusType = (SPModerationStatusType)Enum.Parse(typeof(SPModerationStatusType), ModerationStatus, ignoreCase: true);
		string comments = Comments;
		SPFolder folder = web.GetFolder(listItem.Url);
		IWorkflowWebProvider service2 = aec.GetService<IWorkflowWebProvider>();
		SPWorkflowUserContext runAsUser = service2.RunAsUser;
		try
		{
			service2.RunAsUser = SPWorkflowUserContext.Owner;
			SPQuery sPQuery = new SPQuery();
			sPQuery.Folder = folder;
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			sPQuery.ListItemCollectionPosition = null;
			sPQuery.RowLimit = 200u;
			do
			{
				SPListItemCollection items = sPList.GetItems(sPQuery);
				if (items.Count == 0)
				{
					break;
				}
				UpdateItems(listGuid, items, sPModerationStatusType, comments, service);
				sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
			}
			while (sPQuery.ListItemCollectionPosition != null);
			service.UpdateModerationStatus(Guid.Empty, listGuid, new SPItemKey(listItem.ID), sPModerationStatusType, comments);
		}
		catch
		{
			throw;
		}
		finally
		{
			service2.RunAsUser = runAsUser;
		}
		return ActivityExecutionStatus.Closed;
	}

	private static void UpdateItems(Guid listId, SPListItemCollection items, SPModerationStatusType mst, string strComments, IListItemByKeyService listService)
	{
		foreach (SPListItem item in items)
		{
			if (DocumentSet.ShouldSkipItem(item))
			{
				break;
			}
			SPItemKey itemKey = new SPItemKey(item.ID);
			listService.UpdateModerationStatus(Guid.Empty, listId, itemKey, mst, strComments);
		}
	}
}
