using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskDescendantValidator))]
[PersistOnClose]
public class SetTaskProcessItemModerationStatus : WaitForDocumentUnlockActivity
{
	public static DependencyProperty ModerationStatusProperty = DependencyProperty.Register("ModerationStatus", typeof(string), typeof(SetTaskProcessItemModerationStatus));

	public static DependencyProperty CommentsProperty = DependencyProperty.Register("Comments", typeof(string), typeof(SetTaskProcessItemModerationStatus));

	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(SetTaskProcessItemModerationStatus));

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

	[SRDescription(SR.Ids.ContextDescription)]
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

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		Guid listGuid = Helper.GetListGuid(__Context, __Context.ListId);
		Initialize(__Context, listGuid, new SPItemKey(__Context.ItemId));
		return base.Execute(context);
	}

	protected override void DoUpdate(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		Guid taskGuid;
		OfficeTask officeTask = OfficeTaskHelper.GatherTaskGuidAndOfficeTask(this, out taskGuid);
		if (officeTask == null)
		{
			return;
		}
		Guid listGuid = Helper.GetListGuid(__Context, officeTask.ListId);
		SPList sPList = __Context.Web.Lists[listGuid];
		if (sPList.HasExternalDataSource)
		{
			return;
		}
		SPItemKey itemId = officeTask.ItemId;
		Guid id = Guid.NewGuid();
		IListItemByKeyService service = context.GetService<IListItemByKeyService>();
		IWorkflowWebProvider service2 = context.GetService<IWorkflowWebProvider>();
		SPWorkflowUserContext runAsUser = service2.RunAsUser;
		try
		{
			service2.RunAsUser = SPWorkflowUserContext.Owner;
			service.UpdateModerationStatus(id, listGuid, itemId, (SPModerationStatusType)Enum.Parse(typeof(SPModerationStatusType), ModerationStatus, ignoreCase: false), Comments);
		}
		catch
		{
			throw;
		}
		finally
		{
			service2.RunAsUser = runAsUser;
		}
	}

	protected override bool IsDocumentLocked(SPFile file, SPUser currentUser)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (!file.Exists)
		{
			throw new ArgumentException("file");
		}
		if (currentUser == null)
		{
			throw new ArgumentNullException("currentUser");
		}
		if (file.LockType == SPFile.SPLockType.None && file.CheckOutType == SPFile.SPCheckOutType.None)
		{
			return false;
		}
		return true;
	}
}
