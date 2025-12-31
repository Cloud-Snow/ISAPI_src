using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(SetState), "Resources.SetState.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class SetCustomWorkflowStatus : Activity
{
	public static DependencyProperty WorkflowStatusProperty = DependencyProperty.Register("WorkflowStatus", typeof(int), typeof(SetCustomWorkflowStatus));

	[SRDescription("SSDescState")]
	[ValidationOption(ValidationOption.Required)]
	public int WorkflowStatus
	{
		get
		{
			return (int)GetValue(WorkflowStatusProperty);
		}
		set
		{
			SetValue(WorkflowStatusProperty, value);
		}
	}

	public SetCustomWorkflowStatus()
	{
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		ISharePointService sharePointService = (ISharePointService)context.GetService(typeof(ISharePointService));
		if (sharePointService == null)
		{
			throw new InvalidOperationException();
		}
		sharePointService.SetState(base.WorkflowInstanceId, 0, WorkflowStatus + 15);
		return ActivityExecutionStatus.Closed;
	}
}
