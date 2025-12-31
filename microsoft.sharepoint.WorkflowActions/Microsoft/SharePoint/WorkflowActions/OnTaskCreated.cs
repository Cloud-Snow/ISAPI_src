using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Responds to the event Windows SharePoint Services raises when a task associated with the workflow is created.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(OnTaskCreated), "Resources.OnTaskCreated.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class OnTaskCreated : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskCreated.TaskId" /> property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(OnTaskCreated));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskCreated.Executor" /> property.</summary>
	public static DependencyProperty ExecutorProperty = DependencyProperty.Register("Executor", typeof(string), typeof(OnTaskCreated));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskCreated.AfterProperties" /> property.</summary>
	public static DependencyProperty AfterPropertiesProperty = DependencyProperty.Register("AfterProperties", typeof(SPWorkflowTaskProperties), typeof(OnTaskCreated));

	/// <summary>Specifies the interface used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Specifies the event that invokes this activity. </summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnTaskCreated";

	/// <summary>Gets or sets the GUID of the SharePoint task that was created.</summary>
	[SRDescription("OTCDescTaskId")]
	[ValidationOption(ValidationOption.Required)]
	public Guid TaskId
	{
		get
		{
			return (Guid)GetValue(TaskIdProperty);
		}
		set
		{
			SetValue(TaskIdProperty, value);
		}
	}

	/// <summary>Gets or sets the user ID of the user who executed the event.</summary>
	[SRDescription("OTCDescExecutor")]
	[ValidationOption(ValidationOption.Required)]
	public string Executor
	{
		get
		{
			return (string)GetValue(ExecutorProperty);
		}
		set
		{
			SetValue(ExecutorProperty, value);
		}
	}

	/// <summary>Gets and sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object that contains the task properties for the task created.</summary>
	[SRDescription("OTCDescAfterProps")]
	[ValidationOption(ValidationOption.Required)]
	public SPWorkflowTaskProperties AfterProperties
	{
		get
		{
			return (SPWorkflowTaskProperties)GetValue(AfterPropertiesProperty);
		}
		set
		{
			SetValue(AfterPropertiesProperty, value);
		}
	}

	public OnTaskCreated()
	{
		InterfaceType = typeof(ITaskService);
		EventName = "OnTaskCreated";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		TaskId = e2.taskId;
		Executor = e2.executor;
		AfterProperties = e2.afterProperties;
	}
}
