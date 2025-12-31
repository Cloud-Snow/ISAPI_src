using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Responds to the event Windows SharePoint Services raises when a task associated with the workflow is modified.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(OnTaskChanged), "Resources.OnTaskChanged.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class OnTaskChanged : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskChanged.TaskId" /> property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(OnTaskChanged));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskChanged.Executor" /> property.</summary>
	public static DependencyProperty ExecutorProperty = DependencyProperty.Register("Executor", typeof(string), typeof(OnTaskChanged));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskChanged.BeforeProperties" /> property.</summary>
	public static DependencyProperty BeforePropertiesProperty = DependencyProperty.Register("BeforeProperties", typeof(SPWorkflowTaskProperties), typeof(OnTaskChanged));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnTaskChanged.AfterProperties" /> property.</summary>
	public static DependencyProperty AfterPropertiesProperty = DependencyProperty.Register("AfterProperties", typeof(SPWorkflowTaskProperties), typeof(OnTaskChanged));

	/// <summary>Returns the interface type used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Returns the method that invokes this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnTaskChanged";

	/// <summary>Gets or sets the task ID of the task that was updated.</summary>
	[SRDescription("OTHDescTaskId")]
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

	/// <summary>Gets and sets the user ID of the user who executed the event.</summary>
	[SRDescription("OTHDescExecutor")]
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

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object that contains the previous task property values for any properties that were updated. This includes custom data stored in the Hashtable object returned by the <see cref="P:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties.ExtendedProperties" /> property.</summary>
	[SRDescription("OTHDescBeforeProps")]
	[ValidationOption(ValidationOption.Required)]
	public SPWorkflowTaskProperties BeforeProperties
	{
		get
		{
			return (SPWorkflowTaskProperties)GetValue(BeforePropertiesProperty);
		}
		set
		{
			SetValue(BeforePropertiesProperty, value);
		}
	}

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object that contains the current task property values for any properties that were updated. This includes custom data stored in the Hashtable object returned by the <see cref="P:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties.ExtendedProperties" /> property.</summary>
	[SRDescription("OTHDescAfterProps")]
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

	public OnTaskChanged()
	{
		InterfaceType = typeof(ITaskService);
		EventName = "OnTaskChanged";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		TaskId = e2.taskId;
		Executor = e2.executor;
		BeforeProperties = e2.beforeProperties;
		AfterProperties = e2.afterProperties;
	}
}
