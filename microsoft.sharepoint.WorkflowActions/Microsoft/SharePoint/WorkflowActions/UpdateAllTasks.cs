using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Updates all uncompleted tasks that are associated with a specified workflow.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(UpdateAllTasks), "Resources.UpdateAllTasks.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class UpdateAllTasks : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.UpdateAllTasks.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(UpdateAllTasks), new PropertyMetadata(Guid.Empty));

	/// <summary>A DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.UpdateAllTasks.TaskProperties" /> property.</summary>
	public static DependencyProperty TaskPropertiesProperty = DependencyProperty.Register("TaskProperties", typeof(SPWorkflowTaskProperties), typeof(UpdateAllTasks));

	/// <summary>Gets the name of the interface that is used to implement this activity.</summary>
	/// <returns>The type of the interface that is used to implement this activity.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Gets the name of the method that is called by the activity.</summary>
	/// <returns>The method name that is called by the activity during run time.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "UpdateAllTasks";

	/// <summary>Gets or sets the WorkflowId that has related tasks that must be updated.</summary>
	/// <returns>The identifier (ID) of the workflow, expressed as a GUID.</returns>
	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
	public Guid WorkflowId
	{
		get
		{
			Guid guid = (Guid)GetValue(WorkflowIdProperty);
			if (Guid.Empty == guid)
			{
				try
				{
					guid = WorkflowEnvironment.WorkflowInstanceId;
				}
				catch
				{
				}
			}
			return guid;
		}
		set
		{
			SetValue(WorkflowIdProperty, value);
		}
	}

	/// <summary>Gets or sets workflow task properties.</summary>
	/// <returns>An SPWorkflowTaskProperties object that contains properties for the workflow task.</returns>
	[SRDescription("MTDescTaskProperties")]
	[ValidationOption(ValidationOption.Required)]
	public SPWorkflowTaskProperties TaskProperties
	{
		get
		{
			return (SPWorkflowTaskProperties)GetValue(TaskPropertiesProperty);
		}
		set
		{
			SetValue(TaskPropertiesProperty, value);
		}
	}

	/// <summary>Initializes a new instance of the UpdateAllTasks class.</summary>
	public UpdateAllTasks()
	{
		InterfaceType = typeof(ISharePointService);
		MethodName = "UpdateAllTasks";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["workflowId"].Value = WorkflowId;
		base.ParameterBindings["properties"].Value = TaskProperties;
	}
}
