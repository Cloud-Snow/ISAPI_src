using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Creates a Windows SharePoint Services task for your workflow, with the task properties that you specify. </summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(CreateTask), "Resources.CreateTask.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class CreateTask : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTask.TaskId" /> property. </summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(CreateTask));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTask.TaskProperties" /> property. </summary>
	public static DependencyProperty TaskPropertiesProperty = DependencyProperty.Register("TaskProperties", typeof(SPWorkflowTaskProperties), typeof(CreateTask), new PropertyMetadata((Attribute[])null));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTask.SpecialPermissions" /> property. </summary>
	public static DependencyProperty SpecialPermissionsProperty = DependencyProperty.Register("SpecialPermissions", typeof(HybridDictionary), typeof(CreateTask));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTask.ListItemId" /> property. </summary>
	public static DependencyProperty ListItemIdProperty = DependencyProperty.Register("ListItemId", typeof(int), typeof(CreateTask), new PropertyMetadata(-1));

	/// <summary>Gets the interface used to implement the activity. </summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the interface method this activity implements.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "CreateTask";

	/// <summary>Represents the task ID assigned to the task by the workflow engine when the task is created.</summary>
	[SRDescription("MTDescTaskId")]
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

	/// <summary>Gets and sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object that specifies the property values you want to set for the task you are creating.</summary>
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

	/// <summary>Specifies special permissions for the task created.</summary>
	[SRDescription("MTDescSpecialPermissions")]
	[ValidationOption(ValidationOption.Optional)]
	public HybridDictionary SpecialPermissions
	{
		get
		{
			return (HybridDictionary)GetValue(SpecialPermissionsProperty);
		}
		set
		{
			SetValue(SpecialPermissionsProperty, value);
		}
	}

	[SRDescription("MTDescListItemId")]
	[ValidationOption(ValidationOption.Optional)]
	public int ListItemId
	{
		get
		{
			return (int)GetValue(ListItemIdProperty);
		}
		set
		{
			SetValue(ListItemIdProperty, value);
		}
	}

	public CreateTask()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "CreateTask";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
		base.ParameterBindings["properties"].Value = TaskProperties;
		base.ParameterBindings["specialPermissions"].Value = SpecialPermissions;
	}

	protected override void OnMethodInvoked(EventArgs e)
	{
		ListItemId = (int)base.ParameterBindings["(ReturnValue)"].Value;
	}
}
