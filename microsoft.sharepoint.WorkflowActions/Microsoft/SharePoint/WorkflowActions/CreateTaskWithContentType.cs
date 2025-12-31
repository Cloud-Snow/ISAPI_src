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

/// <summary>Creates a task item in a Windows SharePoint Services 3.0 task list, using a specified Windows SharePoint Services 3.0 content type.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflowTask", true)]
[ToolboxBitmap(typeof(CreateTaskWithContentType), "Resources.CreateTaskWithContentType.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class CreateTaskWithContentType : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTaskWithContentType.TaskId" /> property.</summary>
	public static DependencyProperty TaskIdProperty = DependencyProperty.Register("TaskId", typeof(Guid), typeof(CreateTaskWithContentType));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTaskWithContentType.TaskProperties" /> property.</summary>
	public static DependencyProperty TaskPropertiesProperty = DependencyProperty.Register("TaskProperties", typeof(SPWorkflowTaskProperties), typeof(CreateTaskWithContentType));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTaskWithContentType.ContentTypeId" /> property.</summary>
	public static DependencyProperty ContentTypeIdProperty = DependencyProperty.Register("ContentTypeId", typeof(string), typeof(CreateTaskWithContentType));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTaskWithContentType.SpecialPermissions" /> property.</summary>
	public static DependencyProperty SpecialPermissionsProperty = DependencyProperty.Register("SpecialPermissions", typeof(HybridDictionary), typeof(CreateTaskWithContentType));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.CreateTaskWithContentType.ListItemId" /> property.</summary>
	public static DependencyProperty ListItemIdProperty = DependencyProperty.Register("ListItemId", typeof(int), typeof(CreateTaskWithContentType), new PropertyMetadata(-1));

	/// <summary>Gets the declaring interface type of the external method.</summary>
	/// <returns>The interface type of the service that is used to communicate between the workflow host and the runtime environment.The value will always return an <see cref="ITaskService" />property.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ITaskService);

	/// <summary>Gets the name of the method to call on the local service that is registered with the ExternalDataExchangeService.</summary>
	/// <returns>This value always returns the <see cref="CreateTaskWithContentType" /> activity for this activity.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "CreateTaskWithContentType";

	/// <summary>Gets or sets the TaskId of the task list item that is being created. </summary>
	/// <returns>The GUID of the newly created task list item.</returns>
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

	/// <summary>Gets or sets the workflow task properties that are associated with the task list item that is being created.</summary>
	/// <returns>A collection of workflow task properties that are contained in a <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowTaskProperties" /> object.</returns>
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

	/// <summary>The identity of the <see cref="T:Microsoft.SharePoint.SPContentType" /> property that should be associated with the task list item.</summary>
	/// <returns>The ContentTypeId property that is associated with the task list item.</returns>
	[SRDescription("MTDescContentTypeId")]
	[ValidationOption(ValidationOption.Required)]
	public string ContentTypeId
	{
		get
		{
			return (string)GetValue(ContentTypeIdProperty);
		}
		set
		{
			SetValue(ContentTypeIdProperty, value);
		}
	}

	/// <summary>Gets or sets any special permissions that should be associated with the new task list item.</summary>
	/// <returns>A list of special permissions that are associated with the newly created task list item.</returns>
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

	/// <summary>Gets or sets the ListItemId of the newly created task list item.</summary>
	/// <returns>The identifier (ID) of the newly created task list item.</returns>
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

	/// <summary>Initializes a new instance of the CreateTaskWithContentType class.</summary>
	public CreateTaskWithContentType()
	{
		InterfaceType = typeof(ITaskService);
		MethodName = "CreateTaskWithContentType";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["taskId"].Value = TaskId;
		base.ParameterBindings["properties"].Value = TaskProperties;
		base.ParameterBindings["taskContentTypeId"].Value = ContentTypeId;
		base.ParameterBindings["specialPermissions"].Value = SpecialPermissions;
	}

	protected override void OnMethodInvoked(EventArgs e)
	{
		ListItemId = (int)base.ParameterBindings["(ReturnValue)"].Value;
	}
}
