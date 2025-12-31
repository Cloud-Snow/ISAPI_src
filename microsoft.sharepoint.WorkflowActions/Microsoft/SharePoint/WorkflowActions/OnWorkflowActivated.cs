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

/// <summary>Responds to the event Windows SharePoint Services raises when a new workflow instance is initiated for an item. </summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(OnWorkflowActivated), "Resources.OnWorkflowActivated.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class OnWorkflowActivated : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowActivated.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(OnWorkflowActivated), new PropertyMetadata(Guid.Empty));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowActivated.WorkflowProperties" /> property.</summary>
	public static DependencyProperty WorkflowPropertiesProperty = DependencyProperty.Register("WorkflowProperties", typeof(SPWorkflowActivationProperties), typeof(OnWorkflowActivated));

	/// <summary>Gets the interface used to implement the activity. </summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Returns the GUID that the workflow engine assigns to this workflow instance upon initiation. </summary>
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

	/// <summary>Gets or sets an <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowActivationProperties" /> object that represents the initial properties of the workflow as it starts, such as the user who added the workflow, and the list and item to which the workflow was added.</summary>
	[SRDescription("OWADescWorkflowProperties")]
	[ValidationOption(ValidationOption.Required)]
	public SPWorkflowActivationProperties WorkflowProperties
	{
		get
		{
			return (SPWorkflowActivationProperties)GetValue(WorkflowPropertiesProperty);
		}
		set
		{
			SetValue(WorkflowPropertiesProperty, value);
		}
	}

	public OnWorkflowActivated()
	{
		InterfaceType = typeof(ISharePointService);
		EventName = "OnWorkflowActivated";
	}

	protected override void OnInvoked(EventArgs e)
	{
		WorkflowId = ((SPActivationEventArgs)e).workflowId;
		WorkflowProperties = ((SPActivationEventArgs)e).properties;
	}
}
