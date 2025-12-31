using System;
using System.Collections;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Occurs when a change is made to a workflow, either through the user interface or programmatically.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(OnWorkflowItemChanged), "Resources.OnWorkflowItemChanged.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
[ToolboxItemFilter("Microsoft.Sharepoint.WorkflowActions.RequiresCurrentItem", ToolboxItemFilterType.Prevent)]
public sealed class OnWorkflowItemChanged : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemChanged.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(OnWorkflowItemChanged), new PropertyMetadata(Guid.Empty));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemChanged.BeforeProperties" /> property.</summary>
	public static DependencyProperty BeforePropertiesProperty = DependencyProperty.Register("BeforeProperties", typeof(Hashtable), typeof(OnWorkflowItemChanged));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemChanged.AfterProperties" /> property.</summary>
	public static DependencyProperty AfterPropertiesProperty = DependencyProperty.Register("AfterProperties", typeof(Hashtable), typeof(OnWorkflowItemChanged));

	/// <summary>Gets the interface that is used to implement this activity.</summary>
	/// <returns>The type of interface that is used to implement the activity.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Gets the name of the event that invokes this activity.</summary>
	/// <returns>The name of the invoking event.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnWorkflowItemChanged";

	/// <summary>Gets or sets the workflow identifier (ID) that is assigned to the workflow instance by the workflow engine when the workflow is initiated. </summary>
	/// <returns>The WorkflowId identifier.</returns>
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

	/// <summary>Gets or sets properties of the workflow item before a change has occurred.</summary>
	/// <returns>A list of workflow properties.</returns>
	[SRDescription("OWICDescBProperties")]
	[ValidationOption(ValidationOption.Required)]
	public Hashtable BeforeProperties
	{
		get
		{
			return (Hashtable)GetValue(BeforePropertiesProperty);
		}
		set
		{
			SetValue(BeforePropertiesProperty, value);
		}
	}

	/// <summary>Gets or sets properties of the workflow item after a change has occurred.</summary>
	/// <returns>A list of workflow properties.</returns>
	[SRDescription("OWICDescAProperties")]
	[ValidationOption(ValidationOption.Required)]
	public Hashtable AfterProperties
	{
		get
		{
			return (Hashtable)GetValue(AfterPropertiesProperty);
		}
		set
		{
			SetValue(AfterPropertiesProperty, value);
		}
	}

	/// <summary>Initializes a new instance of the OnWorkflowItemChanged class.</summary>
	public OnWorkflowItemChanged()
	{
		InterfaceType = typeof(ISharePointService);
		EventName = "OnWorkflowItemChanged";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPItemEventArgs e2 = (SPItemEventArgs)e;
		WorkflowId = e2.workflowId;
		BeforeProperties = e2.beforeProperties;
		AfterProperties = e2.afterProperties;
	}
}
