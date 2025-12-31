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

/// <summary>Responds to the event Windows SharePoint Services raises when a workflow item is deleted.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(OnWorkflowItemDeleted), "Resources.OnWorkflowItemDeleted.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
[ToolboxItemFilter("Microsoft.Sharepoint.WorkflowActions.RequiresCurrentItem", ToolboxItemFilterType.Prevent)]
public sealed class OnWorkflowItemDeleted : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemDeleted.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(OnWorkflowItemDeleted), new PropertyMetadata(Guid.Empty));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemDeleted.BeforeProperties" /> property.</summary>
	public static DependencyProperty BeforePropertiesProperty = DependencyProperty.Register("BeforeProperties", typeof(Hashtable), typeof(OnWorkflowItemDeleted));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowItemDeleted.AfterProperties" /> property.</summary>
	public static DependencyProperty AfterPropertiesProperty = DependencyProperty.Register("AfterProperties", typeof(Hashtable), typeof(OnWorkflowItemDeleted));

	/// <summary>Gets the interface used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Gets the name of the event that invokes the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnWorkflowItemDeleted";

	/// <summary>Gets or sets the workflow ID assigned to the workflow instance by the workflow engine upon workflow initiation.</summary>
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

	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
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

	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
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

	public OnWorkflowItemDeleted()
	{
		InterfaceType = typeof(ISharePointService);
		EventName = "OnWorkflowItemDeleted";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPItemEventArgs e2 = (SPItemEventArgs)e;
		WorkflowId = e2.workflowId;
		BeforeProperties = e2.beforeProperties;
		AfterProperties = e2.afterProperties;
	}
}
