using System;
using System.ComponentModel;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Initializes a new instance of the workflow.</summary>
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class InitializeWorkflow : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.InitializeWorkflow.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(InitializeWorkflow), new PropertyMetadata(Guid.Empty));

	/// <summary>Gets the interface used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Gets the name of the interface method this activity invokes.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "InitializeWorkflow";

	/// <summary>Gets or sets the workflow ID assigned to the workflow instance by the workflow engine.</summary>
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

	public InitializeWorkflow()
	{
		InterfaceType = typeof(ISharePointService);
		MethodName = "InitializeWorkflow";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["workflowId"].Value = WorkflowId;
	}
}
