using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Enables a workflow modification form, so that the modification can be listed as an available workflow modification in the Windows SharePoint Services user interface.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(EnableWorkflowModification), "Resources.EnableWorkflowModification.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class EnableWorkflowModification : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.EnableWorkflowModification.ModificationId" /> property.</summary>
	public static DependencyProperty ModificationIdProperty = DependencyProperty.Register("ModificationId", typeof(Guid), typeof(EnableWorkflowModification));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.EnableWorkflowModification.ContextData" /> property.</summary>
	public static DependencyProperty ContextDataProperty = DependencyProperty.Register("ContextData", typeof(string), typeof(EnableWorkflowModification));

	/// <summary>Gets the interface used to implement this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(IWorkflowModificationService);

	/// <summary>Gets the name of the interface method this activity implements.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "EnableWorkflowModification";

	/// <summary>Gets or sets the modification ID.</summary>
	[SRDescription("EMDescModificationId")]
	[ValidationOption(ValidationOption.Required)]
	public Guid ModificationId
	{
		get
		{
			return (Guid)GetValue(ModificationIdProperty);
		}
		set
		{
			SetValue(ModificationIdProperty, value);
		}
	}

	/// <summary>Gets or sets the context data to be passed to the modification form upon launch. </summary>
	[SRDescription("OWMDescContextData")]
	[ValidationOption(ValidationOption.Required)]
	public string ContextData
	{
		get
		{
			return (string)GetValue(ContextDataProperty);
		}
		set
		{
			SetValue(ContextDataProperty, value);
		}
	}

	public EnableWorkflowModification()
	{
		InterfaceType = typeof(IWorkflowModificationService);
		MethodName = "EnableWorkflowModification";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		base.ParameterBindings["modificationId"].Value = ModificationId;
		base.ParameterBindings["contextData"].Value = ContextData;
	}
}
