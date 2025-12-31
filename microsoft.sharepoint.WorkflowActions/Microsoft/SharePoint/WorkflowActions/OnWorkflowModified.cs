using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Responds to the event Windows SharePoint Services raises when a user submits a workflow modification form.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(OnWorkflowModified), "Resources.OnWorkflowModified.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class OnWorkflowModified : HandleExternalEventActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowModified.ModificationId" /> property.</summary>
	public static DependencyProperty ModificationIdProperty = DependencyProperty.Register("ModificationId", typeof(Guid), typeof(OnWorkflowModified));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowModified.User" /> property.</summary>
	public static DependencyProperty UserProperty = DependencyProperty.Register("User", typeof(string), typeof(OnWorkflowModified));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.OnWorkflowModified.ContextData" /> property.</summary>
	public static DependencyProperty ContextDataProperty = DependencyProperty.Register("ContextData", typeof(string), typeof(OnWorkflowModified));

	/// <summary>Gets the interface type used to implement the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(IWorkflowModificationService);

	/// <summary>Returns the event that invokes this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string EventName => "OnWorkflowModified";

	/// <summary>Gets or sets the modification ID of the workflow modification form.</summary>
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

	/// <summary>Gets or sets the login name of the Windows SharePoint Services user who submitted the workflow form information.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[SRDescription("OWMDescUser")]
	[ValidationOption(ValidationOption.Optional)]
	public string User
	{
		get
		{
			return (string)GetValue(UserProperty);
		}
		set
		{
			SetValue(UserProperty, value);
		}
	}

	/// <summary>Gets or sets the context data the user submitted using the modification form.</summary>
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

	public OnWorkflowModified()
	{
		InterfaceType = typeof(IWorkflowModificationService);
		EventName = "OnWorkflowModified";
	}

	protected override void OnInvoked(EventArgs e)
	{
		SPModificationEventArgs e2 = (SPModificationEventArgs)e;
		ModificationId = e2.modificationId;
		User = e2.user;
		ContextData = e2.data;
	}
}
