using System;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using System.Workflow.Runtime;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Creates and sends an e-mail message to the specified users.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(SendEmail), "Resources.SendEmail.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public sealed class SendEmail : CallExternalMethodActivity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.WorkflowId" /> property.</summary>
	public static DependencyProperty WorkflowIdProperty = DependencyProperty.Register("WorkflowId", typeof(Guid), typeof(SendEmail), new PropertyMetadata(Guid.Empty));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.IncludeStatus" /> property.</summary>
	public static DependencyProperty IncludeStatusProperty = DependencyProperty.Register("IncludeStatus", typeof(bool), typeof(SendEmail), new PropertyMetadata(false));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.Headers" /> property.</summary>
	public static DependencyProperty HeadersProperty = DependencyProperty.Register("Headers", typeof(StringDictionary), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.To" /> property.</summary>
	public static DependencyProperty ToProperty = DependencyProperty.Register("To", typeof(string), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.CC" /> property.</summary>
	public static DependencyProperty CCProperty = DependencyProperty.Register("CC", typeof(string), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.BCC" /> property.</summary>
	public static DependencyProperty BCCProperty = DependencyProperty.Register("BCC", typeof(string), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.From" /> property.</summary>
	public static DependencyProperty FromProperty = DependencyProperty.Register("From", typeof(string), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.Subject" /> property.</summary>
	public static DependencyProperty SubjectProperty = DependencyProperty.Register("Subject", typeof(string), typeof(SendEmail));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.SendEmail.Body" /> property.</summary>
	public static DependencyProperty BodyProperty = DependencyProperty.Register("Body", typeof(string), typeof(SendEmail));

	/// <summary>Returns the interface used to implement the activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override Type InterfaceType => typeof(ISharePointService);

	/// <summary>Returns the interface method invoked by this activity.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public override string MethodName => "SendEmail";

	/// <summary>Gets or sets the workflow ID of the workflow instance.</summary>
	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[SRDescription("EmailDescWorkflowId")]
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

	/// <summary>Gets or sets whether to include information about the workflow status in the body of the e-mail message.</summary>
	[SRDescription("EmailDescIncludeStatus")]
	[ValidationOption(ValidationOption.Required)]
	public bool IncludeStatus
	{
		get
		{
			return (bool)GetValue(IncludeStatusProperty);
		}
		set
		{
			SetValue(IncludeStatusProperty, value);
		}
	}

	/// <summary>Gets or sets the e-mail message headers.</summary>
	[SRDescription("EmailDescHeaders")]
	[ValidationOption(ValidationOption.Required)]
	public StringDictionary Headers
	{
		get
		{
			return (StringDictionary)GetValue(HeadersProperty);
		}
		set
		{
			SetValue(HeadersProperty, value);
		}
	}

	/// <summary>Gets or sets the user to send the e-mail message to.</summary>
	[SRDescription("EmailDescTo")]
	[ValidationOption(ValidationOption.Optional)]
	public string To
	{
		get
		{
			return (string)GetValue(ToProperty);
		}
		set
		{
			SetValue(ToProperty, value);
		}
	}

	/// <summary>Gets or sets the users to carbon copy (CC) on the e-mail message.</summary>
	[SRDescription("EmailDescCC")]
	[ValidationOption(ValidationOption.Optional)]
	public string CC
	{
		get
		{
			return (string)GetValue(CCProperty);
		}
		set
		{
			SetValue(CCProperty, value);
		}
	}

	/// <summary>Gets or sets the users to blind carbon copy (BCC) on the e-mail message.</summary>
	[SRDescription("EmailDescBCC")]
	[ValidationOption(ValidationOption.Optional)]
	public string BCC
	{
		get
		{
			return (string)GetValue(BCCProperty);
		}
		set
		{
			SetValue(BCCProperty, value);
		}
	}

	/// <summary>Gets or sets the user on whose behalf the e-mail message is sent.</summary>
	[SRDescription("EmailDescFrom")]
	[ValidationOption(ValidationOption.Optional)]
	public string From
	{
		get
		{
			return (string)GetValue(FromProperty);
		}
		set
		{
			SetValue(FromProperty, value);
		}
	}

	/// <summary>Gets or sets the subject line of the e-mail message.</summary>
	[SRDescription("EmailDescSubject")]
	[ValidationOption(ValidationOption.Optional)]
	public string Subject
	{
		get
		{
			return (string)GetValue(SubjectProperty);
		}
		set
		{
			SetValue(SubjectProperty, value);
		}
	}

	/// <summary>Gets or sets the body text of the e-mail message.</summary>
	[SRDescription("EmailDescBody")]
	[ValidationOption(ValidationOption.Required)]
	public string Body
	{
		get
		{
			return (string)GetValue(BodyProperty);
		}
		set
		{
			SetValue(BodyProperty, value);
		}
	}

	public SendEmail()
	{
		InterfaceType = typeof(ISharePointService);
		MethodName = "SendEmail";
	}

	protected override void OnMethodInvoking(EventArgs e)
	{
		StringDictionary stringDictionary = Headers;
		if (stringDictionary == null)
		{
			stringDictionary = new StringDictionary();
		}
		if (!string.IsNullOrEmpty(To))
		{
			stringDictionary["to"] = To;
		}
		if (!string.IsNullOrEmpty(From))
		{
			stringDictionary["from"] = From;
		}
		if (!string.IsNullOrEmpty(CC))
		{
			stringDictionary["cc"] = CC;
		}
		if (!string.IsNullOrEmpty(BCC))
		{
			stringDictionary["bcc"] = BCC;
		}
		if (!string.IsNullOrEmpty(Subject))
		{
			stringDictionary["subject"] = Subject;
		}
		base.ParameterBindings["workflowId"].Value = WorkflowId;
		base.ParameterBindings["includeStatus"].Value = IncludeStatus;
		base.ParameterBindings["headers"].Value = stringDictionary;
		base.ParameterBindings["body"].Value = Body;
	}
}
