using System;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Logs information about the execution of a specified workflow to the workflow history list.</summary>
[ActivityToolboxDisplay("VSTTSharePointWorkflow", true)]
[ToolboxBitmap(typeof(LogToHistoryListActivity), "Resources.LogToHistoryListActivity.bmp")]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class LogToHistoryListActivity : Activity
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.EventId" /> property.</summary>
	public static DependencyProperty EventIdProperty = DependencyProperty.Register("EventId", typeof(SPWorkflowHistoryEventType), typeof(LogToHistoryListActivity), new PropertyMetadata(SPWorkflowHistoryEventType.WorkflowComment));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.Duration" /> property.</summary>
	public static DependencyProperty DurationProperty = DependencyProperty.Register("Duration", typeof(TimeSpan), typeof(LogToHistoryListActivity), new PropertyMetadata(TimeSpan.MinValue));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.UserId" /> property.</summary>
	public static DependencyProperty UserIdProperty = DependencyProperty.Register("UserId", typeof(int), typeof(LogToHistoryListActivity), new PropertyMetadata(-1));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.HistoryDescription" /> property.</summary>
	public static DependencyProperty HistoryDescriptionProperty = DependencyProperty.Register("HistoryDescription", typeof(string), typeof(LogToHistoryListActivity), new PropertyMetadata(""));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.HistoryOutcome" /> property.</summary>
	public static DependencyProperty HistoryOutcomeProperty = DependencyProperty.Register("HistoryOutcome", typeof(string), typeof(LogToHistoryListActivity), new PropertyMetadata(""));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.LogToHistoryListActivity.OtherData" /> property.</summary>
	public static DependencyProperty OtherDataProperty = DependencyProperty.Register("OtherData", typeof(string), typeof(LogToHistoryListActivity), new PropertyMetadata(""));

	public static DependencyProperty MethodInvokingEvent = DependencyProperty.Register("MethodInvoking", typeof(EventHandler), typeof(LogToHistoryListActivity));

	/// <summary>Gets or sets the type of event that was raised.</summary>
	/// <returns>An identifier (ID) that represents the type of event that was raised.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescEventId")]
	[ValidationOption(ValidationOption.Optional)]
	public SPWorkflowHistoryEventType EventId
	{
		get
		{
			return (SPWorkflowHistoryEventType)GetValue(EventIdProperty);
		}
		set
		{
			SetValue(EventIdProperty, value);
		}
	}

	/// <summary>Gets or sets the identifier (ID) of the Windows SharePoint Services 3.0 user who initiated the workflow action.</summary>
	/// <returns>An integer that represents a user ID.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescUserId")]
	[ValidationOption(ValidationOption.Optional)]
	public int UserId
	{
		get
		{
			return (int)GetValue(UserIdProperty);
		}
		set
		{
			SetValue(UserIdProperty, value);
		}
	}

	/// <summary>Gets or sets the description of the workflow event.</summary>
	/// <returns>Text that describes the history of the list event.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescHDesc")]
	[ValidationOption(ValidationOption.Required)]
	public string HistoryDescription
	{
		get
		{
			return (string)GetValue(HistoryDescriptionProperty);
		}
		set
		{
			SetValue(HistoryDescriptionProperty, value);
		}
	}

	/// <summary>Gets or sets a description of the results of the event.</summary>
	/// <returns>Text that describes the results of the event.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescHOutcome")]
	[ValidationOption(ValidationOption.Optional)]
	public string HistoryOutcome
	{
		get
		{
			return (string)GetValue(HistoryOutcomeProperty);
		}
		set
		{
			SetValue(HistoryOutcomeProperty, value);
		}
	}

	/// <summary>Gets or sets the time that it takes for the workflow action to complete.</summary>
	/// <returns>The amount of time that elapsed during the execution of the workflow action.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescDuration")]
	[ValidationOption(ValidationOption.Optional)]
	public TimeSpan Duration
	{
		get
		{
			return (TimeSpan)GetValue(DurationProperty);
		}
		set
		{
			SetValue(DurationProperty, value);
		}
	}

	/// <summary>Gets or sets additional information that the user wants to include in the history list entry.</summary>
	/// <returns>Text that describes additional data that is included in the event.</returns>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription("L2DescOtherData")]
	[ValidationOption(ValidationOption.Optional)]
	public string OtherData
	{
		get
		{
			return (string)GetValue(OtherDataProperty);
		}
		set
		{
			SetValue(OtherDataProperty, value);
		}
	}

	/// <summary>An event that occurs immediately before the workflow invokes a specified method.</summary>
	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public event EventHandler MethodInvoking
	{
		add
		{
			AddHandler(MethodInvokingEvent, value);
		}
		remove
		{
			RemoveHandler(MethodInvokingEvent, value);
		}
	}

	/// <summary>Provides a hook for derived classes to set ParameterBindings. This method is called immediately before the external method is run.</summary>
	/// <param name="e">An EventArgs object that contains the data for the MethodInvoking event.</param>
	protected virtual void OnMethodInvoking(EventArgs e)
	{
	}

	/// <summary>Called by the workflow run time to execute an activity.</summary>
	/// <returns>The ActivityExecutionStatus of the workflow task that is running, which determines whether the activity continues to be executed or transitions to the closed state.</returns>
	/// <param name="context">An ActivityExecutionStatus object that represents the execution environment of an activity.</param>
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		ISharePointService sharePointService = (ISharePointService)context.GetService(typeof(ISharePointService));
		if (sharePointService == null)
		{
			throw new InvalidOperationException();
		}
		RaiseEvent(MethodInvokingEvent, this, EventArgs.Empty);
		OnMethodInvoking(EventArgs.Empty);
		sharePointService.LogToHistoryList(base.WorkflowInstanceId, EventId, UserId, Duration, HistoryOutcome, HistoryDescription, OtherData);
		return ActivityExecutionStatus.Closed;
	}

	/// <summary>Initializes a new instance of the LogToHistoryListActivity class.</summary>
	public LogToHistoryListActivity()
	{
	}
}
