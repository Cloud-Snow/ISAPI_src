using System;
using System.ComponentModel;
using System.ComponentModel.Design.Serialization;
using System.Reflection;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Receives and processes a member of the <see cref="WorkflowDataFieldsCollection" /> class as provided in the <see cref="WorkflowFields" /> property.</summary>
[DesignerSerializer(typeof(RootWorkflowActivityWithDataCodeDomSerializer), typeof(TypeCodeDomSerializer))]
[ToolboxItem(false)]
public class RootWorkflowActivityWithData : SequentialWorkflowActivity
{
	/// <summary>The DependencyProperty object that promotes the WorkflowFields property.</summary>
	public static readonly DependencyProperty WorkflowFieldsProperty = DependencyProperty.Register("WorkflowFields", typeof(WorkflowDataFieldsCollection), typeof(RootWorkflowActivityWithData), new PropertyMetadata(DependencyPropertyOptions.ReadOnly | DependencyPropertyOptions.Metadata, new BrowsableAttribute(browsable: false), new DesignerSerializationVisibilityAttribute(DesignerSerializationVisibility.Content)));

	/// <summary>Contains a collection of the name and value pairs of workflow fields that the workflow activity can use at run time. </summary>
	/// <returns>A collection of WorkflowDataFields.</returns>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Content)]
	public WorkflowDataFieldsCollection WorkflowFields => GetValue(WorkflowFieldsProperty) as WorkflowDataFieldsCollection;

	/// <summary>Initializes a new instance of the RootWorkflowActivityWithData class.</summary>
	public RootWorkflowActivityWithData()
	{
		SetReadOnlyPropertyValue(WorkflowFieldsProperty, new WorkflowDataFieldsCollection(this));
	}

	/// <summary>Called when an exception is raised during the execution of the active workflow instance.</summary>
	/// <returns>The ActivityExecutionStatus that results from an attempt to cancel this instance of the workflow.</returns>
	/// <param name="executionContext">The ActivityExecutionContext that applies to this instance of the workflow.</param>
	/// <param name="exception">The exception that caused this fault.</param>
	protected override ActivityExecutionStatus HandleFault(ActivityExecutionContext executionContext, Exception exception)
	{
		if (executionContext == null)
		{
			throw new ArgumentNullException("executionContext");
		}
		if (exception == null)
		{
			throw new ArgumentNullException("exception");
		}
		string message = "";
		if (Helper.ExceptionDoesNotDisableWorkflow(exception, ref message) || (exception.InnerException != null && Helper.ExceptionDoesNotDisableWorkflow(exception.InnerException, ref message)))
		{
			ISharePointService sharePointService = (ISharePointService)executionContext.GetService(typeof(ISharePointService));
			if (sharePointService == null)
			{
				throw new InvalidOperationException();
			}
			sharePointService.SetState(base.WorkflowInstanceId, 0, 15);
			if (!string.IsNullOrEmpty(message))
			{
				sharePointService.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowError, -1, TimeSpan.MaxValue, "", message, null);
			}
			SetValue(ActivityExecutionContext.CurrentExceptionProperty, null);
			return ActivityExecutionStatus.Closed;
		}
		return base.HandleFault(executionContext, exception);
	}

	protected override void OnActivityExecutionContextLoad(IServiceProvider provider)
	{
		base.OnActivityExecutionContextLoad(provider);
		FieldInfo field;
		if ((field = GetType().GetField("__context")) != null && field.GetValue(this) is WorkflowContext workflowContext)
		{
			workflowContext.WorkflowWebProvider = (IWorkflowWebProvider)provider.GetService(typeof(IWorkflowWebProvider));
		}
	}

	protected override void Dispose(bool disposing)
	{
		base.Dispose(disposing);
		if (!disposing)
		{
			return;
		}
		FieldInfo[] fields = GetType().GetFields();
		FieldInfo[] array = fields;
		foreach (FieldInfo fieldInfo in array)
		{
			if (fieldInfo.GetValue(this) is WorkflowContext workflowContext)
			{
				workflowContext.Dispose();
			}
		}
	}
}
