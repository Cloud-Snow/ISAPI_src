using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Runtime.Remoting.Messaging;
using System.Security.Permissions;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.Runtime;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[ToolboxItem(false)]
public sealed class WSSTask : Activity, IActivityEventListener<QueueEventArgs>
{
	[Browsable(false)]
	private class DueDateEventArgs : EventArgs
	{
		internal DateTime DueDate;

		internal DueDateEventArgs(DateTime dueDate)
		{
			DueDate = dueDate;
		}
	}

	private static DependencyProperty IsTaskCompletedProperty = DependencyProperty.Register("IsTaskCompleted", typeof(TaskCompleteCheck), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private static DependencyProperty IsChangeAllowedProperty = DependencyProperty.Register("IsChangeAllowed", typeof(ChangeAllowedCheck), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private static DependencyProperty OnTaskDeletedProperty = DependencyProperty.Register("OnTaskDeleted", typeof(TaskDeleteCheck), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private static DependencyProperty GetCreationPropertiesProperty = DependencyProperty.Register("GetCreationProperties", typeof(GetCreationPropertiesCall), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private static DependencyProperty DeleteOnCompleteProperty = DependencyProperty.Register("DeleteOnComplete", typeof(bool), typeof(WSSTask), new PropertyMetadata(false));

	private static DependencyProperty GetTaskTimeoutEmailProperty = DependencyProperty.Register("GetTaskTimeoutEmail", typeof(TimeoutMailCallback), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private static DependencyProperty OnTaskCancelledProperty = DependencyProperty.Register("OnTaskCancelled", typeof(TaskCancelledCheck), typeof(WSSTask), new PropertyMetadata(DependencyPropertyOptions.DelegateProperty));

	private Guid m_taskId;

	private SPWorkflowTaskProperties m_creationProperties;

	private string m_executor = string.Empty;

	private string m_outcome;

	private string m_reason;

	private SPWorkflowTaskProperties m_afterProperties = new SPWorkflowTaskProperties();

	private SPWorkflowTaskProperties m_beforeProperties = new SPWorkflowTaskProperties();

	private bool m_fGotDelete;

	private bool m_fGotChanged;

	private bool m_fDoneWaiting;

	private Guid m_taskChangedSubscriptionId;

	private Guid m_taskDeletedSubscriptionId;

	private Guid m_taskTimeoutSubscriptionId = Guid.Empty;

	private DateTime m_taskTimeout;

	private DateTime m_nextTaskEmail;

	private Hashtable m_unwantedProperties;

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public TimeoutMailCallback GetTaskTimeoutEmail
	{
		get
		{
			return (TimeoutMailCallback)GetValue(GetTaskTimeoutEmailProperty);
		}
		set
		{
			SetValue(GetTaskTimeoutEmailProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public TaskCompleteCheck IsTaskCompleted
	{
		get
		{
			return (TaskCompleteCheck)GetValue(IsTaskCompletedProperty);
		}
		set
		{
			SetValue(IsTaskCompletedProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public ChangeAllowedCheck IsChangeAllowed
	{
		get
		{
			return (ChangeAllowedCheck)GetValue(IsChangeAllowedProperty);
		}
		set
		{
			SetValue(IsChangeAllowedProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public TaskDeleteCheck OnTaskDeleted
	{
		get
		{
			return (TaskDeleteCheck)GetValue(OnTaskDeletedProperty);
		}
		set
		{
			SetValue(OnTaskDeletedProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public GetCreationPropertiesCall GetCreationProperties
	{
		get
		{
			return (GetCreationPropertiesCall)GetValue(GetCreationPropertiesProperty);
		}
		set
		{
			SetValue(GetCreationPropertiesProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public bool DeleteOnComplete
	{
		get
		{
			return (bool)GetValue(DeleteOnCompleteProperty);
		}
		set
		{
			SetValue(DeleteOnCompleteProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[ValidationOption(ValidationOption.Optional)]
	public TaskCancelledCheck OnTaskCancelled
	{
		get
		{
			return (TaskCancelledCheck)GetValue(OnTaskCancelledProperty);
		}
		set
		{
			SetValue(OnTaskCancelledProperty, value);
		}
	}

	private void UpdateDueDate(ActivityExecutionContext context, DateTime duedate)
	{
		if (base.ExecutionStatus != ActivityExecutionStatus.Executing || m_taskTimeout == duedate)
		{
			return;
		}
		if (context == null)
		{
			Invoke((EventHandler<EventArgs>)RecastUpdateTimers, (EventArgs)new DueDateEventArgs(duedate));
			return;
		}
		DeleteTimeoutEventSubscription(context, m_taskTimeoutSubscriptionId);
		m_taskTimeout = duedate;
		WorkflowQueue queue = null;
		if (duedate > DateTime.MinValue)
		{
			m_nextTaskEmail = duedate.ToUniversalTime();
			m_taskTimeoutSubscriptionId = Guid.NewGuid();
			CreateTaskTimeoutEventSubscription(context, m_taskTimeoutSubscriptionId, out queue);
		}
	}

	private void RecastUpdateTimers(object sender, EventArgs eventArgs)
	{
		if (sender is ActivityExecutionContext context)
		{
			UpdateDueDate(context, ((DueDateEventArgs)eventArgs).DueDate);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public void UpdateTaskProperties(ActivityExecutionContext context, SPWorkflowTaskProperties newProps)
	{
		if (newProps == null)
		{
			throw new ArgumentNullException("newProps");
		}
		bool flag = newProps.DueDate != m_creationProperties.DueDate;
		foreach (DictionaryEntry extendedProperty in newProps.ExtendedProperties)
		{
			if (!m_unwantedProperties.ContainsKey(extendedProperty.Key))
			{
				m_creationProperties.ExtendedProperties[extendedProperty.Key] = extendedProperty.Value;
			}
		}
		if (flag)
		{
			if (newProps.DueDate == DateTime.MinValue && m_creationProperties.ExtendedProperties.ContainsKey(SPBuiltInFieldId.TaskDueDate))
			{
				m_creationProperties.ExtendedProperties.Remove(SPBuiltInFieldId.TaskDueDate);
			}
			UpdateDueDate(context, m_creationProperties.DueDate);
		}
	}

	public WSSTask()
		: base("WSSTask")
	{
		m_unwantedProperties = new Hashtable();
		m_unwantedProperties["WorkflowVersion"] = true;
		m_unwantedProperties[SPBuiltInFieldId.WorkflowVersion] = true;
		m_unwantedProperties["ID"] = true;
		m_unwantedProperties[SPBuiltInFieldId.ID] = true;
		m_unwantedProperties["GUID"] = true;
		m_unwantedProperties[SPBuiltInFieldId.GUID] = true;
	}

	private void GetTaskProperties(ActivityExecutionContext aec)
	{
		m_fGotDelete = false;
		m_fGotChanged = false;
		m_fDoneWaiting = false;
		m_taskId = Guid.NewGuid();
		m_creationProperties = GetCreationProperties(aec, m_taskId);
		m_taskTimeout = ((m_creationProperties.DueDate == DateTime.MinValue) ? DateTime.MinValue : m_creationProperties.DueDate);
		m_nextTaskEmail = m_taskTimeout.ToUniversalTime();
	}

	private void OnMyTaskChanged(object sender, ExternalDataEventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		m_taskId = e2.taskId;
		m_executor = e2.executor;
		m_beforeProperties = e2.beforeProperties;
		m_afterProperties = e2.afterProperties;
		m_fGotChanged = true;
	}

	private void OnMyTaskDeleted(object sender, ExternalDataEventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		m_taskId = e2.taskId;
		m_executor = e2.executor;
		m_beforeProperties = e2.beforeProperties;
		m_afterProperties = e2.afterProperties;
		m_fGotDelete = true;
	}

	private void OnMyTaskCompleted(object sender, EventArgs e)
	{
	}

	private bool NeedRollback(object sender)
	{
		ChangeAllowedCheck isChangeAllowed = IsChangeAllowed;
		if (m_fGotDelete || isChangeAllowed == null)
		{
			return false;
		}
		return !isChangeAllowed(sender, m_taskId, m_beforeProperties, m_afterProperties, m_executor, out m_reason);
	}

	private bool ShouldDelete()
	{
		return DeleteOnComplete;
	}

	protected override ActivityExecutionStatus Cancel(ActivityExecutionContext executionContext)
	{
		TaskCancelledCheck onTaskCancelled = OnTaskCancelled;
		string outcome = "";
		if (executionContext == null)
		{
			throw new ArgumentNullException("executionContext");
		}
		if (onTaskCancelled == null || onTaskCancelled(executionContext, m_taskId, m_creationProperties, out outcome))
		{
			ITaskService service = executionContext.GetService<ITaskService>();
			service.CompleteTask(m_taskId, outcome);
		}
		return base.Cancel(executionContext);
	}

	protected sealed override ActivityExecutionStatus Execute(ActivityExecutionContext executionContext)
	{
		if (executionContext == null)
		{
			throw new InvalidOperationException("executionContext");
		}
		GetTaskProperties(executionContext);
		WorkflowQueue queue = null;
		WorkflowQueue queue2 = null;
		WorkflowQueue queue3 = null;
		m_taskChangedSubscriptionId = CreateExternalEventSubscription(executionContext, "OnTaskChanged", out queue);
		m_taskDeletedSubscriptionId = CreateExternalEventSubscription(executionContext, "OnTaskDeleted", out queue2);
		if (m_taskTimeout > DateTime.MinValue)
		{
			m_taskTimeoutSubscriptionId = Guid.NewGuid();
			CreateTaskTimeoutEventSubscription(executionContext, m_taskTimeoutSubscriptionId, out queue3);
		}
		if (!(executionContext.GetService(typeof(ITaskService)) is ITaskService taskService))
		{
			throw new ArgumentNullException("taskService");
		}
		taskService.CreateTask(m_taskId, m_creationProperties, null);
		queue.RegisterForQueueItemAvailable(this);
		queue2.RegisterForQueueItemAvailable(this);
		return ActivityExecutionStatus.Executing;
	}

	void IActivityEventListener<QueueEventArgs>.OnEvent(object sender, QueueEventArgs e)
	{
		bool flag = false;
		bool flag2 = false;
		ActivityExecutionContext activityExecutionContext = (ActivityExecutionContext)sender;
		if (activityExecutionContext == null)
		{
			throw new ArgumentNullException("sender");
		}
		WSSTask wSSTask = activityExecutionContext.Activity as WSSTask;
		if (wSSTask.ExecutionStatus != ActivityExecutionStatus.Executing)
		{
			return;
		}
		WorkflowQueuingService service = activityExecutionContext.GetService<WorkflowQueuingService>();
		if (e == null)
		{
			return;
		}
		if (object.Equals(e.QueueName, m_taskTimeoutSubscriptionId))
		{
			SPWeb web = null;
			string body = null;
			StringDictionary headers = null;
			if (TaskTimeoutEmailFunc(m_taskId, m_creationProperties, out web, out headers, out body) && headers != null)
			{
				if (headers["subject"] == null)
				{
					headers["subject"] = string.Empty;
				}
				if (string.IsNullOrEmpty(body))
				{
					body = " ";
				}
				SPUtility.SendEmail(web, headers, body);
			}
			m_nextTaskEmail = DateTime.Now.ToUniversalTime() + new TimeSpan(7, 0, 0, 0);
			flag = true;
		}
		else
		{
			EventQueueName eventQueueName = e.QueueName as EventQueueName;
			WorkflowQueue workflowQueue = service.GetWorkflowQueue(eventQueueName);
			if (eventQueueName.MethodName.Equals("OnTaskChanged"))
			{
				if (workflowQueue.Dequeue() is IMethodMessage methodMessage)
				{
					flag2 = true;
					if (methodMessage.ArgCount == 2)
					{
						object[] args = methodMessage.Args;
						OnMyTaskChanged(args[0], args[1] as ExternalDataEventArgs);
					}
				}
			}
			else if (eventQueueName.MethodName.Equals("OnTaskDeleted") && workflowQueue.Dequeue() is IMethodMessage methodMessage2)
			{
				flag2 = true;
				if (methodMessage2.ArgCount == 2)
				{
					object[] args2 = methodMessage2.Args;
					OnMyTaskDeleted(args2[0], args2[1] as ExternalDataEventArgs);
				}
			}
		}
		if (flag2 && NeedRollback(sender))
		{
			if (!(activityExecutionContext.GetService(typeof(ITaskService)) is ITaskService taskService))
			{
				throw new ArgumentNullException("taskService");
			}
			taskService.RollbackTask(m_taskId, m_reason);
		}
		else if (flag2)
		{
			UpdateTaskProperties(activityExecutionContext, m_afterProperties);
			if (m_fGotDelete)
			{
				OnTaskDeleted(sender, m_taskId, m_creationProperties, m_executor);
				m_fDoneWaiting = true;
			}
			if (m_fGotChanged)
			{
				m_fDoneWaiting = IsTaskCompleted(sender, m_taskId, m_creationProperties, m_afterProperties.ExtendedProperties, m_executor, out m_outcome);
			}
		}
		if (flag)
		{
			UpdateDueDate(activityExecutionContext, m_nextTaskEmail.ToLocalTime());
		}
		if (m_fDoneWaiting)
		{
			ITaskService service2 = activityExecutionContext.GetService<ITaskService>();
			if (m_fDoneWaiting)
			{
				ProcessTaskCompletion(service2);
			}
			service.DeleteWorkflowQueue(e.QueueName);
			List<CorrelationProperty> list = new List<CorrelationProperty>();
			list.Add(new CorrelationProperty("taskId", m_taskId));
			new EventQueueName(typeof(ITaskService), "OnTaskChanged", list);
			DeleteExternalEventSubscription(activityExecutionContext, e.QueueName, m_taskChangedSubscriptionId);
			new EventQueueName(typeof(ITaskService), "OnTaskDeleted", list);
			DeleteExternalEventSubscription(activityExecutionContext, e.QueueName, m_taskDeletedSubscriptionId);
			if (m_taskTimeoutSubscriptionId != Guid.Empty)
			{
				DeleteTimeoutEventSubscription(activityExecutionContext, m_taskTimeoutSubscriptionId);
				m_taskTimeoutSubscriptionId = Guid.Empty;
			}
			activityExecutionContext.CloseActivity();
		}
		m_fGotDelete = false;
		m_fGotChanged = false;
		m_fDoneWaiting = false;
	}

	private bool TaskTimeoutEmailFunc(Guid taskId, SPWorkflowTaskProperties props, out SPWeb web, out StringDictionary headers, out string body)
	{
		web = null;
		body = null;
		headers = null;
		return GetTaskTimeoutEmail?.Invoke(taskId, props, out web, out headers, out body) ?? false;
	}

	private void ProcessTaskCompletion(ITaskService taskService)
	{
		if (!m_fGotDelete)
		{
			if (ShouldDelete())
			{
				taskService.DeleteTask(m_taskId);
			}
			else
			{
				taskService.CompleteTask(m_taskId, m_outcome);
			}
		}
	}

	private void CreateTaskTimeoutEventSubscription(ActivityExecutionContext context, Guid queueId, out WorkflowQueue queue)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		TimerEventSubscription item = new TimerEventSubscription(queueId, base.WorkflowInstanceId, m_nextTaskEmail);
		queue = service.CreateWorkflowQueue(queueId, transactional: false);
		queue.RegisterForQueueItemAvailable(this, base.QualifiedName);
		Activity activity = this;
		while (activity.Parent != null)
		{
			activity = activity.Parent;
		}
		TimerEventSubscriptionCollection timerEventSubscriptionCollection = (TimerEventSubscriptionCollection)activity.GetValue(TimerEventSubscriptionCollection.TimerCollectionProperty);
		timerEventSubscriptionCollection.Add(item);
	}

	private Guid CreateExternalEventSubscription(ActivityExecutionContext context, string eventName, out WorkflowQueue queue)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		List<CorrelationProperty> list = new List<CorrelationProperty>();
		list.Add(new CorrelationProperty("taskId", m_taskId));
		EventQueueName queueName = new EventQueueName(typeof(ITaskService), eventName, list);
		if (!service.Exists(queueName))
		{
			queue = service.CreateWorkflowQueue(queueName, transactional: true);
		}
		else
		{
			queue = service.GetWorkflowQueue(queueName);
		}
		MessageEventSubscription messageEventSubscription = new MessageEventSubscription(queueName, base.WorkflowInstanceId);
		messageEventSubscription.InterfaceType = typeof(ITaskService);
		messageEventSubscription.MethodName = eventName;
		WorkflowSubscriptionService workflowSubscriptionService = (WorkflowSubscriptionService)context.GetService(typeof(WorkflowSubscriptionService));
		if (workflowSubscriptionService != null)
		{
			if (list != null)
			{
				foreach (CorrelationProperty item in list)
				{
					messageEventSubscription.CorrelationProperties.Add(item);
				}
			}
			workflowSubscriptionService.CreateSubscription(messageEventSubscription);
		}
		return messageEventSubscription.SubscriptionId;
	}

	private void DeleteExternalEventSubscription(ActivityExecutionContext context, IComparable queueId, Guid subscriptionId)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		if (service.Exists(queueId))
		{
			WorkflowQueue workflowQueue = service.GetWorkflowQueue(queueId);
			workflowQueue.UnregisterForQueueItemAvailable(this);
			service.DeleteWorkflowQueue(queueId);
		}
		((WorkflowSubscriptionService)context.GetService(typeof(WorkflowSubscriptionService)))?.DeleteSubscription(subscriptionId);
	}

	private void DeleteTimeoutEventSubscription(ActivityExecutionContext context, Guid subscriptionId)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		WorkflowQueue workflowQueue = null;
		try
		{
			workflowQueue = service.GetWorkflowQueue(subscriptionId);
		}
		catch
		{
		}
		if (workflowQueue != null && workflowQueue.Count != 0)
		{
			workflowQueue.Dequeue();
		}
		Activity activity = this;
		while (activity.Parent != null)
		{
			activity = activity.Parent;
		}
		TimerEventSubscriptionCollection timerEventSubscriptionCollection = (TimerEventSubscriptionCollection)activity.GetValue(TimerEventSubscriptionCollection.TimerCollectionProperty);
		timerEventSubscriptionCollection.Remove(subscriptionId);
		if (workflowQueue != null)
		{
			workflowQueue.UnregisterForQueueItemAvailable(this);
			service.DeleteWorkflowQueue(subscriptionId);
		}
	}
}
