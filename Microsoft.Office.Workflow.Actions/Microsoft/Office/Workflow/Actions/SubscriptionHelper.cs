using System;
using System.Collections.Generic;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.Runtime;

namespace Microsoft.Office.Workflow.Actions;

internal class SubscriptionHelper
{
	private SubscriptionHelper()
	{
	}

	internal static Guid CreateExternalEventSubscription(ActivityExecutionContext context, Guid worklfowInstanceId, Type interfaceType, string eventName, string correlationTokenName, Guid correlationValue, out WorkflowQueue queue)
	{
		return CreateExternalEventSubscription(context, worklfowInstanceId, interfaceType, eventName, new string[1] { correlationTokenName }, new object[1] { correlationValue }, out queue);
	}

	internal static Guid CreateExternalEventSubscription(ActivityExecutionContext context, Guid workflowInstanceId, Type interfaceType, string eventName, string[] correlationTokenNames, object[] correlationValues, out WorkflowQueue queue)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		List<CorrelationProperty> list = new List<CorrelationProperty>();
		for (int i = 0; i < correlationTokenNames.Length; i++)
		{
			list.Add(new CorrelationProperty(correlationTokenNames[i], correlationValues[i]));
		}
		EventQueueName queueName = new EventQueueName(interfaceType, eventName, list);
		if (!service.Exists(queueName))
		{
			queue = service.CreateWorkflowQueue(queueName, transactional: true);
		}
		else
		{
			queue = service.GetWorkflowQueue(queueName);
		}
		MessageEventSubscription messageEventSubscription = new MessageEventSubscription(queueName, workflowInstanceId);
		messageEventSubscription.InterfaceType = interfaceType;
		messageEventSubscription.MethodName = eventName;
		WorkflowSubscriptionService workflowSubscriptionService = (WorkflowSubscriptionService)context.GetService(typeof(WorkflowSubscriptionService));
		if (workflowSubscriptionService != null)
		{
			if (correlationValues != null)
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

	internal static void DeleteExternalEventSubscription(ActivityExecutionContext context, IActivityEventListener<QueueEventArgs> targetActivity, IComparable queueId, Guid subscriptionId)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		if (service.Exists(queueId))
		{
			WorkflowQueue workflowQueue = service.GetWorkflowQueue(queueId);
			workflowQueue.UnregisterForQueueItemAvailable(targetActivity);
			service.DeleteWorkflowQueue(queueId);
		}
		((WorkflowSubscriptionService)context.GetService(typeof(WorkflowSubscriptionService)))?.DeleteSubscription(subscriptionId);
	}
}
