using System;
using System.Collections.Generic;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.Runtime;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskDescendantValidator))]
public class WaitForItemDeleted : Activity, IActivityEventListener<QueueEventArgs>
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(WaitForItemDeleted));

	private static DependencyProperty ListGuidProperty = DependencyProperty.Register("ListGuid", typeof(Guid), typeof(WaitForItemDeleted));

	private static DependencyProperty CorrelationGuidProperty = DependencyProperty.Register("CorrelationGuid", typeof(Guid), typeof(WaitForItemDeleted));

	private static DependencyProperty ItemIdProperty = DependencyProperty.Register("ItemId", typeof(int), typeof(WaitForItemDeleted));

	private static DependencyProperty DeletedSubscriptionGuidProperty = DependencyProperty.Register("DeletedSubscriptionGuid", typeof(Guid), typeof(WaitForItemDeleted));

	[SRDescription(SR.Ids.ContextDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public WorkflowContext __Context
	{
		get
		{
			return (WorkflowContext)GetValue(__ContextProperty);
		}
		set
		{
			SetValue(__ContextProperty, value);
		}
	}

	private Guid ListGuid
	{
		get
		{
			return (Guid)GetValue(ListGuidProperty);
		}
		set
		{
			SetValue(ListGuidProperty, value);
		}
	}

	private Guid CorrelationGuid
	{
		get
		{
			return (Guid)GetValue(CorrelationGuidProperty);
		}
		set
		{
			SetValue(CorrelationGuidProperty, value);
		}
	}

	private int ItemId
	{
		get
		{
			return (int)GetValue(ItemIdProperty);
		}
		set
		{
			SetValue(ItemIdProperty, value);
		}
	}

	private Guid DeletedSubscriptionGuid
	{
		get
		{
			return (Guid)GetValue(DeletedSubscriptionGuidProperty);
		}
		set
		{
			SetValue(DeletedSubscriptionGuidProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		for (Activity activity = this; activity != null; activity = activity.Parent)
		{
			if (activity is OfficeTask officeTask && officeTask.ItemId.Id != 0)
			{
				ListGuid = Helper.GetListGuid(__Context, officeTask.ListId);
				SPList sPList = __Context.Web.Lists[ListGuid];
				if (sPList.HasExternalDataSource)
				{
					return ActivityExecutionStatus.Executing;
				}
				ItemId = officeTask.ItemId.Id;
				IListItemService service = context.GetService<IListItemService>();
				SPListItem listItem = __Context.GetListItem(sPList, ItemId);
				if (sPList.Fields.Contains(SPBuiltInFieldId.GUID))
				{
					CorrelationGuid = new Guid((string)listItem[SPBuiltInFieldId.GUID]);
				}
				else
				{
					CorrelationGuid = Guid.NewGuid();
				}
				DeletedSubscriptionGuid = SubscriptionHelper.CreateExternalEventSubscription(context, base.WorkflowInstanceId, typeof(IListItemService), "OnItemDeleted", new string[3] { "id", "listId", "itemId" }, new object[3] { CorrelationGuid, ListGuid, ItemId }, out var queue);
				service.InitializeForEvent(CorrelationGuid, ListGuid, ItemId);
				queue.RegisterForQueueItemAvailable(this);
				break;
			}
		}
		return ActivityExecutionStatus.Executing;
	}

	void IActivityEventListener<QueueEventArgs>.OnEvent(object sender, QueueEventArgs qea)
	{
		ActivityExecutionContext activityExecutionContext = sender as ActivityExecutionContext;
		string[] array = new string[3] { "id", "listId", "itemId" };
		object[] array2 = new object[3] { CorrelationGuid, ListGuid, ItemId };
		List<CorrelationProperty> list = new List<CorrelationProperty>();
		for (int i = 0; i < array.Length; i++)
		{
			list.Add(new CorrelationProperty(array[i], array2[i]));
		}
		EventQueueName queueId = new EventQueueName(typeof(IListItemService), "OnItemDeleted", list);
		SubscriptionHelper.DeleteExternalEventSubscription(activityExecutionContext, this, queueId, DeletedSubscriptionGuid);
		activityExecutionContext.CloseActivity();
	}
}
