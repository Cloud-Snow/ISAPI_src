using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.Remoting.Messaging;
using System.Security.Permissions;
using System.Text;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.Runtime;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Workflow.Utility;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;
using Microsoft.SharePoint.WorkflowUtil;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(OfficeTaskValidator))]
[Designer(typeof(OfficeTaskDesigner))]
[SRDescription(SR.Ids.OfficeTaskDescription)]
[Serializable]
public class OfficeTask : CompositeActivity, IActivityEventListener<QueueEventArgs>, ISPActivityDetailsSerializable
{
	[Serializable]
	private class DueDateEventArgs : EventArgs
	{
		internal DateTime DueDate;

		internal OneTaskProperties CurrentTask;

		internal DueDateEventArgs(OneTaskProperties currentTask, DateTime dueDate)
		{
			CurrentTask = currentTask;
			DueDate = dueDate;
		}
	}

	[Serializable]
	private class AssignmentChangeEventArgs : EventArgs
	{
		private Guid _guid;

		private Contact _newUser;

		internal Guid InternalGuid => _guid;

		internal Contact NewUser => _newUser;

		internal AssignmentChangeEventArgs(Guid guid, Contact newUser)
		{
			_guid = guid;
			_newUser = newUser;
		}
	}

	[Serializable]
	internal class TaskDoEventArgs : EventArgs
	{
		private OneTaskProperties _taskToDo;

		internal OneTaskProperties TaskToDo => _taskToDo;

		internal TaskDoEventArgs(OneTaskProperties taskToDo)
		{
			_taskToDo = taskToDo;
		}
	}

	private delegate void TaskBehaviorMethod(OneTaskProperties properties, Contact contact, string newDescription, object newDueDate);

	[Serializable]
	internal abstract class BaseActivityListener : IActivityEventListener<ActivityExecutionStatusChangedEventArgs>, IDisposable
	{
		private OfficeTask _parent;

		protected OfficeTask Parent => _parent;

		internal BaseActivityListener(OfficeTask parent)
		{
			_parent = parent;
		}

		internal abstract void PushParentOfficeTask(ActivityExecutionContext context);

		void IActivityEventListener<ActivityExecutionStatusChangedEventArgs>.OnEvent(object sender, ActivityExecutionStatusChangedEventArgs e)
		{
			if (e == null)
			{
				throw new ArgumentNullException("e");
			}
			ActivityExecutionContext activityExecutionContext = (ActivityExecutionContext)sender;
			ActivityExecutionContextManager executionContextManager = activityExecutionContext.ExecutionContextManager;
			ActivityExecutionContext executionContext = executionContextManager.GetExecutionContext(e.Activity);
			executionContextManager.CompleteExecutionContext(executionContext);
			Parent.ExecutionGuids.Remove(executionContext.ContextGuid);
			if (activityExecutionContext.Activity.ExecutionStatus == ActivityExecutionStatus.Executing)
			{
				PushParentOfficeTask(activityExecutionContext);
			}
		}

		void IDisposable.Dispose()
		{
			GC.SuppressFinalize(this);
		}
	}

	[Serializable]
	internal class OnTaskProcessStartedListener : BaseActivityListener
	{
		internal OnTaskProcessStartedListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			base.Parent.FinishStartingApprovalWithCatch(context);
		}
	}

	[Serializable]
	internal class OnTaskProcessPendingListener : BaseActivityListener
	{
		internal OnTaskProcessPendingListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
		}
	}

	[Serializable]
	internal class OnTaskProcessCompletedListener : BaseActivityListener
	{
		internal OnTaskProcessCompletedListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			base.Parent.FinalCompleteWithCatch(context);
		}
	}

	[Serializable]
	internal class OnTaskProcessCanceledListener : BaseActivityListener
	{
		internal OnTaskProcessCanceledListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			base.Parent.FinalCompleteWithCatch(context);
		}
	}

	[Serializable]
	internal class OnTaskAssigningListener : BaseActivityListener
	{
		private OneTaskProperties _currentTask;

		internal OnTaskAssigningListener(OfficeTask parent, OneTaskProperties currentTask)
			: base(parent)
		{
			_currentTask = currentTask;
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			ITaskService taskInterface = (ITaskService)context.GetService(typeof(ITaskService));
			base.Parent.FinishAssignOneTaskWithCatch(_currentTask, context, taskInterface);
		}
	}

	[Serializable]
	internal class OnTaskPendingListener : BaseActivityListener
	{
		internal OnTaskPendingListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
		}
	}

	[Serializable]
	internal class OnTaskCompletedListener : BaseActivityListener
	{
		private OneTaskProperties _currentTask;

		internal OnTaskCompletedListener(OfficeTask parent, OneTaskProperties currentTask)
			: base(parent)
		{
			_currentTask = currentTask;
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			ITaskService taskInterface = (ITaskService)context.GetService(typeof(ITaskService));
			base.Parent.FinishCompletingOneTaskWithCatch(_currentTask, context, taskInterface);
		}
	}

	[Serializable]
	internal class CheckExitConditionsListener : BaseActivityListener
	{
		private OneTaskProperties _currentTask;

		internal CheckExitConditionsListener(OfficeTask parent, OneTaskProperties currentTask)
			: base(parent)
		{
			_currentTask = currentTask;
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			ITaskService taskInterface = (ITaskService)context.GetService(typeof(ITaskService));
			base.Parent.DoneCheckingExitConditionsWithCatch(context, taskInterface, _currentTask);
		}
	}

	[Serializable]
	internal class OnTaskExpiredListener : BaseActivityListener
	{
		internal OnTaskExpiredListener(OfficeTask parent)
			: base(parent)
		{
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
		}
	}

	[Serializable]
	internal class OnTaskDeletedListener : BaseActivityListener
	{
		private OneTaskProperties _currentTask;

		internal OnTaskDeletedListener(OfficeTask parent, OneTaskProperties currentTask)
			: base(parent)
		{
			_currentTask = currentTask;
		}

		internal override void PushParentOfficeTask(ActivityExecutionContext context)
		{
			base.Parent.FinishHandlingTaskSubscriptionChangeWithCatch(context, _currentTask);
		}
	}

	private const int ChangeRequestTaskType = 2;

	internal const int MaxTasksAssigned = 2000;

	private const string LayoutsUrlPrefix = "~layouts/";

	private const string WebRelativeLayoutsUrlPrefix = "~siteLayouts/";

	private const string SiteRelativeLayoutsUrlPrefix = "~siteCollectionLayouts/";

	private const string HttpUrlPrefix = "http:";

	private const string HttpsUrlPrefix = "https:";

	private static readonly Guid UpdateReviewersTypeGuid = new Guid("{64AEFD44-FD54-48c1-93C0-86F2F7C71BE5}");

	private static readonly Guid UpdateAllTasksTypeGuid = new Guid("{8AC90EB6-6C4A-469a-8977-8B8368083380}");

	private static readonly Guid CancelApprovalTypeGuid = new Guid("{A938EABE-8DB1-45b9-87CB-B930728AFE10}");

	private static DependencyProperty TaskPropertiesProperty = DependencyProperty.Register("TaskProperties", typeof(List<OneTaskProperties>), typeof(OfficeTask));

	private static DependencyProperty AssignmentsProperty = DependencyProperty.Register("Assignments", typeof(StageContainer), typeof(OfficeTask));

	private static DependencyProperty ApprovalCompletedStartedProperty = DependencyProperty.Register("ApprovalCompletedStarted", typeof(bool), typeof(OfficeTask));

	private static DependencyProperty ExecutionGuidsProperty = DependencyProperty.Register("ExecutionGuids", typeof(List<Guid>), typeof(OfficeTask));

	private static DependencyProperty CancelApprovalModificationProperty = DependencyProperty.Register("CancelApprovalModification", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty UpdateReviewersModificationProperty = DependencyProperty.Register("UpdateReviewersModification", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty UpdateAllTasksModificationProperty = DependencyProperty.Register("UpdateAllTasksModification", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty CancelApprovalSubscriptionProperty = DependencyProperty.Register("CancelApprovalSubscription", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty UpdateReviewersSubscriptionProperty = DependencyProperty.Register("UpdateReviewersSubscription", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty UpdateAllTasksSubscriptionProperty = DependencyProperty.Register("UpdateAllTasksSubscription", typeof(Guid), typeof(OfficeTask));

	private static DependencyProperty CompletedOverdueRepeatCountProperty = DependencyProperty.Register("CompletedOverdueRepeatCount", typeof(double), typeof(OfficeTask));

	[NonSerialized]
	private SPListItem theItem;

	[NonSerialized]
	private SPList theList;

	[NonSerialized]
	private string _itemLinkValue;

	private string m_externalUrlOfItem;

	public static DependencyProperty ContentTypeIdProperty = DependencyProperty.Register("ContentTypeId", typeof(string), typeof(OfficeTask));

	public static DependencyProperty AssignedToProperty = DependencyProperty.Register("AssignedTo", typeof(string), typeof(OfficeTask));

	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(OfficeTask));

	public static DependencyProperty ItemIdProperty = DependencyProperty.Register("ItemId", typeof(SPItemKey), typeof(OfficeTask));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(OfficeTask));

	public static DependencyProperty CCProperty = DependencyProperty.Register("CC", typeof(ArrayList), typeof(OfficeTask));

	[NonSerialized]
	private string m_ccList;

	public static DependencyProperty SubjectProperty = DependencyProperty.Register("Subject", typeof(string), typeof(OfficeTask));

	public static DependencyProperty CommentsProperty = DependencyProperty.Register("Comments", typeof(string), typeof(OfficeTask));

	public static DependencyProperty DurationProperty = DependencyProperty.Register("Duration", typeof(double), typeof(OfficeTask));

	public static DependencyProperty DurationUnitProperty = DependencyProperty.Register("DurationUnit", typeof(DurationUnit), typeof(OfficeTask));

	public static DependencyProperty ExpandGroupsProperty = DependencyProperty.Register("ExpandGroups", typeof(bool), typeof(OfficeTask));

	public static DependencyProperty OverdueRepeatProperty = DependencyProperty.Register("OverdueRepeat", typeof(OverdueRepeat), typeof(OfficeTask));

	public static DependencyProperty OverdueRepeatTimesProperty = DependencyProperty.Register("OverdueRepeatTimes", typeof(double), typeof(OfficeTask));

	private static DependencyProperty AllowChangeRequestProperty = DependencyProperty.Register("AllowChangeRequest", typeof(bool), typeof(OfficeTask));

	private static DependencyProperty TaskProcessWasCanceledProperty = DependencyProperty.Register("TaskProcessWasCanceled", typeof(bool), typeof(OfficeTask));

	private static DependencyProperty AllowReassignProperty = DependencyProperty.Register("AllowReassign", typeof(bool), typeof(OfficeTask));

	public static DependencyProperty SendDefaultTaskNotificationsProperty = DependencyProperty.Register("SendDefaultTaskNotifications", typeof(bool), typeof(OfficeTask));

	private static DependencyProperty AssignedTaskCountProperty = DependencyProperty.Register("AssignedTaskCount", typeof(int), typeof(OfficeTask));

	private static DependencyProperty CompletedTaskCountProperty = DependencyProperty.Register("CompletedTaskCount", typeof(int), typeof(OfficeTask));

	private static DependencyProperty TaskBehaviorCountProperty = DependencyProperty.Register("TaskBehaviorCount", typeof(int), typeof(OfficeTask));

	private static DependencyProperty ConsolidatedCommentsProperty = DependencyProperty.Register("ConsolidatedComments", typeof(string), typeof(OfficeTask));

	public static DependencyProperty DueDateProperty = DependencyProperty.Register("DueDate", typeof(DateTime), typeof(OfficeTask));

	private static DependencyProperty DeletedTaskCountProperty = DependencyProperty.Register("DeletedTaskCount", typeof(int), typeof(OfficeTask));

	public static DependencyProperty TaskDeletedOutcomeProperty = DependencyProperty.Register("TaskDeletedOutcome", typeof(string), typeof(OfficeTask));

	public static DependencyProperty __ActivationPropertiesProperty = DependencyProperty.Register("__ActivationProperties", typeof(SPWorkflowActivationProperties), typeof(OfficeTask));

	public static DependencyProperty TaskProcessNameProperty = DependencyProperty.Register("TaskProcessName", typeof(string), typeof(OfficeTask));

	public static DependencyProperty TaskProcessOwnerProperty = DependencyProperty.Register("TaskProcessOwner", typeof(string), typeof(OfficeTask));

	public static DependencyProperty DeleteTasksOnCompleteProperty = DependencyProperty.Register("DeleteTasksOnComplete", typeof(bool), typeof(OfficeTask));

	public static DependencyProperty OutcomesProperty = DependencyProperty.Register("Outcomes", typeof(string), typeof(OfficeTask));

	public static DependencyProperty PermissionSetProperty = DependencyProperty.Register("PermissionSet", typeof(OfficeTaskPermissionSet), typeof(OfficeTask));

	private static DependencyProperty TaskResultsProperty = DependencyProperty.Register("TaskResults", typeof(Hashtable), typeof(OfficeTask));

	[NonSerialized]
	private SPFieldCollection m_webFields;

	[NonSerialized]
	private SPFieldCollection m_ctFields;

	[NonSerialized]
	private SPFieldLinkCollection m_ctFieldLinks;

	[NonSerialized]
	private int closeCount;

	[NonSerialized]
	private SPContentType m_ct;

	private List<OneTaskProperties> TaskProperties
	{
		get
		{
			List<OneTaskProperties> list = (List<OneTaskProperties>)GetValue(TaskPropertiesProperty);
			if (list == null)
			{
				list = new List<OneTaskProperties>();
				SetValue(TaskPropertiesProperty, list);
			}
			return list;
		}
	}

	protected StageContainer Assignments
	{
		get
		{
			StageContainer stageContainer = (StageContainer)GetValue(AssignmentsProperty);
			if (stageContainer == null)
			{
				stageContainer = new StageContainer();
			}
			return stageContainer;
		}
		set
		{
			SetValue(AssignmentsProperty, value);
		}
	}

	private bool ApprovalCompletedStarted
	{
		get
		{
			return (bool)GetValue(ApprovalCompletedStartedProperty);
		}
		set
		{
			SetValue(ApprovalCompletedStartedProperty, value);
		}
	}

	internal List<Guid> ExecutionGuids
	{
		get
		{
			List<Guid> list = (List<Guid>)GetValue(ExecutionGuidsProperty);
			if (list == null)
			{
				list = new List<Guid>();
				SetValue(ExecutionGuidsProperty, list);
			}
			return list;
		}
	}

	private Guid CancelApprovalModification
	{
		get
		{
			return (Guid)GetValue(CancelApprovalModificationProperty);
		}
		set
		{
			SetValue(CancelApprovalModificationProperty, value);
		}
	}

	private Guid UpdateReviewersModification
	{
		get
		{
			return (Guid)GetValue(UpdateReviewersModificationProperty);
		}
		set
		{
			SetValue(UpdateReviewersModificationProperty, value);
		}
	}

	private Guid UpdateAllTasksModification
	{
		get
		{
			return (Guid)GetValue(UpdateAllTasksModificationProperty);
		}
		set
		{
			SetValue(UpdateAllTasksModificationProperty, value);
		}
	}

	private Guid CancelApprovalSubscription
	{
		get
		{
			return (Guid)GetValue(CancelApprovalSubscriptionProperty);
		}
		set
		{
			SetValue(CancelApprovalSubscriptionProperty, value);
		}
	}

	private Guid UpdateReviewersSubscription
	{
		get
		{
			return (Guid)GetValue(UpdateReviewersSubscriptionProperty);
		}
		set
		{
			SetValue(UpdateReviewersSubscriptionProperty, value);
		}
	}

	private Guid UpdateAllTasksSubscription
	{
		get
		{
			return (Guid)GetValue(UpdateAllTasksSubscriptionProperty);
		}
		set
		{
			SetValue(UpdateAllTasksSubscriptionProperty, value);
		}
	}

	private double CompletedOverdueRepeatCount
	{
		get
		{
			return (double)GetValue(CompletedOverdueRepeatCountProperty);
		}
		set
		{
			SetValue(CompletedOverdueRepeatCountProperty, value);
		}
	}

	private string ItemName => ItemNameFromItemId(ItemId);

	protected SPListItem Item
	{
		get
		{
			if (theItem == null)
			{
				theItem = GetListItem(ItemId);
			}
			return theItem;
		}
	}

	protected SPList List
	{
		get
		{
			if (theList == null && !string.IsNullOrEmpty(ListId) && __Context != null)
			{
				Guid listGuid = Helper.GetListGuid(__Context, ListId);
				theList = CurrentWeb.Lists[listGuid];
			}
			return theList;
		}
	}

	private string ItemLinkValue
	{
		get
		{
			if (_itemLinkValue == null && List != null && Item != null)
			{
				_itemLinkValue = ItemLinkValueFromItemId(ItemId);
			}
			return _itemLinkValue;
		}
	}

	protected SPWeb CurrentWeb
	{
		get
		{
			if (__Context != null)
			{
				return __Context.Web;
			}
			return null;
		}
	}

	private SPUser CurrentUser
	{
		get
		{
			if (__Context != null)
			{
				return __Context.InitiatorUser;
			}
			return null;
		}
	}

	private string WebRelativeUrlOfItem => WebRelativeUrlOfItemFromItemId(ItemId);

	private string ExternalUrlOfItem
	{
		get
		{
			if (!string.IsNullOrEmpty(m_externalUrlOfItem))
			{
				return m_externalUrlOfItem;
			}
			if (SuperWeb != null)
			{
				try
				{
					if (!SuperWeb.Site.WebApplication.ExternalUrlZone.HasValue)
					{
						return string.Empty;
					}
					string strUrl = SPUrlUtility.CombineUrl(SuperWeb.ServerRelativeUrl, WebRelativeUrlOfItem);
					string uriString = SuperWeb.Site.MakeFullUrl(strUrl);
					SPUrlZone value = SuperWeb.Site.WebApplication.ExternalUrlZone.Value;
					Uri uri = SPFarm.Local.AlternateUrlCollections.RebaseUriWithAlternateUri(new Uri(uriString, UriKind.Absolute), value);
					m_externalUrlOfItem = uri.OriginalString;
				}
				catch (UriFormatException)
				{
					return string.Empty;
				}
				return m_externalUrlOfItem;
			}
			return string.Empty;
		}
	}

	[SRDescription(SR.Ids.ContentTypeIdDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string ContentTypeId
	{
		get
		{
			return (string)GetValue(ContentTypeIdProperty);
		}
		set
		{
			SetValue(ContentTypeIdProperty, value);
		}
	}

	[SRDescription(SR.Ids.AssignedToDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string AssignedTo
	{
		get
		{
			return (string)GetValue(AssignedToProperty);
		}
		set
		{
			SetValue(AssignedToProperty, value);
		}
	}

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

	[SRDescription(SR.Ids.ItemIdDescription)]
	[ValidationOption(ValidationOption.Required)]
	public SPItemKey ItemId
	{
		get
		{
			return (SPItemKey)GetValue(ItemIdProperty);
		}
		set
		{
			SetValue(ItemIdProperty, value);
		}
	}

	[SRDescription(SR.Ids.ListIdDescription)]
	[ValidationOption(ValidationOption.Required)]
	public string ListId
	{
		get
		{
			return (string)GetValue(ListIdProperty);
		}
		set
		{
			SetValue(ListIdProperty, value);
		}
	}

	[SRDescription(SR.Ids.CCDescription)]
	[ValidationOption(ValidationOption.Required)]
	public ArrayList CC
	{
		get
		{
			return (ArrayList)GetValue(CCProperty);
		}
		set
		{
			SetValue(CCProperty, value);
		}
	}

	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string CCList
	{
		get
		{
			if (!string.IsNullOrEmpty(m_ccList))
			{
				return m_ccList;
			}
			ArrayList cC = CC;
			if (cC == null || cC.Count == 0)
			{
				return string.Empty;
			}
			List<string> list = new List<string>();
			foreach (object item2 in cC)
			{
				string text = item2 as string;
				if (!string.IsNullOrEmpty(text))
				{
					string[] array = text.Split(';');
					string[] array2 = array;
					foreach (string item in array2)
					{
						list.Add(item);
					}
				}
			}
			StringBuilder stringBuilder = new StringBuilder();
			foreach (string item3 in list)
			{
				Contact contact = ContactFromUserName(item3);
				if (contact != null)
				{
					stringBuilder.Append(contact.Xml);
				}
			}
			m_ccList = stringBuilder.ToString();
			return m_ccList;
		}
	}

	[SRDescription(SR.Ids.SubjectDescription)]
	[ValidationOption(ValidationOption.Required)]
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

	[SRDescription(SR.Ids.CommentsDescription)]
	[ValidationOption(ValidationOption.Required)]
	public string Comments
	{
		get
		{
			return (string)GetValue(CommentsProperty);
		}
		set
		{
			SetValue(CommentsProperty, value);
		}
	}

	[SRDescription(SR.Ids.DurationDescription)]
	[ValidationOption(ValidationOption.Required)]
	public double Duration
	{
		get
		{
			return (double)GetValue(DurationProperty);
		}
		set
		{
			SetValue(DurationProperty, value);
		}
	}

	[SRDescription(SR.Ids.DurationUnitDescription)]
	[ValidationOption(ValidationOption.Required)]
	public DurationUnit DurationUnit
	{
		get
		{
			return (DurationUnit)GetValue(DurationUnitProperty);
		}
		set
		{
			SetValue(DurationUnitProperty, value);
		}
	}

	[SRDescription(SR.Ids.ExpandGroupsDescription)]
	[ValidationOption(ValidationOption.Required)]
	public bool ExpandGroups
	{
		get
		{
			return (bool)GetValue(ExpandGroupsProperty);
		}
		set
		{
			SetValue(ExpandGroupsProperty, value);
		}
	}

	[SRDescription(SR.Ids.OverdueRepeatDescription)]
	[ValidationOption(ValidationOption.Required)]
	public OverdueRepeat OverdueRepeat
	{
		get
		{
			return (OverdueRepeat)GetValue(OverdueRepeatProperty);
		}
		set
		{
			SetValue(OverdueRepeatProperty, value);
		}
	}

	[SRDescription(SR.Ids.OverdueRepeatTimesDescription)]
	[ValidationOption(ValidationOption.Required)]
	public double OverdueRepeatTimes
	{
		get
		{
			return (double)GetValue(OverdueRepeatTimesProperty);
		}
		set
		{
			SetValue(OverdueRepeatTimesProperty, value);
		}
	}

	[SRDescription(SR.Ids.AllowChangeRequestDescription)]
	[ValidationOption(ValidationOption.Required)]
	public bool AllowChangeRequest
	{
		get
		{
			return (bool)GetValue(AllowChangeRequestProperty);
		}
		set
		{
			SetValue(AllowChangeRequestProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public bool TaskProcessWasCanceled
	{
		get
		{
			return (bool)GetValue(TaskProcessWasCanceledProperty);
		}
		private set
		{
			SetValue(TaskProcessWasCanceledProperty, value);
		}
	}

	[SRDescription(SR.Ids.AllowReassignDescription)]
	[ValidationOption(ValidationOption.Required)]
	public bool AllowReassign
	{
		get
		{
			return (bool)GetValue(AllowReassignProperty);
		}
		set
		{
			SetValue(AllowReassignProperty, value);
		}
	}

	[SRDescription(SR.Ids.SendDefaultTaskNotificationsDescription)]
	[ValidationOption(ValidationOption.Required)]
	public bool SendDefaultTaskNotifications
	{
		get
		{
			return (bool)GetValue(SendDefaultTaskNotificationsProperty);
		}
		set
		{
			SetValue(SendDefaultTaskNotificationsProperty, value);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public double AssignedTaskCount
	{
		get
		{
			return Convert.ToDouble((int)GetValue(AssignedTaskCountProperty));
		}
		private set
		{
			SetValue(AssignedTaskCountProperty, Convert.ToInt32(value));
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public double CompletedTaskCount
	{
		get
		{
			return Convert.ToDouble((int)GetValue(CompletedTaskCountProperty));
		}
		private set
		{
			SetValue(CompletedTaskCountProperty, Convert.ToInt32(value));
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	private int TaskBehaviorCount
	{
		get
		{
			return (int)GetValue(TaskBehaviorCountProperty);
		}
		set
		{
			SetValue(TaskBehaviorCountProperty, value);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ConsolidatedComments
	{
		get
		{
			return (string)GetValue(ConsolidatedCommentsProperty);
		}
		private set
		{
			SetValue(ConsolidatedCommentsProperty, value);
		}
	}

	[SRDescription(SR.Ids.DueDateDescription)]
	[ValidationOption(ValidationOption.Required)]
	public DateTime DueDate
	{
		get
		{
			DateTime dateTime = (DateTime)GetValue(DueDateProperty);
			if (dateTime > Helper.MinimumSharePointDate())
			{
				return dateTime;
			}
			return DateTime.MinValue;
		}
		set
		{
			if (value.Kind == DateTimeKind.Unspecified)
			{
				value = DateTime.SpecifyKind(value, DateTimeKind.Utc);
			}
			SetValue(DueDateProperty, value);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public double ActiveTaskCount => AssignedTaskCount - CompletedTaskCount;

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public double FutureTaskCount
	{
		get
		{
			List<Contact> futureAssignees = Assignments.FutureAssignees;
			if (ExpandGroups)
			{
				Contact[] reviewers = futureAssignees.ToArray();
				bool reachedMaxCount = false;
				reviewers = Contact.ExpandGroups(SuperWeb, reviewers, Convert.ToInt32(2000.0 - AssignedTaskCount), out reachedMaxCount);
				return reviewers.Length;
			}
			return futureAssignees.Count;
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	internal double InAssigningCount
	{
		get
		{
			double num = 0.0;
			foreach (OneTaskProperties taskProperty in TaskProperties)
			{
				if (!taskProperty.IsTaskStarted && taskProperty.CreationIncrementsAssignmentCount)
				{
					num += 1.0;
				}
			}
			return num;
		}
	}

	[Browsable(false)]
	[ValidationOption(ValidationOption.Required)]
	public double DeletedTaskCount
	{
		get
		{
			return Convert.ToDouble((int)GetValue(DeletedTaskCountProperty));
		}
		private set
		{
			SetValue(DeletedTaskCountProperty, Convert.ToInt32(value));
		}
	}

	[SRDescription(SR.Ids.MapDeleteToOutcomeDescription)]
	[ValidationOption(ValidationOption.Required)]
	public string TaskDeletedOutcome
	{
		get
		{
			return (string)GetValue(TaskDeletedOutcomeProperty);
		}
		set
		{
			SetValue(TaskDeletedOutcomeProperty, value);
		}
	}

	[SRDescription(SR.Ids.ActivationPropertiesDescription)]
	public SPWorkflowActivationProperties __ActivationProperties
	{
		get
		{
			return (SPWorkflowActivationProperties)GetValue(__ActivationPropertiesProperty);
		}
		set
		{
			SetValue(__ActivationPropertiesProperty, value);
		}
	}

	[SRDescription(SR.Ids.TaskProcessNameDescription)]
	public string TaskProcessName
	{
		get
		{
			return (string)GetValue(TaskProcessNameProperty);
		}
		set
		{
			SetValue(TaskProcessNameProperty, value);
		}
	}

	[SRDescription(SR.Ids.TaskProcessOwnerDescription)]
	public string TaskProcessOwner
	{
		get
		{
			return (string)GetValue(TaskProcessOwnerProperty);
		}
		set
		{
			SetValue(TaskProcessOwnerProperty, value);
		}
	}

	[SRDescription(SR.Ids.DeleteTasksOnCompleteDescription)]
	public bool DeleteTasksOnComplete
	{
		get
		{
			return (bool)GetValue(DeleteTasksOnCompleteProperty);
		}
		set
		{
			SetValue(DeleteTasksOnCompleteProperty, value);
		}
	}

	[SRDescription(SR.Ids.OutcomesDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string Outcomes
	{
		get
		{
			return (string)GetValue(OutcomesProperty);
		}
		set
		{
			SetValue(OutcomesProperty, value);
		}
	}

	[SRDescription(SR.Ids.PermissionSetDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public OfficeTaskPermissionSet PermissionSet
	{
		get
		{
			return (OfficeTaskPermissionSet)GetValue(PermissionSetProperty);
		}
		set
		{
			SetValue(PermissionSetProperty, value);
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ParticipantList
	{
		get
		{
			if (!string.IsNullOrEmpty(AssignedTo))
			{
				StageContainer stageContainer = StageContainer.CreateFromString(SuperWeb, ItemId, AssignedTo);
				if (stageContainer == null || stageContainer.FutureAssignees == null)
				{
					return string.Empty;
				}
				StringBuilder stringBuilder = new StringBuilder();
				for (int i = 0; i < stageContainer.FutureAssignees.Count; i++)
				{
					stringBuilder.Append(stageContainer.FutureAssignees[i].PrincipalID);
					stringBuilder.Append(";#");
					stringBuilder.Append(stageContainer.FutureAssignees[i].DisplayName);
					if (i != stageContainer.FutureAssignees.Count - 1)
					{
						stringBuilder.Append(";#");
					}
				}
				return stringBuilder.ToString();
			}
			return string.Empty;
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string WebURL
	{
		get
		{
			if (__ActivationProperties != null)
			{
				return SPHttpUtility.UrlPathEncode(__ActivationProperties.WebUrl, allowHashParameter: false);
			}
			return string.Empty;
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ValidationOption(ValidationOption.Optional)]
	public Hashtable TaskResults
	{
		get
		{
			Hashtable hashtable = (Hashtable)GetValue(TaskResultsProperty);
			if (hashtable == null)
			{
				hashtable = new HashtableWithPercents(this);
				SetValue(TaskResultsProperty, hashtable);
			}
			return hashtable;
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemURL => SPHttpUtility.UrlPathEncode(WebRelativeUrlOfItem, allowHashParameter: false);

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemExternalURL => ExternalUrlOfItem;

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemTitle => SPHttpUtility.HtmlEncode(ItemName);

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemTitleNotEncoded => SPHttpUtility.NoEncode(ItemName);

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemModifiedBy
	{
		get
		{
			if (Item != null)
			{
				object obj = Item[SPBuiltInFieldId.Editor];
				if (obj != null)
				{
					return Helper.ResolveUserField(__Context, obj);
				}
			}
			return null;
		}
	}

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	public string ItemCreatedBy
	{
		get
		{
			if (Item != null)
			{
				object obj = Item[SPBuiltInFieldId.Author];
				if (obj != null)
				{
					return Helper.ResolveUserField(__Context, obj);
				}
			}
			return null;
		}
	}

	protected CultureInfo CurrentUICulture
	{
		get
		{
			if (__Context != null)
			{
				return new CultureInfo((int)CurrentWeb.Language, useUserOverride: false);
			}
			return CultureInfo.CurrentUICulture;
		}
	}

	private CultureInfo CurrentCulture
	{
		get
		{
			if (__Context != null)
			{
				return CurrentWeb.Locale;
			}
			return CultureInfo.CurrentCulture;
		}
	}

	protected SPWeb SuperWeb
	{
		get
		{
			if (__ActivationProperties != null)
			{
				return __ActivationProperties.Web;
			}
			return null;
		}
	}

	private string PerTaskItemName => ItemNameFromItemId(Assignments.CurrentStage.ItemId);

	private string PerTaskItemLinkValue => ItemLinkValueFromItemId(Assignments.CurrentStage.ItemId);

	private SPFieldCollection WebFields
	{
		get
		{
			if (m_webFields == null && __Context != null)
			{
				m_webFields = __Context.Web.AvailableFields;
			}
			return m_webFields;
		}
	}

	private SPFieldCollection ContentTypeFields
	{
		get
		{
			if (m_ctFields == null && __Context != null)
			{
				SPContentType contentTypeToCreate = ContentTypeToCreate;
				if (contentTypeToCreate != null)
				{
					m_ctFields = contentTypeToCreate.Fields;
				}
			}
			return m_ctFields;
		}
	}

	private SPFieldLinkCollection ContentTypeFieldLinks
	{
		get
		{
			if (m_ctFieldLinks == null && __Context != null)
			{
				SPContentType contentTypeToCreate = ContentTypeToCreate;
				if (contentTypeToCreate != null)
				{
					m_ctFieldLinks = contentTypeToCreate.FieldLinks;
				}
			}
			return m_ctFieldLinks;
		}
	}

	private SPContentType ContentTypeToCreate
	{
		get
		{
			if (m_ct == null && __ActivationProperties != null)
			{
				SPContentTypeId sPContentTypeId = ContentTypeIdToCreate();
				m_ct = __ActivationProperties.Web.AvailableContentTypes[sPContentTypeId];
				if (m_ct == null)
				{
					m_ct = __ActivationProperties.TaskList.ContentTypes[sPContentTypeId];
					if (m_ct == null)
					{
						SPContentTypeId id = __ActivationProperties.TaskList.ContentTypes.BestMatch(sPContentTypeId);
						if (id.Parent == sPContentTypeId.Parent)
						{
							m_ct = __ActivationProperties.TaskList.ContentTypes[id];
						}
					}
					if (m_ct != null)
					{
						m_ct = m_ct.Parent;
					}
				}
			}
			return m_ct;
		}
	}

	private SPListItem GetListItem(SPItemKey ik)
	{
		SPListItem result = null;
		if (!string.IsNullOrEmpty(ListId) && __Context != null)
		{
			Guid listGuid = Helper.GetListGuid(__Context, ListId);
			SPList sPList = CurrentWeb.Lists[listGuid];
			if (sPList != null)
			{
				try
				{
					result = __Context.GetListItem(sPList, ik);
				}
				catch (ArgumentException)
				{
				}
			}
		}
		return result;
	}

	private string ItemNameFromItemId(SPItemKey ik)
	{
		string empty = string.Empty;
		SPListItem listItem = GetListItem(ik);
		if (listItem == null)
		{
			return empty;
		}
		empty = listItem.DisplayName;
		if (string.IsNullOrEmpty(empty))
		{
			empty = SPResource.GetString(CurrentUICulture, "NoTitle");
		}
		return empty;
	}

	private string ItemLinkValueFromItemId(SPItemKey ik)
	{
		string result = null;
		string text = ItemNameFromItemId(ik);
		string value = WebRelativeUrlOfItemFromItemId(ik);
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(value) && __ActivationProperties != null)
		{
			stringBuilder.Append(__ActivationProperties.WebUrl);
			stringBuilder.Append('/');
			stringBuilder.Append(value);
			stringBuilder.Replace(",", "%2C");
			result = stringBuilder.ToString().Trim();
			stringBuilder = new StringBuilder();
			stringBuilder.Append(result);
			stringBuilder.Append(", ");
			stringBuilder.Append(text.Trim());
			result = stringBuilder.ToString();
		}
		return result;
	}

	private string WebRelativeUrlOfItemFromItemId(SPItemKey ik)
	{
		if (__Context == null)
		{
			return string.Empty;
		}
		if (List == null)
		{
			return string.Empty;
		}
		SPListItem listItem = GetListItem(ik);
		if (listItem != null)
		{
			if (List.BaseType == SPBaseType.DocumentLibrary)
			{
				return listItem.Url;
			}
			SPForm sPForm = List.Forms[PAGETYPE.PAGE_DISPLAYFORM];
			if (sPForm != null)
			{
				return sPForm.Url + "?ID=" + ik.Key;
			}
			return string.Empty;
		}
		return string.Empty;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public string GetActivityDetails()
	{
		StringBuilder stringBuilder = new StringBuilder();
		StringWriter stringWriter = null;
		try
		{
			stringWriter = new StringWriter(stringBuilder, CultureInfo.InvariantCulture);
			XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
			stringWriter = null;
			xmlTextWriter.WriteStartElement("Activity");
			xmlTextWriter.WriteAttributeString("Name", SPHttpUtility.UrlKeyValueEncode(TaskProcessName));
			xmlTextWriter.WriteAttributeString("Status", base.ExecutionStatus.ToString());
			xmlTextWriter.WriteStartElement("ActivityDetail");
			xmlTextWriter.WriteStartElement("TaskSequences");
			int i = 0;
			for (int j = 0; j < Assignments.Stages.Count; j++)
			{
				Stage stage = (Stage)Assignments.Stages[j];
				xmlTextWriter.WriteStartElement(stage.AssignmentType.ToString());
				if (ApprovalCompletedStarted)
				{
					xmlTextWriter.WriteAttributeString("TasksRemaining", "0");
				}
				else
				{
					xmlTextWriter.WriteAttributeString("TasksRemaining", string.Concat(ActiveTaskCount));
				}
				for (; i < TaskProperties.Count && TaskProperties[i].StageNum == j; i++)
				{
					OneTaskProperties oneTaskProperties = TaskProperties[i];
					if (!oneTaskProperties._gotDeleted)
					{
						xmlTextWriter.WriteStartElement("Task");
						xmlTextWriter.WriteAttributeString("Name", SPHttpUtility.UrlKeyValueEncode(base.Name));
						if (oneTaskProperties._afterProperties != null)
						{
							xmlTextWriter.WriteAttributeString("AssignedTo", SPHttpUtility.UrlKeyValueEncode(ContactFromTaskProperties(oneTaskProperties._afterProperties).DisplayName));
						}
						if (oneTaskProperties._doneWaiting || ApprovalCompletedStarted)
						{
							xmlTextWriter.WriteAttributeString("Status", "1");
						}
						else
						{
							xmlTextWriter.WriteAttributeString("Status", "0");
						}
						xmlTextWriter.WriteEndElement();
					}
				}
				for (int k = 0; k < stage.Contacts.Count; k++)
				{
					xmlTextWriter.WriteStartElement("Task");
					xmlTextWriter.WriteAttributeString("Name", SPHttpUtility.UrlKeyValueEncode(base.Name));
					xmlTextWriter.WriteAttributeString("AssignedTo", SPHttpUtility.UrlKeyValueEncode(stage.Contacts[k].DisplayName));
					if (ApprovalCompletedStarted)
					{
						xmlTextWriter.WriteAttributeString("Status", "1");
					}
					else
					{
						xmlTextWriter.WriteAttributeString("Status", "0");
					}
					xmlTextWriter.WriteEndElement();
				}
				xmlTextWriter.WriteEndElement();
			}
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.WriteEndElement();
			xmlTextWriter.Flush();
		}
		finally
		{
			if (stringWriter != null)
			{
				stringWriter.Close();
				stringWriter = null;
			}
		}
		return stringBuilder.ToString();
	}

	private void OnFirstExecute()
	{
		ApprovalCompletedStarted = false;
		AssignedTaskCount = 0.0;
		CompletedTaskCount = 0.0;
		TaskBehaviorCount = 0;
		CompletedOverdueRepeatCount = 0.0;
	}

	protected override void Dispose(bool disposing)
	{
		base.Dispose(disposing);
	}

	protected override ActivityExecutionStatus Cancel(ActivityExecutionContext executionContext)
	{
		try
		{
			CancelAllChildTasks(executionContext);
			if (CancelAllChildren(executionContext))
			{
				return ActivityExecutionStatus.Canceling;
			}
			return base.Cancel(executionContext);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3540864u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask Cancel: Failed to cancel office task process for instance {0} with exception {1}", base.WorkflowInstanceId, ex.ToString());
			return ActivityExecutionStatus.Faulting;
		}
	}

	private bool CancelAllChildren(ActivityExecutionContext maincontext)
	{
		bool flag = false;
		foreach (Guid executionGuid in ExecutionGuids)
		{
			flag |= CancelChild(executionGuid, maincontext);
		}
		return flag;
	}

	private static bool CancelChild(Guid executionGuid, ActivityExecutionContext maincontext)
	{
		ActivityExecutionContextManager executionContextManager = maincontext.ExecutionContextManager;
		ActivityExecutionContext executionContext = GetExecutionContext(executionContextManager, executionGuid);
		if (executionContext != null)
		{
			switch (executionContext.Activity.ExecutionStatus)
			{
			case ActivityExecutionStatus.Executing:
				executionContext.CancelActivity(executionContext.Activity);
				return true;
			case ActivityExecutionStatus.Canceling:
				return true;
			case ActivityExecutionStatus.Faulting:
				return true;
			}
		}
		return false;
	}

	private static ActivityExecutionContext GetExecutionContext(ActivityExecutionContextManager contextManager, Guid contextIdGuid)
	{
		foreach (ActivityExecutionContext executionContext in contextManager.ExecutionContexts)
		{
			if (executionContext.ContextGuid == contextIdGuid)
			{
				return executionContext;
			}
		}
		return null;
	}

	private string DumpAssignments()
	{
		string text = string.Empty;
		string text2 = string.Empty;
		int num = 0;
		string result = string.Empty;
		try
		{
			for (int i = 0; i < Assignments.Stages.Count; i++)
			{
				Stage stage = (Stage)Assignments.Stages[i];
				text += stage.AssignmentType;
				text2 += stage.Contacts.Count.ToString(CultureInfo.InvariantCulture);
				num += stage.Contacts.Count;
				if (i != Assignments.Stages.Count - 1)
				{
					text += '|';
					text2 += '|';
				}
			}
			result = string.Format(CultureInfo.InvariantCulture, "total stage count {0}, total contact count {1}, approval type (per stage) {2}, contact count (per stage) {3}", Assignments.Stages.Count, num, text, text2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6370894u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask DumpAssignments: Couldn't dump assignments. Exception: {0}", ex);
		}
		return result;
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		OnFirstExecute();
		ISharePointService sharePointService = (ISharePointService)context.GetService(typeof(ISharePointService));
		if (sharePointService == null)
		{
			throw new InvalidOperationException();
		}
		ULS.SendTraceTag(3540865u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask Execute: Started office task process for instance {0}", base.WorkflowInstanceId);
		EnableModifications(context);
		if (base.Activities.Find(IsOnTaskProcessStarted) is OnTaskProcessStarted { Enabled: not false } onTaskProcessStarted)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskProcessStarted);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskProcessStartedListener(this));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
		else
		{
			FinishStartingApproval(context);
		}
		return ActivityExecutionStatus.Executing;
	}

	private void StartTaskProcessPending(ActivityExecutionContext context)
	{
		if (base.Activities.Find(IsOnTaskProcessPending) is OnTaskProcessPending { Enabled: not false } onTaskProcessPending)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskProcessPending);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskProcessPendingListener(this));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
	}

	private void EnableModifications(ActivityExecutionContext context)
	{
		if (AllowEnableModificationUpdateReviewers())
		{
			UpdateReviewersModification = Guid.NewGuid();
			UpdateReviewersSubscription = CreateModificationExternalEventSubscription(context, "OnWorkflowModified", UpdateReviewersModification, out var queue);
			EnableModificationUpdateReviewers(context);
			queue.RegisterForQueueItemAvailable(this);
		}
		if (AllowEnableWorkflowModificationCancelTaskProcess())
		{
			CancelApprovalModification = Guid.NewGuid();
			CancelApprovalSubscription = CreateModificationExternalEventSubscription(context, "OnWorkflowModified", CancelApprovalModification, out var queue2);
			EnableModificationCancelTaskProcess(context);
			queue2.RegisterForQueueItemAvailable(this);
		}
		if (AllowEnableModificationUpdateAllTasks())
		{
			UpdateAllTasksModification = Guid.NewGuid();
			UpdateAllTasksSubscription = CreateModificationExternalEventSubscription(context, "OnWorkflowModified", UpdateAllTasksModification, out var queue3);
			EnableModificationUpdateAllTasks(context);
			queue3.RegisterForQueueItemAvailable(this);
		}
	}

	protected virtual bool AllowEnableModificationUpdateAllTasks()
	{
		return true;
	}

	private void EnableModificationUpdateAllTasks(ActivityExecutionContext context)
	{
		if (!AllowEnableModificationUpdateAllTasks())
		{
			return;
		}
		DateTime dateTime = DateTime.MinValue;
		string valueToEncode = string.Empty;
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (taskProperty.IsTaskStarted && !taskProperty._doneWaiting)
			{
				dateTime = taskProperty._afterProperties.DueDate;
				valueToEncode = taskProperty._afterProperties.Description;
				break;
			}
		}
		IWorkflowModificationService service = context.GetService<IWorkflowModificationService>();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<my:DueDate>");
		if (dateTime != DateTime.MinValue)
		{
			stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(dateTime.ToString()));
		}
		stringBuilder.Append("</my:DueDate>");
		stringBuilder.Append("<my:Description>");
		stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(valueToEncode));
		stringBuilder.Append("</my:Description>");
		stringBuilder.Append("<my:DurationforSerialTasks xsi:nil=\"true\">");
		stringBuilder.Append("</my:DurationforSerialTasks>");
		stringBuilder.Append("<my:DurationUnits>");
		stringBuilder.Append("0");
		stringBuilder.Append("</my:DurationUnits>");
		service.EnableWorkflowModificationOfType(UpdateAllTasksModification, UpdateAllTasksTypeGuid, stringBuilder.ToString(), TaskProcessName);
	}

	protected virtual bool AllowEnableModificationUpdateReviewers()
	{
		return true;
	}

	protected void EnableModificationUpdateReviewers(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		IWorkflowModificationService service = context.GetService<IWorkflowModificationService>();
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<my:NewAssignments>");
		foreach (Stage futureStage in Assignments.FutureStages)
		{
			stringBuilder.Append("<my:Assignment>");
			stringBuilder.Append("<my:Assignee>");
			foreach (Contact contact in futureStage.Contacts)
			{
				stringBuilder.Append(Contact.ToPersonXml(contact));
			}
			stringBuilder.Append("</my:Assignee>");
			stringBuilder.Append("<my:AssignmentType>");
			stringBuilder.Append(futureStage.AssignmentType);
			stringBuilder.Append("</my:AssignmentType>");
			stringBuilder.Append("<my:Stage>");
			stringBuilder.Append(futureStage.StageNumber);
			stringBuilder.Append("</my:Stage>");
			stringBuilder.Append("</my:Assignment>");
		}
		stringBuilder.Append("</my:NewAssignments>");
		stringBuilder.Append("<my:ExpandGroups>");
		stringBuilder.Append(ExpandGroups ? "true" : "false");
		stringBuilder.Append("</my:ExpandGroups>");
		stringBuilder.Append("<my:NotificationMessage>" + Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(Comments) + "</my:NotificationMessage>");
		stringBuilder.Append("<my:DueDateforAllTasks>");
		if (DueDate != DateTime.MinValue)
		{
			stringBuilder.Append(Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlValueEncode(DueDate.ToString("o", CultureInfo.InvariantCulture)));
		}
		stringBuilder.Append("</my:DueDateforAllTasks>");
		if (Duration > 0.0)
		{
			stringBuilder.Append("<my:DurationforSerialTasks>" + Duration.ToString(CultureInfo.InvariantCulture));
		}
		else
		{
			stringBuilder.Append("<my:DurationforSerialTasks xsi:nil=\"true\">");
		}
		stringBuilder.Append("</my:DurationforSerialTasks>");
		stringBuilder.Append("<my:DurationUnits>");
		stringBuilder.Append(Enum.Format(typeof(DurationUnit), DurationUnit, "g"));
		stringBuilder.Append("</my:DurationUnits>");
		service.EnableWorkflowModificationOfType(UpdateReviewersModification, UpdateReviewersTypeGuid, stringBuilder.ToString(), TaskProcessName);
	}

	protected virtual bool AllowEnableWorkflowModificationCancelTaskProcess()
	{
		return true;
	}

	private void EnableModificationCancelTaskProcess(ActivityExecutionContext context)
	{
		if (AllowEnableWorkflowModificationCancelTaskProcess())
		{
			IWorkflowModificationService service = context.GetService<IWorkflowModificationService>();
			string contextData = "<my:isTaskProcessCancel>true</my:isTaskProcessCancel>";
			service.EnableWorkflowModificationOfType(CancelApprovalModification, CancelApprovalTypeGuid, contextData, TaskProcessName);
		}
	}

	private void SetAssignedToFromContact(Contact assignedTo, SPWorkflowTaskProperties taskProperties)
	{
		Contact contact = assignedTo;
		if (!ValidateUser(assignedTo, out var email, out var reason) && CurrentUser != null)
		{
			contact = Contact.FromPrincipal(CurrentUser);
		}
		taskProperties.OnBehalfEmail = email;
		taskProperties.OnBehalfReason = reason;
		taskProperties.AssignedTo = contact.LoginName;
	}

	private bool ValidateUser(Contact contact, out string email, out string reason)
	{
		email = null;
		reason = null;
		if (contact == null)
		{
			return false;
		}
		if (contact.PrincipalType == SPPrincipalType.DistributionList)
		{
			email = contact.EmailAddress;
			reason = SR.GetString(SR.Ids.UserIsaDistributionList, CurrentUICulture);
			return false;
		}
		if (SuperWeb == null || contact.GetPrincipal(SuperWeb) == null)
		{
			email = contact.EmailAddress;
			reason = string.Format(CurrentCulture, SR.GetString(SR.Ids.UserNotOnSite, CurrentUICulture), new object[2]
			{
				email,
				(SuperWeb != null) ? SuperWeb.Url : string.Empty
			});
			return false;
		}
		return true;
	}

	private Contact ContactFromUserName(string userName)
	{
		return ContactFromUserName(userName, SuperWeb);
	}

	internal static Contact ContactFromUserName(string userName, SPWeb web)
	{
		if (web != null)
		{
			return Contact.FromName(userName, web);
		}
		return Contact.FromDisplayNameAndEmailAddress(userName, userName);
	}

	private Contact ContactFromTaskProperties(SPWorkflowTaskProperties taskProperties)
	{
		if (string.IsNullOrEmpty(taskProperties.OnBehalfEmail))
		{
			return ContactFromUserName(taskProperties.AssignedTo);
		}
		return Contact.FromDisplayNameAndEmailAddress(taskProperties.OnBehalfEmail, taskProperties.OnBehalfEmail);
	}

	internal void FinishStartingApprovalWithCatch(ActivityExecutionContext context)
	{
		try
		{
			FinishStartingApproval(context);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	internal void FinishStartingApproval(ActivityExecutionContext context)
	{
		ULS.SendTraceTag(3540866u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask: Finish starting approval for instance {0}", base.WorkflowInstanceId);
		if (!ApprovalCompletedStarted)
		{
			StartTaskProcessPending(context);
			ITaskService taskService = (ITaskService)context.GetService(typeof(ITaskService));
			if (taskService == null)
			{
				throw new InvalidOperationException();
			}
			CreateTaskAssignments();
			MoveToNextStage();
			ULS.SendTraceTag(6370895u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask: Create task assignments with {0}", DumpAssignments());
			AssignTasksOrFinishOfficeTask(context, taskService);
			string text = ((CurrentUser != null) ? CurrentUser.Name : string.Empty);
			DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
			string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnTaskProcessStarted, CurrentUICulture), TaskProcessName, text, dateTime.ToString("g", CurrentCulture), Comments);
			WriteConsolidatedCommentsLine(comment);
		}
	}

	private void AssignTasksOrFinishOfficeTask(ActivityExecutionContext context, ITaskService taskService)
	{
		bool flag = true;
		if (Assignments.CurrentStage == null)
		{
			flag = false;
		}
		else if (Assignments.CurrentStage.IsStageDone && !MoveToNextStage())
		{
			flag = false;
		}
		if (flag && !ApprovalCompletedStarted)
		{
			ULS.SendTraceTag(3540867u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask: Assigning next set of tasks for instance {0}", base.WorkflowInstanceId);
			AssignNextSetOfTasks(context, taskService);
		}
		else
		{
			ULS.SendTraceTag(3540868u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask: No tasks remain. Finishing office task process for instance {0}", base.WorkflowInstanceId);
			FinishOfficeTask(context);
		}
	}

	protected virtual void AssignNextSetOfTasks(ActivityExecutionContext context, ITaskService taskInterface)
	{
		AssignNextSetOfTasksForCurrentStage(context, taskInterface);
	}

	protected void AssignNextSetOfTasksForCurrentStage(ActivityExecutionContext context, ITaskService taskInterface)
	{
		IStage currentStage = Assignments.CurrentStage;
		if (currentStage.IsStageDone)
		{
			return;
		}
		List<OneTaskProperties> list = new List<OneTaskProperties>();
		do
		{
			list.Add(currentStage.GetNextTaskProperties());
		}
		while (currentStage.ExistMoreTasksToAssign);
		IStage nextStage = Assignments.NextStage;
		while (currentStage.AssignmentType == AssignmentOrderType.Parallel && nextStage != null && nextStage.ExistMoreTasksToAssign && currentStage.StageNumber == nextStage.StageNumber)
		{
			MoveToNextStage();
			currentStage = Assignments.CurrentStage;
			nextStage = Assignments.NextStage;
			do
			{
				list.Add(currentStage.GetNextTaskProperties());
			}
			while (currentStage.ExistMoreTasksToAssign);
		}
		EnableModificationUpdateReviewers(context);
		foreach (OneTaskProperties item in list)
		{
			TaskProperties.Add(item);
			CalculateDueDate(item);
			string perTaskItemName = PerTaskItemName;
			if (!string.IsNullOrEmpty(Subject))
			{
				item._creationProperties.Title = Subject;
			}
			else
			{
				item._creationProperties.Title = string.Format(CurrentCulture, SR.GetString(SR.Ids.ReviewFormat, CurrentUICulture), new object[1] { perTaskItemName });
			}
			if (!string.IsNullOrEmpty(Comments))
			{
				item._creationProperties.Description = Comments;
			}
			else
			{
				item._creationProperties.Description = item._creationProperties.Title;
			}
			item._creationProperties.ExtendedProperties[SPBuiltInFieldId.WorkflowLink] = PerTaskItemLinkValue;
			AssignOneTask(context, taskInterface, item);
		}
	}

	private void AssignOneTask(object sender, EventArgs e)
	{
		TaskDoEventArgs e2 = e as TaskDoEventArgs;
		ActivityExecutionContext activityExecutionContext = sender as ActivityExecutionContext;
		if (e2 != null && activityExecutionContext != null)
		{
			AssignOneTask(activityExecutionContext, activityExecutionContext.GetService<ITaskService>(), e2.TaskToDo);
		}
	}

	private void CheckTaskCount()
	{
		if (Convert.ToInt32(AssignedTaskCount + (double)TaskBehaviorCount) > 2000)
		{
			throw new ArgumentException(SR.GetString(SR.Ids.TooManyRecipientsError, CurrentUICulture));
		}
	}

	private void AssignOneTask(ActivityExecutionContext context, ITaskService taskInterface, OneTaskProperties currentTask)
	{
		CheckTaskCount();
		if (!ApprovalCompletedStarted)
		{
			if (currentTask.AssignedToContact != null)
			{
				SetAssignedToFromContact(currentTask.AssignedToContact, currentTask._creationProperties);
				currentTask.AssignedToContact = null;
			}
			CloneWithFieldsAvailableByInternalName(currentTask._creationProperties.ExtendedProperties, currentTask._afterProperties.ExtendedProperties);
			if (!SendDefaultTaskNotifications)
			{
				currentTask._afterProperties.ExtendedProperties[SPBuiltInFieldId.SendEmailNotification] = false;
			}
			if (base.Activities.Find(IsOnTaskAssigning) is OnTaskAssigning { Enabled: not false } onTaskAssigning)
			{
				ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskAssigning);
				ExecutionGuids.Add(activityExecutionContext.ContextGuid);
				((OnTaskAssigning)activityExecutionContext.Activity).TaskHashtable = currentTask._afterProperties.ExtendedProperties;
				activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskAssigningListener(this, currentTask));
				activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
			}
			else
			{
				FinishAssignOneTask(currentTask, context, taskInterface);
			}
		}
	}

	private DateTime CalculateDueDate()
	{
		return CalculateDueDate(DueDate, DurationUnit, Duration, __Context);
	}

	private static DateTime CalculateDurationBasedDueDate(DateTime baseDueDate, DurationUnit durationUnit, double durationValue)
	{
		DateTime dateTime = baseDueDate;
		return durationUnit switch
		{
			DurationUnit.Day => dateTime.AddDays(durationValue), 
			DurationUnit.Week => dateTime.AddDays(durationValue * 7.0), 
			DurationUnit.Month => dateTime.AddMonths((int)Math.Floor(durationValue)), 
			_ => DateTime.MinValue, 
		};
	}

	private static DateTime CalculateDueDate(DateTime incomingDueDate, DurationUnit durationUnit, double durationValue, WorkflowContext __Context)
	{
		DateTime dateTime = incomingDueDate;
		if (durationValue > 0.0)
		{
			DateTime utcNow = DateTime.UtcNow;
			DateTime dateTime2 = CalculateDurationBasedDueDate(utcNow, durationUnit, durationValue);
			dateTime = DateTimeAsUtc(__Context, dateTime);
			if (dateTime2 < dateTime || dateTime == DateTime.MinValue)
			{
				dateTime = dateTime2;
			}
		}
		dateTime = DateTimeAsLocal(__Context, dateTime);
		if (dateTime <= Helper.MinimumSharePointDate())
		{
			return DateTime.MinValue;
		}
		return dateTime;
	}

	private void CalculateDueDate(OneTaskProperties currentTask)
	{
		DateTime dueDate = CalculateDueDate();
		currentTask._creationProperties.DueDate = dueDate;
	}

	internal static DateTime DateTimeAsLocal(WorkflowContext context, DateTime dtOrig)
	{
		if (dtOrig.Kind == DateTimeKind.Local || dtOrig == DateTime.MinValue)
		{
			return dtOrig;
		}
		if (context == null)
		{
			return dtOrig.ToLocalTime();
		}
		DateTime value = dtOrig;
		if (dtOrig.Kind != DateTimeKind.Unspecified)
		{
			value = context.Web.RegionalSettings.TimeZone.UTCToLocalTime(dtOrig);
		}
		return DateTime.SpecifyKind(value, DateTimeKind.Local);
	}

	internal static DateTime DateTimeAsUtc(WorkflowContext context, DateTime dtOrig)
	{
		if (dtOrig.Kind == DateTimeKind.Utc || dtOrig == DateTime.MinValue)
		{
			return dtOrig;
		}
		if (context == null)
		{
			return dtOrig.ToUniversalTime();
		}
		DateTime value = context.Web.RegionalSettings.TimeZone.LocalTimeToUTC(dtOrig);
		return DateTime.SpecifyKind(value, DateTimeKind.Utc);
	}

	internal void FinishAssignOneTaskWithCatch(OneTaskProperties currentTask, ActivityExecutionContext context, ITaskService taskInterface)
	{
		try
		{
			FinishAssignOneTask(currentTask, context, taskInterface);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	private void FinishAssignOneTask(OneTaskProperties currentTask, ActivityExecutionContext context, ITaskService taskInterface)
	{
		if (ApprovalCompletedStarted)
		{
			return;
		}
		if (currentTask._afterProperties != null)
		{
			Hashtable hashtable = MergeHashtablesWithSchema(currentTask._creationProperties.ExtendedProperties, currentTask._afterProperties.ExtendedProperties);
			currentTask._creationProperties.ExtendedProperties.Clear();
			foreach (object key in hashtable.Keys)
			{
				currentTask._creationProperties.ExtendedProperties[key] = hashtable[key];
			}
			currentTask._afterProperties.ExtendedProperties.Clear();
		}
		currentTask._creationProperties.ExtendedProperties["FieldName_ConsolidatedComments"] = ConsolidatedComments;
		currentTask._creationProperties.ExtendedProperties[SPBuiltInFieldId.Body] = SPHttpUtility.HtmlDecode(currentTask._creationProperties.Description);
		if (__ActivationProperties != null)
		{
			SPWorkflowTemplate baseTemplate = __ActivationProperties.Workflow.ParentAssociation.BaseTemplate;
			if (baseTemplate != null)
			{
				string text = baseTemplate["SigClientSettings"] as string;
				if (!string.IsNullOrEmpty(text) && text.Contains("ReverseOrderSigning"))
				{
					currentTask._creationProperties.ExtendedProperties["ReverseOrderSigning"] = true;
				}
			}
		}
		WorkflowQueue queue = null;
		WorkflowQueue queue2 = null;
		WorkflowQueue queue3 = null;
		currentTask._taskChangedSubscriptionId = CreateTaskExternalEventSubscription(context, "OnTaskChanged", currentTask._taskId, out queue);
		currentTask._taskDeletedSubscriptionId = CreateTaskExternalEventSubscription(context, "OnTaskDeleted", currentTask._taskId, out queue2);
		DateTime dateTime = DateTimeAsUtc(__Context, currentTask._creationProperties.DueDate);
		if (dateTime > DateTime.UtcNow && IsOverdueRepeatAllowed())
		{
			currentTask._taskTimeoutSubscriptionId = Guid.NewGuid();
			currentTask._taskTimeout = dateTime;
			CreateTaskTimeoutEventSubscription(context, currentTask._taskTimeoutSubscriptionId, currentTask._taskTimeout, out queue3);
		}
		HybridDictionary specialPermissions = PermissionsFromPermissionSet(currentTask._creationProperties);
		if (string.IsNullOrEmpty(ContentTypeId))
		{
			currentTask.TaskItemId = taskInterface.CreateTask(currentTask._taskId, currentTask._creationProperties, specialPermissions);
		}
		else
		{
			currentTask.TaskItemId = taskInterface.CreateTaskWithContentType(currentTask._taskId, currentTask._creationProperties, ContentTypeId, specialPermissions);
		}
		StartOnTaskPending(currentTask, context);
		if (currentTask.CreationIncrementsAssignmentCount)
		{
			AssignedTaskCount += 1.0;
		}
		queue.RegisterForQueueItemAvailable(this);
		queue2.RegisterForQueueItemAvailable(this);
		currentTask._afterProperties = MakeTaskCopy(currentTask._creationProperties);
		EnableModificationUpdateAllTasks(context);
	}

	private SPContentTypeId ContentTypeIdToCreate()
	{
		if (string.IsNullOrEmpty(ContentTypeId))
		{
			if (__ActivationProperties != null)
			{
				return __ActivationProperties.Workflow.ParentAssociation.TaskListContentTypeId;
			}
			return new SPContentTypeId("0x");
		}
		return new SPContentTypeId(ContentTypeId);
	}

	private HybridDictionary PermissionsFromPermissionSet(SPWorkflowTaskProperties taskProperties)
	{
		switch (PermissionSet)
		{
		case OfficeTaskPermissionSet.Default:
			return null;
		case OfficeTaskPermissionSet.AssignedTo:
		{
			HybridDictionary hybridDictionary = new HybridDictionary();
			if (__Context != null)
			{
				hybridDictionary[__Context.InitiatorUser.LoginName] = SPRoleType.Reader;
				hybridDictionary[__Context.AssociatorUser.LoginName] = SPRoleType.Reader;
				if (__Context.Web.AssociatedOwnerGroup != null)
				{
					hybridDictionary[__Context.Web.AssociatedOwnerGroup.Name] = SPRoleType.Contributor;
				}
				if (!string.IsNullOrEmpty(TaskProcessOwner))
				{
					hybridDictionary[TaskProcessOwner] = SPRoleType.Contributor;
				}
				SPUser owner = SuperWeb.Site.Owner;
				if (owner != null)
				{
					hybridDictionary[owner.Name] = SPRoleType.Contributor;
				}
				SPUser secondaryContact = SuperWeb.Site.SecondaryContact;
				if (secondaryContact != null)
				{
					hybridDictionary[secondaryContact.Name] = SPRoleType.Contributor;
				}
			}
			object obj = taskProperties.AssignedTo;
			if (obj == null && __Context != null)
			{
				obj = __Context.InitiatorUser.LoginName;
			}
			if (obj != null)
			{
				hybridDictionary[obj] = SPRoleType.Contributor;
			}
			return hybridDictionary;
		}
		default:
			return null;
		}
	}

	private void UpdateTaskPropertiesWithKnownDefaults(OneTaskProperties currentTask)
	{
		SPWorkflowTaskProperties creationProperties = currentTask._creationProperties;
		if (__Context != null)
		{
			creationProperties.ExtendedProperties[SPBuiltInFieldId.WorkflowListId] = __Context.ListId;
			creationProperties.ExtendedProperties[SPBuiltInFieldId.WorkflowItemId] = __Context.ItemId;
			creationProperties.ExtendedProperties[SPBuiltInFieldId.WorkflowName] = __Context.AssociationTitle;
			creationProperties.ExtendedProperties[SPBuiltInFieldId.Author] = __Context.InitiatorUser.LoginName;
		}
		creationProperties.ExtendedProperties[SPBuiltInFieldId.Created] = DateTimeAsLocal(__Context, DateTime.UtcNow);
		creationProperties.ExtendedProperties[SPBuiltInFieldId.Modified] = DateTimeAsLocal(__Context, DateTime.UtcNow);
		creationProperties.ExtendedProperties[SPBuiltInFieldId.GUID] = currentTask._taskId;
		creationProperties.ExtendedProperties[SPBuiltInFieldId.ID] = currentTask.TaskItemId;
		creationProperties.ExtendedProperties[SPBuiltInFieldId.ContentTypeId] = ContentTypeIdToCreate().ToString();
		if (ContentTypeToCreate != null)
		{
			creationProperties.ExtendedProperties[SPBuiltInFieldId.ContentType] = ContentTypeToCreate.Name;
		}
		SPField sPField = FieldFromFieldId(SPBuiltInFieldId.Priority);
		if (sPField != null)
		{
			creationProperties.ExtendedProperties[SPBuiltInFieldId.Priority] = sPField.DefaultValue;
		}
		SPField sPField2 = FieldFromFieldId(SPBuiltInFieldId.TaskStatus);
		if (sPField2 != null)
		{
			creationProperties.ExtendedProperties[SPBuiltInFieldId.TaskStatus] = sPField2.DefaultValue;
		}
		if (__ActivationProperties != null)
		{
			SPWorkflowTemplate baseTemplate = __ActivationProperties.Workflow.ParentAssociation.BaseTemplate;
			string value = (string)baseTemplate["Task" + creationProperties.TaskType.ToString(CultureInfo.InvariantCulture) + "_FormURN"];
			if (string.IsNullOrEmpty(value))
			{
				value = FormUrnFromItem(currentTask);
			}
			if (!string.IsNullOrEmpty(value))
			{
				creationProperties.ExtendedProperties[SPBuiltInFieldId.FormURN] = value;
			}
		}
	}

	internal static StringBuilder EnsureTrailingSlash(StringBuilder value)
	{
		StringBuilder stringBuilder = new StringBuilder((value != null) ? value.ToString() : string.Empty);
		if (stringBuilder.Length <= 0 || stringBuilder[stringBuilder.Length - 1] != '/')
		{
			stringBuilder.Append('/');
		}
		return stringBuilder;
	}

	internal static string ResolvePrefixedLayoutsUrl(string prefixedUrl, string webUrl, string siteUrl)
	{
		if (prefixedUrl == null || prefixedUrl.Length <= 1 || prefixedUrl[0] != '~' || string.IsNullOrEmpty(webUrl) || string.IsNullOrEmpty(siteUrl))
		{
			return prefixedUrl;
		}
		StringBuilder stringBuilder = new StringBuilder(prefixedUrl.Length);
		int num = -1;
		if (prefixedUrl.StartsWith("~layouts/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append(SPUtility.ContextLayoutsFolder);
			num = "~layouts/".Length;
		}
		else if (prefixedUrl.StartsWith("~siteLayouts/", StringComparison.OrdinalIgnoreCase))
		{
			stringBuilder.Append(webUrl);
			stringBuilder = EnsureTrailingSlash(stringBuilder);
			stringBuilder.Append(SPUtility.ContextLayoutsFolder);
			num = "~siteLayouts/".Length;
		}
		else
		{
			if (!prefixedUrl.StartsWith("~siteCollectionLayouts/", StringComparison.OrdinalIgnoreCase))
			{
				return prefixedUrl;
			}
			stringBuilder.Append(siteUrl);
			stringBuilder = EnsureTrailingSlash(stringBuilder);
			stringBuilder.Append(SPUtility.ContextLayoutsFolder);
			num = "~siteCollectionLayouts/".Length;
		}
		stringBuilder = EnsureTrailingSlash(stringBuilder);
		stringBuilder.Append(prefixedUrl.Substring(num));
		return stringBuilder.ToString();
	}

	private string FormUrnFromItem(OneTaskProperties currentTask)
	{
		if (__ActivationProperties == null || __ActivationProperties.TaskListId.Equals(Guid.Empty) || currentTask.TaskItemId == 0)
		{
			return string.Empty;
		}
		string text = string.Empty;
		if (ContentTypeToCreate != null)
		{
			text = ContentTypeToCreate.EditFormUrl;
		}
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		if (!text.StartsWith("http:", StringComparison.OrdinalIgnoreCase) && !text.StartsWith("https:", StringComparison.OrdinalIgnoreCase))
		{
			if (text.StartsWith("~", StringComparison.Ordinal))
			{
				text = ResolvePrefixedLayoutsUrl(text, SuperWeb.ServerRelativeUrl, SuperWeb.Site.ServerRelativeUrl);
			}
			if (!text.StartsWith("/", StringComparison.Ordinal))
			{
				text = SPUrlUtility.CombineUrl(SuperWeb.ServerRelativeUrl, text);
			}
			text = SuperWeb.Site.MakeFullUrl(text);
		}
		StringBuilder stringBuilder = new StringBuilder(text);
		if (text.Contains("?"))
		{
			if (!text.EndsWith("&", StringComparison.Ordinal))
			{
				stringBuilder.Append("&");
			}
		}
		else
		{
			stringBuilder.Append("?");
		}
		stringBuilder.Append("List=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(__ActivationProperties.TaskListId.ToString("B", CultureInfo.InvariantCulture)));
		stringBuilder.Append("&ID=");
		stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(currentTask.TaskItemId.ToString(CultureInfo.InvariantCulture)));
		return stringBuilder.ToString();
	}

	private void StartOnTaskPending(OneTaskProperties currentTask, ActivityExecutionContext context)
	{
		if (!currentTask._doneWaiting)
		{
			UpdateTaskPropertiesWithKnownDefaults(currentTask);
			if (base.Activities.Find(IsOnTaskPending) is OnTaskPending { Enabled: not false } onTaskPending)
			{
				ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskPending);
				ExecutionGuids.Add(activityExecutionContext.ContextGuid);
				currentTask.ExecutionId = activityExecutionContext.ContextGuid;
				((OnTaskPending)activityExecutionContext.Activity).TaskGuid = currentTask._taskId;
				Hashtable hashtable = new Hashtable();
				CloneWithFieldsAvailableByInternalName(currentTask._creationProperties.ExtendedProperties, hashtable);
				((OnTaskPending)activityExecutionContext.Activity).TaskHashtable = hashtable;
				activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskPendingListener(this));
				activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
			}
		}
	}

	void IActivityEventListener<QueueEventArgs>.OnEvent(object sender, QueueEventArgs qea)
	{
		ActivityExecutionContext activityExecutionContext = (ActivityExecutionContext)sender;
		OfficeTask officeTask = activityExecutionContext.Activity as OfficeTask;
		if (qea == null)
		{
			throw new ArgumentNullException("qea");
		}
		foreach (OneTaskProperties taskProperty in officeTask.TaskProperties)
		{
			if (object.Equals(qea.QueueName, taskProperty._taskTimeoutSubscriptionId))
			{
				HandleTimerSubscriptionChange(activityExecutionContext, taskProperty);
				return;
			}
		}
		EventQueueName eventQueueName = qea.QueueName as EventQueueName;
		CorrelationProperty[] correlationValues = eventQueueName.GetCorrelationValues();
		Guid guid = Guid.Empty;
		Guid guid2 = Guid.Empty;
		CorrelationProperty[] array = correlationValues;
		foreach (CorrelationProperty correlationProperty in array)
		{
			if (correlationProperty.Name == "taskId" && correlationProperty.Value is Guid)
			{
				guid = (Guid)correlationProperty.Value;
				break;
			}
			if (correlationProperty.Name == "modificationId" && correlationProperty.Value is Guid)
			{
				guid2 = (Guid)correlationProperty.Value;
				break;
			}
		}
		if (!object.Equals(guid2, Guid.Empty))
		{
			HandleWorkflowModificationSubscriptionChange(guid2, activityExecutionContext, eventQueueName);
		}
		else if (!object.Equals(guid, Guid.Empty))
		{
			HandleTaskSubscriptionChange(guid, activityExecutionContext, eventQueueName);
		}
	}

	private bool IsOverdueRepeatAllowed()
	{
		if (OverdueRepeat != OverdueRepeat.Off)
		{
			if (OverdueRepeatTimes != -1.0)
			{
				return CompletedOverdueRepeatCount < OverdueRepeatTimes;
			}
			return true;
		}
		return false;
	}

	private void HandleTimerSubscriptionChange(ActivityExecutionContext context, OneTaskProperties currentTask)
	{
		OfficeTask officeTask = context.Activity as OfficeTask;
		if (officeTask.ExecutionStatus != ActivityExecutionStatus.Executing)
		{
			return;
		}
		if (!IsOverdueRepeatAllowed())
		{
			DeleteTimeoutEventSubscription(context, currentTask);
			return;
		}
		if (base.Activities.Find(IsOnTaskExpired) is OnTaskExpired { Enabled: not false } onTaskExpired)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskExpired);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			Hashtable hashtable = new Hashtable();
			CloneWithFieldsAvailableByInternalName(currentTask._afterProperties.ExtendedProperties, hashtable);
			((OnTaskExpired)activityExecutionContext.Activity).TaskHashtable = hashtable;
			((OnTaskExpired)activityExecutionContext.Activity).TaskGuid = currentTask._taskId;
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskExpiredListener(this));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
		CompletedOverdueRepeatCount += 1.0;
		DateTime taskTimeout = currentTask._taskTimeout;
		double durationValue = 1.0;
		DateTime duedate = CalculateDurationBasedDueDate(taskTimeout, OverdueRepeat switch
		{
			OverdueRepeat.Daily => DurationUnit.Day, 
			OverdueRepeat.Monthly => DurationUnit.Month, 
			_ => DurationUnit.Week, 
		}, durationValue);
		UpdateDueDate(context, currentTask, duedate);
	}

	private void WriteConsolidatedCommentsLine(string comment)
	{
		if (!string.IsNullOrEmpty(ConsolidatedComments))
		{
			ConsolidatedComments += "<br /><br />";
		}
		ConsolidatedComments += comment;
	}

	private void HandleTaskSubscriptionChange(Guid correlationGuidtaskId, ActivityExecutionContext context, EventQueueName queueName)
	{
		OneTaskProperties oneTaskProperties = null;
		OfficeTask officeTask = context.Activity as OfficeTask;
		foreach (OneTaskProperties taskProperty in officeTask.TaskProperties)
		{
			if (object.Equals(correlationGuidtaskId, taskProperty._taskId))
			{
				oneTaskProperties = taskProperty;
				break;
			}
		}
		if (officeTask == null || oneTaskProperties == null || officeTask.ExecutionStatus != ActivityExecutionStatus.Executing)
		{
			return;
		}
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		WorkflowQueue workflowQueue = service.GetWorkflowQueue(queueName);
		if (!(workflowQueue.Dequeue() is IMethodMessage { ArgCount: 2, Args: var args }))
		{
			return;
		}
		SPTaskServiceEventArgs e = args[1] as SPTaskServiceEventArgs;
		string executor = e.executor;
		Contact contact = ContactFromUserName(executor);
		if (queueName.MethodName.Equals("OnTaskChanged"))
		{
			if (!IsChangeAllowed(context, oneTaskProperties._taskId, oneTaskProperties._creationProperties, oneTaskProperties._afterProperties, executor, out oneTaskProperties._reason))
			{
				if (!(context.GetService(typeof(ITaskService)) is ITaskService taskService))
				{
					throw new ArgumentNullException("taskService");
				}
				taskService.RollbackTask(oneTaskProperties._taskId, oneTaskProperties._reason);
				return;
			}
			if (IsChangeRequest(args[1] as ExternalDataEventArgs, out var newAssignee, out var description, out var newDueDate))
			{
				ULS.SendTraceTag(3540869u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask HandleTaskSubscriptionChange: Handling a task change request for task {0} for instance {1}", oneTaskProperties._taskId, base.WorkflowInstanceId);
				if (!AllowChangeRequest)
				{
					ULS.SendTraceTag(3540870u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask HandleTaskSubscriptionChange: Rolling back task because a change request is not allowed for task {0} for instance {1}", oneTaskProperties._taskId, base.WorkflowInstanceId);
					ITaskService service2 = context.GetService<ITaskService>();
					service2.RollbackTask(oneTaskProperties._taskId, oneTaskProperties._reason);
					return;
				}
				oneTaskProperties._outcome = string.Format(CurrentCulture, SR.GetString(SR.Ids.TaskOutcomeChangeRequested, CurrentUICulture), new object[2] { contact.DisplayName, newAssignee.DisplayName });
				SPWorkflowTaskProperties beforeProperties = e.beforeProperties;
				Contact contact2 = ContactFromUserName(beforeProperties.AssignedTo);
				string description2 = string.Format(CurrentCulture, SR.GetString(SR.Ids.HistoryMessageForTaskChangeRequested, CurrentUICulture), new object[3] { contact2.DisplayName, contact.DisplayName, description });
				DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
				ISharePointService service3 = context.GetService<ISharePointService>();
				service3.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.TaskCompleted, contact.PrincipalID, dateTime.Subtract(oneTaskProperties._creationProperties.StartDate), oneTaskProperties._outcome, description2, null);
				string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnChangeRequested, CurrentUICulture), new object[3]
				{
					oneTaskProperties._outcome,
					dateTime.ToString("g", CurrentCulture),
					description
				});
				WriteConsolidatedCommentsLine(comment);
				RequestChange(oneTaskProperties, newAssignee, description, newDueDate);
			}
			if (IsReassignTask(args[1] as ExternalDataEventArgs, out newAssignee, out description, out newDueDate))
			{
				ULS.SendTraceTag(3540871u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask HandleTaskSubscriptionChange: Handling a task reassign request for task {0} for instance {1}", oneTaskProperties._taskId, base.WorkflowInstanceId);
				if (!AllowReassign)
				{
					ULS.SendTraceTag(3540872u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask HandleTaskSubscriptionChange: Rolling back task because reassign is not allowed for task {0} for instance {1}", oneTaskProperties._taskId, base.WorkflowInstanceId);
					ITaskService service4 = context.GetService<ITaskService>();
					service4.RollbackTask(oneTaskProperties._taskId, oneTaskProperties._reason);
					return;
				}
				oneTaskProperties._outcome = string.Format(CurrentCulture, SR.GetString(SR.Ids.TaskOutcomeChangeDelegated, CurrentUICulture), new object[2] { contact.DisplayName, newAssignee.DisplayName });
				SPWorkflowTaskProperties beforeProperties2 = e.beforeProperties;
				Contact contact3 = ContactFromUserName(beforeProperties2.AssignedTo);
				string description3 = string.Format(CurrentCulture, SR.GetString(SR.Ids.HistoryMessageForTaskDelegated, CurrentUICulture), new object[3] { contact3.DisplayName, contact.DisplayName, description });
				DateTime dateTime2 = DateTimeAsLocal(__Context, DateTime.UtcNow);
				ISharePointService service5 = context.GetService<ISharePointService>();
				service5.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.TaskCompleted, contact.PrincipalID, dateTime2.Subtract(oneTaskProperties._creationProperties.StartDate), oneTaskProperties._outcome, description3, null);
				string comment2 = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnTaskReassigned, CurrentUICulture), new object[3]
				{
					oneTaskProperties._outcome,
					dateTime2.ToString("g", CurrentCulture),
					description
				});
				WriteConsolidatedCommentsLine(comment2);
				ReassignTask(oneTaskProperties, newAssignee, description, newDueDate);
			}
			OnMyTaskChanged(oneTaskProperties, context, args[1] as ExternalDataEventArgs);
			FinishHandlingTaskSubscriptionChange(context, oneTaskProperties);
		}
		else if (queueName.MethodName.Equals("OnTaskDeleted"))
		{
			ULS.SendTraceTag(3540873u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask HandleTaskSubscriptionChange: Handling task deleted change for task {0} for instance {1}", oneTaskProperties._taskId, base.WorkflowInstanceId);
			HandleTaskDeletedChange(context, oneTaskProperties, e, contact);
		}
	}

	private void HandleTaskDeletedChange(ActivityExecutionContext context, OneTaskProperties currentTask, SPTaskServiceEventArgs changeArgs, Contact executor)
	{
		Contact contact = ContactFromUserName(currentTask._afterProperties.AssignedTo);
		DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
		string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnTaskDeleted, CurrentUICulture), new object[3]
		{
			executor.DisplayName,
			dateTime.ToString("g", CurrentCulture),
			contact.DisplayName
		});
		WriteConsolidatedCommentsLine(comment);
		currentTask._gotDeleted = true;
		currentTask._executor = changeArgs.executor;
		UpdateTaskProperties(context, currentTask, changeArgs.afterProperties);
		IncrementDeleteCount();
		if (!string.IsNullOrEmpty(TaskDeletedOutcome))
		{
			currentTask._afterProperties.ExtendedProperties[SPBuiltInFieldId.WorkflowOutcome] = TaskDeletedOutcome;
		}
		if (base.Activities.Find(IsOnTaskDeleted) is OnTaskDeleted { Enabled: not false } onTaskDeleted)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskDeleted);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			Hashtable hashtable = new Hashtable();
			currentTask._afterProperties.ExtendedProperties[SPBuiltInFieldId.Editor] = currentTask._executor;
			CloneWithFieldsAvailableByInternalName(currentTask._afterProperties.ExtendedProperties, hashtable);
			((OnTaskDeleted)activityExecutionContext.Activity).TaskHashtable = hashtable;
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskDeletedListener(this, currentTask));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
		else
		{
			FinishHandlingTaskSubscriptionChange(context, currentTask);
		}
	}

	internal void FinishHandlingTaskSubscriptionChangeWithCatch(ActivityExecutionContext context, OneTaskProperties currentTask)
	{
		try
		{
			FinishHandlingTaskSubscriptionChange(context, currentTask);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	internal void FinishHandlingTaskSubscriptionChange(ActivityExecutionContext context, OneTaskProperties currentTask)
	{
		if (currentTask._gotDeleted)
		{
			currentTask._doneWaiting = true;
		}
		if (currentTask._gotChanged)
		{
			currentTask._doneWaiting = IsTaskCompleted(context, currentTask._taskId, currentTask._creationProperties, currentTask._afterProperties.ExtendedProperties, currentTask._executor, out currentTask._outcome);
		}
		if (currentTask._doneWaiting)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskDoneWaiting, (EventArgs)new TaskDoEventArgs(currentTask));
		}
		currentTask._gotChanged = false;
	}

	internal static bool GetParam(Hashtable parameters, string key, out string value)
	{
		value = parameters[key] as string;
		return !string.IsNullOrEmpty(value);
	}

	private void HandleWorkflowModificationSubscriptionChange(Guid correlationGuidmodId, ActivityExecutionContext context, EventQueueName queueName)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		WorkflowQueue workflowQueue = service.GetWorkflowQueue(queueName);
		IMethodMessage methodMessage = workflowQueue.Dequeue() as IMethodMessage;
		string modContextData = string.Empty;
		string modUser = string.Empty;
		if (methodMessage != null && methodMessage.ArgCount == 2)
		{
			object[] args = methodMessage.Args;
			SPModificationEventArgs e = args[1] as SPModificationEventArgs;
			modContextData = e.data;
			modUser = e.user;
		}
		if (object.Equals(correlationGuidmodId, UpdateReviewersModification))
		{
			HandleUpdateReviewersModificationChange(context, modContextData, modUser);
		}
		if (object.Equals(correlationGuidmodId, UpdateAllTasksModification))
		{
			HandleUpdateAllTasksModificationChange(context, modContextData, modUser);
		}
		if (object.Equals(correlationGuidmodId, CancelApprovalModification))
		{
			HandleCancelTaskProcessModificationChange(context, modUser);
		}
	}

	private void HandleUpdateReviewersModificationChange(ActivityExecutionContext context, string modContextData, string modUser)
	{
		ISharePointService service = context.GetService<ISharePointService>();
		Hashtable hashtable = Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlToHashtable(modContextData);
		Contact modifier = null;
		int modUserId = -1;
		ModifierInfoFromModUser(modUser, out modUserId, out modifier);
		if (GetParam(hashtable, "ExpandGroups", out var value))
		{
			ExpandGroups = value == "true";
		}
		string assignmentString = "<my:Assignments xmlns:my=\"http://schemas.microsoft.com/office/infopath/2003/myXSD\">" + (string)hashtable["NewAssignments"] + "</my:Assignments>";
		Assignments.UpdateFromString(SuperWeb, ItemId, assignmentString);
		Assignments.CurrentStage.ActivateStage(ExpandGroups, SuperWeb, CurrentUICulture, Convert.ToInt32(AssignedTaskCount + (double)TaskBehaviorCount));
		ULS.SendTraceTag(6370896u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask: Change task assignments to {0}", DumpAssignments());
		StringBuilder stringBuilder = new StringBuilder();
		for (int i = 0; i < Assignments.FutureAssignees.Count; i++)
		{
			stringBuilder.Append(Assignments.FutureAssignees[i].DisplayName);
			if (i != Assignments.FutureAssignees.Count - 1)
			{
				stringBuilder.Append(", ");
			}
		}
		string value2;
		string text = ((!GetParam(hashtable, "NotificationMessage", out value2)) ? string.Empty : value2);
		if (string.Compare(Comments, text, StringComparison.Ordinal) != 0)
		{
			Comments = text;
			DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
			string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnRequestUpdated, CurrentUICulture), new object[3]
			{
				modifier.DisplayName,
				dateTime.ToString("g", CurrentCulture),
				text
			});
			WriteConsolidatedCommentsLine(comment);
		}
		if (GetParam(hashtable, "DueDateforAllTasks", out var value3))
		{
			DateTime dateTime2 = Microsoft.Office.Workflow.FormUtil.ToDate(value3);
			if (dateTime2.Kind == DateTimeKind.Unspecified)
			{
				dateTime2 = DateTime.SpecifyKind(dateTime2, DateTimeKind.Local);
			}
			DueDate = dateTime2;
		}
		else
		{
			DueDate = DateTime.MinValue;
		}
		if (GetParam(hashtable, "DurationUnits", out var value4) && !string.IsNullOrEmpty(value4))
		{
			DurationUnit durationUnit = (DurationUnit)Enum.Parse(typeof(DurationUnit), value4);
			DurationUnit = durationUnit;
		}
		if (GetParam(hashtable, "DurationforSerialTasks", out var value5))
		{
			if (!string.IsNullOrEmpty(value5))
			{
				double duration = double.Parse(value5, CultureInfo.InvariantCulture);
				Duration = duration;
			}
		}
		else
		{
			Duration = 0.0;
		}
		SR.Ids ids = SR.Ids.IDS_Null;
		object[] array = null;
		if (Item != null)
		{
			ids = SR.Ids.HistoryMessageForModificationUpdateReviewers;
			array = new object[4]
			{
				TaskProcessName,
				stringBuilder.ToString(),
				modifier.DisplayName,
				ItemTitleNotEncoded
			};
		}
		else
		{
			ids = SR.Ids.HistoryMessageForModificationUpdateReviewersNoItem;
			array = new object[3]
			{
				TaskProcessName,
				stringBuilder.ToString(),
				modifier.DisplayName
			};
		}
		string description = string.Format(CurrentCulture, SR.GetString(ids, CurrentUICulture), array);
		service.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowComment, modUserId, TimeSpan.MinValue, string.Empty, description, null);
		EnableModificationUpdateReviewers(context);
		if (Assignments.CurrentStage.ExistMoreTasksToAssign)
		{
			ITaskService taskService = (ITaskService)context.GetService(typeof(ITaskService));
			AssignTasksOrFinishOfficeTask(context, taskService);
		}
	}

	private void HandleUpdateAllTasksModificationChange(ActivityExecutionContext context, string modContextData, string modUser)
	{
		ITaskService service = context.GetService<ITaskService>();
		ISharePointService service2 = context.GetService<ISharePointService>();
		Hashtable parameters = Microsoft.SharePoint.WorkflowUtil.XmlUtil.XmlToHashtable(modContextData);
		Contact modifier = null;
		int modUserId = -1;
		ModifierInfoFromModUser(modUser, out modUserId, out modifier);
		SPWorkflowTaskProperties sPWorkflowTaskProperties = new SPWorkflowTaskProperties();
		DateTime dueDate = DateTime.MinValue;
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (taskProperty.IsTaskStarted && !taskProperty._doneWaiting)
			{
				dueDate = taskProperty._afterProperties.DueDate;
				break;
			}
		}
		string value;
		DurationUnit durationUnit = (GetParam(parameters, "DurationUnits", out value) ? ((DurationUnit)Enum.Parse(typeof(DurationUnit), value)) : DurationUnit.Day);
		double num = 0.0;
		if (GetParam(parameters, "DurationforSerialTasks", out var value2))
		{
			num = double.Parse(value2, CultureInfo.InvariantCulture);
			DateTime dueDate2 = CalculateDueDate(DateTime.MinValue, durationUnit, num, __Context);
			sPWorkflowTaskProperties.DueDate = dueDate2;
		}
		else
		{
			sPWorkflowTaskProperties.DueDate = dueDate;
		}
		string value3 = null;
		string text = ((!GetParam(parameters, "Description", out value3)) ? string.Empty : value3);
		if (string.Compare(sPWorkflowTaskProperties.Description, text, StringComparison.Ordinal) != 0)
		{
			sPWorkflowTaskProperties.Description = text;
			DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
			string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnRequestUpdated, CurrentUICulture), new object[3]
			{
				modifier.DisplayName,
				dateTime.ToString("g", CurrentCulture),
				text
			});
			WriteConsolidatedCommentsLine(comment);
			sPWorkflowTaskProperties.ExtendedProperties["FieldName_ConsolidatedComments"] = ConsolidatedComments;
		}
		sPWorkflowTaskProperties.ExtendedProperties["BodyText"] = sPWorkflowTaskProperties.Description;
		object obj = ((sPWorkflowTaskProperties.DueDate != DateTime.MinValue) ? sPWorkflowTaskProperties.DueDate.ToString(CurrentCulture) : SR.GetString(SR.Ids.HistoryTaskCreatedNilDueDate, CurrentUICulture));
		SR.Ids ids = SR.Ids.IDS_Null;
		object[] array = null;
		if (Item != null)
		{
			ids = SR.Ids.HistoryMessageForModificationUpdateTasks;
			array = new object[5] { TaskProcessName, value3, modifier.DisplayName, obj, ItemTitleNotEncoded };
		}
		else
		{
			ids = SR.Ids.HistoryMessageForModificationUpdateTasksNoItem;
			array = new object[4] { TaskProcessName, value3, modifier.DisplayName, obj };
		}
		string description = string.Format(CurrentCulture, SR.GetString(ids, CurrentUICulture), array);
		service2.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowComment, modUserId, TimeSpan.MinValue, string.Empty, description, null);
		foreach (OneTaskProperties taskProperty2 in TaskProperties)
		{
			if (!taskProperty2._doneWaiting)
			{
				if (sPWorkflowTaskProperties.DueDate == DateTime.MinValue)
				{
					sPWorkflowTaskProperties.ExtendedProperties[SPBuiltInFieldId.TaskDueDate] = null;
				}
				service.UpdateTask(taskProperty2._taskId, sPWorkflowTaskProperties);
				UpdateTaskProperties(context, taskProperty2, sPWorkflowTaskProperties);
				OneTaskProperties oneTaskProperties = taskProperty2;
				while (oneTaskProperties.CreateOnComplete != null)
				{
					oneTaskProperties = oneTaskProperties.CreateOnComplete;
					UpdateTaskPropertiesSubObject(oneTaskProperties, oneTaskProperties._creationProperties, sPWorkflowTaskProperties);
				}
			}
		}
		EnableModificationUpdateAllTasks(context);
	}

	private void HandleCancelTaskProcessModificationChange(ActivityExecutionContext context, string modUser)
	{
		ISharePointService service = context.GetService<ISharePointService>();
		Contact modifier = null;
		int modUserId = -1;
		ModifierInfoFromModUser(modUser, out modUserId, out modifier);
		service.LogToHistoryList(description: (Item == null) ? string.Format(CurrentCulture, SR.GetString(SR.Ids.HistoryMessageForTaskProcessCancelNoItem, CurrentUICulture), new object[3] { TaskProcessName, ItemName, modifier.DisplayName }) : string.Format(CurrentCulture, SR.GetString(SR.Ids.HistoryMessageForTaskProcessCancel, CurrentUICulture), new object[3] { TaskProcessName, ItemName, modifier.DisplayName }), workflowId: base.WorkflowInstanceId, eventId: SPWorkflowHistoryEventType.WorkflowComment, userId: modUserId, duration: TimeSpan.MinValue, outcome: SR.GetString(SR.Ids.HistoryOutcomeForTaskProcessCancel, CurrentUICulture), otherData: null);
		if (!ApprovalCompletedStarted)
		{
			ApprovalCompletedStarted = true;
			RemoveAllModifications(context);
			CancelAllChildTasks(context);
			TaskProcessWasCanceled = true;
			if (base.Activities.Find(IsOnTaskProcessCanceled) is OnTaskProcessCanceled activity)
			{
				ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(activity);
				ExecutionGuids.Add(activityExecutionContext.ContextGuid);
				activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskProcessCanceledListener(this));
				activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
			}
			else
			{
				FinalComplete(context);
			}
		}
	}

	private void ModifierInfoFromModUser(string modUser, out int modUserId, out Contact modifier)
	{
		modUserId = -1;
		modifier = ContactFromUserName(modUser, SuperWeb);
		if (modifier.IsSPUser)
		{
			modUserId = modifier.PrincipalID;
		}
		if (modUserId == -1 && SuperWeb != null && modifier.GetPrincipal(SuperWeb) is SPUser sPUser)
		{
			modUserId = sPUser.ID;
		}
	}

	private void CancelAllChildTasks(ActivityExecutionContext context)
	{
		ITaskService service = context.GetService<ITaskService>();
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (taskProperty.IsTaskStarted && !taskProperty._doneWaiting && OnTaskCanceled(context, taskProperty._taskId, taskProperty._creationProperties, out var outcome))
			{
				taskProperty._outcome = outcome;
				ProcessTaskCompletion(service, taskProperty);
				taskProperty._doneWaiting = true;
			}
		}
	}

	private void ProcessTaskDoneWaiting(object sender, EventArgs e)
	{
		ActivityExecutionContext activityExecutionContext = sender as ActivityExecutionContext;
		TaskDoEventArgs e2 = e as TaskDoEventArgs;
		if (activityExecutionContext != null && e2 != null)
		{
			OneTaskProperties taskToDo = e2.TaskToDo;
			ITaskService service = activityExecutionContext.GetService<ITaskService>();
			taskToDo._doneWaiting = true;
			List<CorrelationProperty> list = new List<CorrelationProperty>();
			list.Add(new CorrelationProperty("taskId", taskToDo._taskId));
			EventQueueName queueId = new EventQueueName(typeof(ITaskService), "OnTaskChanged", list);
			SubscriptionHelper.DeleteExternalEventSubscription(activityExecutionContext, this, queueId, taskToDo._taskChangedSubscriptionId);
			queueId = new EventQueueName(typeof(ITaskService), "OnTaskDeleted", list);
			SubscriptionHelper.DeleteExternalEventSubscription(activityExecutionContext, this, queueId, taskToDo._taskDeletedSubscriptionId);
			if (taskToDo._taskTimeoutSubscriptionId != Guid.Empty)
			{
				DeleteTimeoutEventSubscription(activityExecutionContext, taskToDo);
			}
			if (!object.Equals(taskToDo.ExecutionId, Guid.Empty))
			{
				CancelChild(taskToDo.ExecutionId, activityExecutionContext);
				taskToDo.ExecutionId = Guid.Empty;
			}
			if (base.Activities.Find(IsOnTaskCompleted) is OnTaskCompleted { Enabled: not false } onTaskCompleted)
			{
				ActivityExecutionContext activityExecutionContext2 = activityExecutionContext.ExecutionContextManager.CreateExecutionContext(onTaskCompleted);
				ExecutionGuids.Add(activityExecutionContext2.ContextGuid);
				Hashtable hashtable = new Hashtable();
				taskToDo._afterProperties.ExtendedProperties[SPBuiltInFieldId.Editor] = taskToDo._executor;
				CloneWithFieldsAvailableByInternalName(taskToDo._afterProperties.ExtendedProperties, hashtable);
				((OnTaskCompleted)activityExecutionContext2.Activity).TaskHashtable = hashtable;
				((OnTaskCompleted)activityExecutionContext2.Activity).TaskGuid = taskToDo._taskId;
				activityExecutionContext2.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskCompletedListener(this, taskToDo));
				activityExecutionContext2.ExecuteActivity(activityExecutionContext2.Activity);
			}
			else
			{
				FinishCompletingOneTask(taskToDo, activityExecutionContext, service);
			}
		}
	}

	internal void FinishCompletingOneTaskWithCatch(OneTaskProperties currentTask, ActivityExecutionContext context, ITaskService taskInterface)
	{
		try
		{
			FinishCompletingOneTask(currentTask, context, taskInterface);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	private void FinishCompletingOneTask(OneTaskProperties currentTask, ActivityExecutionContext context, ITaskService taskInterface)
	{
		if (currentTask.CompletionIncrementsCompletionCount)
		{
			CompletedTaskCount += 1.0;
		}
		else
		{
			TaskBehaviorCount++;
		}
		ProcessTaskCompletion(taskInterface, currentTask);
		if (base.Activities.Find(IsCheckExitConditions) is CheckExitConditions { Enabled: not false } checkExitConditions)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(checkExitConditions);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new CheckExitConditionsListener(this, currentTask));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
		else
		{
			DoneCheckingExitConditions(context, taskInterface, currentTask);
		}
	}

	private void IncrementDeleteCount()
	{
		DeletedTaskCount += 1.0;
		if (!string.IsNullOrEmpty(TaskDeletedOutcome))
		{
			IncrementOutcome(TaskDeletedOutcome);
		}
	}

	private void IncrementOutcome(string taskResult)
	{
		if (TaskResults.Contains(taskResult))
		{
			TaskResults[taskResult] = (int)TaskResults[taskResult] + 1;
		}
		else
		{
			TaskResults[taskResult] = 1;
		}
	}

	internal void DoneCheckingExitConditionsWithCatch(ActivityExecutionContext context, ITaskService taskInterface, OneTaskProperties currentTask)
	{
		try
		{
			DoneCheckingExitConditions(context, taskInterface, currentTask);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	private void DoneCheckingExitConditions(ActivityExecutionContext context, ITaskService taskInterface, OneTaskProperties currentTask)
	{
		if (currentTask.CreateOnComplete != null)
		{
			OneTaskProperties createOnComplete = currentTask.CreateOnComplete;
			createOnComplete.CreationIncrementsAssignmentCount = false;
			TaskProperties.Insert(TaskProperties.IndexOf(currentTask) + 1, createOnComplete);
			AssignOneTask(context, taskInterface, createOnComplete);
		}
		if (AllTasksCompleted())
		{
			AssignTasksOrFinishOfficeTask(context, taskInterface);
		}
	}

	private void RemoveAllModifications(ActivityExecutionContext context)
	{
		if (AllowEnableModificationUpdateReviewers())
		{
			List<CorrelationProperty> list = new List<CorrelationProperty>();
			list.Add(new CorrelationProperty("modificationId", UpdateReviewersModification));
			EventQueueName queueId = new EventQueueName(typeof(IWorkflowModificationService), "OnWorkflowModified", list);
			SubscriptionHelper.DeleteExternalEventSubscription(context, this, queueId, UpdateReviewersSubscription);
		}
		if (AllowEnableModificationUpdateAllTasks())
		{
			List<CorrelationProperty> list2 = new List<CorrelationProperty>();
			list2.Add(new CorrelationProperty("modificationId", UpdateAllTasksModification));
			EventQueueName queueId2 = new EventQueueName(typeof(IWorkflowModificationService), "OnWorkflowModified", list2);
			SubscriptionHelper.DeleteExternalEventSubscription(context, this, queueId2, UpdateAllTasksSubscription);
		}
		if (AllowEnableWorkflowModificationCancelTaskProcess())
		{
			List<CorrelationProperty> list3 = new List<CorrelationProperty>();
			list3.Add(new CorrelationProperty("modificationId", CancelApprovalModification));
			EventQueueName queueId3 = new EventQueueName(typeof(IWorkflowModificationService), "OnWorkflowModified", list3);
			SubscriptionHelper.DeleteExternalEventSubscription(context, this, queueId3, CancelApprovalSubscription);
		}
	}

	private void FinishOfficeTask(ActivityExecutionContext context)
	{
		if (ApprovalCompletedStarted)
		{
			FinalComplete(context);
			return;
		}
		ApprovalCompletedStarted = true;
		RemoveAllModifications(context);
		CancelAllChildTasks(context);
		if (base.Activities.Find(IsOnTaskProcessCompleted) is OnTaskProcessCompleted { Enabled: not false } onTaskProcessCompleted)
		{
			ActivityExecutionContext activityExecutionContext = context.ExecutionContextManager.CreateExecutionContext(onTaskProcessCompleted);
			ExecutionGuids.Add(activityExecutionContext.ContextGuid);
			activityExecutionContext.Activity.RegisterForStatusChange(Activity.ClosedEvent, new OnTaskProcessCompletedListener(this));
			activityExecutionContext.ExecuteActivity(activityExecutionContext.Activity);
		}
		else
		{
			FinalComplete(context);
		}
	}

	internal void FinalCompleteWithCatch(ActivityExecutionContext context)
	{
		try
		{
			FinalComplete(context);
		}
		catch (Exception e)
		{
			Invoke((EventHandler<EventArgs>)ProcessTaskError, (EventArgs)new ExceptionEventArgs(e));
		}
	}

	internal void FinalComplete(ActivityExecutionContext context)
	{
		if (!CancelAllChildren(context))
		{
			context.CloseActivity();
			return;
		}
		lock (this)
		{
			if (closeCount == 0)
			{
				OfficeTask officeTask = context.Activity as OfficeTask;
				closeCount = ((officeTask != null) ? (officeTask.Activities.Count * 3 + 50) : 50);
				Invoke(FinalClose, EventArgs.Empty);
			}
		}
	}

	private void FinalClose(object sender, EventArgs eventArgs)
	{
		if (!(sender is ActivityExecutionContext activityExecutionContext))
		{
			return;
		}
		lock (this)
		{
			if (closeCount > 0)
			{
				closeCount--;
				Invoke(FinalClose, EventArgs.Empty);
			}
			else
			{
				activityExecutionContext.CloseActivity();
			}
		}
	}

	private void ProcessTaskError(object sender, EventArgs e)
	{
		ActivityExecutionContext activityExecutionContext = sender as ActivityExecutionContext;
		ExceptionEventArgs e2 = e as ExceptionEventArgs;
		if (activityExecutionContext == null || e2 == null)
		{
			return;
		}
		throw e2.TheException;
	}

	private SPField FieldFromFieldId(Guid fieldId)
	{
		if (object.Equals(fieldId, Guid.Empty))
		{
			return null;
		}
		SPField result = null;
		if (ContentTypeFields != null && ContentTypeFields.Contains(fieldId))
		{
			result = ContentTypeFields[fieldId];
		}
		else if (WebFields != null && WebFields.Contains(fieldId))
		{
			result = WebFields[fieldId];
		}
		return result;
	}

	private string StaticNameFromFieldId(Guid fieldId)
	{
		if (object.Equals(fieldId, Guid.Empty))
		{
			return null;
		}
		string text = string.Empty;
		if (ContentTypeFieldLinks != null)
		{
			SPFieldLink sPFieldLink = ContentTypeFieldLinks[fieldId];
			if (sPFieldLink != null)
			{
				text = sPFieldLink.Name;
			}
		}
		if (string.IsNullOrEmpty(text) && WebFields != null && WebFields.Contains(fieldId))
		{
			text = WebFields[fieldId].StaticName;
		}
		return text;
	}

	private void CloneWithFieldsAvailableByInternalName(Hashtable htOrig, Hashtable htDest)
	{
		htDest.Clear();
		foreach (object key in htOrig.Keys)
		{
			if (!htDest.Contains(key))
			{
				htDest[key] = htOrig[key];
			}
			if (key is Guid fieldId)
			{
				string text = StaticNameFromFieldId(fieldId);
				if (!string.IsNullOrEmpty(text))
				{
					htDest[text] = htOrig[key];
				}
			}
		}
	}

	private Hashtable MergeHashtablesWithSchema(Hashtable beforeBehaviorExecute, Hashtable afterBehaviorExecute)
	{
		Hashtable hashtable = new Hashtable();
		foreach (object key in beforeBehaviorExecute.Keys)
		{
			string text = null;
			if (key is Guid && __ActivationProperties != null)
			{
				Guid fieldId = (Guid)key;
				string text2 = StaticNameFromFieldId(fieldId);
				if (!string.IsNullOrEmpty(text2))
				{
					text = text2;
				}
			}
			if (!afterBehaviorExecute.ContainsKey(key) && (text == null || !afterBehaviorExecute.ContainsKey(text)))
			{
				continue;
			}
			bool flag = beforeBehaviorExecute[key] == afterBehaviorExecute[key];
			bool flag2 = text == null || beforeBehaviorExecute[key] == afterBehaviorExecute[text];
			Hashtable hashtable2 = null;
			object obj = null;
			if (flag)
			{
				if (flag2)
				{
					hashtable2 = beforeBehaviorExecute;
					obj = key;
				}
				else
				{
					hashtable2 = afterBehaviorExecute;
					obj = text;
				}
			}
			else
			{
				hashtable2 = afterBehaviorExecute;
				obj = ((!flag2) ? key : key);
			}
			hashtable[key] = hashtable2[obj];
			afterBehaviorExecute.Remove(key);
			if (text != null)
			{
				afterBehaviorExecute.Remove(text);
			}
		}
		foreach (object key2 in afterBehaviorExecute.Keys)
		{
			hashtable[key2] = afterBehaviorExecute[key2];
		}
		return hashtable;
	}

	protected bool MoveToNextStage()
	{
		return Assignments.MoveToNextStage(ExpandGroups, SuperWeb, CurrentUICulture, Convert.ToInt32(AssignedTaskCount + (double)TaskBehaviorCount));
	}

	protected internal virtual void CreateTaskAssignments()
	{
		Assignments = StageContainer.CreateFromString(SuperWeb, ItemId, AssignedTo);
		DoGroupExpansionPreCheck(new Contact[0]);
	}

	internal void DoGroupExpansionPreCheck(Contact[] newReviewers)
	{
		if (ExpandGroups)
		{
			List<Contact> futureAssignees = Assignments.FutureAssignees;
			futureAssignees.AddRange(newReviewers);
			Contact[] newContacts = futureAssignees.ToArray();
			bool reachedMaxCount = false;
			newContacts = ExpandGroupsChecked(newContacts, out reachedMaxCount);
			if (reachedMaxCount)
			{
				throw new ArgumentException(SR.GetString(SR.Ids.TooManyRecipientsError, CurrentUICulture));
			}
		}
	}

	private Contact[] ExpandGroupsChecked(Contact[] newContacts, out bool reachedMaxCount)
	{
		reachedMaxCount = false;
		return Contact.ExpandGroups(SuperWeb, newContacts, Convert.ToInt32(2000.0 - (AssignedTaskCount + (double)TaskBehaviorCount)), out reachedMaxCount);
	}

	private void ProcessTaskCompletion(ITaskService taskService, OneTaskProperties currentTask)
	{
		currentTask._creationProperties = null;
		if (!currentTask._gotDeleted)
		{
			if (ShouldDelete())
			{
				ULS.SendTraceTag(3540874u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask ProcessTaskCompletion: Deleting task {0} for instance {1}", currentTask._taskId, base.WorkflowInstanceId);
				taskService.DeleteTask(currentTask._taskId);
			}
			else
			{
				ULS.SendTraceTag(3540875u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask ProcessTaskCompletion: Completing task {0} for instance {1}", currentTask._taskId, base.WorkflowInstanceId);
				taskService.CompleteTask(currentTask._taskId, currentTask._outcome);
			}
		}
	}

	private Guid CreateTaskExternalEventSubscription(ActivityExecutionContext context, string eventName, Guid taskId, out WorkflowQueue queue)
	{
		return SubscriptionHelper.CreateExternalEventSubscription(context, base.WorkflowInstanceId, typeof(ITaskService), eventName, "taskId", taskId, out queue);
	}

	private Guid CreateModificationExternalEventSubscription(ActivityExecutionContext context, string eventName, Guid modificationId, out WorkflowQueue queue)
	{
		return SubscriptionHelper.CreateExternalEventSubscription(context, base.WorkflowInstanceId, typeof(IWorkflowModificationService), eventName, "modificationId", modificationId, out queue);
	}

	private void CreateTaskTimeoutEventSubscription(ActivityExecutionContext context, Guid queueId, DateTime nextTaskEmail, out WorkflowQueue queue)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		TimerEventSubscription item = new TimerEventSubscription(queueId, base.WorkflowInstanceId, nextTaskEmail);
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

	private void DeleteTimeoutEventSubscription(ActivityExecutionContext context, OneTaskProperties currentTask)
	{
		DeleteTimeoutEventSubscription(context, currentTask._taskTimeoutSubscriptionId);
		currentTask._taskTimeoutSubscriptionId = Guid.Empty;
		currentTask._taskTimeout = DateTime.MinValue;
	}

	private void DeleteTimeoutEventSubscription(ActivityExecutionContext context, Guid subscriptionId)
	{
		WorkflowQueuingService service = context.GetService<WorkflowQueuingService>();
		WorkflowQueue workflowQueue = null;
		try
		{
			workflowQueue = service.GetWorkflowQueue(subscriptionId);
		}
		catch (ArgumentNullException)
		{
		}
		catch (InvalidOperationException)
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

	private bool IsReassignTask(ExternalDataEventArgs e, out Contact newAssignee, out string description, out object newDueDate)
	{
		return IsInlineTaskBehavior(e, "ReassignTask", "FieldName_DelegateTo", out newAssignee, out description, out newDueDate);
	}

	private bool IsChangeRequest(ExternalDataEventArgs e, out Contact newAssignee, out string description, out object newDueDate)
	{
		return IsInlineTaskBehavior(e, "ChangeRequest", "FieldName_RequestTo", out newAssignee, out description, out newDueDate);
	}

	private bool IsInlineTaskBehavior(ExternalDataEventArgs e, string taskBehavior, string assignedToProperty, out Contact newAssignee, out string description, out object newDueDate)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		newAssignee = null;
		newDueDate = null;
		SPWorkflowTaskProperties afterProperties = e2.afterProperties;
		description = string.Empty;
		string text = null;
		if (afterProperties.ExtendedProperties.ContainsKey("TaskStatus"))
		{
			text = (string)afterProperties.ExtendedProperties["TaskStatus"];
		}
		else if (afterProperties.ExtendedProperties.ContainsKey(SPBuiltInFieldId.TaskStatus))
		{
			text = (string)afterProperties.ExtendedProperties[SPBuiltInFieldId.TaskStatus];
		}
		if (taskBehavior == text)
		{
			description = (string)afterProperties.ExtendedProperties["FieldName_NewDescription"];
			string text2 = (string)afterProperties.ExtendedProperties["FieldName_NewSerialTaskDuration"];
			string value = (string)afterProperties.ExtendedProperties["FieldName_NewDurationUnits"];
			if (!string.IsNullOrEmpty(text2))
			{
				double durationValue = double.Parse(text2, CultureInfo.InvariantCulture);
				DurationUnit durationUnit = (DurationUnit)Enum.Parse(typeof(DurationUnit), value);
				newDueDate = CalculateDueDate(DateTime.MinValue, durationUnit, durationValue, __Context);
			}
			string text3 = (string)afterProperties.ExtendedProperties[assignedToProperty];
			if (string.IsNullOrEmpty(text3))
			{
				newAssignee = Contact.FromPrincipal(CurrentUser);
				return true;
			}
			Contact[] array = Contact.ToContacts(text3, SuperWeb);
			if (array.Length > 0)
			{
				newAssignee = array[0];
				return true;
			}
		}
		return false;
	}

	private void OnMyTaskChanged(OneTaskProperties currentTask, ActivityExecutionContext context, ExternalDataEventArgs e)
	{
		SPTaskServiceEventArgs e2 = (SPTaskServiceEventArgs)e;
		currentTask._executor = e2.executor;
		UpdateTaskProperties(context, currentTask, e2.afterProperties);
		currentTask._gotChanged = true;
	}

	private void UpdateTaskProperties(ActivityExecutionContext context, OneTaskProperties currentTask, SPWorkflowTaskProperties newProps)
	{
		DateTime dateTime = DateTimeAsUtc(__Context, newProps.DueDate);
		bool flag = currentTask._taskTimeout != dateTime;
		UpdateTaskPropertiesSubObject(currentTask, currentTask._afterProperties, newProps);
		if (flag)
		{
			UpdateDueDate(context, currentTask, dateTime);
		}
	}

	private static void UpdateTaskPropertiesSubObject(OneTaskProperties currentTask, SPWorkflowTaskProperties origProps, SPWorkflowTaskProperties newProps)
	{
		foreach (DictionaryEntry extendedProperty in newProps.ExtendedProperties)
		{
			if (!currentTask._unwantedProperties.ContainsKey(extendedProperty.Key))
			{
				origProps.ExtendedProperties[extendedProperty.Key] = extendedProperty.Value;
			}
		}
	}

	private void UpdateDueDate(ActivityExecutionContext context, OneTaskProperties currentTask, DateTime duedate)
	{
		if (base.ExecutionStatus != ActivityExecutionStatus.Executing)
		{
			return;
		}
		duedate = DateTimeAsUtc(__Context, duedate);
		currentTask._taskTimeout = DateTimeAsUtc(__Context, currentTask._taskTimeout);
		if (currentTask._taskTimeout == duedate)
		{
			return;
		}
		if (context == null)
		{
			Invoke((EventHandler<EventArgs>)RecastUpdateTimers, (EventArgs)new DueDateEventArgs(currentTask, duedate));
			return;
		}
		if (currentTask._taskTimeoutSubscriptionId != Guid.Empty)
		{
			DeleteTimeoutEventSubscription(context, currentTask);
		}
		WorkflowQueue queue = null;
		if (duedate > DateTime.UtcNow && IsOverdueRepeatAllowed())
		{
			currentTask._taskTimeoutSubscriptionId = Guid.NewGuid();
			currentTask._taskTimeout = duedate;
			CreateTaskTimeoutEventSubscription(context, currentTask._taskTimeoutSubscriptionId, duedate, out queue);
		}
	}

	private void RecastUpdateTimers(object sender, EventArgs eventArgs)
	{
		if (sender is ActivityExecutionContext context)
		{
			DueDateEventArgs e = (DueDateEventArgs)eventArgs;
			UpdateDueDate(context, e.CurrentTask, e.DueDate);
		}
	}

	private bool AllTasksCompleted()
	{
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (!taskProperty._doneWaiting)
			{
				return false;
			}
		}
		return true;
	}

	protected virtual bool OnTaskCanceled(ActivityExecutionContext executionContext, Guid taskId, SPWorkflowTaskProperties creationProperties, out string outcome)
	{
		outcome = SR.GetString(SR.Ids.DefaultTaskCanceledString, CurrentUICulture);
		return true;
	}

	protected virtual bool ShouldDelete()
	{
		return DeleteTasksOnComplete;
	}

	protected virtual bool IsChangeAllowed(ActivityExecutionContext context, Guid taskId, SPWorkflowTaskProperties beforeProperties, SPWorkflowTaskProperties afterProperties, string executorLogon, out string reason)
	{
		reason = null;
		if (afterProperties == null)
		{
			throw new ArgumentNullException("afterProperties");
		}
		if (__Context == null)
		{
			return true;
		}
		Contact contact = ContactFromUserName(executorLogon, SuperWeb);
		SPUser sPUser = (SPUser)contact.GetPrincipal(SuperWeb);
		int iD = sPUser.ID;
		if (iD == SuperWeb.Site.SystemAccount.ID)
		{
			return true;
		}
		if (sPUser.IsSiteAdmin)
		{
			return true;
		}
		SPUserToken utExec = null;
		try
		{
			utExec = sPUser.UserToken;
		}
		catch (SPException)
		{
		}
		if (!string.IsNullOrEmpty(afterProperties.AssignedTo))
		{
			ULS.SendTraceTag(5830799u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask checking IsChangeAllowed based on assigned to.");
			try
			{
				Guid uniqueID = Guid.Parse(__Context.TaskListGuid);
				SPList sPList = SuperWeb.Lists[uniqueID];
				SPItem itemById = sPList.GetItemById(afterProperties.TaskItemId);
				SPFieldUser sPFieldUser = (SPFieldUser)itemById.Fields["Assigned To"];
				SPFieldUserValue sPFieldUserValue = (SPFieldUserValue)sPFieldUser.GetFieldValue(itemById["Assigned To"].ToString());
				string loginName = sPFieldUserValue.User.LoginName;
				if (!afterProperties.AssignedTo.Equals(loginName))
				{
					ULS.SendTraceTag(5830800u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask's AssignedTo '{0}' is different from Task's AssignedTo '{1}'", afterProperties.AssignedTo, loginName);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(5830801u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "Couldn't confirm whether OfficeTask's AssignedTo is the same as SPTask's AssignedTo. Exception: {0}", ex2);
			}
			if (IsAllowedUserOrGroupMemeber(iD, utExec, afterProperties.AssignedTo, ref reason))
			{
				return true;
			}
		}
		if (!string.IsNullOrEmpty(TaskProcessOwner))
		{
			ULS.SendTraceTag(5830802u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask checking IsChangeAllowed based on task process owner.");
			if (IsAllowedUserOrGroupMemeber(iD, utExec, TaskProcessOwner, ref reason))
			{
				return true;
			}
		}
		if (SuperWeb.AssociatedOwnerGroup != null && !string.IsNullOrEmpty(SuperWeb.AssociatedOwnerGroup.Name))
		{
			ULS.SendTraceTag(5830803u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask checking IsChangeAllowed based on site owners group.");
			if (IsAllowedUserOrGroupMemeber(iD, utExec, SuperWeb.AssociatedOwnerGroup.Name, ref reason))
			{
				return true;
			}
		}
		if (!string.IsNullOrEmpty(reason))
		{
			string outcome = string.Format(CurrentCulture, SR.GetString(SR.Ids.ReviewRoutingHistTaskRolledBackOutcome, CurrentUICulture), new object[1] { reason });
			string description = string.Format(CurrentCulture, SR.GetString(SR.Ids.ReviewRoutingHistTaskRolledBackDesc, CurrentUICulture), new object[1] { contact.DisplayName });
			LogToHistoryList(context, SuperWeb, SPWorkflowHistoryEventType.TaskRolledBack, contact, outcome, description, TimeSpan.MinValue, Microsoft.SharePoint.WorkflowUtil.XmlUtil.HashtableToXml(afterProperties.ExtendedProperties));
		}
		return false;
	}

	private bool IsAllowedUserOrGroupMemeber(int idExecutor, SPUserToken utExec, string userOrGroupName, ref string reason)
	{
		bool result = true;
		Contact contact = ContactFromUserName(userOrGroupName, SuperWeb);
		if (contact == null)
		{
			ULS.SendTraceTag(5830804u, ULSCat.msoulscat_DLC_Workflow, ULSTraceLevel.Medium, "OfficeTask IsAllowedUserOrGroupMemeber: failed to resolve '{0}'. Returning true.", userOrGroupName);
			return true;
		}
		int iD = contact.GetPrincipal(SuperWeb).ID;
		if (idExecutor != iD)
		{
			Contact contact2 = Contact.FromPrincipalID(iD, SuperWeb);
			if (contact2.IsCollection)
			{
				if (utExec == null)
				{
					bool flag = false;
					if (contact2.PrincipalType == SPPrincipalType.SharePointGroup)
					{
						SPGroup byID = SuperWeb.Groups.GetByID(iD);
						try
						{
							byID.Users.GetByID(idExecutor);
							flag = true;
						}
						catch (SPException)
						{
						}
					}
					if (!flag)
					{
						if (string.IsNullOrEmpty(reason))
						{
							reason = SR.GetString(SR.Ids.ReviewRoutingCompletionByNonMember, CurrentUICulture);
						}
						result = false;
					}
				}
				else
				{
					using SPSite sPSite = new SPSite(SuperWeb.Site.ID, utExec);
					using SPWeb sPWeb = sPSite.OpenWeb(SuperWeb.ID);
					if (!sPWeb.IsCurrentUserMemberOfGroup(iD))
					{
						if (string.IsNullOrEmpty(reason))
						{
							reason = SR.GetString(SR.Ids.ReviewRoutingCompletionByNonMember, CurrentUICulture);
						}
						result = false;
					}
				}
			}
			else
			{
				reason = SR.GetString(SR.Ids.ReviewRoutingCompletionByWrongUser, CurrentUICulture);
				result = false;
			}
		}
		return result;
	}

	protected virtual bool IsTaskCompleted(ActivityExecutionContext context, Guid taskId, SPWorkflowTaskProperties creationProperties, Hashtable afterProperties_extendedProperties, string executor, out string outcome)
	{
		outcome = string.Empty;
		if (string.IsNullOrEmpty(Outcomes))
		{
			return true;
		}
		if (afterProperties_extendedProperties == null)
		{
			throw new ArgumentNullException("afterProperties_extendedProperties");
		}
		if (afterProperties_extendedProperties.Contains("TaskStatus"))
		{
			object obj = afterProperties_extendedProperties["TaskStatus"];
			string text = obj as string;
			if (!string.IsNullOrEmpty(text))
			{
				return ProcessResult(context, text, creationProperties, afterProperties_extendedProperties, executor, out outcome);
			}
		}
		if (afterProperties_extendedProperties.Contains(SPBuiltInFieldId.TaskStatus))
		{
			object obj2 = afterProperties_extendedProperties[SPBuiltInFieldId.TaskStatus];
			string text2 = obj2 as string;
			if (!string.IsNullOrEmpty(text2))
			{
				return ProcessResult(context, text2, creationProperties, afterProperties_extendedProperties, executor, out outcome);
			}
		}
		return false;
	}

	private void LogToHistoryList(ActivityExecutionContext context, SPWeb superWeb, SPWorkflowHistoryEventType historyEventId, Contact workflowinitiator, string outcome, string description, TimeSpan duration, string otherData)
	{
		ISharePointService service = context.GetService<ISharePointService>();
		if (service == null)
		{
			return;
		}
		if (outcome.Length > 255)
		{
			outcome = outcome.Substring(0, 252) + "...";
		}
		if (description.Length > 255)
		{
			description = description.Substring(0, 252) + "...";
		}
		SPUser sPUser = null;
		int num = -1;
		if (workflowinitiator != null && superWeb != null)
		{
			if (workflowinitiator.IsSPUser)
			{
				num = workflowinitiator.PrincipalID;
			}
			if (num == -1 && workflowinitiator.GetPrincipal(superWeb) is SPUser sPUser2)
			{
				num = sPUser2.ID;
			}
		}
		service.LogToHistoryList(base.WorkflowInstanceId, historyEventId, num, duration, outcome, description, otherData);
	}

	private bool ProcessResult(ActivityExecutionContext context, string taskresult, SPWorkflowTaskProperties creationProperties, Hashtable afterProperties_extendedProperties, string executorLogon, out string outcome)
	{
		outcome = string.Empty;
		string empty = string.Empty;
		Contact contact = ContactFromUserName(executorLogon, CurrentWeb);
		if (creationProperties.TaskType == 2)
		{
			outcome = string.Format(CurrentCulture, SR.GetString(SR.Ids.TaskOutcomeFinished, CurrentUICulture), new object[1] { contact.DisplayName });
			empty = SR.GetString(SR.Ids.TaskFinished, CurrentUICulture);
			Contact contact2 = ContactFromUserName(creationProperties.AssignedTo);
			string description = string.Format(CurrentCulture, SR.GetString(SR.Ids.HistoryMessageForTaskCRCompleted, CurrentUICulture), new object[3]
			{
				contact2.DisplayName,
				contact.DisplayName,
				afterProperties_extendedProperties["FieldName_Comments"]
			});
			DateTime dateTime = DateTimeAsLocal(__Context, DateTime.UtcNow);
			ISharePointService service = context.GetService<ISharePointService>();
			service.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.TaskCompleted, contact.PrincipalID, dateTime.Subtract(creationProperties.StartDate), outcome, description, null);
		}
		else
		{
			string text = ';' + Outcomes;
			string value = ';' + taskresult + ',';
			if (!text.Contains(value))
			{
				return false;
			}
			outcome = taskresult;
			empty = outcome;
			IncrementOutcome(taskresult);
		}
		afterProperties_extendedProperties[SPBuiltInFieldId.WorkflowOutcome] = outcome;
		DateTime dateTime2 = DateTimeAsLocal(__Context, DateTime.UtcNow);
		string comment = string.Format(CurrentCulture, SR.GetString(SR.Ids.ConsolidatedCommentsOnTaskCompleted, CurrentUICulture), empty, contact.DisplayName, dateTime2.ToString("g", CurrentCulture), afterProperties_extendedProperties["FieldName_Comments"]);
		WriteConsolidatedCommentsLine(comment);
		return true;
	}

	private static bool IsOnTaskProcessStarted(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskProcessStarted));
	}

	private static bool IsOnTaskProcessPending(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskProcessPending));
	}

	private static bool IsOnTaskProcessCompleted(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskProcessCompleted));
	}

	private static bool IsOnTaskProcessCanceled(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskProcessCanceled));
	}

	private static bool IsOnTaskAssigning(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskAssigning));
	}

	private static bool IsOnTaskPending(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskPending));
	}

	private static bool IsOnTaskDeleted(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskDeleted));
	}

	private static bool IsOnTaskExpired(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskExpired));
	}

	private static bool IsOnTaskCompleted(Activity a)
	{
		return IsActivityOfType(a, typeof(OnTaskCompleted));
	}

	private static bool IsCheckExitConditions(Activity a)
	{
		return IsActivityOfType(a, typeof(CheckExitConditions));
	}

	private static bool IsActivityOfType(Activity a, Type t)
	{
		if (a == null)
		{
			return false;
		}
		if (a.GetType().IsAssignableFrom(t))
		{
			return true;
		}
		return false;
	}

	internal void AppendTask(Guid originalTask, string changingUser)
	{
		AppendTask(originalTask, ContactFromUserName(changingUser));
	}

	internal void AppendTask(Guid originalTask, Contact changingUser)
	{
		Invoke((EventHandler<EventArgs>)AppendTask, (EventArgs)new AssignmentChangeEventArgs(originalTask, changingUser));
	}

	private void AppendTask(object sender, EventArgs e)
	{
		AssignmentChangeEventArgs e2 = e as AssignmentChangeEventArgs;
		ActivityExecutionContext context = sender as ActivityExecutionContext;
		DoGroupExpansionPreCheck(new Contact[1] { e2.NewUser });
		Assignments.AppendOneUserAsSerial(e2.NewUser);
		EnableModificationUpdateReviewers(context);
	}

	internal void RescindTask(Guid originalTask)
	{
		Invoke((EventHandler<EventArgs>)RescindTask, (EventArgs)new AssignmentChangeEventArgs(originalTask, null));
	}

	private void RescindTask(object sender, EventArgs e)
	{
		AssignmentChangeEventArgs e2 = e as AssignmentChangeEventArgs;
		ActivityExecutionContext activityExecutionContext = sender as ActivityExecutionContext;
		if (e2 == null || activityExecutionContext == null)
		{
			return;
		}
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (object.Equals(taskProperty._taskId, e2.InternalGuid))
			{
				taskProperty.CompletionIncrementsCompletionCount = false;
				if (taskProperty.CreationIncrementsAssignmentCount)
				{
					AssignedTaskCount -= 1.0;
				}
				Invoke((EventHandler<EventArgs>)ProcessTaskDoneWaiting, (EventArgs)new TaskDoEventArgs(taskProperty));
				break;
			}
		}
	}

	internal void ForwardTask(Guid originalTask, string changingUser)
	{
		ForwardTask(originalTask, ContactFromUserName(changingUser));
	}

	internal void ForwardTask(Guid originalTask, Contact changingUser)
	{
		DoTaskBehaviorNoRecurse(ForwardTask, new AssignmentChangeEventArgs(originalTask, changingUser), string.Empty, null);
	}

	internal void InsertTask(Guid originalTask, string changingUser)
	{
		InsertTask(originalTask, ContactFromUserName(changingUser));
	}

	internal void InsertTask(Guid originalTask, Contact changingUser)
	{
		DoTaskBehaviorNoRecurse(ForwardTask, new AssignmentChangeEventArgs(originalTask, changingUser), string.Empty, null);
	}

	private void ForwardTask(OneTaskProperties originalTask, Contact changingUser, string newDescriptionUnused, object newDueDateUnused)
	{
		Contact[] array = new Contact[1] { changingUser };
		if (ExpandGroups)
		{
			bool reachedMaxCount = false;
			array = ExpandGroupsChecked(array, out reachedMaxCount);
			if (reachedMaxCount)
			{
				throw new ArgumentException(SR.GetString(SR.Ids.TooManyRecipientsError, CurrentUICulture));
			}
		}
		Contact[] array2 = array;
		foreach (Contact assignedTo in array2)
		{
			OneTaskProperties oneTaskProperties = new OneTaskProperties();
			oneTaskProperties._creationProperties = MakeTaskCopy(originalTask._afterProperties);
			SetAssignedToFromContact(assignedTo, oneTaskProperties._creationProperties);
			oneTaskProperties.StageNum = originalTask.StageNum;
			TaskProperties.Insert(TaskProperties.IndexOf(originalTask) + 1, oneTaskProperties);
			CheckTaskCount();
			Invoke((EventHandler<EventArgs>)AssignOneTask, (EventArgs)new TaskDoEventArgs(oneTaskProperties));
		}
	}

	internal void ReassignTask(Guid originalTask, string changingUser)
	{
		ReassignTask(originalTask, ContactFromUserName(changingUser));
	}

	internal void ReassignTask(Guid originalTask, Contact changingUser)
	{
		DoTaskBehaviorNoRecurse(ReassignTask, new AssignmentChangeEventArgs(originalTask, changingUser), string.Empty, null);
	}

	private void ReassignTask(OneTaskProperties originalTask, Contact changingUser, string updatedDescription, object newDueDate)
	{
		OneTaskProperties oneTaskProperties = new OneTaskProperties();
		oneTaskProperties.CreateOnComplete = originalTask.CreateOnComplete;
		originalTask.CreateOnComplete = oneTaskProperties;
		oneTaskProperties._creationProperties = MakeTaskCopy(originalTask._afterProperties);
		SetAssignedToFromContact(changingUser, oneTaskProperties._creationProperties);
		if (!string.IsNullOrEmpty(updatedDescription))
		{
			oneTaskProperties._creationProperties.Description = updatedDescription;
		}
		if (newDueDate is DateTime dateTime)
		{
			if (dateTime != DateTime.MinValue)
			{
				oneTaskProperties._creationProperties.DueDate = dateTime;
			}
			else
			{
				oneTaskProperties._creationProperties.ExtendedProperties[SPBuiltInFieldId.TaskDueDate] = null;
			}
		}
		oneTaskProperties.StageNum = originalTask.StageNum;
		CheckTaskCount();
		Invoke((EventHandler<EventArgs>)ProcessTaskDoneWaiting, (EventArgs)new TaskDoEventArgs(originalTask));
	}

	internal void EscalateTask(Guid originalTask)
	{
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (object.Equals(taskProperty._taskId, originalTask))
			{
				string managerOf = GetManagerOf(taskProperty._afterProperties.AssignedTo);
				Contact newUser = ContactFromUserName(managerOf);
				DoTaskBehaviorNoRecurse(ReassignTask, new AssignmentChangeEventArgs(originalTask, newUser), string.Empty, null);
			}
		}
	}

	private string GetManagerOf(string originalUser)
	{
		return OfficeTaskHelper.GetManagerOf(__Context, originalUser);
	}

	internal void RequestChange(Guid originalTask, string changingUser)
	{
		RequestChange(originalTask, ContactFromUserName(changingUser));
	}

	internal void RequestChange(Guid originalTask, Contact changingUser)
	{
		DoTaskBehaviorNoRecurse(RequestChange, new AssignmentChangeEventArgs(originalTask, changingUser), string.Empty, null);
	}

	private void RequestChange(OneTaskProperties originalTask, Contact changingUser, string updatedDescription, object dueDate)
	{
		OneTaskProperties oneTaskProperties = new OneTaskProperties();
		OneTaskProperties oneTaskProperties2 = new OneTaskProperties();
		OneTaskProperties createOnComplete = originalTask.CreateOnComplete;
		originalTask.CreateOnComplete = oneTaskProperties;
		oneTaskProperties.CreateOnComplete = oneTaskProperties2;
		oneTaskProperties2.CreateOnComplete = createOnComplete;
		oneTaskProperties._creationProperties = MakeTaskCopy(originalTask._afterProperties);
		SetAssignedToFromContact(changingUser, oneTaskProperties._creationProperties);
		oneTaskProperties._creationProperties.TaskType = 2;
		oneTaskProperties.StageNum = originalTask.StageNum;
		if (!string.IsNullOrEmpty(updatedDescription))
		{
			oneTaskProperties._creationProperties.Description = updatedDescription;
		}
		if (dueDate is DateTime dateTime)
		{
			if (dateTime != DateTime.MinValue)
			{
				oneTaskProperties._creationProperties.DueDate = dateTime;
			}
			else
			{
				oneTaskProperties._creationProperties.ExtendedProperties[SPBuiltInFieldId.TaskDueDate] = null;
			}
		}
		string title = string.Format(CurrentCulture, SR.GetString(SR.Ids.TaskTitleForChangeRequest, CurrentUICulture), new object[1] { ItemName });
		oneTaskProperties._creationProperties.Title = title;
		oneTaskProperties2._creationProperties = MakeTaskCopy(originalTask._afterProperties);
		oneTaskProperties2.StageNum = originalTask.StageNum;
		Invoke((EventHandler<EventArgs>)ProcessTaskDoneWaiting, (EventArgs)new TaskDoEventArgs(originalTask));
	}

	internal void DelegateTask(Guid originalTask, string changingUser)
	{
		DelegateTask(originalTask, ContactFromUserName(changingUser));
	}

	internal void DelegateTask(Guid originalTask, Contact changingUser)
	{
		DoTaskBehaviorNoRecurse(DelegateTask, new AssignmentChangeEventArgs(originalTask, changingUser), string.Empty, null);
	}

	private void DoTaskBehaviorNoRecurse(TaskBehaviorMethod taskBehavior, AssignmentChangeEventArgs crea, string newDescription, object newDueDate)
	{
		if (crea == null)
		{
			return;
		}
		foreach (OneTaskProperties taskProperty in TaskProperties)
		{
			if (object.Equals(taskProperty._taskId, crea.InternalGuid))
			{
				Contact contact = ContactFromTaskProperties(taskProperty._afterProperties);
				if (crea.NewUser != null && contact != null && !contact.Equals(crea.NewUser))
				{
					taskBehavior(taskProperty, crea.NewUser, newDescription, newDueDate);
				}
				break;
			}
		}
	}

	private void DelegateTask(OneTaskProperties originalTask, Contact changingUser, string newDescriptionUnused, object newDueDateUnused)
	{
		OneTaskProperties oneTaskProperties = new OneTaskProperties();
		OneTaskProperties oneTaskProperties2 = new OneTaskProperties();
		OneTaskProperties createOnComplete = originalTask.CreateOnComplete;
		originalTask.CreateOnComplete = oneTaskProperties;
		oneTaskProperties.CreateOnComplete = oneTaskProperties2;
		oneTaskProperties2.CreateOnComplete = createOnComplete;
		oneTaskProperties._creationProperties = MakeTaskCopy(originalTask._afterProperties);
		SetAssignedToFromContact(changingUser, oneTaskProperties._creationProperties);
		oneTaskProperties._creationProperties.TaskType = originalTask._creationProperties.TaskType;
		oneTaskProperties.StageNum = originalTask.StageNum;
		oneTaskProperties2._creationProperties = MakeTaskCopy(originalTask._afterProperties);
		oneTaskProperties2.StageNum = originalTask.StageNum;
		Invoke((EventHandler<EventArgs>)ProcessTaskDoneWaiting, (EventArgs)new TaskDoEventArgs(originalTask));
	}

	internal void EndTaskProcess()
	{
		Invoke(EndTaskProcess, EventArgs.Empty);
	}

	internal void EndTaskProcess(object sender, EventArgs e)
	{
		ActivityExecutionContext context = sender as ActivityExecutionContext;
		FinishOfficeTask(context);
	}

	private static SPWorkflowTaskProperties MakeTaskCopy(SPWorkflowTaskProperties props)
	{
		SPWorkflowTaskProperties sPWorkflowTaskProperties = new SPWorkflowTaskProperties();
		foreach (DictionaryEntry extendedProperty in props.ExtendedProperties)
		{
			sPWorkflowTaskProperties.ExtendedProperties[extendedProperty.Key] = extendedProperty.Value;
		}
		sPWorkflowTaskProperties.ExtendedProperties.Remove(SPBuiltInFieldId.TaskStatus);
		sPWorkflowTaskProperties.ExtendedProperties.Remove("TaskStatus");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("Status");
		sPWorkflowTaskProperties.ExtendedProperties.Remove(SPBuiltInFieldId.ExtendedProperties);
		sPWorkflowTaskProperties.ExtendedProperties.Remove("AssignTo");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("DelegateTo");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("Decline");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("dcr");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("NewDescription");
		sPWorkflowTaskProperties.ExtendedProperties.Remove("NewDueDate");
		return sPWorkflowTaskProperties;
	}
}
