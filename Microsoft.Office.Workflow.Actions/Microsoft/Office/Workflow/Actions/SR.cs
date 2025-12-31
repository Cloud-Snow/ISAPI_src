using System;
using System.Globalization;
using System.Reflection;
using System.Resources;

namespace Microsoft.Office.Workflow.Actions;

public sealed class SR
{
	public enum Ids
	{
		IDS_Null,
		ValidatorInvalidDirectChild,
		ValidatorMissingRequiredAncestorError,
		ValidatorInvalidForCallingType,
		ValidatorMultipleChildrenOfTypeError,
		ValidatorMissingAnyRequiredAncestor,
		DefaultTaskCanceledString,
		OnTaskAssigningDescription,
		CheckExitConditionsDescription,
		OnTaskProcessStartedDescription,
		OnTaskProcessCompletedDescription,
		OnTaskProcessCanceledDescription,
		OnTaskCompletedDescription,
		OnTaskPendingDescription,
		OnTaskProcessPendingDescription,
		OfficeTaskDescription,
		OfficeTaskCategory,
		NoTitle,
		ReviewFormat,
		UserNotOnSite,
		UserIsaDistributionList,
		TooManyRecipientsError,
		TaskOutcomeChangeRequested,
		TaskOutcomeChangeDelegated,
		TaskOutcomeFinished,
		TaskFinished,
		NoSuchColumnError,
		ColumnWrongTypeError,
		ValidatorMissingRequiredParentError,
		GetUserProfileFailedToGetUserProfileManagerError,
		GetUserProfileFailedToGetProfileForUserError,
		GetUserProfileFailedToGetPropertyError,
		GetProfileTypeMismatchError,
		OnTaskExpiredDescription,
		OnTaskDeletedDescription,
		GetProfileInvalidSubtypeError,
		GetOrganizationProfileFailedToGetOrganizationProfileManagerError,
		GetOrganizationProfileFailedToGetProfileForOrganizationError,
		GetOrganizationProfileFailedToGetPropertyError,
		GetProfileFailedToLookupPropertyError,
		HistoryMessageForTaskProcessCancel,
		HistoryMessageForTaskProcessCancelNoItem,
		HistoryMessageForTaskDelegated,
		HistoryMessageForTaskChangeRequested,
		HistoryMessageForTaskCRCompleted,
		HistoryMessageForModificationUpdateTasks,
		HistoryMessageForModificationUpdateTasksNoItem,
		HistoryMessageForModificationUpdateReviewers,
		HistoryMessageForModificationUpdateReviewersNoItem,
		HistoryTaskCreatedNilDueDate,
		HistoryOutcomeForTaskProcessCancel,
		TaskTitleForChangeRequest,
		ConsolidatedCommentsOnTaskProcessStarted,
		ConsolidatedCommentsOnChangeRequested,
		ConsolidatedCommentsOnTaskReassigned,
		ConsolidatedCommentsOnTaskCompleted,
		ConsolidatedCommentsOnTaskDeleted,
		ConsolidatedCommentsOnRequestUpdated,
		ContextDescription,
		ReturnValueDescription,
		BuildAssignmentInputDescription,
		FunctionNameDescription,
		PropertyNameDescription,
		SchemaNameDescription,
		OrganizationDescription,
		UserNameDescription,
		FieldNameDescription,
		FieldValueDescription,
		ActivationPropertiesDescription,
		AllowChangeRequestDescription,
		AllowReassignDescription,
		AssignedToDescription,
		CCDescription,
		CommentsDescription,
		ContentTypeIdDescription,
		DeleteTasksOnCompleteDescription,
		DueDateDescription,
		DurationDescription,
		DurationUnitDescription,
		ExpandGroupsDescription,
		OverdueRepeatDescription,
		OverdueRepeatTimesDescription,
		ItemIdDescription,
		ListIdDescription,
		OutcomesDescription,
		MapDeleteToOutcomeDescription,
		PermissionSetDescription,
		SubjectDescription,
		TaskProcessNameDescription,
		TaskProcessOwnerDescription,
		SendDefaultTaskNotificationsDescription,
		ReviewRoutingCompletionByNonMember,
		ReviewRoutingCompletionByWrongUser,
		ReviewRoutingHistTaskRolledBackDesc,
		ReviewRoutingHistTaskRolledBackOutcome
	}

	private const string s_wzAssemblyName = "Microsoft.Office.Workflow.Actions.intl";

	private const string s_wzAssemblyStrongName = "Microsoft.Office.Workflow.Actions.intl, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c";

	private static readonly ResourceManager s_rm;

	private static readonly string[] s_rgstrIds;

	private static readonly int s_cIds;

	public static ResourceManager ResourceManager => s_rm;

	private SR()
	{
	}

	static SR()
	{
		try
		{
			s_rm = new ResourceManager("Microsoft.Office.Workflow.Actions.intl", Assembly.Load("Microsoft.Office.Workflow.Actions.intl, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"));
			s_rgstrIds = Enum.GetNames(typeof(Ids));
			s_cIds = s_rgstrIds.Length;
		}
		catch
		{
			s_rm = null;
			s_rgstrIds = null;
			s_cIds = 0;
		}
	}

	public static bool FInited()
	{
		if (s_rm != null)
		{
			return s_rgstrIds != null;
		}
		return false;
	}

	public static string GetString(string wzid)
	{
		string result = null;
		if (FInited() && !string.IsNullOrEmpty(wzid))
		{
			result = s_rm.GetString(wzid);
		}
		return result;
	}

	public static string GetString(string wzid, CultureInfo culture)
	{
		string result = null;
		if (FInited() && !string.IsNullOrEmpty(wzid))
		{
			result = s_rm.GetString(wzid, culture);
		}
		return result;
	}

	public static string GetString(Ids eid)
	{
		string result = null;
		if (FInited())
		{
			string text = WzIdsToString(eid);
			if (!string.IsNullOrEmpty(text))
			{
				result = s_rm.GetString(text);
			}
		}
		return result;
	}

	public static string GetString(Ids eid, CultureInfo culture)
	{
		string result = null;
		if (FInited())
		{
			string text = WzIdsToString(eid);
			if (!string.IsNullOrEmpty(text))
			{
				result = s_rm.GetString(text, culture);
			}
		}
		return result;
	}

	public static string WzIdsToString(Ids eid)
	{
		string result = null;
		if (FInited())
		{
			if (eid >= Ids.IDS_Null && (int)eid < s_cIds)
			{
				result = s_rgstrIds[(int)eid];
			}
		}
		return result;
	}

	[Obsolete("The ResourceManager is statically initialized.")]
	public static void Init()
	{
	}

	[Obsolete("The ResourceManager is statically initialized.")]
	public static bool Init(string strResourceFile)
	{
		return FInited();
	}

	[Obsolete("The ResourceManager is statically initialized.")]
	public static bool Init(string strResourceFile, string strResourceAssembly)
	{
		return FInited();
	}
}
