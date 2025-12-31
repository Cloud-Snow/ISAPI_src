using System;
using System.Globalization;
using System.Workflow.ComponentModel;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

public sealed class OfficeTaskHelper
{
	public static CultureInfo CurrentCulture(WorkflowContext context)
	{
		if (context != null)
		{
			return context.Web.Locale;
		}
		return CultureInfo.CurrentCulture;
	}

	public static CultureInfo CurrentUICulture(WorkflowContext context)
	{
		if (context != null)
		{
			return new CultureInfo((int)context.Web.Language, useUserOverride: false);
		}
		return CultureInfo.CurrentUICulture;
	}

	public static string GetManagerOf(WorkflowContext context, string originalUser)
	{
		if (context == null || context.Site == null || string.IsNullOrEmpty(originalUser))
		{
			return string.Empty;
		}
		SPServiceContext context2 = SPServiceContext.GetContext(context.Site);
		if (context2 != null)
		{
			try
			{
				UserProfile userProfile = new UserProfileManager(context2, IgnoreUserPrivacy: false, backwardCompatible: false).GetUserProfile(originalUser);
				if (userProfile == null)
				{
					return string.Empty;
				}
				string text = (string)userProfile["Manager"].Value;
				if (!string.IsNullOrEmpty(text))
				{
					return text;
				}
			}
			catch (UserNotFoundException)
			{
			}
			catch (UserProfileApplicationNotAvailableException)
			{
			}
		}
		return string.Empty;
	}

	private OfficeTaskHelper()
	{
	}

	public static bool OutcomeCompare(WorkflowContext context, string listGuidOrName, SPItemKey key, string comparison, object leftVal, object rightVal)
	{
		return Helper.Compare(context, comparison, leftVal, rightVal);
	}

	internal static OfficeTask GatherTaskGuidAndOfficeTask(Activity currentActivity, out Guid taskGuid)
	{
		taskGuid = Guid.Empty;
		while (currentActivity != null)
		{
			if (currentActivity is OnTaskPending onTaskPending)
			{
				taskGuid = onTaskPending.TaskGuid;
			}
			else if (currentActivity is OnTaskExpired onTaskExpired)
			{
				taskGuid = onTaskExpired.TaskGuid;
			}
			else if (currentActivity is OnTaskCompleted onTaskCompleted)
			{
				taskGuid = onTaskCompleted.TaskGuid;
			}
			else if (currentActivity is OfficeTask result)
			{
				return result;
			}
			currentActivity = currentActivity.Parent;
		}
		return null;
	}
}
