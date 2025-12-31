using System;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

public class UserProfileHelper : ProfileHelperBase
{
	internal UserProfileHelper(WorkflowContext context, string schemaName)
		: base(context, schemaName)
	{
	}

	internal override ProfileValueCollectionBase GetProfile(string propertyName, string user)
	{
		if (string.IsNullOrEmpty(propertyName))
		{
			throw new ArgumentNullException("propertyName");
		}
		if (string.IsNullOrEmpty(user))
		{
			throw new ArgumentNullException("user");
		}
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.GetContext(m_context.Site), IgnoreUserPrivacy: false, backwardCompatible: false);
		if (userProfileManager == null)
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetUserProfileFailedToGetUserProfileManagerError);
			throw new InvalidOperationException(message);
		}
		UserProfile userProfile;
		try
		{
			userProfile = userProfileManager.GetUserProfile(user);
		}
		catch (UserNotFoundException)
		{
			userProfile = null;
		}
		if (userProfile == null)
		{
			string message2 = Utils.LogError(m_context, true, SR.Ids.GetUserProfileFailedToGetProfileForUserError, user);
			throw new InvalidOperationException(message2);
		}
		UserProfileValueCollection userProfileValueCollection;
		try
		{
			userProfileValueCollection = userProfile[propertyName];
		}
		catch (PropertyNotDefinedException)
		{
			userProfileValueCollection = null;
		}
		if (userProfileValueCollection == null)
		{
			string message3 = Utils.LogError(m_context, true, SR.Ids.GetUserProfileFailedToGetPropertyError, propertyName);
			throw new InvalidOperationException(message3);
		}
		if (!userProfileValueCollection.PrivacyCheck(Privacy.Public))
		{
			Utils.LogError(m_context, true, SR.Ids.GetProfileFailedToLookupPropertyError, propertyName, user);
			return null;
		}
		return userProfileValueCollection;
	}

	public static bool GetUserProfileBool(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileBool(propertyName, user);
	}

	public static DateTime GetUserProfileDate(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileDate(propertyName, user);
	}

	public static string GetUserProfileDateNoYear(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileDateNoYear(propertyName, user);
	}

	public static DateTime GetUserProfileDateTime(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileDateTime(propertyName, user);
	}

	public static double GetUserProfileDouble(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileDouble(propertyName, user);
	}

	public static int GetUserProfileInt32(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileInt32(propertyName, user);
	}

	public static long GetUserProfileInt64(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileInt64(propertyName, user);
	}

	public static string GetUserProfilePerson(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfilePerson(propertyName, user);
	}

	public static string GetUserProfileString(WorkflowContext context, string schemaName, string propertyName, string user)
	{
		UserProfileHelper userProfileHelper = new UserProfileHelper(context, schemaName);
		return userProfileHelper.GetProfileString(propertyName, user);
	}
}
