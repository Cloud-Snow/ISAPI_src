using System;
using System.Text;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

public abstract class ProfileHelperBase
{
	internal WorkflowContext m_context;

	private ProfileHelperBase()
	{
	}

	internal ProfileHelperBase(WorkflowContext context, string schemaName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (string.IsNullOrEmpty(schemaName))
		{
			throw new ArgumentNullException("schemaName");
		}
		m_context = context;
	}

	internal abstract ProfileValueCollectionBase GetProfile(string propertyName, string userOrOrganization);

	internal bool GetProfileBool(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null)
		{
			return false;
		}
		ProfileSubtypeProperty profileSubtypeProperty = profile.ProfileSubtypeProperty;
		if (!"boolean".Equals(profileSubtypeProperty.CoreProperty.Type))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		if (profile.Value == null)
		{
			return false;
		}
		return (bool)profile.Value;
	}

	internal DateTime GetProfileDateTimeInternal(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null || profile.Value == null)
		{
			return DateTime.SpecifyKind(DateTime.MinValue, DateTimeKind.Local);
		}
		if (!(profile.Value is DateTime))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		return (DateTime)profile.Value;
	}

	internal DateTime GetProfileDate(string propertyName, string userOrOrganization)
	{
		DateTime dateTime = GetProfileDateTimeInternal(propertyName, userOrOrganization);
		if (dateTime.Kind != DateTimeKind.Local)
		{
			dateTime = DateTime.SpecifyKind(dateTime, DateTimeKind.Local);
		}
		return dateTime;
	}

	internal string GetProfileDateNoYear(string propertyName, string userOrOrganization)
	{
		DateTime profileDateTimeInternal = GetProfileDateTimeInternal(propertyName, userOrOrganization);
		profileDateTimeInternal = new DateTime(2000, profileDateTimeInternal.Month, profileDateTimeInternal.Day, 0, 0, 0, DateTimeKind.Local);
		profileDateTimeInternal = m_context.Web.RegionalSettings.TimeZone.LocalTimeToUTC(profileDateTimeInternal);
		return SPUtility.FormatDate(m_context.Web, profileDateTimeInternal, SPDateFormat.MonthDayOnly);
	}

	internal DateTime GetProfileDateTime(string propertyName, string userOrOrganization)
	{
		return GetProfileDateTimeInternal(propertyName, userOrOrganization);
	}

	internal double GetProfileDouble(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null)
		{
			return 0.0;
		}
		ProfileSubtypeProperty profileSubtypeProperty = profile.ProfileSubtypeProperty;
		if (!"float".Equals(profileSubtypeProperty.CoreProperty.Type))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		if (profile.Value == null)
		{
			return 0.0;
		}
		return (double)profile.Value;
	}

	internal int GetProfileInt32(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null)
		{
			return 0;
		}
		ProfileSubtypeProperty profileSubtypeProperty = profile.ProfileSubtypeProperty;
		if (!"integer".Equals(profileSubtypeProperty.CoreProperty.Type))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		if (profile.Value == null)
		{
			return 0;
		}
		return (int)profile.Value;
	}

	internal long GetProfileInt64(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null)
		{
			return 0L;
		}
		ProfileSubtypeProperty profileSubtypeProperty = profile.ProfileSubtypeProperty;
		if (!"big integer".Equals(profileSubtypeProperty.CoreProperty.Type))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		if (profile.Value == null)
		{
			return 0L;
		}
		return (long)profile.Value;
	}

	internal string GetProfilePerson(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null)
		{
			return string.Empty;
		}
		ProfileSubtypeProperty profileSubtypeProperty = profile.ProfileSubtypeProperty;
		if (!"Person".Equals(profileSubtypeProperty.CoreProperty.Type))
		{
			string message = Utils.LogError(m_context, true, SR.Ids.GetProfileTypeMismatchError, propertyName);
			throw new InvalidOperationException(message);
		}
		if (profile.Value == null)
		{
			return string.Empty;
		}
		return profile.ToString();
	}

	internal string GetProfileString(string propertyName, string userOrOrganization)
	{
		ProfileValueCollectionBase profile = GetProfile(propertyName, userOrOrganization);
		if (profile == null || profile.Value == null)
		{
			return null;
		}
		if (profile.Count > 1)
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (object item in profile)
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(";#");
				}
				string text = item.ToString();
				if (!string.IsNullOrEmpty(text))
				{
					stringBuilder.Append(text.Replace(";", ";;"));
				}
			}
			return stringBuilder.ToString();
		}
		return profile.Value.ToString();
	}
}
