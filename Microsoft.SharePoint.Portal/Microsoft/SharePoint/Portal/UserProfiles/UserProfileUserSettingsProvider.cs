using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.ClaimProviders;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.UserProfiles;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileUserSettingsProvider : SPUserSettingsProvider
{
	internal const string _langFollowDisplayLanguages = "ui-ui";

	internal const string _userSettingsProviderName = "User Profile User Settings Provider";

	private const string SHAREPOINT_SYSTEM_LOGIN = "SHAREPOINT\\system";

	public override string Name => "User Profile User Settings Provider";

	private static UserProfile GetUserProfileForSPUser(object providerContext, SPUser user)
	{
		uint startTag = TaggingUtilities.ReserveTag(5592962u);
		uint successTag = TaggingUtilities.ReserveTag(5592963u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592964u);
		string scenarioName = "GetUserProfile_GetUserProfileForSPUser";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
		if (user == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592965u), "User equals null");
			throw new ArgumentNullException("user");
		}
		if (providerContext is UserProfile userProfile && userProfile.AccountName.Equals(user.LoginName, StringComparison.CurrentCultureIgnoreCase))
		{
			sPReliabilityMonitor.Success();
			return userProfile;
		}
		string text = user.LoginName;
		if (user.ParentWeb == null || string.IsNullOrEmpty(user.ParentWeb.Url))
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592966u), "User does not have a parent web.");
			ULS.SendTraceTag(820575u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "User '{0}' does not have a parent web.", new object[1] { user.LoginName }));
			return null;
		}
		if (string.Compare(text, "SHAREPOINT\\system", StringComparison.OrdinalIgnoreCase) == 0)
		{
			using SPSite sPSite = new SPSite(user.ParentWeb.Site.ID);
			SPWebApplication webApplication = sPSite.WebApplication;
			text = webApplication.ApplicationPool.ManagedAccount.Username;
		}
		SPServiceContext serviceContextFromUri = ClaimProvider.GetServiceContextFromUri(new Uri(user.ParentWeb.Url));
		if (null == serviceContextFromUri)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592967u), "serviceContext equals null");
			return null;
		}
		UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(serviceContextFromUri);
		if (null == proxy)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592968u), "upaProxy equals null");
			return null;
		}
		UserProfileManager userProfileManager = new UserProfileManager(serviceContextFromUri);
		UserProfile result;
		try
		{
			result = userProfileManager.GetUserProfile(text);
		}
		catch (UserNotFoundException)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5592969u), "User Not Found");
			ULS.SendTraceTag(820576u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "User '{0}' does not exist in the user profile database.", new object[1] { user.LoginName }));
			result = null;
		}
		sPReliabilityMonitor.Success();
		return result;
	}

	private static string GetUserProfilePropertyFromSettingsProperty(SPUserSettingsProperty prop)
	{
		return prop switch
		{
			SPUserSettingsProperty.Language_DisplayLanguages => "SPS-MUILanguages", 
			SPUserSettingsProperty.Language_ContentLanguages => "SPS-ContentLanguages", 
			SPUserSettingsProperty.Regional_FollowWebSettings => "SPS-RegionalSettings-FollowWeb", 
			SPUserSettingsProperty.Regional_TimeZone => "SPS-TimeZone", 
			SPUserSettingsProperty.Regional_Use24HourFormat => "SPS-Time24", 
			SPUserSettingsProperty.Regional_LocaleId => "SPS-Locale", 
			SPUserSettingsProperty.Regional_AdjustHijriDays => "SPS-AdjustHijriDays", 
			SPUserSettingsProperty.Regional_CalendarType => "SPS-CalendarType", 
			SPUserSettingsProperty.Regional_AlternateCalendarType => "SPS-AltCalendarType", 
			SPUserSettingsProperty.Regional_ShowWeekNumber => "SPS-ShowWeeks", 
			SPUserSettingsProperty.Regional_WorkDays => "SPS-WorkDays", 
			SPUserSettingsProperty.Regional_WorkDayStartHour => "SPS-WorkDayStartHour", 
			SPUserSettingsProperty.Regional_WorkDayEndHour => "SPS-WorkDayEndHour", 
			SPUserSettingsProperty.Regional_FirstDayOfWeek => "SPS-FirstDayOfWeek", 
			SPUserSettingsProperty.Regional_FirstWeekOfYear => "SPS-FirstWeekOfYear", 
			SPUserSettingsProperty.Regional_IsRegionalSettingsInitialized => "SPS-RegionalSettings-Initialized", 
			_ => throw new NotSupportedException(), 
		};
	}

	public override bool IsValid()
	{
		if (SPServiceContext.Current == null)
		{
			ULS.SendTraceTag(2214037u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPServiceContext.Current is null in UserProfileUserSettingsProvider::IsValid()");
			return false;
		}
		return UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current);
	}

	protected override bool FillUserSettingsEditorUri(object providerContext, SPUser user, string source, out string userSettingsEditorUri)
	{
		UserProfile userProfileForSPUser = GetUserProfileForSPUser(providerContext, user);
		if (SPServiceContext.Current != null)
		{
			userSettingsEditorUri = UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current, source);
		}
		else
		{
			userSettingsEditorUri = UserProfileGlobal.GetEditProfileUrl(userProfileForSPUser, this);
		}
		return !string.IsNullOrEmpty(userSettingsEditorUri);
	}

	protected override bool FillIsUserSettingsInitialized(object providerContext, SPUser user, out bool isUserRegionalSettingsInitialized)
	{
		bool result = true;
		UserProfile userProfileForSPUser = GetUserProfileForSPUser(providerContext, user);
		if (userProfileForSPUser != null)
		{
			isUserRegionalSettingsInitialized = (bool)userProfileForSPUser["SPS-RegionalSettings-Initialized"].Value;
		}
		else
		{
			isUserRegionalSettingsInitialized = false;
			result = false;
		}
		return result;
	}

	protected override bool FillUserSettingsPropertyValue(object providerContext, SPUser user, SPUserSettingsProperty property, out object value)
	{
		bool result = false;
		value = null;
		UserProfile userProfileForSPUser = GetUserProfileForSPUser(providerContext, user);
		if (userProfileForSPUser != null)
		{
			if (property == SPUserSettingsProperty.Regional_FollowWebSettings && userProfileForSPUser[GetUserProfilePropertyFromSettingsProperty(property)].Count == 0)
			{
				value = true;
			}
			else
			{
				value = userProfileForSPUser[GetUserProfilePropertyFromSettingsProperty(property)].Value;
			}
			if (property == SPUserSettingsProperty.Language_ContentLanguages && value != null && "ui-ui".Equals(value.ToString(), StringComparison.OrdinalIgnoreCase))
			{
				value = userProfileForSPUser[GetUserProfilePropertyFromSettingsProperty(property)].Value;
			}
			result = true;
		}
		return result;
	}

	protected override bool FillProviderContext(SPUser user, out object providerContext)
	{
		providerContext = GetUserProfileForSPUser(null, user);
		return true;
	}

	protected override bool FillIsUserSettingsPropertyEditable(object providerContext, SPUser user, SPUserSettingsProperty property, out bool isUserEditable)
	{
		bool result = false;
		isUserEditable = false;
		UserProfile userProfileForSPUser = GetUserProfileForSPUser(providerContext, user);
		if (userProfileForSPUser != null)
		{
			ProfileSubtypeProperty propertyByName = userProfileForSPUser.ProfileSubtype.Properties.GetPropertyByName(GetUserProfilePropertyFromSettingsProperty(property));
			isUserEditable = propertyByName.IsUserEditable;
			result = true;
		}
		return result;
	}

	protected override bool UpdateUserSettingsProperties(object providerContext, SPUser user, SPUserSettingsProperty[] properties, object[] values)
	{
		uint startTag = TaggingUtilities.ReserveTag(5592970u);
		uint successTag = TaggingUtilities.ReserveTag(5592971u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5592972u);
		string scenarioName = "EditUserProfile_UpdateUserSettingsProperties";
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag);
		bool result = false;
		UserProfile userProfileForSPUser = GetUserProfileForSPUser(providerContext, user);
		if (userProfileForSPUser != null)
		{
			for (int i = 0; i < properties.Length; i = checked(i + 1))
			{
				UserProfileValueCollection userProfileValueCollection = userProfileForSPUser[GetUserProfilePropertyFromSettingsProperty(properties[i])];
				userProfileValueCollection.Value = values[i];
			}
			userProfileForSPUser.Commit();
			sPReliabilityMonitor.Success();
			result = true;
		}
		sPReliabilityMonitor.Success();
		return result;
	}
}
