using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Delve;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class UserProfileApplicationOM : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IUserProfileApplication
{
	private readonly UserProfile userProfile;

	public UserProfileApplicationOM()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException("SPServiceContext is null");
		}
		ULS.SendTraceTag(7352770u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "UserProfileApplicationOM::Get user profile");
		ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(current);
		if (profileLoader == null)
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Profile loader is null");
		}
		userProfile = profileLoader.GetUserProfile();
	}

	public Task<bool> GetDelveSettingsFlag(int flag)
	{
		ULS.SendTraceTag(7352771u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "UserProfileApplicationOM::Get flag value for flag '{0}'", flag);
		bool flag2 = Microsoft.Office.Server.Search.Delve.DelveSettings.GetFlag(userProfile, (Microsoft.Office.Server.Search.Delve.DelveSettings.Flag)flag);
		ULS.SendTraceTag(7352772u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "UserProfileApplicationOM::Got flag value '{0}' for flag '{1}'", flag2, flag);
		return Task.FromResult(flag2);
	}

	public Task<bool> SetDelveSettingsFlag(int flag, bool flagValue)
	{
		try
		{
			ULS.SendTraceTag(7352773u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "UserProfileApplicationOM::Set flag value '{0}' for flag '{1}'", flagValue, flag);
			Microsoft.Office.Server.Search.Delve.DelveSettings.SetFlag(userProfile, (Microsoft.Office.Server.Search.Delve.DelveSettings.Flag)flag, flagValue);
		}
		catch (Exception ex)
		{
			string text = "UserProfileApplicationOM::Failed to set the user profile flag. Exception: '{0}'";
			ULS.SendTraceTag(7352774u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text, ex);
		}
		return Task.FromResult(result: true);
	}

	public Task<bool> SetDelveSettingsFlags(int flags)
	{
		try
		{
			Microsoft.Office.Server.Search.Delve.DelveSettings.SaveFlags(userProfile, flags);
		}
		catch (Exception ex)
		{
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to update settings flag: " + ex.ToString()
				}
			});
			string text = "Unable to save Delve flags, exception: {0}";
			ULS.SendTraceTag(8402530u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text, ex);
		}
		return Task.FromResult(result: true);
	}

	public Task<int> SetOfficeGraphEnabled(bool enabled)
	{
		int result = 0;
		SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
		{
			{ "EventType", "Usage" },
			{
				"Message",
				"Set OfficeGraphEnabled using PageMethods: " + enabled
			}
		});
		try
		{
			bool graphEnabledValueFromUserProfile = GetGraphEnabledValueFromUserProfile(userProfile);
			if (graphEnabledValueFromUserProfile != enabled)
			{
				ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("OfficeGraphEnabled");
				profileValueCollection.Value = enabled;
				userProfile.Commit();
			}
		}
		catch (Exception ex)
		{
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to set user's OfficeGraphEnabled setting using PageMethods: " + ex.ToString()
				}
			});
			string text = "Unable to save OfficeGraphEnabled setting. Exception: {0}.";
			ULS.SendTraceTag(8402560u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text, ex);
		}
		return Task.FromResult(result);
	}

	public Task<bool> GetOfficeGraphEnabled()
	{
		SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
		{
			{ "EventType", "Usage" },
			{ "Message", "Read OfficeGraphEnabled setting using PageMethods" }
		});
		try
		{
			bool graphEnabledValueFromUserProfile = GetGraphEnabledValueFromUserProfile(userProfile);
			return Task.FromResult(graphEnabledValueFromUserProfile);
		}
		catch (Exception ex)
		{
			SPSimpleUsageEventLog.WriteLog("PulseWeb", new Dictionary<string, object>
			{
				{ "EventType", "Availability" },
				{
					"Message",
					"Failed to read user's OfficeGraphEnabled setting using PageMethods: " + ex.ToString()
				}
			});
			string text = "Unable to get OfficeGraphEnabled setting. Exception: {0}.";
			ULS.SendTraceTag(8402561u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text, ex);
		}
	}

	public Task<bool> AddToPersonMru(string name, string email)
	{
		if (string.IsNullOrEmpty(name))
		{
			ULS.SendTraceTag(8402563u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, "Person to set as top MRU is null");
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Invalid person name.");
		}
		PulsePersonMRU person = new PulsePersonMRU
		{
			Name = name,
			Email = email
		};
		string text = null;
		try
		{
			text = Microsoft.Office.Server.Search.Delve.DelveSettings.GetPulseMRUPeople(userProfile);
		}
		catch (Exception ex)
		{
			string text2 = "Unable to get Delve MRU people list. Exception: {0}.";
			ULS.SendTraceTag(8402564u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text2, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text2, ex);
		}
		List<PulsePersonMRU> list = new List<PulsePersonMRU>();
		try
		{
			if (!string.IsNullOrEmpty(text))
			{
				list = JsonConvert.DeserializeObject<List<PulsePersonMRU>>(text);
			}
		}
		catch (Exception ex2)
		{
			string text3 = "Unable to deserialize Delve MRU people list. Exception: {0}.";
			ULS.SendTraceTag(8402565u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text3, ex2);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text3, ex2);
		}
		if (list != null)
		{
			list.RemoveAll((PulsePersonMRU p) => p.Email.Equals(person.Email, StringComparison.InvariantCultureIgnoreCase));
			if (list.Count >= 10)
			{
				list.RemoveAt(list.Count - 1);
			}
			list.Insert(0, person);
			string text4 = null;
			try
			{
				text4 = JsonConvert.SerializeObject(list);
			}
			catch (Exception ex3)
			{
				string text5 = "Unable to serialize Delve MRU people list. Exception: {0}.";
				ULS.SendTraceTag(8402567u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text5, ex3);
				throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text5, ex3);
			}
			if (!string.IsNullOrEmpty(text4))
			{
				try
				{
					Microsoft.Office.Server.Search.Delve.DelveSettings.SavePulseMRUPeople(userProfile, text4);
				}
				catch (Exception ex4)
				{
					string text6 = "Unable to save Delve MRU people list. Exception: {0}.";
					ULS.SendTraceTag(8402568u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text6, ex4);
					throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text6, ex4);
				}
				return Task.FromResult(result: true);
			}
			string text7 = "Failed to serialize people list (output json is null or empty)";
			ULS.SendTraceTag(8402569u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text7);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text7);
		}
		string text8 = "Deserialized people list is null";
		ULS.SendTraceTag(8402566u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text8);
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text8);
	}

	public Task<object> GetDelveProfileData(string userId, Microsoft.Office.Server.Search.DelveApi.ProfileDataQueryOptions options)
	{
		_ = userId.ToLower() == "me";
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.InvalidRequest, "Invalid expand options: {0}.", string.Join(",", options.Expands));
	}

	private static bool GetGraphEnabledValueFromUserProfile(UserProfile userProfile)
	{
		try
		{
			if (userProfile != null)
			{
				ProfileValueCollectionBase profileValueCollection = userProfile.GetProfileValueCollection("OfficeGraphEnabled");
				if (profileValueCollection != null && profileValueCollection[0] != null)
				{
					return (bool)profileValueCollection[0];
				}
			}
			ULS.SendTraceTag(8402570u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, "Null UserProfile passed to GetGraphEnabledValueFromUserProfile");
			return true;
		}
		catch (Exception ex)
		{
			string text = "Unable to get OfficeGraphEnabled setting. Exception: {0}.";
			ULS.SendTraceTag(8402571u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.High, text, ex);
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.DelveSettingsInternalError, text, ex);
		}
	}
}
