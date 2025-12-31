using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileCopier
{
	private Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection m_pmdCollection;

	private Microsoft.Office.Server.UserProfiles.LogObj m_logObj;

	private SPSite m_site;

	private SharePointTimeZone m_timeConvert;

	private SPList m_userInfoList;

	private SPUser m_owner;

	private bool m_triedGettingUserSettingsProvider;

	private SPUserSettingsProvider m_usProvider;

	private Microsoft.Office.Server.UserProfiles.SyncType m_syncType;

	private int m_Successes;

	private int m_Failures;

	private SPUserSettingsProvider UserSettingsProvider
	{
		get
		{
			if (!m_triedGettingUserSettingsProvider)
			{
				m_usProvider = m_site.WebApplication.UserSettingsProvider;
				m_triedGettingUserSettingsProvider = true;
			}
			return m_usProvider;
		}
	}

	internal ProfileCopier(Microsoft.Office.Server.UserProfiles.LogObj log, Microsoft.Office.Server.UserProfiles.SyncType syncType)
	{
		m_logObj = log;
		m_syncType = syncType;
	}

	private void EnsureCache(SPSite site)
	{
		if (m_site != site)
		{
			m_site = site;
			if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
			{
				m_userInfoList = m_site.RootWeb.SiteUserInfoList;
			}
			m_owner = null;
			m_timeConvert = null;
			UserProfileManager mgr = new UserProfileManager(SPServiceContext.GetContext(site));
			m_pmdCollection = Microsoft.Office.Server.UserProfiles.PropMigrationDataCollection.CreatePropMigrationData(mgr);
		}
	}

	internal void ThrowOnAllFailed()
	{
		if (m_Failures > 0 && m_Successes == 0)
		{
			throw new Microsoft.Office.Server.UserProfiles.ProfileSynchronizationInternalException("All profiles failed to update.  Failing site so we can try again later.");
		}
	}

	internal void Copy(SPSite site, SortedList<int, UserProfile> userProfiles, SPList list, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, WSSSyncUsageEntry usage, Dictionary<UserProfile, SPRegionalSettings> userRegionalSettingsCache, Dictionary<UserProfile, SPLanguageSettings> userLanguageSettingsCache)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161732u);
		uint successTag = TaggingUtilities.ReserveTag(6161733u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161734u);
		string scenarioName = "WSSSync_ProfileCopier_Copy";
		Dictionary<string, object> properties = new Dictionary<string, object>();
		properties.Add("SiteId", site.ID);
		properties.Add("SiteUrl", site.Url);
		SPReliabilityMonitor monitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, properties);
		checked
		{
			try
			{
				ULS.SendTraceTag(1869117041u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(site, "Synching batch of profiles to list"));
				EnsureCache(site);
				if (list == null)
				{
					list = m_userInfoList;
				}
				int num = 0;
				foreach (KeyValuePair<int, UserProfile> userProfile2 in userProfiles)
				{
					SPListItem sPListItem = null;
					UserProfile userProfile = userProfile2.Value;
					if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
					{
						try
						{
							sPListItem = list.GetItemById(userProfile2.Key);
						}
						catch (ArgumentException)
						{
							monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161735u), "Deleted user", properties);
							if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
							{
								ULS.SendTraceTag(1869117042u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog(site, "Deleted user {0} found in profile copier.", userProfile2.Key));
							}
							continue;
						}
						CultureInfo cultureInfo = null;
						if (Thread.CurrentThread.CurrentUICulture.LCID != site.RootWeb.Language)
						{
							cultureInfo = Thread.CurrentThread.CurrentUICulture;
							Thread.CurrentThread.CurrentUICulture = new CultureInfo((int)site.RootWeb.Language);
						}
						try
						{
							CopyProfileToList(userProfile, sPListItem, usage);
						}
						finally
						{
							if (cultureInfo != null)
							{
								Thread.CurrentThread.CurrentUICulture = cultureInfo;
							}
						}
					}
					SPUser realUser = Microsoft.Office.Server.UserProfiles.UserSynchronizer.GetRealUser(m_site.RootWeb.SiteUsers, userProfile2.Key);
					if (realUser != null)
					{
						MigrateUserIfNeeded(realUser.LoginName, userProfile);
						if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion) == Microsoft.Office.Server.UserProfiles.SyncType.LanguageAndRegion && m_site.CompatibilityLevel >= 15)
						{
							CopyUserSettingsFromProfile(realUser, userProfile, userRegionalSettingsCache, userLanguageSettingsCache);
						}
					}
					if ((m_syncType & Microsoft.Office.Server.UserProfiles.SyncType.WssSync) == Microsoft.Office.Server.UserProfiles.SyncType.WssSync)
					{
						if (string.Equals(m_site.RootWeb.WebTemplate, "SPSPERS", StringComparison.Ordinal))
						{
							ULS.SendTraceTag(7422292u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(userProfile, m_site, "Site is selected for processing, RenameMySiteIfNeeded will be called"));
							try
							{
								string strPreferredName = (string)userProfile["PreferredName"].Value;
								if (m_owner == null)
								{
									m_owner = m_site.Owner;
								}
								if (m_owner.ID == sPListItem.ID && !string.Equals(m_site.RootWeb.Title, strPreferredName, StringComparison.Ordinal))
								{
									SPWeb rootWeb = site.RootWeb;
									CultureUtility.RunWithWebCulture(rootWeb, delegate
									{
										rootWeb.Title = strPreferredName;
										rootWeb.Update();
										ULS.SendTraceTag(1936417655u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(userProfile, m_site, "Updated site title"));
										string text = m_site.RootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:BlogWebId"];
										if (!string.IsNullOrEmpty(text))
										{
											try
											{
												using SPWeb sPWeb = m_site.OpenWeb(new Guid(text));
												sPWeb.Title = StringResourceManager.GetString("MySiteBlog_Name");
												sPWeb.Description = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("MySiteBlog_Description"), new object[1] { strPreferredName });
												sPWeb.Update();
												ULS.SendTraceTag(964127797u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(userProfile, m_site, "Updated blog web title"));
											}
											catch (FileNotFoundException)
											{
												monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161736u), "No blog site", properties);
											}
										}
									});
								}
								RenameMySiteIfNeeded(site, userProfile);
							}
							catch (UnauthorizedAccessException ex2)
							{
								monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161737u), string.Format(CultureInfo.InvariantCulture, "UnauthorizedAccessException occurred while updating title of site:{0} exception:{1}", new object[2] { m_site.Url, ex2 }), properties);
								ULS.SendTraceTag(1936417656u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Access denied trying to update the title of user's My Site, ignored: {0}", ex2);
							}
							catch (Exception ex3)
							{
								monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161738u), string.Format(CultureInfo.InvariantCulture, "Exception occurred while updating title of site:{0} exception:{1}", new object[2] { m_site.Url, ex3 }), properties);
								if (Microsoft.Office.Server.UserProfiles.SiteSynchronizer.IsQuotaExceededException(ex3))
								{
									throw;
								}
								ULS.SendTraceTag(1869177198u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_logObj.FormattedLog(userProfile, m_site, "Failed to update title of user's MySite."));
								ULS.SendExceptionTag(1869177199u, ULSCat.msoulscat_SPS_UserProfiles, ex3, "Exception while trying to update title of user's MySite.");
							}
						}
						else
						{
							ULS.SendTraceTag(7422293u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(userProfile, m_site, "RenameMySiteIfNeeded NOT called"));
						}
					}
					num++;
				}
				if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
				{
					ULS.SendTraceTag(1869177441u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog(m_site, "Finished synching {0} profiles to list", num));
				}
				if (usage != null && ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(2412699u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(site, "{0} users successfully processed, {1} users failed to process.", usage.NumUsersProcessed, usage.NumUsersFailed));
				}
				monitor.Success(properties);
			}
			finally
			{
				if (monitor != null)
				{
					((IDisposable)monitor).Dispose();
				}
			}
		}
	}

	internal static bool IsActive(SPListItem itm, Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		if (proxy.IgnoreIsActiveFlag)
		{
			return true;
		}
		if (itm["IsActive"] is bool)
		{
			return (bool)itm["IsActive"];
		}
		return false;
	}

	private void CopyProfileToList(UserProfile up, SPListItem itm, WSSSyncUsageEntry usage)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161739u);
		uint successTag = TaggingUtilities.ReserveTag(6161740u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161741u);
		string scenarioName = "WSSSync_ProfileCopier_CopyProfileToList";
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("SiteId", m_site.ID);
		dictionary.Add("SiteUrl", m_site.Url);
		dictionary.Add("AccountName", up.AccountName);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(1869177704u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog(up, m_site, "Synching profile"));
			}
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = false;
			foreach (Microsoft.Office.Server.UserProfiles.PropMigrationData item in m_pmdCollection)
			{
				try
				{
					SPField fieldFromUserInfoList = Microsoft.Office.Server.UserProfiles.UserSynchronizer.GetFieldFromUserInfoList(m_userInfoList, item.Prop.Name);
					if (item.WSSFieldType != fieldFromUserInfoList.Type && fieldFromUserInfoList.Type != SPFieldType.Note && fieldFromUserInfoList.Type != SPFieldType.Text)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161742u), string.Format(CultureInfo.InvariantCulture, "Unexpected field type for WSS property {0} in site ID:{1} Url:{2}, skipping for User Profile Account Name {3}", fieldFromUserInfoList.InternalName, m_site.ID, m_site.Url, up.AccountName), dictionary);
						ULS.SendTraceTag(1869177705u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_logObj.FormattedLog(up, m_site, "unexpected field type for WSS property {0}, skipping", fieldFromUserInfoList.InternalName));
						continue;
					}
					object obj;
					if (!item.Prop.IsMultivalued)
					{
						obj = ((!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.UseEnhancedBrowserCachingForUserPhotos || !(item.Prop.Name == "PictureURL") || string.IsNullOrEmpty(up.ValidatedPictureUrlWithParameters)) ? up[item.Prop.Name].Value : up.ValidatedPictureUrlWithParameters);
					}
					else
					{
						string outputSeparator = Property.GetOutputSeparator(item.Prop.Separator, bPlainText: true);
						bool flag2 = true;
						foreach (object item2 in up[item.Prop.Name])
						{
							string text = item2 as string;
							if (!string.IsNullOrEmpty(text))
							{
								if (flag2)
								{
									flag2 = false;
								}
								else
								{
									stringBuilder.Append(outputSeparator);
								}
								string text2 = text;
								if ((item.Flags & Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Url) != Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Empty)
								{
									text2 = text2.Replace(" ", "%20");
								}
								stringBuilder.Append(text2);
							}
						}
						obj = stringBuilder.ToString();
						stringBuilder.Length = 0;
					}
					if (obj != null)
					{
						if (obj is DateTime && (item.Flags & Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.DateOnly) == 0)
						{
							if (m_timeConvert == null)
							{
								m_timeConvert = new SharePointTimeZone(m_site.RootWeb.RegionalSettings.TimeZone.ID);
							}
							obj = m_timeConvert.ConvertUTCToSiteTime((DateTime)obj);
						}
						else
						{
							string text3 = obj as string;
							if (text3 != null && !item.Prop.IsMultivalued && (item.Flags & Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Url) != Microsoft.Office.Server.UserProfiles.PropMigrationData.EPropertyFlags.Empty && fieldFromUserInfoList.Type == SPFieldType.URL)
							{
								obj = text3 + ", " + text3;
							}
							else if (text3 == null && (fieldFromUserInfoList.Type == SPFieldType.Note || fieldFromUserInfoList.Type == SPFieldType.Text))
							{
								text3 = Convert.ToString(obj, m_site.RootWeb.Locale);
								obj = text3;
							}
							SPFieldText sPFieldText = fieldFromUserInfoList as SPFieldText;
							if (fieldFromUserInfoList.Type == SPFieldType.Text && sPFieldText != null && text3.Length > sPFieldText.MaxLength)
							{
								obj = SPStringUtility.SubstringSurrogateAware(text3, 0, sPFieldText.MaxLength);
							}
						}
					}
					if (!(obj is string))
					{
						obj = string.Empty;
					}
					if (!object.Equals(itm[fieldFromUserInfoList.Id], obj))
					{
						itm[fieldFromUserInfoList.Id] = obj;
						flag = true;
					}
				}
				catch (Exception ex)
				{
					if (m_logObj.LogType == Microsoft.Office.Server.UserProfiles.LogObj.ELogType.SweepLog)
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161743u), string.Format(CultureInfo.InvariantCulture, "Failed to synch portal property {0} to site ID: {1} Url: {2} during sweep synch.  Likely this is a new site that doesn't have its schema pushed yet (will occur at the next synch for this ContentDB).  Exception follows: {3}", item.Prop.Name, m_site.ID, m_site.Url, ex.ToString()), dictionary);
						if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium))
						{
							ULS.SendTraceTag(1869177706u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}", m_logObj.FormattedLog(up, m_site, "failed to synch portal property {0} during sweep synch.  Likely this is a new site that doesn't have its schema pushed yet (will occur at the next synch for this ContentDB).  Exception follows: {1}", item.Prop.Name, ex.ToString()));
						}
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161744u), string.Format(CultureInfo.InvariantCulture, "Failed to synch portal property {0} to site ID: {1} Url: {2} for user account:{3}.  Exception follows: {4}", item.Prop.Name, m_site.ID, m_site.Url, up.AccountName, ex.ToString()), dictionary);
						ULS.SendTraceTag(1869177711u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_logObj.FormattedLog(up, m_site, "failed to synch portal property {0}.  Exception follows: {1}", item.Prop.Name, ex.ToString()));
					}
				}
			}
			try
			{
				if (flag)
				{
					itm.Update();
				}
				m_Successes++;
				if (usage != null)
				{
					usage.NumUsersProcessed++;
				}
			}
			catch (Exception ex2)
			{
				if (Microsoft.Office.Server.UserProfiles.SiteSynchronizer.IsQuotaExceededException(ex2))
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161745u), string.Format(CultureInfo.InvariantCulture, "Failed to sync site ID: {0} Url: {1} for user profile accountname {2} quota exceeded", new object[3] { m_site.ID, m_site.Url, up.AccountName }), dictionary);
					throw;
				}
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6161746u), string.Format(CultureInfo.InvariantCulture, "Failed to sync user profile accountname {0} to site ID: {1} Url: {2} with exception: {3}", up.AccountName, m_site.ID, m_site.Url, ex2.ToString()), dictionary);
				ULS.SendTraceTag(1869177712u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}", m_logObj.FormattedLog(up, m_site, "failed to update list item.  Exception follows: {0}", ex2.ToString()));
				m_Failures++;
				if (usage != null)
				{
					usage.NumUsersFailed++;
				}
			}
			ULS.PerfmonInstanceEvent(m_logObj.PerfmonInstanceHandle, PCID.WssSynchProfileCopyRate);
			if (ULS.ShouldTrace(ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(1869177713u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "{0}", m_logObj.FormattedLog(up, m_site, "Finished synching profile"));
			}
			sPReliabilityMonitor.Success(dictionary);
		}
	}

	private static void MigrateUserIfNeeded(string oldLoginName, UserProfile userProfile)
	{
		uint startTag = TaggingUtilities.ReserveTag(6161747u);
		uint successTag = TaggingUtilities.ReserveTag(6161748u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6161749u);
		string scenarioName = "WSSSync_ProfileCopier_MigrateUserIfNeeded";
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("oldLoginName", oldLoginName);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		string text = userProfile.AccountName;
		if (!SPClaimProviderManager.IsEncodedClaim(text) && SPClaimProviderManager.IsEncodedClaim(oldLoginName))
		{
			text = SPClaimProviderManager.CreateUserClaim(text, SPOriginalIssuerType.Windows).ToEncodedString();
		}
		dictionary.Add("newLoginName", text);
		if (string.Compare(oldLoginName, text, StringComparison.OrdinalIgnoreCase) == 0)
		{
			return;
		}
		ULS.SendTraceTag(2410467u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileCopier.MigrateUserIfNeeded is calling MigrateUser from '{0}' to '{1}'", oldLoginName, text);
		try
		{
			bool enforceSidHistory = false;
			if (userProfile.PartitionID != SPServiceApplicationUtilities.DefaultPartitionId && SPClaimProviderManager.IsEncodedClaim(text))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(text);
				SPOriginalIssuerType issuerType = SPOriginalIssuers.GetIssuerType(sPClaim.OriginalIssuer);
				enforceSidHistory = issuerType != SPOriginalIssuerType.Windows;
			}
			SPFarm.Local.MigrateUserAccount(userProfile.PartitionID, oldLoginName, text, enforceSidHistory);
			sPReliabilityMonitor.Success(dictionary);
		}
		catch (Exception ex)
		{
			dictionary.Add("MigrateUserException", ex.Message);
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6161750u), string.Format(CultureInfo.InvariantCulture, "Failed to migrate old login name: {0} to new login name: {1} with exception: {2}", new object[3]
			{
				oldLoginName,
				text,
				ex.ToString()
			}), dictionary);
			if (SPUtility.FIsFatalException(ex))
			{
				throw;
			}
			string output = string.Format(CultureInfo.InvariantCulture, "ProfileCopier.MigrateUserIfNeeded: exception: {0}, stack trace: {1}", new object[2]
			{
				ex.ToString(),
				ex.StackTrace.ToString()
			});
			ULS.SendTraceTag(2195473u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, output);
		}
	}

	private static void RenameMySiteIfNeeded(SPSite site, UserProfile userProfile)
	{
		ULS.SendTraceTag(7422294u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: entry point for {0}", userProfile.AccountName);
		string text = userProfile.MakePersonalSiteUrl();
		if (string.IsNullOrEmpty(text) || string.Compare(text, Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(site.Url), StringComparison.OrdinalIgnoreCase) != 0)
		{
			ULS.SendTraceTag(7422295u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: Either the user doesn't have MySite or this is not his MySite  for {0}. Leaving.", userProfile.AccountName);
			return;
		}
		UserProfileValueCollection userProfileValueCollection = userProfile["PersonalSpace"];
		string text2 = (string)userProfileValueCollection.Value;
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(userProfile);
		bool flag = false;
		SPReliabilityMonitorBase.WriteStartTag(5574937u, "Start renaming");
		IncreasePerfCounter(PCID.MySiteRenameScenarioStart, 1L);
		if (Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.IsExpectedMySiteUrl(userProfile, text2))
		{
			ULS.SendTraceTag(7422296u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: My site is with the correct name. No changes required.for {0}. Leaving.", userProfile.AccountName);
			return;
		}
		string relativeUrl = null;
		string absoluteUrl = null;
		if ((VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && !Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetNewMySiteUrl(userProfile, out relativeUrl, out absoluteUrl)) || (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && !mySiteInstantiationManager.GetNewMySiteUrl(userProfile.ProfileManager.MySiteHostUrl, userProfile.AccountName, out relativeUrl, out absoluteUrl)))
		{
			SPReliabilityMonitorBase.WriteFailureTag(5574938u, "Failed renaming due to GetMySiteUrl");
			IncreasePerfCounter(PCID.MySiteRenameScenarioFail, 1L);
			ULS.SendTraceTag(5574939u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "RenameMySiteIfNeeded: Renaming my site for '{0}' failed. Could not get a new url", userProfile.AccountName);
			return;
		}
		userProfileValueCollection.SetUnvalidatedValue(relativeUrl);
		Uri uri = new Uri(userProfile.MakePersonalSiteUrl());
		ULS.SendTraceTag(2158942u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: Renaming my site URL for '{0}' to '{1}'.", userProfile.AccountName, uri);
		try
		{
			site.Rename(uri);
			flag = true;
			SPReliabilityMonitorBase.WriteSuccessTag(5574940u, "Succeeded renaming");
			IncreasePerfCounter(PCID.MySiteRenameScenarioSuccess, 1L);
			ULS.SendTraceTag(7422297u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: Successful rename of my site URL for '{0}' to '{1}'.", userProfile.AccountName, uri);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2158944u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "RenameMySiteIfNeeded: Renaming my site for '{0}' failed. Exception: {1}.", userProfile.AccountName, ex);
			SPReliabilityMonitorBase.WriteFailureTag(5574941u, "Failed renaming due to GetMySiteUrl");
			IncreasePerfCounter(PCID.MySiteRenameScenarioFail, 1L);
		}
		if (flag)
		{
			userProfile.Commit();
			ULS.SendTraceTag(7422298u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: Commit executed for my site URL for '{0}' to '{1}'.", userProfile.AccountName, uri);
			try
			{
				userProfile.UpdateFeedIdentifier(site.RootWeb);
				return;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(9250454u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "RenameMySiteIfNeeded: Updateing feed identifer failed for '{0}' with exception: {0}.", userProfile.AccountName, ex2);
				return;
			}
		}
		ULS.SendTraceTag(7422299u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "RenameMySiteIfNeeded: Rename FAILED for my site URL for '{0}' to '{1}'.", userProfile.AccountName, uri);
		userProfileValueCollection.SetUnvalidatedValue(text2, setDirty: false);
		userProfileValueCollection.IsDirty = false;
	}

	private static void IncreasePerfCounter(PCID counter, long value)
	{
		try
		{
			ULS.PerfmonIncrement(counter, value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5574976u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "Exception increasing performance counter for PCID {0} : {1}", counter.Id.ToString(CultureInfo.InvariantCulture), ex.ToString());
		}
	}

	private void CopyUserSettingsFromProfile(SPUser user, object providerContext, Dictionary<UserProfile, SPRegionalSettings> userRegionalSettingsCache, Dictionary<UserProfile, SPLanguageSettings> userLanguageSettingsCache)
	{
		SPUserSettingsProvider usProvider = UserSettingsProvider;
		if (usProvider == null || user == null)
		{
			return;
		}
		UserProfile userProfile = providerContext as UserProfile;
		if (userProfile["SPS-RegionalSettings-Initialized"].Value == null || !(bool)userProfile["SPS-RegionalSettings-Initialized"].Value)
		{
			ULS.SendTraceTag(2142743u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Not syncing language and region settings for {0}. Regional settings not initialized.", userProfile.AccountName);
			return;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			string text = string.Empty;
			string text2 = string.Empty;
			try
			{
				if (user != null)
				{
					text = user.LoginName;
					SPRegionalSettings value = null;
					SPLanguageSettings value2 = null;
					if (userRegionalSettingsCache == null || !userRegionalSettingsCache.TryGetValue(userProfile, out value))
					{
						value = usProvider.GetUserRegionalSettings(providerContext, user);
						if (userRegionalSettingsCache != null)
						{
							userRegionalSettingsCache[userProfile] = value;
						}
					}
					if (userLanguageSettingsCache == null || !userLanguageSettingsCache.TryGetValue(userProfile, out value2))
					{
						value2 = usProvider.GetUserLanguageSettings(providerContext, user);
						if (userLanguageSettingsCache != null)
						{
							userLanguageSettingsCache[userProfile] = value2;
						}
					}
					int iD = user.ID;
					using SPSite sPSite = new SPSite(user.ParentWeb.Site.ID);
					text2 = sPSite.Url;
					ULS.SendTraceTag(2142744u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Syncing language and region settings for user {0}, site collection {1}.", text, text2);
					SPWeb sPWeb = sPSite.OpenWeb();
					SPUser byID = sPWeb.SiteUsers.GetByID(iD);
					byID.IsUserSettingsSyncedWithProvider = true;
					byID.UpdateUserSettings(value, value2);
					return;
				}
			}
			catch (UnauthorizedAccessException)
			{
				ULS.SendTraceTag(2142745u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UnauthorizedAccessException thrown when syncing language and region properties for user {0}, site collection {1}.", text, text2);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(2187523u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Unexpected exception occurred, user {0}, site collection {1}, continuing sync: {2}", text, text2, ex2.ToString());
			}
		});
	}
}
