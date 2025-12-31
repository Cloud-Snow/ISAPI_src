using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.SiteProvisioning;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("18E8C9B8-6045-4853-9058-1E43FC03BB0C")]
internal class MySiteInstantiationManager : Microsoft.Office.Server.SiteProvisioning.SiteProvisioningManager<Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext>
{
	internal enum SQMResult
	{
		FullPersonalSite,
		SocialOnly,
		MyBraryOnly,
		Failure,
		FullPersonalSiteS0,
		FullPersonalSiteWithMUI,
		FullPersonalSiteS0WithMUI,
		FullPersonalSiteS0WithDocumentWebParserDisabled,
		FullPersonalSiteS0WithMUIAndDocumentWebParserDisabled
	}

	[Flags]
	private enum MySiteFlights
	{
		None = 0,
		MUIEnabled = 1,
		DocumentWebParserDisabled = 2
	}

	internal class PersonalSiteInstantiationContext
	{
		internal SQMResult m_SQMResult = SQMResult.Failure;

		private string m_mySitePortalUrl;

		private int m_mySiteHostLcid = -1;

		private int m_defaultCompatibilityLevel;

		private Exception m_LastException;

		private bool m_bCanUseStorage;

		private bool m_bCanUseMicrobloggingAndFollowing;

		private bool m_bCanPersonalize;

		private bool m_bIsUserLicensedForMySites;

		private string m_quotaTemplateName;

		private bool m_perUserQuotaFlightEnabled;

		internal string MySitePortalUrl => m_mySitePortalUrl;

		internal int MySiteHostLcid
		{
			get
			{
				if (m_mySiteHostLcid < 0 && m_mySitePortalUrl != null)
				{
					try
					{
						using SPSite sPSite = new SPSite(m_mySitePortalUrl);
						SPWeb rootWeb = sPSite.RootWeb;
						m_mySiteHostLcid = checked((int)rootWeb.Language);
					}
					catch (Exception lastException)
					{
						m_LastException = lastException;
					}
				}
				if (m_mySiteHostLcid >= 0)
				{
					return m_mySiteHostLcid;
				}
				return 0;
			}
		}

		internal Exception LastException => m_LastException;

		internal bool CanPersonalize => m_bCanPersonalize;

		internal bool CanCreatePersonalSite
		{
			get
			{
				if (IsUserLicensedForMySites)
				{
					return HasStorageOrSocialUPAPermissions;
				}
				return false;
			}
		}

		private bool IsUserLicensedForMySites => m_bIsUserLicensedForMySites;

		private bool HasStorageOrSocialUPAPermissions
		{
			get
			{
				if (!m_bCanUseStorage)
				{
					return m_bCanUseMicrobloggingAndFollowing;
				}
				return true;
			}
		}

		internal bool CanUseMicrobloggingAndFollowing => m_bCanUseMicrobloggingAndFollowing;

		internal bool CanUseStorage => m_bCanUseStorage;

		internal bool MySiteHostSupportsPersonalSiteCreation => null == m_LastException;

		internal string QuotaTemplate => m_quotaTemplateName;

		internal string WebTemplate
		{
			get
			{
				string empty = string.Empty;
				SPSite sPSite = new SPSite(MySitePortalUrl);
				using (sPSite)
				{
					try
					{
						bool isMUIEnabledInMySiteHost = IsMUIEnabledInMySiteHost(sPSite);
						int effectiveCompatibilityLevel = GetEffectiveCompatibilityLevel(sPSite);
						empty = GetWebTemplate(effectiveCompatibilityLevel, isMUIEnabledInMySiteHost, ref m_SQMResult);
						ULS.SendTraceTag(5251863u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.Medium, "Using web template {0} for personal site creation", empty);
						return empty;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(5251864u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.High, "Exception retrieving web template configuration for personal site creation. {0}", ex);
						throw;
					}
				}
			}
		}

		internal PersonalSiteInstantiationContext(UserProfileManager objManager, UserProfile userProfile)
		{
			m_mySitePortalUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(objManager.UserProfileApplicationProxy.GetMySitePortalUrl(SPUrlZone.Default, objManager.PartitionID));
			if (string.IsNullOrEmpty(m_mySitePortalUrl))
			{
				return;
			}
			SPSite sPSite = null;
			try
			{
				sPSite = new SPSite(m_mySitePortalUrl);
				Init(objManager, userProfile, sPSite);
			}
			catch (Exception lastException)
			{
				m_LastException = lastException;
			}
			finally
			{
				sPSite?.Close();
			}
		}

		internal static string GetLayoutsFolder(int compatibilityLevel)
		{
			string text = "_layouts";
			if (compatibilityLevel >= 15)
			{
				text = text + "/" + compatibilityLevel;
			}
			return text;
		}

		private void Init(UserProfileManager objManager, UserProfile userProfile, SPSite mySiteHost)
		{
			if (string.IsNullOrEmpty(m_mySitePortalUrl))
			{
				m_mySitePortalUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(objManager.UserProfileApplicationProxy.GetMySitePortalUrl(SPUrlZone.Default, objManager.PartitionID));
			}
			if (string.IsNullOrEmpty(m_mySitePortalUrl))
			{
				return;
			}
			SPWebApplication sPWebApplication = null;
			if (mySiteHost != null)
			{
				sPWebApplication = mySiteHost.WebApplication;
				m_defaultCompatibilityLevel = SPUtility.GetDefaultCompatibilityLevel(sPWebApplication, mySiteHost.SiteSubscription);
			}
			DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.AuthZenAddClaimsToEnsureUserCodePath, null, Guid.Empty, out m_perUserQuotaFlightEnabled);
			if (m_defaultCompatibilityLevel < 15)
			{
				m_bIsUserLicensedForMySites = true;
			}
			else if (sPWebApplication != null)
			{
				SetUserLicenseAndQuotaForUser(userProfile, mySiteHost);
			}
			if (userProfile.HasFullAccessRights)
			{
				m_bCanUseStorage = objManager.UserProfileApplicationProxy.CheckUserAccess(objManager.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.CreatePersonalSite);
				m_bCanUseMicrobloggingAndFollowing = CheckUserAccess(objManager, 15, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UseMicrobloggingAndFollowing);
				m_bCanPersonalize = objManager.UserProfileApplicationProxy.CheckUserAccess(objManager.PartitionID, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights.UsePersonalFeatures);
				if (!m_bCanPersonalize && m_defaultCompatibilityLevel >= 15)
				{
					m_bCanPersonalize = HasStorageOrSocialUPAPermissions;
				}
				ULS.SendTraceWithCallStackTag(5251860u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Call to PersonalSiteInstantiationState::Init for {0} with IsUserSelf(): {1}, IsProfileAdmin: {2}, resulted in m_bCanUseStorage: {3}, m_bCanUseMicrobloggingAndFollowing: {4}, m_bCanPersonalize: {5}, m_bIsUserLicensedForMySites: {6}, m_quotaTemplateName: {7}", userProfile["AccountName"].Value, userProfile.IsSelf, userProfile.IsProfileAdmin, m_bCanUseStorage, m_bCanUseMicrobloggingAndFollowing, m_bCanPersonalize, m_bIsUserLicensedForMySites, m_quotaTemplateName);
			}
			else
			{
				ULS.SendTraceWithCallStackTag(5251861u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Call to PersonalSiteInstantiationState::Init for {0} with IsUserSelf(): {1}, IsProfileAdmin: {2}. All UPA permissions returned as false.", userProfile["AccountName"].Value, userProfile.IsSelf, userProfile.IsProfileAdmin);
			}
		}

		private void SetUserLicenseAndQuotaForUser(UserProfile userProfile, SPSite mySiteHost)
		{
			Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.SetUserLicenseAndQuotaForUser(userProfile, mySiteHost, m_perUserQuotaFlightEnabled, ref m_bIsUserLicensedForMySites, out m_quotaTemplateName);
		}

		private bool CheckUserAccess(UserProfileManager userProfileManager, int minCompatibilityLevel, Microsoft.Office.Server.Administration.UserProfileApplicationUserRights rights)
		{
			if (MySiteHostSupportsPersonalSiteCreation && m_defaultCompatibilityLevel >= minCompatibilityLevel)
			{
				return userProfileManager.UserProfileApplicationProxy.CheckUserAccess(userProfileManager.PartitionID, rights);
			}
			return false;
		}

		internal void SQMLogResult()
		{
			Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.SQMLogResult(m_SQMResult);
		}

		internal void AppendCanCreatePersonalSiteDiagnosticInformation(StringBuilder sb)
		{
			if (sb != null)
			{
				sb.Append("Is user licensed == ");
				sb.AppendLine(IsUserLicensedForMySites.ToString());
				sb.Append("Storage&Social UPA Permission == ");
				sb.AppendLine(HasStorageOrSocialUPAPermissions.ToString());
			}
		}

		internal PersonalSiteInstantiationState GetCanCreatePersonalSiteInstantiationFailureState()
		{
			if (!IsUserLicensedForMySites)
			{
				return PersonalSiteInstantiationState.PermissionsUserNotLicensed;
			}
			return PersonalSiteInstantiationState.PermissionsUPANotGranted;
		}

		internal static int GetEffectiveCompatibilityLevel(SPSite mySiteHost)
		{
			SPCompatibilityRange compatibilityRange = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetCompatibilityRange(mySiteHost);
			int minCompatibilityLevel = compatibilityRange.MinCompatibilityLevel;
			int maxCompatibilityLevel = compatibilityRange.MaxCompatibilityLevel;
			int compatibilityLevel = mySiteHost.CompatibilityLevel;
			int result = compatibilityLevel;
			if (compatibilityLevel > maxCompatibilityLevel)
			{
				result = maxCompatibilityLevel;
			}
			if (compatibilityLevel < minCompatibilityLevel)
			{
				SPServiceContext serviceContext = ((SPServiceContext.Current != null) ? SPServiceContext.Current : SPServiceContext.GetContext(mySiteHost));
				UserProfile userProfile = ProfileLoader.GetProfileLoader(serviceContext).GetUserProfile(bCreateIfNotExist: false);
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("Creating a Personal Site at a compatibility level greater than the My Site Host is not supported. ");
				stringBuilder.AppendLine("This error occurs when both the MinCompatibilityLevel and the MaxCompatibilityLevel of the WebApplication are set to the same value, and that value is greater than the My Site Host compatibility level. ");
				stringBuilder.AppendLine("To fix this condition, either upgrade the My Site Host so that it matches the MinCompatibilityLevel and MaxCompatibilityLevel of the WebApplication, ");
				stringBuilder.Append("or set the MinCompatibilityLevel of the WebApplication to the same value as the My Site Host compatibility level.");
				ULS.SendTraceTag(5251865u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.High, "Error: Cannot create personal site for user {0}. {1}", userProfile.DisplayName, stringBuilder.ToString());
			}
			return result;
		}

		internal static bool DoesSiteMasterExist(SPSite mySiteHost, string personalSiteUrl, out SPContentDatabase contentDatabase)
		{
			bool result = false;
			SQMResult o_SQMResult = SQMResult.Failure;
			string webTemplate = GetWebTemplate(mySiteHost.CompatibilityLevel, IsMUIEnabledInMySiteHost(mySiteHost), ref o_SQMResult);
			contentDatabase = mySiteHost.WebApplication.Sites.GetContentDatabaseForSiteCreation(mySiteHost.SiteSubscription, useHostHeaderAsSiteName: false, new Uri(personalSiteUrl));
			if (contentDatabase != null)
			{
				result = contentDatabase.DoesSiteMasterExist(webTemplate, mySiteHost.RootWeb.Language, mySiteHost.CompatibilityLevel);
			}
			else
			{
				ULS.SendTraceTag(5838302u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationManager:DoesSiteMasterExist: No content database found. My site host: [{0}].", mySiteHost.Url);
			}
			return result;
		}
	}

	private const int mySiteNamingLimit = 3;

	private const int mySiteNamingExceptionalLimit = 4;

	private const string MySiteViralQuotaTemplate = "Personal Site Viral";

	private const string MySiteLiteQuotaTemplate = "Personal Site Lite";

	private const string WebTemplatePrefix = "SPSPERS#";

	private const string mySiteDenyPermissionsMaskGroupId = "SSSCNoACP";

	private const int ErrorNotEnoughQuota = -2147023080;

	private static readonly Guid MUIWebFeatureId = new Guid("9EABD738-48B1-4A40-A109-AA75458ED7EA");

	private static readonly Dictionary<int, Tuple<int, SQMResult>> WebTemplateMapForFlights = new Dictionary<int, Tuple<int, SQMResult>>
	{
		{
			0,
			new Tuple<int, SQMResult>(6, SQMResult.FullPersonalSiteS0)
		},
		{
			1,
			new Tuple<int, SQMResult>(8, SQMResult.FullPersonalSiteS0WithMUI)
		},
		{
			2,
			new Tuple<int, SQMResult>(9, SQMResult.FullPersonalSiteS0WithDocumentWebParserDisabled)
		},
		{
			3,
			new Tuple<int, SQMResult>(10, SQMResult.FullPersonalSiteS0WithMUIAndDocumentWebParserDisabled)
		}
	};

	internal UserProfile profile;

	private PersonalSiteInstantiationContext personalSiteInstantiationContext;

	internal PersonalSiteInstantiationContext UserPersonalSiteInstantiationContext
	{
		get
		{
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
			{
				return InitPersonalSiteInstantiationContext(provCtx.Profile);
			}
			if (personalSiteInstantiationContext == null)
			{
				InitPersonalSiteInstantiationContext();
			}
			return personalSiteInstantiationContext;
		}
	}

	internal MySiteInstantiationManager(UserProfile profile)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
		{
			provCtx = new Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext(profile);
		}
		else
		{
			this.profile = profile;
		}
	}

	internal MySiteInstantiationManager(Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext provCtx)
	{
		base.provCtx = provCtx;
	}

	private void InitPersonalSiteInstantiationContext()
	{
		personalSiteInstantiationContext = InitPersonalSiteInstantiationContext(profile);
	}

	internal static PersonalSiteInstantiationContext InitPersonalSiteInstantiationContext(UserProfile profile)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:InitPersonalSiteInstantiationContext", 6566168u, 6566169u, 6566170u, profile.AccountName, default(Guid));
		PersonalSiteInstantiationContext result = new PersonalSiteInstantiationContext(profile.UserProfileManager, profile);
		sPReliabilityMonitor.Success();
		return result;
	}

	internal void CreateMySite(int lcid, SPContentDatabase contentDatabase)
	{
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("MySiteInstantiationManager:CreateMySite", 6146018u, 6146048u, 6146019u, profile.AccountName, default(Guid));
		try
		{
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(profile.ID, delegate
			{
				try
				{
					using (new SPMonitoredScope("MySiteInstantiationManager:CreateMySite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
					{
						string mySiteHostUrl = profile.UserProfileManager.MySiteHostUrl;
						if (string.IsNullOrEmpty(mySiteHostUrl))
						{
							UpdateMySiteCreationMonitoringData("No my site host url - UnauthorizedAccessException", PersonalSiteInstantiationState.PermissionsEmptyHostUrl);
							throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs18"));
						}
						SPSite sPSite = null;
						try
						{
							sPSite = new SPSite(mySiteHostUrl);
						}
						catch (FileNotFoundException ex)
						{
							string currentUserName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
							bool flag = SPFarm.Local.CurrentUserIsAdministrator();
							ULS.SendTraceTag(6370836u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "UserProfile.CreatePersonalSite: Exception instantiating mysite host {0}. Current user name is: {1}. Farm admin: {2}. Exception: {3}", mySiteHostUrl, currentUserName, flag, ex.ToString());
							throw;
						}
						using (sPSite)
						{
							int effectiveCompatibilityLevel = PersonalSiteInstantiationContext.GetEffectiveCompatibilityLevel(sPSite);
							CreatePersonalSiteWithSQM(sPSite, mySiteHostUrl, effectiveCompatibilityLevel, lcid, contentDatabase);
							UserPersonalSiteInstantiationContext.SQMLogResult();
						}
					}
				}
				catch (Exception ex2)
				{
					monitor.UnexpectedFailure(ex2);
					ULS.SendTraceTag(5251866u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "UserProfile.CreatePersonalSite: Exception creating personal site for {0}. site creation attempt: [{1}], Exception: {2}", profile["AccountName"].Value, profile.PersonalSiteNumberOfRetries, ex2.ToString());
					SQM.SetDpValue(SQMDP.DATAID_PERSONALSITEINSTANTIATION, 3u);
					throw;
				}
			});
			monitor.Success();
		}
		finally
		{
			if (monitor != null)
			{
				((IDisposable)monitor).Dispose();
			}
		}
	}

	internal void CreateMySiteEnqueue(bool isInteractive, out Guid workItemType)
	{
		Guid wiType = Guid.Empty;
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(profile.ID, delegate
		{
			InitPersonalSiteContextAndDoUPAChecks();
			Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.AddWorkItem(profile, isInteractive, out wiType);
		});
		workItemType = wiType;
	}

	internal void InitPersonalSiteContextAndDoUPAChecks()
	{
		InitPersonalSiteContextAndDoUPAChecks(profile);
	}

	private static void InitPersonalSiteContextAndDoUPAChecks(UserProfile profile)
	{
		SPReliabilityMonitorBase.WriteStartTag(6146049u, "MySiteInstantiationManager:InitPersonalSiteContextAndDoUPAChecks");
		using (new SPMonitoredScope("MySiteInstantiationManager:InitPersonalSiteContextAndDOUPAChecks", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:InitPersonalSiteContextAndDoUPAChecks", 6146049u, 6146050u, 6566171u, profile.AccountName, default(Guid));
			PersonalSiteInstantiationContext personalSiteInstantiationContext = InitPersonalSiteInstantiationContext(profile);
			profile.UpdatePersonalSiteCapabilities(profile.PersonalSiteCapabilities);
			if ((!profile.HasFullAccessRights || !personalSiteInstantiationContext.CanCreatePersonalSite || !personalSiteInstantiationContext.CanPersonalize) && !profile.UserProfileManager.IsAppProfileAdmin)
			{
				if (!personalSiteInstantiationContext.CanCreatePersonalSite)
				{
					UpdateMySiteCreationMonitoringData(profile, "Does not have the capabilites or license to create a personal site - UnauthorizedAccessException", personalSiteInstantiationContext.GetCanCreatePersonalSiteInstantiationFailureState());
				}
				else
				{
					UpdateMySiteCreationMonitoringData(profile, "Does not have appropriate permissions - UnauthorizedAccessException", PersonalSiteInstantiationState.PermissionsGeneralFailure);
				}
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566172u), "UnauthorizedAccessException");
				ULS.SendTraceTag(6161795u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UserProfile.InitPersonalSiteContextAndDoUPAChecks: User [{0}] does NOT have permissions to create personal sites for host [{1}].", profile.AccountName, profile.UserProfileManager.MySiteHostUrl);
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs17"));
			}
			sPReliabilityMonitor.Success();
		}
	}

	private void ValidateCanCreatePersonalSite(string mySitePortalUrl, int lcid)
	{
		ValidateCanCreatePersonalSite(profile, mySitePortalUrl, lcid);
	}

	private static void ValidateCanCreatePersonalSite(UserProfile profile, string mySitePortalUrl, int lcid)
	{
		using (new SPMonitoredScope("MySiteInstantiationManager:ValidateCanCreatePersonalSite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:ValidateCanCreatePersonalSite", 6146051u, 6146053u, 6566173u, profile.AccountName, default(Guid));
			if (Microsoft.Office.Server.UserProfiles.PeopleSetup.OnlyBasicFeaturesInstalled())
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566174u), "Only basic features are installed. - UnauthorizedAccessException");
				UpdateMySiteCreationMonitoringData(profile, "Only basic features are installed. - UnauthorizedAccessException", PersonalSiteInstantiationState.PermissionsNoMySitesInPeopleLight);
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs17"));
			}
			PersonalSiteInstantiationContext personalSiteInstantiationContext = InitPersonalSiteInstantiationContext(profile);
			if (!personalSiteInstantiationContext.MySiteHostSupportsPersonalSiteCreation)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566175u), "Personal Site Context could not be initialized . - UnauthorizedAccessException");
				mySitePortalUrl = ((mySitePortalUrl == null) ? "(No site configured)" : mySitePortalUrl);
				ULS.SendTraceTag(5251867u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UserProfile.CreatePersonalSite: Tried to create site for {0}, but this site does not host personal sites (try '{1}')", profile["AccountName"].Value, mySitePortalUrl);
				UpdateMySiteCreationMonitoringData(profile, "Personal Site Context could not be initialized - UnauthorizedAccessException", PersonalSiteInstantiationState.PermissionsHostFailedToInitializePersonalSiteContext);
				throw new UnauthorizedAccessException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_cs19"), new object[1] { mySitePortalUrl }), personalSiteInstantiationContext.LastException);
			}
			using (SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor("UserProfileApplicationProxy:GetPersonalSiteConfiguration", 6566176u, 6566177u, 6566178u, profile.AccountName, default(Guid)))
			{
				Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(profile);
				if (lcid != 0 && !personalSiteConfiguration.IsPersonalSiteMultipleLanguage && lcid != personalSiteInstantiationContext.MySiteHostLcid)
				{
					sPReliabilityMonitor.ExpectedFailure(6146052u, "Language mismatch between the language of personal site and my site host");
					UpdateMySiteCreationMonitoringData(profile, "Language mismatch between the language of personal site and my site host. - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.ErrorLanguageNotInstalled);
					throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("Exception_UserProfile_cs20"), PersonalSiteCreateConfigurationException.ErrorType.LanguageNotInstalled);
				}
				sPReliabilityMonitor2.Success();
			}
			sPReliabilityMonitor.Success();
		}
	}

	private void CreatePersonalSiteWithSQM(SPSite mySiteHost, string mySitePortalUrl, int overrideCompatLevel, int lcid, SPContentDatabase contentDatabase)
	{
		ValidateCanCreatePersonalSite(mySitePortalUrl, lcid);
		int mySiteHostLcid = UserPersonalSiteInstantiationContext.MySiteHostLcid;
		if (lcid == 0)
		{
			lcid = mySiteHostLcid;
		}
		try
		{
			ULS.SendTraceTag(5251868u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Verbose, "UserProfile.CreatePersonalSite (BEGIN): '{0}'.", profile.AccountName);
			string text = profile.MakePersonalSiteUrl(SPUrlZone.Default);
			if (!string.IsNullOrEmpty(text) && mySiteHost != null)
			{
				Uri siteUri = new Uri(text);
				string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(siteUri);
				if (TestIfMySiteCanReconnect(text, serverRelativeUrl) == SiteReconnectResult.Success)
				{
					return;
				}
			}
			try
			{
				ULS.PerfmonEvent(PCID.InProgressCreations);
				using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope(string.Concat("UserProfile.CreatePersonalSite() for '", profile["AccountName"].Value, "'"), 60000u, new SPSqlQueryCounter(), new SPCPUCycleCounter());
				string strSiteRelative = string.Empty;
				string strSiteFullUrl = string.Empty;
				string strOwnerLogin = (string)profile["AccountName"].Value;
				Microsoft.Office.Server.UserProfiles.MySiteNamingFormat mySiteNamingFormat = Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username;
				int mySiteNamingIndex = 1;
				while (true)
				{
					if (GetMySiteUrl(mySitePortalUrl, strOwnerLogin, shouldReconnect: true, out strSiteRelative, out strSiteFullUrl, ref mySiteNamingFormat, ref mySiteNamingIndex) == SiteReconnectResult.Success)
					{
						using (new SPMonitoredScope("MySiteInstantiationManager:ReconnectToMySite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
						{
							ReconnectToMySite(strSiteFullUrl, strSiteRelative);
						}
						break;
					}
					try
					{
						CreateSite(strSiteRelative, strSiteFullUrl, overrideCompatLevel, lcid, contentDatabase);
					}
					catch (PersonalSiteCreateException ex)
					{
						if (ex.InnerException != null && Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.IsExistingSiteException(ex.InnerException))
						{
							ULS.SendTraceTag(5809184u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "CreateSite failed with Exception for duplicate site row. Url: [{0}], Exception: {1}.", strSiteFullUrl, ex.ToString());
							continue;
						}
						throw;
					}
					break;
				}
				StringBuilder stringBuilder = new StringBuilder();
				foreach (ISPPerformanceMonitor monitor in sPMonitoredScope.Monitors)
				{
					if (monitor is SPSqlQueryCounter sPSqlQueryCounter)
					{
						stringBuilder.AppendFormat("<SQLQueryCounter: [TotalDuration: ({0})], [TotalQueryCount: ({1})], [IsExcessive: ({2})].>", sPSqlQueryCounter.TotalDuration, sPSqlQueryCounter.TotalQueryCount, sPSqlQueryCounter.ValueIsExcessive);
						continue;
					}
					stringBuilder.AppendFormat("<[Name: ({0})], [Value: ({1})], [IsExcessive: ({2})].>", monitor.Name, monitor.Value, monitor.ValueIsExcessive);
					if (monitor is SPExecutionTimeCounter sPExecutionTimeCounter)
					{
						double num = Convert.ToDouble(sPExecutionTimeCounter.Value, CultureInfo.InvariantCulture);
						if (num > 40000.0)
						{
							ULS.SendTraceTag(5251871u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "[Long execution] CreatePersonalSite for user ({0}): took longer than 40 seconds: ({1}).", profile.AccountName, num);
						}
					}
				}
				ULS.SendTraceTag(5251872u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Perf] MonitoredScope Info for user: ({0}): {1}", profile.AccountName, stringBuilder.ToString());
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(5251873u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Exception while creating personal site: ({0}) for ({1}): ({2}).", text, profile.AccountName, ex2);
				UserProfileValueCollection userProfileValueCollection = profile["PersonalSpace"];
				if (userProfileValueCollection.Count == 0)
				{
					userProfileValueCollection.SetUnvalidatedValue("SPSSITEERROR");
					profile.Commit();
				}
				throw;
			}
			finally
			{
				ULS.PerfmonIncrement(PCID.InProgressCreations, -1L);
			}
		}
		finally
		{
			ULS.SendTraceTag(5251874u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Verbose, "UserProfile.CreatePersonalSite (END): '{0}'.", profile.AccountName);
		}
	}

	private SPSite GetSiteIfExists(string strUrl, out bool isIncompleteSite)
	{
		SPSite sPSite = null;
		isIncompleteSite = false;
		bool flag = true;
		try
		{
			if (strUrl != null)
			{
				Uri uri = new Uri(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(strUrl));
				if (SPSite.Exists(uri))
				{
					try
					{
						sPSite = new SPSite(uri.OriginalString);
					}
					catch (FileNotFoundException)
					{
					}
					catch (DirectoryNotFoundException)
					{
					}
					if (sPSite == null)
					{
						return null;
					}
					if (SPSite.Exists(uri, checkContentDb: true))
					{
						if (sPSite.RootWeb.Provisioned)
						{
							ULS.SendTraceTag(8176033u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Found valid personal site: [{0}] for [{1}]", sPSite.Url, profile.AccountName);
							flag = false;
							return sPSite;
						}
						ULS.SendTraceTag(5251869u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "A personal site already exists for user '{0}'. However, the RootWeb is NOT provisioned correctly.", profile.AccountName);
						isIncompleteSite = true;
					}
					else
					{
						ULS.SendTraceTag(6297251u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "The personal site [{0}] for user '{1}' is only in cache and not in Content DB. Invalidating the cache.", uri, profile.AccountName);
						SPSite.InvalidateCacheEntry(uri, sPSite.ID);
						if (SPSite.Exists(uri))
						{
							ULS.SendTraceTag(6297280u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "The personal site [{0}] for user '{1}' is a sitemap orphan and not in Content DB.", uri, profile.AccountName);
							isIncompleteSite = true;
						}
					}
				}
			}
			return null;
		}
		finally
		{
			if (flag && sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
	}

	private void CreateSite(string strSiteRelative, string strSiteFullUrl, int overrideCompatLevel, int lcid, SPContentDatabase contentDatabase)
	{
		string strOwnerName = (string)profile["PreferredName"].Value;
		string strOwnerEmail = (string)profile["WorkEmail"].Value;
		string strTitle = (string)profile["PreferredName"].Value;
		string strOwnerLogin = (string)profile["AccountName"].Value;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:CreateSite", 6146054u, 6146061u, 6146060u, strOwnerLogin, default(Guid));
		string strSecondaryLogin = null;
		if (profile.UserProfileManager.strCurrentAccountName != strOwnerLogin && !string.Equals(Process.GetCurrentProcess().ProcessName, "owstimer", StringComparison.OrdinalIgnoreCase) && !profile.UserProfileManager.IsAppProfileAdmin)
		{
			strSecondaryLogin = profile.UserProfileManager.strCurrentAccountName;
		}
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(profile);
		string strError = "";
		SPSite site = null;
		SPWeb spRootWeb = null;
		try
		{
			ULS.SendTraceTag(5251907u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Processing] Attempting to create personal site at ({0}) for user: ({1}).", strSiteFullUrl, strOwnerLogin);
			SPUtility.ValidateFormDigest();
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(profile.UserProfileManager.UserProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, profile.UserProfileManager.PartitionID)));
				bool flag = false;
				foreach (SPLanguage installedLanguage in sPSite.RootWeb.RegionalSettings.InstalledLanguages)
				{
					if (installedLanguage.LCID == lcid)
					{
						flag = true;
					}
				}
				if (!flag)
				{
					ULS.SendTraceTag(5251908u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Failed to create personal site ({0}), desired language of {1} is not installed on this server for user: ({2}).", strSiteFullUrl, lcid.ToString(CultureInfo.InvariantCulture), strOwnerLogin);
					UpdateMySiteCreationMonitoringData("Lcid is not an installed language - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.ErrorLanguageNotInstalled);
					throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("Exception_UserProfile_cs23"), PersonalSiteCreateConfigurationException.ErrorType.LanguageNotInstalled);
				}
				SPPrefixCollection sPPrefixCollection = null;
				sPPrefixCollection = ((!sPSite.HostHeaderIsSiteName) ? sPSite.WebApplication.Prefixes : SPWebService.ContentService.HostHeaderPrefixes);
				if (!sPPrefixCollection.Contains(personalSiteConfiguration.PersonalSiteInclusion))
				{
					UpdateMySiteCreationMonitoringData("Managed path doesnt exits - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.ErrorManagedPathDoesNotExist);
					throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("Exception_UserProfile_cs24"), PersonalSiteCreateConfigurationException.ErrorType.ManagedPathNotExist);
				}
				string description = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("MyPersonalSpace_Description_Text"), new object[1] { strOwnerName });
				profile["PersonalSpace"].SetUnvalidatedValue("SPSSITEERROR");
				profile.Commit();
				sPSite.CatchAccessDeniedException = false;
				bool bIsSscEnabled = false;
				try
				{
					bool bRequireSecondaryContact = false;
					string strInclusionExclusions = string.Empty;
					sPSite.GetSelfServiceSiteCreationSettings(out bIsSscEnabled, out bRequireSecondaryContact, out strInclusionExclusions);
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(5251910u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "CreatePersonalSite failed to GetSelfServiceSiteCreationSettings ({0}, {1}): {2}.", strOwnerLogin, strSiteFullUrl, ex4);
				}
				if (!bIsSscEnabled)
				{
					ULS.SendTraceTag(5251911u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Failed to create site, self service site creation is not enabled on this virtual server ({0}, {1}).", strOwnerLogin, strSiteFullUrl);
					UpdateMySiteCreationMonitoringData("Self service site creation is not enabled - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.PermissionsSelfServiceSiteCreationDisabled);
					throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("UserProfile_CreateMySite_SscRequired"), PersonalSiteCreateConfigurationException.ErrorType.SelfServiceSiteCreationNotEnabled);
				}
				SPReliabilityMonitor sPReliabilityMonitor2 = new SPReliabilityMonitor("MySiteInstantiationManager:SelfServiceCreateSite", 6146055u, 6566179u, 6566208u, strOwnerLogin, default(Guid));
				try
				{
					SPSite sPSite2 = null;
					if (sPSite.HostHeaderIsSiteName)
					{
						sPSite2 = new SPSite(SPUtility.GetFullUrl(sPSite, "/"));
					}
					else
					{
						sPSite2 = sPSite.WebApplication.Sites["/"];
						if (sPSite2 == null)
						{
							ULS.SendTraceTag(5251912u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Failed to get root site so unable to create personal site ({0}, {1}). Create a root site on your server and try again.", strOwnerLogin, strSiteFullUrl);
							UpdateMySiteCreationMonitoringData("Root site not present - PersonalSiteCreateException", PersonalSiteInstantiationState.ErrorRootSiteNotPresent);
							throw new PersonalSiteCreateException(StringResourceManager.GetString("Exception_UserProfile_cs25"));
						}
					}
					using (sPSite2)
					{
						using (new SPMonitoredScope("MySiteInstantiationManager:SelfServiceCreateSite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
						{
							string ownerLogin = strOwnerLogin;
							if (sPSite2.WebApplication.UseClaimsAuthentication && !SPClaimProviderManager.IsEncodedClaim(strOwnerLogin))
							{
								SPClaim sPClaim = SPActiveDirectoryClaimProvider.CreateUserClaim(strOwnerLogin);
								if (sPClaim != null)
								{
									ownerLogin = sPClaim.ToEncodedString();
								}
							}
							SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters
							{
								SiteUrl = strSiteFullUrl,
								Title = strTitle,
								Description = description,
								LCID = checked((uint)lcid),
								CompatibilityLevel = overrideCompatLevel,
								WebTemplate = UserPersonalSiteInstantiationContext.WebTemplate,
								OwnerLogin = ownerLogin,
								OwnerName = strOwnerName,
								OwnerEmail = strOwnerEmail,
								SecondaryContactLogin = strSecondaryLogin,
								SecondaryContactName = null,
								SecondaryContactEmail = null,
								QuotaTemplate = UserPersonalSiteInstantiationContext.QuotaTemplate,
								SiteSubscription = sPSite.SiteSubscription,
								CreateFromSiteMaster = true,
								ContentDatabase = contentDatabase
							};
							if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers))
							{
								sPSiteCollectionAddParameters.ShareByEmailEnabled = provCtx.ShareByEmailEnabled;
							}
							site = sPSite2.SelfServiceCreateSite(sPSiteCollectionAddParameters);
							sPReliabilityMonitor2.Success();
						}
					}
				}
				catch (PersonalSiteCreateException)
				{
					throw;
				}
				catch (Exception ex6)
				{
					ULS.SendTraceTag(5251913u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Failed to create personal site ({0}, {1}): {2}.", strOwnerLogin, strSiteFullUrl, ex6);
					UpdateMySiteCreationMonitoringData("Self service site create call failed - PersonalSiteCreateException", PersonalSiteInstantiationState.ErrorSelfServiceSiteCreateCallFailed);
					throw new PersonalSiteCreateException(StringResourceManager.GetString("Exception_UserProfile_cs25"), ex6);
				}
				finally
				{
					sPReliabilityMonitor2.Dispose();
				}
				site.CatchAccessDeniedException = false;
				site.AllowUnsafeUpdates = true;
				spRootWeb = site.OpenWeb();
				spRootWeb.AllowUnsafeUpdates = true;
				if (!site.ShareByEmailEnabled)
				{
					site.ShareByEmailEnabled = true;
				}
				site.ShareByLinkEnabled = true;
				try
				{
					if (!string.IsNullOrEmpty(sPSite.PortalUrl) && !string.IsNullOrEmpty(sPSite.PortalName))
					{
						site.PortalUrl = sPSite.PortalUrl;
						site.PortalName = sPSite.PortalName;
					}
				}
				catch (Exception ex7)
				{
					strError = strError + " Failed to set PortalUrl or PortalName. " + ex7.ToString();
				}
				try
				{
					foreach (SPUser user in spRootWeb.Users)
					{
						if (user.LoginName.Equals((string)profile["AccountName"].Value, StringComparison.OrdinalIgnoreCase))
						{
							user.IsSiteAdmin = true;
						}
						else
						{
							user.IsSiteAdmin = false;
						}
					}
				}
				catch (Exception ex8)
				{
					strError = strError + " Failed to set owner as site admin for dead web notification. " + ex8.ToString();
				}
				try
				{
					spRootWeb.Locale = sPSite.RootWeb.Locale;
				}
				catch (Exception ex9)
				{
					strError = strError + " Failed to set the locale to match the My Site host. " + ex9.ToString();
				}
				PostSelfServiceCreateSite(site, ref strError, personalSiteConfiguration);
				ULS.SendTraceTag(5251914u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Info] The content database selected for user: ({0}) at ({1}) is ({2}) id ({3}).", strOwnerLogin, strSiteFullUrl, site.ContentDatabase.Name, site.ContentDatabase.Id);
			});
		}
		catch (PersonalSiteCreateConfigurationException ex)
		{
			sPReliabilityMonitor.ExpectedFailure(6146058u, ex);
			ULSEvent.eventSpsCreateMySiteFailure.Send(strOwnerLogin, strSiteFullUrl, ex.ToString());
			throw;
		}
		catch (PersonalSiteCreateException ex2)
		{
			sPReliabilityMonitor.ExpectedFailure(6146059u, ex2);
			ULSEvent.eventSpsCreateMySiteFailure.Send(strOwnerLogin, strSiteFullUrl, ex2.ToString());
			throw;
		}
		catch (Exception ex3)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex3);
			ULSEvent.eventSpsCreateMySiteFailure.Send(strOwnerLogin, strSiteFullUrl, ex3.ToString());
			UpdateMySiteCreationMonitoringData(ex3.ToString(), null);
			throw;
		}
		finally
		{
			if (site != null)
			{
				site.Close();
			}
			if (spRootWeb != null)
			{
				spRootWeb.Close();
			}
		}
		profile["PersonalSpace"].SetUnvalidatedValue(strSiteRelative);
		profile.Commit();
		if (strError.Length > 0)
		{
			UpdateMySiteCreationMonitoringData(strError, PersonalSiteInstantiationState.ErrorPartialCreate);
			ULS.SendTraceTag(5251915u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Personal site was created, but some settings were not applied ({0}, {1}): {2}.", strOwnerLogin, strSiteFullUrl, strError);
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566209u), $"Personal site was created, but some settings were not applied ({strOwnerLogin}, {strSiteFullUrl}): {strError}.");
			throw new PersonalSitePartialCreateException(strError);
		}
		UpdateMySiteCreationMonitoringData(string.Empty, PersonalSiteInstantiationState.Created);
		ULS.SendTraceTag(5251916u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Personal site successfully created for user: ({0}) at ({1}). site creation attempt: [{2}] Note: The UserProfile properties may not take effect till the DbChangePoll timer runs.", strOwnerLogin, strSiteFullUrl, profile.PersonalSiteNumberOfRetries);
		sPReliabilityMonitor.Success();
	}

	internal static bool GetNewMySiteUrl(UserProfile profile, out string relativeUrl, out string absoluteUrl)
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
		{
			throw new NotSupportedException("required flight GeneralSiteProvPhase1 is not enabled");
		}
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(profile);
		return mySiteInstantiationManager.GetNewSiteUrl(out relativeUrl, out absoluteUrl);
	}

	internal bool GetNewMySiteUrl(string mySiteHostUrl, string strOwnerLogin, out string strSiteRelative, out string strSiteFullUrl)
	{
		Microsoft.Office.Server.UserProfiles.MySiteNamingFormat mySiteNamingFormat = Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username;
		int mySiteNamingIndex = 1;
		return GetMySiteUrl(mySiteHostUrl, strOwnerLogin, shouldReconnect: false, out strSiteRelative, out strSiteFullUrl, ref mySiteNamingFormat, ref mySiteNamingIndex) == SiteReconnectResult.NoSiteFound;
	}

	private SiteReconnectResult GetMySiteUrl(string mySiteHostUrl, string strOwnerLogin, bool shouldReconnect, out string strSiteRelative, out string strSiteFullUrl, ref Microsoft.Office.Server.UserProfiles.MySiteNamingFormat mySiteNamingFormat, ref int mySiteNamingIndex)
	{
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:GetMySiteUrl", 6146062u, 6146063u, 6566210u, strOwnerLogin, default(Guid));
			Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(profile);
			SiteNameFormat personalSiteFormat = personalSiteConfiguration.PersonalSiteFormat;
			SiteReconnectResult siteReconnectResult = SiteReconnectResult.Conflict;
			strSiteRelative = string.Empty;
			strSiteFullUrl = string.Empty;
			while (siteReconnectResult != SiteReconnectResult.NoSiteFound)
			{
				if ((mySiteNamingFormat == Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username && personalSiteFormat == SiteNameFormat.Domain_Username) || (mySiteNamingFormat == Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username && personalSiteFormat == SiteNameFormat.Username_CollisionError))
				{
					mySiteNamingFormat++;
				}
				strSiteRelative = CreateMySiteUrl(profile, mySiteNamingFormat, mySiteNamingIndex);
				strSiteFullUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(profile.MakePersonalSiteUrl(mySiteHostUrl, strSiteRelative));
				ULS.SendTraceTag(5574928u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Processing] CreatePersonalSite: Testing for personal site: ({0}) for user: ({1}).", strSiteFullUrl, strOwnerLogin);
				siteReconnectResult = TestIfMySiteCanReconnect(strSiteFullUrl, strSiteRelative);
				if (shouldReconnect && siteReconnectResult == SiteReconnectResult.Success)
				{
					ULS.SendTraceTag(5574929u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Personal site successfully reconnected, with {0} format ({1}) for user: ({2}).", mySiteNamingFormat, strSiteFullUrl, strOwnerLogin);
					sPReliabilityMonitor.Success();
					return siteReconnectResult;
				}
				switch (siteReconnectResult)
				{
				case SiteReconnectResult.Success:
					ULS.SendTraceTag(5574930u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Personal site found when not expecting one at format ({0}) and url ({1}) for user: ({2}), moving on to the next avialable url", mySiteNamingFormat, strSiteFullUrl, strOwnerLogin);
					break;
				case SiteReconnectResult.Conflict:
					ULS.SendTraceTag(5574931u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Personal site name format collision, attempted {0} format ({1}) for user: ({2}).", mySiteNamingFormat, strSiteFullUrl, strOwnerLogin);
					break;
				}
				if (mySiteNamingFormat != Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username_N)
				{
					mySiteNamingFormat++;
				}
				else
				{
					mySiteNamingIndex++;
				}
			}
			sPReliabilityMonitor.Success();
			ULS.SendTraceTag(5574932u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Personal site not found, creating for {0} format ({1}) for user: ({2}).", mySiteNamingFormat - 1, strSiteFullUrl, strOwnerLogin);
			return siteReconnectResult;
		}
	}

	private SiteReconnectResult TestIfMySiteCanReconnect(string fullUrl, string relativeUrl)
	{
		bool isIncompleteSite = false;
		SPSite siteIfExists = GetSiteIfExists(fullUrl, out isIncompleteSite);
		if (isIncompleteSite)
		{
			return SiteReconnectResult.Conflict;
		}
		try
		{
			if (siteIfExists != null)
			{
				siteIfExists.CatchAccessDeniedException = false;
				SPWeb rootWeb = siteIfExists.RootWeb;
				if (Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(rootWeb.ServerRelativeUrl).StartsWith(relativeUrl, StringComparison.OrdinalIgnoreCase))
				{
					SPUser sPUser = null;
					try
					{
						sPUser = siteIfExists.Owner;
					}
					catch
					{
					}
					string text = string.Empty;
					string value = string.Empty;
					if (sPUser != null && !string.IsNullOrEmpty(sPUser.LoginName))
					{
						text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(sPUser.LoginName);
					}
					if (profile["AccountName"] != null)
					{
						value = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(profile["AccountName"].Value.ToString());
					}
					if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(value) && text.Equals(value, StringComparison.OrdinalIgnoreCase) && StringSupport.StringCompareInvariantCulture(rootWeb.WebTemplate, "SPSPERS", ignoreCase: true) == 0 && CompareSids(profile, sPUser, siteIfExists))
					{
						ULS.SendTraceTag(5808911u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Username matches with another user [{1}], using ({2}) as the url for ({0})'s mysite.", profile.AccountName, text, fullUrl);
						return SiteReconnectResult.Success;
					}
					ULS.SendTraceTag(5574933u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Username conflicts with another user [{1}], could not use ({2}) as the url for ({0})'s mysite.", profile.AccountName, text, fullUrl);
					return SiteReconnectResult.Conflict;
				}
			}
			return SiteReconnectResult.NoSiteFound;
		}
		finally
		{
			siteIfExists?.Dispose();
		}
	}

	private static bool CompareSids(UserProfile profile, SPUser objOwner, SPSite site)
	{
		bool flag = false;
		if (!site.WebApplication.UseClaimsAuthentication)
		{
			ULS.SendTraceTag(5808912u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "WebApplication is in legacy mode.");
			byte[] bSID = profile.SID();
			string a = Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(bSID, profile.IsWindowsAccount);
			string sid = objOwner.Sid;
			flag = string.Equals(a, sid, StringComparison.OrdinalIgnoreCase);
		}
		else
		{
			ULS.SendTraceTag(5808913u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "WebAppliccation is in claims mode.");
			string systemUserKey = objOwner.SystemUserKey;
			byte[] bSID2 = profile.SID();
			string text = Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(bSID2, profile.IsWindowsAccount);
			if (string.IsNullOrEmpty(systemUserKey))
			{
				ULS.SendTraceTag(5808914u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SystemUserKey is null or empty.");
			}
			else if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(5808915u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "UserProfile Sid is null or empty.");
			}
			else if (!SPClaimProviderManager.IsEncodedClaim(systemUserKey))
			{
				ULS.SendTraceTag(5808916u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SPUser.SystemUserKey is not an encoded claim which shouldn't happen on a claims auth WebApp. Value: '{0}'.", systemUserKey);
			}
			else if (SPClaimProviderManager.IsEncodedClaim(text))
			{
				flag = string.Equals(systemUserKey, text, StringComparison.OrdinalIgnoreCase);
				ULS.SendTraceTag(5808917u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SPUser.SystemUserKey and UserProfile.SID are both claims so compare them. SPUser.SystemUserKey: '{0}', UserProfile.SidString: '{1}'.", systemUserKey, text);
			}
			else if (profile.IsWindowsAccount)
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(systemUserKey);
				if (SPClaimTypes.Equals("http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid", sPClaim.ClaimType) && SPClaimTypes.Equals("http://www.w3.org/2001/XMLSchema#string", sPClaim.ValueType) && SPOriginalIssuers.IsIssuerType(SPOriginalIssuerType.Windows, sPClaim.OriginalIssuer))
				{
					ULS.SendTraceTag(5808918u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SPUser.SystemUserKey is a windows account and so is UserProfile so comparing their SID values. UserProfile.AccountName: '{0}', UserProfile.SidString: '{1}'.", profile.AccountName, text);
					flag = string.Equals(text, sPClaim.Value, StringComparison.OrdinalIgnoreCase);
				}
				else
				{
					ULS.SendTraceTag(5808919u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SPUser is not a windows account but UserProfile is a windows account so it's a mismatch. SPUser.SystemUserKey: '{0}', UserProfile.SidString: '{1}'.", systemUserKey, text);
				}
			}
			else
			{
				ULS.SendTraceTag(5808920u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SPUser.SystemUserKey was not a windows account but UserProfile is not a windows account but it's also not a claims account. UserProfile.AccountName: '{0}', UserProfile.SidString: '{1}'.", profile.AccountName, text);
			}
		}
		ULS.SendTraceTag(5808921u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Result of comparison. Result: '{0}'.", flag);
		return flag;
	}

	private void ReconnectToMySite(string fullUrl, string relativeUrl)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteInstantiationManager:ReconnectToMySite", 6146064u, 6146065u, 6566211u);
		using (SPSite sPSite = new SPSite(fullUrl))
		{
			using SPWeb sPWeb = sPSite.RootWeb;
			ULS.SendTraceTag(5574934u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Detected existing personal site, and assigned site matching his owner SID or full accountname to this user ({0}).", profile.AccountName);
			profile["PersonalSpace"].SetUnvalidatedValue(relativeUrl);
			profile.Commit();
			PersonalSiteCapabilities effectiveCapabilitiesFromSiteFeatures = Microsoft.Office.Server.UserProfiles.PersonalSiteDeploymentFeaturesUtility.GetEffectiveCapabilitiesFromSiteFeatures(sPSite);
			effectiveCapabilitiesFromSiteFeatures |= profile.PersonalSiteCapabilities;
			profile.UpdatePersonalSiteCapabilities(effectiveCapabilitiesFromSiteFeatures);
			profile.UpdateFeedIdentifier(sPWeb);
			try
			{
				sPWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"] = profile.m_Guid.ToString();
				sPWeb.AllowUnsafeUpdates = true;
				sPWeb.Properties.Update();
			}
			catch
			{
			}
			ULS.SendTraceTag(5251870u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "The user '{0}' tried to create a personal site, but a valid personal site url is already set in the user profile.", profile.AccountName);
			UpdateMySiteCreationMonitoringData("Personal Site already exists.", PersonalSiteInstantiationState.Created);
		}
		sPReliabilityMonitor.Success();
	}

	internal void UpdateMySiteCreationMonitoringData(string error, PersonalSiteInstantiationState? state, bool allowUnsafeUpdates = false)
	{
		UpdateMySiteCreationMonitoringData(profile, error, state, allowUnsafeUpdates);
	}

	internal static void UpdateMySiteCreationMonitoringData(UserProfile profile, string error, PersonalSiteInstantiationState? state, bool allowUnsafeUpdates = false)
	{
		ULS.SendTraceTag(6158098u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "UpdateMySiteCreationMonitoringData: My Site creation monitoring message. account: [{0}], message: [{1}], state: [{2}]", profile.AccountName, error, (!state.HasValue) ? "no state" : state.ToString());
		bool flag = false;
		if (CheckIfPersonalSiteCreationMonitoringPropertiesAvailable(profile))
		{
			DateTime utcNow = DateTime.UtcNow;
			int personalSiteNumberOfRetries = profile.PersonalSiteNumberOfRetries;
			if (personalSiteNumberOfRetries == 0)
			{
				profile.PersonalSiteFirstCreationTime = utcNow;
				profile.PersonalSiteFirstCreationError = error;
			}
			profile.PersonalSiteLastCreationTime = utcNow;
			profile.PersonalSiteNumberOfRetries = checked(personalSiteNumberOfRetries + 1);
			flag = true;
		}
		else
		{
			ULS.SendTraceTag(5251917u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "Could not write the Personal Site Creation Monitoring Data as the properties are not available in the DB");
		}
		if (state.HasValue)
		{
			profile.UpdatePersonalSiteInstantiationState(state.Value, allowUnsafeUpdates);
			flag = false;
		}
		if (flag)
		{
			profile.Commit(allowUnsafeUpdates);
		}
	}

	internal static void UpdatePersonalSiteState(UserProfile up, PersonalSiteInstantiationState state, bool allowUnsafeUpdates)
	{
		int num = 1;
		while (num <= 2)
		{
			try
			{
				up.UpdatePersonalSiteInstantiationState(state, allowUnsafeUpdates);
				ULS.SendTraceTag(7463316u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Post Enque] successfully updated personal site for {0} instantiation state to {1}. Current retry count: {2}.", up.AccountName, state, num);
				break;
			}
			catch (UserProfileException ex)
			{
				ULS.SendExceptionTag(7463317u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex, "[Post Enque] UserProfileException occurred while updating personal site for {0} instantiation state to {1}. Current retry count: {2}. Trying again.", up.AccountName, state, num);
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(7463318u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex2, "[Post Enque] Unexpected exception occurred while updating personal site for {0} instantiation state to {1}. Current retry count: {2}. Exiting now.", up.AccountName, state, num);
				break;
			}
			finally
			{
				num = checked(num + 1);
			}
		}
	}

	private static bool CheckIfPersonalSiteCreationMonitoringPropertiesAvailable(UserProfile profile)
	{
		ProfileSubtypeProperty propertyByName = profile.Properties.GetPropertyByName("SPS-PersonalSiteNumberOfRetries");
		if (propertyByName == null)
		{
			return false;
		}
		ProfileSubtypeProperty propertyByName2 = profile.Properties.GetPropertyByName("SPS-PersonalSiteFirstCreationTime");
		if (propertyByName2 == null)
		{
			return false;
		}
		ProfileSubtypeProperty propertyByName3 = profile.Properties.GetPropertyByName("SPS-PersonalSiteLastCreationTime");
		if (propertyByName3 == null)
		{
			return false;
		}
		ProfileSubtypeProperty propertyByName4 = profile.Properties.GetPropertyByName("SPS-PersonalSiteFirstCreationError");
		if (propertyByName4 == null)
		{
			return false;
		}
		return true;
	}

	internal void PostSelfServiceCreateSite(SPSite site, ref string strError, Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration)
	{
		PostSelfServiceCreateSite(profile, site, ref strError, personalSiteConfiguration);
	}

	internal static void PostSelfServiceCreateSite(UserProfile profile, SPSite site, ref string strError, Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration)
	{
		SPWeb rootWeb = site.RootWeb;
		try
		{
			string text = rootWeb.AllProperties["vti_associateownergroup"] as string;
			SPGroup sPGroup = null;
			if (!string.IsNullOrEmpty(text))
			{
				int id = int.Parse(text, CultureInfo.InvariantCulture);
				sPGroup = rootWeb.SiteGroups.GetByID(id);
			}
			SPRoleDefinition byType = rootWeb.RoleDefinitions.GetByType(SPRoleType.Administrator);
			string[] multiloginAccounts = profile.MultiloginAccounts;
			if (multiloginAccounts != null)
			{
				string[] array = multiloginAccounts;
				foreach (string text2 in array)
				{
					try
					{
						if (sPGroup == null)
						{
							SPRoleAssignment sPRoleAssignment = new SPRoleAssignment(text2, null, null, null);
							sPRoleAssignment.RoleDefinitionBindings.Add(byType);
							rootWeb.RoleAssignments.Add(sPRoleAssignment);
						}
						else
						{
							sPGroup.AddUser(text2, null, null, null);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(5251921u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Ignored one invalid user for the personal site owner ({0}): {1}.", text2, ex);
					}
				}
			}
		}
		catch (Exception ex2)
		{
			strError = strError + " Failed to add alternate multilogin users to the Administrators Role. " + ex2.ToString();
		}
		if (Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration.MySiteSecondaryAdminFlightOn())
		{
			AddSecondaryAdmin(profile.UserProfileManager, rootWeb, ref strError);
		}
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers))
		{
			AddTenantAdminAsAdmin(profile, site, onlyIfGuestUser: true, ref strError);
		}
		try
		{
			string text3 = rootWeb.AllProperties["vti_associatevisitorgroup"] as string;
			SPGroup sPGroup2 = null;
			if (!string.IsNullOrEmpty(text3))
			{
				int id2 = int.Parse(text3, CultureInfo.InvariantCulture);
				sPGroup2 = rootWeb.SiteGroups.GetByID(id2);
			}
			SPRoleDefinition byType2 = rootWeb.RoleDefinitions.GetByType(SPRoleType.Reader);
			bool flag = !rootWeb.Site.WebApplication.UseClaimsAuthentication;
			string[] array2 = personalSiteConfiguration.PersonalSiteReaders.Split(Microsoft.Office.Server.UserProfiles.DS.GetAccountDelimiters(), StringSplitOptions.RemoveEmptyEntries);
			string[] array3 = array2;
			foreach (string text4 in array3)
			{
				try
				{
					string text5 = text4;
					if (flag && SPClaimProviderManager.IsEncodedClaim(text5))
					{
						try
						{
							text5 = SPClaimProviderManager.Local.ConvertClaimToIdentifier(text5);
						}
						catch (ArgumentException)
						{
							ULS.SendTraceTag(5251922u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Ignored one non-Windows identity claim user '{0}' for the personal site reader.", text5);
							goto end_IL_01b1;
						}
					}
					if (sPGroup2 == null)
					{
						SPRoleAssignment sPRoleAssignment2 = new SPRoleAssignment(text5, null, null, null);
						sPRoleAssignment2.RoleDefinitionBindings.Add(byType2);
						rootWeb.RoleAssignments.Add(sPRoleAssignment2);
					}
					else
					{
						sPGroup2.AddUser(text5, null, null, null);
					}
					end_IL_01b1:;
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(5251923u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Ignored one invalid user for the personal site reader ({0}): {1}.", text4, ex4);
				}
			}
		}
		catch (Exception ex5)
		{
			strError = strError + " Failed to add default users to the Reader Role. " + ex5.ToString();
		}
		try
		{
			rootWeb.Properties["noindex"] = "enumerate";
			rootWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"] = profile.m_Guid.ToString();
			rootWeb.Properties.Update();
		}
		catch (Exception ex6)
		{
			strError = strError + " Failed to set properties on the web (noindex, user id). " + ex6.ToString();
		}
		try
		{
			if (site.Features[FeatureIds.MySiteSocialDeployment] != null)
			{
				profile.UpdateFeedIdentifier(rootWeb);
			}
		}
		catch (Exception ex7)
		{
			strError = strError + " Failed to Update FeedIdentifier" + ex7.ToString();
		}
		try
		{
			site.Features.Add(new Guid("F661430E-C155-438e-A7C6-C68648F1B119"), force: true);
		}
		catch (Exception ex8)
		{
			strError = strError + " Failed to activate the MySitePersonalSite feature. " + ex8.ToString();
		}
		try
		{
			rootWeb.Update();
		}
		catch (Exception ex9)
		{
			strError = strError + " Failed to commit changes to the SPWeb object. " + ex9.ToString();
		}
		if (site.CompatibilityLevel >= 15)
		{
			return;
		}
		try
		{
			SPList sPList = null;
			try
			{
				uint language = site.RootWeb.Language;
				string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo("PersonalSiteOnet_List_PersonalDocuments", new CultureInfo(checked((int)language)));
				sPList = rootWeb.Lists[stringWithCultureInfo];
				rootWeb.AllProperties["c_MySitePersonalDocumentsListId"] = sPList.ID.ToString();
				rootWeb.Update();
			}
			catch
			{
			}
			RemovePermissionsFromList(sPList);
		}
		catch (Exception ex10)
		{
			strError = strError + " Failed to remove non-admin roles from Personal Documents library. " + ex10.ToString();
		}
	}

	private static void AddSecondaryAdmin(UserProfileManager objManager, SPWeb spRootWeb, ref string strError)
	{
		try
		{
			GetSecondaryMySiteAdminSettings(objManager, out var secondaryAdminEnabled, out var secondaryAdmin);
			if (secondaryAdminEnabled && !string.IsNullOrEmpty(secondaryAdmin))
			{
				SPUser sPUser = spRootWeb.EnsureUser(secondaryAdmin);
				if (sPUser != null)
				{
					sPUser.IsSiteAdmin = true;
					sPUser.Update();
				}
			}
		}
		catch (Exception ex)
		{
			strError = strError + "Failed to add secondary admin. " + ex.ToString();
		}
	}

	private static void AddTenantAdminAsAdmin(UserProfile profile, SPSite site, bool onlyIfGuestUser, ref string strError)
	{
		try
		{
			SPUser sPUser = site.RootWeb.EnsureUser(profile.AccountName);
			if (!onlyIfGuestUser || sPUser.IsShareByEmailGuestUser)
			{
				string tenantAdminLoginName = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetTenantAdminLoginName(site);
				SPUser sPUser2 = site.RootWeb.EnsureUser(tenantAdminLoginName);
				if (sPUser2 == null)
				{
					throw new Exception("Failed to get SPUser object for TenantAdmin");
				}
				if (!sPUser2.IsSiteAdmin)
				{
					sPUser2.IsSiteAdmin = true;
					sPUser2.Update();
					ULS.SendTraceTag(8778385u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Added tenant admin as site admin to onedrive site: {0}", site.Url);
				}
				else
				{
					ULS.SendTraceTag(8778386u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Tenant admin is already site admin to onedrive site: {0}", site.Url);
				}
			}
		}
		catch (Exception ex)
		{
			string text = strError;
			strError = text + "Tenant admin not added as owner to Onedrive of ShareByEmailGuestUser User:" + profile.AccountName + ".IsShareByEmailGuestUser: [true] . Exception:" + ex.ToString();
		}
	}

	internal static void RemovePermissionsFromList(SPList list)
	{
		if (list != null)
		{
			list.BreakRoleInheritance(copyRoleAssignments: false);
			SPRoleAssignmentCollection roleAssignments = list.RoleAssignments;
			while (roleAssignments.Count > 0)
			{
				roleAssignments.Remove(0);
			}
			list.Update();
		}
	}

	internal static string CreateMySiteUrl(UserProfile profile, Microsoft.Office.Server.UserProfiles.MySiteNamingFormat format)
	{
		return CreateMySiteUrl(profile, format, 1);
	}

	private static string CreateMySiteUrl(UserProfile profile, Microsoft.Office.Server.UserProfiles.MySiteNamingFormat format, int mySiteNamingIndex)
	{
		string text = "";
		switch (format)
		{
		case Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username:
		case Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username:
			text = GetSiteSuffix(profile, format);
			break;
		case Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username_N:
		{
			text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(GetSiteSuffix(profile, format));
			if (mySiteNamingIndex <= 3)
			{
				text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text + mySiteNamingIndex.ToString(CultureInfo.InvariantCulture));
				break;
			}
			if (mySiteNamingIndex <= 4)
			{
				text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text + SPUtility.GetShortGuid(Guid.NewGuid()).ToUpperInvariant());
				ULS.SendTraceTag(5574935u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Username forced to be a random GUID for url {0}", new object[1] { text }));
				break;
			}
			string text2 = string.Format(CultureInfo.InvariantCulture, "Username conflict unable to be resolved for user {0} for url {1}", new object[2] { profile.AccountName, text });
			ULS.SendTraceTag(5574936u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, text2);
			PersonalSiteNamingConflictException ex = new PersonalSiteNamingConflictException(text2);
			ULSEvent.eventSpsCreateMySiteFailure.Send(profile.AccountName, text, text2);
			throw ex;
		}
		}
		return "/" + text;
	}

	private static string GetSiteSuffix(UserProfile profile, Microsoft.Office.Server.UserProfiles.MySiteNamingFormat format)
	{
		string text = profile.GenerateFileName(format == Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username);
		string text2 = string.Empty;
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(profile);
		if (personalSiteConfiguration.PersonalSiteInclusion != null && personalSiteConfiguration.PersonalSiteInclusion.Length > 0)
		{
			text2 = personalSiteConfiguration.PersonalSiteInclusion + "/";
		}
		return text2 + text + "/";
	}

	internal static bool IsExpectedMySiteUrl(UserProfile profile, string url)
	{
		url = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(url);
		string[] collection = new string[2]
		{
			Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(CreateMySiteUrl(profile, Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username)),
			Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(CreateMySiteUrl(profile, Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username))
		};
		string[] collection2 = new string[2]
		{
			Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(GetDesiredRelativeUrl(profile, SiteNameFormat.Username_CollisionError)),
			Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(GetDesiredRelativeUrl(profile, SiteNameFormat.Domain_Username))
		};
		List<string> list = (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) ? new List<string>(collection2) : new List<string>(collection));
		foreach (string item in list)
		{
			if (url.StartsWith(item, StringComparison.OrdinalIgnoreCase))
			{
				string text = url.Substring(item.Length).Trim();
				if (string.IsNullOrEmpty(text) || int.TryParse(text, out var _) || SPUtility.TryGetGuidFromShortGuid(text, out var _))
				{
					return true;
				}
			}
		}
		return false;
	}

	internal static long GetExecutionTime(SPMonitoredScope scope)
	{
		long result = 0L;
		try
		{
			SPExecutionTimeCounter monitor = scope.GetMonitor<SPExecutionTimeCounter>();
			if (monitor != null)
			{
				result = checked((long)monitor.ElapsedTime.TotalMilliseconds);
			}
		}
		catch
		{
		}
		return result;
	}

	internal static string GetEncodedUserClaim(string loginId, SPWeb web)
	{
		if (string.IsNullOrEmpty(loginId))
		{
			throw new ArgumentNullException("loginId");
		}
		CommonUtility.ConfirmNotNull(web, "web");
		string result = loginId;
		SPPrincipalInfo sPPrincipalInfo = SPUtility.ResolvePrincipal(web, loginId, SPPrincipalType.User, SPPrincipalSource.Windows | SPPrincipalSource.MembershipProvider, null, inputIsEmailOnly: false);
		if (sPPrincipalInfo != null)
		{
			result = sPPrincipalInfo.LoginName;
		}
		return result;
	}

	internal static void SetUserLicenseAndQuotaForUser(UserProfile userProfile, SPSite mySiteHost, bool perUserQuotaFlightEnabled, ref bool isUserLicensedForMySites, out string quotaTemplateName)
	{
		quotaTemplateName = null;
		IClaimsPrincipal claimsPrincipal = Thread.CurrentPrincipal as IClaimsPrincipal;
		bool flag = true;
		string currentUserName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
		if (claimsPrincipal != null)
		{
			flag = currentUserName.Equals(userProfile.AccountName, StringComparison.OrdinalIgnoreCase);
		}
		if ((claimsPrincipal == null || !flag) && perUserQuotaFlightEnabled && ServerApplication.IsSPO)
		{
			try
			{
				string encodedUserClaim = GetEncodedUserClaim(userProfile.AccountName, mySiteHost.RootWeb);
				SPUserToken userToken = mySiteHost.RootWeb.GetUserToken(encodedUserClaim);
				if (userToken != null)
				{
					try
					{
						using (SPIdentityContext.Create(userToken).Impersonate())
						{
							SetUserLicenseAndQuota(mySiteHost.WebApplication, userProfile.AccountName, perUserQuotaFlightEnabled, out isUserLicensedForMySites, out quotaTemplateName);
							ULS.SendTraceTag(7668826u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SetUserLicenseAndQuotaForUser:Successfully impersonated user to get license. My Site Host Url: [{0}], logged-in user: [{1}], user:[{2}]. QuotaTemplate:{3}", mySiteHost.Url, currentUserName, encodedUserClaim, quotaTemplateName);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6436514u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SetUserLicenseAndQuotaForUser:Unable to impersonate user to get license. My Site Host Url: [{0}], logged-in user: [{1}], user:[{2}]. Exception:{3}", mySiteHost.Url, currentUserName, encodedUserClaim, ex.ToString());
					}
				}
				else
				{
					ULS.SendTraceTag(6436515u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SetUserLicenseAndQuotaForUser:Cannot find SPUser for this user. Not able to set license & quota. My Site Host Url: [{0}], user:[{1}]", mySiteHost.Url, encodedUserClaim);
					quotaTemplateName = null;
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(8938338u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SetUserLicenseAndQuotaForUser: Error setting license & template based on user's license. My Site Host Url: [{0}], logged-in user: [{1}], user:[{2}]. Exception:{3}", mySiteHost.Url, currentUserName, userProfile.AccountName, ex2.ToString());
			}
		}
		if (quotaTemplateName == null)
		{
			SetUserLicenseAndQuota(mySiteHost.WebApplication, userProfile.AccountName, perUserQuotaFlightEnabled, out isUserLicensedForMySites, out quotaTemplateName);
		}
	}

	internal static void SetUserLicenseAndQuota(SPWebApplication webApp, string accountName, bool m_perUserQuotaFlightEnabled, out bool m_bIsUserLicensedForMySites, out string m_quotaTemplateName)
	{
		m_bIsUserLicensedForMySites = webApp.IsUserLicensedForEntity("CloudStorage");
		bool flag = false;
		if (!m_bIsUserLicensedForMySites && DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.ODBLicenseCheckInFD, null, Guid.Empty, out var isEnabled) && isEnabled)
		{
			using (new SPMonitoredScope("PersonalSiteInstantiationContext.Init:ODBLicenseCheckInFD"))
			{
				m_bIsUserLicensedForMySites = SPUser.IsLicensedForEntity(accountName, "CloudStorage", disableReadFromCache: false);
				flag = m_bIsUserLicensedForMySites;
			}
		}
		m_quotaTemplateName = StringResourceManager.GetStringUsingInstalledLanguage("SiteAdminPersonalSite_QuotaTemplateName_Text");
		if (ServerApplication.IsSPO)
		{
			bool flag2 = webApp.IsUserLicensedForEntity("OneDriveViral");
			bool flag3 = webApp.IsUserLicensedForEntity("OneDriveLite");
			if ((flag2 && !flag3) || (flag && SPUser.IsLicensedForEntity(accountName, "OneDriveViral", disableReadFromCache: false)))
			{
				m_quotaTemplateName = "Personal Site Viral";
			}
			else if ((flag3 && !flag2) || (flag && SPUser.IsLicensedForEntity(accountName, "OneDriveLite", disableReadFromCache: false)))
			{
				m_quotaTemplateName = "Personal Site Lite";
			}
		}
	}

	internal static void SQMLogResult(SQMResult sqmResult)
	{
		SQM.SetDpValue(SQMDP.DATAID_PERSONALSITEINSTANTIATION, checked((uint)sqmResult));
	}

	internal static Uri GetDesiredAbsoluteUri(UserProfile profile, Uri rootSiteUri)
	{
		return new Uri(rootSiteUri, GetDesiredRelativeUrl(profile));
	}

	internal static string GetDesiredRelativeUrl(UserProfile profile)
	{
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = profile.UserProfileManager.UserProfileApplicationProxy.GetPersonalSiteConfiguration(profile.PartitionID);
		SiteNameFormat personalSiteFormat = personalSiteConfiguration.PersonalSiteFormat;
		return GetDesiredRelativeUrl(profile, personalSiteFormat);
	}

	internal static SPUser EnsureUserAndFixQuota(string owner, SPSite rootSite)
	{
		SPUser sPUser = null;
		try
		{
			return rootSite.RootWeb.EnsureUser(owner);
		}
		catch (SPException ex)
		{
			long num = 1099511627776L;
			if (ex.ErrorCode == -2147023080 && rootSite.Quota.StorageMaximumLevel < num)
			{
				bool isEnabled = false;
				bool isEnabled2 = false;
				isEnabled = DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.AutoIncreaseMySiteHostQuota, null, Guid.Empty, out isEnabled) && isEnabled;
				isEnabled2 = DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.QuotaToUsage, null, Guid.Empty, out isEnabled2) && isEnabled2;
				if (isEnabled && isEnabled2)
				{
					ULS.SendTraceTag(7463319u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "EnsureUser for user: '{0}' failed because MySite host '{1}' quota limit has been reached. Updating quota to 1TB and retrying.", owner, rootSite.Url);
					rootSite.Quota.StorageMaximumLevel = num;
					rootSite.Quota.StorageWarningLevel = num;
					return rootSite.RootWeb.EnsureUser(owner);
				}
				throw;
			}
			throw;
		}
	}

	protected override void RunPreEnqueueingTasks()
	{
		InitPersonalSiteContextAndDoUPAChecks(provCtx.Profile);
		if (provCtx.RootSite.CompatibilityLevel < Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetCompatibilityRange(provCtx.RootSite).MinCompatibilityLevel)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "[Enque rejected] MySiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing site provisioning for: '{0}' since the Root Site's [{1}] version [{2}] is less than the subscription's.", new object[3]
			{
				provCtx.Owner,
				provCtx.RootSiteUri,
				provCtx.RootSite.CompatibilityLevel
			});
			ULS.SendTraceTag(7463320u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, text);
			throw new InvalidOperationException(text);
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(provCtx.RootSite.RootWeb, delegate
			{
				SPUser sPUser = EnsureUserAndFixQuota(provCtx.Owner, provCtx.RootSite);
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers) && sPUser != null)
				{
					provCtx.IsShareByEmailGuestUser = sPUser.IsShareByEmailGuestUser;
				}
			});
		});
	}

	protected override void RunPostEnqueueingTasks()
	{
		UpdatePersonalSiteState(provCtx.Profile, PersonalSiteInstantiationState.Enqueued, allowUnsafeUpdates: true);
	}

	protected override SiteReconnectResult RunPreProvisioningTasks(out SPSite existingSite)
	{
		existingSite = null;
		ULS.PerfmonEvent(PCID.InProgressCreations);
		ValidateCanCreatePersonalSite(provCtx.Profile, provCtx.RootSiteUri.ToString(), provCtx.Lcid);
		SiteReconnectResult siteReconnectResult = CheckProfileExistingUrl();
		if (siteReconnectResult == SiteReconnectResult.Success)
		{
			return siteReconnectResult;
		}
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			EnsureManagedPathExists();
			provCtx.Profile["PersonalSpace"].SetUnvalidatedValue("SPSSITEERROR");
			provCtx.Profile.Commit();
		});
		return siteReconnectResult;
	}

	protected override void RunPostProvisioningTasks(SPSite newSite, SPWeb newRootWeb, SPMonitoredScope scope, ref string strError)
	{
		CommonUtility.ConfirmNotNull(newSite, "newSite");
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.SetOwnerAsSiteCollectionAdmin(provCtx.Owner, ref strError, newRootWeb);
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.SetLocaleToRootSiteLocale(provCtx.RootSite.RootWeb.Locale, ref strError, newRootWeb);
		if (!newSite.ShareByEmailEnabled)
		{
			newSite.ShareByEmailEnabled = true;
		}
		newSite.ShareByLinkEnabled = true;
		try
		{
			if (!string.IsNullOrEmpty(provCtx.RootSite.PortalUrl) && !string.IsNullOrEmpty(provCtx.RootSite.PortalName))
			{
				newSite.PortalUrl = provCtx.RootSite.PortalUrl;
				newSite.PortalName = provCtx.RootSite.PortalName;
			}
		}
		catch (Exception ex)
		{
			strError = strError + " Failed to set PortalUrl or PortalName. " + ex.ToString();
		}
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(provCtx.Profile);
		PostSelfServiceCreateSite(provCtx.Profile, newSite, ref strError, personalSiteConfiguration);
		ConnectProfileToMySite(new Uri(newSite.Url));
		if (string.IsNullOrEmpty(strError))
		{
			UpdateMySiteCreationMonitoringData(provCtx.Profile, string.Empty, PersonalSiteInstantiationState.Created);
			ULS.SendTraceTag(7463321u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Monitorable, "[Completed] Successfully completed CreatePersonalSite for user: ({0}) on content db (Name={1}, ID={2}) on retry attempt: {3}. IsShareByEmailGuestUser: [{4}]", provCtx.Owner, newSite.ContentDatabase.Name, newSite.ContentDatabase.Id, provCtx.RetryCount, provCtx.IsShareByEmailGuestUser);
		}
		else
		{
			UpdateMySiteCreationMonitoringData(provCtx.Profile, strError, PersonalSiteInstantiationState.ErrorPartialCreate);
		}
		ULS.PerfmonSet(PCID.MySiteProcessWorkItemCore, Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetExecutionTime(scope));
		ULS.PerfmonIncrement(PCID.MySiteProcessWorkItemSuccess, 1L);
		SQMLogResult(provCtx.SQMResult);
	}

	protected override void HandleProvisioningException(Exception e)
	{
		if (e == null)
		{
			ULS.SendTraceTag(7463322u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationManager:HandleProvisioningException received a null exception for '{0}' on retry count '{1}'", provCtx.Owner, provCtx.RetryCount);
			throw new ArgumentNullException("e");
		}
		UserProfileValueCollection userProfileValueCollection = provCtx.Profile["PersonalSpace"];
		if (userProfileValueCollection.Count == 0)
		{
			userProfileValueCollection.SetUnvalidatedValue("SPSSITEERROR");
			provCtx.Profile.Commit();
		}
		SQMLogResult(SQMResult.Failure);
		ULS.PerfmonIncrement(PCID.MySiteProcessWorkItemFailure, 1L);
		ULS.SendTraceTag(7463323u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationManager:HandleProvisioningException for My Site Instantiation for: '{0}' failed on retry attempt: {1}. , IsShareByEmailGuestUser: [{2}]. Error Message: {3}", provCtx.Owner, provCtx.RetryCount, provCtx.IsShareByEmailGuestUser, e.ToString());
		ULSEvent.eventMySiteProvisioningAllFailures.Send(provCtx.Owner, ULS.CorrelationGetVisibleID().ToString(), provCtx.RetryCount.ToString(CultureInfo.InvariantCulture), string.Empty, e.ToString());
		if (e is Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException ex)
		{
			switch (ex.ExceptionType)
			{
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.RootSiteEmpty:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "No root site url - UnauthorizedAccessException", PersonalSiteInstantiationState.PermissionsEmptyHostUrl);
				throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_UserProfile_cs18"));
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.LanguageNotInstalled:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "Lcid is not an installed language - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.ErrorLanguageNotInstalled);
				throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("Exception_UserProfile_cs23"), PersonalSiteCreateConfigurationException.ErrorType.LanguageNotInstalled);
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SelfServiceSiteCreate:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "MySite self-service site creation exception", PersonalSiteInstantiationState.ErrorSelfServiceSiteCreateCallFailed);
				throw new PersonalSiteCreateException(StringResourceManager.GetString("Exception_UserProfile_cs25"), ex);
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SelfServiceSiteCreationNotEnabled:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "Self service site creation is not enabled - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.PermissionsSelfServiceSiteCreationDisabled);
				throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("UserProfile_CreateMySite_SscRequired"), PersonalSiteCreateConfigurationException.ErrorType.SelfServiceSiteCreationNotEnabled);
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.ElevatedRootSiteNotFound:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "Root site not present - PersonalSiteCreateException", PersonalSiteInstantiationState.ErrorRootSiteNotPresent);
				throw new PersonalSiteCreateException(StringResourceManager.GetString("Exception_UserProfile_cs25"));
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SiteNamingConflict:
				throw new PersonalSiteNamingConflictException(ex.Message);
			case Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.Unknown:
				UpdateMySiteCreationMonitoringData(provCtx.Profile, "MySite creation exception", PersonalSiteInstantiationState.ErrorGeneralFailure);
				break;
			}
		}
	}

	protected override bool CanSiteReconnect(SPSite site)
	{
		CommonUtility.ConfirmNotNull(site, "site");
		SPUser sPUser = null;
		try
		{
			sPUser = site.Owner;
		}
		catch
		{
		}
		string profileSid = GetProfileSid(provCtx.Profile);
		if (base.CanSiteReconnect(site) && sPUser != null)
		{
			return Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.CompareSids(provCtx.Profile.AccountName, profileSid, provCtx.Profile.IsWindowsAccount, sPUser, site);
		}
		return false;
	}

	protected override Uri GetNextAbsoluteUri(int attemptIndex)
	{
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = provCtx.Profile.UserProfileManager.UserProfileApplicationProxy.GetPersonalSiteConfiguration(provCtx.Profile.PartitionID);
		SiteNameFormat personalSiteFormat = personalSiteConfiguration.PersonalSiteFormat;
		if (personalSiteFormat == SiteNameFormat.Username_CollisionDomain && attemptIndex >= 1)
		{
			provCtx.DesiredAbsoluteUri = GetDesiredAbsoluteUri(provCtx.Profile, provCtx.RootSite, SiteNameFormat.Domain_Username);
			return base.GetNextAbsoluteUri(checked(attemptIndex - 1));
		}
		return base.GetNextAbsoluteUri(attemptIndex);
	}

	protected override void ReconnectToSite(SPSite existingSite)
	{
		CommonUtility.ConfirmNotNull(existingSite, "existingSite");
		using SPWeb sPWeb = existingSite.RootWeb;
		ULS.SendTraceTag(7223180u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "Detected existing personal site, and assigned site matching his owner SID or full accountname to this user ({0}).", provCtx.Owner);
		ConnectProfileToMySite(new Uri(existingSite.Url));
		PersonalSiteCapabilities effectiveCapabilitiesFromSiteFeatures = Microsoft.Office.Server.UserProfiles.PersonalSiteDeploymentFeaturesUtility.GetEffectiveCapabilitiesFromSiteFeatures(existingSite);
		effectiveCapabilitiesFromSiteFeatures |= provCtx.Profile.PersonalSiteCapabilities;
		provCtx.Profile.UpdatePersonalSiteCapabilities(effectiveCapabilitiesFromSiteFeatures);
		provCtx.Profile.UpdateFeedIdentifier(sPWeb);
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers))
		{
			string strError = "";
			AddTenantAdminAsAdmin(provCtx.Profile, existingSite, onlyIfGuestUser: true, ref strError);
		}
		try
		{
			sPWeb.Properties["urn:schemas-microsoft-com:sharepoint:portal:profile:UserProfile_GUID"] = provCtx.Profile.m_Guid.ToString();
			sPWeb.AllowUnsafeUpdates = true;
			sPWeb.Properties.Update();
		}
		catch
		{
		}
		ULS.SendTraceTag(7223181u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "The user '{0}' tried to create a personal site, but a valid personal site url is already set in the user profile.", provCtx.Owner);
		UpdateMySiteCreationMonitoringData(provCtx.Profile, "Personal Site already exists.", PersonalSiteInstantiationState.Created);
	}

	protected override Guid InitCorrelationId()
	{
		return provCtx.Profile.ID;
	}

	protected override string InitDenyPermissionsMaskGroupId()
	{
		return "SSSCNoACP";
	}

	protected override string InitDescription()
	{
		return string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("MyPersonalSpace_Description_Text"), new object[1] { string.IsNullOrEmpty(provCtx.OwnerName) ? InitOwnerName() : provCtx.OwnerName });
	}

	protected override Uri InitDesiredAbsoluteUri()
	{
		return GetDesiredAbsoluteUri(provCtx.Profile, provCtx.RootSiteUri);
	}

	protected override string InitOwner()
	{
		return (string)provCtx.Profile["AccountName"].Value;
	}

	protected override string InitOwnerName()
	{
		return (string)provCtx.Profile["PreferredName"].Value;
	}

	protected override string InitOwnerEmail()
	{
		return (string)provCtx.Profile["WorkEmail"].Value;
	}

	protected override bool InitShareByEmailEnabled()
	{
		return true;
	}

	protected override bool InitIsShareByEmailGuestUser()
	{
		return provCtx.IsShareByEmailGuestUser;
	}

	protected override string InitQuotaTemplate()
	{
		bool isUserLicensedForMySites = false;
		DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.AuthZenAddClaimsToEnsureUserCodePath, null, Guid.Empty, out var isEnabled);
		SetUserLicenseAndQuotaForUser(provCtx.Profile, provCtx.RootSite, isEnabled, ref isUserLicensedForMySites, out var quotaTemplateName);
		return quotaTemplateName;
	}

	protected override Uri InitRootSiteUri()
	{
		return new Uri(provCtx.Profile.UserProfileManager.MySiteHostUrl);
	}

	protected override string InitSecondaryOwner()
	{
		if (provCtx.Profile.UserProfileManager.strCurrentAccountName != provCtx.Owner && !string.Equals(Process.GetCurrentProcess().ProcessName, "owstimer", StringComparison.OrdinalIgnoreCase) && !provCtx.Profile.UserProfileManager.IsAppProfileAdmin)
		{
			return provCtx.Profile.UserProfileManager.strCurrentAccountName;
		}
		return base.InitSecondaryOwner();
	}

	protected override string InitTitle()
	{
		return (string)provCtx.Profile["PreferredName"].Value;
	}

	protected override string InitWebTemplate()
	{
		string empty = string.Empty;
		try
		{
			if (provCtx.CompatibilityLevel == 0)
			{
				provCtx.CompatibilityLevel = InitCompatibilityLevel();
			}
			empty = GetWebTemplate(ref provCtx.SQMResult);
			ULS.SendTraceTag(7223182u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.Medium, "Using web template {0} for personal site creation", empty);
			return empty;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7223183u, ULSCat.msoulscat_userprofilemanager_cs, ULSTraceLevel.High, "Exception retrieving web template configuration for personal site creation. {0}", ex);
			throw;
		}
	}

	protected override void GetCreateSiteMonitorTags(out uint startTag, out uint successTag, out uint unexpectedFailureTag, out uint expectedFailureTag)
	{
		startTag = TaggingUtilities.ReserveTag(7899330u);
		successTag = TaggingUtilities.ReserveTag(7899331u);
		unexpectedFailureTag = TaggingUtilities.ReserveTag(7899332u);
		expectedFailureTag = TaggingUtilities.ReserveTag(7899333u);
	}

	private static string GetDesiredRelativeUrl(UserProfile profile, SiteNameFormat formatSetting)
	{
		Microsoft.Office.Server.UserProfiles.MySiteNamingFormat format;
		switch (formatSetting)
		{
		case SiteNameFormat.Username_CollisionError:
		case SiteNameFormat.Username_CollisionDomain:
			format = Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Username;
			break;
		default:
			format = Microsoft.Office.Server.UserProfiles.MySiteNamingFormat.Domain_Username;
			break;
		}
		return Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.EnsureTrailingAndLeadingSlash(GetSiteSuffix(profile, format));
	}

	private static Uri GetDesiredAbsoluteUri(UserProfile profile, SPSite rootSite, SiteNameFormat formatSetting)
	{
		HttpUrlBuilder httpUrlBuilder = new HttpUrlBuilder(GetDesiredRelativeUrl(profile, formatSetting));
		httpUrlBuilder.TryChangeRelativityTo(HttpUrlRelativity.Absolute, rootSite);
		return httpUrlBuilder.GetAsUri();
	}

	private void ConnectProfileToMySite(Uri absoluteUri)
	{
		string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(absoluteUri);
		provCtx.Profile["PersonalSpace"].SetUnvalidatedValue(serverRelativeUrl);
		provCtx.Profile.Commit();
	}

	private static string GetProfileSid(UserProfile profile)
	{
		byte[] bSID = profile.SID();
		return Microsoft.Office.Server.UserProfiles.Helpers.ConvertSidToString(bSID, profile.IsWindowsAccount);
	}

	private SiteReconnectResult CheckProfileExistingUrl()
	{
		string text = provCtx.Profile.MakePersonalSiteUrl(SPUrlZone.Default);
		if (!string.IsNullOrEmpty(text) && provCtx.RootSite != null)
		{
			Uri uri = new Uri(text);
			string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(uri);
			if (TestIfSiteCanReconnect(uri, serverRelativeUrl) == SiteReconnectResult.Success)
			{
				using (SPSite existingSite = new SPSite(uri.OriginalString))
				{
					ReconnectToSite(existingSite);
				}
				return SiteReconnectResult.Success;
			}
		}
		return SiteReconnectResult.NoSiteFound;
	}

	private void EnsureManagedPathExists()
	{
		Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration personalSiteConfiguration = InitPersonalSiteConfiguration(provCtx.Profile);
		SPPrefixCollection sPPrefixCollection = null;
		sPPrefixCollection = ((!provCtx.RootSite.HostHeaderIsSiteName) ? provCtx.RootSite.WebApplication.Prefixes : SPWebService.ContentService.HostHeaderPrefixes);
		if (!sPPrefixCollection.Contains(personalSiteConfiguration.PersonalSiteInclusion))
		{
			UpdateMySiteCreationMonitoringData(provCtx.Profile, "Managed path doesnt exist - PersonalSiteCreateConfigurationException", PersonalSiteInstantiationState.ErrorManagedPathDoesNotExist);
			throw new PersonalSiteCreateConfigurationException(StringResourceManager.GetString("Exception_UserProfile_cs24"), PersonalSiteCreateConfigurationException.ErrorType.ManagedPathNotExist);
		}
	}

	private static bool IsMUIEnabledInMySiteHost(SPSite mySiteHost)
	{
		if (mySiteHost != null && mySiteHost.RootWeb != null && mySiteHost.RootWeb.Features != null && mySiteHost.RootWeb.Features[MUIWebFeatureId] != null)
		{
			return mySiteHost.RootWeb.IsMultilingual;
		}
		return false;
	}

	private string GetWebTemplate(ref SQMResult m_SQMResult)
	{
		return GetWebTemplate(provCtx.CompatibilityLevel, IsMUIEnabledInMySiteHost(provCtx.RootSite), ref m_SQMResult);
	}

	private static string GetWebTemplate(int compatibilityLevel, bool isMUIEnabledInMySiteHost, ref SQMResult o_SQMResult)
	{
		if (compatibilityLevel >= 15)
		{
			bool flag = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DocumentWebParserDisabled);
			MySiteFlights mySiteFlights = MySiteFlights.None;
			if (isMUIEnabledInMySiteHost)
			{
				mySiteFlights |= MySiteFlights.MUIEnabled;
			}
			if (flag)
			{
				mySiteFlights |= MySiteFlights.DocumentWebParserDisabled;
			}
			string text = null;
			if (WebTemplateMapForFlights.ContainsKey((int)mySiteFlights))
			{
				Tuple<int, SQMResult> tuple = WebTemplateMapForFlights[(int)mySiteFlights];
				text = "SPSPERS#" + tuple.Item1;
				o_SQMResult = tuple.Item2;
			}
			else
			{
				o_SQMResult = SQMResult.FullPersonalSite;
				text = "SPSPERS#2";
			}
			return text;
		}
		o_SQMResult = SQMResult.FullPersonalSite;
		return "SPSPERS#0";
	}

	private static Microsoft.Office.Server.UserProfiles.PersonalSiteConfiguration InitPersonalSiteConfiguration(UserProfile profile)
	{
		return profile.UserProfileManager.UserProfileApplicationProxy.GetPersonalSiteConfiguration(profile.PartitionID);
	}

	private static void GetSecondaryMySiteAdminSettings(UserProfileManager objManager, out bool secondaryAdminEnabled, out string secondaryAdmin)
	{
		secondaryAdminEnabled = objManager.UserProfileApplicationProxy.GetSecondaryMySiteAdminEnabled(objManager.PartitionID);
		secondaryAdmin = objManager.UserProfileApplicationProxy.GetSecondaryMySiteAdmin(objManager.PartitionID);
	}
}
