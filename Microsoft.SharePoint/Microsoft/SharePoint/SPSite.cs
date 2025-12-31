using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.Configuration;
using AbsBlobStore;
using Microsoft.IdentityModel.Claims;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Administration.SiteHealth;
using Microsoft.SharePoint.AppManagement;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Email;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.UserCode;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Utilities.Sql;
using Microsoft.SharePoint.Win32;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of sites in a Web application, including a top-level Web site and all its subsites. Each SPSite object, or site collection, is represented within an <see cref="T:Microsoft.SharePoint.SPSiteCollection" /> object that consists of the collection of all site collections in the Web application.</summary>
[ClientCallableType(Name = "Site", ServerTypeId = "{E1BB82E8-0D1E-4e52-B90C-684802AB4EF6}", FactoryType = typeof(SPObjectFactory), ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/site")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(ISPWorkItemHost))]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.InternalInterface, ExcludeInterface = typeof(IUpgradable))]
[SubsetCallableType]
[Upgradable]
public class SPSite : IDisposable, ISPWorkItemHost, IUpgradable
{
	private class SPWebCollectionProvider : SPWebCollection.ISPWebCollectionProvider
	{
		private SPSite m_Site;

		public Guid SiteId => m_Site.ID;

		public uint DefaultLanguage => m_Site.RootWeb.Language;

		public string DefaultWebTemplate => m_Site.RootWeb.WebTemplate;

		public string ParentServerRelativeUrl => m_Site.ServerRelativeUrl;

		internal SPWebCollectionProvider(SPSite site)
		{
			m_Site = site;
		}

		public void GetWebsData(out string[] strNames, out string[] strServiceRelUrls, out Guid[] guidWebIds, out int[] nLanguages, out string[] strTitles, out string[] strDescriptions, out string[] strCreationTimes, out string[] strModifiedTimes, out bool[] bUserIsWebAdmins, out int[] nWebTemplates, out short[] nProvisionConfigs, out short[] nMeetingCounts, out int[] nUIVersions, out int[] nFlags, out string[] strMasterUrls, out string[] strCustomMasterUrls, out Guid[] guidAppInstanceIds)
		{
			m_Site.Request.GetAllWebsOfSite(m_Site.Url, out var pvarWebs, out var pvarWebIds, out var pvarParentWebs, out var pvarLangs, out var pvarTitles, out var pvarUIVersions, out var pvarFlags, out var pvarWebTemplates, out var pvarConfigurations, out var pvarMasterUrls, out var pvarCustomMasterUrls, out var pvarAppInstanceIds);
			string[] array = (string[])pvarWebs;
			string[] array2 = (string[])pvarParentWebs;
			strNames = new string[array.Length];
			strServiceRelUrls = new string[array.Length];
			guidWebIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarWebIds);
			nLanguages = (int[])pvarLangs;
			strTitles = (string[])pvarTitles;
			nUIVersions = Array.ConvertAll((short[])pvarUIVersions, Convert.ToInt32);
			nFlags = (int[])pvarFlags;
			strMasterUrls = (string[])pvarMasterUrls;
			strCustomMasterUrls = (string[])pvarCustomMasterUrls;
			strDescriptions = null;
			strCreationTimes = null;
			strModifiedTimes = null;
			bUserIsWebAdmins = null;
			nWebTemplates = (int[])pvarWebTemplates;
			nProvisionConfigs = (short[])pvarConfigurations;
			nMeetingCounts = null;
			for (int i = 0; i < array.Length; i++)
			{
				strServiceRelUrls[i] = Microsoft.SharePoint.Utilities.SPUtility.ConvertToServiceRelUrl(array[i], m_Site.ServerRelativeUrl);
				strNames[i] = Microsoft.SharePoint.Utilities.SPUtility.ConvertToServiceRelUrl(array[i], array2[i]);
			}
			guidAppInstanceIds = Microsoft.SharePoint.Utilities.SPUtility.ConvertByteArrayToGuidArray(pvarAppInstanceIds);
		}

		public string GetSubWebTemplateName(int templateID, uint language)
		{
			string result = null;
			if (!string.IsNullOrWhiteSpace(m_Site.Url))
			{
				result = m_Site.Request.WebTemplateNameFromWebTemplateID(m_Site.Url, templateID, language);
			}
			return result;
		}

		public SPWeb OpenWeb(string name)
		{
			return m_Site.OpenWeb(name);
		}

		public SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere)
		{
			return m_Site.CreateWeb(strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, bCreateUniqueSubweb, bConvertIfThere, Guid.Empty, Guid.Empty, createSystemCatalogs: true, Guid.Empty, null);
		}

		public SPWeb CreateWeb(string strWebUrl)
		{
			return m_Site.CreateWeb(strWebUrl);
		}

		public SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere, Guid appInstanceId)
		{
			return m_Site.CreateWeb(strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, bCreateUniqueSubweb, bConvertIfThere, Guid.Empty, Guid.Empty, createSystemCatalogs: true, appInstanceId, null);
		}
	}

	internal enum BackupPropertyFlags : byte
	{
		ADMode = 1,
		WriteLock = 2,
		ReadOnlyMode = 4,
		KeepABSId = 8
	}

	[ClientCallableType]
	public enum SandboxedCodeActivationCapabilities
	{
		Check = 1,
		Disabled,
		Enabled
	}

	[Flags]
	internal enum BitField : uint
	{
		writeLock = 1u,
		readLock = 2u,
		otherLock = 4u,
		diskLock = 8u,
		bandwidthLock = 0x10u,
		nonpaymentLock = 0x20u,
		violationLock = 0x40u,
		diskLockMsgSent = 0x80u,
		bandwidthLockMsgSent = 0x100u,
		userLockMsgSent = 0x200u,
		diskWarningSent = 0x400u,
		bandwidthWarningSent = 0x800u,
		recycleBinDisabled = 0x1000u,
		syndicationDisabled = 0x2000u,
		emailDisabled = 0x4000u,
		mayHaveSiteAlerts = 0x8000u,
		trimAuditLog = 0x10000u,
		readOnlyLock = 0x20000u,
		prescanned = 0x40000u,
		userAccountRestriction = 0x80000u,
		userSolutionActivated = 0x100000u,
		resourceWarnSent = 0x200000u,
		resourceMaxSent = 0x400000u,
		resourceMaxLock = 0x800000u,
		hasSiteScopedUserCustomActions = 0x1000000u,
		uiVersionConfigurationEnabled = 0x2000000u,
		shareByLinkEnabled = 0x4000000u,
		tenantAdministrationSite = 0x8000000u,
		userDefinedWorkflowsDisabled = 0x10000000u,
		httpsHostHeaderSiteUrlScheme = 0x20000000u,
		clientObjectModelBypassUseRemoteAPIsPermission = 0x40000000u,
		shareByEmailEnabled = 0x80000000u,
		Invalid = uint.MaxValue
	}

	[Flags]
	private enum LifeCycleFlagField
	{
		InheritAllowUpgradeSetting = 1,
		AllowUpgrade = 2,
		Upgrading = 4,
		NotInheritAllowEvalSite = 8,
		AllowEvalSite = 0x10,
		MaintenanceMode = 0x20,
		Archived = 0x40,
		DatabaseReadOnly = 0x80,
		HideSystemStatusBar = 0x100,
		SiteReadOnlyLock = 0x200,
		NeedsB2BUpgrade = 0x400,
		QueuedForFeatureUpgrade = 0x800,
		UpgradeScheduled = 0x1000,
		QueyedForUpgradeBuildVersion = -65536,
		Invalid = -1
	}

	[Flags]
	internal enum SiteFlags2Field : long
	{
		MemberScopeRuleApplied = 1L,
		Invalid = -1L
	}

	/// <summary>Provides fields used to access information regarding site collection usage.</summary>
	public struct UsageInfo
	{
		/// <summary>Contains the total amount of storage in bytes that is consumed by the site collection.</summary>
		public long Storage;

		/// <summary>Contains the cumulative bandwidth used by the site collection on the previous day or on the last day that log files were processed, which is tracked by usage analysis code.</summary>
		public long Bandwidth;

		/// <summary>Contains the cumulative number of visits to the site collection, which is tracked by the usage analysis code.</summary>
		public long Visits;

		/// <summary>Contains the cumulative number of hits on the site collection, which is tracked by the usage analysis code.</summary>
		public long Hits;

		/// <summary>Contains the amount of storage, identified in bytes, used by Web discussion data in the site collection.</summary>
		public long DiscussionStorage;
	}

	/// <summary>Specifies the kind of storage management data to display.</summary>
	public enum StorageManagementInformationType : uint
	{
		/// <summary>A list in a site.</summary>
		List = 1u,
		/// <summary>A document library in a site.</summary>
		DocumentLibrary,
		/// <summary>A document in a site.</summary>
		Document
	}

	/// <summary>Specifies whether items on a page are sorted by size (increasing or decreasing) or by date (increasing or decreasing).</summary>
	public enum StorageManagementSortedOn : uint
	{
		/// <summary>Sort items according to their size.</summary>
		Size,
		/// <summary>Sort items according to the date they were modified. </summary>
		Date
	}

	/// <summary>Specifies the direction in which items are sorted on a page.</summary>
	public enum StorageManagementSortOrder : uint
	{
		/// <summary>Increasing order.</summary>
		Increasing = 16u,
		/// <summary>Decreasing order.</summary>
		Decreasing
	}

	private enum StorageManagementListColumns
	{
		Size,
		ListGuid,
		WebGuid,
		ModifiedDate,
		TemplateId,
		Directory,
		LeafName,
		IconUrl,
		Title,
		ItemCount,
		WebTemplate,
		Language,
		WebUrl
	}

	private enum StorageManagementDocColumns
	{
		TotalSize,
		ModifiedDate,
		DocumentGuid,
		Directory,
		LeafName,
		Size,
		SetupPath,
		SizeOfWebParts,
		SizeOfVersions,
		RowId,
		WebGuid,
		ListGuid,
		WebUrl,
		WebLocale,
		SizeOfType1WebParts
	}

	private enum ListType
	{
		List = 1,
		DocumentLibrary
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal enum StorageMetricsOrderByColumn
	{
		Min = 0,
		TotalSize = 0,
		LastModified = 1,
		Max = 2
	}

	private class SiteRenameInfo
	{
		public Guid SiteId { get; set; }

		public Uri CurrentUri { get; set; }

		public Uri NewUri { get; set; }
	}

	private class SiteUrlInfo
	{
		public string PathAndQuery { get; set; }

		public string AppSiteDomainId { get; set; }
	}

	public class WebVisualReport
	{
		public string SitePath { get; private set; }

		public string WebPath { get; private set; }

		public int UIVersion { get; private set; }

		public bool UIVersionConfigurationEnabled { get; private set; }

		public string MasterUrl { get; private set; }

		public string CustomMasterUrl { get; private set; }

		internal WebVisualReport(string sitePath, string webPath, int uiVersion, bool uiVersionConfigurationEnabled, string masterUrl, string customMasterUrl)
		{
			SitePath = sitePath;
			WebPath = webPath;
			UIVersion = uiVersion;
			UIVersionConfigurationEnabled = uiVersionConfigurationEnabled;
			MasterUrl = masterUrl;
			CustomMasterUrl = customMasterUrl;
		}
	}

	[ClientCallableType(Name = "MigrationJobState")]
	[SubsetCallableType]
	public enum SPMigrationJobState
	{
		None = 0,
		Queued = 2,
		Processing = 4
	}

	/// <summary>Represents the maximum number of characters that can be used in site names for the site collection.</summary>
	public const int MaxWebNameLength = 256;

	/// <summary>Represents the maximum number of characters that can be used in the absolute URL for a site collection.</summary>
	public const int MaxFullUrlLength = 256;

	private const int DEFAULT_MAXACLS = 10000;

	internal const string DATAVIEWWEBPARTID = "a6524906-3fd2-ee4e-23ee-252d3c6e0dc9";

	internal const string LISTVIEWWEBPARTID = "05d0fd94-372a-5ee7-b480-ccb8f9cd2c23";

	internal const string LISTVIEWWEBPARTID14 = "baf5274e-a800-8dc3-96d0-0003d9405663";

	internal const int SystemUserId = 1073741823;

	internal const int SharePointAppUserId = 1073741822;

	private const string s_AuditLogTrimmingCallout = "_AuditLogTrimmingCallout";

	private const string s_AuditLogTrimmingRetention = "_AuditLogTrimmingRetention";

	private bool validateCaches = SPSiteCache.Validate();

	private string m_strServerRelativeUrl;

	private SPUrlZone m_Zone;

	private Guid m_gSiteId;

	private int m_OwnerID;

	internal long m_DiskQuota = -1L;

	internal long m_DiskUsed = -1L;

	internal long m_DiskWarning = -1L;

	internal bool m_bQuotaPropertiesInited;

	private int m_nSecondaryContactID;

	internal bool m_LookupRequiredContext;

	internal SPWebApplication m_WebApplication;

	internal SPContentDatabase m_ContentDatabase;

	internal long m_subSettingsCacheFlags;

	internal int m_rootWebTemplateId = -1;

	private bool m_bPortalSettingsInited;

	private string m_strPortalUrl;

	private string m_strPortalName;

	private DateTime m_dtLastContentChange = DateTime.MinValue;

	private DateTime m_dtLastSecurityChange = DateTime.MinValue;

	private bool m_HostHeaderIsSiteName;

	private string m_AppHostHeaderRedirectDomain;

	private bool m_bResourceUsageInited;

	private double m_dblCurrentResourceUsage;

	private double m_dblAverageResourceUsage;

	private double m_dblMaximumAllowedResourceUsage;

	private bool m_bIsContextSite;

	private Uri m_OriginalUri;

	private Uri m_PrimaryUri;

	private SPFeatureCollection m_Features;

	private SPUserCustomActionCollection m_UserCustomActions;

	private SPSiteFeatureDefinitionProvider m_SiteFeatureDefinitionProvider;

	private SPUserSolutionCollection m_SiteSolutions;

	private bool? m_userSolutionActivated = null;

	private SPAppRuntimeMetadataCollection m_appRuntimeMetadataCollection;

	private Version m_SchemaVersion;

	private Dictionary<Guid, Version> m_UpgradeVersionsCache;

	private LifeCycleFlagField m_lifeCycleFlags = LifeCycleFlagField.Invalid;

	private int m_iLifeCycleFlags = -1;

	private bool m_bAsAnonymous;

	private bool m_bImpersonating;

	private bool m_bUpdatedToSystemToken;

	private bool m_bInited;

	private bool m_bDWInited;

	private DateTime m_dtDWCertification;

	private short m_nDWNotificationCount;

	private bool m_bLifeCyclePropertiesInited;

	private bool m_bDenyMaskInited;

	private SPBasePermissions m_maskDenyPermissions;

	private bool m_maskDenyPermissionsGroupIdInited;

	private string m_maskDenyPermissionsGroupId;

	private Guid? m_aadPassThroughPolicyId;

	private SPRequest m_Request;

	private Guid m_ApplicationId;

	private SqlSession m_sqlSession;

	private Guid m_ContentDatabaseId;

	private SPConfigurationDatabase m_ConfigurationDatabase;

	private SPSiteSubscription m_Subscription;

	private byte[] m_UserToken;

	private string m_UserName;

	private SPAppPrincipalToken m_appPrincipalToken;

	internal bool m_bAdministratorOperationMode;

	internal static SPVolatileCache<Guid, SPVolatileCache<string, SPSiteLookupInfo>> s_LookupCache = new SPVolatileCache<Guid, SPVolatileCache<string, SPSiteLookupInfo>>("Site Lookup Cache");

	private Hashtable m_dictWebTemplates;

	private SPWeakObjectHandleList<SPWeb> m_openedWebs;

	private bool? m_bIsUserCodeEnabled;

	private readonly IList<string> allowedInternalPages = new List<string> { "videoembedhost.aspx" }.AsReadOnly();

	private SPScriptSafeDomainsCollection m_scriptSafeDomains;

	private SPScriptSafePagesCollection m_scriptSafePages;

	private ScriptSafeExternalEmbedding m_scriptSafeExternalEmbedding;

	private bool m_scriptSafeExternalEmbeddingLoaded;

	private string m_appSiteDomainPrefix;

	private string m_subscriptionName;

	private string m_appSiteDomainId;

	private bool? m_CanUpgrade;

	private bool? m_NeedsUpgrade;

	private SPUpgradeContext m_UpgradeContext;

	private bool m_bCheckImpersonationState = true;

	private static string strMixedImpersonationState = "SPSite should not be used with mixed impersonation state. If you do want to cache an SPSite created within RunWithElevatedPrivileges, call SPSite.BypassImpersonationStateCheck";

	private bool m_bImpersonatingSelfAtCreation;

	private bool m_bSiteInProxyCreatedAsAnotherUser;

	private SPAudit m_Audit;

	private SPWebCollection m_AllWebs;

	private static DateTime s_DefaultUpgradeScheduledDate = (DateTime)SqlDateTime.MinValue;

	private static int? c_buildVersion;

	private bool m_upgradeInfoFetched;

	private SPSiteUpgradeSessionInfo m_upgradeSession;

	private bool m_IsEvalSite;

	private Guid m_sourceSiteId = Guid.Empty;

	private Guid m_evalSiteId = Guid.Empty;

	private DateTime m_expirationDate = DateTime.MaxValue;

	private DateTime m_upgradeReminderDate = DateTime.MaxValue;

	private static readonly Guid OpenInClientFeatureGuid = new Guid("8A4B8DE2-6FD8-41e9-923C-C7C3C00F8295");

	private bool m_bMemberScopeRulesManagerInited;

	private SPMemberScopeRulesManager m_MemberScopeRulesManager;

	private bool m_bMemberScopeRuleInited;

	private SPMemberScopeRule m_MemberScopeRule;

	private bool m_bSiteMasterIdInited;

	private Guid? m_siteMasterId;

	private bool? m_bSiteMaster;

	private BitField m_bitField = BitField.Invalid;

	private SiteFlags2Field m_siteFlags2 = SiteFlags2Field.Invalid;

	private SPQuota m_Quota;

	private UsageInfo ui;

	private bool m_rootWebCreated;

	internal SPWeb m_rootWeb;

	private string lockIssue = "[uninitialized]";

	private SPEventReceiverDefinitionCollection m_eventReceivers;

	private HashSet<SPFeatureDefinition> m_FeaturePackFeatureDefinitions;

	private bool m_FeaturePackFeatureDefinitionsInitialized;

	private object m_FeaturePackFeatureDefinitionsLock = new object();

	private bool m_bIsAppWebRequest;

	internal string CanonicalId => SPObjectFactory.GetSiteCanonicalId(this);

	internal Uri OriginalUri
	{
		get
		{
			return m_OriginalUri;
		}
		set
		{
			m_OriginalUri = value;
		}
	}

	/// <summary>Gets the rights mask for the parent Web application of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies the rights mask for the Web application.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPBasePermissions ApplicationRightsMask => WebApplication.RightsMask;

	internal byte[] ImpersonatedUserToken => m_UserToken;

	internal string UserFullLoginName => m_UserName;

	internal SPAppPrincipalToken AppPrincipalToken => m_appPrincipalToken;

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool HasAppPrincipalContext => m_appPrincipalToken != null;

	/// <summary>Gets the GUID that identifies the site collection.</summary>
	/// <returns>A GUID that identifies the site collection.</returns>
	[ClientCallable(Name = "Id")]
	public Guid ID => m_gSiteId;

	/// <summary>Gets the system account of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the system account.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPUser SystemAccount
	{
		get
		{
			InitSite();
			SPUser byIDNoThrow = RootWeb.SiteUsers.GetByIDNoThrow(1073741823);
			if (byIDNoThrow == null)
			{
				Request.EnsureSystemAccount(DefaultPageUrl, RootWeb.Language);
				byIDNoThrow = RootWeb.SiteUsers.GetByIDNoThrow(1073741823);
			}
			return byIDNoThrow;
		}
	}

	/// <summary>Gets or sets the owner of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the owner.</returns>
	[ClientCallable]
	public SPUser Owner
	{
		get
		{
			InitSite();
			if (RootWeb.CurrentUser == null)
			{
				if (!AdministratorOperationMode)
				{
					throw new UnauthorizedAccessException();
				}
			}
			else if (!RootWeb.CurrentUser.IsSiteAuditor)
			{
				throw new UnauthorizedAccessException();
			}
			return RootWeb.SiteUsers.GetByID(m_OwnerID);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			InitSite();
			SPUser sPUser = null;
			try
			{
				sPUser = Owner;
			}
			catch (SPException)
			{
			}
			if (value == null || value.ParentWeb == null || value.ParentWeb.Site == null || value.ParentWeb.Site.ID != ID)
			{
				throw new ArgumentException(SPResource.GetString("UserNotInSite", Url));
			}
			if (sPUser == null || sPUser.ID != value.ID)
			{
				value.IsSiteAdmin = true;
				value.Update();
				m_OwnerID = value.ID;
				SaveProps();
				if (sPUser != null && sPUser.ID != m_nSecondaryContactID)
				{
					sPUser.IsSiteAdmin = false;
					sPUser.Update();
				}
			}
		}
	}

	public string OwnerLoginName
	{
		get
		{
			InitSite();
			if (RootWeb.CurrentUser != null && (RootWeb.CurrentUser.IsSiteAdmin || RootWeb.WebTemplateId == 21 || RootWeb.WebTemplateId == 64))
			{
				return RootWeb.SiteUsers.GetByID(m_OwnerID).LoginName;
			}
			throw new UnauthorizedAccessException();
		}
	}

	/// <summary>Gets or sets the secondary contact that is used for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the secondary contact.</returns>
	[ClientCallable]
	public SPUser SecondaryContact
	{
		get
		{
			InitSite();
			if (RootWeb.CurrentUser == null)
			{
				if (!AdministratorOperationMode)
				{
					throw new UnauthorizedAccessException();
				}
			}
			else if (!RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			if (m_nSecondaryContactID == 0)
			{
				return null;
			}
			return RootWeb.SiteUsers.GetByID(m_nSecondaryContactID);
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			InitSite();
			SPUser sPUser = null;
			try
			{
				sPUser = SecondaryContact;
			}
			catch (SPException)
			{
			}
			if (sPUser != null && value != null && sPUser.ID == value.ID)
			{
				return;
			}
			if (value == null)
			{
				m_nSecondaryContactID = 0;
			}
			else
			{
				if (value.ParentWeb == null || value.ParentWeb.Site == null || value.ParentWeb.Site.ID != ID)
				{
					throw new ArgumentException(SPResource.GetString("UserNotInSite", Url));
				}
				value.IsSiteAdmin = true;
				value.Update();
				m_nSecondaryContactID = value.ID;
			}
			SaveProps();
			if (sPUser != null && sPUser.ID != m_OwnerID)
			{
				sPUser.IsSiteAdmin = false;
				sPUser.Update();
			}
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPSite.ApplicationRightsMask" /> property to get the rights mask for the Web application instead. (In Windows SharePoint Services 2.0, the GlobalPermMask property got the rights for the permissions mask that was used globally on the virtual server.)</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRights" /> value that specifies the rights.</returns>
	[Obsolete("Use SPWebApplication.RightsMask instead")]
	public SPRights GlobalPermMask => (SPRights)WebApplication.RightsMask;

	public string FileNotFoundUrl
	{
		get
		{
			return RootWeb.Properties["vti_filenotfoundpage"];
		}
		set
		{
			ULS.SendTraceTag(2123101u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Changing FileNotFoundUrl for Site:{0}, to value:{1}.", ID, value);
			if (!string.IsNullOrEmpty(value))
			{
				value = value.TrimStart();
				if (!value.StartsWith("http://", StringComparison.OrdinalIgnoreCase) && !value.StartsWith("https://", StringComparison.OrdinalIgnoreCase) && !value.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					throw new FormatException(SPResource.GetString(CultureInfo.CurrentCulture, "FileNotFound_InvalidFileNotFoundUrl"));
				}
			}
			RootWeb.Properties["vti_filenotfoundpage"] = value;
			RootWeb.Properties.Update();
		}
	}

	/// <summary>Gets a Boolean value that indicates whether anonymous access is enabled in Microsoft Internet Information Services (IIS).</summary>
	/// <returns>true if anonymous access is enabled in IIS; otherwise, false.</returns>
	public bool IISAllowsAnonymous => IisSettings.AllowAnonymous;

	/// <summary>Gets the protocol, HTTP or HTTPS, that is used by the server.</summary>
	/// <returns>A string that specifies the protocol and ends with a colon (:).</returns>
	public string Protocol => m_OriginalUri.Scheme + ":";

	/// <summary>Gets a Boolean value that specifies whether the host header is used instead of the server-relative path to uniquely identify the site collection.</summary>
	/// <returns>true if the host header is used instead of the server relative path to uniquely identify the site collection; otherwise, false.</returns>
	public bool HostHeaderIsSiteName => m_HostHeaderIsSiteName;

	internal string AppHostHeaderRedirectDomain => m_AppHostHeaderRedirectDomain;

	/// <summary>Gets the name of the server that hosts the site collection.</summary>
	/// <returns>A string that contains the name of the host.</returns>
	public string HostName => m_OriginalUri.Host;

	/// <summary>Gets the port number that is used for input and output on the virtual server that contains the site collection.</summary>
	/// <returns>A 32-bit integer that indicates the port number.</returns>
	public int Port => m_OriginalUri.Port;

	/// <summary>Gets the server-relative URL of the root Web site in the site collection.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallable]
	public string ServerRelativeUrl => m_strServerRelativeUrl;

	internal string ServerRelativeUrlInternal
	{
		set
		{
			m_strServerRelativeUrl = value;
		}
	}

	/// <summary>Gets an object representation of the upgrade redirect uniform resource identifier (URI) of the site collection.</summary>
	/// <returns>A Uri object that represents the URI.</returns>
	[Obsolete("This method is replaced by SPAlternateUrlCollection.GetRedirectUrl")]
	public Uri UpgradeRedirectUri => m_OriginalUri;

	internal Guid SiteId
	{
		get
		{
			return m_gSiteId;
		}
		set
		{
			m_gSiteId = value;
		}
	}

	internal string DefaultPageUrl => m_OriginalUri.ToString();

	/// <summary>Gets the URL zone that was specified in the constructor that was used to create the current <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that indicates the zone.</returns>
	public SPUrlZone Zone => m_Zone;

	/// <summary>Gets the full URL to the root Web site of the site collection, including host name, port number, and path.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallable]
	public string Url
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(ServerUrl, 512);
			if (ServerRelativeUrl != "/")
			{
				stringBuilder.Append(ServerRelativeUrl);
			}
			return stringBuilder.ToString();
		}
	}

	[ClientCallable]
	public Uri PrimaryUri => m_PrimaryUri;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool UserCodeEnabled
	{
		get
		{
			if (!m_bIsUserCodeEnabled.HasValue)
			{
				RootWeb.CheckPermissions(SPBasePermissions.ManageLists);
				InitIsUserCodeEnabled();
			}
			return m_bIsUserCodeEnabled.Value;
		}
	}

	internal string ServerUrl
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder(Protocol, 512);
			stringBuilder.Append("//");
			stringBuilder.Append(HostName);
			if ((Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "http:") && Port != 80) || (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "https:") && Port != 443))
			{
				stringBuilder.Append(":");
				stringBuilder.Append(Port);
			}
			return stringBuilder.ToString();
		}
	}

	/// <summary>Gets a Boolean value that indicates the impersonation status of the SPSite object.</summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.SPSite" /> object was created with an <see cref="T:Microsoft.SharePoint.SPUserToken" /> parameter, indicating that the site collection impersonates the identity of a user; otherwise, false.</returns>
	public bool Impersonating => m_bImpersonating;

	internal bool IgnoreTokenTimeout
	{
		get
		{
			if (m_bImpersonating)
			{
				return new SPUserToken(m_UserToken).IsSystemAccount;
			}
			return true;
		}
	}

	internal bool AsAnonymous => m_bAsAnonymous;

	/// <summary>Gets an audit store that is attached to the site collection.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPAudit" /> object that represents the audit store.</returns>
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAudit Audit
	{
		get
		{
			if (m_Audit == null)
			{
				m_Audit = new SPAudit(RootWeb, ServerRelativeUrl, SPAuditItemType.Site, this);
			}
			return m_Audit;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool TrimAuditLog
	{
		get
		{
			return (Flags & BitField.trimAuditLog) != 0;
		}
		set
		{
			SaveFlags(value ? BitField.trimAuditLog : (~BitField.Invalid), BitField.trimAuditLog, requireCentralAdmin: false);
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string AuditLogTrimmingCallout
	{
		get
		{
			if (!TrimAuditLog)
			{
				return string.Empty;
			}
			return RootWeb.Properties["_AuditLogTrimmingCallout"];
		}
		set
		{
			RootWeb.Properties["_AuditLogTrimmingCallout"] = value;
			RootWeb.Properties.Update();
		}
	}

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	[ClientCallable]
	public int AuditLogTrimmingRetention
	{
		get
		{
			if (TrimAuditLog)
			{
				string text = RootWeb.Properties["_AuditLogTrimmingRetention"];
				if (!string.IsNullOrEmpty(text) && int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
				{
					return result;
				}
			}
			return 0;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			RootWeb.Properties["_AuditLogTrimmingRetention"] = value.ToString(CultureInfo.InvariantCulture);
			RootWeb.Properties.Update();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPScriptSafeDomainsCollection ScriptSafeDomains
	{
		get
		{
			if (m_scriptSafeDomains == null)
			{
				m_scriptSafeDomains = new SPScriptSafeDomainsCollection(this);
			}
			return m_scriptSafeDomains;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPScriptSafePagesCollection ScriptSafePages
	{
		get
		{
			if (m_scriptSafePages == null)
			{
				m_scriptSafePages = new SPScriptSafePagesCollection(this);
			}
			return m_scriptSafePages;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public ScriptSafeExternalEmbedding AllowExternalEmbedding
	{
		get
		{
			if (!m_scriptSafeExternalEmbeddingLoaded)
			{
				m_scriptSafeExternalEmbedding = ScriptSafeLoader.GetExternalEmbedding(this);
				m_scriptSafeExternalEmbeddingLoaded = true;
			}
			return m_scriptSafeExternalEmbedding;
		}
		set
		{
			if (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages))
			{
				throw new UnauthorizedAccessException();
			}
			ScriptSafeLoader.SetExternalEmbedding(this, value);
			m_scriptSafeExternalEmbedding = value;
		}
	}

	/// <summary>Gets the collection of all Web sites that are contained within the site collection, including the top-level site and its subsites.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that represents the Web sites.</returns>
	public SPWebCollection AllWebs
	{
		get
		{
			if (m_AllWebs == null)
			{
				m_AllWebs = new SPWebCollection(new SPWebCollectionProvider(this), Guid.Empty);
			}
			return m_AllWebs;
		}
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.SharePoint.SPFeature" /> objects that are associated with the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFeatureCollection" /> collection of SPFeature objects.</returns>
	[ClientCallable]
	public SPFeatureCollection Features
	{
		get
		{
			if (m_Features == null)
			{
				SPFeatureCollection features = new SPFeatureCollection(this);
				m_Features = features;
			}
			return m_Features;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserCustomActionCollection" />.</returns>
	[ClientCallable]
	public SPUserCustomActionCollection UserCustomActions
	{
		get
		{
			if (m_UserCustomActions == null)
			{
				SPUserCustomActionCollection userCustomActions = new SPUserCustomActionCollection(this);
				m_UserCustomActions = userCustomActions;
			}
			else
			{
				m_UserCustomActions.UnDirty(rebuildCollection: true);
			}
			return m_UserCustomActions;
		}
	}

	/// <summary>Gets or sets the URL to a portal.</summary>
	/// <returns>A string that contains a URL ending with a forward slash ("/"), as in "http://Portal_Name/".</returns>
	public string PortalUrl
	{
		get
		{
			InitPortalServerSettings();
			return m_strPortalUrl;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			bool flag = true;
			try
			{
				InitPortalServerSettings();
			}
			catch (Exception)
			{
				flag = false;
			}
			if (flag)
			{
				if (value == null)
				{
					UpdatePortalServerSettings(value, null);
				}
				else
				{
					UpdatePortalServerSettings(value, m_strPortalName);
				}
			}
			else
			{
				UpdatePortalServerSettings(value, null);
			}
		}
	}

	/// <summary>Gets or sets the name of a portal.</summary>
	/// <returns>A string that contains the portal name.</returns>
	public string PortalName
	{
		get
		{
			InitPortalServerSettings();
			return m_strPortalName;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			InitPortalServerSettings();
			UpdatePortalServerSettings(m_strPortalUrl, value);
		}
	}

	/// <summary>Gets the date and time in Coordinated Universal Time (UTC) when the content of the site was last changed.</summary>
	/// <returns>A System.DateTime object that contains the date and time when the content was last changed.</returns>
	public DateTime LastContentModifiedDate
	{
		get
		{
			if (m_dtLastContentChange == DateTime.MinValue)
			{
				InitSite();
			}
			return m_dtLastContentChange;
		}
	}

	/// <summary>Gets the date and time in Coordinated Universal Time (UTC) when security on the site was last changed.</summary>
	/// <returns>A System.DateTime object that contains the date and time when the security was last changed.</returns>
	public DateTime LastSecurityModifiedDate
	{
		get
		{
			if (m_dtLastSecurityChange == DateTime.MinValue)
			{
				InitSite();
			}
			return m_dtLastSecurityChange;
		}
	}

	private SPCompatibilityRange ParentCompatibilityRange
	{
		get
		{
			if (SiteSubscription == null)
			{
				return WebApplication.CompatibilityRange;
			}
			return SPTenantAdmin.GetEffectiveCompatibilityRange(WebApplication, SiteSubscription);
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool Upgrading
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.Upgrading) > (LifeCycleFlagField)0;
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public DateTime UpgradeReminderDate
	{
		get
		{
			EnsureLifeCyclePropertiesInited();
			if (UpgradeScheduled)
			{
				return s_DefaultUpgradeScheduledDate;
			}
			return m_upgradeReminderDate;
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool UpgradeScheduled
	{
		get
		{
			EnsureLifeCyclePropertiesInited();
			return (m_lifeCycleFlags & LifeCycleFlagField.UpgradeScheduled) > (LifeCycleFlagField)0;
		}
		set
		{
			EnsureFarmAdmin();
			if (value)
			{
				throw new InvalidOperationException();
			}
			if (UpgradeScheduled)
			{
				SaveLifeCycleProperties((LifeCycleFlagField)0, LifeCycleFlagField.UpgradeScheduled, s_DefaultUpgradeScheduledDate);
				m_bLifeCyclePropertiesInited = false;
			}
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public DateTime UpgradeScheduledDate
	{
		get
		{
			EnsureLifeCyclePropertiesInited();
			if (UpgradeScheduled)
			{
				return m_upgradeReminderDate;
			}
			return s_DefaultUpgradeScheduledDate;
		}
		set
		{
			EnsureFarmAdmin();
			DateTime date = value.ToUniversalTime().Date;
			SaveLifeCycleProperties(LifeCycleFlagField.UpgradeScheduled, LifeCycleFlagField.UpgradeScheduled, date);
			m_bLifeCyclePropertiesInited = false;
		}
	}

	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool AllowSelfServiceUpgrade
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			if (InheritAllowSelfServiceUpgradeSetting)
			{
				return ParentCompatibilityRange.IsValid(15);
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.AllowUpgrade) > (LifeCycleFlagField)0;
		}
		set
		{
			SaveLifeCyclePropertiesWithPermissionCheck(value ? LifeCycleFlagField.AllowUpgrade : ((LifeCycleFlagField)0), LifeCycleFlagField.InheritAllowUpgradeSetting | LifeCycleFlagField.AllowUpgrade);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool InheritAllowSelfServiceUpgradeSetting
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.InheritAllowUpgradeSetting) > (LifeCycleFlagField)0;
		}
		set
		{
			SaveLifeCyclePropertiesWithPermissionCheck(value ? LifeCycleFlagField.InheritAllowUpgradeSetting : ((LifeCycleFlagField)0), LifeCycleFlagField.InheritAllowUpgradeSetting);
		}
	}

	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool AllowSelfServiceUpgradeEvaluation
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			if (InheritAllowSelfServiceUpgradeEvaluationSetting)
			{
				return WebApplication.AllowSelfServiceUpgradeEvaluation;
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.AllowEvalSite) > (LifeCycleFlagField)0;
		}
		set
		{
			SaveLifeCyclePropertiesWithPermissionCheck((LifeCycleFlagField)((value ? 16 : 0) | 8), LifeCycleFlagField.NotInheritAllowEvalSite | LifeCycleFlagField.AllowEvalSite);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool InheritAllowSelfServiceUpgradeEvaluationSetting
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.NotInheritAllowEvalSite) == 0;
		}
		set
		{
			SaveLifeCyclePropertiesWithPermissionCheck((!value) ? LifeCycleFlagField.NotInheritAllowEvalSite : ((LifeCycleFlagField)0), LifeCycleFlagField.NotInheritAllowEvalSite);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool MaintenanceMode
	{
		get
		{
			if (!ContentDatabase.IsAttachedToFarm)
			{
				return true;
			}
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.MaintenanceMode) != 0;
		}
		internal set
		{
			SaveLifeCyclePropertiesWithPermissionCheck(value ? LifeCycleFlagField.MaintenanceMode : ((LifeCycleFlagField)0), LifeCycleFlagField.MaintenanceMode, upgradeCheck: false);
			m_bitField = BitField.Invalid;
			InvalidateSite();
		}
	}

	public bool Archived
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.Archived) != 0;
		}
		set
		{
			SiteAdminPermissionCheck();
			SaveLifeCycleProperties(value ? LifeCycleFlagField.Archived : ((LifeCycleFlagField)0), LifeCycleFlagField.Archived);
			m_bLifeCyclePropertiesInited = false;
			m_bInited = false;
			m_bitField = BitField.Invalid;
			InvalidateSite();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool UserIsSiteAdminInSystem => Request.IsCurrentUserSiteAdminBeforeReadOnlyCheck(Url);

	internal bool DatabaseReadOnly
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.DatabaseReadOnly) != 0;
		}
	}

	internal bool ReadOnlyMode
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.SiteReadOnlyLock) != 0;
		}
		set
		{
			SaveFlags(value ? BitField.writeLock : (~BitField.Invalid), BitField.writeLock);
			SaveLifeCyclePropertiesWithPermissionCheck(value ? LifeCycleFlagField.SiteReadOnlyLock : ((LifeCycleFlagField)0), LifeCycleFlagField.SiteReadOnlyLock, upgradeCheck: false);
			m_bitField = BitField.Invalid;
			InvalidateSite();
		}
	}

	public bool HideSystemStatusBar
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.HideSystemStatusBar) != 0;
		}
		set
		{
			if (MaintenanceMode)
			{
				throw new UnauthorizedAccessException();
			}
			SaveLifeCyclePropertiesWithPermissionCheck(value ? LifeCycleFlagField.HideSystemStatusBar : ((LifeCycleFlagField)0), LifeCycleFlagField.HideSystemStatusBar, upgradeCheck: false);
		}
	}

	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool NeedsB2BUpgrade
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.NeedsB2BUpgrade) != 0;
		}
		set
		{
			SiteAdminPermissionCheck();
			SaveLifeCycleProperties(value ? LifeCycleFlagField.NeedsB2BUpgrade : ((LifeCycleFlagField)0), LifeCycleFlagField.NeedsB2BUpgrade);
			m_bLifeCyclePropertiesInited = false;
			m_bInited = false;
		}
	}

	internal bool QueuedForUpgrade
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_lifeCycleFlags & LifeCycleFlagField.QueuedForFeatureUpgrade) != 0;
		}
		set
		{
			SiteAdminPermissionCheck();
			SaveLifeCycleProperties(value ? LifeCycleFlagField.QueuedForFeatureUpgrade : ((LifeCycleFlagField)0), LifeCycleFlagField.QueuedForFeatureUpgrade);
			if (value)
			{
				m_lifeCycleFlags |= LifeCycleFlagField.QueuedForFeatureUpgrade;
			}
			else
			{
				m_lifeCycleFlags &= ~LifeCycleFlagField.QueuedForFeatureUpgrade;
			}
		}
	}

	internal int BuildVersion
	{
		get
		{
			if (!c_buildVersion.HasValue)
			{
				try
				{
					c_buildVersion = Microsoft.SharePoint.Upgrade.SPUtility.CurrentBuildVersion.Build;
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(4490326u, ULSCat.msoulscat_WSS_General, ex, "An exception was generated while Trying to get SharePiont dll Build version.");
					c_buildVersion = 0;
				}
			}
			return c_buildVersion.Value;
		}
	}

	internal int QueuedForUpgradeBuildVersion
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return (m_iLifeCycleFlags & -65536) >> 16;
		}
		set
		{
			SiteAdminPermissionCheck();
			SaveLifeCyclePropertiesCore(value << 16, LifeCycleFlagField.QueyedForUpgradeBuildVersion, null);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal SPSiteUpgradeSessionInfo UpgradeSessionInfo
	{
		get
		{
			if (!m_upgradeInfoFetched)
			{
				using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RetrieveSiteUpgradeSession(ID))
				{
					using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
					if (sqlDataReader.Read())
					{
						m_upgradeSession = new SPSiteUpgradeSessionInfo(sqlDataReader);
					}
				}
				m_upgradeInfoFetched = true;
			}
			return m_upgradeSession;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSiteUpgradeInfo UpgradeInfo
	{
		get
		{
			if (!RootWeb.UserIsSiteAdmin)
			{
				return null;
			}
			if (UpgradeSessionInfo == null)
			{
				return null;
			}
			return UpgradeSessionInfo.UpgradeInfo;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Version SchemaVersion
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return m_SchemaVersion;
		}
	}

	[ClientCallable]
	public int CompatibilityLevel => GetCompatibilityLevelFromVersion(SchemaVersion);

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool IsEvalSite
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return m_IsEvalSite;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid EvalSiteId
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return m_evalSiteId;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid SourceSiteId
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return m_sourceSiteId;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public DateTime ExpirationDate
	{
		get
		{
			if (!m_bLifeCyclePropertiesInited)
			{
				InitSite();
			}
			return m_expirationDate;
		}
		set
		{
			if (!IsEvalSite)
			{
				throw new InvalidOperationException(SPResource.GetString("ExpirationDateException"));
			}
			EnsureFarmAdmin();
			DateTime value2 = value.ToUniversalTime();
			using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.UpgradeSite, RootWeb))
			{
				using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_MarkAsEvalSite(ID, SourceSiteId, value2);
				ContentDatabase.SqlSession.ExecuteNonQuery(sPSqlCommand);
			}
			m_bLifeCyclePropertiesInited = false;
		}
	}

	/// <returns>Returns <see cref="T:System.Double" />.</returns>
	public double CurrentResourceUsage
	{
		get
		{
			InitResourceUsage();
			return m_dblCurrentResourceUsage;
		}
	}

	/// <returns>Returns <see cref="T:System.Double" />.</returns>
	public double AverageResourceUsage
	{
		get
		{
			InitResourceUsage();
			return m_dblAverageResourceUsage;
		}
	}

	internal double MaximumAllowedResourceUsage
	{
		get
		{
			InitResourceUsage();
			return m_dblMaximumAllowedResourceUsage;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSiteCollectionPropertyCache Cache
	{
		get
		{
			SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(ID, m_ConfigurationDatabase.Farm);
			if (sPSiteLookupInfo != null)
			{
				return ((ISPSiteLookupInfo)sPSiteLookupInfo).Cache;
			}
			return new SPSiteCollectionPropertyCache();
		}
	}

	public bool BrowserDocumentsEnabled
	{
		get
		{
			if (Features[OpenInClientFeatureGuid] == null)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Use the <see cref="P:Microsoft.SharePoint.SPSecurity.CatchAccessDeniedException" /> property instead to specify whether Windows SharePoint Services traps and handles Access Denied exceptions.</summary>
	public bool CatchAccessDeniedException
	{
		get
		{
			return SPSecurity.CatchAccessDeniedException;
		}
		set
		{
			SPSecurity.CatchAccessDeniedException = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to allow updates to the database as a result of a GET request or without requiring a security validation. </summary>
	/// <returns>true if unsafe updates are allowed; otherwise, false. </returns>
	public bool AllowUnsafeUpdates
	{
		get
		{
			return Request.GetIgnoreCanary();
		}
		set
		{
			SetAllowUnsafeUpdates(value);
		}
	}

	/// <summary>Gets the user token that is associated with the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the token that identifies the authentication process that is applied to the current user. If the <see cref="T:Microsoft.SharePoint.SPSite" /> object was created with a specific <see cref="T:Microsoft.SharePoint.SPUserToken" /> object, that token is returned; otherwise, the token of the current user is returned.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPUserToken UserToken => new SPUserToken(ImpersonatedUserToken);

	/// <summary>Gets a Boolean value that indicates whether the site collection is paired with its parent.</summary>
	/// <returns>true if the site is paired with its parent; otherwise, false.</returns>
	[Obsolete("Gradual Upgrade is not supported in the current version of SharePoint.")]
	public virtual bool IsPaired { get; set; }

	private bool MemberScopeRuleApplied
	{
		get
		{
			return (Flags2 & SiteFlags2Field.MemberScopeRuleApplied) > ~SiteFlags2Field.Invalid;
		}
		set
		{
			SaveFlags2((SiteFlags2Field)(value ? 1 : 0), SiteFlags2Field.MemberScopeRuleApplied, requireCentralAdmin: false);
		}
	}

	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SandboxedCodeActivationCapabilities SandboxedCodeActivationCapability
	{
		get
		{
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return SandboxedCodeActivationCapabilities.Check;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("SandboxedCodeActivationCapability"))
			{
				return SandboxedCodeActivationCapabilities.Check;
			}
			string text = properties["SandboxedCodeActivationCapability"];
			if (string.IsNullOrEmpty(text) || string.Compare(SandboxedCodeActivationCapabilities.Check.ToString(CultureInfo.InvariantCulture), text, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return SandboxedCodeActivationCapabilities.Check;
			}
			if (string.Compare(SandboxedCodeActivationCapabilities.Enabled.ToString(CultureInfo.InvariantCulture), text, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return SandboxedCodeActivationCapabilities.Enabled;
			}
			return SandboxedCodeActivationCapabilities.Disabled;
		}
		set
		{
			if (RootWeb.CurrentUser == null || !RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (SandboxedCodeActivationCapabilities.Check == value)
			{
				properties["SandboxedCodeActivationCapability"] = SandboxedCodeActivationCapabilities.Check.ToString(CultureInfo.InvariantCulture);
				ULS.SendTraceTag(7455763u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting SandboxedCodeActivationCapability to Check for site {0} in site subscription {1}", ID, (SiteSubscription == null) ? "<none>" : SiteSubscription.Id.ToString());
			}
			else if (SandboxedCodeActivationCapabilities.Enabled == value)
			{
				properties["SandboxedCodeActivationCapability"] = SandboxedCodeActivationCapabilities.Enabled.ToString(CultureInfo.InvariantCulture);
				ULS.SendTraceTag(7455764u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting SandboxedCodeActivationCapability to Enabled for site {0} in site subscription {1}", ID, (SiteSubscription == null) ? "<none>" : SiteSubscription.Id.ToString());
			}
			else
			{
				properties["SandboxedCodeActivationCapability"] = SandboxedCodeActivationCapabilities.Disabled.ToString(CultureInfo.InvariantCulture);
				ULS.SendTraceTag(7455765u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting SandboxedCodeActivationCapability to Disabled for site {0} in site subscription {1}", ID, (SiteSubscription == null) ? "<none>" : SiteSubscription.Id.ToString());
			}
			RootWeb.Properties.Update();
		}
	}

	private SPMemberScopeRulesManager MemberScopeRulesManager
	{
		get
		{
			if (!m_bMemberScopeRulesManagerInited)
			{
				m_MemberScopeRulesManager = SPMemberScopeRulesManager.GetSPMemberScopeRulesManager(SiteSubscription.Id);
				m_bMemberScopeRulesManagerInited = true;
			}
			return m_MemberScopeRulesManager;
		}
	}

	internal SPMemberScopeRule MemberScopeRule
	{
		get
		{
			if (!m_bMemberScopeRuleInited)
			{
				if (!MemberScopeRuleApplied || MemberScopeRulesManager == null)
				{
					m_MemberScopeRule = null;
				}
				else
				{
					m_MemberScopeRule = MemberScopeRulesManager.GetRule(ID);
					if (m_MemberScopeRule == null)
					{
						SetMemberScopeRuleAppliedUnsafe(value: false);
					}
				}
				m_bMemberScopeRuleInited = true;
			}
			return m_MemberScopeRule;
		}
		set
		{
			if (MemberScopeRulesManager == null)
			{
				throw new NotSupportedException();
			}
			bool flag = false;
			if (value == null && MemberScopeRule != null)
			{
				flag = MemberScopeRulesManager.TryDeleteRule(ID);
			}
			else if (value != null && MemberScopeRule == null)
			{
				flag = MemberScopeRulesManager.TryAddOrUpdateRule(ID, value);
			}
			else if (value != null && MemberScopeRule != null)
			{
				flag = MemberScopeRulesManager.TryUpdateRule(ID, value);
			}
			if (!flag)
			{
				throw new InvalidOperationException();
			}
			MemberScopeRuleApplied = value != null;
			m_MemberScopeRule = value;
		}
	}

	private Guid? SiteMasterIdPrivate
	{
		get
		{
			if (!m_bSiteMasterIdInited)
			{
				if (RootWeb != null && RootWeb.AllProperties["vti_sitemasterid"] is string input)
				{
					m_siteMasterId = Guid.ParseExact(input, "D");
				}
				m_bSiteMasterIdInited = true;
			}
			return m_siteMasterId;
		}
	}

	public Guid? SiteMasterId
	{
		get
		{
			Guid? guid = SiteMasterIdPrivate;
			if (guid.HasValue)
			{
				Guid iD = ID;
				Guid? guid2 = guid;
				if (iD == guid2)
				{
					guid = null;
				}
			}
			return guid;
		}
	}

	public bool IsSiteMaster
	{
		get
		{
			if (!m_bSiteMaster.HasValue)
			{
				if (SPFeatureActivationContext.Current.ActivationPhase == SPFeatureActivationPhase.CreatingSiteMaster && ID == SPFeatureActivationContext.Current.SiteMasterId)
				{
					m_bSiteMaster = true;
				}
				else
				{
					m_bSiteMaster = SiteMasterIdPrivate == ID;
				}
			}
			return m_bSiteMaster.Value;
		}
	}

	internal bool IsOverQuota
	{
		get
		{
			if (!m_bQuotaPropertiesInited)
			{
				InitSite();
			}
			if (StorageQuota > 0)
			{
				return StorageUsed > StorageQuota;
			}
			return false;
		}
	}

	internal bool IsOverDiskWarning
	{
		get
		{
			if (!m_bQuotaPropertiesInited)
			{
				InitSite();
			}
			if (m_DiskWarning > 0)
			{
				return StorageUsed > m_DiskWarning;
			}
			return false;
		}
	}

	/// <summary>Gets an SPServiceInstance object that represents an instance of the SharePoint Search service that is associated with the site collection.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPServiceInstance" /> object that represents the SharePoint Search service instance.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPServiceInstance SearchServiceInstance => ContentDatabase.SearchServiceInstance;

	internal SqlSession SqlSession
	{
		get
		{
			if (m_sqlSession == null)
			{
				m_sqlSession = ContentDatabase.CreateSqlSessionForPartitionKey(PartitionKey);
			}
			return m_sqlSession;
		}
	}

	internal SqlPartitionKey PartitionKey
	{
		get
		{
			SqlPartitionKey sqlPartitionKey = new SqlPartitionKey(ID);
			sqlPartitionKey.PartitionType = SqlPartitionType.SiteId;
			return sqlPartitionKey;
		}
	}

	internal bool HasRequest => m_Request != null;

	internal SPRequest Request
	{
		get
		{
			CheckImpersonationState();
			if (m_Request == null)
			{
				m_Request = GetSPRequest();
			}
			return m_Request;
		}
	}

	internal bool AdministratorOperationMode
	{
		get
		{
			return m_bAdministratorOperationMode;
		}
		set
		{
			if (!m_bAsAnonymous && m_bAdministratorOperationMode != value && SPSecurity.AuthenticationMode == AuthenticationMode.Windows && WebApplication.Farm.CurrentUserIsAdministrator(allowContentApplicationAccess: true))
			{
				m_bAdministratorOperationMode = value;
				if (m_bAdministratorOperationMode)
				{
					SPRequestContext.UnregisterSite(this);
				}
				Invalidate();
			}
		}
	}

	[Obsolete]
	internal SPVirtualServer VirtualServer => new SPVirtualServer(WebApplication, m_Zone);

	/// <summary>Gets the parent SharePoint Web application for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPWebApplication WebApplication
	{
		get
		{
			if (m_WebApplication == null)
			{
				m_WebApplication = (SPWebApplication)m_ConfigurationDatabase.GetObject(m_ApplicationId);
			}
			return m_WebApplication;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPSiteSubscription" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPSiteSubscription SiteSubscription => m_Subscription;

	internal Guid SafeSubScriptionId
	{
		get
		{
			if (SiteSubscription == null)
			{
				return Guid.Empty;
			}
			return SiteSubscription.Id.Id;
		}
	}

	/// <summary>Gets the content database that is associated with the site collection.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentDatabase" /> object that represents the content database.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPContentDatabase ContentDatabase
	{
		get
		{
			if (m_ContentDatabase == null)
			{
				SPWebApplication webApplication = WebApplication;
				ULS.ShipAssertTag(6897664u, ULSCat.msoulscat_WSS_Topology, webApplication != null, "webApplication must not be null");
				ULS.SendTraceTag(6956547u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Getting content database {0} from webApp {1} version {2}.", m_ContentDatabaseId, webApplication.Id, webApplication.Version);
				SPContentDatabaseCollection contentDatabases = webApplication.ContentDatabases;
				ULS.ShipAssertTag(6897665u, ULSCat.msoulscat_WSS_Topology, contentDatabases != null, "contentDatabases must not be null");
				m_ContentDatabase = contentDatabases[m_ContentDatabaseId];
			}
			return m_ContentDatabase;
		}
	}

	internal Guid ContentDatabaseId
	{
		get
		{
			return m_ContentDatabaseId;
		}
		set
		{
			if (m_ContentDatabaseId != value)
			{
				m_ContentDatabase = null;
				m_ContentDatabaseId = value;
			}
		}
	}

	/// <summary>Gets or sets a quota for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPQuota" /> object that represents the quota.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPQuota Quota
	{
		get
		{
			if (m_Quota == null)
			{
				m_Quota = new SPQuota(this);
			}
			return m_Quota;
		}
		set
		{
			if (!SPFarm.LocalOrThrow.CurrentUserIsAdministrator() && CurrentUserIsTenantAdmin())
			{
				ApplyQuotaForSSC(value);
				return;
			}
			m_Quota = new SPQuota(this);
			m_Quota.InitializeFromClone(value);
			m_Quota.Update();
		}
	}

	/// <summary>Gets the root Web site of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the root Web site.</returns>
	[ClientCallable]
	public SPWeb RootWeb
	{
		get
		{
			if (m_rootWeb == null)
			{
				m_rootWeb = OpenWeb(ServerRelativeUrl);
				m_rootWebCreated = true;
			}
			return m_rootWeb;
		}
	}

	/// <summary>Gets or sets the comment that is used in locking a site collection.</summary>
	/// <returns>A string that contains the comment.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public string LockIssue
	{
		get
		{
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return null;
			}
			if (lockIssue == "[uninitialized]" && RootWeb != null)
			{
				lockIssue = RootWeb.Properties["vti_lockissue"];
			}
			if (lockIssue == "[uninitialized]")
			{
				lockIssue = "";
			}
			return lockIssue;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			if (RootWeb != null)
			{
				if (value == null || value.Length <= 1024)
				{
					lockIssue = value;
				}
				else
				{
					lockIssue = value.Substring(0, 1024);
				}
				m_bitField = BitField.Invalid;
				BitField flags = Flags;
				bool flag = IsReadLocked || WriteLocked;
				if (flag)
				{
					SaveFlags(~BitField.Invalid, BitField.writeLock | BitField.readLock);
				}
				else
				{
					LogChange(SPChangeCollection.SPChangeTypeSQL.Modify, SPChangeCollection.SPChangeObjectType.Site);
				}
				RootWeb.Properties["vti_lockissue"] = lockIssue;
				RootWeb.Properties.Update();
				if (flag)
				{
					SaveFlags(flags, BitField.writeLock | BitField.readLock);
				}
			}
		}
	}

	/// <summary>Gets information about site usage, including bandwidth, storage, and number of visits to the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite.UsageInfo" /> structure that contains the usage information.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.Struct)]
	public UsageInfo Usage
	{
		get
		{
			if (ui.Storage == 0)
			{
				ui.DiscussionStorage = 0L;
				Request.GetSiteUsageSummary(DefaultPageUrl, out ui.Storage, out ui.Bandwidth, out ui.Visits, out ui.Hits);
			}
			return ui;
		}
	}

	public long StorageQuota
	{
		get
		{
			if (!m_bQuotaPropertiesInited)
			{
				InitSite();
			}
			return m_DiskQuota;
		}
	}

	public long StorageUsed
	{
		get
		{
			if (!m_bQuotaPropertiesInited)
			{
				InitSite();
			}
			return m_DiskUsed;
		}
	}

	[ClientCallableProperty(Name = "Usage", ExcludeFromDefaultRetrieve = true)]
	internal SPUsageInfo_Client Usage_Client => new SPUsageInfo_Client(Usage, Quota);

	internal BitField Flags
	{
		get
		{
			if (m_bitField == BitField.Invalid)
			{
				m_bitField = (BitField)Request.GetSiteFlags(DefaultPageUrl);
			}
			return m_bitField;
		}
		set
		{
			m_bitField = value;
		}
	}

	internal SiteFlags2Field Flags2
	{
		get
		{
			if (m_siteFlags2 == SiteFlags2Field.Invalid)
			{
				m_siteFlags2 = (SiteFlags2Field)Request.GetSiteFlags2(DefaultPageUrl);
			}
			return m_siteFlags2;
		}
		set
		{
			if (!ContentDatabase.SupportsAllSitesFlags2)
			{
				if (value != ~SiteFlags2Field.Invalid)
				{
					throw new NotSupportedException();
				}
			}
			else
			{
				m_siteFlags2 = value;
			}
		}
	}

	internal bool HasSiteScopedUserCustomActions => 0 != (Flags & BitField.hasSiteScopedUserCustomActions);

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	[ClientCallable]
	[Obsolete("UIVersion is configured by deferred site upgrade.")]
	[SubsetCallableIncludeObsoleteMember]
	public bool UIVersionConfigurationEnabled
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the site collection is locked and unavailable for Read access.</summary>
	/// <returns>true if the site collection is locked for Read access; otherwise, false.</returns>
	public bool ReadLocked
	{
		get
		{
			return (Flags & BitField.readLock) != 0;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			SaveFlags(value ? BitField.readLock : (~BitField.Invalid), BitField.readLock);
			m_bitField = BitField.Invalid;
		}
	}

	public bool IsReadLocked
	{
		get
		{
			bool result = true;
			try
			{
				result = ReadLocked;
			}
			catch (SPException)
			{
			}
			return result;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			ReadLocked = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the site collection is locked and unavailable for Write access.</summary>
	/// <returns>true if the site collection is locked for Write access; otherwise, false.</returns>
	public bool WriteLocked
	{
		get
		{
			return (Flags & BitField.writeLock) != 0;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			SaveFlags(value ? BitField.writeLock : (~BitField.Invalid), BitField.writeLock);
			m_bitField = BitField.Invalid;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the site collection is read-only, locked, and unavailable for write access.</summary>
	/// <returns>true if the site collection is read-only, locked, and unavailable for write access; otherwise, false.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public bool ReadOnly
	{
		get
		{
			if (!ContentDatabase.IsAttachedToFarm)
			{
				return true;
			}
			return (Flags & BitField.readOnlyLock) != 0;
		}
		[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
		set
		{
			ReadOnlyMode = value;
		}
	}

	internal bool ShareByLinkCanBeEnabled
	{
		get
		{
			if ((Flags & BitField.shareByLinkEnabled) != 0)
			{
				if (SPCollaborationTypesHelper.GuestSharingEnabledOnFarm())
				{
					return SiteSubscription != null;
				}
				return false;
			}
			return false;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool ShareByLinkEnabled
	{
		get
		{
			if (!SPCollaborationTypesHelper.IsShareByLinkEnabledOnSiteSubscription(SiteSubscription, this))
			{
				return false;
			}
			return (Flags & BitField.shareByLinkEnabled) != 0;
		}
		set
		{
			SaveFlags(value ? BitField.shareByLinkEnabled : (~BitField.Invalid), BitField.shareByLinkEnabled, requireCentralAdmin: false);
			m_bitField = BitField.Invalid;
		}
	}

	[ClientCallableProperty]
	public bool ShareByEmailEnabled
	{
		get
		{
			bool flag = ((uint)Flags & 0x80000000u) != 0;
			if (flag)
			{
				flag = SPCollaborationTypesHelper.IsShareByEmailUIEnabledOnSiteSubscription(SiteSubscription, this);
			}
			return flag;
		}
		set
		{
			SaveFlags(value ? BitField.shareByEmailEnabled : (~BitField.Invalid), BitField.shareByEmailEnabled, requireCentralAdmin: false);
			m_bitField = BitField.Invalid;
			if (!value)
			{
				RemoveShareByEmailUsers();
			}
		}
	}

	[ClientCallableProperty]
	public bool ExternalSharingTipsEnabled
	{
		get
		{
			Guid tenantId = Guid.Empty;
			if (SiteSubscription != null)
			{
				tenantId = SiteSubscription.Id.Id;
			}
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.DLPNotificationBar, SPContext.Current, tenantId) && ShareByEmailEnabled)
			{
				return SPCollaborationTypesHelper.GetExternalSharingTipsEnabledInTenant(SiteSubscription);
			}
			return false;
		}
	}

	internal bool CanOnlyShareToSiteMembers
	{
		get
		{
			using (new SPMonitoredScope("SPSite CanOnlyShareToSiteMembers", TraceSeverity.Medium))
			{
				bool result = true;
				foreach (SPWeb allWeb in AllWebs)
				{
					if (allWeb.MembersCanShare)
					{
						result = false;
					}
					allWeb.Dispose();
				}
				foreach (SPGroup siteGroup in RootWeb.SiteGroups)
				{
					if (siteGroup.AllowMembersEditMembership)
					{
						result = false;
					}
				}
				return result;
			}
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ResourceQuotaWarningNotificationSent => (Flags & BitField.resourceWarnSent) != 0;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ResourceQuotaExceededNotificationSent => (Flags & BitField.resourceMaxSent) != 0;

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	public bool ResourceQuotaExceeded => (Flags & BitField.resourceMaxLock) != 0;

	internal bool UserSolutionActivated
	{
		get
		{
			if (m_userSolutionActivated.HasValue)
			{
				return m_userSolutionActivated.Value;
			}
			BitField bitField = m_bitField;
			if (bitField == BitField.Invalid)
			{
				bitField = (BitField)Request.GetSiteFlagsInternal(DefaultPageUrl);
			}
			return (bitField & BitField.userSolutionActivated) != 0;
		}
		set
		{
			m_userSolutionActivated = value;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether a warning notification has been sent.</summary>
	/// <returns>true if a notification has been sent; otherwise, false.</returns>
	public bool WarningNotificationSent => (Flags & BitField.diskWarningSent) != 0;

	/// <summary>Gets or sets the provider-specific user account directory path for the site collection.</summary>
	/// <returns>A string that contains the user account directory path for the site collection.</returns>
	[Obsolete("Use the SPSiteSubscription user account directory path.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string UserAccountDirectoryPath
	{
		get
		{
			if (!WebApplication.Farm.CurrentUserIsAdministrator(allowContentApplicationAccess: true))
			{
				throw new UnauthorizedAccessException();
			}
			return Request.GetUserAccountDirectoryPath(Url, bCheckGlobalAdminPermission: false);
		}
		set
		{
			bool administratorOperationMode = AdministratorOperationMode;
			AdministratorOperationMode = true;
			try
			{
				Request.SetUserAccountDirectoryPath(Url, value);
			}
			finally
			{
				AdministratorOperationMode = administratorOperationMode;
			}
			InvalidateSite();
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether RSS syndication is enabled for the site collection.</summary>
	/// <returns>true to enable syndication; otherwise, false. Setting this property to true has no effect if syndication is blocked at a higher level. If the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.SyndicationEnabled" /> property of the parent Web application is set to true, setting this property to true means that the site collection supports RSS feeds, and it also means that the <see cref="P:Microsoft.SharePoint.SPSite.AllowRssFeeds" /> property returns true. If the <see cref="P:Microsoft.SharePoint.Administration.SPWebApplication.SyndicationEnabled" /> property of the parent Web application is set to false, setting this property to true has no effect on the <see cref="P:Microsoft.SharePoint.SPSite.AllowRssFeeds" /> property and does not enable RSS feeds in the site collection.</returns>
	public bool SyndicationEnabled
	{
		get
		{
			return (Flags & BitField.syndicationDisabled) == 0;
		}
		set
		{
			SaveFlags((!value) ? BitField.syndicationDisabled : (~BitField.Invalid), BitField.syndicationDisabled, requireCentralAdmin: false);
		}
	}

	/// <summary>Gets a Boolean value that specifies whether the site collection allows RSS feeds.</summary>
	/// <returns>true if RSS feeds are allowed; otherwise, false.</returns>
	public bool AllowRssFeeds
	{
		get
		{
			if (WebApplication.SyndicationEnabled)
			{
				return SyndicationEnabled;
			}
			return false;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPBasePermissions DenyPermissionsMask
	{
		get
		{
			if (!m_bDenyMaskInited)
			{
				m_maskDenyPermissions = (SPBasePermissions)Request.GetSiteDenyPermMask(Url);
				m_bDenyMaskInited = true;
			}
			return m_maskDenyPermissions;
		}
		set
		{
			Request.SetSiteDenyPermMask(Url, (ulong)value, bNoAdminCheck: false);
			m_maskDenyPermissions = value;
			m_bDenyMaskInited = true;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AadPassThroughPolicyId
	{
		get
		{
			if (!ContentDatabase.SupportsAadPassThroughPolicyId)
			{
				ULS.SendTraceTag(7135555u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSite.Get_AadPassThroughPolicyId: Cannot get AadPassThroughPolicyId because the ContentDB is not upgraded for site '{0}'.", ID);
				return Guid.Empty;
			}
			if (!m_aadPassThroughPolicyId.HasValue)
			{
				try
				{
					using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetAadPassThroughPolicyId(SiteId);
					using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sPSqlCommand);
					if (!sqlDataReader.Read())
					{
						throw new InvalidOperationException("Error in proc_GetWebPropertiesForAppWebs, no rowset returned.");
					}
					m_aadPassThroughPolicyId = (sqlDataReader.IsDBNull(0) ? Guid.Empty : sqlDataReader.GetGuid(0));
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7135556u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSite.Get_AadPassThroughPolicyId: Error retrieving value for site '{0}'. {1}", ID, ex);
					throw;
				}
			}
			return m_aadPassThroughPolicyId.Value;
		}
		set
		{
			if (!ContentDatabase.SupportsAadPassThroughPolicyId)
			{
				ULS.SendTraceTag(7135557u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSite.Set_AadPassThroughPolicyId: Cannot set AadPassThroughPolicyId because the ContentDB is not upgraded for site '{0}'" + ID);
				if (value != Guid.Empty)
				{
					throw new NotSupportedException();
				}
			}
			else
			{
				Request.SetAadPassThroughPolicyId(Url, value, bNoAdminCheck: false);
				m_aadPassThroughPolicyId = value;
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string DenyPermissionsMaskGroupId
	{
		get
		{
			string result = null;
			if (Microsoft.SharePoint.Utilities.SPUtility.DenyPermMaskGroupIdEnabled())
			{
				if (!m_maskDenyPermissionsGroupIdInited)
				{
					m_maskDenyPermissionsGroupId = Request.GetSiteDenyPermMaskGroupId(Url);
					m_maskDenyPermissionsGroupIdInited = true;
				}
				result = m_maskDenyPermissionsGroupId;
			}
			else
			{
				ULS.SendTraceTag(4741265u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "DenyPermMaskGroupId is not enabled, nothing can be read from the database.");
			}
			return result;
		}
		set
		{
			if (Microsoft.SharePoint.Utilities.SPUtility.DenyPermMaskGroupIdEnabled())
			{
				Request.SetSiteDenyPermMaskGroupId(Url, value, bNoAdminCheck: false);
				m_maskDenyPermissionsGroupId = value;
				m_maskDenyPermissionsGroupIdInited = true;
			}
			else
			{
				ULS.SendTraceTag(4741266u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "DenyPermMaskGroupId is not enabled, nothing goes to the database.");
			}
		}
	}

	/// <summary>Gets the date and time on which use of the site collection was confirmed for automatic deletion.</summary>
	/// <returns>A System.DateTime object that indicates when use was confirmed.</returns>
	public DateTime CertificationDate
	{
		get
		{
			if (!m_bDWInited)
			{
				Request.GetDeadWebInfo(Url, out m_dtDWCertification, out m_nDWNotificationCount);
				m_bDWInited = true;
			}
			return m_dtDWCertification;
		}
	}

	/// <summary>Gets the number of notifications that have been sent about Web sites within the site collection that are out of use.</summary>
	/// <returns>A 16-bit integer that indicates the number of notifications.</returns>
	public short DeadWebNotificationCount
	{
		get
		{
			if (!m_bDWInited)
			{
				Request.GetDeadWebInfo(Url, out m_dtDWCertification, out m_nDWNotificationCount);
				m_bDWInited = true;
			}
			return m_nDWNotificationCount;
		}
	}

	/// <summary>Gets the collection of recycle bin items for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPRecycleBinItemCollection" /> object that represents the recycle bin items.</returns>
	[ClientCallable]
	public SPRecycleBinItemCollection RecycleBin => new SPRecycleBinItemCollection(this, SPRecycleBinType.SiteRecycleBin);

	/// <summary>Gets the change token that will be used to log the next change to the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that represents the change token.</returns>
	[ClientCallable]
	public SPChangeToken CurrentChangeToken => new SPChangeToken(this);

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Workflow.SPWorkflowManager" /> object that is associated with the site collection, enabling you to centrally control the workflow templates and instances across the site collection.  </summary>
	/// <returns>The SPWorkflowManager object that is associated with the site collection.</returns>
	public SPWorkflowManager WorkflowManager => SPGlobal.WorkflowManager;

	internal SPIisSettings IisSettings => WebApplication.GetIisSettingsWithFallback(m_Zone);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPFeatureDefinitionCollection" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPFeatureDefinitionCollection FeatureDefinitions
	{
		get
		{
			if (null == m_SiteFeatureDefinitionProvider)
			{
				m_SiteFeatureDefinitionProvider = new SPSiteFeatureDefinitionProvider(this);
			}
			return m_SiteFeatureDefinitionProvider.FeatureDefinitions;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPUserSolutionCollection" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPUserSolutionCollection Solutions
	{
		get
		{
			if (m_SiteSolutions == null)
			{
				m_SiteSolutions = new SPUserSolutionCollection(this);
			}
			return m_SiteSolutions;
		}
	}

	internal SPAppRuntimeMetadataCollection AppRuntimeMetadataCollection
	{
		get
		{
			if (m_appRuntimeMetadataCollection == null)
			{
				m_appRuntimeMetadataCollection = new SPAppRuntimeMetadataCollection(this);
			}
			return m_appRuntimeMetadataCollection;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPEventReceiverDefinitionCollection" />.</returns>
	[ClientCallable]
	public SPEventReceiverDefinitionCollection EventReceivers
	{
		get
		{
			if (m_eventReceivers == null)
			{
				m_eventReceivers = new SPEventReceiverDefinitionCollection(this);
			}
			return m_eventReceivers;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPAdministrationSiteType AdministrationSiteType
	{
		get
		{
			SPAdministrationSiteType result = SPAdministrationSiteType.None;
			if ((Flags & BitField.tenantAdministrationSite) != 0)
			{
				result = SPAdministrationSiteType.TenantAdministration;
			}
			return result;
		}
		set
		{
			if (!WebApplication.Farm.CurrentUserIsAdministrator(allowContentApplicationAccess: true))
			{
				throw new UnauthorizedAccessException();
			}
			ULS.SendTraceTag(1681273908u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting the administration site type to '{0}' for site url '{1}'", value.ToString(), Url);
			BitField bitFlags = ~BitField.Invalid;
			if (SPAdministrationSiteType.TenantAdministration == value)
			{
				bitFlags = BitField.tenantAdministrationSite;
				if (SiteSubscription != null)
				{
					SPTenantAdmin.SetTenantAdministrationSiteId(SiteSubscription, ID);
				}
			}
			else if ((Flags & BitField.tenantAdministrationSite) != 0 && SiteSubscription != null)
			{
				SPTenantAdmin.RemoveTenantAdministrationSiteId(SiteSubscription);
			}
			SaveFlags(bitFlags, BitField.tenantAdministrationSite);
			m_bitField = BitField.Invalid;
		}
	}

	internal string AppSiteDomainPrefix => m_appSiteDomainPrefix;

	internal string SiteSubscriptionName => m_subscriptionName;

	internal bool AppWebRequest => m_bIsAppWebRequest;

	[ClientCallableProperty(Name = "MaxItemsPerThrottledOperation", RESTfulPropertyType = typeof(int))]
	internal uint MaxItemsPerThrottledOperation_Client => WebApplication.MaxItemsPerThrottledOperation;

	[ClientCallable]
	public bool AllowDesigner
	{
		get
		{
			if (WebApplication != null && !WebApplication.AllowDesigner)
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowDesigner"))
			{
				if (!(WebApplication == null))
				{
					return WebApplication.AllowDesigner;
				}
				return true;
			}
			return properties["AllowDesigner"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages)))
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowDesigner)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowDesigner"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable]
	public bool AllowRevertFromTemplate
	{
		get
		{
			if (WebApplication != null && !WebApplication.AllowRevertFromTemplate)
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowRevertFromTemplate"))
			{
				return false;
			}
			return properties["AllowRevertFromTemplate"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && !RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowRevertFromTemplate)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowRevertFromTemplate"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable]
	public bool AllowMasterPageEditing
	{
		get
		{
			if (WebApplication != null && !WebApplication.AllowMasterPageEditing)
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowMasterPageEditing"))
			{
				return false;
			}
			return properties["AllowMasterPageEditing"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.AddAndCustomizePages)))
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowMasterPageEditing)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowMasterPageEditing"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable(Name = "ShowUrlStructure")]
	public bool ShowURLStructure
	{
		get
		{
			if (WebApplication != null && !WebApplication.ShowURLStructure)
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("ShowURLStructure"))
			{
				return false;
			}
			return properties["ShowURLStructure"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && !RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.ShowURLStructure)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["ShowURLStructure"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable]
	public string RequiredDesignerVersion
	{
		get
		{
			string result = "15.0.0.0";
			if (WebApplication != null)
			{
				result = WebApplication.RequiredDesignerVersion;
			}
			return result;
		}
	}

	[ClientCallable]
	public bool AllowCreateDeclarativeWorkflow
	{
		get
		{
			if ((WebApplication != null && !WebApplication.AllowCreateDeclarativeWorkflow) || !SPWorkflowManager.IsEnabled(this))
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowCreateDeclarativeWorkflow"))
			{
				if (WebApplication == null || WebApplication.AllowCreateDeclarativeWorkflow)
				{
					return SPWorkflowManager.IsEnabled(this);
				}
				return false;
			}
			return properties["AllowCreateDeclarativeWorkflow"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.ManageLists)))
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowCreateDeclarativeWorkflow || !SPWorkflowManager.IsEnabled(this))
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowCreateDeclarativeWorkflow"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable]
	public bool AllowSavePublishDeclarativeWorkflow
	{
		get
		{
			if ((WebApplication != null && !WebApplication.AllowSavePublishDeclarativeWorkflow) || !SPWorkflowManager.IsEnabled(this))
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowSavePublishDeclarativeWorkflow"))
			{
				if (WebApplication == null || WebApplication.AllowSavePublishDeclarativeWorkflow)
				{
					return SPWorkflowManager.IsEnabled(this);
				}
				return false;
			}
			return properties["AllowSavePublishDeclarativeWorkflow"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.ManageLists)))
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowSavePublishDeclarativeWorkflow || !SPWorkflowManager.IsEnabled(this))
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowSavePublishDeclarativeWorkflow"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[ClientCallable]
	public bool AllowSaveDeclarativeWorkflowAsTemplate
	{
		get
		{
			if ((WebApplication != null && !WebApplication.AllowSaveDeclarativeWorkflowAsTemplate) || !SPWorkflowManager.IsEnabled(this))
			{
				return false;
			}
			if (!RootWeb.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				return false;
			}
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("AllowSaveDeclarativeWorkflowAsTemplate"))
			{
				if (WebApplication == null || WebApplication.AllowSaveDeclarativeWorkflowAsTemplate)
				{
					return SPWorkflowManager.IsEnabled(this);
				}
				return false;
			}
			return properties["AllowSaveDeclarativeWorkflowAsTemplate"] == "1";
		}
		set
		{
			if (RootWeb.CurrentUser != null && (!RootWeb.CurrentUser.IsSiteAdmin || !RootWeb.DoesUserHavePermissions(SPBasePermissions.ManageLists)))
			{
				throw new UnauthorizedAccessException();
			}
			if (!WebApplication.AllowSaveDeclarativeWorkflowAsTemplate || !SPWorkflowManager.IsEnabled(this))
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["AllowSaveDeclarativeWorkflowAsTemplate"] = (value ? "1" : "0");
			RootWeb.Properties.Update();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public string OutgoingEmailAddress
	{
		get
		{
			SPPropertyBag properties = RootWeb.Properties;
			if (!properties.ContainsKey("vti_outgoingemailid"))
			{
				if (WebApplication != null)
				{
					return WebApplication.OutboundMailSenderAddress;
				}
				return string.Empty;
			}
			return properties["vti_outgoingemailid"];
		}
		set
		{
			if (RootWeb.CurrentUser != null && !RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			SPPropertyBag properties = RootWeb.Properties;
			properties["vti_outgoingemailid"] = value;
			RootWeb.Properties.Update();
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool UserDefinedWorkflowsEnabled
	{
		get
		{
			if (WebApplication == null || !WebApplication.UserDefinedWorkflowsEnabled)
			{
				return false;
			}
			return (Flags & BitField.userDefinedWorkflowsDisabled) == 0;
		}
		set
		{
			if (!WebApplication.Farm.CurrentUserIsAdministrator())
			{
				throw new UnauthorizedAccessException();
			}
			SaveFlags((!value) ? BitField.userDefinedWorkflowsDisabled : (~BitField.Invalid), BitField.userDefinedWorkflowsDisabled);
		}
	}

	internal bool ClientObjectModelRequiresUseRemoteAPIsPermission => (Flags & BitField.clientObjectModelBypassUseRemoteAPIsPermission) == 0;

	internal SPManager UpgradeManager => SPManager.Instance;

	internal Dictionary<Guid, Version> UpgradeVersionsCache
	{
		get
		{
			if (m_UpgradeVersionsCache == null)
			{
				m_UpgradeVersionsCache = new Dictionary<Guid, Version>();
			}
			return m_UpgradeVersionsCache;
		}
	}

	[ClientCallableProperty(ExcludeFromDefaultRetrieve = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual bool CanUpgrade
	{
		get
		{
			if (!m_CanUpgrade.HasValue)
			{
				m_CanUpgrade = UpgradeManager.CanUpgrade(this);
			}
			else
			{
				UpgradeManager.Log.VerboseTag(2453952u, string.Format(CultureInfo.InvariantCulture, "Using cached [{0}] CanUpgrade value: {1}.", new object[2] { this, m_CanUpgrade }));
			}
			return m_CanUpgrade.Value;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual bool NeedsUpgrade
	{
		get
		{
			if (!m_NeedsUpgrade.HasValue)
			{
				m_NeedsUpgrade = NeedsUpgradeByType(UpgradeManager.Session.V2VSiteUpgrade, recursive: false);
			}
			else
			{
				UpgradeManager.Log.VerboseTag(2453953u, string.Format(CultureInfo.InvariantCulture, "Using cached [{0}] NeedsUpgrade value: {1}.", new object[2] { this, m_NeedsUpgrade }));
			}
			return m_NeedsUpgrade.Value;
		}
		set
		{
			if (!value)
			{
				NeedsUpgradeFalse();
			}
			else
			{
				m_NeedsUpgrade = true;
			}
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public virtual SPUpgradeContext UpgradeContext
	{
		get
		{
			if (m_UpgradeContext == null)
			{
				m_UpgradeContext = new SPUpgradeContext();
			}
			return m_UpgradeContext;
		}
	}

	[SubsetCallableIncludeInternalMember]
	internal static void RegisterCallContextUserCodeToken(byte[] userCodeToken)
	{
		if (!SPProxyThreadEnabler.InProxyCall)
		{
			throw new InvalidOperationException();
		}
		SPThreadContext.Set("SPUSERCODETOKEN_KEY", userCodeToken);
		ULS.SendTraceTag(1684484965u, ULSCat.msoulscat_WSS_UserCode, ULSTraceLevel.Verbose, "RegisterCallContextUserCodeToken Key={0}, Length={1}", SPCallContextId.Current, userCodeToken.Length);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	private void SPSiteConstructor(SPFarm farm, Guid applicationId, Guid contentDatabaseId, Guid siteId, Guid siteSubscriptionId, SPUrlZone zone, Uri requestUri, string serverRelativeUrl, bool hostHeaderIsSiteName, SPUserToken userToken, bool appWebRequest, string appHostHeaderRedirectDomain, string appSiteDomainPrefix, string subscriptionName, string appSiteDomainId, Uri primaryUri)
	{
		m_ApplicationId = applicationId;
		m_ConfigurationDatabase = farm.ConfigurationDatabase;
		m_ContentDatabaseId = contentDatabaseId;
		m_gSiteId = siteId;
		if (Guid.Empty != siteSubscriptionId)
		{
			m_Subscription = new SPSiteSubscription(null, siteSubscriptionId, farm, zone);
		}
		m_Zone = zone;
		m_HostHeaderIsSiteName = hostHeaderIsSiteName;
		m_AppHostHeaderRedirectDomain = appHostHeaderRedirectDomain;
		m_OriginalUri = requestUri;
		m_PrimaryUri = primaryUri;
		m_strServerRelativeUrl = serverRelativeUrl;
		m_bIsAppWebRequest = appWebRequest;
		m_appSiteDomainPrefix = appSiteDomainPrefix;
		m_subscriptionName = subscriptionName;
		m_appSiteDomainId = appSiteDomainId;
		if (SPSecurity.ImpersonatingSelf && userToken == null)
		{
			m_bAdministratorOperationMode = SPSecurity.ProcessIdIsGlobalAdmin;
		}
		if (userToken != null && userToken.IsSystemAccount)
		{
			ULS.SendTraceTag(8722395u, ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Medium, "SPSite as SystemAccount: {0}", Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Auth, ULSTraceLevel.Verbose));
		}
		m_bImpersonatingSelfAtCreation = SPSecurity.ImpersonatingSelf;
		SPUserToken sPUserToken = userToken;
		if (SPProxyThreadEnabler.InProxyCall)
		{
			if (m_bImpersonatingSelfAtCreation)
			{
				m_bSiteInProxyCreatedAsAnotherUser = true;
			}
			else
			{
				SPUserCodeToken userCodeToken = SPSecurity.GetUserCodeToken();
				if (userToken == null)
				{
					if (siteId != userCodeToken.SiteId)
					{
						SPSiteCache.InvalidateCacheEntry(requestUri, siteId);
						using (SPSite sPSite = new SPSite(SPFarm.Local, requestUri, contextSite: true, new SPUserToken(null)))
						{
							siteId = sPSite.SiteId;
						}
						if (siteId != userCodeToken.SiteId)
						{
							throw new ArgumentOutOfRangeException(SPResource.GetString("CannotCreateDifferentSPSite"));
						}
						m_gSiteId = siteId;
					}
					sPUserToken = userCodeToken.UserToken;
				}
				else if (userCodeToken == null || siteId != userCodeToken.SiteId || (userToken.BinaryToken != null && !userToken.CompareUser(userCodeToken.UserToken)))
				{
					m_bSiteInProxyCreatedAsAnotherUser = true;
				}
			}
		}
		if (sPUserToken != null)
		{
			byte[] token = SPUserToken.AttachAppPrincipalToken(sPUserToken.BinaryToken, SPSecurity.CurrentAppPrincipalToken, SPSecurity.CurrentAppPrincipalTokenSuppressed);
			sPUserToken = new SPUserToken(token);
			CopyUserToken(sPUserToken);
		}
		else if (!m_bIsContextSite)
		{
			InitUserToken(null);
		}
		if (m_UserToken != null)
		{
			m_appPrincipalToken = SPUserToken.GetAppPrincipalToken(m_UserToken);
		}
		if (m_appPrincipalToken == null)
		{
			m_appPrincipalToken = SPSecurity.CurrentAppPrincipalToken;
		}
		if (!m_bAdministratorOperationMode)
		{
			SPRequestContext.RegisterSite(this);
		}
		m_strServerRelativeUrl = m_strServerRelativeUrl.Trim();
	}

	internal static void LookupSiteInfo(SPFarm farm, bool contextSite, bool swapSchemeForPathBasedSites, ref Uri requestUri, out bool lookupRequiredContext, out Guid applicationId, out Guid contentDatabaseId, out Guid siteId, out Guid siteSubscriptionId, out SPUrlZone zone, out string serverRelativeUrl, out bool hostHeaderIsSiteName, out bool appWebRequest, out string appHostHeaderRedirectDomain, out string appSiteDomainPrefix, out string subscriptionName, out string appSiteDomainId, out Uri primaryUri)
	{
		if (farm == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", requestUri.OriginalString));
		}
		if (!requestUri.IsAbsoluteUri || (requestUri.Scheme != Uri.UriSchemeHttp && requestUri.Scheme != Uri.UriSchemeHttps))
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", requestUri.OriginalString));
		}
		appSiteDomainPrefix = null;
		subscriptionName = null;
		appSiteDomainId = null;
		appHostHeaderRedirectDomain = null;
		ULS.SendTraceTag(913586274u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Looking up {0} site {1} in the farm {2}", contextSite ? "context " : string.Empty, requestUri.OriginalString, farm.Name);
		SPAlternateUrl alternateUrl;
		ISPSiteLookupInfo hostHeaderSiteInfo;
		SPWebApplication sPWebApplication = SPWebApplication.Lookup(farm, requestUri, swapSchemeForPathBasedSites, contextSite, out alternateUrl, out hostHeaderSiteInfo, out lookupRequiredContext);
		if (sPWebApplication == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", requestUri.OriginalString));
		}
		if (hostHeaderSiteInfo != null)
		{
			ULS.SendTraceTag(913586275u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Site lookup found the host header site {0}.", requestUri.OriginalString);
			SPHostHeaderSiteUri.GetSchemeHostHeaderZoneForSiteCreation(farm, sPWebApplication, hostHeaderSiteInfo, requestUri, out var scheme, out var hostHeader, out zone);
			Uri uri = new Uri(GetHostHeaderUrlFromLookupKey(scheme, hostHeader), requestUri.PathAndQuery);
			SPAppSiteLookupInfoRequestContainer sPAppSiteLookupInfoRequestContainer = hostHeaderSiteInfo as SPAppSiteLookupInfoRequestContainer;
			SPSiteMultiUrlLookupInfo multiUrlLookupInfoForHostHeaderSite = SPSiteCache.GetMultiUrlLookupInfoForHostHeaderSite(requestUri, farm);
			if (contextSite)
			{
				SPAlternateUrl.SetContextUri(uri);
			}
			if (sPAppSiteLookupInfoRequestContainer != null)
			{
				SPSiteLookupInfo containedSiteInfo = sPAppSiteLookupInfoRequestContainer.ContainedSiteInfo;
				Uri uri2 = (containedSiteInfo.HostHeaderIsSiteName ? new Uri(scheme + Uri.SchemeDelimiter + multiUrlLookupInfoForHostHeaderSite.SiteUrl) : ((!(SPWebService.ContentService != null) || SPWebService.ContentService.SupportMultipleAppDomains) ? new Uri(sPWebApplication.GetResponseUri(zone, containedSiteInfo.Path), "") : new Uri(sPWebApplication.GetResponseUri(SPUrlZone.Default, containedSiteInfo.Path), "")));
				appHostHeaderRedirectDomain = uri2.Scheme + Uri.SchemeDelimiter + uri2.Authority;
			}
			applicationId = hostHeaderSiteInfo.ApplicationId;
			contentDatabaseId = hostHeaderSiteInfo.DatabaseId;
			siteId = hostHeaderSiteInfo.SiteId;
			siteSubscriptionId = hostHeaderSiteInfo.SiteSubscriptionId;
			if (SPWebService.ContentService != null && !SPWebService.ContentService.SupportMultipleAppDomains)
			{
				zone = multiUrlLookupInfoForHostHeaderSite?.Zone ?? SPUrlZone.Default;
			}
			requestUri = uri;
			serverRelativeUrl = GetHostHeaderRelativeUrlFromLookupKey(hostHeaderSiteInfo.Path);
			hostHeaderIsSiteName = hostHeaderSiteInfo.HostHeaderIsSiteName;
			subscriptionName = hostHeaderSiteInfo.SubscriptionName;
			appWebRequest = null != sPAppSiteLookupInfoRequestContainer;
			appSiteDomainId = ((multiUrlLookupInfoForHostHeaderSite != null) ? multiUrlLookupInfoForHostHeaderSite.AppSiteDomainId : hostHeaderSiteInfo.AppSiteDomainId);
			appSiteDomainPrefix = Microsoft.SharePoint.Utilities.SPUtility.BuildAppSiteDomainPrefix(subscriptionName, appSiteDomainId);
			if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && !hostHeaderIsSiteName)
			{
				primaryUri = new Uri(sPWebApplication.GetResponseUri(SPUrlZone.Default).Scheme + Uri.SchemeDelimiter + hostHeaderSiteInfo.Path);
			}
			else
			{
				primaryUri = new Uri(SPHostHeaderSiteUri.GetSchemeString(hostHeaderSiteInfo.HostHeaderSiteUriScheme) + Uri.SchemeDelimiter + hostHeaderSiteInfo.Path);
			}
			return;
		}
		ULS.SendTraceTag(913586276u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Looking up the additional information about the typical site {0}.", requestUri.OriginalString);
		if (lookupRequiredContext)
		{
			ULS.SendTraceTag(913586277u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "The lookup of site {0} fell back on the http context.  Alternate access mapping will be skipped.", requestUri.OriginalString);
			zone = SPUrlZone.Default;
		}
		else
		{
			ULS.SendTraceTag(913586278u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Site lookup is replacing {0} with the alternate access url {1}.", requestUri.OriginalString, alternateUrl.IncomingUrl);
			requestUri = sPWebApplication.Farm.AlternateUrlCollections.RebaseUriWithAlternateUriCore(requestUri, alternateUrl, null);
			zone = alternateUrl.UrlZone;
		}
		ULS.SendTraceTag(913586279u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Looking up typical site {0} in web application {1}.", requestUri.OriginalString, sPWebApplication.ToString());
		string redirectUrl = null;
		if (!SPSiteCache.Lookup(requestUri, sPWebApplication, zone, out var result, out serverRelativeUrl, out redirectUrl))
		{
			throw new FileNotFoundException(SPResource.GetString("CannotFindSite", (hostHeaderSiteInfo != null) ? "host header" : string.Empty, requestUri.OriginalString, sPWebApplication.ToString()), redirectUrl);
		}
		ULS.SendTraceTag(913586280u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Found typical site {0} ({1}) in web application {2}.", new object[3]
		{
			serverRelativeUrl,
			result.SiteId.ToString(),
			sPWebApplication.ToString()
		}));
		applicationId = sPWebApplication.Id;
		contentDatabaseId = result.DatabaseId;
		siteId = result.SiteId;
		siteSubscriptionId = result.SiteSubscriptionId;
		hostHeaderIsSiteName = false;
		appWebRequest = false;
		appSiteDomainPrefix = ((ISPSiteLookupInfo)result).AppSiteDomainPrefix;
		subscriptionName = ((ISPSiteLookupInfo)result).SubscriptionName;
		appSiteDomainId = ((ISPSiteLookupInfo)result).AppSiteDomainId;
		primaryUri = sPWebApplication.GetResponseUri(SPUrlZone.Default, result.Path);
	}

	internal SPSite(SPFarm farm, Uri requestUri, bool contextSite, bool swapSchemeForPathBasedSites, SPUserToken userToken)
	{
		string appHostHeaderRedirectDomain = null;
		string appSiteDomainPrefix = null;
		string subscriptionName = null;
		string appSiteDomainId = null;
		m_bIsContextSite = contextSite;
		LookupSiteInfo(farm, contextSite, swapSchemeForPathBasedSites, ref requestUri, out m_LookupRequiredContext, out var applicationId, out var contentDatabaseId, out var siteId, out var siteSubscriptionId, out var zone, out var serverRelativeUrl, out var hostHeaderIsSiteName, out var appWebRequest, out appHostHeaderRedirectDomain, out appSiteDomainPrefix, out subscriptionName, out appSiteDomainId, out var primaryUri);
		SPSiteConstructor(farm, applicationId, contentDatabaseId, siteId, siteSubscriptionId, zone, requestUri, serverRelativeUrl, hostHeaderIsSiteName, userToken, appWebRequest, appHostHeaderRedirectDomain, appSiteDomainPrefix, subscriptionName, appSiteDomainId, primaryUri);
	}

	private SPSite(Guid id, SPFarm farm, SPUrlZone zone, SPUserToken userToken)
	{
		if (farm == null)
		{
			throw new FileNotFoundException(SPResource.GetString("CannotFindSiteByGuid", id.ToString()));
		}
		SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(id, farm);
		if (sPSiteLookupInfo == null)
		{
			throw new FileNotFoundException(SPResource.GetString("CannotFindSiteByGuid", id.ToString()));
		}
		string text = sPSiteLookupInfo.Path;
		string appHostHeaderRedirectDomain = null;
		SPWebApplication sPWebApplication = (SPWebApplication)farm.GetObject(sPSiteLookupInfo.ApplicationId);
		if (sPWebApplication == null)
		{
			SPSiteCache.ClearLookupIdCacheEntry(id);
			sPSiteLookupInfo = SPSiteCache.LookupById(id, farm);
			if (sPSiteLookupInfo == null)
			{
				throw new FileNotFoundException(SPResource.GetString("CannotFindSiteByGuid", id.ToString()));
			}
			sPWebApplication = (SPWebApplication)farm.GetObject(sPSiteLookupInfo.ApplicationId);
			if (sPWebApplication == null)
			{
				throw new FileNotFoundException(SPResource.GetString("CannotFindSiteByGuid", id.ToString()));
			}
		}
		Uri uri;
		Uri uri2;
		if (sPSiteLookupInfo.HostHeaderIsSiteName)
		{
			ULS.SendTraceTag(913586281u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Site lookup by id found the host header site {0}.", new object[1] { text }));
			text = GetHostHeaderRelativeUrlFromLookupKey(sPSiteLookupInfo.Path);
			uri = GetHostHeaderUrlFromLookupKey(SPHostHeaderSiteUri.GetSchemeStringFromSiteInfo(sPWebApplication, sPSiteLookupInfo), sPSiteLookupInfo.Path);
			uri2 = null;
			if (zone != SPUrlZone.Default)
			{
				VerifyMultiUrlMode();
				uri2 = SPAlternateUrl.GetHostNamedSiteUrl(id, zone, farm);
			}
			if (uri2 == null)
			{
				uri2 = uri;
			}
		}
		else
		{
			ULS.SendTraceTag(913586282u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Site lookup by id found the typical site {0}.", new object[1] { text }));
			uri2 = sPWebApplication.GetResponseUri(zone, sPSiteLookupInfo.Path);
			uri = sPWebApplication.GetResponseUri(SPUrlZone.Default, sPSiteLookupInfo.Path);
		}
		SPSiteConstructor(farm, sPSiteLookupInfo.ApplicationId, sPSiteLookupInfo.DatabaseId, id, sPSiteLookupInfo.SiteSubscriptionId, zone, uri2, text, sPSiteLookupInfo.HostHeaderIsSiteName, userToken, appWebRequest: false, appHostHeaderRedirectDomain, ((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainPrefix, ((ISPSiteLookupInfo)sPSiteLookupInfo).SubscriptionName, ((ISPSiteLookupInfo)sPSiteLookupInfo).AppSiteDomainId, uri);
	}

	internal SPSite(SPFarm farm, Uri requestUri, bool contextSite)
		: this(farm, requestUri, contextSite, swapSchemeForPathBasedSites: false, SPSecurity.GetDefaultUserToken())
	{
	}

	internal SPSite(SPFarm farm, Uri requestUri, bool contextSite, bool swapSchemeForPathBasedSites)
		: this(farm, requestUri, contextSite, swapSchemeForPathBasedSites, SPSecurity.GetDefaultUserToken())
	{
	}

	internal SPSite(SPFarm farm, Uri requestUri, bool contextSite, SPUserToken userToken)
		: this(farm, requestUri, contextSite, swapSchemeForPathBasedSites: false, userToken)
	{
	}

	internal SPSite(SPContentDatabase contentDatabase, Uri requestUri, bool isHostHeader)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		if (contentDatabase.IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
		m_ContentDatabase = contentDatabase;
		m_WebApplication = contentDatabase.WebApplication;
		string empty = string.Empty;
		empty = (isHostHeader ? (requestUri.Host + HttpUtility.UrlDecode(requestUri.AbsolutePath)) : HttpUtility.UrlDecode(requestUri.AbsolutePath));
		Guid guid = SPUnattachedDatabaseUtility.LookupIdContentDatabase(contentDatabase, empty);
		if (isHostHeader)
		{
			empty = HttpUtility.UrlDecode(requestUri.AbsolutePath);
		}
		string subscriptionName = null;
		string appSiteDomainId = null;
		string appSiteDomainPrefix = null;
		contentDatabase.GetAppSiteDomainPrefix(guid, out subscriptionName, out appSiteDomainId);
		if (!string.IsNullOrEmpty(subscriptionName) && !string.IsNullOrEmpty(appSiteDomainId))
		{
			appSiteDomainPrefix = Microsoft.SharePoint.Utilities.SPUtility.BuildAppSiteDomainPrefix(subscriptionName, appSiteDomainId);
		}
		ULS.SendTraceTag(4498048u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "App site domain prefix from unattached content db retrieved as: Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", guid, requestUri.ToString(), string.IsNullOrEmpty(subscriptionName) ? "<none>" : subscriptionName, string.IsNullOrEmpty(appSiteDomainId) ? "<none>" : appSiteDomainId);
		SPSiteConstructor(contentDatabase.Farm, m_WebApplication.Id, contentDatabase.Id, guid, Guid.Empty, SPUrlZone.Default, requestUri, empty, isHostHeader, SPSecurity.GetDefaultUserToken(), appWebRequest: false, null, appSiteDomainPrefix, subscriptionName, appSiteDomainId, requestUri);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified absolute URL.</summary>
	/// <param name="requestUrl">A string that specifies the absolute URL for the site collection.</param>
	public SPSite(string requestUrl)
		: this(SPFarm.Local, new Uri(requestUrl), contextSite: false, SPSecurity.GetDefaultUserToken())
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified absolute URL and user token.</summary>
	/// <param name="requestUrl">A string that specifies the absolute URL for the site collection.</param>
	/// <param name="userToken">An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the user token.</param>
	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite(string requestUrl, SPUserToken userToken)
		: this(SPFarm.Local, new Uri(requestUrl), contextSite: false, userToken)
	{
	}

	internal SPSite(Guid id, SPFarm farm, SPUrlZone zone)
		: this(id, farm, zone, SPSecurity.GetDefaultUserToken())
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified GUID for a site collection.</summary>
	/// <param name="id">A System.Guid object that specifies the site collection. If no site collection is found with the specified GUID, this constructor throws a File Not Found exception.</param>
	public SPSite(Guid id)
		: this(id, SPFarm.Local, SPUrlZone.Default, SPSecurity.GetDefaultUserToken())
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified site collection GUID and URL zone.</summary>
	/// <param name="id">A GUID that specifies the site collection.</param>
	/// <param name="zone">An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the URL zone.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite(Guid id, SPUrlZone zone)
		: this(id, SPFarm.Local, zone, SPSecurity.GetDefaultUserToken())
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified site collection GUID and user token.</summary>
	/// <param name="id">A GUID that specifies the site collection.</param>
	/// <param name="userToken">An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the user token.</param>
	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite(Guid id, SPUserToken userToken)
		: this(id, SPUrlZone.Default, userToken)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSite" /> class based on the specified site collection GUID, URL zone, and user token.</summary>
	/// <param name="id">A GUID that specifies the site collection.</param>
	/// <param name="zone">An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the URL zone.</param>
	/// <param name="userToken">An <see cref="T:Microsoft.SharePoint.SPUserToken" /> object that represents the user token.</param>
	[SharePointPermission(SecurityAction.Demand, Impersonate = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite(Guid id, SPUrlZone zone, SPUserToken userToken)
		: this(id, SPFarm.Local, zone, userToken)
	{
	}

	private void InitSite()
	{
		if (!m_bInited)
		{
			bool pfIsEvalSite = false;
			Guid pgSourceSiteId = Guid.Empty;
			Guid pgEvalSiteId = Guid.Empty;
			long pllSiteFlags = -1L;
			DateTime pdtExpirationDate = DateTime.MaxValue;
			DateTime pdtReminderDate = DateTime.MinValue;
			SPRequest request = Request;
			ULS.ShipAssertTag(6895834u, ULSCat.msoulscat_WSS_Topology, request != null, "request must not be null");
			request.OpenSite(DefaultPageUrl, bGetUrlOnly: false, out m_strServerRelativeUrl, out m_gSiteId, out m_OwnerID, out m_nSecondaryContactID, out m_dtLastContentChange, out m_dtLastSecurityChange, out var plSchemaMajorVersion, out var plSchemaMinorVersion, out var plSchemaBuildVersion, out var plSchemaRevisionVersion, out pfIsEvalSite, out pgSourceSiteId, out pdtExpirationDate, out pgEvalSiteId, out var plUpgradeFlags, out pdtReminderDate, out m_DiskQuota, out m_DiskUsed, out m_DiskWarning, out m_rootWebTemplateId, out m_subSettingsCacheFlags, out pllSiteFlags);
			m_siteFlags2 = (SiteFlags2Field)pllSiteFlags;
			InitSiteUpgradeProperties(plUpgradeFlags, pfIsEvalSite, pgSourceSiteId, pdtExpirationDate, pgEvalSiteId, plSchemaMajorVersion, plSchemaMinorVersion, plSchemaBuildVersion, plSchemaRevisionVersion, pdtReminderDate);
			m_bInited = true;
			m_bQuotaPropertiesInited = true;
		}
	}

	internal void UpdateGridViewToDataView()
	{
		SqlCommand sqlCommand = null;
		SqlSession sqlSession = SqlSession;
		try
		{
			sqlCommand = new SqlCommand("proc_UpdateGridViewToDataViewForSite");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.AddWithValue("@SiteId", ID);
			sqlCommand.Parameters.AddWithValue("@DataViewId", new Guid("a6524906-3fd2-ee4e-23ee-252d3c6e0dc9"));
			sqlCommand.Parameters.AddWithValue("@ListViewId", new Guid("05d0fd94-372a-5ee7-b480-ccb8f9cd2c23"));
			sqlCommand.Parameters.AddWithValue("@ListViewId14", new Guid("baf5274e-a800-8dc3-96d0-0003d9405663"));
			sqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1454981u, ULSCat.msoulscat_WSS_FeaturesInfrastructure, ULSTraceLevel.High, "{0}", ex.ToString());
			throw;
		}
		finally
		{
			sqlCommand.Dispose();
		}
	}

	internal static SPSite TryGetSiteById(Guid siteId)
	{
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(siteId);
			_ = sPSite.Flags;
			return sPSite;
		}
		catch (FileNotFoundException)
		{
			sPSite?.Dispose();
			return null;
		}
		catch (DirectoryNotFoundException)
		{
			sPSite?.Dispose();
			return null;
		}
	}

	internal void CheckImpersonationState()
	{
		if (SPProxyThreadEnabler.InProxyCall)
		{
			if (m_bSiteInProxyCreatedAsAnotherUser && !SPSecurity.ImpersonatingSelf && !SPSecurity.RunAsUserInProgress)
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.FixForImpersonationIssue))
				{
					string text = Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected);
					ULS.SendTraceTag(6914848u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Mixed impersonation state exception. Stack: '{0}'.", text);
				}
				throw new SPException(strMixedImpersonationState);
			}
		}
		else if (m_bCheckImpersonationState && !m_bImpersonating && m_bImpersonatingSelfAtCreation && !SPSecurity.ImpersonatingSelf)
		{
			ULS.SendTraceTag(946614639u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}", strMixedImpersonationState);
		}
	}

	private void CopyUserToken(SPUserToken userToken)
	{
		m_bImpersonating = true;
		if (userToken.BinaryToken != null)
		{
			m_UserToken = new byte[userToken.BinaryToken.Length];
			userToken.BinaryToken.CopyTo(m_UserToken, 0);
			if (WebApplication.UseClaimsAuthentication)
			{
				m_UserName = userToken.GetClaimsUserLoginName();
			}
		}
		else
		{
			m_bAsAnonymous = true;
		}
	}

	internal void UpdateTokenForSystemAccount(SPUser user)
	{
		if (!m_bUpdatedToSystemToken && user.ID == 1073741823)
		{
			CopyUserToken(user.UserToken);
			m_bUpdatedToSystemToken = true;
		}
	}

	[SecurityPermission(SecurityAction.Assert, Flags = SecurityPermissionFlag.ControlPrincipal)]
	internal void InitUserToken(SPRequest request)
	{
		if (m_UserToken != null)
		{
			return;
		}
		SPAppPrincipalToken currentAppPrincipalToken = SPSecurity.CurrentAppPrincipalToken;
		bool currentAppPrincipalTokenSuppressed = SPSecurity.CurrentAppPrincipalTokenSuppressed;
		if (SPSecurity.ApplicationPrincipal != null)
		{
			m_UserToken = SPUserToken.AttachAppPrincipalToken(SPSecurity.ApplicationPrincipal.DelegatedUserToken.BinaryToken, currentAppPrincipalToken, currentAppPrincipalTokenSuppressed);
			return;
		}
		IIdentity currentUserIdentity = SPUtilityInternal.CurrentUserIdentity;
		bool isAuthenticated = currentUserIdentity.IsAuthenticated;
		SPGuestUserContext sPGuestUserContext = null;
		if (!isAuthenticated)
		{
			SPGuestUserContextProperty withoutCreating = SPThreadContext.GetWithoutCreating<SPGuestUserContextProperty>();
			if (withoutCreating != null && withoutCreating.GuestUserContext != null && withoutCreating.GuestUserContext.IsAuthenticated)
			{
				sPGuestUserContext = withoutCreating.GuestUserContext;
			}
			if (sPGuestUserContext == null)
			{
				m_bAsAnonymous = true;
				return;
			}
		}
		bool flag = currentUserIdentity is WindowsIdentity;
		IClaimsIdentity claimsIdentity = null;
		bool flag2 = false;
		if (flag)
		{
			WindowsIdentity current = WindowsIdentity.GetCurrent(ifImpersonating: true);
			if (current == null)
			{
				flag2 = true;
			}
			else
			{
				current.Dispose();
			}
		}
		string bstrAppPrincipal = null;
		bool bIsHostHeaderAppPrincipal = false;
		string bstrAppPerms = null;
		if (currentAppPrincipalToken != null)
		{
			bstrAppPrincipal = currentAppPrincipalToken.Name;
			bIsHostHeaderAppPrincipal = currentAppPrincipalToken.IsHostHeaderAppPrincipal;
			bstrAppPerms = currentAppPrincipalToken.AppPrincipalPerms;
		}
		if (flag && flag2)
		{
			try
			{
				using (((WindowsIdentity)currentUserIdentity).Impersonate())
				{
					if (!WebApplication.UseClaimsAuthentication)
					{
						if (request == null)
						{
							using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
							{
								m_UserToken = sPRequestAny.Request.GetTokenOfCurrentUser(flag, null, null, null, 0u, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
								return;
							}
						}
						m_UserToken = request.GetTokenOfCurrentUser(flag, null, null, null, 0u, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
					}
					else
					{
						IClaimsIdentity claimsIdentityFromSecurityToken = SPSecurityContext.GetClaimsIdentityFromSecurityToken(SPSecurityContext.SecurityTokenForLegacyLoginContext(m_OriginalUri));
						m_UserName = SPClaimProviderManager.Local.GetUserIdentifierEncodedClaim(claimsIdentityFromSecurityToken);
						string bstrUserKey = null;
						string[] rolesForUser = SPClaimsAuthRoleProvider.GetRolesForUser(claimsIdentityFromSecurityToken);
						string rolesString = SPSecurity.GetRolesString("c", rolesForUser);
						uint ulRoleCount = (uint)rolesForUser.Length;
						if (SPSecurity.UseMembershipUserKey)
						{
							bstrUserKey = Microsoft.SharePoint.Utilities.SPUtility.GetFullUserKeyFromFullName(m_UserName);
						}
						flag = false;
						if (request == null)
						{
							using (SPRequestAny sPRequestAny2 = SPFarm.RequestAny)
							{
								m_UserToken = sPRequestAny2.Request.GetTokenOfCurrentUser(flag, m_UserName, bstrUserKey, rolesString, ulRoleCount, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
								return;
							}
						}
						m_UserToken = request.GetTokenOfCurrentUser(flag, m_UserName, bstrUserKey, rolesString, ulRoleCount, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
					}
					return;
				}
			}
			catch
			{
				throw;
			}
		}
		if (currentUserIdentity is IClaimsIdentity claimsIdentity2 && !WebApplication.UseClaimsAuthentication && claimsIdentity2.Claims.Exists((Claim c) => SPClaimTypes.Equals(c.ClaimType, "http://schemas.microsoft.com/ws/2008/06/identity/claims/primarysid")))
		{
			m_UserToken = new SPUserToken(claimsIdentity2, m_OriginalUri).BinaryToken;
			m_UserToken = SPUserToken.AttachAppPrincipalToken(m_UserToken, currentAppPrincipalToken, currentAppPrincipalTokenSuppressed);
			return;
		}
		if (sPGuestUserContext != null)
		{
			CopyUserToken(sPGuestUserContext.UserToken);
			return;
		}
		string bstrUserKey2 = null;
		uint roleCount = 0u;
		string bstrRoles = null;
		if (!flag)
		{
			m_UserName = Microsoft.SharePoint.Utilities.SPUtility.FormatAccountName(currentUserIdentity.Name).ToLowerInvariant();
			bstrRoles = SPSecurity.GetRolesForUser(out roleCount);
			if (SPSecurity.UseMembershipUserKey)
			{
				bstrUserKey2 = Microsoft.SharePoint.Utilities.SPUtility.GetFullUserKeyFromLoginName(currentUserIdentity.Name);
			}
		}
		if (request == null)
		{
			using (SPRequestAny sPRequestAny3 = SPFarm.RequestAny)
			{
				m_UserToken = sPRequestAny3.Request.GetTokenOfCurrentUser(flag, m_UserName, bstrUserKey2, bstrRoles, roleCount, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
				return;
			}
		}
		m_UserToken = request.GetTokenOfCurrentUser(flag, m_UserName, bstrUserKey2, bstrRoles, roleCount, bstrAppPrincipal, bIsHostHeaderAppPrincipal, bstrAppPerms);
	}

	internal void PreinitializeServer(SPRequest request)
	{
		ULS.ShipAssertTag(6895835u, ULSCat.msoulscat_WSS_Topology, request != null, "request must not be null");
		ULS.SendTraceTag(6895836u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "pre-initializing server");
		SPContentDatabase contentDatabase = ContentDatabase;
		ULS.ShipAssertTag(6895837u, ULSCat.msoulscat_WSS_Topology, contentDatabase != null, "db must not be null");
		ULS.SendTraceTag(6895838u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "pre-initializing server; validating backwards compatibility");
		contentDatabase.ValidateBackwardsCompatibility();
		Version schemaVersion = contentDatabase.SchemaVersion;
		ULS.ShipAssertTag(6895839u, ULSCat.msoulscat_WSS_Topology, schemaVersion != null, "schemaVersion must not be null");
		int iDatabaseVersionMajor = ((!(schemaVersion == null)) ? schemaVersion.Major : 0);
		int iDatabaseVersionMinor = ((!(schemaVersion == null)) ? schemaVersion.Minor : 0);
		int iDatabaseVersionBuild = ((!(schemaVersion == null)) ? schemaVersion.Build : 0);
		int iDatabaseVersionRevision = ((!(schemaVersion == null)) ? schemaVersion.Revision : 0);
		Version storedProceduresSchemaVersion = contentDatabase.StoredProceduresSchemaVersion;
		ULS.ShipAssertTag(6895840u, ULSCat.msoulscat_WSS_Topology, storedProceduresSchemaVersion != null, "sprocsSchemaVersion must not be null");
		int iSprocsVersionMajor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Major : 0);
		int iSprocsVersionMinor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Minor : 0);
		int iSprocsVersionBuild = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Build : 0);
		int iSprocsVersionRevision = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Revision : 0);
		string bstrAppDomain = string.Empty;
		ULS.SendTraceTag(6895841u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "pre-initializing server; finding app domain info");
		AppManagementService local = AppManagementService.Local;
		if (null != local && !string.IsNullOrEmpty(local.AppDomain))
		{
			bstrAppDomain = local.AppDomain;
		}
		if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && WebApplication.AppDomains != null)
		{
			bstrAppDomain = WebApplication.AppDomains.GetAppDomain(Zone);
		}
		string appWebDomainId = null;
		Microsoft.SharePoint.Utilities.SPUtility.IsAppWebUrl3(m_OriginalUri, ref appWebDomainId);
		ULS.SendTraceTag(6895842u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "pre-initializing server; calling request.PreInitServer");
		request.PreInitServer(DefaultPageUrl, m_strServerRelativeUrl, (int)m_Zone, m_ApplicationId, m_gSiteId, contentDatabase.Id, (SiteSubscription != null) ? SiteSubscription.Id.Id : Guid.Empty, contentDatabase.Server, contentDatabase.Name, contentDatabase.Username, contentDatabase.Password, HostHeaderIsSiteName, AppHostHeaderRedirectDomain, AppWebRequest, bstrAppDomain, appWebDomainId, AppSiteDomainPrefix, iDatabaseVersionMajor, iDatabaseVersionMinor, iDatabaseVersionBuild, iDatabaseVersionRevision, iSprocsVersionMajor, iSprocsVersionMinor, iSprocsVersionBuild, iSprocsVersionRevision);
	}

	internal Guid Copy(string newSiteUrl, bool hostHeaderAsSiteName, SPContentDatabase targetDb, bool preserveSiteId)
	{
		SPSiteCopyParameters sPSiteCopyParameters = new SPSiteCopyParameters();
		sPSiteCopyParameters.NewSiteUrl = newSiteUrl;
		sPSiteCopyParameters.HostHeaderAsSiteName = hostHeaderAsSiteName;
		sPSiteCopyParameters.TargetDb = targetDb;
		if (preserveSiteId)
		{
			sPSiteCopyParameters.NewSiteId = ID;
		}
		return Copy(sPSiteCopyParameters);
	}

	internal Guid Copy(string newSiteUrl, bool hostHeaderAsSiteName, SPContentDatabase targetDb, SPDatabaseSnapshot snapShot)
	{
		SPSiteCopyParameters sPSiteCopyParameters = new SPSiteCopyParameters();
		sPSiteCopyParameters.NewSiteUrl = newSiteUrl;
		sPSiteCopyParameters.HostHeaderAsSiteName = hostHeaderAsSiteName;
		sPSiteCopyParameters.TargetDb = targetDb;
		sPSiteCopyParameters.Snapshot = snapShot;
		return Copy(sPSiteCopyParameters);
	}

	internal Guid Copy(SPSiteCopyParameters param)
	{
		using (new SPMonitoredScope("SPSite Copy", TraceSeverity.Medium))
		{
			if (RootWeb.CurrentUser == null)
			{
				if (!AdministratorOperationMode)
				{
					throw new UnauthorizedAccessException();
				}
			}
			else if (!RootWeb.CurrentUser.IsSiteAdmin)
			{
				throw new UnauthorizedAccessException();
			}
			string siteUrl = param.NewSiteUrl;
			SPSiteCollection.ValidateSiteUrlEx(WebApplication, m_Zone, ref siteUrl, param.HostHeaderAsSiteName, out var fullUri, out var strFullUrl);
			if (!param.CopyingFromSiteMaster)
			{
				bool flag = true;
				try
				{
					using (new SPSite(strFullUrl))
					{
					}
				}
				catch (FileNotFoundException)
				{
					flag = false;
				}
				if (flag)
				{
					throw new InvalidOperationException("Site already exists.");
				}
			}
			if (param.TargetDb == null)
			{
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1622738u, ULSCat.msoulscat_WSS_Topology, "targetDb", typeof(ArgumentNullException));
			}
			SPDatabaseSnapshot sPDatabaseSnapshot = param.Snapshot;
			bool flag2 = false;
			try
			{
				SPContentDatabase dbFrom = ContentDatabase;
				if (sPDatabaseSnapshot == null && !param.IgnoreSnapshot && ContentDatabase.Snapshots.IsSnapshotSupported)
				{
					sPDatabaseSnapshot = ContentDatabase.Snapshots.CreateSnapshot();
					flag2 = true;
				}
				if (sPDatabaseSnapshot != null)
				{
					dbFrom = SPContentDatabase.CreateUnattachedContentDatabase(sPDatabaseSnapshot.ConnectionString);
				}
				SPSiteCollectionCopier sPSiteCollectionCopier = new SPSiteCollectionCopier(dbFrom, param.TargetDb, this, param.CopyingFromSiteMaster);
				param.NewSiteId = sPSiteCollectionCopier.Copy(fullUri, param, sPDatabaseSnapshot == null);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(5293899u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Could not copy SPSite {0}. {1}", fullUri, ex2);
				throw;
			}
			finally
			{
				if (sPDatabaseSnapshot != null && flag2)
				{
					try
					{
						sPDatabaseSnapshot.Delete();
					}
					catch (Exception ex3)
					{
						ULS.SendTraceTag(5293900u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Could not delete SQL snapshot {0} due to SPSite copy exception. {1}", sPDatabaseSnapshot.Name, ex3);
					}
				}
			}
			return param.NewSiteId.Value;
		}
	}

	internal void Backup(string filename, bool overwrite, bool isADMode, bool isReadOnlyMode, bool hadWriteLock)
	{
		Backup(filename, overwrite, isADMode, isReadOnlyMode, hadWriteLock, keepABSId: false);
	}

	internal void Backup(string filename, bool overwrite, bool isADMode, bool isReadOnlyMode, bool hadWriteLock, bool keepABSId)
	{
		using (new GrantSiteAdminInScope(this))
		{
			byte b = 0;
			if (isADMode)
			{
				b |= 1;
			}
			if (isReadOnlyMode)
			{
				b |= 4;
				if (hadWriteLock)
				{
					b |= 2;
				}
			}
			if (keepABSId)
			{
				b |= 8;
			}
			using BinaryWriter binaryWriter = new BinaryWriter(System.IO.File.Open(filename, (!overwrite) ? FileMode.CreateNew : FileMode.Create));
			binaryWriter.Write(ID.ToByteArray());
			binaryWriter.Write(RootWeb.ID.ToByteArray());
			binaryWriter.Write(ContentDatabase.SchemaVersion.ToString());
			binaryWriter.Write(ServerRelativeUrl);
			binaryWriter.Write(b);
			IEnumerable<SqlSchema> schemasIncludingExtensions = ContentDatabase.GetSchemasIncludingExtensions();
			SqlSchema sqlSchema = schemasIncludingExtensions.Single((SqlSchema schema) => schema is SPSqlSchema);
			SPSqlPartitionManager sPSqlPartitionManager = new SPSqlPartitionManager(schemasIncludingExtensions, new SPLog("BACKUP"));
			sPSqlPartitionManager.AddFilterPredicate(sqlSchema.Tables["DocStreams"], "0=1");
			sPSqlPartitionManager.ReplaceSourceColumnValue(sqlSchema.Tables["AllSites"], sqlSchema.Tables["AllSites"].LookupPhysicalColumns("RbsCollectionId"), "0");
			sPSqlPartitionManager.Serialize(ContentDatabase, PartitionKey, binaryWriter);
			SPSiteStreamBackup.Backup(ContentDatabase, ID, keepABSId, binaryWriter);
		}
	}

	internal void RestoreOLD(string filename, bool isADMode, out bool readOnlyMode, out bool hadWriteLock)
	{
		using (new SPMonitoredScope("SPSite RestoreOLD", TraceSeverity.Medium))
		{
			readOnlyMode = (hadWriteLock = false);
			TransactionalSqlSession transactionalSqlSession = null;
			VerifyAttachState();
			bool administratorOperationMode = AdministratorOperationMode;
			AdministratorOperationMode = true;
			try
			{
				using (FileStream stream = System.IO.File.OpenRead(filename))
				{
					using SeekableBinaryReader seekableBinaryReader = new SeekableBinaryReader(stream, Encoding.UTF8);
					Guid guid = new Guid(seekableBinaryReader.ReadBytes(16));
					new Guid(seekableBinaryReader.ReadBytes(16));
					Version version = Version.Parse(seekableBinaryReader.ReadString());
					string text = seekableBinaryReader.ReadString();
					BackupPropertyFlags backupPropertyFlags = (BackupPropertyFlags)seekableBinaryReader.ReadByte();
					hadWriteLock = 0 != (backupPropertyFlags & BackupPropertyFlags.WriteLock);
					readOnlyMode = 0 != (backupPropertyFlags & BackupPropertyFlags.ReadOnlyMode);
					if (ContentDatabase.Farm.ServerDebugFlags.Contains(11))
					{
						if (version != ContentDatabase.SchemaVersion)
						{
							throw new SPException(string.Format(CultureInfo.InvariantCulture, "Schema version of backup {0} does not match current schema version {1}", new object[2] { version, ContentDatabase.SchemaVersion }), -2130242200);
						}
					}
					else if (!ContentDatabase.IsValidSchemaForRestore(version))
					{
						throw new SPException(string.Format(CultureInfo.InvariantCulture, "Schema version of backup {0} does not match the current restore schema version range for database version {1}", new object[2] { version, ContentDatabase.SchemaVersion }), -2130242200);
					}
					if (isADMode && (backupPropertyFlags & BackupPropertyFlags.ADMode) == 0)
					{
						throw new SPException("Cannot restore backup without AD mode to current server with AD mode.", -2130239107);
					}
					IEnumerable<SqlSchema> schemasIncludingExtensions = ContentDatabase.GetSchemasIncludingExtensions();
					SPSqlPartitionManager sPSqlPartitionManager = new SPSqlPartitionManager(schemasIncludingExtensions, new SPLog("BACKUP"));
					sPSqlPartitionManager.SetupPartitionReplacementRule(ID, SqlPartitionType.SiteId);
					if (!SPFarm.CheckFlag(ServerDebugFlags.DisableHostIdMappingFix))
					{
						sPSqlPartitionManager.ReplaceSourceColumnValue(ContentDatabase.Schema.UniqueSchemaName, "EventReceivers", "HostId", string.Format(CultureInfo.InvariantCulture, "CASE WHEN CAST({0} AS UNIQUEIDENTIFIER) = '{1}' THEN '{2}' ELSE CAST({3} AS UNIQUEIDENTIFIER) END", "{0}", guid, ID, "{0}"), isFormatted: true);
					}
					transactionalSqlSession = ContentDatabase.CreateTransactionalSession();
					sPSqlPartitionManager.Deserialize(transactionalSqlSession, ContentDatabase, seekableBinaryReader);
					SPSiteUserCustomAction.UpdateSiteCustomActionAfterSiteRestore(transactionalSqlSession, ID);
					transactionalSqlSession.Commit();
					SPSiteStreamBackup.Restore(ContentDatabase, ID, guid, seekableBinaryReader);
					LogChange(SPChangeCollection.SPChangeTypeSQL.Add, SPChangeCollection.SPChangeObjectType.Site);
					using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RenameSite(ID, Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(text), Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(ServerRelativeUrl), Url, HostHeaderIsSiteName);
					SqlSession.ExecuteNonQuery(sPSqlCommand);
					if (sPSqlCommand.ReturnValue != 0)
					{
						throw new SPException(string.Format(CultureInfo.InvariantCulture, "Cannot rename old site {0} on restore", new object[1] { text }), (int)SPWin32ErrorHelper.HresultFromWin32((uint)sPSqlCommand.ReturnValue));
					}
				}
				new SPEmailMap().RefreshEmailEnabledListsForSite(this);
				EnsureUrlsAfterSiteCollectionRestore();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4023750u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Could not deserialize site from {0}. {1}", new object[2] { filename, ex }));
				transactionalSqlSession?.Rollback();
				try
				{
					Delete();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(3700821u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Could not delete site after restore failed. {0}", new object[1] { ex2 }));
				}
				throw;
			}
			finally
			{
				AdministratorOperationMode = administratorOperationMode;
				transactionalSqlSession?.Dispose();
			}
			if (m_bitField == BitField.Invalid)
			{
				m_bitField = (BitField)Request.GetSiteFlags(DefaultPageUrl);
			}
			if ((m_bitField & BitField.tenantAdministrationSite) != 0 && SiteSubscription != null)
			{
				SPTenantAdmin.SetTenantAdministrationSiteId(SiteSubscription, SiteId);
			}
		}
	}

	internal static void RestoreAsDeleted(string filename, SPContentDatabase database, Guid newSiteId, string newServerRelativeUrl, string newFullUrl, bool newHostHeaderIsSiteName, bool isADMode, out bool readOnlyMode, out bool hadWriteLock)
	{
		readOnlyMode = (hadWriteLock = false);
		try
		{
			using FileStream stream = System.IO.File.OpenRead(filename);
			using SeekableBinaryReader seekableBinaryReader = new SeekableBinaryReader(stream, Encoding.UTF8);
			Guid guid = new Guid(seekableBinaryReader.ReadBytes(16));
			new Guid(seekableBinaryReader.ReadBytes(16));
			Version version = Version.Parse(seekableBinaryReader.ReadString());
			string text = seekableBinaryReader.ReadString();
			BackupPropertyFlags backupPropertyFlags = (BackupPropertyFlags)seekableBinaryReader.ReadByte();
			hadWriteLock = 0 != (backupPropertyFlags & BackupPropertyFlags.WriteLock);
			readOnlyMode = 0 != (backupPropertyFlags & BackupPropertyFlags.ReadOnlyMode);
			if (0 != (backupPropertyFlags & BackupPropertyFlags.KeepABSId) && newSiteId != guid)
			{
				throw new SPException("When the backup file is taken, it use the UseABSDocStreamInfo flag, that only support restore with PreserveSiteID.", -2130242200);
			}
			if (database.Farm.ServerDebugFlags.Contains(11))
			{
				if (version != database.SchemaVersion)
				{
					throw new SPException(string.Format(CultureInfo.InvariantCulture, "Schema version of backup {0} does not match current schema version {1}", new object[2] { version, database.SchemaVersion }), -2130242200);
				}
			}
			else if (!database.IsValidSchemaForRestore(version))
			{
				throw new SPException(string.Format(CultureInfo.InvariantCulture, "Schema version of backup {0} does not match the current restore schema version range for database version {1}", new object[2] { version, database.SchemaVersion }), -2130242200);
			}
			if (isADMode && (backupPropertyFlags & BackupPropertyFlags.ADMode) == 0)
			{
				throw new SPException("Cannot restore backup without AD mode to current server with AD mode.", -2130239107);
			}
			IEnumerable<SqlSchema> schemasIncludingExtensions = database.GetSchemasIncludingExtensions();
			SPSqlPartitionManager sPSqlPartitionManager = new SPSqlPartitionManager(schemasIncludingExtensions, new SPLog("BACKUP"));
			sPSqlPartitionManager.SetupPartitionReplacementRule(newSiteId, SqlPartitionType.SiteId);
			sPSqlPartitionManager.ReplaceSourceColumnValue(database.Schema.UniqueSchemaName, "AllSites", "Deleted", "1", isFormatted: false);
			sPSqlPartitionManager.ReplaceSourceColumnValue(database.Schema.UniqueSchemaName, "AllSites", "DateRowAdded", "GETUTCDATE()", isFormatted: false);
			if (!SPFarm.CheckFlag(ServerDebugFlags.DisableHostIdMappingFix))
			{
				sPSqlPartitionManager.ReplaceSourceColumnValue(database.Schema.UniqueSchemaName, "EventReceivers", "HostId", string.Format(CultureInfo.InvariantCulture, "CASE WHEN CAST({0} AS UNIQUEIDENTIFIER) = '{1}' THEN '{2}' ELSE CAST({3} AS UNIQUEIDENTIFIER) END", "{0}", guid, newSiteId, "{0}"), isFormatted: true);
			}
			sPSqlPartitionManager.Deserialize(database.SqlSession, database, seekableBinaryReader);
			SPSiteUserCustomAction.UpdateSiteCustomActionAfterSiteRestore(database.SqlSession, newSiteId);
			SPSiteStreamBackup.Restore(database, newSiteId, guid, seekableBinaryReader);
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RenameSite(newSiteId, Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(text), Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(newServerRelativeUrl), newFullUrl, newHostHeaderIsSiteName);
			database.SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new SPException(string.Format(CultureInfo.InvariantCulture, "Cannot rename old site {0} to {1} on restore", new object[2] { text, newServerRelativeUrl }), (int)SPWin32ErrorHelper.HresultFromWin32((uint)sPSqlCommand.ReturnValue));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5293901u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Could not deserialize site from {0}. {1}", new object[2] { filename, ex }));
			throw;
		}
	}

	/// <summary>Returns the name of the site collection.  </summary>
	/// <returns>A string that contains the name of the site collection.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} Url={1}", new object[2]
		{
			GetType().Name,
			Url
		});
	}

	/// <summary>Closes the site collection and releases resources.</summary>
	public void Close()
	{
		SPEventManager.WaitForPostEvents();
		if (m_openedWebs != null)
		{
			SPWeakObjectHandleList<SPWeb> sPWeakObjectHandleList = new SPWeakObjectHandleList<SPWeb>(m_openedWebs);
			foreach (SPWeb item in sPWeakObjectHandleList)
			{
				item.Close();
			}
			sPWeakObjectHandleList.Dispose();
			m_openedWebs.Dispose();
		}
		ResetRootWebOnDispose();
		SPRequestContext.UnregisterSite(this);
		InvalidateSite();
	}

	/// <summary>Releases all unmanaged resources that are used by the site collection object.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		Close();
	}

	private void InvalidateSite()
	{
		if (m_Request != null)
		{
			m_Request.Dispose();
			m_Request = null;
		}
	}

	[ClientCallableMethod]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Invalidate()
	{
		UpgradeManager.Invalidate(this);
		m_bInited = false;
		m_bLifeCyclePropertiesInited = false;
		m_bDWInited = false;
		m_SchemaVersion = null;
		m_UpgradeVersionsCache = null;
		m_CanUpgrade = null;
		m_NeedsUpgrade = null;
		ClearFeatures();
		Close();
	}

	/// <summary>Removes the specified cache entry and returns a Boolean value that indicates whether the entry was cached.</summary>
	/// <returns>true if the entry was cached; otherwise, false.</returns>
	/// <param name="uri">A System.Uri object that represents the absolute URL from the request.    </param>
	/// <param name="siteId">A GUID that identifies the site.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public static bool InvalidateCacheEntry(Uri uri, Guid siteId)
	{
		return SPSiteCache.InvalidateCacheEntry(uri, siteId);
	}

	internal static string GetHostHeaderLookupKey(Uri uri, SPFarm farm)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		StringBuilder stringBuilder = new StringBuilder(uri.Host);
		if (!uri.IsDefaultPort)
		{
			stringBuilder.AppendFormat(NumberFormatInfo.InvariantInfo, ":{0}", new object[1] { uri.Port });
		}
		SPWebService value = farm.Services.GetValue<SPWebService>();
		if (value == null)
		{
			throw new InvalidOperationException("Default web service is null");
		}
		string text = value.HostHeaderPrefixes.FindSiteRoot(SPHttpUtility.UrlPathDecode(uri.AbsolutePath, allowHashParameter: false));
		if (!string.IsNullOrEmpty(text) && string.Compare(text, "/", StringComparison.OrdinalIgnoreCase) != 0)
		{
			stringBuilder.Append(text);
		}
		return stringBuilder.ToString();
	}

	private static Uri GetHostHeaderUrlFromLookupKey(string scheme, string hostHeaderLookupKey)
	{
		return new Uri(scheme + "://" + hostHeaderLookupKey);
	}

	private static string GetHostHeaderRelativeUrlFromLookupKey(string hostHeaderLookupKey)
	{
		Uri hostHeaderUrlFromLookupKey = GetHostHeaderUrlFromLookupKey(Uri.UriSchemeHttp, hostHeaderLookupKey);
		return SPHttpUtility.UrlPathDecode(hostHeaderUrlFromLookupKey.AbsolutePath, allowHashParameter: false);
	}

	private bool MigrateUser(string oldLogin, byte[] oldSid, string newLogin, byte[] newSid, bool throwException, out bool retry)
	{
		VerifyAttachState();
		bool result = false;
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		retry = false;
		try
		{
			result = Request.MigrateUserAccount(RootWeb.Url, oldLogin, ref oldSid, newLogin, ref newSid);
		}
		catch (SPException ex)
		{
			if (ex.InnerException is COMException { ErrorCode: -2147023893 })
			{
				retry = true;
			}
			if (throwException)
			{
				throw;
			}
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
		return result;
	}

	internal bool MigrateUser(string oldLogin, byte[] oldSid, string newLogin, byte[] newSid)
	{
		bool flag = false;
		bool retry = false;
		flag = MigrateUser(oldLogin, oldSid, newLogin, newSid, throwException: false, out retry);
		if (!flag && retry)
		{
			ULS.SendTraceTag(2491344u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Retrying the migration of '{0}' to '{1}'.", oldLogin, newLogin);
			flag = MigrateUser(oldLogin, oldSid, newLogin, newSid, throwException: true, out retry);
		}
		return flag;
	}

	/// <summary>Returns a Boolean value that indicates whether the specified site collection exists.   </summary>
	/// <returns>true if the site exists; otherwise, false.</returns>
	/// <param name="uri">A System.Uri object that represents the Uniform Resource Identifier (URI) of the site collection.  </param>
	public static bool Exists(Uri uri)
	{
		return Exists(uri, checkContentDb: false);
	}

	public static bool Exists(Uri uri, bool checkContentDb)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(uri.OriginalString);
			if (checkContentDb)
			{
				_ = sPSite.Flags;
			}
		}
		catch (FileNotFoundException)
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
		catch (DirectoryNotFoundException)
		{
			if (sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
		if (sPSite == null)
		{
			return false;
		}
		string serverRelativeUrl = sPSite.ServerRelativeUrl;
		sPSite.Close();
		string text = uri.LocalPath;
		if (text.EndsWith("/", StringComparison.OrdinalIgnoreCase) && text.Length != 1)
		{
			text = text.Substring(0, text.Length - 1);
		}
		return Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text, serverRelativeUrl);
	}

	/// <summary>Bypasses using SOAP, WebDAV, or Microsoft Office SharePoint Designer 2007 interfaces to access the site collection.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void BypassUseRemoteApis()
	{
		Request.BypassUseRemoteApis(bBypassUseRemoteApis: true);
	}

	public bool IsScriptSafe(string uri)
	{
		if (string.IsNullOrEmpty(uri))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "ScriptSafe_InvalidUrl"), "uri");
		}
		if (!Uri.TryCreate(uri, UriKind.RelativeOrAbsolute, out var result))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "ScriptSafe_InvalidUrl"), "uri");
		}
		Uri uri2 = new Uri(Url);
		if (!result.IsAbsoluteUri && !Uri.TryCreate(uri2, result, out result))
		{
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "ScriptSafe_InvalidUrl"), "uri");
		}
		string host = result.Host;
		string host2 = uri2.Host;
		bool flag = host2.Equals(host) || HostName.Equals(host);
		if (!flag && !HostHeaderIsSiteName)
		{
			SPAlternateUrlCollection alternateUrls = WebApplication.AlternateUrls;
			for (int i = 0; i < alternateUrls.Count; i++)
			{
				if (alternateUrls[i].Uri.Host.Equals(host))
				{
					flag = true;
					break;
				}
			}
		}
		if (flag)
		{
			uri = SPScriptSafePagesCollection.NormalizeAbsoluteUri(result);
			int num = 1;
			int num2 = 4;
			int num3 = 5;
			if (num > 1)
			{
				num2 = 0;
			}
			string text = string.Format(CultureInfo.InvariantCulture, "[1-{0}][{1}-{2}]", new object[3] { num, num2, num3 });
			foreach (string scriptSafePage in ScriptSafePages)
			{
				Regex regex = new Regex(string.Format(CultureInfo.InvariantCulture, "/_layouts/({0}/)?{1}$", new object[2]
				{
					text,
					Regex.Escape(scriptSafePage)
				}), RegexOptions.IgnoreCase);
				if (regex.IsMatch(uri))
				{
					return true;
				}
			}
			if ((SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.VideoPortalEmbed)) || VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.VideoPortalEmbed))
			{
				ULS.SendTraceTag(7995846u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Video portal embed experiment is active, checking uri {0} against allowedInternalPages", uri);
				foreach (string allowedInternalPage in allowedInternalPages)
				{
					Regex regex2 = new Regex(string.Format(CultureInfo.InvariantCulture, "/_layouts/({0}/)?{1}$", new object[2]
					{
						text,
						Regex.Escape(allowedInternalPage)
					}), RegexOptions.IgnoreCase);
					if (regex2.IsMatch(uri))
					{
						return true;
					}
				}
			}
			return false;
		}
		if (AllowExternalEmbedding == ScriptSafeExternalEmbedding.None)
		{
			return false;
		}
		if (AllowExternalEmbedding == ScriptSafeExternalEmbedding.All)
		{
			return true;
		}
		foreach (string scriptSafeDomain in ScriptSafeDomains)
		{
			if (host.Equals(scriptSafeDomain, StringComparison.OrdinalIgnoreCase) || host.EndsWith("." + scriptSafeDomain, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Returns the collection of site definitions that are available for creating Web sites within the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the site definitions.</returns>
	/// <param name="LCID">A 32-bit unsigned integer that specifies the language of the site definitions to return from the collection.</param>
	public SPWebTemplateCollection GetWebTemplates(uint LCID)
	{
		return GetWebTemplates(LCID, 0);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPWebTemplateCollection GetWebTemplates(uint LCID, int overrideCompatLevel)
	{
		if (RootWeb.CurrentUser == null)
		{
			SPGlobal.HandleUnauthorizedAccessException(new UnauthorizedAccessException());
		}
		int num = CompatibilityLevel;
		if (overrideCompatLevel != 0)
		{
			num = overrideCompatLevel;
		}
		if (m_dictWebTemplates == null)
		{
			m_dictWebTemplates = new Hashtable();
		}
		string key = string.Format(CultureInfo.InvariantCulture, "{0}-{1}", new object[2] { num, LCID });
		SPWebTemplateCollection sPWebTemplateCollection = (SPWebTemplateCollection)m_dictWebTemplates[key];
		if (sPWebTemplateCollection != null && sPWebTemplateCollection.IsDirty)
		{
			m_dictWebTemplates.Remove(key);
			sPWebTemplateCollection = null;
		}
		if (sPWebTemplateCollection == null)
		{
			SPWebTemplateCollection sPWebTemplateCollection2 = new SPWebTemplateCollection(this, LCID, num);
			new SecurityPermission(SecurityPermissionFlag.UnmanagedCode).Assert();
			try
			{
				SQM.SetDpValue(SQMDP.DATAID_WEBTEMPLATEDEFINITIONS, Convert.ToUInt32(sPWebTemplateCollection2.Count));
			}
			finally
			{
				CodeAccessPermission.RevertAssert();
			}
			m_dictWebTemplates[key] = sPWebTemplateCollection2;
		}
		return m_dictWebTemplates[key] as SPWebTemplateCollection;
	}

	internal void DirtyWebTemplateCollections()
	{
		if (m_dictWebTemplates == null)
		{
			return;
		}
		ICollection values = m_dictWebTemplates.Values;
		foreach (SPWebTemplateCollection item in values)
		{
			item.Dirty();
		}
		m_dictWebTemplates = null;
	}

	/// <summary>Returns the collection of site templates for the site collection based on the specified locale ID (LCID).</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebTemplateCollection" /> object that represents the site templates.</returns>
	/// <param name="LCID">A 32-bit unsigned integer that specifies the LCID.</param>
	public SPWebTemplateCollection GetCustomWebTemplates(uint LCID)
	{
		SPWebTemplateCollection sPWebTemplateCollection = null;
		SPList sPList = null;
		try
		{
			sPList = GetCatalog(SPListTemplateType.WebTemplateCatalog);
		}
		catch (COMException)
		{
		}
		catch (SPException)
		{
		}
		if (sPList != null)
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					sPWebTemplateCollection = new SPWebTemplateCollection(sPList.Items, sPList.ItemCount, LCID);
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
		}
		if (sPWebTemplateCollection == null)
		{
			sPWebTemplateCollection = new SPWebTemplateCollection();
		}
		SQM.SetDpValue(SQMDP.DATAID_WEBTEMPLATECUSTOMDEFINITIONS, Convert.ToUInt32(sPWebTemplateCollection.Count));
		return sPWebTemplateCollection;
	}

	/// <summary>Returns the collection of custom list templates, which are created by end users, from the specified site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListTemplateCollection" /> object that represents the list templates.</returns>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents a Web site.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public SPListTemplateCollection GetCustomListTemplates(SPWeb web)
	{
		SPListTemplateCollection sPListTemplateCollection = null;
		SPList catalog = GetCatalog(SPListTemplateType.ListTemplateCatalog);
		if (catalog != null)
		{
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					string[] fields = new string[9] { "TemplateID", "Language", "MajorVersion", "TemplateTitle", "FileLeafRef", "TemplateDescription", "BaseType", "FeatureID", "TemplateType" };
					sPListTemplateCollection = new SPListTemplateCollection(catalog.GetItems(fields), web);
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
		}
		if (sPListTemplateCollection == null)
		{
			sPListTemplateCollection = new SPListTemplateCollection();
		}
		return sPListTemplateCollection;
	}

	[ClientCallableMethod(Name = "GetCatalog", CacheReturnValue = true, OperationType = OperationType.Read)]
	internal SPList GetCatalog_Client(int typeCatalog)
	{
		return GetCatalog((SPListTemplateType)typeCatalog);
	}

	/// <summary>Returns the list template gallery, site template gallery, Web Part gallery, master page gallery, or other galleries from the site collection, including custom galleries that are defined by users.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the gallery.</returns>
	/// <param name="typeCatalog">An <see cref="T:Microsoft.SharePoint.SPListTemplateType" /> value that specifies the type for the gallery</param>
	public SPList GetCatalog(SPListTemplateType typeCatalog)
	{
		return GetCatalog(typeCatalog, bWithEnum: false);
	}

	internal SPList GetCatalog(SPListTemplateType typeCatalog, bool bWithEnum)
	{
		SPList sPList = null;
		bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
		SPSecurity.CatchAccessDeniedException = false;
		try
		{
			if (bWithEnum)
			{
				sPList = RootWeb.GetCatalog(typeCatalog);
			}
			else
			{
				SPListCollection sPListCollection = new SPListCollection(RootWeb, typeCatalog);
				sPList = sPListCollection.GetUniqueListByTemplateType(typeCatalog);
			}
			if (sPList != null && !SPUtilityInternal.IsUserAuthenticated)
			{
				sPList.CheckPermissions(SPBasePermissions.ViewListItems);
			}
		}
		catch (UnauthorizedAccessException ex)
		{
			if (!SPUtilityInternal.IsUserAuthenticated)
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
				SPGlobal.HandleUnauthorizedAccessException(ex);
			}
		}
		finally
		{
			SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
		}
		return sPList;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPFeatureCollection GetFeaturesIfLoaded()
	{
		return m_Features;
	}

	internal void ClearFeatures()
	{
		ClearFeatureSessionCache();
		m_Features = null;
	}

	internal void ClearFeatureSessionCache()
	{
		if (m_openedWebs == null)
		{
			return;
		}
		foreach (SPWeb openedWeb in m_openedWebs)
		{
			if (openedWeb.PropertiesInited || openedWeb.PublicPropertiesInited)
			{
				openedWeb.ClearFeatureSessionCache(SPFeatureScope.Site);
			}
		}
	}

	internal SPUserCustomActionCollection GetUserCustomActionsIfExists()
	{
		if (m_UserCustomActions == null && !HasSiteScopedUserCustomActions)
		{
			return null;
		}
		return UserCustomActions;
	}

	private SPFeatureScope GetFeatureScope(Guid featureId)
	{
		SPFeatureDefinition sPFeatureDefinition = FeatureDefinitions[featureId];
		if (null == sPFeatureDefinition)
		{
			int compatibilityLevel = CompatibilityLevel;
			sPFeatureDefinition = WebApplication.Farm.FeatureDefinitions[featureId, compatibilityLevel];
			if (null == sPFeatureDefinition)
			{
				throw new ArgumentOutOfRangeException(SPResource.GetString("FeatureNotFound", featureId.ToString()));
			}
		}
		SPFeatureScope scope = sPFeatureDefinition.Scope;
		if (SPFeatureScope.Web != scope && SPFeatureScope.Site != scope)
		{
			throw new SPException(SPResource.GetString("OnlySiteAndWebScopedFeaturesSupported"));
		}
		return scope;
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId)
	{
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active);
		IEnumerator<SPFeature> enumerator = new SPSiteFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	internal SPFeatureQueryResultCollection QueryFeatures(SPFeatureScope scope, Guid solutionId, Guid? solutionWebId, SPSolutionLevel solutionLevel)
	{
		GetFeaturesState state = new GetFeaturesState(scope, solutionId, solutionWebId, solutionLevel);
		IEnumerator<SPFeature> enumerator = new SPSiteFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	/// <param name="featureVersion"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId, Version featureVersion)
	{
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active, featureVersion);
		IEnumerator<SPFeature> enumerator = new SPSiteFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="featureId"></param>
	/// <param name="needsUpgrade"></param>
	public SPFeatureQueryResultCollection QueryFeatures(Guid featureId, bool needsUpgrade)
	{
		SPFeatureScope featureScope = GetFeatureScope(featureId);
		GetFeaturesState state = new GetFeaturesState(featureScope, featureId, SPSolutionLevel.Active, needsUpgrade);
		IEnumerator<SPFeature> enumerator = new SPSiteFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPFeatureQueryResultCollection" />.</returns>
	/// <param name="scope"></param>
	/// <param name="needsUpgrade"></param>
	public SPFeatureQueryResultCollection QueryFeatures(SPFeatureScope scope, bool needsUpgrade)
	{
		if (SPFeatureScope.Web != scope && SPFeatureScope.Site != scope)
		{
			throw new SPException(SPResource.GetString("OnlySiteAndWebScopedFeaturesSupported"));
		}
		GetFeaturesState state = new GetFeaturesState(scope, SPSolutionLevel.Active, needsUpgrade);
		IEnumerator<SPFeature> enumerator = new SPSiteFeatureEnumerator(state, this);
		return new SPFeatureQueryResultCollection(enumerator);
	}

	private void InitPortalServerSettings()
	{
		if (!m_bPortalSettingsInited)
		{
			Request.GetPortalServerSettings(DefaultPageUrl, bGetParentWebInfo: false, out var pbstrPortalUrl, out var pbstrPortalName);
			InitPortalServerSettings(pbstrPortalUrl, pbstrPortalName);
		}
	}

	internal void InitPortalServerSettings(string url, string name)
	{
		m_strPortalUrl = url;
		m_strPortalName = name;
		m_bPortalSettingsInited = true;
	}

	internal void UpdatePortalServerSettings(string url, string name)
	{
		Request.SetPortalServerSettings(DefaultPageUrl, url, name);
		m_bPortalSettingsInited = false;
	}

	/// <summary>Updates the key that is used to generate the form digest validation of the site collection.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void UpdateValidationKey()
	{
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		try
		{
			Request.UpdateSiteHashKey(Url);
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
	}

	internal void SetLastContentModifiedDate(DateTime time)
	{
		m_dtLastContentChange = time;
	}

	internal void SetLastSecurityModifiedDate(DateTime time)
	{
		m_dtLastSecurityChange = time;
	}

	internal void InitSiteUpgradeProperties(int lifeCycleFlags, bool isEvalSite, Guid sourceSiteId, DateTime expirationDate, Guid evalSiteId, int schemaMajorVersion, int schemaMinorVersion, int schemaBuildVersion, int schemaRevisionVersion, DateTime reminderDate)
	{
		m_lifeCycleFlags = (LifeCycleFlagField)lifeCycleFlags;
		m_iLifeCycleFlags = lifeCycleFlags;
		m_upgradeReminderDate = reminderDate;
		InitEvalSiteProperties(isEvalSite, sourceSiteId, expirationDate, evalSiteId);
		Version version = new Version(schemaMajorVersion, schemaMinorVersion, schemaBuildVersion, schemaRevisionVersion);
		m_SchemaVersion = Microsoft.SharePoint.Utilities.SPUtility.CanonicalizeVersion(version);
		m_bLifeCyclePropertiesInited = true;
		CacheSiteCompatibilityLevel();
	}

	internal void InitSchemaVersion(Version schemaVersion)
	{
		m_SchemaVersion = Microsoft.SharePoint.Utilities.SPUtility.CanonicalizeVersion(schemaVersion);
		CacheSiteCompatibilityLevel();
	}

	private void CacheSiteCompatibilityLevel()
	{
		int compatibilityLevel = CompatibilityLevel;
		object obj = Cache["compatibilityLevel"];
		if (obj == null || (int)obj != compatibilityLevel)
		{
			SPSiteCollectionPropertyCache cache = Cache;
			ULS.ShipAssertTag(6895843u, ULSCat.msoulscat_WSS_Topology, cache != null, "cache must not be null");
			cache["compatibilityLevel"] = compatibilityLevel;
		}
	}

	private void CheckPermssionForUpdatingUpgradeFlags(bool upgradeCheck = true)
	{
		VerifyAttachState();
		if (upgradeCheck)
		{
			if (CompatibilityLevel >= 15)
			{
				throw new InvalidOperationException();
			}
			if (SiteSubscription != null && ParentCompatibilityRange.IsValid(15) && CurrentUserIsTenantAdmin())
			{
				return;
			}
		}
		EnsureFarmAdmin();
	}

	private void SaveLifeCycleProperties(LifeCycleFlagField lifeCycleFlags, LifeCycleFlagField mask)
	{
		SaveLifeCycleProperties(lifeCycleFlags, mask, null);
	}

	private void SaveLifeCycleProperties(LifeCycleFlagField lifeCycleFlags, LifeCycleFlagField mask, DateTime? nextUpgradeReminderDate)
	{
		SaveLifeCyclePropertiesCore((int)lifeCycleFlags, mask, nextUpgradeReminderDate);
	}

	private void SaveLifeCyclePropertiesCore(int lifeCycle, LifeCycleFlagField mask, DateTime? nextUpgradeReminderDate)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetSiteLifeCycleProperties(ID, lifeCycle, (int)mask, nextUpgradeReminderDate.HasValue, nextUpgradeReminderDate);
		SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new SPException("Cannot set site lifecycle flags", sPSqlCommand.ReturnValue);
		}
	}

	private void SaveLifeCyclePropertiesWithPermissionCheck(LifeCycleFlagField lifeCycleFlags, LifeCycleFlagField mask)
	{
		SaveLifeCyclePropertiesWithPermissionCheck(lifeCycleFlags, mask, upgradeCheck: true);
	}

	private void SaveLifeCyclePropertiesWithPermissionCheck(LifeCycleFlagField lifeCycleFlags, LifeCycleFlagField mask, bool upgradeCheck)
	{
		CheckPermssionForUpdatingUpgradeFlags(upgradeCheck);
		if (!m_bLifeCyclePropertiesInited)
		{
			InitSite();
		}
		SaveLifeCycleProperties(lifeCycleFlags, mask);
		m_bLifeCyclePropertiesInited = false;
		m_bInited = false;
	}

	private void SiteAdminPermissionCheck()
	{
		if (MaintenanceMode || DatabaseReadOnly || !UserIsSiteAdminInSystem || (ReadOnlyMode && !AdministratorOperationMode))
		{
			throw new UnauthorizedAccessException();
		}
	}

	internal bool CurrentUserIsTenantAdmin()
	{
		if (SPContext.Current != null && SPContext.Current.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration && SPContext.Current.SiteSubscription != null && SPContext.Current.SiteSubscription.Id == SiteSubscription.Id)
		{
			return true;
		}
		return false;
	}

	internal void ClearUpgradingFlag()
	{
		if (Upgrading)
		{
			SaveLifeCyclePropertiesWithPermissionCheck((LifeCycleFlagField)0, LifeCycleFlagField.Upgrading, upgradeCheck: false);
		}
	}

	[ClientCallable]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void ExtendUpgradeReminderDate()
	{
		if (!RootWeb.CurrentUser.IsSiteAdmin)
		{
			throw new UnauthorizedAccessException();
		}
		if (UpgradeScheduled || CompatibilityLevel >= 15)
		{
			throw new InvalidOperationException();
		}
		m_upgradeReminderDate = DateTime.Now.AddDays(WebApplication.UpgradeReminderDelay);
		SaveLifeCycleProperties((LifeCycleFlagField)0, (LifeCycleFlagField)0, m_upgradeReminderDate);
	}

	private void EnsureFarmAdmin()
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
	}

	private void EnsureLifeCyclePropertiesInited()
	{
		if (!m_bLifeCyclePropertiesInited)
		{
			InitSite();
		}
	}

	internal static int GetCompatibilityLevelFromVersion(Version ver)
	{
		switch (ver.Major)
		{
		case 2:
		case 3:
		case 4:
		case 11:
		case 12:
		case 14:
			return 14;
		default:
			return 15;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool HasEvalSite()
	{
		if (!m_bLifeCyclePropertiesInited)
		{
			InitSite();
		}
		if (m_evalSiteId == Guid.Empty)
		{
			return false;
		}
		SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(m_evalSiteId, WebApplication.Farm);
		return sPSiteLookupInfo != null;
	}

	private void InitEvalSiteProperties(bool isEvalSite, Guid sourceSiteId, DateTime expirationDate, Guid evalSiteId)
	{
		m_IsEvalSite = isEvalSite;
		if (isEvalSite)
		{
			m_sourceSiteId = sourceSiteId;
			m_expirationDate = expirationDate;
			m_evalSiteId = Guid.Empty;
		}
		else
		{
			m_sourceSiteId = Guid.Empty;
			m_expirationDate = DateTime.MaxValue;
			m_evalSiteId = evalSiteId;
		}
	}

	internal void InitResourceUsage()
	{
		if (m_bResourceUsageInited)
		{
			return;
		}
		InitSite();
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyNoPermissionCheck, new SPNoCheckSecurableObject()))
		{
			SqlSession sqlSession = SqlSession;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetSiteResourceUsage(ID);
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader != null && sqlDataReader.Read())
			{
				m_dblCurrentResourceUsage = (double)sqlDataReader[0];
				m_dblAverageResourceUsage = (double)sqlDataReader[1];
				m_dblMaximumAllowedResourceUsage = (double)sqlDataReader[2];
				m_bResourceUsageInited = true;
			}
		}
	}

	internal void InitIsUserCodeEnabled()
	{
		if (!m_bIsUserCodeEnabled.HasValue)
		{
			SPUserCodeService local = SPUserCodeService.Local;
			if (local == null || !local.IsEnabled)
			{
				m_bIsUserCodeEnabled = false;
			}
			else if (MaximumAllowedResourceUsage < 1E-05)
			{
				m_bIsUserCodeEnabled = false;
			}
			else
			{
				m_bIsUserCodeEnabled = true;
			}
		}
	}

	private void SetMemberScopeRuleAppliedUnsafe(bool value)
	{
		bool allowUnsafeUpdates = AllowUnsafeUpdates;
		try
		{
			AllowUnsafeUpdates = true;
			MemberScopeRuleApplied = value;
		}
		finally
		{
			AllowUnsafeUpdates = allowUnsafeUpdates;
		}
	}

	[SharePointPermission(SecurityAction.Demand, UnsafeSaveOnGet = true)]
	private void SetAllowUnsafeUpdates(bool allowUnsafeUpdates)
	{
		Request.SetIgnoreCanary(allowUnsafeUpdates);
	}

	/// <summary>Returns the site that is located at the specified server-relative or site-relative URL.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	/// <param name="strUrl">A string that contains either the server-relative or site-relative URL of the site. A server-relative URL begins with a forward slash ("/"), while a site-relative URL does not begin with a forward slash.</param>
	[ClientCallableMethod(ReturnObjectIdentity = true, CacheReturnValue = true, CaseInsensitiveCache = true)]
	public SPWeb OpenWeb([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] string strUrl)
	{
		return OpenWeb(strUrl, requireExactUrl: true);
	}

	/// <summary>Returns the site that is located at the specified server-relative or site-relative URL based on a Boolean value that specifies whether the exact URL must be supplied.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	/// <param name="strUrl">A string that contains either the server-relative or site-relative URL of the site. A server-relative URL begins with a forward slash ("/"), while a site-relative URL does not begin with a forward slash.</param>
	/// <param name="requireExactUrl">true if an exact URL must be supplied; otherwise false.</param>
	public SPWeb OpenWeb(string strUrl, bool requireExactUrl)
	{
		if (strUrl == null)
		{
			throw new ArgumentNullException();
		}
		if (!IsValidWebUrl(strUrl))
		{
			throw new ArgumentException(SPResource.GetString("InvalidUrl", strUrl));
		}
		string url = MakeFullUrl(strUrl);
		return new SPWeb(this, url, requireExactUrl);
	}

	/// <summary>Returns the site that is associated with the URL that is used in an <see cref="T:Microsoft.SharePoint.SPSite" /> constructor.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	public SPWeb OpenWeb()
	{
		return new SPWeb(this, DefaultPageUrl, bExactWebUrl: false);
	}

	internal SPWeb OpenWeb(Guid gWebId, int mondoHint)
	{
		SPWeb sPWeb = null;
		string webUrl = Request.GetWebUrl(ID, gWebId, DefaultPageUrl);
		bool flag = false;
		try
		{
			sPWeb = OpenWeb(webUrl, mondoHint);
			_ = sPWeb.Title;
		}
		catch (FileNotFoundException)
		{
			flag = true;
		}
		catch (DirectoryNotFoundException)
		{
			flag = true;
		}
		catch (ArgumentException)
		{
			flag = true;
		}
		if (flag && sPWeb != null)
		{
			sPWeb.Close();
			sPWeb = null;
		}
		if (sPWeb == null || sPWeb.ID != gWebId)
		{
			Request.InvalidateWebIdCache(ID, gWebId);
			webUrl = Request.GetWebUrl(ID, gWebId, DefaultPageUrl);
			sPWeb = new SPWeb(this, MakeFullUrl(webUrl), bExactWebUrl: true);
			sPWeb.SetMondoProcHint(mondoHint);
			_ = sPWeb.Title;
		}
		return sPWeb;
	}

	internal SPWeb OpenWeb(string strUrl, int mondoHint)
	{
		SPWeb sPWeb = null;
		if (strUrl == null)
		{
			throw new ArgumentNullException("strUrl");
		}
		if (!IsValidWebUrl(strUrl))
		{
			throw new ArgumentException(SPResource.GetString("InvalidUrl", strUrl));
		}
		sPWeb = new SPWeb(this, MakeFullUrl(strUrl), bExactWebUrl: true, bInit: false);
		sPWeb.SetMondoProcHint(mondoHint);
		return sPWeb;
	}

	public SPWeb OpenWeb(string strUrl, SPSiteOpenWebOptions options)
	{
		SPWeb sPWeb = OpenWeb(strUrl);
		if (options.HasFlag(SPSiteOpenWebOptions.InitNavigationCache))
		{
			sPWeb.SetMondoProcHint(1042);
		}
		return sPWeb;
	}

	/// <summary>Returns the site with the specified GUID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	/// <param name="gWebId">A GUID that specifies which site to return.</param>
	[ClientCallableMethod(Name = "OpenWebById")]
	public SPWeb OpenWeb(Guid gWebId)
	{
		return OpenWeb(gWebId, 0);
	}

	internal void AddToOpenedWebs(SPWeb web)
	{
		if (m_openedWebs == null)
		{
			m_openedWebs = new SPWeakObjectHandleList<SPWeb>();
		}
		m_openedWebs.Add(web);
	}

	internal void RemoveFromOpenedWebs(SPWeb web)
	{
		if (m_openedWebs != null)
		{
			m_openedWebs.Remove(web);
		}
	}

	internal void RemoveDuplicateOpenedWebs(SPWeb webToKeep)
	{
		if (m_openedWebs == null)
		{
			return;
		}
		List<SPWeb> list = new List<SPWeb>();
		foreach (SPWeb openedWeb in m_openedWebs)
		{
			if (openedWeb.WebVersion == 0 && openedWeb != webToKeep)
			{
				list.Add(openedWeb);
			}
		}
		foreach (SPWeb item in list)
		{
			m_openedWebs.Remove(item);
		}
	}

	internal SPWeb FindAnyOpenWeb()
	{
		return FindWebInOpenedWebs(Guid.Empty);
	}

	internal SPWeb FindWebInOpenedWebs(Guid gWebId)
	{
		SPWeb sPWeb = null;
		SPWeb sPWeb2 = null;
		if (m_openedWebs != null)
		{
			foreach (SPWeb openedWeb in m_openedWebs)
			{
				if (openedWeb.PublicPropertiesInited && (gWebId == Guid.Empty || openedWeb.ID == gWebId))
				{
					if (openedWeb.PropertiesInited)
					{
						sPWeb = openedWeb;
						break;
					}
					sPWeb2 = openedWeb;
				}
			}
		}
		if (sPWeb == null && sPWeb2 != null)
		{
			sPWeb = sPWeb2;
		}
		return sPWeb;
	}

	private SPWeb CreateWeb(string strUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool bCreateUniqueSubweb, bool bConvertIfThere, Guid webId, Guid rootFolderId, bool createSystemCatalogs, Guid appInstanceId, string appWebDomainId)
	{
		using (new SPMonitoredScope("Creating SPWeb " + ((strTitle == null) ? "(NULL)" : strTitle), TraceSeverity.Medium, new SPSqlQueryCounter(0)))
		{
			SPGlobal.ValidateWebName(strUrl, bAcceptLeadingTrailingSlash: true);
			if (!IsValidWebUrl(strUrl))
			{
				throw new ArgumentException(SPResource.GetString("InvalidUrl", strUrl));
			}
			if (strUrl.StartsWith("/", StringComparison.Ordinal))
			{
				string text = strUrl.Substring(1);
				if (WebApplication.Prefixes.Contains(text) || WebApplication.WebService.HostHeaderPrefixes.Contains(text))
				{
					throw new SPException(SPResource.GetString("ContainsReservedName", text));
				}
			}
			bool allowUnsafeUpdates = AllowUnsafeUpdates;
			string text2 = MakeFullUrl(strUrl);
			SPRequest sPRequest = GetSPRequest();
			sPRequest.SetIgnoreCanary(allowUnsafeUpdates);
			using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
			{
				sPRequest.CreateWeb(text2, strTitle, strDescription, nLCID, bCreateUniqueSubweb, ref appInstanceId, appWebDomainId, bConvertIfThere, ref webId, ref rootFolderId, createSystemCatalogs);
			}
			SPWeb sPWeb = new SPWeb(this, text2, bExactWebUrl: true, sPRequest);
			RemoveDuplicateOpenedWebs(sPWeb);
			sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			Guid iD = sPWeb.ID;
			try
			{
				if (!string.IsNullOrEmpty(strWebTemplate))
				{
					sPWeb.ApplyWebTemplate(strWebTemplate);
				}
			}
			catch (Exception e)
			{
				SPWeb.HandleWebCreationException(text2, sPWeb, e);
				throw;
			}
			finally
			{
				sPWeb.Close();
				sPWeb = null;
				SPRequestManager.Instance.Release(sPRequest);
			}
			SPWeb sPWeb2 = OpenWeb(iD);
			try
			{
				sPWeb2.AllowUnsafeUpdates = allowUnsafeUpdates;
				SPWeb parentWeb = sPWeb2.ParentWeb;
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.AddAndCustomizePages))
				{
					SPWeb.CopyPropertiesFromParentWebToWeb(parentWeb, sPWeb2, bCreateUniqueSubweb);
				}
				parentWeb.Close();
				ULS.SendTraceTag(1975265u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Site and root web created at {0}. Setting NeedsUpgrade=false for the rootweb", text2);
				if (sPWeb2.Site.CompatibilityLevel < 15)
				{
					SPManager.Instance.NeedsUpgradeFalsePreviousVersion(sPWeb2);
				}
				else
				{
					SPManager.Instance.NeedsUpgradeFalse(sPWeb2);
				}
			}
			catch (Exception e2)
			{
				SPWeb.HandleWebCreationException(text2, sPWeb, e2);
				throw;
			}
			return sPWeb2;
		}
	}

	private SPWeb CreateWeb(string strWebUrl)
	{
		SPWeb rootWeb = RootWeb;
		return CreateWeb(strWebUrl, null, null, rootWeb.Language, rootWeb.WebTemplate, bCreateUniqueSubweb: false, bConvertIfThere: false, Guid.Empty, Guid.Empty, createSystemCatalogs: true, Guid.Empty, null);
	}

	internal SPWeb CreateWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, bool bCreateUniqueSubweb, Guid webId, Guid rootFolderId, bool createSystemCatalogs, Guid appInstanceId, string appWebDomainId)
	{
		return CreateWeb(strWebUrl, strTitle, strDescription, nLCID, null, bCreateUniqueSubweb, bConvertIfThere: false, webId, rootFolderId, createSystemCatalogs, appInstanceId, appWebDomainId);
	}

	/// <summary>Returns the settings that are used for Self-Service Site Creation.</summary>
	/// <param name="bIsSscEnabled">true if Self-Service Site Creation is enabled for the site collection; otherwise, false.</param>
	/// <param name="bRequireSecondaryContact">true if a secondary owner is required for every site that is created by using Self-Service Site Creation; otherwise, false.</param>
	/// <param name="strInclusionExclusions">A string in XML format that contains URL namespaces that are included or excluded in the SharePoint Web application.</param>
	public void GetSelfServiceSiteCreationSettings(out bool bIsSscEnabled, out bool bRequireSecondaryContact, out string strInclusionExclusions)
	{
		bIsSscEnabled = WebApplication.SelfServiceSiteCreationEnabled;
		bRequireSecondaryContact = WebApplication.RequireContactForSelfServiceSiteCreation;
		strInclusionExclusions = WebApplication.Prefixes.ToXmlString();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string contactLogin, string contactName, string contactEmail, string quotaTemplate, SPSiteSubscription siteSubscription)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = ParentCompatibilityRange.DefaultCompatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = contactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = contactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = contactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		return SelfServiceCreateSite(sPSiteCollectionAddParameters);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string contactLogin, string contactName, string contactEmail, string quotaTemplate, SPSiteSubscription siteSubscription)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = contactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = contactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = contactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		return SelfServiceCreateSite(sPSiteCollectionAddParameters);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(SPSiteCollectionAddParameters param)
	{
		if (!WebApplication.SelfServiceSiteCreationEnabled)
		{
			throw new InvalidOperationException(SPResource.GetString(CultureInfo.CurrentCulture, "SscIsNotEnabled"));
		}
		if (!string.IsNullOrEmpty(param.WebTemplate))
		{
			SPWebTemplateCollection webTemplates = GetWebTemplates(param.LCID, param.CompatibilityLevel);
			SPWebTemplate sPWebTemplate = webTemplates[param.WebTemplate];
			if (sPWebTemplate.IsHideInSelfServiceCreation)
			{
				throw new InvalidOperationException(SPResource.GetString(CultureInfo.CurrentCulture, "SscIsNotEnabledForTemplate"));
			}
		}
		param.SSCRootWebUrl = Url;
		param.UseHostHeaderAsSiteName = HostHeaderIsSiteName;
		param.OverrideCompatibilityRestriction = false;
		if (param.WebTemplate != "GROUP#0" && string.IsNullOrEmpty(param.DenyPermMaskGroupId))
		{
			param.DenyPermMaskGroupId = "SSSCNoACP";
		}
		return WebApplication.Sites.Add(param);
	}

	/// <summary>Creates a site collection by using Self-Service Site Creation based on the specified quota template and other information.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the absolute URL for the site collection.</param>
	/// <param name="title">A string that contains the title for the site collection.</param>
	/// <param name="description">A string that contains the description for the site collection.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the locale ID.</param>
	/// <param name="webTemplate">A string that contains the name of the site definition to use to create the site collection.</param>
	/// <param name="ownerLogin">A string that contains the user name for the site collection owner.</param>
	/// <param name="ownerName">A string that contains the display name for the site collection owner.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address for the site collection owner.</param>
	/// <param name="contactLogin">A string that contains the user name for the secondary contact.</param>
	/// <param name="contactName">A string that contains the display name for the secondary contact.</param>
	/// <param name="contactEmail">A string that contains the e-mail address for the secondary contact.</param>
	/// <param name="quotaTemplate">A string that contains the name of the quota template.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string contactLogin, string contactName, string contactEmail, string quotaTemplate)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = WebApplication.CompatibilityRange.DefaultCompatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = contactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = contactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = contactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		return SelfServiceCreateSite(sPSiteCollectionAddParameters);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string contactLogin, string contactName, string contactEmail, string quotaTemplate)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = contactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = contactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = contactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		return SelfServiceCreateSite(sPSiteCollectionAddParameters);
	}

	/// <summary>Creates a site collection by using Self-Service Site Creation.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the absolute URL for the site collection.</param>
	/// <param name="title">A string that contains the title for the site collection.</param>
	/// <param name="description">A string that contains the description for the site collection.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the locale identifier (LCID).</param>
	/// <param name="webTemplate">A string that contains the name of the site definition to use to create the site collection.</param>
	/// <param name="ownerLogin">A string that contains the user name for the site collection owner.</param>
	/// <param name="ownerName">A string that contains the display name for the site collection owner.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address for the site collection owner.</param>
	/// <param name="contactLogin">A string that contains the user name for the secondary contact.</param>
	/// <param name="contactName">A string that contains the display name for the secondary contact.</param>
	/// <param name="contactEmail">A string that contains the e-mail address for the secondary contact.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSite SelfServiceCreateSite(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string contactLogin, string contactName, string contactEmail)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = WebApplication.CompatibilityRange.DefaultCompatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = contactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = contactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = contactEmail;
		return SelfServiceCreateSite(sPSiteCollectionAddParameters);
	}

	/// <summary>Returns the full URL for the specified server-relative URL.</summary>
	/// <returns>A string that contains the full URL.</returns>
	/// <param name="strUrl">A string that specifies the server-relative URL.</param>
	public string MakeFullUrl(string strUrl)
	{
		if (strUrl == null)
		{
			throw new ArgumentNullException("strUrl");
		}
		strUrl = strUrl.Trim();
		StringBuilder stringBuilder = new StringBuilder(512);
		if (strUrl.StartsWith("/"))
		{
			stringBuilder.Append(Protocol);
			stringBuilder.Append("//");
			stringBuilder.Append(HostName);
			if ((Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "http:") && Port != 80) || (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "https:") && Port != 443))
			{
				stringBuilder.Append(":");
				stringBuilder.Append(Port);
			}
			stringBuilder.Append(strUrl);
		}
		else
		{
			stringBuilder.Append(Url);
			if (strUrl != "")
			{
				stringBuilder.Append("/");
				stringBuilder.Append(strUrl);
			}
		}
		if (stringBuilder[stringBuilder.Length - 1] == '/')
		{
			stringBuilder.Remove(stringBuilder.Length - 1, 1);
		}
		return stringBuilder.ToString();
	}

	internal bool IsValidWebUrl(string strWebUrl)
	{
		if (strWebUrl.StartsWith("/"))
		{
			return Microsoft.SharePoint.Utilities.SPUtility.StsStartsWith(strWebUrl, ServerRelativeUrl);
		}
		return true;
	}

	/// <summary>Deletes the site collection from the server.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Delete()
	{
		Delete(bDeleteADAccounts: false);
	}

	/// <summary>Deletes the site collection from the server and removes the site collection users from Active Directory Domain Services (ADDS) if <paramref name="bDeleteADAccounts" /> is true.</summary>
	/// <param name="bDeleteADAccounts">true to remove the site collection users from ADDS; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Delete(bool bDeleteADAccounts)
	{
		Delete(bDeleteADAccounts, gradualDelete: false);
	}

	/// <param name="deleteADAccounts"></param>
	/// <param name="gradualDelete"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Delete(bool deleteADAccounts, bool gradualDelete)
	{
		Delete(deleteADAccounts, gradualDelete, deleteIsForMigration: false);
	}

	internal void Delete(bool deleteADAccounts, bool gradualDelete, bool deleteIsForMigration)
	{
		SPSiteDeleteFlags sPSiteDeleteFlags = SPSiteDeleteFlags.None;
		if (deleteADAccounts)
		{
			sPSiteDeleteFlags |= SPSiteDeleteFlags.DeleteADAccounts;
		}
		if (!gradualDelete)
		{
			sPSiteDeleteFlags |= SPSiteDeleteFlags.ImmediateDelete;
		}
		if (deleteIsForMigration)
		{
			sPSiteDeleteFlags |= SPSiteDeleteFlags.DeleteIsForMigration;
		}
		Delete(sPSiteDeleteFlags);
	}

	internal void Delete(SPSiteDeleteFlags flags)
	{
		using (new SPMonitoredScope("SPSite Delete", TraceSeverity.Medium))
		{
			bool flag = 0 != (SPSiteDeleteFlags.DeleteADAccounts & flags);
			bool flag2 = 0 == (SPSiteDeleteFlags.ImmediateDelete & flags);
			bool bSiteRecycleBinEnabled = (SPSiteDeleteFlags.ExpireInRecycleBin & flags) == 0 && ContentDatabase.IsSiteRestoreCapable;
			bool flag3 = 0 != (SPSiteDeleteFlags.DeleteIsForMigration & flags);
			if (flag2)
			{
				ULS.SendTraceTag(1647718452u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Scheduling the site at {0} (ID = {1}) for deletion and {2} AD accounts.", Url, ID.ToString(), flag ? "deleting" : "not deleting");
			}
			else
			{
				ULS.SendTraceTag(946155825u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Deleting the site at {0} and {1} AD accounts.", Url, flag ? "deleting" : "not deleting");
			}
			if ((Flags & BitField.tenantAdministrationSite) != 0 && !flag3)
			{
				SPTenantAdmin.RemoveTenantAdministrationSiteId(SiteSubscription);
			}
			Request.DeleteSite(Url, flag, flag2, bSiteRecycleBinEnabled, flag3);
			ContentDatabase.UpdateSiteCount(ContentDatabase.CurrentSiteCount - 1);
			InvalidateCacheEntry(new Uri(Url), ID);
			if (!flag2)
			{
				SPApp.SuperuserUninstallEntireSite(ID, SqlSession, ContentDatabase.Id);
			}
		}
	}

	internal PersistentSqlSession CreatePersistentSqlSession()
	{
		return ContentDatabase.CreatePersistentSessionForPartitionKey(PartitionKey);
	}

	internal TransactionalSqlSession CreateTransactionalSession()
	{
		return ContentDatabase.CreateTransactionalSessionForPartitionKey(PartitionKey);
	}

	internal void SetRequest(SPRequest request)
	{
		if (m_Request != null)
		{
			m_Request.Dispose();
		}
		m_Request = request;
	}

	private void SaveProps()
	{
		Request.SetSiteProps(Url, m_OwnerID, m_nSecondaryContactID);
	}

	internal void SetQuota(long storageMaxLevel, long storageWarningLevel, long diskUsed, ulong subSettingsCacheFlags, int rootWebTemplateId)
	{
		m_DiskUsed = diskUsed;
		m_DiskQuota = storageMaxLevel;
		m_DiskWarning = storageWarningLevel;
		m_subSettingsCacheFlags = (long)subSettingsCacheFlags;
		m_rootWebTemplateId = rootWebTemplateId;
		m_bQuotaPropertiesInited = true;
	}

	internal void ApplyQuotaForSSC(SPQuota quota)
	{
		Request.SetSiteQuota(DefaultPageUrl, quota.QuotaID, quota.StorageMaximumLevel, quota.StorageWarningLevel, quota.InvitedUserMaximumLevel, quota.UserCodeMaximumLevel, quota.UserCodeWarningLevel, bForSSC: true);
		m_Quota = null;
	}

	internal void ResetRootWebOnDispose()
	{
		m_rootWeb = null;
		m_rootWebCreated = false;
	}

	internal void ResetRootWeb()
	{
		if (m_rootWebCreated && m_rootWeb != null)
		{
			m_rootWeb.Dispose();
		}
	}

	internal void MakeSiteCanOnlyShareToSiteMembers()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MakeSiteCanOnlyShareToSiteMembers", TaggingUtilities.ReserveTag(7722883u), TaggingUtilities.ReserveTag(7722884u), TaggingUtilities.ReserveTag(7722885u), SPLogType.Diagnostic);
		foreach (SPWeb allWeb in AllWebs)
		{
			allWeb.MembersCanShare = false;
			allWeb.Update();
			allWeb.Dispose();
		}
		foreach (SPGroup siteGroup in RootWeb.SiteGroups)
		{
			siteGroup.AllowMembersEditMembership = false;
			siteGroup.Update();
		}
		sPReliabilityMonitor.Success();
	}

	/// <summary>Refreshes the e-mailed–enabled objects of the site collection.</summary>
	public void RefreshEmailEnabledObjects()
	{
		foreach (SPWeb allWeb in AllWebs)
		{
			List<SPList> list = new List<SPList>();
			foreach (SPList list2 in allWeb.Lists)
			{
				if (list2.EmailAlias != null)
				{
					list.Add(list2);
				}
			}
			foreach (SPList item in list)
			{
				try
				{
					item.SilentlyIgnoreUnavailableEmailAliases = true;
					item.RefreshEmailAlias();
					item.Update();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1630827830u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Refreshing e-mail alias for list id {0} failed with the following error: {1}", item.InternalName, ex.ToString());
				}
			}
		}
		foreach (SPGroup siteGroup in RootWeb.SiteGroups)
		{
			if (siteGroup.DistributionGroupAlias != null)
			{
				siteGroup.UpdateDistributionGroupProperties();
				siteGroup.ResynchronizeDistributionGroup();
			}
		}
	}

	internal void SetFlags(BitField bitFlags)
	{
		SaveFlags(bitFlags, bitFlags);
	}

	internal void SaveFlags(BitField bitFlags, BitField bitMask)
	{
		SaveFlags(bitFlags, bitMask, requireCentralAdmin: true);
	}

	internal void SaveFlags(BitField bitFlags, BitField bitMask, bool requireCentralAdmin)
	{
		VerifyAttachState();
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		try
		{
			Request.SetSiteFlags(Url, (uint)bitFlags, (uint)bitMask, requireCentralAdmin);
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
	}

	internal void SaveFlags2(SiteFlags2Field bitFlags2, SiteFlags2Field bitMask, bool requireCentralAdmin)
	{
		VerifyAttachState();
		if (!ContentDatabase.SupportsAllSitesFlags2)
		{
			throw new NotSupportedException();
		}
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		try
		{
			Request.SetSiteFlags2(Url, (uint)bitFlags2, (uint)bitMask, requireCentralAdmin);
			m_siteFlags2 = SiteFlags2Field.Invalid;
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
	}

	internal void CacheDenyMask(SPBasePermissions deny, uint minutesSinceDenyMaskUpdate, string denyPermMaskGroupId, bool isTenantStore)
	{
		m_maskDenyPermissionsGroupId = denyPermMaskGroupId;
		m_maskDenyPermissionsGroupIdInited = true;
		bool flag = false;
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		if (globalSnapshot != null)
		{
			IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.NoACP, new KeyValuePair<string, string>[0]);
			if (expFeature != null && expFeature.Enabled && ContentDatabase.Farm != null && !ContentDatabase.Farm.ServerDebugFlags.Contains(111))
			{
				flag = true;
			}
		}
		ULS.SendTraceTag(3973458u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, string.Format(CultureInfo.InvariantCulture, "For site '{0}' the NoACP flight is currently {1} enabled.", new object[2]
		{
			Url,
			flag ? string.Empty : "not "
		}));
		double totalMinutes = WebApplication.WebService.DenyPermissionsMaskRefreshInterval.TotalMinutes;
		bool flag2 = (double)minutesSinceDenyMaskUpdate > totalMinutes;
		ULS.SendTraceTag(3973459u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "For site '" + Url + "' the last DenyPermissionsMask occurred " + minutesSinceDenyMaskUpdate + " minutes ago. The service's refresh interval is " + (totalMinutes + 1.0).ToString(CultureInfo.InvariantCulture) + " minutes.");
		bool flag3 = (m_bitField & BitField.readOnlyLock) != 0;
		ULS.SendTraceTag(3973460u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Site '" + Url + "' is " + (flag3 ? string.Empty : "not") + " in a read-only state.");
		bool flag4 = SiteSubscription != null;
		ULS.SendTraceTag(4494864u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Site '" + Url + "' has " + (flag4 ? "a" : "NO") + " subscription.");
		ULS.SendTraceTag(5601093u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "Site '" + Url + "' is " + (isTenantStore ? string.Empty : "not") + " a tenant store.");
		if (flag && flag2 && !flag3 && flag4 && !isTenantStore)
		{
			ULS.SendTraceTag(3973461u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Decided to re-cache the DenyPermissionMask for site '" + Url + "'");
			string portalUrl = null;
			string parentSiteUrl = null;
			SPSelfServiceCreateHelper.GetPortalUrlForTenant(SiteSubscription, out portalUrl);
			SPSelfServiceCreateHelper.GetParentSiteUrlFromTenant(SiteSubscription, out parentSiteUrl);
			if (!string.IsNullOrEmpty(parentSiteUrl))
			{
				parentSiteUrl = parentSiteUrl.TrimStart('/');
			}
			string text = portalUrl + parentSiteUrl;
			ULS.SendTraceTag(3973462u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "The SSSC URL is '" + text + "'");
			string text2 = deny.ToString();
			bool isValid = false;
			SPBasePermissions aCPAdjustedPermissionsForSite = SPCollaborationTypesHelper.GetACPAdjustedPermissionsForSite(SiteSubscription, this, deny, out isValid, text, DenyPermissionsMaskGroupId);
			string text3 = aCPAdjustedPermissionsForSite.ToString();
			if (text3 != text2)
			{
				ULS.SendTraceTag(3973463u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "For site '" + Url + "' the DenyPermissionsMask changed from '" + text2 + "' to '" + text3 + "'");
			}
			else
			{
				ULS.SendTraceTag(3973464u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "For site '" + Url + "' the DenyPermissionsMask is unchanged: '" + text2 + "'");
			}
			if (isValid)
			{
				ULS.SendTraceTag(4494865u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "The interpretation of the site subscription is valid for site '" + Url);
				using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
				{
					bool allowUnsafeUpdates = AllowUnsafeUpdates;
					try
					{
						AllowUnsafeUpdates = true;
						using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.FullMask))
						{
							Request.SetSiteDenyPermMask(Url, (ulong)aCPAdjustedPermissionsForSite, bNoAdminCheck: true);
						}
						m_maskDenyPermissions = aCPAdjustedPermissionsForSite;
						m_bDenyMaskInited = true;
						ULS.SendTraceTag(3973465u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Successfully re-cached the DenyPermissionMask for site '" + Url);
						return;
					}
					catch (Exception ex)
					{
						try
						{
							ULS.SendTraceTag(4060639u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Exception encountered while updating the DenyPermissionsMask" + ex.ToString());
							return;
						}
						catch
						{
							return;
						}
					}
					finally
					{
						AllowUnsafeUpdates = allowUnsafeUpdates;
					}
				}
			}
			ULS.SendTraceTag(4494866u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.VerboseEx, "The interpretation of the site subscription is NOT valid for site '" + Url);
		}
		else
		{
			m_maskDenyPermissions = deny;
			m_bDenyMaskInited = true;
		}
	}

	internal bool ConfirmUsage(bool fDisableDeadSiteCheck)
	{
		Request.ConfirmUsage(Url, fDisableDeadSiteCheck);
		return true;
	}

	/// <summary>Certifies that the site collection is in use.</summary>
	/// <returns>The ConfirmUsage method always returns true.</returns>
	public bool ConfirmUsage()
	{
		return ConfirmUsage(fDisableDeadSiteCheck: false);
	}

	/// <summary>Returns information about storage management for the site collection.</summary>
	/// <returns>A System.Data.DataTable object that contains the storage information</returns>
	/// <param name="ltVar">An <see cref="T:Microsoft.SharePoint.SPSite.StorageManagementInformationType" /> value that specifies the kind of storage management data to display.</param>
	/// <param name="sordVar">An <see cref="T:Microsoft.SharePoint.SPSite.StorageManagementSortOrder" /> value that specifies the direction in which items are sorted on the page.</param>
	/// <param name="soVar">An <see cref="T:Microsoft.SharePoint.SPSite.StorageManagementSortedOn" /> value that specifies whether items on the page are sorted by size or by date.</param>
	/// <param name="nMaxResults">An unsigned 32-bit integer that specifies the maximum number of results to return.</param>
	[Obsolete("SPSite.StorageManagementInformation is expensive; avoid using it.")]
	public DataTable StorageManagementInformation(StorageManagementInformationType ltVar, StorageManagementSortOrder sordVar, StorageManagementSortedOn soVar, uint nMaxResults)
	{
		DataTable dataTable = null;
		switch (ltVar)
		{
		case StorageManagementInformationType.List:
			GetSortedListInformation(ListType.List, soVar, sordVar, nMaxResults, out dataTable);
			break;
		case StorageManagementInformationType.DocumentLibrary:
			GetSortedListInformation(ListType.DocumentLibrary, soVar, sordVar, nMaxResults, out dataTable);
			break;
		case StorageManagementInformationType.Document:
			GetSortedDocInformation(soVar, sordVar, nMaxResults, out dataTable);
			break;
		default:
			throw new Exception();
		}
		return dataTable;
	}

	private void GetSortedListInformation(ListType ltVar, StorageManagementSortedOn soVar, StorageManagementSortOrder sordVar, uint nMaxResults, out DataTable dataTable)
	{
		uint num = 0u;
		if (sordVar == StorageManagementSortOrder.Increasing)
		{
			num |= 0x10;
		}
		num = ((soVar != StorageManagementSortedOn.Size) ? (num | 3) : num);
		RootWeb.Request.GetSiteItemSizes(RootWeb.Url, (uint)ltVar, num, nMaxResults, out var pvarSizeDataSet);
		object[,] objRawData = (object[,])pvarSizeDataSet;
		StorageManagementListColumns storageManagementListColumns = StorageManagementListColumns.Size;
		if (objRawData != null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.LoadDataTable(storageManagementListColumns.GetType(), ref objRawData, out dataTable);
		}
		else
		{
			dataTable = new DataTable();
		}
	}

	private void GetSortedDocInformation(StorageManagementSortedOn soVar, StorageManagementSortOrder sordVar, uint nMaxResults, out DataTable dataTable)
	{
		uint num = 0u;
		if (sordVar == StorageManagementSortOrder.Increasing)
		{
			num |= 0x10;
		}
		num = ((soVar != StorageManagementSortedOn.Size) ? (num | 1) : num);
		RootWeb.Request.GetSiteItemSizes(RootWeb.Url, 0u, num, nMaxResults, out var pvarSizeDataSet);
		object[,] objRawData = (object[,])pvarSizeDataSet;
		StorageManagementDocColumns storageManagementDocColumns = StorageManagementDocColumns.TotalSize;
		if (objRawData != null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.LoadDataTable(storageManagementDocColumns.GetType(), ref objRawData, out dataTable);
		}
		else
		{
			dataTable = new DataTable();
		}
	}

	private void RemoveShareByEmailUsers()
	{
		List<int> list = new List<int>();
		int iD = Owner.ID;
		foreach (SPUser siteUser in RootWeb.SiteUsers)
		{
			if (!siteUser.IsShareByEmailGuestUser)
			{
				continue;
			}
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers) && iD == siteUser.ID && RootWeb.SiteAdministrators.Count > 1)
			{
				Dictionary<string, object> dictionary = new Dictionary<string, object>();
				dictionary.Add("Site Url:", Url);
				dictionary.Add("Current Owner:", siteUser.LoginName);
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("RemoveShareByEmailUsers Encountered Owner Change for Site. Current Owner is an external User", TaggingUtilities.ReserveTag(8778387u), TaggingUtilities.ReserveTag(8778388u), TaggingUtilities.ReserveTag(8778389u), SPLogType.Diagnostic, dictionary);
				try
				{
					siteUser.IsSiteAdmin = false;
					siteUser.Update();
					using (SPSite sPSite = new SPSite(Url))
					{
						iD = sPSite.Owner.ID;
					}
					sPReliabilityMonitor.Success(dictionary);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8778390u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "RemoveShareByEmailUsers: Error when changing owner for site [{0}]. Current Owner:[{1}]. Exception:{2}", Url, siteUser.LoginName, ex.Message);
					sPReliabilityMonitor.UnexpectedFailure(ex, dictionary);
					throw ex;
				}
			}
			list.Add(siteUser.ID);
		}
		if (list.Count > 0)
		{
			RootWeb.SiteUsers.RemoveCollection(list.ToArray());
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	internal SPStorageMetricsResult GetStorageMetrics(string rootPath, StorageMetricsOrderByColumn sortColumn, bool bOrderAscending)
	{
		if (rootPath == null)
		{
			throw new ArgumentException(SPResource.GetString("InvalidPath", rootPath));
		}
		rootPath = rootPath.Trim();
		if (rootPath.StartsWith("/", StringComparison.Ordinal))
		{
			rootPath = rootPath.Substring(1);
		}
		string text = ServerRelativeUrl.Substring(1);
		string bstrRootUrl = string.Format(CultureInfo.InvariantCulture, "{0}{1}{2}", new object[3]
		{
			text,
			(!string.IsNullOrEmpty(rootPath) && !string.IsNullOrEmpty(text)) ? "/" : "",
			rootPath
		});
		DataTable dataTable = null;
		uint pdwRowCount = 0u;
		uint pdwRowCountPDN = 0u;
		RootWeb.Request.GetStorageMetrics(bstrRootUrl, (uint)sortColumn, bOrderAscending, out pdwRowCount, out var pvarSizeDataSet, out pdwRowCountPDN, out var pvarSizeDataSetPDN);
		Dictionary<string, string> dictionary = null;
		if (pvarSizeDataSetPDN != null && pdwRowCountPDN != 0)
		{
			dictionary = new Dictionary<string, string>();
			DataTable dataTable2 = new DataTable();
			dataTable2.Locale = CultureInfo.InvariantCulture;
			dataTable2.Columns.Add("Url", typeof(string));
			dataTable2.Columns.Add("Title", typeof(string));
			object[,] objRawData = (object[,])pvarSizeDataSetPDN;
			Microsoft.SharePoint.Utilities.SPUtility.LoadDataTable(ref objRawData, ref dataTable2, (int)pdwRowCountPDN);
			for (int i = 0; i < (int)pdwRowCountPDN; i++)
			{
				string text2 = (string)dataTable2.Rows[i][0];
				int startIndex = ((text2.Length > text.Length && text.Length > 0) ? (text.Length + 1) : text.Length);
				dictionary.Add(text2.Substring(startIndex), (string)dataTable2.Rows[i][1]);
			}
		}
		SPStorageMetricsResult result = null;
		if (pvarSizeDataSet != null && pdwRowCount != 0)
		{
			dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			string[] names = Enum.GetNames(typeof(SPStorageMetricsItem.StorageMetricsColumns));
			for (int j = 0; j < names.Length; j++)
			{
				dataTable.Columns.Add(names[j], SPStorageMetricsItem.StorageMetricsColumnTypes[j]);
			}
			object[,] objRawData2 = (object[,])pvarSizeDataSet;
			Microsoft.SharePoint.Utilities.SPUtility.LoadDataTable(ref objRawData2, ref dataTable, (int)pdwRowCount);
			result = new SPStorageMetricsResult(rootPath, dataTable, dictionary);
		}
		return result;
	}

	/// <summary>Returns the number of items in the recycle bin and its size as output parameters.  </summary>
	/// <param name="itemCount">A 32-bit integer that indicates the number of items in the recycle bin.</param>
	/// <param name="size">A long integer that indicates the size of the recycle bin.  </param>
	public void GetRecycleBinStatistics(out int itemCount, out long size)
	{
		Request.GetAdminRecycleBinStatistics(DefaultPageUrl, out itemCount, out size);
	}

	private bool IsRecycleBinEmpty()
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_IsRecycleBinEmpty(SiteId))
		{
			SqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue == 1)
			{
				return true;
			}
		}
		return false;
	}

	/// <summary>Returns a collection of recycle bin items based on the specified query. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRecycleBinItemCollection" /> object that represents a collection of recycle bin items.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPRecycleBinQuery" /> object that represents a query on items in the recycle bin. </param>
	public SPRecycleBinItemCollection GetRecycleBinItems(SPRecycleBinQuery query)
	{
		return SPRecycleBinUtility.GetRecycleBinItems(this, null, query);
	}

	/// <summary>Returns the first 1000 changes listed in the current change log for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	public SPChangeCollection GetChanges()
	{
		return GetChanges(new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true));
	}

	/// <summary>Returns a collection of changes, starting from a particular point in the change log.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes that have occurred in the site collection after the date and time that are specified by the change token.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time. An <see cref="T:Microsoft.SharePoint.SPException" /> exception is thrown if the token refers to a time before the start of the current change log. To start at the beginning of the change log, pass a null token.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes that have been logged over a specified period of time.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes.</returns>
	/// <param name="changeToken">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies a starting date and time.</param>
	/// <param name="changeTokenEnd">An <see cref="T:Microsoft.SharePoint.SPChangeToken" /> object that specifies an ending date and time.</param>
	public SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd)
	{
		return GetChanges(changeToken, changeTokenEnd, ignoreStartNotFoundError: false, 1000L, includeInternalSecurityPolicyChanges: false);
	}

	internal SPChangeCollection GetChanges(SPChangeToken changeToken, SPChangeToken changeTokenEnd, bool ignoreStartNotFoundError, long fetchLimit, bool includeInternalSecurityPolicyChanges)
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: true);
		sPChangeQuery.ChangeTokenStart = changeToken;
		sPChangeQuery.ChangeTokenEnd = changeTokenEnd;
		sPChangeQuery.IgnoreStartTokenNotFoundError = ignoreStartNotFoundError;
		sPChangeQuery.FetchLimit = fetchLimit;
		sPChangeQuery.IncludeInternalSecurityPolicyChanges = includeInternalSecurityPolicyChanges;
		return new SPChangeCollection(this, sPChangeQuery);
	}

	/// <summary>Returns a collection of changes from the change log filtered by the specified query.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPChangeCollection" /> object that represents the changes recorded for the site collection, filtered by the specified query. The maximum number of changes that can be returned in a single collection is 1000.</returns>
	/// <param name="query">An <see cref="T:Microsoft.SharePoint.SPChangeQuery" /> object that represents the query.</param>
	[ClientCallable]
	public SPChangeCollection GetChanges(SPChangeQuery query)
	{
		return new SPChangeCollection(this, query);
	}

	internal void LogChange(SPChangeCollection.SPChangeTypeSQL type, SPChangeCollection.SPChangeObjectType o)
	{
		LogChange(type, o, null, null);
	}

	internal void LogChange(SPChangeCollection.SPChangeTypeSQL type, SPChangeCollection.SPChangeObjectType o, SPWeb web, SPList list)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_LogChange(ID, web?.ID, list?.ID, null, null, null, null, null, (int)type, (int)o, null, null, null, null, null, Microsoft.SharePoint.Utilities.SPUtility.GetCurrentThreadUserLogin(fFallbackToEnv: true));
		SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	internal SPWorkItemCollection GetActiveWorkItems(Guid workItemType)
	{
		return new SPWorkItemCollection(this, workItemType);
	}

	/// <summary>Adds a work item to the site collection.  </summary>
	/// <returns>A GUID that identifies the work item.</returns>
	/// <param name="gWorkItemId">A GUID that identifies the work item.  </param>
	/// <param name="schdDateTime">A System.DateTime object that represents the date and time at which the work item takes place.  </param>
	/// <param name="gWorkItemType">A GUID that specifies the work item type.    </param>
	/// <param name="gWebId">A GUID that specifies the Web site that is associated with the work item.    </param>
	/// <param name="gParentId">A GUID that identifies the parent of the work item.  </param>
	/// <param name="nItemId">A 32-bit integer that identifies a list item that is associated with the work item. </param>
	/// <param name="fSetWebId">true to set the Web identifier; otherwise, false.</param>
	/// <param name="gItemGuid">A GUID that specifies a list item that is associated with the work item. Might return null if the work item was created without a list item ID (for example, an alerts work item).</param>
	/// <param name="gBatchId">A GUID that specifies a context identifier for the job work item engine. The value can vary depending on the job type; for example, for alerts it might store a user ID but for workflow it would store a workflow ID.</param>
	/// <param name="nUserId">A 32-bit integer index that identifies an SPUser object that represents the user who is responsible for scheduling the work item.</param>
	/// <param name="rgbBinaryPayload">A byte array that specifies a binary payload.</param>
	/// <param name="strTextPayload">A string that specifies a text payload.</param>
	/// <param name="gProcessingId">A GUID that identifies the processing of the work item.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AddWorkItem(Guid gWorkItemId, DateTime schdDateTime, Guid gWorkItemType, Guid gWebId, Guid gParentId, int nItemId, bool fSetWebId, Guid gItemGuid, Guid gBatchId, int nUserId, byte[] rgbBinaryPayload, string strTextPayload, Guid gProcessingId)
	{
		return AddWorkItem(gWorkItemId, schdDateTime, gWorkItemType, gWebId, gParentId, nItemId, fSetWebId, gItemGuid, gBatchId, nUserId, rgbBinaryPayload, strTextPayload, gProcessingId, useExponentialRetryBackOff: true);
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AddWorkItem(Guid gWorkItemId, DateTime schdDateTime, Guid gWorkItemType, Guid gWebId, Guid gParentId, int nItemId, bool fSetWebId, Guid gItemGuid, Guid gBatchId, int nUserId, byte[] rgbBinaryPayload, string strTextPayload, Guid gProcessingId, bool useExponentialRetryBackOff)
	{
		return AddWorkItem(gWorkItemId, schdDateTime, gWorkItemType, Guid.Empty, gWebId, gParentId, nItemId, fSetWebId, gItemGuid, gBatchId, nUserId, rgbBinaryPayload, strTextPayload, gProcessingId, useExponentialRetryBackOff);
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public Guid AddWorkItem(Guid gWorkItemId, DateTime schdDateTime, Guid gWorkItemType, Guid gWorkItemSubType, Guid gWebId, Guid gParentId, int nItemId, bool fSetWebId, Guid gItemGuid, Guid gBatchId, int nUserId, byte[] rgbBinaryPayload, string strTextPayload, Guid gProcessingId, bool useExponentialRetryBackOff)
	{
		try
		{
			PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
			permissionSet.Demand();
		}
		catch (SecurityException inner)
		{
			throw new UnauthorizedAccessException(SPResource.GetString("UserCannotAddWorkItem"), inner);
		}
		if (!RootWeb.CurrentUser.IsSiteAdmin)
		{
			throw new UnauthorizedAccessException(SPResource.GetString("UserCannotAddWorkItem"));
		}
		if (gWorkItemType == SPWorkflowGUIDs.WorkItemHostType)
		{
			throw new NotSupportedException();
		}
		if (gWorkItemId == Guid.Empty)
		{
			gWorkItemId = Guid.NewGuid();
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_AddWorkItem(gWorkItemId, schdDateTime, gWorkItemType, gWorkItemSubType, ProcessingId: gProcessingId, SiteId: ID, ParentId: gParentId.ToByteArray(), UserId: nUserId, WebId: gWebId.ToByteArray(), ItemGuid: gItemGuid.ToByteArray(), BatchId: gBatchId.ToByteArray(), BinaryPayload: rgbBinaryPayload, TextPayload: strTextPayload, ExponentialRetryBackOff: useExponentialRetryBackOff ? true : false, ItemId: nItemId, AutoDeleteOld: null);
		SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new SPException("Unable to add WorkItem");
		}
		return gWorkItemId;
	}

	/// <summary>Returns the individual work items, number of columns, and number of rows in the specified work item collection as output parameters.  </summary>
	/// <param name="workItems">An <see cref="T:Microsoft.SharePoint.SPWorkItemCollection" /> object that represents the collection of work items.  </param>
	/// <param name="pdwColCount">A 32-bit unsigned integer that specifies the number of work item columns.  </param>
	/// <param name="pdwRowCount">A 32-bit unsigned integer that specifies the number of work item rows.    </param>
	/// <param name="pvarWorkItems">The individual work items.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void GetWorkItems(SPWorkItemCollection workItems, out uint pdwColCount, out uint pdwRowCount, out object pvarWorkItems)
	{
		if (workItems == null)
		{
			throw new ArgumentNullException("workItems");
		}
		pdwColCount = 0u;
		pdwRowCount = 0u;
		pvarWorkItems = null;
		try
		{
			SPRequest request = Request;
			Guid pWorkItemType = workItems.WorkItemType;
			Guid pBatchId = workItems.DefaultBatchId;
			if (workItems.GetAllWorkItems)
			{
				Guid pParentId = workItems.ParentId;
				request.GetWorkItemsAsSafeArray(Url, ref pParentId, ref pWorkItemType, ref pBatchId, out pdwColCount, out pdwRowCount, out pvarWorkItems);
			}
			else
			{
				request.GetRunnableWorkItemsAsSafeArray(workItems.ProcessingId, Url, ref pWorkItemType, ref pBatchId, SPWebService.ContentService.WorkItemEventDeliveryBatchSize, SPWebService.ContentService.WorkItemEventDeliveryThrottle, out pdwColCount, out pdwRowCount, out pvarWorkItems);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(959541617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Error getting work items for site {0}. {1}", Url, ex.Message);
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void GetWorkItemsForUser(SPWorkItemCollection workItems, int userId, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		if (userId < 0)
		{
			throw new ArgumentException(null, "userId");
		}
		ContentDatabase.GetWorkItemsForUser(workItems, ID, userId, out dwColCount, out dwRowCount, out varWorkItems);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	void ISPWorkItemHost.GetWorkItemsWithPayload(SPWorkItemCollection workItems, int userId, Guid subType, string textPayload, out uint dwColCount, out uint dwRowCount, out object varWorkItems)
	{
		if (userId < 0)
		{
			throw new ArgumentException(null, "userId");
		}
		if (string.IsNullOrEmpty(textPayload))
		{
			throw new ArgumentNullException("textPayload");
		}
		ContentDatabase.GetWorkItemsWithPayload(workItems, ID, userId, subType, textPayload, out dwColCount, out dwRowCount, out varWorkItems);
	}

	/// <summary>Recalculates the storage that is used by the site collection.  </summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RecalculateStorageUsed()
	{
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		try
		{
			Request.RecalculateSiteDiskUsed(Url);
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RecalculateStorageMetrics()
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new UnauthorizedAccessException();
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_RecalculateStorageMetricsForSite(ID);
		sPSqlCommand.CommandTimeout = 0;
		SqlSession.ExecuteNonQuery(sPSqlCommand);
	}

	private SPRequest GetSPRequest()
	{
		SPRequest sPRequest = SPGlobal.CreateSPRequestAndSetIdentity(this, string.Format(CultureInfo.InvariantCulture, "SPSite: {0}", new object[1] { DefaultPageUrl }), !m_bAdministratorOperationMode, DefaultPageUrl, m_bAdministratorOperationMode, m_UserToken, m_appPrincipalToken, m_UserName, IgnoreTokenTimeout, m_bAsAnonymous);
		PreinitializeServer(sPRequest);
		return sPRequest;
	}

	/// <summary>Returns a Boolean value indicates whether the user has permissions for the specified set of rights.  </summary>
	/// <returns>true if the user has permissions for the specified set of rights; otherwise, false.</returns>
	/// <param name="acl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents an access control list.  </param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies base permissions for the site collection.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public bool DoesUserHavePermissions(SPReusableAcl acl, SPBasePermissions permissionMask)
	{
		if (acl == null)
		{
			throw new ArgumentNullException("acl");
		}
		return (acl.GetEffectiveRightsForCurrentUser(RootWeb.Request, RootWeb.DefaultUrl) & permissionMask) == permissionMask;
	}

	/// <summary>Returns a Boolean value that indicates whether the user has permissions for the specified Web site and set of rights.   </summary>
	/// <returns>true if the user has permissions for the specified set of rights; otherwise, false. The permissions are checked against the reusable ACL, and the results do not depend on the specified <see cref="T:Microsoft.SharePoint.SPWeb" /> object. If you do not specify an <see cref="T:Microsoft.SharePoint.SPWeb" /> object, Windows SharePoint Services uses the root Web site in the site collection. If you already initialized an <see cref="T:Microsoft.SharePoint.SPWeb" /> object, specifying it can improve performance because you do not need to initialize the root Web site.</returns>
	/// <param name="acl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents a reusable access control list (ACL).  </param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies base permissions for the site collection.  </param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents a SharePoint Web site.  </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public bool DoesUserHavePermissions(SPReusableAcl acl, SPBasePermissions permissionMask, SPWeb web)
	{
		if (acl == null)
		{
			throw new ArgumentNullException("acl");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return (acl.GetEffectiveRightsForCurrentUser(web.Request, web.DefaultUrl) & permissionMask) == permissionMask;
	}

	/// <summary>Returns the actual permissions that the current user has for the specified Access Control List (ACL).  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies base permissions for the site collection.  </returns>
	/// <param name="acl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents an access control list.    </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPBasePermissions GetEffectiveRightsForAcl(SPReusableAcl acl)
	{
		if (acl == null)
		{
			throw new ArgumentNullException("acl");
		}
		return acl.GetEffectiveRightsForCurrentUser(RootWeb.Request, RootWeb.DefaultUrl);
	}

	/// <summary>Returns the actual permissions that the current user has for the specified access control list (ACL).</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies base permissions for the site and ACL.  </returns>
	/// <param name="acl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents an ACL.</param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents a Web site. The Web site that you specify serves as a helper object that is used to calculate permission on the specified ACL. Specifying a Web site improves performance by eliminating the need to recreate the root Web site object.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPBasePermissions GetEffectiveRightsForAcl(SPReusableAcl acl, SPWeb web)
	{
		if (acl == null)
		{
			throw new ArgumentNullException("acl");
		}
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return acl.GetEffectiveRightsForCurrentUser(web.Request, web.DefaultUrl);
	}

	/// <summary>Returns the reusable access control list (ACL) for the specified scope.  </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the access control list.      </returns>
	/// <param name="scopeId">A GUID that identifies the scope.    </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPReusableAcl GetReusableAclForScope(Guid scopeId)
	{
		return new SPReusableAcl(Request, DefaultPageUrl, scopeId, requirePermissionCheck: true);
	}

	/// <summary>Returns the reusable access control lists (ACLs) for the site collection.</summary>
	/// <returns>A collection of the reusable ACLs of the site collection.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public IDictionary<Guid, SPReusableAcl> GetAllReusableAcls()
	{
		return SPReusableAcl.GetAllReusableAclsForSite(this, 10000);
	}

	/// <summary>Returns the reusable access control lists (ACLs) of the site collection up to a specified limit.</summary>
	/// <returns>A System.Collections.Generic.IDictionary interface that represents the collection of reusable ACLs of the site collection.</returns>
	/// <param name="maximumNumberToFetch">A 32-bit integer that specifies the maximum number of ACLs to return. If the number of unique ACLs in the site collection exceeds the value specified by <paramref name="maximumNumberToFetch" />, nothing is returned.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public IDictionary<Guid, SPReusableAcl> GetAllReusableAcls(int maximumNumberToFetch)
	{
		return SPReusableAcl.GetAllReusableAclsForSite(this, maximumNumberToFetch);
	}

	/// <summary>Checks the permissions for a given set of rights and throws an Unauthorized Access exception if the permission check fails.</summary>
	/// <param name="acl">An <see cref="T:Microsoft.SharePoint.SPReusableAcl" /> object that represents the reusable access control list of the site collection.</param>
	/// <param name="permissionMask">An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that specifies base permissions for the site collection.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void CheckForPermissions(SPReusableAcl acl, SPBasePermissions permissionMask)
	{
		if (!DoesUserHavePermissions(acl, permissionMask))
		{
			UnauthorizedAccessException ex = new UnauthorizedAccessException();
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw ex;
		}
	}

	/// <summary>Returns the Uniform Resource Identifier (URI) of a Web site in the specified remote server farm.  </summary>
	/// <returns>A System.Uri object that represents the URI of the Web site.  </returns>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the remote server farm.  </param>
	/// <param name="id">A GUID that identifies the Web site.      </param>
	/// <param name="zone">An <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> object that represents the URL zone of the URI to return.    </param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public static Uri LookupUriInRemoteFarm(SPFarm farm, Guid id, SPUrlZone zone)
	{
		using SPSite sPSite = new SPSite(id, farm, zone);
		return sPSite.m_OriginalUri;
	}

	private static void GetPropertiesForAppWebs(SPSite site1, string web1Url, string web2Url, out Guid webId1, out Guid webId2, out bool webIsAppWeb1, out bool webIsAppWeb2, out string applicationWebDomainId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetWebPropertiesForValidateDomainCheck(site1.ID, web1Url, web2Url);
		using (SqlDataReader sqlDataReader = site1.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection))
		{
			if (!sqlDataReader.Read())
			{
				throw new InvalidOperationException("Error in proc_GetWebPropertiesForAppWebs, no rowset returned.");
			}
			webId1 = (Guid)sqlDataReader[0];
			webId2 = (Guid)sqlDataReader[1];
			webIsAppWeb1 = sqlDataReader.GetBoolean(2);
			webIsAppWeb2 = sqlDataReader.GetBoolean(3);
			applicationWebDomainId = sqlDataReader[4].ToString();
		}
		if (sPSqlCommand.ReturnValue != 0)
		{
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_GetWebPropertiesForAppWebs", sPSqlCommand.ReturnValue));
		}
	}

	internal void ValidateContextDomainCompatibility()
	{
		if (!ValidateDomainCompatibility(SPAlternateUrl.ContextUri.AbsoluteUri, Url))
		{
			throw new InvalidOperationException();
		}
	}

	/// <summary>Verifies whether two URLs point to the same site collection, even if the domain portions of the URLs are different.</summary>
	/// <returns>true if the two URLs point to the same site collection; otherwise, false.</returns>
	/// <param name="site1Url">A string that specifies the absolute URL of the first site collection.</param>
	/// <param name="site2Url">A string that specifies the absolute URL of the second site collection.</param>
	public static bool ValidateDomainCompatibility(string site1Url, string site2Url)
	{
		ULS.SendTraceTag(1635149422u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Validating domain compatibility for {0} and {1}", site1Url, site2Url);
		if (string.IsNullOrEmpty(site1Url))
		{
			throw new ArgumentNullException("site1Url");
		}
		if (string.IsNullOrEmpty(site2Url))
		{
			throw new ArgumentNullException("site2Url");
		}
		try
		{
			using SPSite site = new SPSite(site1Url);
			try
			{
				using SPSite site2 = new SPSite(site2Url);
				ULS.SendTraceTag(963983152u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0} and {1} are sites within the farm.", site1Url, site2Url);
				return ValidateDomainCompatibility(site, site2);
			}
			catch (UriFormatException)
			{
				ULS.SendTraceTag(963983160u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Uri {0} is invalid.  Could not validate domain compatibility.", site2Url);
				throw;
			}
			catch
			{
				ULS.SendTraceTag(1635149428u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not open {0} to check domain compatibility.", site2Url);
				return false;
			}
		}
		catch (UriFormatException)
		{
			ULS.SendTraceTag(963983161u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Uri {0} is invalid.  Could not validate domain compatibility.", site1Url);
			throw;
		}
		catch
		{
			ULS.SendTraceTag(1635149429u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Could not open {0} to check domain compatibility.", site1Url);
			return false;
		}
	}

	/// <returns>Returns <see cref="T:System.Boolean" />.</returns>
	/// <param name="site1"></param>
	/// <param name="site2"></param>
	public static bool ValidateDomainCompatibility(SPSite site1, SPSite site2)
	{
		if (site1 == null)
		{
			throw new ArgumentNullException("site1");
		}
		if (site2 == null)
		{
			throw new ArgumentNullException("site2");
		}
		ULS.SendTraceTag(846083192u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: Validating domain compatibility for {0} and {1}", site1.Url, site2.Url);
		if (site1.ID == site2.ID)
		{
			ULS.SendTraceTag(963983201u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} is identical to {1}.  Domain compatibility verified.", site1.Url, site2.Url);
			return ValidateAppHostHeaderDomainCompatibility(site1, site2);
		}
		if (site1.SiteSubscription != null || site2.SiteSubscription != null)
		{
			if (site1.SiteSubscription == null || site2.SiteSubscription == null)
			{
				ULS.SendTraceTag(963983204u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} and {1} are not both members of a site subscription.  Their domains cannot be compatible.", site1.Url, site2.Url);
				return false;
			}
			if (site1.SiteSubscription.Id != site2.SiteSubscription.Id)
			{
				ULS.SendTraceTag(963983203u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} and {1} are not members of the same site subscription.  Their domains cannot be compatible.", site1.Url, site2.Url);
				return false;
			}
		}
		if (site1.HostHeaderIsSiteName && site2.HostHeaderIsSiteName)
		{
			ULS.SendTraceTag(963983205u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} and {1} are both host header sites.", site1.Url, site2.Url);
			Uri site1Url = new Uri(site1.ServerUrl);
			Uri site2Url = new Uri(site2.ServerUrl);
			return ValidateHostHeaderDomainCompatibility(site1Url, site2Url, "SharePointFileLoader.ValidateDomainCompatibility: ");
		}
		if (site1.WebApplication.Id == site2.WebApplication.Id)
		{
			ULS.SendTraceTag(846083193u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} is in the same web application as {1}.", site1.Url, site2.Url);
			if (!site1.HostHeaderIsSiteName && !site2.HostHeaderIsSiteName)
			{
				ULS.SendTraceTag(846083639u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} and {1} are typical sites in the same web application.  Domain compatibility verified.", site1.Url, site2.Url);
				return true;
			}
		}
		else
		{
			ULS.SendTraceTag(963983206u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SharePointFileLoader.ValidateDomainCompatibility: {0} and {1} do not match any of the top level compatibility criteria, so further validation will be skipped.  The sites are not both members of a site subscription.  The sites are not both host header sites.  The sites are not both typical sites in the same web application.  Their domains cannot be compatible.", site1.Url, site2.Url);
		}
		return false;
	}

	private static bool ValidateAppHostHeaderDomainCompatibility(SPSite site1, SPSite site2)
	{
		bool flag = false;
		string appSiteDomainPrefix = null;
		string appSiteDomainPrefix2 = null;
		string appWebDomainId = null;
		string appWebDomainId2 = null;
		bool flag2 = Microsoft.SharePoint.Utilities.SPUtility.IsAppWebUrl4(site1.OriginalUri, ref appSiteDomainPrefix, ref appWebDomainId);
		bool flag3 = Microsoft.SharePoint.Utilities.SPUtility.IsAppWebUrl4(site2.OriginalUri, ref appSiteDomainPrefix2, ref appWebDomainId2);
		if ((flag2 && !flag3) || (!flag2 && flag3))
		{
			return false;
		}
		GetPropertiesForAppWebs(site1, Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(SPHttpUtility.UrlPathDecode(site1.OriginalUri.AbsolutePath, allowHashParameter: false), withFolderUrlSupport: true), Microsoft.SharePoint.Utilities.SPUtility.ServerUrlToStoreUrl(SPHttpUtility.UrlPathDecode(site2.OriginalUri.AbsolutePath, allowHashParameter: false), withFolderUrlSupport: true), out var webId, out var webId2, out var webIsAppWeb, out var webIsAppWeb2, out var applicationWebDomainId);
		if (flag2 && flag3)
		{
			if (string.Equals(appWebDomainId, appWebDomainId2, StringComparison.OrdinalIgnoreCase))
			{
				if (webIsAppWeb && webIsAppWeb2 && webId == webId2 && string.Equals(appWebDomainId, applicationWebDomainId, StringComparison.OrdinalIgnoreCase))
				{
					return true;
				}
				return false;
			}
			return false;
		}
		if (!webIsAppWeb && !webIsAppWeb2)
		{
			return true;
		}
		if (webId == webId2)
		{
			return true;
		}
		return false;
	}

	private static bool ValidateHostHeaderDomainCompatibility(Uri site1Url, Uri site2Url, string logEntryHeader)
	{
		if (null == site1Url)
		{
			throw new ArgumentNullException("site1Url");
		}
		if (null == site2Url)
		{
			throw new ArgumentNullException("site2Url");
		}
		if (string.IsNullOrEmpty(logEntryHeader))
		{
			logEntryHeader = string.Empty;
		}
		Uri uri = SPAlternateUrl.Canonicalize(site1Url);
		Uri uri2 = SPAlternateUrl.Canonicalize(site2Url);
		if (string.Equals(uri.Host, uri2.Host, StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(963983207u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}{1} and {2} both have the same hostname.", logEntryHeader, site1Url.ToString(), site2Url.ToString());
			if (uri.Port == uri2.Port)
			{
				ULS.SendTraceTag(963983208u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}{1} and {2} both have the same port.  Domain compatibility verified.", logEntryHeader, site1Url.ToString(), site2Url.ToString());
				return true;
			}
			if ((80 == uri.Port || 443 == uri.Port) && (80 == uri2.Port || 443 == uri2.Port))
			{
				ULS.SendTraceTag(963983209u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}{1} and {2} both have compatible ports.  Domain compatibility verified.", logEntryHeader, site1Url.ToString(), site2Url.ToString());
				return true;
			}
		}
		else
		{
			ULS.SendTraceTag(963983210u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "{0}{1} and {2} do not have the same hostname.  Their domains cannot be compatible.", logEntryHeader, site1Url.ToString(), site2Url.ToString());
		}
		return false;
	}

	internal void SetHostHeaderSiteScheme(SPHostHeaderSiteUriScheme uriScheme, bool requireFarmAdmin)
	{
		if (!HostHeaderIsSiteName)
		{
			throw new NotSupportedException();
		}
		if (requireFarmAdmin && !WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new UnauthorizedAccessException();
		}
		SPHostHeaderSiteUri.ValidateUriScheme(uriScheme);
		ULS.SendTraceTag(294990u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting the scheme for host header site '{0}' to '{1}'.", Url, SPHostHeaderSiteUri.GetSchemeString(uriScheme));
		BitField bitFlags = ~BitField.Invalid;
		if (SPHostHeaderSiteUriScheme.Https == uriScheme)
		{
			bitFlags = BitField.httpsHostHeaderSiteUrlScheme;
		}
		SaveFlags(bitFlags, BitField.httpsHostHeaderSiteUrlScheme, requireFarmAdmin);
		m_bitField = BitField.Invalid;
	}

	/// <summary>Changes the URL of a host-header-named site collection to a new URL.</summary>
	/// <param name="newUri">A System.Uri object that represents the new URL.</param>
	public void Rename(Uri newUri)
	{
		Rename(newUri, skipSiteMapUpdate: false);
	}

	public void Rename(Uri newUri, bool skipSiteMapUpdate)
	{
		using (new SPMonitoredScope("SPSite Rename", TraceSeverity.Medium))
		{
			IList<SiteRenameInfo> list = new List<SiteRenameInfo>();
			List<SPSiteUrl> list2 = null;
			List<SPSiteUrl> list3 = null;
			bool flag = false;
			bool flag2 = false;
			bool flag3 = false;
			try
			{
				if (ContentDatabase.IsAttachedToFarm)
				{
					flag3 = SPAlternateUrl.LookupCore(newUri, WebApplication.Farm) == null;
					flag = !HostHeaderIsSiteName && flag3;
					flag2 = HostHeaderIsSiteName && !flag3;
				}
			}
			catch
			{
			}
			if ((flag || flag2) && !ContentDatabase.SupportsHostHeaderConversion)
			{
				throw new NotSupportedException(SPResource.GetString("UnsupportedHostHeaderRename", "16.0.16.0"));
			}
			try
			{
				SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(ID, WebApplication.Farm);
				if (sPSiteLookupInfo == null)
				{
					throw new ArgumentException(SPResource.GetString("SiteRenameSiteNotFound", ID.ToString()));
				}
				newUri = new Uri(newUri.ToString().TrimEnd('/'), UriKind.Absolute);
				IList<SiteRenameInfo> sitesToRename = GetSitesToRename(newUri, sPSiteLookupInfo);
				if (flag2 && sitesToRename.Count > 1)
				{
					throw new NotSupportedException(SPResource.GetString("HostHeaderRenameSupportsOnlyOne"));
				}
				foreach (SiteRenameInfo item in sitesToRename)
				{
					using SPSite sPSite = new SPSite(item.SiteId);
					sPSite.ValidateRename(item.NewUri, item.CurrentUri, flag3);
				}
				if ((flag3 || HostHeaderIsSiteName) && (!(ServerRelativeUrl == "/") || !(newUri.AbsolutePath == "/")))
				{
					Uri uri = SPAlternateUrl.Canonicalize(new Uri(Url));
					Uri uri2 = SPAlternateUrl.Canonicalize(newUri);
					if (!uri.Equals(uri2))
					{
						if (flag3)
						{
							ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri2, WebApplication.Farm);
							if (iSPSiteLookupInfo == null && newUri.AbsolutePath != "/")
							{
								throw new ArgumentException(SPResource.GetString("HostHeaderSiteCreationRequiresExistingHostHeaderRootSite", newUri.ToString(), uri2.ToString()));
							}
							if (iSPSiteLookupInfo != null)
							{
								List<SPSiteUrl> urlsForHostHeaderSite = WebApplication.ConfigurationDatabase.GetUrlsForHostHeaderSite(iSPSiteLookupInfo.SiteId);
								list3 = new List<SPSiteUrl>();
								foreach (SPSiteUrl item2 in urlsForHostHeaderSite)
								{
									SPSiteUrl sPSiteUrl = new SPSiteUrl();
									sPSiteUrl.Url = new Uri(item2.Url, newUri.AbsolutePath);
									sPSiteUrl.Zone = item2.Zone;
									list3.Add(sPSiteUrl);
								}
							}
						}
						if (HostHeaderIsSiteName)
						{
							list2 = GetUrls();
						}
					}
				}
				foreach (SiteRenameInfo item3 in sitesToRename)
				{
					using SPSite sPSite2 = new SPSite(item3.SiteId);
					RemoveManagedPathUrls(sPSite2, item3.CurrentUri, list2);
					sPSite2.RenameInternal(item3.NewUri, flag, flag2, skipSiteMapUpdate);
					list.Add(item3);
					AddManagedPathUrls(sPSite2, item3.NewUri, list3);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1975266u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception caught while renaming site: {0}", ex);
				foreach (SiteRenameInfo item4 in list)
				{
					ULS.SendTraceTag(1975267u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Rolling back renamed site from {0} to {1}.", item4.NewUri.ToString(), item4.CurrentUri.ToString());
					using SPSite sPSite3 = new SPSite(item4.SiteId);
					try
					{
						RemoveManagedPathUrls(sPSite3, item4.NewUri, list3);
						sPSite3.RenameInternal(item4.CurrentUri, flag2, flag, skipSiteMapUpdate);
						AddManagedPathUrls(sPSite3, item4.CurrentUri, list2);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(2175698u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Rollback failed for renaming site from {0} to {1}. Exception: {2}", item4.NewUri.ToString(), item4.CurrentUri.ToString(), ex2);
					}
				}
				throw;
			}
		}
	}

	private static void RemoveManagedPathUrls(SPSite site, Uri currentUri, List<SPSiteUrl> urlsToRemove)
	{
		if (urlsToRemove == null)
		{
			return;
		}
		foreach (SPSiteUrl item in urlsToRemove)
		{
			if (item.Url != currentUri)
			{
				site.RemoveUrlInternal(site.ID, item.Url, item.Zone, item.AppSiteDomainId);
			}
		}
	}

	private static void AddManagedPathUrls(SPSite site, Uri newUri, List<SPSiteUrl> urlsToAdd)
	{
		if (urlsToAdd == null)
		{
			return;
		}
		foreach (SPSiteUrl item in urlsToAdd)
		{
			if (item.Url != newUri)
			{
				site.SetUrlInternal(item.Url, item.Zone, isRootSite: false);
			}
		}
	}

	private IList<SiteRenameInfo> GetSitesToRename(Uri newUri, ISPSiteLookupInfo siteInfo)
	{
		IList<SiteRenameInfo> list = new List<SiteRenameInfo>();
		Uri uri = new Uri(Url);
		list.Add(new SiteRenameInfo
		{
			SiteId = ID,
			CurrentUri = uri,
			NewUri = newUri
		});
		if (HostHeaderIsSiteName && ServerRelativeUrl == "/")
		{
			Dictionary<Guid, SiteUrlInfo> siteIdAndManagedPaths = GetSiteIdAndManagedPaths(siteInfo.Path, siteInfo.HostHeaderSiteUriScheme);
			if (newUri.AbsolutePath == "/")
			{
				foreach (KeyValuePair<Guid, SiteUrlInfo> item in siteIdAndManagedPaths)
				{
					list.Add(new SiteRenameInfo
					{
						SiteId = item.Key,
						CurrentUri = new Uri(uri, item.Value.PathAndQuery),
						NewUri = new Uri(newUri, item.Value.PathAndQuery)
					});
				}
			}
			else if (siteIdAndManagedPaths.Count > 0)
			{
				throw new NotSupportedException(SPResource.GetString("HostHeaderRenameSupportsOnlyOne"));
			}
		}
		return list;
	}

	private void RenameInternal(Uri newUri, bool convertToHostHeader, bool convertFromHostHeader, bool skipSiteMapUpdate)
	{
		if (newUri == null)
		{
			throw new ArgumentNullException("newUri");
		}
		if ((convertToHostHeader || convertFromHostHeader) && !ContentDatabase.SupportsHostHeaderConversion)
		{
			throw new NotSupportedException(SPResource.GetString("UnsupportedHostHeaderRename", "16.0.16.0"));
		}
		ULS.SendTraceTag(1953194614u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Renaming the site {0} to {1}.", Url, newUri.OriginalString);
		Uri uri = new Uri(Url);
		if (uri.Equals(newUri))
		{
			ULS.SendTraceTag(1975296u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Current and new url are the same, returning.");
			return;
		}
		ULS.SendTraceTag(1953194615u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Performing standard site collection url validation.");
		string siteUrl = newUri.ToString();
		SPSiteCollection.ValidateSiteUrlEx(WebApplication, Zone, ref siteUrl, (HostHeaderIsSiteName || convertToHostHeader) && !convertFromHostHeader, out var fullUri, out var _);
		ULS.SendTraceTag(1953194617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Performing the configuration database portion of site rename.");
		if (ContentDatabase.SupportsUpdateAllSitesDateRowAdded)
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_UpdateAllSitesDateRowAdded(ID);
			SqlSession.ExecuteNonQuery(sPSqlCommand);
		}
		if (!convertToHostHeader && !convertFromHostHeader)
		{
			if (HostHeaderIsSiteName)
			{
				WebApplication.ConfigurationDatabase.RenameHostHeaderSite(ID, newUri);
			}
			else
			{
				WebApplication.ConfigurationDatabase.RenamePathBasedSite(ID, newUri);
			}
		}
		try
		{
			ULS.SendTraceTag(1953194618u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Performing the content database portion of site rename.");
			fullUri = new Uri(fullUri, siteUrl);
			using SPSqlCommand sPSqlCommand2 = SPStoredProceduresContent.proc_RenameSiteTransactional(ID, uri.ToString(), fullUri.ToString(), convertToHostHeader, convertFromHostHeader);
			if (!ContentDatabase.SupportsHostHeaderConversion)
			{
				sPSqlCommand2.Parameters.RemoveAt("@ConvertToHostHeader");
				sPSqlCommand2.Parameters.RemoveAt("@ConvertFromHostHeader");
			}
			SqlSession.ExecuteNonQuery(sPSqlCommand2);
			if (sPSqlCommand2.ReturnValue != 0)
			{
				throw new SPException(string.Format(CultureInfo.InvariantCulture, "Error while renaming site in Content DB. Return Value: {0}", new object[1] { (int)SPWin32ErrorHelper.HresultFromWin32((uint)sPSqlCommand2.ReturnValue) }));
			}
		}
		catch
		{
			ULS.SendTraceTag(1953194849u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Rolling back the configuration database portion of a site rename.");
			try
			{
				if (!skipSiteMapUpdate && !convertToHostHeader && !convertFromHostHeader && ContentDatabase != null)
				{
					ContentDatabase.RestoreSiteMap(WebApplication, resyncMode: true, ID);
				}
			}
			catch
			{
				ULS.SendTraceTag(1953194850u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The configuration database portion of a site rename could not be rolled back. An orphan has been created.");
			}
			throw;
		}
		finally
		{
			InvalidateCacheEntry(uri, ID);
			Invalidate();
		}
		if (!skipSiteMapUpdate && (convertToHostHeader || convertFromHostHeader))
		{
			ContentDatabase.RestoreSiteMap(WebApplication, resyncMode: true, ID);
		}
		ULS.SendTraceTag(1975297u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Rename completed.");
	}

	private void ValidateRename(Uri newUri, Uri currentUri, bool isNewNameHostHeader)
	{
		ULS.SendTraceTag(1975298u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Validating renaming the site {0} to {1}.", currentUri.ToString(), newUri.ToString());
		VerifyAttachState();
		EnsureFarmAdmin();
		if (!HostHeaderIsSiteName && !isNewNameHostHeader && (newUri.Scheme != currentUri.Scheme || newUri.Host != currentUri.Host || newUri.Port != currentUri.Port))
		{
			throw new ArgumentException(SPResource.GetString("SiteRenameInvalidUrl", newUri.OriginalString, currentUri.OriginalString));
		}
		if (HostHeaderIsSiteName && WebApplication.WebService.RequestRoutingMode == SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
		{
			ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(currentUri, WebApplication.Farm);
			if (iSPSiteLookupInfo.HostHeaderSiteUriScheme != SPHostHeaderSiteUri.SchemeFromUri(currentUri) || !(iSPSiteLookupInfo.Path == GetHostHeaderLookupKey(currentUri, WebApplication.Farm)))
			{
				throw new ArgumentException(SPResource.GetString("SiteRenamePrimaryUrlOnly", currentUri.OriginalString));
			}
			if (string.Equals(newUri.AbsolutePath, currentUri.AbsolutePath, StringComparison.OrdinalIgnoreCase))
			{
				foreach (SPSiteUrl url2 in GetUrls())
				{
					Uri url = url2.Url;
					if (newUri.Scheme == url.Scheme && string.Equals(newUri.Authority, url.Authority, StringComparison.OrdinalIgnoreCase))
					{
						throw new ArgumentException(SPResource.GetString("CannotChangePrimaryUrlToSecondaryUrl"));
					}
				}
			}
		}
		if (string.Equals(newUri.AbsolutePath, currentUri.AbsolutePath, StringComparison.Ordinal))
		{
			return;
		}
		SPPrefixCollection sPPrefixCollection = (HostHeaderIsSiteName ? WebApplication.WebService.HostHeaderPrefixes : WebApplication.Prefixes);
		if (HostHeaderIsSiteName && currentUri.AbsolutePath == "/")
		{
			string serverRelUrlFromFullUrl = SPUtilityInternal.GetServerRelUrlFromFullUrl(newUri.ToString());
			string text = sPPrefixCollection.FindSiteRoot(serverRelUrlFromFullUrl);
			if (text == null || !text.Equals(serverRelUrlFromFullUrl, StringComparison.OrdinalIgnoreCase))
			{
				throw new ArgumentException(SPResource.GetString("ManagedPathNotExist"));
			}
		}
		else
		{
			if (sPPrefixCollection.Contains(currentUri.AbsolutePath.Substring(1)))
			{
				throw new ArgumentException(SPResource.GetString("SiteRenameInvalidUrl", newUri.OriginalString, currentUri.OriginalString));
			}
			if (!isNewNameHostHeader || !(newUri.AbsolutePath == "/"))
			{
				string[] segments = newUri.Segments;
				string[] segments2 = currentUri.Segments;
				if (segments.Length != segments2.Length)
				{
					throw new ArgumentException(SPResource.GetString("SiteRenameInvalidUrl", newUri.OriginalString, currentUri.OriginalString));
				}
				for (int i = 0; i < segments.Length - 1; i++)
				{
					if (!string.Equals(segments[i], segments2[i], StringComparison.Ordinal))
					{
						throw new ArgumentException(SPResource.GetString("SiteRenameInvalidUrl", newUri.OriginalString, currentUri.OriginalString));
					}
				}
			}
		}
		if (IsReadLocked || WriteLocked)
		{
			throw new ArgumentException(SPResource.GetString("SiteLockedOrOverquota"));
		}
	}

	internal void SetWebDavUrl(Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentException("uri");
		}
		VerifyMultiUrlMode();
		if (!HostHeaderIsSiteName)
		{
			throw new ArgumentException(SPResource.GetString("SetUrlsNotApplicableOnNonHostHeaderSite", Url));
		}
		Uri rootWebDavUri = SPAlternateUrl.Canonicalize(uri);
		ULS.SendTraceTag(8413975u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SetWebDavUrl - Check if root site has the webdav url set yet. rootWebDavUri: {0}", rootWebDavUri.ToString());
		if (!rootWebDavUri.Equals(uri))
		{
			ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(rootWebDavUri, WebApplication.Farm);
			if (iSPSiteLookupInfo == null)
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					Uri uri2 = SPAlternateUrl.Canonicalize(new Uri(Url));
					ULS.SendTraceTag(8413976u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SetWebDavUrl - Root site does not have the webdav url set. rootUrl: {0}", uri2.ToString());
					using SPSite sPSite = new SPSite(uri2.ToString());
					sPSite.SetUrlInternal(rootWebDavUri, SPUrlZone.Custom, isRootSite: false);
				});
			}
		}
		ULS.SendTraceTag(8413977u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SetWebDavUrl - Set webdav url {0}", uri.ToString());
		SetUrlInternal(uri, SPUrlZone.Custom, isRootSite: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void SetUrl(Uri uri, SPUrlZone zone)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		VerifyMultiUrlMode();
		Uri uri2 = new Uri(Url);
		if (!HostHeaderIsSiteName)
		{
			throw new ArgumentException(SPResource.GetString("SetUrlsNotApplicableOnNonHostHeaderSite", uri2.OriginalString));
		}
		bool flag = string.Equals(uri2.PathAndQuery, "/", StringComparison.OrdinalIgnoreCase);
		bool flag2 = string.Equals(uri.PathAndQuery, "/", StringComparison.OrdinalIgnoreCase);
		if (flag)
		{
			if (!flag2)
			{
				throw new ArgumentException(SPResource.GetString("NoManagedPathUrlToRootSite", uri.OriginalString, uri.PathAndQuery, uri2.OriginalString));
			}
			SetUrlInternal(uri, zone, isRootSite: true);
			return;
		}
		throw new ArgumentException(SPResource.GetString("SetUrlNotApplicableOnManagedPathSite", uri2.OriginalString, SPAlternateUrl.Canonicalize(uri2).OriginalString));
	}

	internal void SetManagedPathUrl(Uri uri, SPUrlZone zone)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		VerifyMultiUrlMode();
		Uri uri2 = new Uri(Url);
		if (!HostHeaderIsSiteName || !string.Equals(uri2.PathAndQuery, uri.PathAndQuery, StringComparison.OrdinalIgnoreCase) || string.Equals(uri2.PathAndQuery, "/", StringComparison.OrdinalIgnoreCase) || string.Equals(uri.PathAndQuery, "/", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(SPResource.GetString("CannotSetUrlForManagedPathSite", uri.OriginalString, SPAlternateUrl.Canonicalize(uri2).OriginalString, uri2.OriginalString));
		}
		SetUrlInternal(uri, zone, isRootSite: false);
	}

	private Dictionary<Guid, SiteUrlInfo> GetSiteIdAndManagedPaths(string siteUrl, SPHostHeaderSiteUriScheme uriScheme)
	{
		List<SPSiteLookupInfo> list = WebApplication.ConfigurationDatabase.LookupManagedPathSitesByRootHostHeader(siteUrl, uriScheme);
		int length = siteUrl.Length;
		Dictionary<Guid, SiteUrlInfo> dictionary = new Dictionary<Guid, SiteUrlInfo>();
		foreach (SPSiteLookupInfo item in list)
		{
			if (item.Path.StartsWith(siteUrl, StringComparison.OrdinalIgnoreCase))
			{
				string text = item.Path.Substring(length);
				if (text.StartsWith("/", StringComparison.OrdinalIgnoreCase))
				{
					dictionary[item.SiteId] = new SiteUrlInfo
					{
						PathAndQuery = text,
						AppSiteDomainId = ((ISPSiteLookupInfo)item).AppSiteDomainId
					};
				}
			}
		}
		return dictionary;
	}

	private void SetUrlInternal(Uri uri, SPUrlZone zone, bool isRootSite)
	{
		ULS.SendTraceTag(1716514u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Setting site url {0} to zone {1}.", uri.OriginalString, zone);
		Uri uri2 = new Uri(Url);
		ULS.SendTraceTag(1716515u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Performing standard site collection url validation.");
		string siteUrl = uri.ToString();
		SPSiteCollection.ValidateSiteUrlEx(WebApplication, zone, ref siteUrl, HostHeaderIsSiteName, out var _, out var _);
		Uri hostNamedSiteUrl = SPAlternateUrl.GetHostNamedSiteUrl(ID, zone, WebApplication.Farm);
		if (hostNamedSiteUrl != null && hostNamedSiteUrl != uri)
		{
			throw new ArgumentException(SPResource.GetString("CannotHaveMoreThanOneUrlPerZone", uri.AbsoluteUri, zone.ToString(), hostNamedSiteUrl.AbsoluteUri));
		}
		ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri, WebApplication.Farm);
		if (iSPSiteLookupInfo != null && iSPSiteLookupInfo.SiteId != ID)
		{
			throw new ArgumentException("Url {0} already in use!", uri.OriginalString);
		}
		if (iSPSiteLookupInfo == null)
		{
			AddUrl(ID, uri, zone);
		}
		else
		{
			if (IsPrimaryUri(uri))
			{
				throw new ArgumentException(SPResource.GetString("CannotChangePrimaryUrlZone"));
			}
			SPUrlZone origZone = SPSiteCache.LookupZoneForHostHeaderSite(uri, WebApplication.Farm);
			UpdateZone(ID, uri, zone, origZone);
			InvalidateCacheEntry(uri, ID);
		}
		if (!isRootSite)
		{
			return;
		}
		string hostHeaderLookupKey = GetHostHeaderLookupKey(uri2, WebApplication.Farm);
		Dictionary<Guid, SiteUrlInfo> siteIdAndManagedPaths = GetSiteIdAndManagedPaths(hostHeaderLookupKey, SPHostHeaderSiteUri.SchemeFromUri(uri2));
		foreach (Guid key in siteIdAndManagedPaths.Keys)
		{
			SiteUrlInfo siteUrlInfo = siteIdAndManagedPaths[key];
			Uri uri3 = new Uri(uri, siteUrlInfo.PathAndQuery);
			ISPSiteLookupInfo iSPSiteLookupInfo2 = SPSiteCache.LookupHostHeaderSite(uri3, WebApplication.Farm);
			if (iSPSiteLookupInfo2 != null && iSPSiteLookupInfo2.SiteId != key)
			{
				throw new ArgumentException("Url {0} already in use!", uri3.OriginalString);
			}
			if (iSPSiteLookupInfo2 == null)
			{
				AddUrl(key, uri3, zone);
				continue;
			}
			SPUrlZone origZone2 = SPSiteCache.LookupZoneForHostHeaderSite(uri3, WebApplication.Farm);
			UpdateZone(key, uri3, zone, origZone2);
			InvalidateCacheEntry(uri3, key);
		}
	}

	private bool IsPrimaryUri(Uri uri)
	{
		if (uri.Scheme == PrimaryUri.Scheme && string.Equals(uri.Host, PrimaryUri.Host, StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		return false;
	}

	private void InvalidateCacheEntries(Guid rootSiteID, Uri rootUri, Dictionary<Guid, SiteUrlInfo> uriForManagedPathSites)
	{
		InvalidateCacheEntry(rootUri, rootSiteID);
		foreach (Guid key in uriForManagedPathSites.Keys)
		{
			SiteUrlInfo siteUrlInfo = uriForManagedPathSites[key];
			Uri uri = new Uri(rootUri, siteUrlInfo.PathAndQuery);
			InvalidateCacheEntry(uri, key);
		}
	}

	private void AddUrl(Guid siteId, Uri uri, SPUrlZone zone)
	{
		string newAppSiteDomainId = null;
		ULS.SendTraceTag(2375905u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Adding url " + uri.ToString() + " in configuration database.");
		WebApplication.ConfigurationDatabase.AddUrlToHostHeaderSite(siteId, uri, zone, null, out newAppSiteDomainId);
		try
		{
			ULS.SendTraceTag(2375906u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Adding url " + uri.ToString() + " in the content database.");
			SPContentDatabase sPContentDatabase = null;
			if (WebApplication != null && WebApplication.Farm != null && !SPFarm.CheckFlag(ServerDebugFlags.DisableOfficeMain2561268Fix))
			{
				SPSiteLookupInfo sPSiteLookupInfo = SPSiteCache.LookupById(siteId, WebApplication.Farm);
				if (sPSiteLookupInfo != null && ContentDatabaseId != sPSiteLookupInfo.DatabaseId)
				{
					sPContentDatabase = WebApplication.ContentDatabases[sPSiteLookupInfo.DatabaseId];
				}
			}
			if (sPContentDatabase == null)
			{
				sPContentDatabase = ContentDatabase;
			}
			sPContentDatabase.AddUrlToHostHeaderSite(siteId, uri, zone, newAppSiteDomainId, overwrite: false);
		}
		catch
		{
			ULS.SendTraceTag(2375907u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Rolling back the configuration database portion of adding a URL.");
			try
			{
				WebApplication.ConfigurationDatabase.RemoveUrlFromHostHeaderSite(siteId, uri);
			}
			catch
			{
				ULS.SendTraceTag(2375936u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The configuration database portion of adding a URL could not be rolled back.  A orphan has been created.");
			}
			throw;
		}
	}

	private void UpdateZone(Guid siteId, Uri uri, SPUrlZone zone, SPUrlZone origZone)
	{
		ULS.SendTraceTag(2375937u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting zone for url " + uri.ToString() + " in configuration database.");
		WebApplication.ConfigurationDatabase.SetZoneForHostHeaderSiteUrl(siteId, uri, zone);
		try
		{
			ULS.SendTraceTag(2375938u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting zone for url " + uri.ToString() + " in the content database.");
			ContentDatabase.SetZoneForHostHeaderSiteUrl(siteId, uri, zone);
		}
		catch
		{
			ULS.SendTraceTag(2375939u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Rolling back the configuration database portion of updating URL zone.");
			try
			{
				WebApplication.ConfigurationDatabase.SetZoneForHostHeaderSiteUrl(siteId, uri, origZone);
			}
			catch
			{
				ULS.SendTraceTag(2375940u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The configuration database portion of updating URL zone could not be rolled back.  A orphan has been created.");
			}
			throw;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RemoveUrl(Uri uri)
	{
		if (uri == null)
		{
			throw new ArgumentNullException("uri");
		}
		if (!HostHeaderIsSiteName)
		{
			throw new ArgumentException(SPResource.GetString("RemoveUrlsNotApplicableOnNonHostHeaderSite", Url));
		}
		VerifyMultiUrlMode();
		ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri, WebApplication.Farm);
		if (iSPSiteLookupInfo == null || iSPSiteLookupInfo.SiteId != ID)
		{
			throw new ArgumentException("Uri {0} does not exist for this site collection.", uri.OriginalString);
		}
		if (!(iSPSiteLookupInfo is SPSiteLookupInfo))
		{
			throw new ArgumentException("Uri {0} is for an application.", uri.OriginalString);
		}
		if (iSPSiteLookupInfo.HostHeaderSiteUriScheme == SPHostHeaderSiteUri.SchemeFromUri(uri) && iSPSiteLookupInfo.Path == GetHostHeaderLookupKey(uri, WebApplication.Farm))
		{
			throw new ArgumentException("Cannot remove the primary url for this site collection. Perform a site rename instead.");
		}
		if (!HostHeaderIsSiteName || !string.Equals(uri.PathAndQuery, "/", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(SPResource.GetString("InvalidSiteRenameUrl", uri.OriginalString));
		}
		ULS.SendTraceTag(1716550u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Removing site url {0}.", uri.OriginalString);
		SPUrlZone origZone = SPSiteCache.LookupZoneForHostHeaderSite(uri, WebApplication.Farm);
		string appSiteDomainId = iSPSiteLookupInfo.AppSiteDomainId;
		Dictionary<Guid, SiteUrlInfo> siteIdAndManagedPaths = GetSiteIdAndManagedPaths(iSPSiteLookupInfo.Path, iSPSiteLookupInfo.HostHeaderSiteUriScheme);
		RemoveUrlInternal(ID, uri, origZone, appSiteDomainId);
		foreach (Guid key in siteIdAndManagedPaths.Keys)
		{
			SiteUrlInfo siteUrlInfo = siteIdAndManagedPaths[key];
			Uri uri2 = new Uri(uri, siteUrlInfo.PathAndQuery);
			RemoveUrlInternal(key, uri2, origZone, siteUrlInfo.AppSiteDomainId);
		}
		InvalidateCacheEntries(ID, uri, siteIdAndManagedPaths);
	}

	private void RemoveUrlInternal(Guid siteId, Uri uri, SPUrlZone origZone, string origAppSiteDomainId)
	{
		WebApplication.ConfigurationDatabase.RemoveUrlFromHostHeaderSite(siteId, uri);
		ULS.SendTraceTag(1716552u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Removing url {0} from configuration database.", uri.OriginalString);
		try
		{
			ULS.SendTraceTag(1716554u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Removing url {0} from the content database.", uri.OriginalString);
			ContentDatabase.RemoveUrlFromHostHeaderSite(siteId, uri);
		}
		catch
		{
			ULS.SendTraceTag(1716555u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Rolling back the configuration database portion of URL removing.");
			try
			{
				string newAppSiteDomainId = null;
				WebApplication.ConfigurationDatabase.AddUrlToHostHeaderSite(siteId, uri, origZone, origAppSiteDomainId, out newAppSiteDomainId);
			}
			catch
			{
				ULS.SendTraceTag(1716556u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The configuration database portion of URL removing could not be rolled back.  A orphan has been created.");
			}
			throw;
		}
	}

	public List<SPSiteUrl> GetUrls()
	{
		VerifyMultiUrlMode();
		if (!HostHeaderIsSiteName)
		{
			throw new ArgumentException(SPResource.GetString("GetUrlsNotApplicableOnNonHostHeaderSite", Url));
		}
		return WebApplication.ConfigurationDatabase.GetUrlsForHostHeaderSite(ID);
	}

	internal static void VerifyMultiUrlMode()
	{
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(2462018u, ULSCat.msoulscat_WSS_General, "DefaultContentServiceNotConfigured");
		}
		if (contentService.RequestRoutingMode != SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
		{
			throw new InvalidOperationException("Only available when routing mode is HostHeaderSiteBasedMultiUrl");
		}
	}

	internal void SetSiteSubscription(Guid siteSubscriptionId)
	{
		if (siteSubscriptionId == Guid.Empty)
		{
			throw new ArgumentException(SPResource.GetString("InvalidSubscriptionId", siteSubscriptionId), "siteSubscriptionId");
		}
		if (SiteSubscription != null)
		{
			throw new InvalidOperationException(SPResource.GetString("SubscriptionChangeNotAllowed"));
		}
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetSubscription(ID, siteSubscriptionId.ToByteArray());
		SqlSession.ExecuteNonQuery(sPSqlCommand);
		switch (sPSqlCommand.ReturnValue)
		{
		case 0:
			m_Subscription = new SPSiteSubscription(null, siteSubscriptionId, m_ConfigurationDatabase.Farm, m_Zone);
			break;
		case 5:
			throw new InvalidOperationException(SPResource.GetString("SubscriptionChangeNotAllowed"));
		default:
			throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_SetSubscription", sPSqlCommand.ReturnValue));
		}
	}

	internal bool SetSitePlatformVersion(Version schemaVersion)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_SetSitePlatformVersion(ID, schemaVersion.ToString());
		SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue == 0)
		{
			InitSchemaVersion(schemaVersion);
			return true;
		}
		return false;
	}

	internal bool AllowFeaturePackBasedFeatureActivation(SPFeatureDefinition featureDefinition)
	{
		if (SiteSubscription == null)
		{
			return true;
		}
		if (null == featureDefinition)
		{
			throw new ArgumentNullException("featureDefinition");
		}
		if (!m_FeaturePackFeatureDefinitionsInitialized)
		{
			lock (m_FeaturePackFeatureDefinitionsLock)
			{
				if (!m_FeaturePackFeatureDefinitionsInitialized)
				{
					SPServiceContext context = SPServiceContext.GetContext(this);
					SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(context);
					m_FeaturePackFeatureDefinitions = settings.GetFeaturePackFeatureDefinitions();
					m_FeaturePackFeatureDefinitionsInitialized = true;
				}
			}
		}
		bool result = false;
		if (m_FeaturePackFeatureDefinitions == null)
		{
			result = true;
		}
		else if (SPFeatureScope.Site != featureDefinition.Scope && SPFeatureScope.Web != featureDefinition.Scope)
		{
			result = true;
		}
		else if (m_FeaturePackFeatureDefinitions.Contains(featureDefinition))
		{
			result = true;
		}
		return result;
	}

	internal string MakeNonAppHostHeaderUrl(string serverRelativeUrl)
	{
		if (!AppWebRequest)
		{
			return MakeFullUrl(serverRelativeUrl);
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(AppHostHeaderRedirectDomain);
		if (!string.IsNullOrEmpty(serverRelativeUrl) && serverRelativeUrl != "/")
		{
			if (!serverRelativeUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				stringBuilder.Append("/");
			}
			stringBuilder.Append(serverRelativeUrl);
		}
		return stringBuilder.ToString();
	}

	private static string BuildAppWebDomainPrefix(string appWebDomainId, string appSiteDomainPrefix)
	{
		if (appWebDomainId == null || appSiteDomainPrefix == null)
		{
			return null;
		}
		if (appSiteDomainPrefix.StartsWith("xn--", StringComparison.OrdinalIgnoreCase))
		{
			string text = UrlConverter.ConvertHostToUnicode(appSiteDomainPrefix, returnHostOnFailure: false);
			if (text == null)
			{
				ULS.SendTraceTag(5620481u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.High, "appSiteDomainPrefix {0} failed to convert to unicode", appSiteDomainPrefix);
				throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
			}
			string text2 = text + appWebDomainId;
			string text3 = UrlConverter.ConvertHostToAscii(text2, returnHostOnFailure: false);
			if (text3 == null)
			{
				ULS.SendTraceTag(5620482u, ULSCat.msoulscat_WSS_AppManagement, ULSTraceLevel.Unexpected, "The app web domain prefix {0} failed to convert to ascii", text2);
				throw new SPException(SPResource.GetString("IdnUrlConversionFailed"));
			}
			return text3;
		}
		return appSiteDomainPrefix + appWebDomainId;
	}

	internal string BuildFullAppWebUrl(string appWebDomainId, string serverRelativeUrl)
	{
		StringBuilder stringBuilder = null;
		string text = null;
		string text2 = null;
		if (string.IsNullOrEmpty(appWebDomainId))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1713170u, ULSCat.msoulscat_WSS_General, "appWebDomainId", typeof(ArgumentNullException));
		}
		text = AppSiteDomainPrefix;
		if (string.IsNullOrEmpty(text))
		{
			ULS.SendTraceTag(2410497u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "The SPSite does not have an app site domain prefix: Id {0} Url {1}. SPWeb app web domain Id is {2}. Will attempt to reload the cache for this site to fetch the app site domain prefix", ID, Url, appWebDomainId);
			ReloadAppSiteDomainPrefixFromLookupSiteInfo();
			text = AppSiteDomainPrefix;
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1713171u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "The SPSite does not have an app site domain prefix: Id {0} Url {1}. SPWeb app web domain Id is {2}.", ID, Url, appWebDomainId);
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(1713172u, ULSCat.msoulscat_WSS_General, "AppSiteDomainPrefix", typeof(ArgumentNullException));
			}
		}
		if (SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains && !HostHeaderIsSiteName)
		{
			string text3 = null;
			string text4 = null;
			Uri uri = WebApplication.AlternateUrls.GetResponseUrl(Zone).Uri;
			text3 = uri.Scheme + ':';
			if ((Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text3, "http:") && uri.Port != 80) || (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(text3, "https:") && uri.Port != 443))
			{
				text2 = Port.ToString(CultureInfo.CurrentCulture);
			}
			text4 = WebApplication.AppDomains.GetAppDomain(Zone, withFallback: true);
			stringBuilder = new StringBuilder();
			stringBuilder.Append(text3);
			stringBuilder.Append("//");
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.OdpIDN, null, null))
			{
				stringBuilder.Append(BuildAppWebDomainPrefix(appWebDomainId, text));
			}
			else
			{
				stringBuilder.Append(text);
				stringBuilder.Append(appWebDomainId);
			}
			if (!string.IsNullOrEmpty(text4))
			{
				stringBuilder.Append(".");
				stringBuilder.Append(text4);
			}
		}
		else
		{
			if ((Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "http:") && Port != 80) || (Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(Protocol, "https:") && Port != 443))
			{
				text2 = Port.ToString(CultureInfo.CurrentCulture);
			}
			stringBuilder = new StringBuilder();
			stringBuilder.Append(Protocol);
			stringBuilder.Append("//");
			if (DarkDeploymentUtility.IsFeatureEnabled(ExpFeatureId.OdpIDN, null, null))
			{
				stringBuilder.Append(BuildAppWebDomainPrefix(appWebDomainId, text));
			}
			else
			{
				stringBuilder.Append(text);
				stringBuilder.Append(appWebDomainId);
			}
			AppManagementService local = AppManagementService.Local;
			if (null != local)
			{
				string appDomain = local.AppDomain;
				if (!string.IsNullOrEmpty(appDomain))
				{
					stringBuilder.Append(".");
					stringBuilder.Append(appDomain);
				}
			}
		}
		if (text2 != null)
		{
			stringBuilder.Append(":");
			stringBuilder.Append(text2);
		}
		if (!string.IsNullOrEmpty(serverRelativeUrl) && serverRelativeUrl != "/")
		{
			if (!serverRelativeUrl.StartsWith("/", StringComparison.OrdinalIgnoreCase))
			{
				stringBuilder.Append("/");
			}
			stringBuilder.Append(serverRelativeUrl);
		}
		return stringBuilder.ToString();
	}

	internal void ReloadAppSiteDomainPrefixFromLookupSiteInfo()
	{
		Uri requestUri = new Uri(Url);
		ULS.SendTraceTag(2462019u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Trying to invalidate SPSite cache entry for site: Site Id is {0} Url is {1}.", ID, Url);
		InvalidateCacheEntry(requestUri, ID);
		LookupSiteInfo(SPFarm.Local, contextSite: true, swapSchemeForPathBasedSites: false, ref requestUri, out var _, out var _, out var _, out var _, out var _, out var _, out var _, out var _, out var _, out var _, out var appSiteDomainPrefix, out var subscriptionName, out var appSiteDomainId, out var _);
		m_subscriptionName = subscriptionName;
		m_appSiteDomainId = appSiteDomainId;
		m_appSiteDomainPrefix = appSiteDomainPrefix;
		ULS.SendTraceTag(2462020u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Refeshed SPSite cache entry for site: Site Id is {0} Url is {1} AppSiteDomainId is {2} Subscription name is {3} AppSiteDomainPrefix is {4}.", ID, Url, m_appSiteDomainId, m_subscriptionName, m_appSiteDomainPrefix);
	}

	internal void EnsureAppSiteDomainPrefix(bool overwrite)
	{
		string text = null;
		string newAppSiteDomainId = null;
		List<SPSiteUrl> siteUrls = null;
		List<SPSiteUrl> list = null;
		ULS.SendTraceTag(2462021u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "App site domain prefix for site is being set: Site Id is {0} Url is {1}.", ID, Url);
		if (!overwrite)
		{
			text = ((!string.IsNullOrEmpty(m_subscriptionName)) ? m_subscriptionName : GetSubscriptionName());
		}
		else
		{
			text = GetSubscriptionName();
			if (string.IsNullOrEmpty(text))
			{
				Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(2462022u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteSubscriptionMetadataForSiteNotFound", Url);
			}
		}
		ULS.SendTraceTag(2462023u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to write app site domain prefix to config db: Site Id is {0} Url is {1} Subscription name is {2}.", ID, Url, text);
		ContentDatabase.ConfigurationDatabase.EnsureAppSiteDomainPrefix(ID, text, overwrite, null, out newAppSiteDomainId, out siteUrls);
		ULS.SendTraceTag(2462024u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "App site domain prefix written to config db: Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", ID, Url, text, newAppSiteDomainId);
		if (siteUrls != null && siteUrls.Count != 0)
		{
			foreach (SPSiteUrl item in siteUrls)
			{
				Uri url = item.Url;
				if (!url.Equals(PrimaryUri))
				{
					if (list == null)
					{
						list = new List<SPSiteUrl>();
					}
					list.Add(item);
				}
			}
		}
		SetAppSiteDomainPrefix(text, newAppSiteDomainId, list);
	}

	internal void EnsureUrlsAfterSiteCollectionRestore()
	{
		string subscriptionName = null;
		string appSiteDomainId = null;
		string newAppSiteDomainId = null;
		ULS.SendTraceTag(2462025u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to retrieve the app site domain from the content db. Site Id is {0} Url is {1}.", ID, Url);
		ContentDatabase.GetAppSiteDomainPrefix(ID, out subscriptionName, out appSiteDomainId);
		ULS.SendTraceTag(2462026u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Retrieved app site domain prefix from content db: Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", ID, Url, string.IsNullOrEmpty(subscriptionName) ? "<none>" : subscriptionName, string.IsNullOrEmpty(appSiteDomainId) ? "<none>" : appSiteDomainId);
		if (!string.IsNullOrEmpty(subscriptionName) && !string.IsNullOrEmpty(appSiteDomainId))
		{
			ULS.SendTraceTag(2462027u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to set the app site domain prefix in the config db: Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", ID, Url, subscriptionName, appSiteDomainId);
			List<SPSiteUrl> siteUrls = null;
			ContentDatabase.ConfigurationDatabase.EnsureAppSiteDomainPrefix(ID, subscriptionName, overwrite: false, appSiteDomainId, out newAppSiteDomainId, out siteUrls);
			if (!string.IsNullOrEmpty(newAppSiteDomainId))
			{
				ContentDatabase.SetAppSiteDomainPrefix(ID, subscriptionName, newAppSiteDomainId, null);
			}
			ReloadAppSiteDomainPrefixFromLookupSiteInfo();
		}
		EnsureSiteUrlsAfterSiteCollectionRestore();
	}

	private void EnsureSiteUrlsAfterSiteCollectionRestore()
	{
		List<SPSiteUrl> siteUrls = null;
		List<SPSiteUrl> list = null;
		if (!HostHeaderIsSiteName)
		{
			return;
		}
		ULS.SendTraceTag(2462028u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to retrieve the app site domain from the content db. Site Id is {0} Url is {1}.", ID, Url);
		ContentDatabase.GetSiteUrls(ID, out siteUrls);
		if (siteUrls == null || siteUrls.Count == 0)
		{
			return;
		}
		foreach (SPSiteUrl item in siteUrls)
		{
			string newAppSiteDomainId = null;
			ContentDatabase.ConfigurationDatabase.AddUrlToHostHeaderSite(ID, item.Url, item.Zone, item.AppSiteDomainId, out newAppSiteDomainId);
			if (!string.IsNullOrEmpty(newAppSiteDomainId))
			{
				SPSiteUrl sPSiteUrl = new SPSiteUrl();
				if (list == null)
				{
					list = new List<SPSiteUrl>();
				}
				sPSiteUrl.AppSiteDomainId = newAppSiteDomainId;
				sPSiteUrl.Url = item.Url;
				sPSiteUrl.Zone = item.Zone;
				list.Add(sPSiteUrl);
			}
		}
		if (list == null)
		{
			return;
		}
		foreach (SPSiteUrl item2 in list)
		{
			ContentDatabase.AddUrlToHostHeaderSite(ID, item2.Url, item2.Zone, item2.AppSiteDomainId, overwrite: true);
		}
	}

	private void VerifyAttachState()
	{
		if (WebApplication == null || ContentDatabase == null || !ContentDatabase.IsAttachedToFarm)
		{
			throw new NotSupportedException();
		}
	}

	[ClientCallable]
	public void UpdateClientObjectModelUseRemoteAPIsPermissionSetting(bool requireUseRemoteAPIs)
	{
		SaveFlags((!requireUseRemoteAPIs) ? BitField.clientObjectModelBypassUseRemoteAPIsPermission : (~BitField.Invalid), BitField.clientObjectModelBypassUseRemoteAPIsPermission, requireCentralAdmin: false);
	}

	internal Hashtable GetRootWebProperties()
	{
		try
		{
			return GetRootWebPropertiesInternal();
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(7627081u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "FileNotFoundException while GetRootWebProperties for {0} (ID = {1}), invalidate the SPSiteCache and retry.", Url, ID);
			InvalidateCacheEntry(new Uri(Url), ID);
			return GetRootWebPropertiesInternal();
		}
	}

	private Hashtable GetRootWebPropertiesInternal()
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_ReturnRootWebMetainfo(ID))
		{
			using (SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sPSqlCommand))
			{
				if (sqlDataReader != null && sqlDataReader.Read())
				{
					if (!sqlDataReader.IsDBNull(0))
					{
						return new MetaInfoHandler((byte[])sqlDataReader.GetSqlBinary(0)).ToDictionary();
					}
					string text = string.Format(CultureInfo.InvariantCulture, "Null MetaInfo in rootweb of site {0}.", new object[1] { ID });
					ULS.SendTraceTag(7377427u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
					throw new InvalidOperationException(text);
				}
			}
			if (sPSqlCommand.ReturnValue != 0)
			{
				if (sPSqlCommand.ReturnValue == 3)
				{
					throw new FileNotFoundException(SPResource.GetString("CannotFindSiteByGuid", ID.ToString()));
				}
				throw new InvalidOperationException(SPResource.GetString("InvalidStoredProcedureReturnValue", "proc_ReturnRootWebMetainfo", sPSqlCommand.ReturnValue));
			}
		}
		throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Empty result set while querying MetaInfo of the rootweb of site {0}.", new object[1] { ID }));
	}

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IEnumerable<WebVisualReport> GetVisualReport()
	{
		List<WebVisualReport> list = new List<WebVisualReport>(AllWebs.WebsInfo.Count);
		string serverRelativeUrl = RootWeb.ServerRelativeUrl;
		foreach (SPWebInfo item in AllWebs.WebsInfo)
		{
			list.Add(new WebVisualReport(serverRelativeUrl, item.ServerRelativeUrl, item.UIVersion, item.UIVersionConfigurationEnabled, item.MasterUrl, item.CustomMasterUrl));
		}
		return list;
	}

	[Obsolete("Deferred site upgrade handles upgrading sites.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void VisualUpgradeWebs()
	{
	}

	internal void NeedsUpgradeFalse()
	{
		m_NeedsUpgrade = false;
		if (CompatibilityLevel >= 15)
		{
			UpgradeManager.NeedsUpgradeFalse(this);
		}
		else
		{
			UpgradeManager.NeedsUpgradeFalsePreviousVersion(this);
		}
	}

	internal bool NeedsFeatureUpgradeByType(SPSiteUpgradeType upgradeType)
	{
		if (UpgradeManager.Log.ShouldLog(LogLevel.Verbose))
		{
			UpgradeManager.Log.VerboseTag(2453954u, string.Format(CultureInfo.InvariantCulture, "Checking NeedsFeatureUpgradeByType for site [{0}, {1}].", new object[2]
			{
				ToString(),
				upgradeType.ToString()
			}));
		}
		if (Features.NeedsFeatureUpgradeByType(upgradeType, UpgradeManager, CompatibilityLevel))
		{
			if (UpgradeManager.Log.ShouldLog(LogLevel.Verbose))
			{
				UpgradeManager.Log.VerboseTag(2453955u, string.Format(CultureInfo.InvariantCulture, "NeedsFeatureUpgradeByType [{0}, {1}] returning true because of site features", new object[2]
				{
					ToString(),
					upgradeType.ToString()
				}));
			}
			return true;
		}
		if (UpgradeManager.Log.ShouldLog(LogLevel.Verbose))
		{
			UpgradeManager.Log.VerboseTag(2453956u, string.Format(CultureInfo.InvariantCulture, "NeedsFeatureUpgradeByType [{0}, {1}] returning false.", new object[2]
			{
				ToString(),
				upgradeType.ToString()
			}));
		}
		return false;
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public bool NeedsUpgradeByType(bool versionUpgrade, bool recursive)
	{
		bool flag = false;
		flag = (versionUpgrade && CompatibilityLevel < 15) || (UpgradeManager.NeedsUpgrade(this, recursive) && (versionUpgrade || CompatibilityLevel >= 15 || UpgradeManager.NeedsSiteUpgradePreviousVersion(this)));
		if (!m_NeedsUpgrade.HasValue)
		{
			m_NeedsUpgrade = flag;
		}
		return flag;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Upgrade()
	{
		Upgrade(recursively: true);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Upgrade(bool recursively)
	{
		SPUpgradeSiteSession sPUpgradeSiteSession = UpgradeManager.Session as SPUpgradeSiteSession;
		if (sPUpgradeSiteSession != null)
		{
			int num = 15;
			bool flag = sPUpgradeSiteSession.V2VSiteUpgrade && CompatibilityLevel < num;
			string text = null;
			bool flag2 = false;
			if (flag)
			{
				flag2 = PreUpgradeHealthCheck();
			}
			if (!flag2 && flag)
			{
				return;
			}
			UpgradeManager.Log.InfoTag(2453957u, string.Format(CultureInfo.InvariantCulture, "Start upgrading [{0}] with version {1}.", new object[2]
			{
				ToString(),
				SchemaVersion.ToString()
			}));
			if (UpgradeSessionInfo.UserId > 0)
			{
				SPUser byIDNoThrow = RootWeb.SiteUsers.GetByIDNoThrow(UpgradeSessionInfo.UserId);
				if (byIDNoThrow != null)
				{
					text = byIDNoThrow.LoginName;
					UpgradeManager.Log.InfoTag(4568988u, string.Format(CultureInfo.InvariantCulture, "Upgrade Requested by [{0}].", new object[1] { text }));
				}
			}
			if (flag)
			{
				if (SetSitePlatformVersion(new Version(num, 0, 0, 0)))
				{
					InvalidateCacheEntry(new Uri(Url), ID);
					Invalidate();
				}
				else
				{
					UpgradeManager.Log.ErrorTag(2453958u, string.Format(CultureInfo.InvariantCulture, "Cannot change the PlatformVersion of SPSite Id={0} to the current version {1}.", new object[2] { ID, num }));
				}
			}
			bool administratorOperationMode = AdministratorOperationMode;
			AdministratorOperationMode = true;
			try
			{
				UpgradeManager.Upgrade(this, recursively);
			}
			finally
			{
				AdministratorOperationMode = administratorOperationMode;
			}
			if (sPUpgradeSiteSession.ErrorCount > 0)
			{
				UpgradeManager.Log.ErrorTag(4568989u, string.Format(CultureInfo.InvariantCulture, "Upgrade retry count [{0}].", new object[1] { UpgradeSessionInfo.RetryCount }));
				if (!string.IsNullOrEmpty(text))
				{
					UpgradeManager.Log.ErrorTag(4568990u, string.Format(CultureInfo.InvariantCulture, "Upgrade Requested by [{0}].", new object[1] { text }));
				}
			}
			if (flag && SiteSubscription != null)
			{
				if (sPUpgradeSiteSession.ErrorCount > 0)
				{
					ULSEvent.eventSiteVersionUpgradedWithErrors.Send(Url, RootWeb.WebTemplateId, SiteSubscription.Id.ToString());
					ULS.SendTraceTag(4761303u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Version upgrade for site {0} finished with errors. Template:{1}. Subscription:{2}.", Url, RootWeb.WebTemplateId, SiteSubscription.Id.ToString());
				}
				else
				{
					ULSEvent.eventSiteVersionUpgradedWithSuccess.Send(Url, RootWeb.WebTemplateId, SiteSubscription.Id.ToString());
					ULS.SendTraceTag(4761304u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.Medium, "Version upgrade for site {0} finished with success. Template:{1}. Subscription:{2}.", Url, RootWeb.WebTemplateId, SiteSubscription.Id.ToString());
				}
			}
			UpgradeManager.Log.InfoTag(2453959u, string.Format(CultureInfo.InvariantCulture, "Finished upgrading [{0}].", new object[1] { ToString() }));
		}
		else
		{
			UpgradeManager.Log.InfoTag(2453960u, string.Format(CultureInfo.InvariantCulture, "Triggering an SPSite Upgrade in its own site scoped upgrade session [{0}].", new object[1] { ToString() }));
			SPSiteUpgradeParameters sPSiteUpgradeParameters = new SPSiteUpgradeParameters();
			sPSiteUpgradeParameters.UpgradeType = SPSiteUpgradeType.BuildUpgrade;
			sPSiteUpgradeParameters.QueueOnly = false;
			sPSiteUpgradeParameters.ConsoleOutput = false;
			sPSiteUpgradeParameters.ThrowIfUpgradeNotNeeded = false;
			sPSiteUpgradeParameters.SendEmail = false;
			sPSiteUpgradeParameters.CheckConcurrentSiteUpgradeSession = true;
			sPSiteUpgradeParameters.Priority = 127;
			StartUpgradeBypassAllowUpgradeCheck(sPSiteUpgradeParameters);
			UpgradeManager.Log.InfoTag(2453961u, string.Format(CultureInfo.InvariantCulture, "Finished upgrading [{0}].", new object[1] { ToString() }));
		}
	}

	internal void StartUpgradeBypassAllowUpgradeCheck(SPSiteUpgradeParameters param)
	{
		if (NeedsB2BUpgrade)
		{
			NeedsB2BUpgrade = false;
		}
		bool administratorOperationMode = AdministratorOperationMode;
		AdministratorOperationMode = true;
		try
		{
			if (!param.SkipPreChecks)
			{
				if (!UpgradeManager.CanUpgrade(this))
				{
					throw new SPException(SPResource.GetString("SiteCollectionCannotBeUpgraded", Url));
				}
				if (!NeedsUpgradeByType(param.UpgradeType == SPSiteUpgradeType.VersionUpgrade, recursive: true))
				{
					if (param.ThrowIfUpgradeNotNeeded)
					{
						throw new SPException(SPResource.GetString("SiteCollectionDoesNotNeedUpgrade", Url));
					}
					return;
				}
			}
			SPUpgradeOperationFlags sPUpgradeOperationFlags = SPUpgradeOperationFlags.Recursive;
			if (param.ConsoleOutput)
			{
				sPUpgradeOperationFlags |= SPUpgradeOperationFlags.ConsoleOutput;
			}
			if (param.UpgradeType == SPSiteUpgradeType.VersionUpgrade)
			{
				sPUpgradeOperationFlags |= SPUpgradeOperationFlags.V2VSiteUpgrade;
			}
			SPSiteUpgradeManager.QueueSiteCollectionForUpgrade(this, param.UpgradeType, param.SendEmail, param.Priority);
			if (!param.QueueOnly)
			{
				Invalidate();
				UpgradeManager.RunUpgradeSiteSession(this, sPUpgradeOperationFlags, param.SendEmail, param.CheckConcurrentSiteUpgradeSession);
			}
		}
		finally
		{
			AdministratorOperationMode = administratorOperationMode;
		}
	}

	internal void SendUpgradeSucceededMail()
	{
		try
		{
			if (IsEvalSite)
			{
				using (SPSite sourceSite = new SPSite(SourceSiteId))
				{
					System.Net.Mail.MailMessage evalSiteUpgradedMailMessage = MailMessages.GetEvalSiteUpgradedMailMessage(sourceSite, this);
					using SPSmtpClient sPSmtpClient = new SPSmtpClient(WebApplication);
					sPSmtpClient.TrySend(evalSiteUpgradedMailMessage);
					return;
				}
			}
			System.Net.Mail.MailMessage siteUpgradedMailMessage = MailMessages.GetSiteUpgradedMailMessage(this);
			using SPSmtpClient sPSmtpClient2 = new SPSmtpClient(WebApplication);
			sPSmtpClient2.TrySend(siteUpgradedMailMessage);
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(1856777u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Upgrade site: Source site not found for upgrade eval site {0}. Not sending upgrade email notification.", Url);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1856778u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Exception while sending upgrade succeeded mail for site {0}, Exception: {1}", Url, ex2);
		}
	}

	internal void SendUpgradeFailedMail()
	{
		try
		{
			System.Net.Mail.MailMessage siteUpgradeFailedMailMessage = MailMessages.GetSiteUpgradeFailedMailMessage(this);
			using SPSmtpClient sPSmtpClient = new SPSmtpClient(WebApplication);
			sPSmtpClient.TrySend(siteUpgradeFailedMailMessage);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1856779u, ULSCat.msoulscat_WSS_Upgrade, ULSTraceLevel.High, "Exception while sending upgrade failed email {0}", ex);
		}
	}

	internal bool PreUpgradeHealthCheck()
	{
		SPUpgradeSiteSession sPUpgradeSiteSession = UpgradeManager.Session as SPUpgradeSiteSession;
		if (sPUpgradeSiteSession == null)
		{
			throw new SPException(SPResource.GetString("SiteCollectionMethodOutsideOfUpgrade"));
		}
		SPSiteHealthSummary sPSiteHealthSummary = RunHealthCheck(bRepair: true);
		bool flag = true;
		flag = sPSiteHealthSummary.FailedErrorCount == 0;
		UpgradeManager.Log.InfoTag(2453962u, string.Format(CultureInfo.InvariantCulture, "Running Site Health Checks for SPSite Id={0} Url={1}", new object[2] { ID, Url }));
		foreach (SPSiteHealthResult result in sPSiteHealthSummary.Results)
		{
			string[] array = result.MessageAsText.Split('\n');
			switch (result.Status)
			{
			case SPSiteHealthStatusType.Passed:
			{
				string[] array3 = array;
				foreach (string text2 in array3)
				{
					UpgradeManager.Log.InfoTag(2467078u, string.Format(CultureInfo.InvariantCulture, "Passed Health Rule {0}: {1}", new object[2]
					{
						result.Rule.Name,
						text2
					}));
				}
				break;
			}
			case SPSiteHealthStatusType.FailedWarning:
			{
				string[] array4 = array;
				foreach (string text3 in array4)
				{
					UpgradeManager.Log.WarningTag(2467079u, string.Format(CultureInfo.InvariantCulture, "Warning on Health Rule {0}: {1}", new object[2]
					{
						result.Rule.Name,
						text3
					}));
				}
				break;
			}
			case SPSiteHealthStatusType.FailedError:
			{
				flag = false;
				string[] array2 = array;
				foreach (string text in array2)
				{
					UpgradeManager.Log.ErrorTag(2467080u, string.Format(CultureInfo.InvariantCulture, "Failed Health Rule {0}: {1}", new object[2]
					{
						result.Rule.Name,
						text
					}));
				}
				break;
			}
			}
		}
		if (flag)
		{
			UpgradeManager.Log.InfoTag(2453966u, string.Format(CultureInfo.InvariantCulture, "Health Rules Passed with {0} successes, {1} warnings and {2} errors. Proceeding with upgrade of site ID={3}.", sPSiteHealthSummary.PassedCount, sPSiteHealthSummary.FailedWarningCount, sPSiteHealthSummary.FailedErrorCount, ID));
		}
		else
		{
			UpgradeManager.Log.ErrorTag(2453967u, string.Format(CultureInfo.InvariantCulture, "Health Rules Failed with {0} successes, {1} warnings and {2} errors. Cannot upgrade site ID={3}. Resolve the errors manually and try again.", sPSiteHealthSummary.PassedCount, sPSiteHealthSummary.FailedWarningCount, sPSiteHealthSummary.FailedErrorCount, ID));
		}
		return flag;
	}

	internal SPSiteHealthSummary RunHealthCheck()
	{
		return RunHealthCheck(Guid.Empty);
	}

	internal SPSiteHealthSummary RunHealthCheck(Guid ruleId)
	{
		return RunHealthCheck(ruleId, bRepair: false);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public SPSiteHealthSummary RunHealthCheck(Guid ruleId, bool bRepair)
	{
		return RunHealthCheck(ruleId, bRepair, bRunAlways: false);
	}

	[ClientCallableMethod]
	internal SPSiteHealthSummary RunHealthCheck(Guid ruleId, bool bRepair, bool bRunAlways)
	{
		SPSiteHealthChecker sPSiteHealthChecker = new SPSiteHealthChecker(this);
		return sPSiteHealthChecker.Test(ruleId, bRepair, bRunAlways);
	}

	internal SPSiteHealthSummary RunHealthCheck(bool bRepair)
	{
		return RunHealthCheck(Guid.Empty, bRepair);
	}

	internal SPSiteHealthSummary RunHealthCheck(bool bRepair, bool bRunAlways)
	{
		return RunHealthCheck(Guid.Empty, bRepair, bRunAlways);
	}

	[ClientCallableMethod]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void CreatePreviewSPSite(bool upgrade, bool sendemail)
	{
		if (upgrade && (!AllowSelfServiceUpgrade || !AllowSelfServiceUpgradeEvaluation))
		{
			throw new InvalidOperationException();
		}
		CreatePreviewSPSiteBypassAllowUpgradeCheck(upgrade, sendemail);
	}

	internal void CreatePreviewSPSiteBypassAllowUpgradeCheck(bool upgrade, bool sendemail)
	{
		using SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(this);
		sPSiteAdministration.CreatePreviewSPSite(upgrade, sendemail);
	}

	[ClientCallableMethod]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void RunUpgradeSiteSession(bool versionUpgrade, bool queueOnly, bool sendEmail)
	{
		if (CompatibilityLevel >= 15)
		{
			versionUpgrade = false;
		}
		CheckSiteUpgradePermission(versionUpgrade);
		SPSiteUpgradeParameters sPSiteUpgradeParameters = new SPSiteUpgradeParameters();
		sPSiteUpgradeParameters.UpgradeType = (versionUpgrade ? SPSiteUpgradeType.VersionUpgrade : SPSiteUpgradeType.BuildUpgrade);
		sPSiteUpgradeParameters.QueueOnly = queueOnly;
		sPSiteUpgradeParameters.ConsoleOutput = false;
		sPSiteUpgradeParameters.ThrowIfUpgradeNotNeeded = true;
		sPSiteUpgradeParameters.SendEmail = sendEmail;
		sPSiteUpgradeParameters.CheckConcurrentSiteUpgradeSession = true;
		sPSiteUpgradeParameters.Priority = (byte)(versionUpgrade ? 10 : 127);
		StartUpgradeBypassAllowUpgradeCheck(sPSiteUpgradeParameters);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void QueueForNightlyVersionUpgrade(bool sendEmail)
	{
		CheckSiteUpgradePermission(versionUpgrade: true);
		QueueForNightlyVersionUpgradeInternal(sendEmail);
	}

	internal void QueueForNightlyVersionUpgradeInternal(bool sendEmail)
	{
		SPSiteUpgradeParameters sPSiteUpgradeParameters = new SPSiteUpgradeParameters();
		sPSiteUpgradeParameters.UpgradeType = SPSiteUpgradeType.VersionUpgrade;
		sPSiteUpgradeParameters.QueueOnly = true;
		sPSiteUpgradeParameters.ConsoleOutput = false;
		sPSiteUpgradeParameters.ThrowIfUpgradeNotNeeded = true;
		sPSiteUpgradeParameters.SendEmail = sendEmail;
		sPSiteUpgradeParameters.CheckConcurrentSiteUpgradeSession = false;
		sPSiteUpgradeParameters.Priority = byte.MaxValue;
		StartUpgradeBypassAllowUpgradeCheck(sPSiteUpgradeParameters);
	}

	private void CheckSiteUpgradePermission(bool versionUpgrade)
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator() && !OpenWeb().UserIsSiteAdmin)
		{
			throw new InvalidOperationException();
		}
		if (versionUpgrade && !AllowSelfServiceUpgrade)
		{
			throw new SPException(SPResource.GetString("SiteUpgradeNotAllowed", Url));
		}
	}

	internal virtual void ValidateAsMigrationTarget(ServiceExtensionType serviceType)
	{
		ULS.SendTraceTag(5309530u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Validating site collection with ID {0} as migration target for service type '{1}'", ID, serviceType);
		if (ReadOnly)
		{
			throw new InvalidOperationException(SPResource.GetString("SiteCollectionCannotBeUsedForMigration", ID, "ReadOnly"));
		}
		if (MaintenanceMode)
		{
			throw new InvalidOperationException(SPResource.GetString("SiteCollectionCannotBeUsedForMigration", ID, "MaintenanceMode"));
		}
		if (Upgrading)
		{
			throw new InvalidOperationException(SPResource.GetString("SiteCollectionCannotBeUsedForMigration", ID, "Upgrading"));
		}
		if (WebApplication.IsAdministrationWebApplication)
		{
			throw new InvalidOperationException(SPResource.GetString("CentralAdminSiteCollectionCannotBeUsedForMigration", ID));
		}
	}

	private string GetSubscriptionName()
	{
		SPSiteSubscriptionSettingsManager sPSiteSubscriptionSettingsManager = null;
		string text = null;
		sPSiteSubscriptionSettingsManager = SPSiteSubscriptionSettingsManager.Local;
		if (sPSiteSubscriptionSettingsManager == null)
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(885836u, ULSCat.msoulscat_WSS_AppDeployment, "SubscriptionSettingsNotConfigured");
		}
		SPSiteSubscriptionIdentifier sPSiteSubscriptionIdentifier = null;
		sPSiteSubscriptionIdentifier = ((m_Subscription != null) ? m_Subscription.Id : SPSiteSubscriptionIdentifier.Default);
		ULS.SendTraceTag(2462029u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to retrieve subscription name. Site Id is {0} Url is {1} Subscription Id is {2}.", ID, Url, sPSiteSubscriptionIdentifier.ToString());
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(sPSiteSubscriptionIdentifier);
		if (string.IsNullOrEmpty(settings.Name))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowSPExceptionWithTraceTag(885837u, ULSCat.msoulscat_WSS_AppDeployment, "SPSiteSubscriptionMetadataForSiteNotFound", Url);
		}
		text = settings.Name;
		ULS.SendTraceTag(2462030u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Subscription name retrieved. Site Id is {0} Url is {1} Subscription Id is {2} Subscription Name is {3}.", ID, Url, sPSiteSubscriptionIdentifier.ToString(), text);
		return text;
	}

	private void SetAppSiteDomainPrefix(string subscriptionName, string appSiteDomainId, List<SPSiteUrl> siteUrls)
	{
		if (string.IsNullOrEmpty(subscriptionName))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2462031u, ULSCat.msoulscat_WSS_AppDeployment, "subscriptionName", typeof(ArgumentNullException));
		}
		if (string.IsNullOrEmpty(appSiteDomainId))
		{
			Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2462032u, ULSCat.msoulscat_WSS_AppDeployment, "appSiteDomainId", typeof(ArgumentNullException));
		}
		ULS.SendTraceTag(2462033u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "Attempting to write app site domain prefix to content db. Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", ID, Url, subscriptionName, appSiteDomainId);
		ContentDatabase.SetAppSiteDomainPrefix(ID, subscriptionName, appSiteDomainId, siteUrls);
		ULS.SendTraceTag(2462034u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "App site domain prefix was written to content db. Site Id is {0} Url is {1} Subscription name is {2} AppSiteDomainId is {3}.", ID, Url, subscriptionName, appSiteDomainId);
		if (string.Compare(appSiteDomainId, m_appSiteDomainId, StringComparison.OrdinalIgnoreCase) != 0 || string.Compare(subscriptionName, m_subscriptionName, StringComparison.OrdinalIgnoreCase) != 0)
		{
			ReloadAppSiteDomainPrefixFromLookupSiteInfo();
			if (string.IsNullOrEmpty(m_appSiteDomainPrefix) || string.IsNullOrEmpty(m_subscriptionName) || string.IsNullOrEmpty(m_appSiteDomainId))
			{
				ULS.SendTraceTag(2462035u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Unexpected, "App site domain prefix for site {0} (Id is {1}) could not be refreshed.", ID, Url);
				Microsoft.SharePoint.Utilities.SPUtility.ThrowArgumentExceptionWithTraceTag(2462036u, ULSCat.msoulscat_WSS_AppDeployment, "appSiteDomainPrefix", typeof(ArgumentException));
			}
		}
	}

	[ClientCallableMethod]
	public bool DeleteMigrationJob(Guid id)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DeleteMigrationJob", TaggingUtilities.ReserveTag(7448160u), TaggingUtilities.ReserveTag(7448161u), TaggingUtilities.ReserveTag(7448162u), SPLogType.Diagnostic, new Dictionary<string, object> { { "JobId", id } });
		if (GetMigrationJobStatus(id) != SPMigrationJobState.None)
		{
			SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(this, SPMigrationJobDefinition.MigrationWorkItemType);
			sPWorkItemCollection.DeleteWorkItem(SiteId, id);
			sPReliabilityMonitor.Success();
			return true;
		}
		string text = string.Format("Unable to delete job {1} not found on target site {0}", SiteId, id);
		ULS.SendTraceTag(7448163u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text);
		sPReliabilityMonitor.ExpectedFailure(0u, text, new Dictionary<string, object>
		{
			{ "jobid", id },
			{ "siteid", SiteId }
		});
		return false;
	}

	internal SPMigrationJobStatusCollection GetMigrationStatus(Guid jobGuid)
	{
		SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(this, SPMigrationJobDefinition.MigrationWorkItemType);
		uint pdwColCount = 0u;
		uint pdwRowCount = 0u;
		object pvarWorkItems = null;
		sPWorkItemCollection.MustGetAllWorkItems = true;
		GetWorkItems(sPWorkItemCollection, out pdwColCount, out pdwRowCount, out pvarWorkItems);
		List<SPMigrationJobStatus> list = new List<SPMigrationJobStatus>();
		foreach (SPWorkItem item in sPWorkItemCollection)
		{
			if (!(jobGuid != Guid.Empty) || !(item.Id != jobGuid))
			{
				SPMigrationJobState jobState;
				try
				{
					SPMigrationWorkItemPayload payload = SPMigrationJobDefinition.GetPayload(item);
					jobState = ((!payload.lastProcessingHeartBeat.HasValue) ? SPMigrationJobState.Queued : SPMigrationJobState.Processing);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7973011u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Error encountered attempt to retrieve migration status for jobId '{0}' - {1}", item.Id, ex.Message);
					throw;
				}
				list.Add(new SPMigrationJobStatus
				{
					JobId = item.Id,
					JobState = jobState
				});
				if (jobGuid == item.Id)
				{
					break;
				}
			}
		}
		return new SPMigrationJobStatusCollection(list);
	}

	[ClientCallableMethod(OperationType = OperationType.Read)]
	public SPMigrationJobStatusCollection GetMigrationStatus()
	{
		return GetMigrationStatus(Guid.Empty);
	}

	[ClientCallableMethod]
	public SPMigrationJobState GetMigrationJobStatus(Guid id)
	{
		SPMigrationJobStatusCollection migrationStatus = GetMigrationStatus(id);
		if (migrationStatus.Count <= 0)
		{
			return SPMigrationJobState.None;
		}
		return migrationStatus[id].JobState;
	}

	private string GetSasPermissionFromUri(Uri uriSource)
	{
		if (uriSource.Query.Length <= 1)
		{
			throw new InvalidOperationException("Url is not a valid SaS url");
		}
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(uriSource.Query.Substring(1));
		try
		{
			return nameValueCollection["sp"];
		}
		catch
		{
			throw new InvalidOperationException("Url is missing permission setting 'sp'");
		}
	}

	[ClientCallableMethod]
	public Guid CreateMigrationJob(Guid gWebId, string azureContainerSourceUri, string azureContainerManifestUri, string azureQueueReportUri)
	{
		ULS.SendTraceTag(7681806u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Creating standard migration job.");
		return CreateMigrationIngestionJob(gWebId, azureContainerSourceUri, azureContainerManifestUri, azureQueueReportUri, null);
	}

	[ClientCallableMethod]
	public Guid CreateMigrationIngestionJob(Guid gWebId, string azureContainerSourceUri, string azureContainerManifestUri, string azureQueueReportUri, IngestionTaskKey ingestionTaskKey)
	{
		Guid jobId = Guid.NewGuid();
		Guid jobIdRet = Guid.Empty;
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("SPSite_CreateMigrationJob", TaggingUtilities.ReserveTag(7164504u), TaggingUtilities.ReserveTag(7164505u), TaggingUtilities.ReserveTag(7164506u), (RootWeb != null && RootWeb.CurrentUser != null) ? RootWeb.CurrentUser.LoginName : string.Empty, (SiteSubscription != null) ? ((Guid)SiteSubscription.Id) : Guid.Empty, null, null, SPLogType.Diagnostic);
		try
		{
			if (!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.MigrationJobPipe))
			{
				string text = $"CreateMigrationJob is not flighted on for target site id: {ID}, url: {Url}";
				ULS.SendTraceTag(6553794u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text);
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7164507u), text);
				return Guid.Empty;
			}
			try
			{
				AzureHelperObj.VerifyAzureContainer(azureContainerSourceUri, AzureContainerPermission.List | AzureContainerPermission.Read);
				AzureHelperObj.VerifyAzureContainer(azureContainerManifestUri, AzureContainerPermission.List | AzureContainerPermission.Read | AzureContainerPermission.Write);
				if (!string.IsNullOrEmpty(azureQueueReportUri))
				{
					AzureHelperObj.VerifyAzureQueue(azureQueueReportUri, AzureContainerPermission.Add);
					ULS.SendTraceTag(6842391u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateMigrationJob is supplied with a realtime reporting Azure Queue for site id:{0}, url {1}, with job id: {2}", ID, Url, jobId);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6553796u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, ex.Message);
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7164509u), ex.Message);
				throw ex;
			}
			if (new Uri(azureContainerSourceUri).LocalPath.Equals(new Uri(azureContainerManifestUri).LocalPath, StringComparison.OrdinalIgnoreCase))
			{
				string text2 = $"CreateMigrationJob called with same container for source and manifest uri, site id: {ID}, url: {Url}";
				ULS.SendTraceTag(6960321u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text2);
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7164513u), text2);
				throw new InvalidOperationException(SPResource.GetString("AzureSourceFileAndManifestIdentical"));
			}
			if (ingestionTaskKey != null)
			{
				ULS.SendTraceTag(7681807u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateMigrationJob was created by the O365 ingestion pipeline. Job: {0}; Task: {1}", ingestionTaskKey.JobId, ingestionTaskKey.TaskId);
			}
			ULS.SendTraceTag(6553798u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateMigrationJob started for site id: {0}, url {1}, with job id: {2}", ID, Url, jobId);
			SPMigrationWorkItemPayload sPMigrationWorkItemPayload = new SPMigrationWorkItemPayload();
			sPMigrationWorkItemPayload.azureContainerSourceUri = azureContainerSourceUri;
			sPMigrationWorkItemPayload.azureContainerManifestUri = azureContainerManifestUri;
			sPMigrationWorkItemPayload.azureQueueReportUri = azureQueueReportUri;
			sPMigrationWorkItemPayload.siteUrl = Url;
			sPMigrationWorkItemPayload.jobId = jobId;
			sPMigrationWorkItemPayload.ingestionKey = ingestionTaskKey;
			SPMigrationWorkItemPayload graph = sPMigrationWorkItemPayload;
			byte[] payload = null;
			try
			{
				using MemoryStream memoryStream = new MemoryStream();
				BinaryFormatter binaryFormatter = new BinaryFormatter();
				binaryFormatter.Serialize(memoryStream, graph);
				payload = memoryStream.ToArray();
			}
			catch (Exception ex2)
			{
				string text3 = $"Cannot create payload for migration work item for site id: {ID}, url: {Url}, error message: {ex2.Message}, jobId: {jobId}";
				ULS.SendTraceTag(6553799u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text3);
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7164514u), text3);
				throw ex2;
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPWeb sPWeb;
				try
				{
					sPWeb = OpenWeb(gWebId);
				}
				catch (Exception ex4)
				{
					string text5 = $"CreateMigrationJob called with invalid web id: {gWebId}. Site id {ID}, url: {Url}. Error: {ex4.Message}";
					ULS.SendTraceTag(6553795u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text5);
					monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7164508u), text5);
					throw new ArgumentException(SPResource.GetString("InvalidWebId", gWebId, Url));
				}
				using (sPWeb)
				{
					try
					{
						DateTime utcNow = DateTime.UtcNow;
						jobIdRet = AddWorkItem(jobId, utcNow, SPMigrationJobDefinition.MigrationWorkItemType, sPWeb.ID, ID, 1, fSetWebId: false, Guid.Empty, Guid.Empty, sPWeb.CurrentUser.ID, payload, null, Guid.Empty);
					}
					catch (Exception ex5)
					{
						string text6 = $"Cannot add migration work item for site id: {ID}, url: {Url}, error message: {ex5.Message}, jobId: {jobId}";
						ULS.SendTraceTag(6553800u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text6);
						monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7164515u), text6);
						throw ex5;
					}
				}
			});
			if (jobIdRet != Guid.Empty)
			{
				ULS.SendTraceTag(6553801u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "CreateMigrationJob site id: {0}, url: {1} and job id: {2} added to Work Item queued", ID, Url, jobId);
				DeploymentRealtimeLogger deploymentRealtimeLogger = new DeploymentRealtimeLogger(jobId, 0, azureQueueReportUri, ingestionTaskKey);
				try
				{
					AbsBlobStoreInfo currentContentAbsStore = AbsHostServices.GetCurrentContentAbsStore();
					ABSHostConfig hostRuntimeConfig = currentContentAbsStore.GetHostRuntimeConfig(ULS.CorrelationGetVisibleID());
					if (hostRuntimeConfig != null && hostRuntimeConfig.SMPDebugQueue != null)
					{
						deploymentRealtimeLogger.AddDebugQueue(hostRuntimeConfig.SMPDebugQueue);
						ULS.SendTraceTag(8718534u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Finished getting debug queue from store, {0}", hostRuntimeConfig.SMPDebugQueue);
					}
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(8718535u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: Unexpected exception getting azure store, {0}", ex3.Message);
				}
				deploymentRealtimeLogger.LogJobQueued(this, azureContainerManifestUri, azureContainerSourceUri);
				monitor.Success();
			}
			else
			{
				string text4 = $"The generated migration job id is invalid empty GUID. Site id: {ID}, url: {Url}";
				ULS.SendTraceTag(6842392u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, text4);
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7164510u), text4);
			}
		}
		finally
		{
			if (monitor != null)
			{
				((IDisposable)monitor).Dispose();
			}
		}
		return jobIdRet;
	}
}
