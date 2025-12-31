using System;
using System.IO;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.SharePoint;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Update", "SPRepopulateMicroblogFeedCache", SupportsShouldProcess = false, ConfirmImpact = ConfirmImpact.Low, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletUpdateMicroblogFeedCache : SPCmdlet
{
	private const string ParameterSetNameFL = "FollowableList";

	private const string ParameterSetNameDefault = "Default";

	private SPServiceApplicationProxyPipeBind m_Proxy;

	private SPSiteSubscriptionPipeBind m_siteSubscription;

	private Guid m_partitionID;

	private string m_accountName;

	private string m_siteUrl;

	private MicroBlogEntityType m_targetEntityType;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_userProfileApplicationProxy;

	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Default")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public SPServiceApplicationProxyPipeBind ProfileServiceApplicationProxy
	{
		get
		{
			return m_Proxy;
		}
		set
		{
			m_Proxy = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true, ParameterSetName = "Default")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public SPSiteSubscriptionPipeBind SiteSubscription
	{
		get
		{
			return m_siteSubscription;
		}
		set
		{
			m_siteSubscription = value;
		}
	}

	[Parameter(Mandatory = false, ParameterSetName = "Default")]
	[ValidateNotNull]
	public string AccountName
	{
		get
		{
			return m_accountName;
		}
		set
		{
			m_accountName = value;
		}
	}

	[Parameter(Mandatory = false, ParameterSetName = "Default")]
	[ValidateNotNull]
	public string SiteUrl
	{
		get
		{
			return m_siteUrl;
		}
		set
		{
			m_siteUrl = value;
		}
	}

	[Parameter(Mandatory = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public Guid SiteId { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public Guid WebId { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public Guid ListId { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "FollowableList")]
	[ValidateNotNull]
	public string ListRootFolderUrl { get; set; }

	protected override void InternalValidate()
	{
		m_userProfileApplicationProxy = ProfileServiceApplicationProxy.Read() as Microsoft.Office.Server.Administration.UserProfileApplicationProxy;
		if (null == m_userProfileApplicationProxy)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplicationProxy")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteSubscription(m_userProfileApplicationProxy, SiteSubscription, out m_partitionID);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!base.ParameterSetName.Equals("FollowableList", StringComparison.OrdinalIgnoreCase))
		{
			if (string.IsNullOrEmpty(m_accountName))
			{
				if (string.IsNullOrEmpty(m_siteUrl))
				{
					ULS.SendTraceTag(2430416u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPRepopulateMicroblogFeedCache: Both AccountName and SiteUrl have been provided.");
					WriteError(new ArgumentException(StringResourceManager.GetString("UserProfilePowerShell_MissingNameAndUrl")), ErrorCategory.InvalidArgument, this);
					SkipProcessCurrentRecord();
				}
				ULS.SendTraceTag(2430417u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPRepopulateMicroblogFeedCache: SiteURL is provided - repopulating site entity.");
				m_targetEntityType = MicroBlogEntityType.Site;
			}
			else if (!string.IsNullOrEmpty(m_siteUrl))
			{
				ULS.SendTraceTag(2430418u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPRepopulateMicroblogFeedCache: None of AccountName or SiteURL is provided.");
				WriteError(new ArgumentException(StringResourceManager.GetString("UserProfilePowerShell_ExtraNameOrUrl")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
			else
			{
				ULS.SendTraceTag(2430419u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "SPRepopulateMicroblogFeedCache: AccountName is provided - repopulating user entity.");
				m_targetEntityType = MicroBlogEntityType.User;
			}
		}
		else if (!ListRootFolderUrl.EndsWith("/Lists/PublishedFeed", StringComparison.OrdinalIgnoreCase))
		{
			ULS.SendTraceTag(3503121u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPRepopulateMicroblogFeedCache: wrong ListRootFolderUrl {0}.", ListRootFolderUrl);
			WriteError(new ArgumentOutOfRangeException("ListRootFolderUrl"), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheManager = new Microsoft.Office.Server.FeedCache.FeedCacheManager(m_userProfileApplicationProxy, m_partitionID);
		MicroBlogEntity microBlogEntity = null;
		Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = null;
		UserProfileManager userProfileManager = new UserProfileManager(m_userProfileApplicationProxy, m_partitionID);
		if (base.ParameterSetName.Equals("FollowableList", StringComparison.OrdinalIgnoreCase))
		{
			feedCacheEntity = GetFeedCacheEntity(userProfileManager);
		}
		else
		{
			switch (m_targetEntityType)
			{
			case MicroBlogEntityType.User:
			{
				UserProfile userProfile = userProfileManager.GetUserProfile(m_accountName);
				if (userProfile == null)
				{
					ULS.SendTraceTag(2430420u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPRepopulateMicroblogFeedCache: Unable to load UserProfile.");
				}
				else
				{
					microBlogEntity = new MicroBlogEntity(userProfile);
				}
				break;
			}
			case MicroBlogEntityType.Site:
				try
				{
					using SPSite sPSite = new SPSite(m_siteUrl);
					using SPWeb sPWeb = sPSite.OpenWeb();
					microBlogEntity = new MicroBlogEntity(sPSite.ID, sPWeb.ID, m_partitionID);
					MicroBlogEntity microBlogEntity2 = microBlogEntity;
					Uri personalURI = (microBlogEntity.EntityURI = MBUtilities.StringToUri(m_siteUrl));
					microBlogEntity2.PersonalURI = personalURI;
				}
				catch (FileNotFoundException ex)
				{
					ULS.SendTraceTag(2430421u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Error opening the site at {0}. Got FileNotFoundException which means that either the site URL is not correct, or that the current user doesn't have access to that content Database: {1}", m_siteUrl, ex.ToString());
					WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_SiteNotFound")), ErrorCategory.ObjectNotFound, this);
					return;
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2430422u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "Error opening the site at {0}. Exception: {1}", m_siteUrl, ex2.ToString());
					WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed")), ErrorCategory.ObjectNotFound, this);
					return;
				}
				break;
			}
			if (microBlogEntity == null)
			{
				ULS.SendTraceTag(2430423u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPRepopulateMicroblogFeedCache: Unable to load target entity to repopulate.");
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed")), ErrorCategory.ObjectNotFound, this);
				return;
			}
			feedCacheEntity = microBlogEntity.FeedCacheEntity();
		}
		if (feedCacheEntity == null)
		{
			ULS.SendTraceTag(3503122u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, "SPRepopulateMicroblogFeedCache: Unable to get feed cache entity.");
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed")), ErrorCategory.ObjectNotFound, this);
			return;
		}
		bool flag = base.ParameterSetName.Equals("FollowableList", StringComparison.OrdinalIgnoreCase);
		bool flag2 = !string.IsNullOrWhiteSpace(m_accountName);
		if (feedCacheManager.RepopulateEntity(feedCacheEntity))
		{
			string output;
			object[] data;
			if (flag)
			{
				output = "SPRepopulateMicroblogFeedCache: Repopulation succeeded for {0} [SiteId {1}, WebId {2}, ListId {3}]";
				data = new object[4] { "FollowableList", SiteId, WebId, ListId };
			}
			else
			{
				output = "SPRepopulateMicroblogFeedCache: Repopulation succeeded for {0} [{1}]";
				data = new object[2]
				{
					microBlogEntity.EntityType,
					flag2 ? m_accountName : m_siteUrl
				};
			}
			ULS.SendTraceTag(3541069u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, output, data);
			WriteObject(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationStarted")));
		}
		else
		{
			string output2;
			object[] data2;
			if (flag)
			{
				output2 = "SPRepopulateMicroblogFeedCache: Repopulation failed for {0} [SiteId {1}, WebId {2}, ListId {3}]";
				data2 = new object[4] { "FollowableList", SiteId, WebId, ListId };
			}
			else
			{
				output2 = "SPRepopulateMicroblogFeedCache: Repopulation failed for {0} [{1}]";
				data2 = new object[2]
				{
					microBlogEntity.EntityType,
					flag2 ? m_accountName : m_siteUrl
				};
			}
			ULS.SendTraceTag(3541070u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Medium, output2, data2);
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed")), ErrorCategory.NotSpecified, this);
		}
	}

	private static bool IsMySite(UserProfileManager upm, string siteUrl)
	{
		if (string.IsNullOrEmpty(siteUrl))
		{
			throw new ArgumentOutOfRangeException("siteUrl");
		}
		bool result = false;
		string mySiteHostUrl = upm.MySiteHostUrl;
		if (!string.IsNullOrEmpty(mySiteHostUrl))
		{
			Uri uriSubsumer = new Uri(mySiteHostUrl);
			Uri uriSubsumed = new Uri(siteUrl);
			if (SPUtility.UrlSubsumes(uriSubsumed, uriSubsumer, caseSensitive: false) != -1)
			{
				result = true;
			}
		}
		return result;
	}

	private Microsoft.Office.Server.FeedCache.FeedCacheEntity GetFeedCacheEntity(UserProfileManager upm)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = null;
		string text = ListRootFolderUrl.Remove(ListRootFolderUrl.LastIndexOf("/Lists/PublishedFeed", StringComparison.OrdinalIgnoreCase));
		if (IsMySite(upm, ListRootFolderUrl))
		{
			ULS.SendTraceTag(3503123u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "IsMySite {0}", ListRootFolderUrl);
			return new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User, SiteId, WebId, ListId, Guid.Empty, text, m_partitionID);
		}
		ULS.SendTraceTag(3503124u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Verbose, "IsNotMySite {0}", ListRootFolderUrl);
		MicroBlogEntity microBlogEntity = new MicroBlogEntity(SiteId, WebId, m_partitionID);
		Uri personalURI = (microBlogEntity.EntityURI = MBUtilities.StringToUri(text));
		microBlogEntity.PersonalURI = personalURI;
		return microBlogEntity.FeedCacheEntity();
	}
}
