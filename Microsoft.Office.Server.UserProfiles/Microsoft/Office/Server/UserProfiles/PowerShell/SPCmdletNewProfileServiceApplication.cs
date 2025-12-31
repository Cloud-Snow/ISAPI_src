using System;
using System.Management.Automation;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("New", "SPProfileServiceApplication", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Low, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletNewProfileServiceApplication : SPCmdlet
{
	private string m_Name;

	private SPIisWebServiceApplicationPoolPipeBind m_ApplicationPool;

	private string m_ProfileDatabaseName;

	private string m_ProfileDatabaseServer;

	private PSCredential m_ProfileDatabaseCredentials;

	private string m_ProfileDatabaseFailoverServer;

	private string m_SocialDatabaseName;

	private string m_SocialDatabaseServer;

	private PSCredential m_SocialDatabaseCredentials;

	private string m_SocialDatabaseFailoverServer;

	private string m_ProfileSyncDatabaseName;

	private string m_ProfileSyncDatabaseServer;

	private PSCredential m_ProfileSyncDatabaseCredentials;

	private string m_ProfileSyncDatabaseFailoverServer;

	private bool m_fPartitioned;

	private SPSitePipeBind m_SiteMySiteHost;

	private SPPrefixPipeBind m_MySiteManagedPath;

	private string m_SiteNamingConflictResolution;

	[Parameter(Mandatory = false)]
	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			m_Name = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	[ValidateNotNull]
	public SPIisWebServiceApplicationPoolPipeBind ApplicationPool
	{
		get
		{
			return m_ApplicationPool;
		}
		set
		{
			m_ApplicationPool = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileDBName
	{
		get
		{
			return m_ProfileDatabaseName;
		}
		set
		{
			m_ProfileDatabaseName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileDBServer
	{
		get
		{
			return m_ProfileDatabaseServer;
		}
		set
		{
			m_ProfileDatabaseServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public PSCredential ProfileDBCredentials
	{
		get
		{
			return m_ProfileDatabaseCredentials;
		}
		set
		{
			m_ProfileDatabaseCredentials = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileDBFailoverServer
	{
		get
		{
			return m_ProfileDatabaseFailoverServer;
		}
		set
		{
			m_ProfileDatabaseFailoverServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string SocialDBName
	{
		get
		{
			return m_SocialDatabaseName;
		}
		set
		{
			m_SocialDatabaseName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string SocialDBServer
	{
		get
		{
			return m_SocialDatabaseServer;
		}
		set
		{
			m_SocialDatabaseServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public PSCredential SocialDBCredentials
	{
		get
		{
			return m_SocialDatabaseCredentials;
		}
		set
		{
			m_SocialDatabaseCredentials = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string SocialDBFailoverServer
	{
		get
		{
			return m_SocialDatabaseFailoverServer;
		}
		set
		{
			m_SocialDatabaseFailoverServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileSyncDBName
	{
		get
		{
			return m_ProfileSyncDatabaseName;
		}
		set
		{
			m_ProfileSyncDatabaseName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileSyncDBServer
	{
		get
		{
			return m_ProfileSyncDatabaseServer;
		}
		set
		{
			m_ProfileSyncDatabaseServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public PSCredential ProfileSyncDBCredentials
	{
		get
		{
			return m_ProfileSyncDatabaseCredentials;
		}
		set
		{
			m_ProfileSyncDatabaseCredentials = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ProfileSyncDBFailoverServer
	{
		get
		{
			return m_ProfileSyncDatabaseFailoverServer;
		}
		set
		{
			m_ProfileSyncDatabaseFailoverServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter PartitionMode
	{
		get
		{
			return m_fPartitioned;
		}
		set
		{
			m_fPartitioned = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "MySiteSettings")]
	public SPSitePipeBind MySiteHostLocation
	{
		get
		{
			return m_SiteMySiteHost;
		}
		set
		{
			m_SiteMySiteHost = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = true, ParameterSetName = "MySiteSettings")]
	public SPPrefixPipeBind MySiteManagedPath
	{
		get
		{
			return m_MySiteManagedPath;
		}
		set
		{
			m_MySiteManagedPath = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipeline = false, ParameterSetName = "MySiteSettings")]
	[ValidateSet(new string[] { "None", "Resolve", "Block" }, IgnoreCase = true)]
	public string SiteNamingConflictResolution
	{
		get
		{
			return m_SiteNamingConflictResolution;
		}
		set
		{
			m_SiteNamingConflictResolution = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter DeferUpgradeActions { get; set; }

	private static Microsoft.Office.Server.Administration.UserProfileService UserProfileService => SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();

	protected override void InternalValidate()
	{
		if (null == UserProfileService)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileService")), ErrorCategory.InvalidOperation, this);
			SkipProcessCurrentRecord();
		}
		if (Name != null)
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileService.Applications[Name];
			if (userProfileApplication != null)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_AppNameConflict")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		if ((bool)PartitionMode && MySiteHostLocation != null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoMySiteHostLocationForPartitionMode")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (ProfileDBServer == null && (ProfileDBCredentials != null || ProfileDBFailoverServer != null))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidProfileDBParameters")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SocialDBServer == null && (SocialDBCredentials != null || SocialDBFailoverServer != null))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidSocialDBParameters")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (ProfileSyncDBServer == null && (ProfileSyncDBCredentials != null || ProfileSyncDBFailoverServer != null))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidProfileSyncDBParameters")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		Exception ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteHostLocation(MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateMySiteManagedPath(MySiteManagedPath, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		ex = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.ValidateSiteNamingConflictResolution(SiteNamingConflictResolution, MySiteHostLocation);
		if (ex != null)
		{
			WriteError(ex, ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (ApplicationPool.Read() == null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoApplicationPool")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (ProfileSyncDBName != null && ProfileSyncDBName.CompareTo(Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(ProfileSyncDBName))) != 0)
		{
			WriteError(new NotSupportedException(StringResourceManager.GetString("InvalidSynchronizationDatabase")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		string text = Name;
		if (text == null)
		{
			text = "ProfileServiceApplication_" + Guid.NewGuid().ToString();
		}
		SPPartitionOptions partitionOptions = (PartitionMode ? SPPartitionOptions.UniquePartitionPerSubscription : SPPartitionOptions.UnPartitioned);
		SPSite sPSite = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, sPSite);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		SPIisWebServiceApplicationPool appPool = ((ApplicationPool != null) ? ApplicationPool.Read() : null);
		if (ProfileSyncDBName != null && ProfileSyncDBName.CompareTo(Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(ProfileSyncDBName))) != 0)
		{
			throw new NotSupportedException(StringResourceManager.GetString("InvalidSynchronizationDatabase"));
		}
		if (!ShouldProcess(text))
		{
			return;
		}
		SPDatabaseParameters profileDatabaseParameters = SPDatabaseParameters.CreateParameters((ProfileDBName != null) ? ProfileDBName : (text + "_ProfileDB"), ProfileDBServer, (ProfileDBCredentials != null) ? Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetPSCredentialUserName(ProfileDBCredentials) : null, (ProfileDBCredentials != null) ? ProfileDBCredentials.Password : null, ProfileDBFailoverServer, (ProfileDBName == null) ? SPDatabaseParameterOptions.GenerateUniqueName : SPDatabaseParameterOptions.None);
		SPDatabaseParameters synchronizationDatabaseParameters = SPDatabaseParameters.CreateParameters((ProfileSyncDBName != null) ? ProfileSyncDBName : Microsoft.Office.Server.Administration.SynchronizationDatabase.EnsureASCIIName(text + "_SyncDB_" + Guid.NewGuid().ToString()), ProfileSyncDBServer, (ProfileSyncDBCredentials != null) ? Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetPSCredentialUserName(ProfileSyncDBCredentials) : null, (ProfileSyncDBCredentials != null) ? ProfileSyncDBCredentials.Password : null, ProfileSyncDBFailoverServer, SPDatabaseParameterOptions.None);
		SPDatabaseParameters socialDatabaseParameters = SPDatabaseParameters.CreateParameters((SocialDBName != null) ? SocialDBName : (text + "_SocialDB"), SocialDBServer, (SocialDBCredentials != null) ? Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetPSCredentialUserName(SocialDBCredentials) : null, (SocialDBCredentials != null) ? SocialDBCredentials.Password : null, SocialDBFailoverServer, (SocialDBName == null) ? SPDatabaseParameterOptions.GenerateUniqueName : SPDatabaseParameterOptions.None);
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = Microsoft.Office.Server.Administration.UserProfileApplication.Create(text, UserProfileService, appPool, profileDatabaseParameters, synchronizationDatabaseParameters, socialDatabaseParameters, partitionOptions, null);
		userProfileApplication.Status = SPObjectStatus.Offline;
		userProfileApplication.Update();
		Exception ex = null;
		try
		{
			Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = userProfileApplication.ProfileDatabase;
			if (profileDatabase != null)
			{
				profileDatabase.ShouldDeferUpgradeActions = DeferUpgradeActions.ToBool();
			}
			Microsoft.Office.Server.Administration.SocialDatabase socialDatabase = userProfileApplication.SocialDatabase;
			if (socialDatabase != null)
			{
				socialDatabase.ShouldDeferUpgradeActions = DeferUpgradeActions.ToBool();
			}
			Microsoft.Office.Server.Administration.SynchronizationDatabase synchronizationDatabase = userProfileApplication.SynchronizationDatabase;
			if (synchronizationDatabase != null)
			{
				synchronizationDatabase.ShouldDeferUpgradeActions = DeferUpgradeActions.ToBool();
			}
			userProfileApplication.Provision();
			if (sPSite != null)
			{
				userProfileApplication.SetMySiteHost(SPServiceApplicationUtilities.DefaultPartitionId, sPSite, mySiteManagedPath, siteNamingConflictResolution);
			}
		}
		catch (Exception ex2)
		{
			if (SPUtility.FIsFatalException(ex2))
			{
				ThrowTerminatingError(ex2, ErrorCategory.InvalidOperation, userProfileApplication);
			}
			ex = ex2;
			ULS.SendTraceTag(5792024u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error provisioning UserProfileApplication: {0}", ex2);
			WriteError(ex2, ErrorCategory.InvalidOperation, userProfileApplication);
		}
		if (ex != null)
		{
			CleanupUserProfileApplication(userProfileApplication, deleteData: false);
			ThrowTerminatingError(ex, ErrorCategory.InvalidOperation, userProfileApplication);
		}
		WriteObject(userProfileApplication);
	}

	private void CleanupUserProfileApplication(Microsoft.Office.Server.Administration.UserProfileApplication profileApplication, bool deleteData)
	{
		if (profileApplication == null)
		{
			return;
		}
		Guid id = profileApplication.Id;
		ULS.SendTraceTag(5792025u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Starting cleanup of UserProfileApplication [Id={0}].", id);
		try
		{
			profileApplication.Unprovision(deleteData);
			ULS.SendTraceTag(5792026u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication [Id={0}] is now unprovisioned.", id);
		}
		catch (Exception ex)
		{
			if (SPUtility.FIsFatalException(ex))
			{
				ThrowTerminatingError(ex, ErrorCategory.InvalidOperation, profileApplication);
			}
			ULS.SendTraceTag(5792027u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error unprovisioning UserProfileApplication [Id={0}]: {1}", id, ex);
			WriteError(ex, ErrorCategory.InvalidOperation, profileApplication);
		}
		profileApplication.Status = SPObjectStatus.Offline;
		try
		{
			profileApplication.Update();
			ULS.SendTraceTag(5792028u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication [Id={0}] is now Offline.", id);
		}
		catch (SPConcurrencyException ex2)
		{
			ULS.SendTraceTag(5792029u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Retrying update of UserProfileApplication [Id={0}] due to concurrency exception: {1}", id, ex2);
			profileApplication = UserProfileService.Applications[id];
			if (profileApplication != null)
			{
				profileApplication.Status = SPObjectStatus.Offline;
				profileApplication.Update();
			}
			else
			{
				ULS.SendTraceTag(5792030u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileApplication [Id={0}] does not exist anymore.", id);
			}
		}
		catch (Exception ex3)
		{
			if (SPUtility.FIsFatalException(ex3))
			{
				ThrowTerminatingError(ex3, ErrorCategory.InvalidOperation, profileApplication);
			}
			ULS.SendTraceTag(5792031u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error updating UserProfileApplication state to Offline: {0}", ex3);
			WriteError(ex3, ErrorCategory.InvalidOperation, profileApplication);
		}
		if (profileApplication != null)
		{
			try
			{
				profileApplication.Delete();
				ULS.SendTraceTag(5792032u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileApplication [Id={0}] has been removed.", id);
			}
			catch (Exception ex4)
			{
				if (SPUtility.FIsFatalException(ex4))
				{
					ThrowTerminatingError(ex4, ErrorCategory.InvalidOperation, profileApplication);
				}
				ULS.SendTraceTag(5792033u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error removing UserProfileApplication: {0}", ex4);
				WriteError(ex4, ErrorCategory.InvalidOperation, profileApplication);
			}
		}
		ULS.SendTraceTag(5792034u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Completed cleanup of UserProfileApplication [Id={0}].", id);
	}
}
