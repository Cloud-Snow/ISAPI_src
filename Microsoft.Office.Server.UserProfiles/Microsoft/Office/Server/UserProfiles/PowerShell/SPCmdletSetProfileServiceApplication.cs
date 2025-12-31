using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Management.Automation;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Set", "SPProfileServiceApplication", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium, DefaultParameterSetName = "Default")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetProfileServiceApplication : SPCmdlet
{
	private SPServiceApplicationPipeBind m_ServiceApplication;

	private string m_Name;

	private SPIisWebServiceApplicationPoolPipeBind m_ApplicationPool;

	private PSCredential m_ProfileDatabaseCredentials;

	private string m_ProfileDatabaseFailoverServer;

	private PSCredential m_SocialDatabaseCredentials;

	private string m_SocialDatabaseFailoverServer;

	private PSCredential m_ProfileSyncDatabaseCredentials;

	private string m_ProfileSyncDatabaseFailoverServer;

	private SPSitePipeBind m_SiteMySiteHost;

	private SPPrefixPipeBind m_MySiteManagedPath;

	private string m_SiteNamingConflictResolution;

	private bool m_purgeNonImportedObjects;

	private bool? m_useOnlyPreferredDomainControllers = null;

	private bool m_getNonImportedObjects;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPServiceApplicationPipeBind Identity
	{
		get
		{
			return m_ServiceApplication;
		}
		set
		{
			m_ServiceApplication = value;
		}
	}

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

	[Parameter(Mandatory = false)]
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
	public bool PurgeNonImportedObjects
	{
		get
		{
			return m_purgeNonImportedObjects;
		}
		set
		{
			m_purgeNonImportedObjects = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool UseOnlyPreferredDomainControllers
	{
		get
		{
			return m_useOnlyPreferredDomainControllers.Value;
		}
		set
		{
			m_useOnlyPreferredDomainControllers = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool GetNonImportedObjects
	{
		get
		{
			return m_getNonImportedObjects;
		}
		set
		{
			m_getNonImportedObjects = value;
		}
	}

	protected override void InternalValidate()
	{
		SPServiceApplication sPServiceApplication = Identity.Read();
		if (null == sPServiceApplication || !(sPServiceApplication is Microsoft.Office.Server.Administration.UserProfileApplication))
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidIdentity")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (SPServiceApplicationUtilities.GetPartitionOptions(sPServiceApplication) != SPPartitionOptions.UnPartitioned && MySiteHostLocation != null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoMySiteHostLocationForPartitionMode")), ErrorCategory.InvalidArgument, this);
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
		string name = Name;
		if (name != null)
		{
			Microsoft.Office.Server.Administration.UserProfileService userProfileService = sPServiceApplication.Service as Microsoft.Office.Server.Administration.UserProfileService;
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = userProfileService.Applications[name];
			if (userProfileApplication != null && userProfileApplication.Id != sPServiceApplication.Id)
			{
				WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_AppNameConflict")), ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		if (ApplicationPool != null && ApplicationPool.Read() == null)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_NoApplicationPool")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = Identity.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		string name = ((Name != null) ? Name : userProfileApplication.Name);
		SPSite sPSite = ((MySiteHostLocation != null) ? MySiteHostLocation.Read() : null);
		SPPrefix mySiteManagedPath = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetMySiteManagedPath(MySiteManagedPath, sPSite);
		SiteNameFormat siteNamingConflictResolution = Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetSiteNamingConflictResolution(SiteNamingConflictResolution);
		int purgeNonimportedObjects = (PurgeNonImportedObjects ? 1 : userProfileApplication.PurgeNonimportedObjects);
		SPIisWebServiceApplicationPool appPool = ((ApplicationPool != null) ? ApplicationPool.Read() : userProfileApplication.ApplicationPool);
		SPDatabaseParameters profileDatabaseParameters = CreateDatabaseParameters(userProfileApplication.ProfileDatabase, ProfileDBCredentials, ProfileDBFailoverServer, SPDatabaseParameterOptions.None);
		SPDatabaseParameters synchronizationDatabaseParameters = CreateDatabaseParameters(userProfileApplication.SynchronizationDatabase, ProfileSyncDBCredentials, ProfileSyncDBFailoverServer, SPDatabaseParameterOptions.GenerateUniqueName);
		SPDatabaseParameters socialDatabaseParameters = CreateDatabaseParameters(userProfileApplication.SocialDatabase, SocialDBCredentials, SocialDBFailoverServer, SPDatabaseParameterOptions.GenerateUniqueName);
		if (ShouldProcess(userProfileApplication.ToString()))
		{
			userProfileApplication.Update(name, appPool, null, profileDatabaseParameters, synchronizationDatabaseParameters, socialDatabaseParameters);
			if (sPSite != null)
			{
				using (SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(sPSite.ID))
				{
					if (!sPSiteAdministration.RootWebProvisioned)
					{
						sPSiteAdministration.ApplyWebTemplate("SPSMSITEHOST#0");
					}
				}
				userProfileApplication.SetMySiteHost(SPServiceApplicationUtilities.DefaultPartitionId, sPSite, mySiteManagedPath, siteNamingConflictResolution);
			}
			userProfileApplication.PurgeNonimportedObjects = purgeNonimportedObjects;
			if (m_useOnlyPreferredDomainControllers.HasValue)
			{
				userProfileApplication.UseOnlyPreferredDomainControllers = UseOnlyPreferredDomainControllers;
			}
			userProfileApplication.Update();
		}
		if (GetNonImportedObjects || PurgeNonImportedObjects)
		{
			DisplayNonImportedObjects(userProfileApplication);
		}
	}

	internal void DisplayNonImportedObjects(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApp)
	{
		string empty = string.Empty;
		empty = StringResourceManager.GetString(LocStringId.GetNonImportedObjects);
		if (GetNonImportedObjects)
		{
			WriteObject(empty);
		}
		else
		{
			WriteVerbose(empty);
		}
		foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in userProfileApp.GetProfileDatabaseSqlSessions())
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "ImportExport_GetNonimportedObjects");
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@isUsersOnly", SqlDbType.Bit).Value = userProfileApp.IsUsersOnlyILMImport;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.Session.ExecuteReader(sqlCommand);
			int ordinal = sqlDataReader.GetOrdinal("ObjectType");
			int ordinal2 = sqlDataReader.GetOrdinal("Name");
			while (sqlDataReader.Read())
			{
				try
				{
					empty = string.Format(CultureInfo.CurrentCulture, "{0} {1}", new object[2]
					{
						sqlDataReader.GetString(ordinal),
						sqlDataReader.GetString(ordinal2)
					});
					if (GetNonImportedObjects)
					{
						WriteObject(empty);
					}
					else
					{
						WriteVerbose(empty);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1719040565u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetNonImportedObjects exception: {0}.", ex);
				}
			}
		}
	}

	private static SPDatabaseParameters CreateDatabaseParameters(Microsoft.Office.Server.Administration.BaseDatabase database, PSCredential credentials, string failover, SPDatabaseParameterOptions options)
	{
		if (credentials != null || failover != null)
		{
			string username = ((credentials != null) ? Microsoft.Office.Server.UserProfiles.PowerShell.UserProfilePowerShellUtilities.GetPSCredentialUserName(credentials) : database.Username);
			SecureString password = null;
			if (credentials != null)
			{
				password = credentials.Password;
			}
			else if (database.Password != null)
			{
				password = SPSecureString.FromString(database.Password);
			}
			if (failover == null && database.FailoverServer != null)
			{
				failover = database.FailoverServer.Name;
			}
			return SPDatabaseParameters.CreateParameters(database.Name, database.NormalizedDataSource, username, password, failover, options);
		}
		return null;
	}
}
