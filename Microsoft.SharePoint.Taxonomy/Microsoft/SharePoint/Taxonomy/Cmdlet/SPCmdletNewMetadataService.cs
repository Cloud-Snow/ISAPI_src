using System;
using System.Management.Automation;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("New", "SPMetadataServiceApplication", SupportsShouldProcess = true, DefaultParameterSetName = "Default")]
internal class SPCmdletNewMetadataService : SPNewCmdletBase<MetadataWebServiceApplication>
{
	private string administratorAccount;

	private bool doResetPermissions;

	private SPIisWebServiceApplicationPoolPipeBind applicationPool;

	private string databaseName;

	private string credentialDatabasePassword;

	private string databaseServer;

	private string credentialDatabaseUserName;

	private PSCredential databaseCredentials;

	private string failoverDatabaseServer;

	private string fullAccessAccount;

	private string hubUri;

	private string name;

	private SwitchParameter partitionMode;

	private string readAccessAccount;

	private string restrictedAccount;

	private SwitchParameter syndicationErrorReportEnabled;

	private int cacheTimeCheckInterval = PartitionSettings.DefaultCacheCheckInterval;

	private int maxChannelCache = PartitionSettings.DefaultCacheChannelSize;

	[Parameter(Mandatory = false)]
	public string AdministratorAccount
	{
		get
		{
			return administratorAccount;
		}
		set
		{
			administratorAccount = value;
			doResetPermissions = true;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	public SPIisWebServiceApplicationPoolPipeBind ApplicationPool
	{
		get
		{
			return applicationPool;
		}
		set
		{
			applicationPool = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string DatabaseName
	{
		get
		{
			return databaseName;
		}
		set
		{
			databaseName = value;
		}
	}

	private string CredentialDatabasePassword
	{
		get
		{
			return credentialDatabasePassword;
		}
		set
		{
			credentialDatabasePassword = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string DatabaseServer
	{
		get
		{
			return databaseServer;
		}
		set
		{
			databaseServer = value;
		}
	}

	private string CredentialDatabaseUserName
	{
		get
		{
			return credentialDatabaseUserName;
		}
		set
		{
			credentialDatabaseUserName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public PSCredential DatabaseCredentials
	{
		get
		{
			return databaseCredentials;
		}
		set
		{
			databaseCredentials = value;
			if (databaseCredentials == null)
			{
				throw new ArgumentNullException("DatabaseCredentials");
			}
			CredentialDatabaseUserName = CommonUtilities.GetPSCredentialUserName(databaseCredentials);
			CredentialDatabasePassword = SPSecureString.ToString(databaseCredentials.Password);
		}
	}

	[Parameter(Mandatory = false)]
	public string FailoverDatabaseServer
	{
		get
		{
			return failoverDatabaseServer;
		}
		set
		{
			failoverDatabaseServer = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string FullAccessAccount
	{
		get
		{
			return fullAccessAccount;
		}
		set
		{
			fullAccessAccount = value;
			doResetPermissions = true;
		}
	}

	[Parameter(Mandatory = false)]
	public string HubUri
	{
		get
		{
			return hubUri;
		}
		set
		{
			hubUri = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "Default")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "NoQuota")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "Quota")]
	public string Name
	{
		get
		{
			return name;
		}
		set
		{
			name = value;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter PartitionMode
	{
		get
		{
			return partitionMode;
		}
		set
		{
			partitionMode = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ReadAccessAccount
	{
		get
		{
			return readAccessAccount;
		}
		set
		{
			readAccessAccount = value;
			doResetPermissions = true;
		}
	}

	[Parameter(Mandatory = false)]
	public string RestrictedAccount
	{
		get
		{
			return restrictedAccount;
		}
		set
		{
			restrictedAccount = value;
			doResetPermissions = true;
		}
	}

	[Parameter(Mandatory = false)]
	public SwitchParameter SyndicationErrorReportEnabled
	{
		get
		{
			return syndicationErrorReportEnabled;
		}
		set
		{
			syndicationErrorReportEnabled = value;
		}
	}

	[Parameter(Mandatory = false)]
	public int CacheTimeCheckInterval
	{
		get
		{
			return cacheTimeCheckInterval;
		}
		set
		{
			if (value < 1)
			{
				value = 1;
			}
			cacheTimeCheckInterval = value;
		}
	}

	[Parameter(Mandatory = false)]
	public int MaxChannelCache
	{
		get
		{
			return maxChannelCache;
		}
		set
		{
			if (value < 0)
			{
				value = 0;
			}
			maxChannelCache = value;
		}
	}

	[Parameter(Mandatory = true, ParameterSetName = "NoQuota")]
	public SwitchParameter DisablePartitionQuota { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "Quota")]
	[ValidateRange(0, int.MaxValue)]
	public int GroupsPerPartition { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "Quota")]
	[ValidateRange(0, int.MaxValue)]
	public int TermSetsPerPartition { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "Quota")]
	[ValidateRange(0, int.MaxValue)]
	public int TermsPerPartition { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "Quota")]
	[ValidateRange(0, int.MaxValue)]
	public int LabelsPerPartition { get; set; }

	[Parameter(Mandatory = true, ParameterSetName = "Quota")]
	[ValidateRange(0, int.MaxValue)]
	public int PropertiesPerPartition { get; set; }

	[Parameter(Mandatory = false)]
	public SwitchParameter DeferUpgradeActions { get; set; }

	protected override void InternalValidate()
	{
		if (!string.IsNullOrEmpty(Name))
		{
			InvalidOperationException ex = SPCmdletSetMetadataService.ValidateName(Name);
			if (ex != null)
			{
				WriteError(ex, ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
	}

	protected override MetadataWebServiceApplication CreateDataObject()
	{
		SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
		if (ApplicationPool != null)
		{
			sPIisWebServiceApplicationPool = ApplicationPool.Read();
		}
		if (sPIisWebServiceApplicationPool == null)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorInvalidApplicationPool")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
			return null;
		}
		MetadataWebServiceApplication metadataWebServiceApplication = MetadataWebServiceApplication.Create(Name, DatabaseName, DatabaseServer, CredentialDatabaseUserName, CredentialDatabasePassword, FailoverDatabaseServer, sPIisWebServiceApplicationPool, HubUri, SyndicationErrorReportEnabled.ToBool(), isInDefaultAssociation: false, PartitionMode.ToBool(), cacheTimeCheckInterval, maxChannelCache, forceProxyCreation: false, DeferUpgradeActions.ToBool());
		if (doResetPermissions)
		{
			metadataWebServiceApplication.UpdatePermissions(AdministratorAccount, FullAccessAccount, RestrictedAccount, ReadAccessAccount);
		}
		if (!string.IsNullOrEmpty(HubUri))
		{
			ProvisionHub(this, HubUri, PartitionMode.ToBool());
		}
		if (DisablePartitionQuota.IsPresent)
		{
			metadataWebServiceApplication.DatabaseMapper.DisablePartitionQuota();
		}
		else if (base.ParameterSetName.Equals("Quota", StringComparison.OrdinalIgnoreCase))
		{
			metadataWebServiceApplication.DatabaseMapper.EnableAndUpdatePartitionQuota(GroupsPerPartition, TermSetsPerPartition, TermsPerPartition, LabelsPerPartition, PropertiesPerPartition);
		}
		return metadataWebServiceApplication;
	}

	internal static void ProvisionHub(System.Management.Automation.Cmdlet cmdlet, string hubUri, bool isPartitioned)
	{
		if (string.IsNullOrEmpty(hubUri))
		{
			return;
		}
		if (!isPartitioned)
		{
			if (!TaxonomyDatabaseMapper.ProvisionContentTypeSyndicationHub(new Uri(hubUri)))
			{
				cmdlet.WriteWarning(Resources.GetString("ErrorFailedToProvisionHub"));
			}
		}
		else
		{
			cmdlet.WriteWarning(Resources.GetString("WarningHubIgnoredInPartitionMode"));
		}
	}
}
