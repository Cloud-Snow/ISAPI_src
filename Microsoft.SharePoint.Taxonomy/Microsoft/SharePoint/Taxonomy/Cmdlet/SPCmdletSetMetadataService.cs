using System;
using System.Management.Automation;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.Cmdlet;

[Cmdlet("Set", "SPMetadataServiceApplication", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Default")]
internal class SPCmdletSetMetadataService : SPSetCmdletBase<MetadataWebServiceApplication>
{
	private const int MaxNameLength = 128;

	private string administratorAccount;

	private bool doResetPermissions;

	private SPIisWebServiceApplicationPoolPipeBind applicationPool;

	private string databaseName;

	private string credentialDatabasePassword;

	private string databaseServer;

	private bool doSetAuthenticationMode;

	private string credentialDatabaseUserName;

	private PSCredential databaseCredentials;

	private string failoverDatabaseServer;

	private bool doSetFailoverDatabaseServer;

	private string fullAccessAccount;

	private string hubUri;

	private int cacheTimeCheckInterval;

	private int maxChannelCache;

	private bool doNotUnpublishAllPackages;

	private SPMetadataServiceCmdletPipeBind identity;

	private string name;

	private string readAccessAccount;

	private string restrictedAccount;

	private SwitchParameter syndicationErrorReportEnabled;

	private bool syndicationErrorReportEnabledIsPresent;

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

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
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
			doSetAuthenticationMode = true;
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
			doSetAuthenticationMode = true;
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

	[Parameter(Mandatory = false)]
	public SwitchParameter DoNotUnpublishAllPackages
	{
		get
		{
			return doNotUnpublishAllPackages;
		}
		set
		{
			doNotUnpublishAllPackages = value;
		}
	}

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Default")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "NoQuota")]
	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Quota")]
	public SPMetadataServiceCmdletPipeBind Identity
	{
		get
		{
			return identity;
		}
		set
		{
			identity = value;
		}
	}

	[Parameter(Mandatory = false)]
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
			syndicationErrorReportEnabledIsPresent = true;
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

	internal static InvalidOperationException ValidateName(string name)
	{
		InvalidOperationException result = null;
		if (name.Length > 128)
		{
			result = new InvalidOperationException(Resources.GetFormattedString("ErrorNameTooLong", 128));
		}
		return result;
	}

	protected override void InternalValidate()
	{
		if (Identity != null)
		{
			base.DataObject = Identity.Read();
		}
		if (null == base.DataObject)
		{
			WriteError(new InvalidOperationException(Resources.GetString("ErrorNonexistingServiceApplication")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (!string.IsNullOrEmpty(Name))
		{
			InvalidOperationException ex = ValidateName(Name);
			if (ex != null)
			{
				WriteError(ex, ErrorCategory.InvalidArgument, this);
				SkipProcessCurrentRecord();
			}
		}
		if (!ShouldProcessHubUrlChange())
		{
			SkipProcessCurrentRecord();
		}
		PartitionSettings serviceApplicationPartitionSettings = base.DataObject.DatabaseMapper.GetServiceApplicationPartitionSettings();
		maxChannelCache = serviceApplicationPartitionSettings.maxChannelCacheSize;
		cacheTimeCheckInterval = serviceApplicationPartitionSettings.cacheCheckIntervalInSeconds;
	}

	protected override void UpdateDataObject()
	{
		if (doResetPermissions)
		{
			base.DataObject.UpdatePermissions(AdministratorAccount, FullAccessAccount, RestrictedAccount, ReadAccessAccount);
		}
		SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
		if (ApplicationPool != null)
		{
			sPIisWebServiceApplicationPool = ApplicationPool.Read();
		}
		base.DataObject.Update(Name, DatabaseName, DatabaseServer, doSetAuthenticationMode, CredentialDatabaseUserName, CredentialDatabasePassword, doSetFailoverDatabaseServer, FailoverDatabaseServer, sPIisWebServiceApplicationPool, !DoNotUnpublishAllPackages, HubUri, syndicationErrorReportEnabledIsPresent, SyndicationErrorReportEnabled.ToBool(), cacheTimeCheckInterval, maxChannelCache);
		if (!string.IsNullOrEmpty(HubUri))
		{
			SPCmdletNewMetadataService.ProvisionHub(this, HubUri, base.DataObject.IsPartitioned);
		}
		if (DisablePartitionQuota.IsPresent)
		{
			base.DataObject.DatabaseMapper.DisablePartitionQuota();
		}
		else if (base.ParameterSetName.Equals("Quota", StringComparison.OrdinalIgnoreCase))
		{
			base.DataObject.DatabaseMapper.EnableAndUpdatePartitionQuota(GroupsPerPartition, TermSetsPerPartition, TermsPerPartition, LabelsPerPartition, PropertiesPerPartition);
		}
	}

	private bool ShouldProcessHubUrlChange()
	{
		bool flag = false;
		if (string.IsNullOrEmpty(HubUri))
		{
			return true;
		}
		Uri contentTypeSyndicationHubLocal = base.DataObject.DatabaseMapper.GetContentTypeSyndicationHubLocal(base.DataObject.ResolvePartitionId(SPServiceApplicationUtilities.DefaultPartitionId));
		if (contentTypeSyndicationHubLocal != null)
		{
			return ShouldProcessHubUriChange(this, base.DataObject.Name, contentTypeSyndicationHubLocal, new Uri(HubUri), DoNotUnpublishAllPackages);
		}
		return true;
	}

	internal static bool ShouldProcessHubUriChange(SPCmdlet cmdlet, string dataObjectName, Uri existingHubUri, Uri newHubUri, bool doNotUnpublishAllPackages)
	{
		bool flag = false;
		flag = !(existingHubUri != null) || (SyndicationUtility.IsHubSite(existingHubUri, newHubUri) ? true : false);
		if (!flag && cmdlet.Host != null)
		{
			flag = cmdlet.ShouldProcess(dataObjectName, Resources.GetFormattedString("HubUrlChangeConfirmation", newHubUri.ToString()));
			if (flag && doNotUnpublishAllPackages)
			{
				flag = cmdlet.ShouldProcess(dataObjectName, Resources.GetString("NoUnpublishAllConfirmation"));
			}
		}
		return flag;
	}
}
