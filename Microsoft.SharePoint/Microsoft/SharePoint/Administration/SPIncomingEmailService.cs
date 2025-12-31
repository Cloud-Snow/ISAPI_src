using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.DirectorySoap;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents the service that is used in Windows SharePoint Services for incoming e-mail timer jobs.</summary>
[Guid("1F503A44-EA73-498E-B002-F6037E004D84")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPIncomingEmailService : SPService
{
	private bool? m_DesiredTimerState;

	[Persisted]
	private string m_DropFolder;

	[Persisted]
	private int m_MaxServerRelativeFileUrlLength = 251;

	[Persisted]
	private int m_RetryDeliveryInterval = 24;

	[Persisted]
	private int m_SmtpInstanceId;

	[Persisted]
	private bool m_UseAutomaticSettings = true;

	[Persisted]
	private string m_ServerDisplayAddress;

	[Persisted]
	private string m_AliasPrefix;

	[Persisted]
	private string m_ServerAddress;

	[Persisted]
	private bool m_UseDirectoryManagementService;

	[Persisted]
	private bool m_RemoteDirectoryManagementService;

	[Persisted]
	private string m_DirectoryManagementServiceUrl;

	[Persisted]
	private int m_DirectoryManagementServiceVersion = 1;

	[Persisted]
	private bool m_DistributionGroupsEnabled = true;

	[Persisted]
	private bool m_DLsRequireAuthenticatedSenders = true;

	[Persisted]
	private string[] m_IPRestrictionList;

	private long m_PendingDLCacheVersion;

	private SPVolatileCache<PendingDLRecord, bool> m_PendingDLCache = new SPVolatileCache<PendingDLRecord, bool>();

	/// <summary>Gets the display name that is used to describe the object type within the administrative user interface.</summary>
	/// <returns>A string that contains the display name that is used to describe the object type.</returns>
	public override string TypeName => SPResource.GetString("IncomingEmailServiceInstanceTypeName");

	public override string Description => SPResource.GetString("IncomingEmailServiceDescription");

	/// <summary>Gets a Boolean value that indicates whether an instance of the incoming e-mail service must be running on at least one computer in the server farm.</summary>
	/// <returns>true if the incoming e-mail service must be running on at least one computer; otherwise, false.</returns>
	public override bool Required => true;

	/// <summary>Gets or sets the drop folder that Windows SharePoint Services checks for incoming e-mail messages that arrive from the Simple Mail Transfer Protocol (SMTP) service.</summary>
	/// <returns>A string that contains the file system path to the drop folder, for example: c:\inetpub\mailroot\drop.</returns>
	public string DropFolder
	{
		get
		{
			return m_DropFolder;
		}
		set
		{
			if (!SPServer.IsValidAbsolutePath(value))
			{
				throw new ArgumentException(SPResource.GetString("IncomingEmailDropFolderInvalid"));
			}
			m_DropFolder = value;
		}
	}

	public int MaxServerRelativeFileUrlLength
	{
		get
		{
			return m_MaxServerRelativeFileUrlLength;
		}
		set
		{
			if (value < 1 || value > 256)
			{
				CultureInfo invariantCulture = CultureInfo.InvariantCulture;
				throw new ArgumentOutOfRangeException(SPResource.GetString("NumberFieldRangeError", 1.ToString(invariantCulture), 256.ToString(invariantCulture)));
			}
			m_MaxServerRelativeFileUrlLength = value;
		}
	}

	public int RetryDeliveryInterval
	{
		get
		{
			return m_RetryDeliveryInterval;
		}
		set
		{
			m_RetryDeliveryInterval = value;
		}
	}

	/// <summary>Gets or sets the ID of the Internet Information Services (IIS) Simple Mail Transfer Protocol (SMTP) instance to configure with IP security settings.</summary>
	/// <returns>A 32-bit integer that specifies the ID of the SMTP instance.</returns>
	public int SmtpInstanceId
	{
		get
		{
			return m_SmtpInstanceId;
		}
		set
		{
			if (UseAutomaticSettings)
			{
				throw new InvalidOperationException(SPResource.GetString("TurnOffAutomaticSmtp"));
			}
			m_SmtpInstanceId = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether incoming e-mail settings are automatically gathered from the default Internet Information Services (IIS) Simple Mail Transfer Protocol (SMTP) instance.</summary>
	/// <returns>true to automatically gather incoming e-mail settings from the default IIS SMTP instance; otherwise, false.</returns>
	public bool UseAutomaticSettings
	{
		get
		{
			return m_UseAutomaticSettings;
		}
		set
		{
			m_UseAutomaticSettings = value;
		}
	}

	/// <summary>Gets or sets the suffix of the e-mail server address that is displayed in the administrative user interface.</summary>
	/// <returns>A string that contains the suffix of the e-mail server address. For example, if the address is MyList@example.com, then the ServerDisplayAddress property contains example.com.</returns>
	public string ServerDisplayAddress
	{
		get
		{
			return m_ServerDisplayAddress;
		}
		set
		{
			m_ServerDisplayAddress = value;
		}
	}

	public string AliasPrefix
	{
		get
		{
			return m_AliasPrefix;
		}
		set
		{
			SPEmailMap.ValidateEmailAliasCore(value);
			m_AliasPrefix = value;
		}
	}

	/// <summary>Gets or sets the name of the server where incoming e-mail messages are received.</summary>
	/// <returns>A string that contains the name of the server.</returns>
	public string ServerAddress
	{
		get
		{
			return m_ServerAddress;
		}
		set
		{
			m_ServerAddress = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the incoming e-mail service uses a SharePoint Directory Management SOAP Web service.</summary>
	/// <returns>true to use a SharePoint Directory Management Web service for the incoming e-mail service; otherwise, false.</returns>
	public bool UseDirectoryManagementService
	{
		get
		{
			return m_UseDirectoryManagementService;
		}
		set
		{
			m_UseDirectoryManagementService = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to use a remote directory management service to create distribution groups and contacts.</summary>
	/// <returns>true to specify that the directory management service is remote; otherwise, false.</returns>
	public bool RemoteDirectoryManagementService
	{
		get
		{
			return m_RemoteDirectoryManagementService;
		}
		set
		{
			m_RemoteDirectoryManagementService = value;
		}
	}

	/// <summary>Gets or sets the URL of the SharePoint Directory Management SOAP Web service.</summary>
	/// <returns>A string that contains the URL of the SharePoint Directory Management Web service, for example: http://MyServer:Port#/_vti_bin/SharepointEmailWS.asmx.</returns>
	public string DirectoryManagementServiceUrl
	{
		get
		{
			if (UseDirectoryManagementService && !RemoteDirectoryManagementService && SPAdministrationWebApplication.Local != null)
			{
				SPUrlZone zone = SPUrlZone.Default;
				if (SPContext.Current != null && SPContext.Current.Site != null)
				{
					zone = SPContext.Current.Site.Zone;
				}
				string text = SPAdministrationWebApplication.Local.GetResponseUri(zone).ToString();
				return text + "_vti_bin/SharePointEmailWS.asmx";
			}
			return m_DirectoryManagementServiceUrl;
		}
		set
		{
			m_DirectoryManagementServiceUrl = value;
		}
	}

	public int DirectoryManagementServiceVersion
	{
		get
		{
			if (m_DirectoryManagementServiceVersion < 1)
			{
				m_DirectoryManagementServiceVersion = 1;
			}
			return m_DirectoryManagementServiceVersion;
		}
		set
		{
			if (value != 1 && value != 2)
			{
				throw new ArgumentException(SPResource.GetString("DirectoryManagementServiceVersionInvalid"));
			}
			m_DirectoryManagementServiceVersion = value;
			if (!DmsVersionSupportsGroups(value))
			{
				DistributionGroupsEnabled = false;
			}
		}
	}

	internal SPDirectoryManagementProxy DirectoryManagementService => new SPDirectoryManagementProxy(DirectoryManagementServiceUrl, DirectoryManagementServiceVersion);

	/// <summary>Gets or sets a Boolean value that specifies whether to allow creation of distribution groups from SharePoint sites.</summary>
	/// <returns>true to allow creation of distribution groups from SharePoint sites; otherwise, false.</returns>
	public bool DistributionGroupsEnabled
	{
		get
		{
			return m_DistributionGroupsEnabled;
		}
		set
		{
			m_DistributionGroupsEnabled = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to enable delivery of incoming e-mail.</summary>
	/// <returns>true to enable delivery of incoming e-mail; otherwise, false.</returns>
	public bool Enabled
	{
		get
		{
			if (m_DesiredTimerState.HasValue)
			{
				return m_DesiredTimerState.Value;
			}
			return CurrentTimerState;
		}
		set
		{
			m_DesiredTimerState = value;
		}
	}

	private bool CurrentTimerState
	{
		get
		{
			SPIncomingEmailJobDefinition value = base.JobDefinitions.GetValue<SPIncomingEmailJobDefinition>("job-email-delivery");
			return value != null;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to require authenticated senders for e-mail messages that are sent to distribution groups.</summary>
	/// <returns>true to require authenticated senders for e-mail messages to distribution groups; otherwise, false.</returns>
	public bool DLsRequireAuthenticatedSenders
	{
		get
		{
			return m_DLsRequireAuthenticatedSenders;
		}
		set
		{
			m_DLsRequireAuthenticatedSenders = value;
		}
	}

	internal long PendingDLCacheVersion
	{
		get
		{
			return m_PendingDLCacheVersion;
		}
		set
		{
			m_PendingDLCacheVersion = value;
		}
	}

	internal SPVolatileCache<PendingDLRecord, bool> PendingDLCache => m_PendingDLCache;

	internal void FlushPendingDLCache()
	{
		m_PendingDLCache.Clear();
		m_PendingDLCacheVersion = 0L;
	}

	public SPIncomingEmailService()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPIncomingEmailService" /> class based on the specified service name and server farm.</summary>
	/// <param name="name">A string that contains the name for the new service.</param>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm in which to create the incoming e-mail service.</param>
	public SPIncomingEmailService(string name, SPFarm farm)
		: base(name, farm)
	{
	}

	/// <summary>Gets the list of servers from which the incoming e-mail service accepts e-mail messages.</summary>
	/// <returns>A string array that lists the servers from which e-mail messages are accepted.</returns>
	public string[] GetIPRestrictionList()
	{
		return m_IPRestrictionList;
	}

	/// <summary>Specifies the servers from which the incoming e-mail service accepts e-mail messages.</summary>
	/// <param name="value">A string array that specifies the IP addresses of e-mail servers.</param>
	public void ChangeIPRestrictionList(string[] value)
	{
		m_IPRestrictionList = value;
	}

	/// <summary>Commits changes to the incoming e-mail service and starts or stops the timer job if necessary.</summary>
	public override void Update()
	{
		if (!DmsVersionSupportsGroups(m_DirectoryManagementServiceVersion))
		{
			m_DistributionGroupsEnabled = false;
		}
		base.Update();
		SQM.SetDpBool(SQMDP.DATAID_EMAILDMS, m_UseDirectoryManagementService);
		SQM.SetDpBool(SQMDP.DATAID_EMAILANONYMOUS, m_DLsRequireAuthenticatedSenders);
		if (m_DesiredTimerState.HasValue)
		{
			UpdateTimerState();
		}
	}

	/// <summary>Resets the timer job that is implemented in the incoming e-mail service to use settings of the default Internet Information Services (IIS) Simple Mail Transfer Protocol (SMTP) instance.</summary>
	public void ScheduleAutomaticSettingsUpdate()
	{
		string name = "Pull SMTP drop folder settings";
		SPSmtpSettingsPullJobDefinition value = base.JobDefinitions.GetValue<SPSmtpSettingsPullJobDefinition>(name);
		if (value == null)
		{
			value = new SPSmtpSettingsPullJobDefinition(name, this);
			value.Schedule = new SPOneTimeSchedule(DateTime.Now);
			value.Update();
		}
	}

	private static bool DmsVersionSupportsGroups(int version)
	{
		return version < 2;
	}

	private void UpdateTimerState()
	{
		if (m_DesiredTimerState.HasValue && m_DesiredTimerState != CurrentTimerState)
		{
			if (m_DesiredTimerState == true)
			{
				SPIncomingEmailJobDefinition sPIncomingEmailJobDefinition = new SPIncomingEmailJobDefinition("job-email-delivery", this);
				SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
				sPIncomingEmailJobDefinition.Schedule = schedule;
				sPIncomingEmailJobDefinition.Update(ensure: true);
				SPPendingDistributionGroupJobDefinition sPPendingDistributionGroupJobDefinition = new SPPendingDistributionGroupJobDefinition("job-pending-distribution-lists", this);
				sPPendingDistributionGroupJobDefinition.Schedule = SPSchedule.FromString("every 5 minutes between 0 and 59");
				sPPendingDistributionGroupJobDefinition.Update(ensure: true);
			}
			else if (m_DesiredTimerState == false)
			{
				SPIncomingEmailJobDefinition value = base.JobDefinitions.GetValue<SPIncomingEmailJobDefinition>("job-email-delivery");
				if (value != null)
				{
					value.Delete();
				}
				SPPendingDistributionGroupJobDefinition value2 = base.JobDefinitions.GetValue<SPPendingDistributionGroupJobDefinition>("job-pending-distribution-lists");
				if (value2 != null)
				{
					value2.Delete();
				}
			}
			SQM.SetDpBool(SQMDP.DATAID_EMAILINCOMINGENABLED, m_DesiredTimerState.Value);
		}
		m_DesiredTimerState = null;
	}
}
