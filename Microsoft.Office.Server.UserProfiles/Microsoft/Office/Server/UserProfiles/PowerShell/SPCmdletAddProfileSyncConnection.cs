using System;
using System.Management.Automation;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Add", "SPProfileSyncConnection", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletAddProfileSyncConnection : SPCmdlet
{
	private SPServiceApplicationPipeBind m_ServiceApplication;

	private string m_connectionForestName;

	private string m_connectionDomain;

	private string m_connectionUserName;

	private SecureString m_connectionPassword;

	private string m_connectionServerName;

	private int m_connectionPort = 389;

	private bool m_connectionUseSSL;

	private bool m_connectionUseDisabledFilter;

	private string m_connectionNamingContext;

	private string m_connectionSynchronizationOU;

	private string m_connectionClaimProviderTypeValue = ClaimsProviderConstants.Windows;

	private string m_connectionClaimProviderIdValue = ClaimsProviderConstants.Windows;

	private string m_connectionClaimIDMapAttribute;

	private bool m_connectionFilterOutUnlicensed;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	[ValidateNotNull]
	public SPServiceApplicationPipeBind ProfileServiceApplication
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

	[Parameter(Mandatory = true)]
	public string ConnectionForestName
	{
		get
		{
			return m_connectionForestName;
		}
		set
		{
			m_connectionForestName = value;
		}
	}

	[Parameter(Mandatory = true)]
	public string ConnectionDomain
	{
		get
		{
			return m_connectionDomain;
		}
		set
		{
			m_connectionDomain = value;
		}
	}

	[Parameter(Mandatory = true)]
	public string ConnectionUserName
	{
		get
		{
			return m_connectionUserName;
		}
		set
		{
			m_connectionUserName = value;
		}
	}

	[Parameter(Mandatory = true)]
	public SecureString ConnectionPassword
	{
		get
		{
			return m_connectionPassword;
		}
		set
		{
			m_connectionPassword = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionServerName
	{
		get
		{
			return m_connectionServerName;
		}
		set
		{
			m_connectionServerName = value;
		}
	}

	[Parameter(Mandatory = false)]
	public int ConnectionPort
	{
		get
		{
			return m_connectionPort;
		}
		set
		{
			m_connectionPort = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool ConnectionUseSSL
	{
		get
		{
			return m_connectionUseSSL;
		}
		set
		{
			m_connectionUseSSL = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool ConnectionUseDisabledFilter
	{
		get
		{
			return m_connectionUseDisabledFilter;
		}
		set
		{
			m_connectionUseDisabledFilter = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionNamingContext
	{
		get
		{
			return m_connectionNamingContext;
		}
		set
		{
			m_connectionNamingContext = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionSynchronizationOU
	{
		get
		{
			return m_connectionSynchronizationOU;
		}
		set
		{
			m_connectionSynchronizationOU = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionClaimProviderTypeValue
	{
		get
		{
			return m_connectionClaimProviderTypeValue;
		}
		set
		{
			m_connectionClaimProviderTypeValue = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionClaimProviderIdValue
	{
		get
		{
			return m_connectionClaimProviderIdValue;
		}
		set
		{
			m_connectionClaimProviderIdValue = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string ConnectionClaimIDMapAttribute
	{
		get
		{
			return m_connectionClaimIDMapAttribute;
		}
		set
		{
			m_connectionClaimIDMapAttribute = value;
		}
	}

	[Parameter(Mandatory = false)]
	public bool ConnectionFilterOutUnlicensed
	{
		get
		{
			return m_connectionFilterOutUnlicensed;
		}
		set
		{
			m_connectionFilterOutUnlicensed = value;
		}
	}

	protected override void InternalValidate()
	{
		ULS.SendTraceTag(299781u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletAddProfileSyncConnection :: calling InternalValidate");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = ProfileServiceApplication.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		if (null == userProfileApplication)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplication")), ErrorCategory.InvalidArgument, this);
			ULS.SendTraceTag(299782u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SPCmdletAddProfileSyncConnection :: error userProfileApp");
			SkipProcessCurrentRecord();
		}
		ULS.SendTraceTag(299783u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletAddProfileSyncConnection :: done InternalValidate");
	}

	protected override void InternalProcessRecord()
	{
		ULS.SendTraceTag(299784u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletAddProfileSyncConnection :: call InternalProcessRecord");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = ProfileServiceApplication.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		if (ShouldProcess(userProfileApplication.Name))
		{
			if (string.IsNullOrEmpty(ConnectionServerName))
			{
				ConnectionServerName = ConnectionForestName;
			}
			if (string.IsNullOrEmpty(ConnectionNamingContext) && !string.IsNullOrEmpty(ConnectionSynchronizationOU))
			{
				int startIndex = ConnectionSynchronizationOU.IndexOf("DC=", StringComparison.OrdinalIgnoreCase);
				ConnectionNamingContext = ConnectionSynchronizationOU.Substring(startIndex);
			}
			string connectionName = ConnectionServerName.Replace('.', '-');
			ULS.SendTraceTag(299785u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletAddProfileSyncConnection :: ConnectionSynchronizationOU is NOT empty. Calling UpdateCreateSyncConnection");
			if (!userProfileApplication.UpdateCreateSyncConnection(connectionName, ConnectionForestName, ConnectionDomain, ConnectionUserName, ConnectionPassword, ConnectionServerName, ConnectionPort, ConnectionUseSSL, ConnectionUseDisabledFilter, ConnectionNamingContext, ConnectionSynchronizationOU, ConnectionClaimProviderTypeValue, ConnectionClaimProviderIdValue, ConnectionClaimIDMapAttribute, ConnectionFilterOutUnlicensed))
			{
				throw new ArgumentException("UpdateCreateSyncConnection call failed.", string.Empty);
			}
			ULS.SendTraceTag(299787u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletAddProfileSyncConnection :: done InternalProcessRecord");
		}
	}
}
