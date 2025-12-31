using System;
using System.Management.Automation;
using System.Security;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

[Cmdlet("Remove", "SPProfileSyncConnection", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.Medium)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveProfileSyncConnection : SPCmdlet
{
	private SPServiceApplicationPipeBind m_ServiceApplication;

	private string m_connectionForestName;

	private string m_connectionDomain;

	private string m_connectionUserName;

	private SecureString m_connectionPassword;

	private string m_connectionServerName;

	private string m_connectionNamingContext;

	private string m_connectionSynchronizationOU;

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

	[Parameter(Mandatory = true)]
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

	protected override void InternalValidate()
	{
		ULS.SendTraceTag(299788u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletRemoveProfileSyncConnection :: calling InternalValidate");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = ProfileServiceApplication.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		if (null == userProfileApplication)
		{
			WriteError(new InvalidOperationException(StringResourceManager.GetString("UserProfilePowerShell_InvalidUserProfileApplication")), ErrorCategory.InvalidArgument, this);
			ULS.SendTraceTag(299789u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SPCmdletRemoveProfileSyncConnection :: error userProfileApp");
			SkipProcessCurrentRecord();
		}
		ULS.SendTraceTag(299790u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletRemoveProfileSyncConnection :: done InternalValidate");
	}

	protected override void InternalProcessRecord()
	{
		ULS.SendTraceTag(299791u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletRemoveProfileSyncConnection :: call InternalProcessRecord");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = ProfileServiceApplication.Read() as Microsoft.Office.Server.Administration.UserProfileApplication;
		if (!ShouldProcess(userProfileApplication.Name))
		{
			return;
		}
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
		if (!string.IsNullOrEmpty(ConnectionSynchronizationOU))
		{
			ULS.SendTraceTag(299792u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletRemoveProfileSyncConnection :: ConnectionSynchronizationOU is NOT empty. Calling RemoveOUFromSyncConnection");
			if (!userProfileApplication.RemoveOUFromSyncConnection(connectionName, ConnectionDomain, ConnectionUserName, ConnectionPassword, ConnectionNamingContext, ConnectionSynchronizationOU))
			{
				throw new ArgumentException("RemoveOUFromSyncConnection call failed.", string.Empty);
			}
		}
		ULS.SendTraceTag(299793u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPCmdletRemoveProfileSyncConnection :: done InternalProcessRecord");
	}
}
