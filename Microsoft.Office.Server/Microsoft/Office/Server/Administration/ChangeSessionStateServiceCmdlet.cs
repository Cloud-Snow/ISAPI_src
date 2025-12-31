using System;
using System.Management.Automation;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal abstract class ChangeSessionStateServiceCmdlet : SPSetCmdletBase<SessionStateService>
{
	protected string _name;

	protected string _server;

	protected PSCredential _creds;

	protected int? _timeout;

	protected SPDatabaseParameterOptions _options;

	[Parameter(Mandatory = false)]
	public int? SessionTimeout
	{
		get
		{
			return _timeout;
		}
		set
		{
			_timeout = value;
		}
	}

	[Parameter(Mandatory = false, ParameterSetName = "AdvancedProvision")]
	public PSCredential DatabaseCredentials
	{
		get
		{
			return _creds;
		}
		set
		{
			_creds = value;
		}
	}

	private static void GetCredentials(PSCredential creds, out string userName, out string password)
	{
		userName = (password = null);
		if (creds == null || creds == PSCredential.Empty)
		{
			return;
		}
		userName = (creds.UserName.Contains("@") ? creds.UserName : creds.GetNetworkCredential().UserName);
		IntPtr intPtr = IntPtr.Zero;
		try
		{
			if (!string.IsNullOrEmpty(userName))
			{
				intPtr = Marshal.SecureStringToBSTR(creds.Password);
				password = Marshal.PtrToStringBSTR(intPtr);
			}
		}
		finally
		{
			if (IntPtr.Zero != intPtr)
			{
				Marshal.ZeroFreeBSTR(intPtr);
			}
		}
	}

	protected SPDatabaseParameters CreateDatabaseParameters()
	{
		GetCredentials(_creds, out var userName, out var password);
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(_name, _server, userName, password, null, _options);
		sPDatabaseParameters.Validate(SPDatabaseValidation.CreateNew);
		return sPDatabaseParameters;
	}
}
