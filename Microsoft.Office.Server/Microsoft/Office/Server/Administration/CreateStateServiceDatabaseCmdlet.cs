using System;
using System.Management.Automation;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal abstract class CreateStateServiceDatabaseCmdlet : SPNewCmdletBase<StateDatabase>
{
	private string _name;

	private string _server;

	private PSCredential _creds;

	private SPStateServiceApplicationPipeBind _app;

	private int? _weight;

	[Parameter(Mandatory = true, Position = 0)]
	public string Name
	{
		get
		{
			return _name;
		}
		set
		{
			_name = value;
		}
	}

	[Parameter(Mandatory = false)]
	public string DatabaseServer
	{
		get
		{
			return _server;
		}
		set
		{
			_server = value;
		}
	}

	[Parameter(Mandatory = false)]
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

	[Parameter(Mandatory = false, ValueFromPipeline = true)]
	public SPStateServiceApplicationPipeBind ServiceApplication
	{
		get
		{
			return _app;
		}
		set
		{
			_app = value;
		}
	}

	[Parameter(Mandatory = false)]
	[ValidateRange(0, 10)]
	public int? Weight
	{
		get
		{
			return _weight;
		}
		set
		{
			_weight = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override void InternalValidate()
	{
		if (!Weight.HasValue)
		{
			Weight = 1;
		}
		if (DatabaseServer == null)
		{
			DatabaseServer = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
		}
		base.InternalValidate();
	}

	protected override StateDatabase CreateDataObject()
	{
		StateServiceApplication stateServiceApplication = null;
		if (_app != null)
		{
			stateServiceApplication = _app.Read();
			if (stateServiceApplication == null)
			{
				ThrowTerminatingError(new ArgumentException(StringResourceManager.GetString("ObjectNotFound"), "ServiceApplication"), ErrorCategory.InvalidArgument, this);
			}
		}
		GetCredentials(_creds, out var userName, out var password);
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(Name, DatabaseServer, userName, password, null, SPDatabaseParameterOptions.None);
		if (this is NewStateServiceDatabaseCmdlet)
		{
			sPDatabaseParameters.Validate(SPDatabaseValidation.CreateNew);
		}
		else if (this is MountStateServiceDatabaseCmdlet)
		{
			sPDatabaseParameters.Validate(SPDatabaseValidation.AttachExisting);
		}
		EnsureDatabaseServiceInstance();
		return new StateDatabase(stateServiceApplication, sPDatabaseParameters, Weight.Value);
	}

	private void EnsureDatabaseServiceInstance()
	{
		SPFarm local = SPFarm.Local;
		SplitServerAndInstance(DatabaseServer, out var server, out var instance);
		SPServer sPServer = new SPServer(server, local);
		local.Servers.Ensure(sPServer);
		SPDatabaseServiceInstance newObj = new SPDatabaseServiceInstance(instance, sPServer, local.Services.GetValue<SPDatabaseService>());
		sPServer.ServiceInstances.Ensure(newObj);
	}

	private static void SplitServerAndInstance(string serverAndInstance, out string server, out string instance)
	{
		string[] array = serverAndInstance.Split('\\');
		server = array[0];
		if (array.Length > 1)
		{
			instance = array[1];
			if (instance.Length == 0)
			{
				instance = string.Empty;
			}
		}
		else
		{
			instance = string.Empty;
		}
	}

	internal static void GetCredentials(PSCredential creds, out string userName, out string password)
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
}
