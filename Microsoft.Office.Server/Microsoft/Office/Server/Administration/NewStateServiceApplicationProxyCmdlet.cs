using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("New", "SPStateServiceApplicationProxy")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class NewStateServiceApplicationProxyCmdlet : SPNewCmdletBase<StateServiceApplicationProxy>
{
	private string _name;

	private SPStateServiceApplicationPipeBind _app;

	private SwitchParameter _defaultProxy;

	[Parameter(Mandatory = false)]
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

	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, Position = 0)]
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
	public SwitchParameter DefaultProxyGroup
	{
		get
		{
			return _defaultProxy;
		}
		set
		{
			_defaultProxy = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override StateServiceApplicationProxy CreateDataObject()
	{
		StateService service = StateService.GetService(SPFarm.Local);
		StateServiceApplication stateServiceApplication = ServiceApplication.Read();
		string errorMessage = null;
		if (stateServiceApplication == null)
		{
			ThrowTerminatingError(new ArgumentException(StringResourceManager.GetString("ObjectNotFound"), "ServiceApplication"), ErrorCategory.InvalidArgument, this);
		}
		if (Name == null)
		{
			Name = stateServiceApplication.Name;
		}
		if (!StateServiceProxy.GetServiceProxy(SPFarm.Local).ValidateNewServiceApplicationProxyName(Name, ref errorMessage))
		{
			ThrowTerminatingError(new ArgumentException(errorMessage, "Name"), ErrorCategory.InvalidArgument, this);
		}
		StateServiceApplicationProxy stateServiceApplicationProxy = (StateServiceApplicationProxy)((IServiceAdministration)service).CreateProxy(Name, (SPServiceApplication)stateServiceApplication, (SPServiceProvisioningContext)null);
		stateServiceApplicationProxy.Provision();
		if (_defaultProxy.IsPresent)
		{
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			sPServiceApplicationProxyGroup.Add(stateServiceApplicationProxy);
			sPServiceApplicationProxyGroup.Update();
		}
		return stateServiceApplicationProxy;
	}
}
