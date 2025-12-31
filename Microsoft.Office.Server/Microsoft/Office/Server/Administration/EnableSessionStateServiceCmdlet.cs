using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Enable", "SPSessionStateService", SupportsShouldProcess = true, DefaultParameterSetName = "AdvancedProvision")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class EnableSessionStateServiceCmdlet : ChangeSessionStateServiceCmdlet
{
	private SwitchParameter _defaultProvision;

	[Parameter(Mandatory = true, ParameterSetName = "DefaultProvision")]
	public SwitchParameter DefaultProvision
	{
		get
		{
			return _defaultProvision;
		}
		set
		{
			_defaultProvision = value;
		}
	}

	[Parameter(Mandatory = false, ParameterSetName = "AdvancedProvision")]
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

	[Parameter(Mandatory = true, ParameterSetName = "AdvancedProvision")]
	public string DatabaseName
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

	protected override void UpdateDataObject()
	{
		base.DataObject = SessionStateService.GetService(SPFarm.Local);
		base.DataObject.SetDatabaseParameters(CreateDatabaseParameters());
		base.DataObject.SessionStateEnabled = true;
		if (base.SessionTimeout.HasValue)
		{
			base.DataObject.Timeout = new TimeSpan(0, base.SessionTimeout.Value, 0);
		}
		base.DataObject.Update();
	}

	protected override void InternalValidate()
	{
		if (_server == null)
		{
			_server = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
		}
		if (_name == null)
		{
			_name = "SessionStateService";
			_options = SPDatabaseParameterOptions.GenerateUniqueName;
		}
		base.InternalValidate();
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}
}
