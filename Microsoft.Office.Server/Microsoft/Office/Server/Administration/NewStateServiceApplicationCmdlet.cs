using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("New", "SPStateServiceApplication")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class NewStateServiceApplicationCmdlet : SPNewCmdletBase<StateServiceApplication>
{
	private string _name;

	private SPStateDatabasePipeBind _database;

	[Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, Position = 0)]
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

	[Parameter(Mandatory = false, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public SPStateDatabasePipeBind Database
	{
		get
		{
			return _database;
		}
		set
		{
			_database = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override StateServiceApplication CreateDataObject()
	{
		string errorMessage = null;
		StateDatabase stateDatabase = null;
		if (!StateService.GetService(SPFarm.Local).ValidateNewServiceApplicationName(Name, ref errorMessage))
		{
			ThrowTerminatingError(new ArgumentException(errorMessage, "Name"), ErrorCategory.InvalidArgument, this);
		}
		if (Database != null)
		{
			stateDatabase = Database.Read();
			if (stateDatabase == null)
			{
				ThrowTerminatingError(new ArgumentException(StringResourceManager.GetString("ObjectNotFound"), "Database"), ErrorCategory.InvalidArgument, this);
			}
		}
		StateServiceApplication stateServiceApplication = (StateServiceApplication)((IServiceAdministration)StateService.GetService(SPFarm.Local)).CreateApplication(Name, typeof(StateServiceApplication), (SPServiceProvisioningContext)null);
		if (stateDatabase != null)
		{
			stateServiceApplication.Databases.Add(stateDatabase);
		}
		return stateServiceApplication;
	}
}
