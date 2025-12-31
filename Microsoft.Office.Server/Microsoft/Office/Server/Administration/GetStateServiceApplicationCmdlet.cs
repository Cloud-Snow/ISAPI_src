using System.Collections.Generic;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Get", "SPStateServiceApplication", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class GetStateServiceApplicationCmdlet : SPGetCmdletBase<StateServiceApplication>
{
	private class StateServiceApplicationCollection : SPPersistedChildCollection<StateServiceApplication>
	{
		internal StateServiceApplicationCollection(StateService baseService)
			: base((SPPersistedObject)baseService)
		{
		}
	}

	private SPStateServiceApplicationPipeBind _identity;

	[Alias(new string[] { "Name" })]
	[Parameter(Mandatory = false, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, Position = 0)]
	public SPStateServiceApplicationPipeBind Identity
	{
		get
		{
			return _identity;
		}
		set
		{
			_identity = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override IEnumerable<StateServiceApplication> RetrieveDataObjects()
	{
		if (Identity != null)
		{
			base.DataObject = Identity.Read();
			if (base.DataObject != null)
			{
				return new StateServiceApplication[1] { base.DataObject };
			}
			return null;
		}
		return new StateServiceApplicationCollection(StateService.GetService(SPFarm.Local));
	}
}
