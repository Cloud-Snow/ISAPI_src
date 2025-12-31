using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Cmdlet("Set", "SPSessionStateService", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
internal sealed class SetSessionStateServiceCmdlet : ChangeSessionStateServiceCmdlet
{
	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override void UpdateDataObject()
	{
		base.DataObject = SessionStateService.GetService(SPFarm.Local);
		if (!base.DataObject.SessionStateEnabled)
		{
			ThrowTerminatingError(new InvalidOperationException(StringResourceManager.GetString("SessionStateServiceNotEnabled")), ErrorCategory.InvalidOperation, this);
		}
		bool flag = false;
		if (_server == null)
		{
			_server = base.DataObject.ServerName;
		}
		if (_name == null)
		{
			_name = base.DataObject.CatalogName;
		}
		if (base.SessionTimeout.HasValue)
		{
			base.DataObject.Timeout = new TimeSpan(0, base.SessionTimeout.Value, 0);
			flag = true;
		}
		if (base.DatabaseCredentials != null)
		{
			base.DataObject.SetDatabaseParameters(CreateDatabaseParameters());
			flag = true;
		}
		if (flag)
		{
			base.DataObject.Update();
		}
	}
}
