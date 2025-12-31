using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Remove", "SPContentDeploymentPath", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveContentDeploymentPath : SPRemoveCmdletBase<ContentDeploymentPath>
{
	private ContentDeploymentPath path;

	protected override string ConfirmationMessage => path.Name;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPContentDeploymentPathPipeBind Identity
	{
		get
		{
			return GetProp<SPContentDeploymentPathPipeBind>("Identity");
		}
		set
		{
			SetProp("Identity", value);
		}
	}

	protected override void InternalValidate()
	{
		base.InternalValidate();
		CommonUtilities.ConfirmNotNull(Identity, "Identity");
		path = Identity.Read();
	}

	protected override void DeleteDataObject()
	{
		try
		{
			path.Delete();
		}
		catch (SPException exception)
		{
			WriteError(exception, ErrorCategory.InvalidOperation, path);
			SkipProcessCurrentRecord();
		}
	}
}
