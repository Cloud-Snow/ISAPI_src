using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Remove", "SPContentDeploymentJob", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletRemoveContentDeploymentJob : SPRemoveCmdletBase<ContentDeploymentJob>
{
	private ContentDeploymentJob job;

	protected override string ConfirmationMessage => job.Name;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPContentDeploymentJobPipeBind Identity
	{
		get
		{
			return GetProp<SPContentDeploymentJobPipeBind>("Identity");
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
		job = Identity.Read();
	}

	protected override void DeleteDataObject()
	{
		try
		{
			job.Delete();
		}
		catch (SPException exception)
		{
			WriteError(exception, ErrorCategory.InvalidOperation, job);
			SkipProcessCurrentRecord();
		}
	}
}
