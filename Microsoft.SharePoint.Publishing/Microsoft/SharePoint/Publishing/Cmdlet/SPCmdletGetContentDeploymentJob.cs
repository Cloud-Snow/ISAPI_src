using System.Collections.Generic;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Get", "SPContentDeploymentJob")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletGetContentDeploymentJob : SPGetCmdletBase<ContentDeploymentJob>
{
	[Parameter(Mandatory = false, ValueFromPipeline = true, Position = 0)]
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

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public SPContentDeploymentPathPipeBind Path
	{
		get
		{
			return GetProp<SPContentDeploymentPathPipeBind>("Path");
		}
		set
		{
			SetProp("Path", value);
		}
	}

	protected override IEnumerable<ContentDeploymentJob> RetrieveDataObjects()
	{
		IEnumerable<ContentDeploymentJob> result = null;
		if (Identity != null)
		{
			List<ContentDeploymentJob> list = new List<ContentDeploymentJob>();
			ContentDeploymentJob item = Identity.Read();
			list.Add(item);
			result = list;
		}
		else if (Path == null)
		{
			result = ContentDeploymentJob.GetAllJobs();
		}
		else
		{
			ContentDeploymentPath contentDeploymentPath = Path.Read();
			if (contentDeploymentPath != null)
			{
				result = contentDeploymentPath.Jobs;
			}
		}
		return result;
	}
}
