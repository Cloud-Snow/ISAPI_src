using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class SPContentDeploymentJobPipeBind : SPCmdletPipeBind<ContentDeploymentJob>
{
	private ContentDeploymentJob job;

	private Guid jobId;

	private string jobName;

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.Cmdlet.SPContentDeploymentJobPipeBind" /> object.</summary>
	/// <param name="instance"></param>
	public SPContentDeploymentJobPipeBind(ContentDeploymentJob instance)
		: base(instance)
	{
		job = instance;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.Cmdlet.SPContentDeploymentJobPipeBind" /> object.</summary>
	/// <param name="name"></param>
	public SPContentDeploymentJobPipeBind(string name)
	{
		jobName = name;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.Cmdlet.SPContentDeploymentJobPipeBind" /> object.</summary>
	/// <param name="id"></param>
	public SPContentDeploymentJobPipeBind(Guid id)
	{
		jobId = id;
	}

	protected override void Discover(ContentDeploymentJob instance)
	{
		if (instance != null)
		{
			jobId = instance.Id;
			jobName = instance.Name;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />
	/// .</returns>
	public override ContentDeploymentJob Read()
	{
		string text = string.Empty;
		if (job == null)
		{
			if (!jobId.Equals(Guid.Empty))
			{
				text = jobId.ToString();
				job = ContentDeploymentJob.GetInstance(jobId);
			}
			else if (!string.IsNullOrEmpty(jobName))
			{
				text = jobName;
				job = ContentDeploymentJob.GetInstance(jobName);
			}
		}
		if (job == null)
		{
			throw new SPCmdletPipeBindException(string.Format(CultureInfo.CurrentCulture, Resources.GetString("CmdletParameterJobErrorMessage"), new object[1] { text }));
		}
		return job;
	}
}
