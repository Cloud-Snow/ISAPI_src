using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.RecordsManagement.Preservation;

[Guid("7D541BA7-E832-4e41-BFB3-1090D85F5B96")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class PreservationJobDefinition : SPJobDefinition
{
	internal const string JobName = "PreservationProcessingJob";

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationTimerJobTitle);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationTimerJobDescription);

	public override bool EnableBackup => true;

	public PreservationJobDefinition()
	{
	}

	public PreservationJobDefinition(SPService service, SPServer server, SPJobLockType lockType)
		: base("PreservationProcessingJob", service, server, lockType)
	{
	}

	public override void Update()
	{
		if (base.LockType != SPJobLockType.Job)
		{
			throw new InvalidOperationException();
		}
		base.Update();
	}

	public override void Execute(Guid targetInstanceId)
	{
		PreservationTask.Run();
	}
}
