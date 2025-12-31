using System.Runtime.InteropServices;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Administration;

[Guid("E6B9F338-72A1-490d-81B5-5EDB092FF864")]
internal class ILMProfileSynchronizationJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_ProfileSynchronizationJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_ProfileSynchronizationJobDescription");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 1;
			return sPMinuteSchedule;
		}
	}

	public ILMProfileSynchronizationJob()
	{
		base.IsDisabled = true;
	}

	internal ILMProfileSynchronizationJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "ProfileSynchronizationJob")
	{
		base.IsDisabled = true;
	}

	public override void Execute()
	{
	}
}
