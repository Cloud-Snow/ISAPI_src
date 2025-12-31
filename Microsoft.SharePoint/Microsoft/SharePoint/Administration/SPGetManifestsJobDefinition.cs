using System;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("5CE9BA91-17DD-4E38-AEB3-7E575C8C2CA0")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal sealed class SPGetManifestsJobDefinition : SPJobDefinition
{
	internal const string DefaultName = "job-get-manifests";

	public override string DisplayName => "Manifests List Timer Job";

	public SPGetManifestsJobDefinition()
	{
	}

	public SPGetManifestsJobDefinition(string name)
		: base(name, SPFarm.Local.TimerService, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString("every 1 minutes");
	}

	public override void Execute(Guid targetInstanceId)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.ManifestServer))
		{
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetManifestsJob", TaggingUtilities.ReserveTag(7439178u), TaggingUtilities.ReserveTag(7439179u), TaggingUtilities.ReserveTag(7439180u)))
			{
				SPManifests.Retrieve();
				sPReliabilityMonitor.Success();
			}
		}
	}
}
