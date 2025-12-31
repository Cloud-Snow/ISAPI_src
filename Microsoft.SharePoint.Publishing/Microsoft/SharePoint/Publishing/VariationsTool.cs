using System;
using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

internal static class VariationsTool
{
	internal static void ReportOperation(SPSite site, PublishingWeb area, bool recursive, string label)
	{
		VariationsAnalysis variationsAnalysis = new VariationsAnalysis(site, area, label);
		variationsAnalysis.Prepare(recursive, shouldFix: false);
		variationsAnalysis.WriteReport();
	}

	internal static void FixOperation(SPSite site, PublishingWeb area, bool recursive, string label)
	{
		CheckPermissions(area.Web);
		VariationsAnalysis variationsAnalysis = new VariationsAnalysis(site, area, label);
		variationsAnalysis.Prepare(recursive, shouldFix: true);
	}

	internal static void SpawnOperation(SPSite site, PublishingWeb area, bool recursive, string label)
	{
		CheckPermissions(area.Web);
		VariationsHelper.StartVariationsSpawnJob(site, area, recursive, label);
		if (string.IsNullOrEmpty(label))
		{
			Console.Error.WriteLine("Added Site Spawn Job for Web '{0}' and recurse = '{1}' at {2}.", area.Url, recursive, DateTime.Now);
			return;
		}
		Console.Error.WriteLine("Added Site Spawn Job for Web '{0}' on Label '{1}' and recurse = '{2}' at {3}.", area.Url, label, recursive, DateTime.Now);
	}

	internal static void CurrentSpawnsOperation(SPSite site)
	{
		Console.Error.WriteLine("Listing Variations Spawning Timer Jobs:");
		uint num = ReportSpawnJobs(site);
		Console.Error.WriteLine();
		Console.Error.WriteLine("..........Number of Running Variations Spawn jobs = {0}.", Convert.ToString(num, CultureInfo.InvariantCulture));
	}

	private static void CheckPermissions(SPWeb web)
	{
		web.CheckPermissions(SPBasePermissions.EmptyMask);
	}

	private static uint ReportSpawnJobs(SPSite site)
	{
		uint num = 0u;
		string value = SpawnSitesJobDefinition.SpawnSitesWorkItemGuid.ToString();
		string value2 = PropogateVariationPageJobDefinition.PropogateVariationPageWorkItemGuid.ToString();
		string defaultTimerJobName = SpawnSitesJobDefinition.DefaultTimerJobName;
		string defaultTimerJobName2 = PropogateVariationPageJobDefinition.DefaultTimerJobName;
		SPWebApplication webApplication = site.WebApplication;
		if (null != webApplication)
		{
			string text = null;
			do
			{
				SPRunningJobCollection runningJobs = webApplication.RunningJobs;
				foreach (SPRunningJob item in runningJobs)
				{
					if (item.JobDefinition.Name.Equals(value) || item.JobDefinition.Name.Equals(defaultTimerJobName) || item.JobDefinition.Name.Equals(value2) || item.JobDefinition.Name.Equals(defaultTimerJobName2))
					{
						SPRunningJobStatus status = item.Status;
						string name = Enum.GetName(typeof(SPRunningJobStatus), status);
						Console.Error.WriteLine("Varition Job Title = '{0}', Status = '{1}', and Time Started = '{2}'.", item.JobDefinitionTitle, name, item.StartTime.ToString());
						if (status == SPRunningJobStatus.Initialized)
						{
							num = checked(num + 1);
						}
					}
				}
				Console.Error.Write("\nAgain?(yes = enter, q = quit)");
				text = Console.ReadLine();
			}
			while (string.IsNullOrEmpty(text));
		}
		return num;
	}
}
