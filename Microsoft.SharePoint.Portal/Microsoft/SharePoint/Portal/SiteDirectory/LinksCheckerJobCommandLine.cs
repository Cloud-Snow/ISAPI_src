using System;
using System.Collections.Specialized;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.StsAdmin;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

internal sealed class LinksCheckerJobCommandLine : ISPStsadmCommand
{
	private static void GetSchedule(out string output)
	{
		output = null;
		SPTimerService timerService = SPFarm.Local.TimerService;
		if (null != timerService)
		{
			LinksCheckerJob value = timerService.JobDefinitions.GetValue<LinksCheckerJob>("SPS-SiteDirectoryLinksChecker");
			if (null == value)
			{
				throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_ScanJobNotFound));
			}
			if (value.Schedule == null)
			{
				throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_ScanJobNotScheduled));
			}
			output = value.Schedule.ToString();
			return;
		}
		throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksChecker_TimerServiceNotFound));
	}

	private static void SetSchedule(StringDictionary keyValues)
	{
		if (!keyValues.ContainsKey("schedule"))
		{
			throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_ScheduleArgNotFound));
		}
		string text = keyValues["schedule"];
		if (text == null || string.IsNullOrEmpty(text.Trim()))
		{
			throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_ScheduleArgNotFound));
		}
		SPTimerService timerService = SPFarm.Local.TimerService;
		if (null != timerService)
		{
			LinksCheckerJob linksCheckerJob = timerService.JobDefinitions.GetValue<LinksCheckerJob>("SPS-SiteDirectoryLinksChecker");
			if (null == linksCheckerJob)
			{
				linksCheckerJob = new LinksCheckerJob(timerService);
				linksCheckerJob.SetDefaults();
			}
			ULS.SendTraceTag(925986158u, ULSCat.msoulscat_linkscheckerjobcommandline_cs, ULSTraceLevel.Verbose, "Setting the schedule for the links checker job {0}", text);
			SPSchedule schedule = SPSchedule.FromString(text);
			linksCheckerJob.Schedule = schedule;
			linksCheckerJob.Update();
			ULS.SendTraceTag(925986159u, ULSCat.msoulscat_linkscheckerjobcommandline_cs, ULSTraceLevel.Verbose, "Updated links checker job with new schedule");
			return;
		}
		throw new LinksCheckerException(StringResourceManager.GetString(LocStringId.LinksChecker_TimerServiceNotFound));
	}

	public int Run(string command, StringDictionary keyValues, out string output)
	{
		output = StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_SuccessMessage);
		try
		{
			switch (command)
			{
			case "getsitedirectoryscanschedule":
				GetSchedule(out output);
				break;
			case "setsitedirectoryscanschedule":
				SetSchedule(keyValues);
				break;
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(925986160u, ULSCat.msoulscat_linkscheckerjobcommandline_cs, ex, "An exception occurred in LinksCheckerJobCommandLine");
			output = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.LinksCheckerCmdLine_Error), new object[1] { ex.Message });
			return -1;
		}
		return 0;
	}

	public string GetHelpMessage(string command)
	{
		return command switch
		{
			"setsitedirectoryscanschedule" => "-schedule <recurrence string>\r\n\r\nSchedule parameter examples:\r\n\t\t\"every 5 minutes between 0 and 59\"\r\n\t\t\"hourly between 0 and 59\"\r\n\t\t\"daily at 15:00:00\"\r\n\t\t\"weekly between Fri 22:00:00 and Sun 06:00:00\"\r\n\t\t\"monthly at 15 15:00:00\"\r\n\t\t\"yearly at Jan 1 15:00:00\"\r\n", 
			"getsitedirectoryscanschedule" => string.Empty, 
			_ => string.Empty, 
		};
	}
}
