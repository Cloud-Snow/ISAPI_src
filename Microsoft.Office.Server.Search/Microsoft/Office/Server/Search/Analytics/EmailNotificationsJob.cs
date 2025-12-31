using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Ceres.Diagnostics;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("441D7D24-05E7-4BE6-AE02-8E59D6974562")]
public sealed class EmailNotificationsJob : AnalyticsJobBase
{
	private const string SmtpAddress = "SmtpServerAddress";

	private const string SenderEmail = "OutboundMailSenderAddress";

	private const string RecipientsConfig = "NotificationRecipientConfig";

	public const string AnalysisName = "EmailNotifications";

	private readonly TimeSpan interval = TimeSpan.FromMinutes(180.0);

	private readonly TimeSpan starttime = TimeSpan.FromHours(3.0);

	internal override string AnalysisTypeName => "Microsoft.Ceres.SearchAnalytics.Analytics.EmailNotifications.EmailNotifications, Microsoft.Ceres.SearchAnalytics.Analytics, Version={0}, Culture=neutral, PublicKeyToken={1}";

	public EmailNotificationsJob()
	{
		SetAnalysisSchedule();
	}

	public EmailNotificationsJob(Guid ssaId, SPPersistedObject parent)
		: base(ssaId, "EmailNotifications", parent)
	{
		SetAnalysisSchedule();
	}

	private void SetAnalysisSchedule()
	{
		SetSchedule(interval, starttime, persist: false);
	}

	internal override bool CanStart()
	{
		List<Tuple<string, bool>> list = new List<Tuple<string, bool>>();
		list.Add(new Tuple<string, bool>("SignalStoreInput", item2: true));
		list.Add(new Tuple<string, bool>("LinksStoreInput", item2: true));
		List<Tuple<string, bool>> deps = list;
		return HasAnyOfDependenciesRunSinceLastSchedule(deps);
	}

	internal override void PreStartTasks()
	{
		Microsoft.Office.Server.Search.Analytics.AnalyticsJobUtils.GetSearchServiceApplication(base.Farm, base.SsaId, base.UlsLogSourceName, DisplayName);
		string address = SPAdministrationWebApplication.Local.OutboundMailServiceInstance.Server.Address;
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		string value = ((local != null) ? local.OutboundMailSenderAddress : "NONE");
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("EmailNotifications");
		analysisConfiguration["SmtpServerAddress"] = address;
		analysisConfiguration["OutboundMailSenderAddress"] = value;
		if (!analysisConfiguration.ContainsKey("NotificationRecipientConfig"))
		{
			analysisConfiguration.Add("NotificationRecipientConfig", "NONE");
		}
		if (analysisConfiguration.ContainsKey("ProcessingDate"))
		{
			if (analysisConfiguration["ProcessingDate"] == string.Empty)
			{
				analysisConfiguration["ProcessingDate"] = DateTime.UtcNow.ToString(CultureInfo.InvariantCulture);
			}
		}
		else
		{
			analysisConfiguration.Add("ProcessingDate", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
		}
		base.AnalysisEngineAgent.SetAnalysisConfiguration("EmailNotifications", analysisConfiguration);
		string value2 = "No SMTP available.";
		string value3 = "No outbound mail sender address available.";
		analysisConfiguration.TryGetValue("SmtpServerAddress", out value2);
		analysisConfiguration.TryGetValue("OutboundMailSenderAddress", out value3);
		ULS.SendTraceTag(7123914u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] SMTP Server Address : " + value2);
		ULS.SendTraceTag(7123915u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] Outbound mail sender address : " + value3);
		ULS.SendTraceTag(7123916u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] Processing date for current run {0} ", analysisConfiguration["ProcessingDate"]);
		ULS.SendTraceTag(7123917u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] Recipients config is [{0}] ", analysisConfiguration["NotificationRecipientConfig"]);
		LogRecipientsConfigState();
	}

	internal void LogRecipientsConfigState()
	{
		Dictionary<string, string> analysisConfiguration = base.AnalysisEngineAgent.GetAnalysisConfiguration("EmailNotifications");
		if (analysisConfiguration.ContainsKey("NotificationRecipientConfig"))
		{
			string empty = string.Empty;
			empty = analysisConfiguration["NotificationRecipientConfig"];
			if (empty == "NONE" || empty == string.Empty)
			{
				ULS.SendTraceTag(7123918u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] Due to configuration setting, no emails will be emitted from the EmailNotifications analysis (NONE config set).");
			}
			else if (empty == "ALL")
			{
				ULS.SendTraceTag(7123919u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] Analysis will send to any recipient (ALL config set).");
			}
			else
			{
				ULS.SendTraceTag(7123920u, ULSCat.msoulscat_SEARCH_SearchAnalytics, ULSTraceLevel.Medium, "EmailNotifications [TJ] The current recipients list is [" + empty + "].");
			}
		}
	}
}
