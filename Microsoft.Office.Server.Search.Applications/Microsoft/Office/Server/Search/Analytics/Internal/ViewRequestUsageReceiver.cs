using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Analytics.Internal;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ViewRequestUsageReceiver : SPUsageReceiver
{
	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void UsageImported(SPUsageReceiverProperties usageProperties)
	{
		if (usageProperties == null)
		{
			throw new ArgumentNullException("usageProperties");
		}
		ULS.SendTraceTag(930462u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "Analytics: Importing of SPRequestUsageEntries has started.");
		UsageReceiverLogger usageReceiverLogger = new UsageReceiverLogger("ViewRequestUsageReceiver");
		try
		{
			using (new SPMonitoredScope("AnalyticsSPRequestUsageReceiver.UsageImported"))
			{
				AnalyticsUsageDataImporter analyticsUsageDataImporter = new AnalyticsUsageDataImporter();
				analyticsUsageDataImporter.ImportRequestUsageEntries(usageProperties.UsageEntries, AnalyticsUsageType.SPRequestUsageEntry, usageReceiverLogger);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(930463u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Analytics: Error importing SPRequestUsageEntries.  " + ex);
			usageReceiverLogger.SetExceptionType(ex);
		}
		usageReceiverLogger.Log();
		ULS.SendTraceTag(930464u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Medium, "Analytics: Importing of SPRequestUsageEntries has stopped. ");
	}
}
