using System;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest.ViralNotification;

public class ViralNotificationJobDefinition : SPJobDefinition
{
	private const string ULSPrefix = "ViralNotificationJobDefinition::";

	private const string Jobname = "ViralNotification";

	internal bool IsTimerJobFeatureEnabled => VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DelveViralNotificationTimerJob);

	public ViralNotificationJobDefinition()
	{
	}

	public ViralNotificationJobDefinition(SPWebApplication webApp)
		: base("ViralNotification", webApp, null, SPJobLockType.ContentDatabase)
	{
		base.Title = "ViralNotification";
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			if (!IsTimerJobFeatureEnabled)
			{
				ULS.SendTraceTag(7644253u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::Viral notification Timer Job feature is not enabled, aborting.");
				return;
			}
			SPContentDatabase sPContentDatabase = base.WebApplication.ContentDatabases[targetInstanceId];
			ULS.SendTraceTag(7644254u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::Viral notification Timerjob on content database: {0}", sPContentDatabase.Name);
			SPSiteQuery sPSiteQuery = new SPSiteQuery(sPContentDatabase);
			sPSiteQuery.TemplateId = 10043;
			SPSiteQuery sPSiteQuery2 = sPSiteQuery;
			SPSiteInfoCollection sPSiteInfoCollection = sPSiteQuery2.Execute();
			ULS.SendTraceTag(7644255u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::Executed sitequery.");
			if (sPSiteInfoCollection == null)
			{
				ULS.SendTraceTag(7644256u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationJobDefinition::sitecollectioninfo null, looking up fun sites failed.");
				return;
			}
			int num = 0;
			int num2 = 0;
			foreach (SPSiteInfo item in sPSiteInfoCollection)
			{
				num++;
				ULS.SendTraceTag(7644257u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::Found fun site: {0}", item.Path);
				using SPSite sPSite = new SPSite(item.Path);
				SPWeb rootWeb = sPSite.RootWeb;
				SPContext context = SPContext.GetContext(rootWeb);
				if (sPSite.IsSiteMaster)
				{
					ULS.SendTraceTag(7644258u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::SpSite is master. skipping.");
					continue;
				}
				string title = context.Web.Title;
				if (title == null)
				{
					ULS.SendTraceTag(7644259u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "spContext.web.title is null, but thats ok.");
				}
				if (!IsFeatureEnabled(context))
				{
					ULS.SendTraceTag(7644288u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::Viral notification is not flighted for tenant: {0}. Skipping", item.SiteSubscriptionId);
					continue;
				}
				ULS.SendTraceTag(7644289u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::Viral notification  is flighted for tenant: {0}", item.SiteSubscriptionId);
				num2++;
				if (!string.IsNullOrEmpty(item.Path))
				{
					ULS.SendTraceTag(7644290u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::Site found: {0}", item.Path);
					bool flag = ExecuteJob(item);
					ULS.SendTraceTag(7644291u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::Job executed: {0}", flag);
				}
				else
				{
					ULS.SendTraceTag(7644292u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::Site not found");
				}
			}
			ULS.SendTraceTag(7644293u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::number of tenants processed:{0}, of which {1} flight enabled", num, num2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644294u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ViralNotificationJobDefinition::Top level exception: {0}", ex);
		}
	}

	private bool ExecuteJob(SPSiteInfo site)
	{
		string path = site.Path;
		using (SPSite sPSite = new SPSite(path))
		{
			SPServiceContext context = SPServiceContext.GetContext(sPSite);
			if (context == null)
			{
				ULS.SendTraceTag(7644295u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ViralNotificationJobDefinition::Could not get service context");
				return false;
			}
			ULS.SendTraceTag(7644296u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationJobDefinition::Number of users in sitecollection: {0}", sPSite.RootWeb.Users.Count);
			SearchServiceApplicationProxy proxy = GetProxy(context);
			if (proxy == null)
			{
				ULS.SendTraceTag(7644297u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ViralNotificationJobDefinition::Could not get search service application proxy");
				return false;
			}
			SPSiteSubscriptionIdentifier id = sPSite.SiteSubscription.Id;
			Guid guid = (((object)id != null) ? ((Guid)id) : default(Guid));
			ULS.SendTraceTag(7644298u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationJobDefinition::SiteSubscriptionID: {0}", guid);
			DoProcessingOnSite(proxy, context, guid, sPSite);
		}
		return true;
	}

	internal bool IsFeatureEnabled(SPContext context)
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.DelveViralNotification);
	}

	private static SearchServiceApplicationProxy GetProxy(SPServiceContext context)
	{
		return SearchServiceApplicationProxy.GetProxy(context) as SearchServiceApplicationProxy;
	}

	public static void Register(SPWebApplication webApp)
	{
		UnRegister(webApp);
		ScheduleNewJob(webApp);
	}

	public static void UnRegister(SPWebApplication webApp)
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		foreach (SPJobDefinition item in webApp.JobDefinitions.Where((SPJobDefinition job) => job.Name.Equals("ViralNotification", StringComparison.OrdinalIgnoreCase)))
		{
			item.Delete();
		}
	}

	private static void ScheduleNewJob(SPWebApplication webApp)
	{
		ViralNotificationJobDefinition viralNotificationJobDefinition = new ViralNotificationJobDefinition(webApp);
		SPDailySchedule sPDailySchedule = new SPDailySchedule();
		sPDailySchedule.BeginHour = 0;
		sPDailySchedule.EndHour = 23;
		SPDailySchedule schedule = sPDailySchedule;
		viralNotificationJobDefinition.Schedule = schedule;
		viralNotificationJobDefinition.Update();
	}

	private void DoProcessingOnSite(SearchServiceApplicationProxy ssaProxy, SPServiceContext serviceContext, Guid subscriptionGuid, SPSite spSite)
	{
		using Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationTenantCache viralNotificationTenantCache = new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationTenantCache();
		Microsoft.Office.Server.Search.EmailDigest.Common.CommonUtils.SetLayoutFolder(SPUtility.GetLayoutsFolder(spSite));
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationSmtpExecutor viralNotificationSmtpExecutor = new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationSmtpExecutor(spSite);
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationRecipientSource viralNotificationRecipientSource = new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationRecipientSource(ssaProxy, subscriptionGuid, serviceContext);
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationManager viralNotificationManager = new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationManager(viralNotificationRecipientSource, viralNotificationSmtpExecutor, viralNotificationTenantCache, serviceContext);
		viralNotificationManager.ProcessViralNotificationRecipientsOnSite(spSite);
	}
}
