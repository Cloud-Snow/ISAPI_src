using System;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

public class EmailDigestJobDefinition : SPJobDefinition
{
	private const string ULSPrefix = "EmailDigestJobDefinition::";

	private const string Jobname = "EmailDigest";

	internal static bool IsSearchEmailDigestTimerJobFeatureEnabled => VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SearchEmailDigestTimerJob);

	public EmailDigestJobDefinition()
	{
	}

	public EmailDigestJobDefinition(SPWebApplication webApp)
		: base("EmailDigest", webApp, null, SPJobLockType.ContentDatabase)
	{
		base.Title = "EmailDigest";
	}

	public override void Execute(Guid targetInstanceId)
	{
		try
		{
			if (!IsSearchEmailDigestTimerJobFeatureEnabled)
			{
				ULS.SendTraceTag(7644065u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::Email digest feature is not enabled, aborting.");
				return;
			}
			SPContentDatabase sPContentDatabase = base.WebApplication.ContentDatabases[targetInstanceId];
			ULS.SendTraceTag(7644066u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::Executing Email Digest Timerjob on content database: {0}", sPContentDatabase.Name);
			SPSiteQuery sPSiteQuery = new SPSiteQuery(sPContentDatabase);
			sPSiteQuery.TemplateId = 10043;
			SPSiteQuery sPSiteQuery2 = sPSiteQuery;
			SPSiteInfoCollection sPSiteInfoCollection = sPSiteQuery2.Execute();
			ULS.SendTraceTag(7644067u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::Executed sitequery.");
			if (sPSiteInfoCollection == null)
			{
				ULS.SendTraceTag(7644096u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestJobDefinition::sitecollectioninfo null, looking up fun sites failed.");
				return;
			}
			int num = 0;
			int num2 = 0;
			foreach (SPSiteInfo item in sPSiteInfoCollection)
			{
				num++;
				ULS.SendTraceTag(7644097u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::Found fun site: {0}", item.Path);
				using SPSite sPSite = new SPSite(item.Path);
				SPWeb rootWeb = sPSite.RootWeb;
				SPContext context = SPContext.GetContext(rootWeb);
				if (sPSite.IsSiteMaster)
				{
					ULS.SendTraceTag(7644098u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::SpSite is master. skipping.");
					continue;
				}
				string title = context.Web.Title;
				if (title == null)
				{
					ULS.SendTraceTag(7644099u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "spContext.web.title is null, but thats ok.");
				}
				if (!IsSearchEmailDigestFeatureEnabled(context))
				{
					ULS.SendTraceTag(7644100u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::Email digest is not flighted for tenant: {0}. Skipping", item.SiteSubscriptionId);
					continue;
				}
				ULS.SendTraceTag(7644101u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::Email digest is flighted for tenant: {0}", item.SiteSubscriptionId);
				num2++;
				if (!string.IsNullOrEmpty(item.Path))
				{
					ULS.SendTraceTag(7644102u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::Site found: {0}", item.Path);
					bool flag = ExecuteEmailDigestJob(item);
					ULS.SendTraceTag(7644103u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::Job executed: {0}", flag);
				}
				else
				{
					ULS.SendTraceTag(7644104u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::Site not found");
				}
			}
			ULS.SendTraceTag(7644105u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::number of tenants processed:{0}, of which {1} flight enabled", num, num2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644106u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestJobDefinition::Top level exception: {0}", ex);
		}
	}

	private static bool ExecuteEmailDigestJob(SPSiteInfo site)
	{
		string path = site.Path;
		using (SPSite sPSite = new SPSite(path))
		{
			SPServiceContext context = SPServiceContext.GetContext(sPSite);
			if (context == null)
			{
				ULS.SendTraceTag(7644107u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestJobDefinition::Could not get service context");
				return false;
			}
			ULS.SendTraceTag(7644108u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestJobDefinition::Number of users in sitecollection: {0}", sPSite.RootWeb.Users.Count);
			SearchServiceApplicationProxy proxy = GetProxy(context);
			if (proxy == null)
			{
				ULS.SendTraceTag(7644109u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "EmailDigestJobDefinition::Could not get search service application proxy");
				return false;
			}
			SPSiteSubscriptionIdentifier id = sPSite.SiteSubscription.Id;
			Guid guid = (((object)id != null) ? ((Guid)id) : default(Guid));
			ULS.SendTraceTag(7644110u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestJobDefinition::SiteSubscriptionID: {0}", guid);
			using Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache emailDigestTenantCache = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache();
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.SetLayoutFolder(SPUtility.GetLayoutsFolder(sPSite));
			Microsoft.Office.Server.Search.EmailDigest.IDocumentDataSource documentDataSource = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestSearchExecutor(proxy, emailDigestTenantCache.PersonsCache, guid);
			Microsoft.Office.Server.Search.EmailDigest.IPeopleDataSource peopleDataSource = new Microsoft.Office.Server.Search.EmailDigest.PeopleSearchExecutor(proxy, guid, context);
			Microsoft.Office.Server.Search.EmailDigest.IDocumentPreviewSource documentPreviewSource = new Microsoft.Office.Server.Search.EmailDigest.DocumentPreviewSource();
			Microsoft.Office.Server.Search.EmailDigest.IProfilePictureSource profilePictureSource = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestProfilePictureSource(context, emailDigestTenantCache);
			Microsoft.Office.Server.Search.EmailDigest.SmtpExecutor smtpExecutor = new Microsoft.Office.Server.Search.EmailDigest.SmtpExecutor(sPSite);
			Microsoft.Office.Server.Search.EmailDigest.EmailDigestManager emailDigestManager = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestManager(documentDataSource, peopleDataSource, documentPreviewSource, profilePictureSource, smtpExecutor, emailDigestTenantCache, context);
			emailDigestManager.ProcessEmailDigestRecipientsOnSite(sPSite);
		}
		return true;
	}

	private static SearchServiceApplicationProxy GetProxy(SPServiceContext context)
	{
		return SearchServiceApplicationProxy.GetProxy(context) as SearchServiceApplicationProxy;
	}

	public static void Register(SPWebApplication webApp)
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		foreach (SPJobDefinition item in webApp.JobDefinitions.Where((SPJobDefinition job) => job.Name.Equals("EmailDigest", StringComparison.OrdinalIgnoreCase)))
		{
			item.Delete();
		}
		EmailDigestJobDefinition emailDigestJobDefinition = new EmailDigestJobDefinition(webApp);
		SPDailySchedule sPDailySchedule = new SPDailySchedule();
		sPDailySchedule.BeginHour = 0;
		sPDailySchedule.EndHour = 23;
		SPDailySchedule schedule = sPDailySchedule;
		emailDigestJobDefinition.Schedule = schedule;
		emailDigestJobDefinition.Update();
	}

	public static void UnRegister(SPWebApplication webApp)
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		foreach (SPJobDefinition item in webApp.JobDefinitions.Where((SPJobDefinition job) => job.Name.Equals("EmailDigest", StringComparison.OrdinalIgnoreCase)))
		{
			item.Delete();
		}
	}

	internal static bool IsSearchEmailDigestFeatureEnabled(SPContext context)
	{
		return VariantConfiguration.IsExpFeatureToggleEnabled(context, ExpFeatureId.SearchEmailDigest);
	}
}
