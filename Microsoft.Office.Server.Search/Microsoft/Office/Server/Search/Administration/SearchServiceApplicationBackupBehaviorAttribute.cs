using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Topology;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SearchServiceApplicationBackupBehaviorAttribute : IisWebServiceApplicationBackupBehaviorAttribute
{
	private SearchServiceApplication SearchServiceApplication => base.ServiceApplication as SearchServiceApplication;

	public override bool OnPrepareBackup(object sender, SPBackupInformation args)
	{
		return SearchServiceApplication.OnPrepareBackup(args);
	}

	public override bool OnBackup(object sender, SPBackupInformation args)
	{
		return SearchServiceApplication.OnBackup(args);
	}

	public override bool OnBackupComplete(object sender, SPBackupInformation args)
	{
		return SearchServiceApplication.OnBackupComplete(args);
	}

	public override void AddChildObjects(SPBackupRestoreObject self)
	{
		self.Information.SetParameter("SPTypeName", string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSharedApplication_TypeFmt_Text), new object[1] { SearchServiceApplication.Name }));
		self.Information.SetParameter("SPDescription", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSharedApplication_Description_Text));
		CanSelectForBackup = false;
		CanSelectForRestore = false;
		SearchAdminDatabase searchAdminDatabase = SearchServiceApplication.SearchAdminDatabase;
		if (!(searchAdminDatabase != null))
		{
			return;
		}
		searchAdminDatabase.CanSelectForBackup = true;
		searchAdminDatabase.CanSelectForRestore = true;
		searchAdminDatabase.AddBackupObjects(self);
		SearchSettingsDatabase searchSettingsDatabase = SearchServiceApplication.SearchSettingsDatabase;
		if (searchSettingsDatabase != null && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
		{
			searchSettingsDatabase.CanSelectForBackup = true;
			searchSettingsDatabase.CanSelectForRestore = true;
			searchSettingsDatabase.AddBackupObjects(self);
		}
		foreach (CrawlStore item in (IEnumerable<CrawlStore>)SearchServiceApplication.CrawlStores)
		{
			SearchGathererDatabase database = item.Database;
			database.CanSelectForBackup = false;
			database.CanSelectForRestore = false;
			database.AddBackupObjects(self);
		}
		foreach (LinksStore item2 in (IEnumerable<LinksStore>)SearchServiceApplication.LinksStores)
		{
			SearchLinksDatabase database2 = item2.Database;
			database2.CanSelectForBackup = false;
			database2.CanSelectForRestore = false;
			database2.AddBackupObjects(self);
		}
		foreach (AnalyticsReportingStore item3 in (IEnumerable<AnalyticsReportingStore>)SearchServiceApplication.AnalyticsReportingStores)
		{
			SearchAnalyticsReportingDatabase database3 = item3.Database;
			database3.CanSelectForBackup = false;
			database3.CanSelectForRestore = false;
			database3.AddBackupObjects(self);
		}
		ULS.SendTraceTag(1074079u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Ensure Topology  added to the SharePoint GUI under search application '{0}'.", SearchServiceApplication);
		IEnumerable<ISearchComponent> source = from comp in SearchServiceApplication.ActiveTopology.GetComponents()
			where comp.GetType() != typeof(Microsoft.Office.Server.Search.Administration.Topology.CrawlComponent)
			select comp;
		int num = source.Count();
		if (SearchServiceApplication.BackupTopologyComponentsCount != num)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_InconsistentSearchTopology, CultureInfo.CurrentCulture));
		}
		for (int num2 = 0; num2 < num; num2++)
		{
			Microsoft.Office.Server.Search.Administration.BRTopologyComponent child = SearchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.BRTopologyComponent>(Convert.ToString(num2));
			if (child == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.BackupRestore_InconsistentSearchTopology, CultureInfo.CurrentCulture));
			}
			child.AddBackupObjects(self);
		}
		Microsoft.Office.Server.Search.Administration.BRIndexComponent child2 = SearchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.BRIndexComponent>("IndexController");
		if (child2 != null)
		{
			child2.AddBackupObjects(self, SearchServiceApplication);
		}
		for (int num3 = 0; num3 < SearchServiceApplication.CrawlComponents.Count; num3++)
		{
			Microsoft.Office.Server.Search.Administration.BRCrawlComponent child3 = SearchServiceApplication.GetChild<Microsoft.Office.Server.Search.Administration.BRCrawlComponent>(num3.ToString());
			((IBackupRestore)child3).AddBackupObjects(self);
		}
		CanSelectForBackup = true;
		CanSelectForRestore = true;
	}

	public override bool OnPreRestore(object sender, SPRestoreInformation args)
	{
		if (!args.Initializing)
		{
			return SearchServiceApplication.OnPreRestore(args);
		}
		return true;
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		return SearchServiceApplication.OnPostRestore(args);
	}
}
