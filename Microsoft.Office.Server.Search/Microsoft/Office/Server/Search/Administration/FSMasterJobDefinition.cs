using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("6AC4C7CB-9D3B-4066-B940-3634561F134B")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FSMasterJobDefinition : SPFirstAvailableServiceJobDefinition
{
	private const string CreationScheduleString = "every 15 minutes between 0 and 59";

	private const string LogPrefix = "MasterJob: ";

	public override string DisplayName => GetTitle();

	public FSMasterJobDefinition()
	{
	}

	public FSMasterJobDefinition(SPSchedule schedule)
		: base(GetName(), SearchService.Local)
	{
		if (schedule == null)
		{
			schedule = SPSchedule.FromString("every 15 minutes between 0 and 59");
		}
		base.Schedule = schedule;
	}

	public override void Execute(SPJobState jobState)
	{
		if (jobState == null)
		{
			throw new ArgumentNullException("jobState");
		}
		Exception ex = null;
		if (!base.IsDisabled || base.Status != SPObjectStatus.Online)
		{
			try
			{
				ProvisionDictionaryManagementJobs();
			}
			catch (Exception ex2)
			{
				ex = ex2;
			}
			try
			{
				ProvisionClickThroughExtractorJob();
			}
			catch (Exception ex3)
			{
				if (ex == null)
				{
					ex = ex3;
				}
			}
			try
			{
				ProvisionAlternateAccessMapJobs();
			}
			catch (Exception ex4)
			{
				if (ex == null)
				{
					ex = ex4;
				}
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static void ProvisionClickThroughExtractorJob()
	{
		Exception ex = null;
		foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			try
			{
				if (!(searchApplication == null))
				{
					if (searchApplication.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1684811882u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "MasterJob: Skipping application '{0}' because it is not online", searchApplication.Name);
					}
					else if (ISFastSearchServiceApplication(searchApplication))
					{
						FSClickThroughExtractorJobDefinition.RegisterJob(searchApplication);
					}
				}
			}
			catch (Exception ex2)
			{
				if (ex == null)
				{
					ex = ex2;
				}
				if (searchApplication != null)
				{
					ULS.SendTraceTag(1731293811u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Error creating ClickThroughExtractor Job Definition for {1}. Ex: {2}", new object[3] { "MasterJob: ", searchApplication.Name, ex2 }));
				}
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static void ProvisionDictionaryManagementJobs()
	{
		Exception ex = null;
		foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			try
			{
				if (!(searchApplication == null))
				{
					if (searchApplication.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1684811885u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "MasterJob: Skipping application '{0}' because it is offline", searchApplication.Name);
					}
					else if (searchApplication.IsFASTAdminEnabled)
					{
						FSDictionaryManagementJobDefinition.RegisterJob(searchApplication);
					}
				}
			}
			catch (Exception ex2)
			{
				if (ex == null)
				{
					ex = ex2;
				}
				if (searchApplication != null)
				{
					ULS.SendTraceTag(1731293812u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Error creating FSDictionary Job Definition for {1}. Ex: {2}", new object[3] { "MasterJob: ", searchApplication.Name, ex2.Message }));
				}
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static void ProvisionAlternateAccessMapJobs()
	{
		Exception ex = null;
		foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			try
			{
				if (!(searchApplication == null))
				{
					if (searchApplication.Status != SPObjectStatus.Online)
					{
						ULS.SendTraceTag(1701329204u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "MasterJob: Skipping application '{0}' because it is offline", searchApplication.Name);
					}
					else if (ISFastSearchServiceApplication(searchApplication))
					{
						FSAlternateAccessMapJobDefinition.RegisterJob(searchApplication);
					}
				}
			}
			catch (Exception ex2)
			{
				if (ex == null)
				{
					ex = ex2;
				}
				if (searchApplication != null)
				{
					ULS.SendTraceTag(1731293813u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Error creating FS Alternate Access Map Job Definition for {1}. Ex: {2}", new object[3] { "MasterJob: ", searchApplication.Name, ex2.Message }));
				}
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static string GetName()
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSMasterJob_Name);
	}

	private static string GetTitle()
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSMasterJob_Name);
	}

	internal static void RegisterJob()
	{
		ULS.SendTraceTag(2412563u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "MasterJob: Do not Register the Job '{0}' for SearchService. FAST Search Master Job is no longer required.", GetName());
	}

	internal static void UnRegisterJob()
	{
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ULS.SendTraceTag(1684811888u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "MasterJob: UnRegistering Job '{0}' for SearchService failed! SearchService.Local == null ", GetName());
			return;
		}
		FSMasterJobDefinition value = local.JobDefinitions.GetValue<FSMasterJobDefinition>(GetName());
		if (value != null)
		{
			value.Delete();
		}
	}

	internal static bool ISFastSearchServiceApplication(SearchServiceApplication serviceApp)
	{
		if (serviceApp == null)
		{
			return false;
		}
		return serviceApp.IsFASTAdminEnabled;
	}
}
