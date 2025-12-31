using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("95A540FA-17B5-4734-AB63-C44087C3F619")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SpellingCustomizationsUpgradeJobDefinition : Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase
{
	private sealed class TermSetWrapper
	{
		private string TermSetName { get; set; }

		private TermSet TermSet { get; set; }

		private SPJobDefinition TimerJob { get; set; }

		private Microsoft.SharePoint.Taxonomy.TermStore TermStore { get; set; }

		internal TermSetWrapper(SearchServiceApplication searchApp, SPJobDefinition timerJob, string termSetName)
		{
			TermStore = GetTermStore(searchApp);
			TimerJob = timerJob;
			TermSetName = termSetName;
			TermSet = InitTermSet();
		}

		private static TaxonomySession GetTaxonomySession()
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (local == null)
			{
				ULS.SendTraceTag(1626241u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}: The administration web application does not exist.", JobName);
				return null;
			}
			using SPSite sPSite = local.Sites["/"];
			if (sPSite == null)
			{
				ULS.SendTraceTag(1626242u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}: The central admin site does not exist.", JobName);
				return null;
			}
			return new TaxonomySession(sPSite);
		}

		private static Microsoft.SharePoint.Taxonomy.TermStore GetTermStore(SearchServiceApplication searchApp)
		{
			return GetTaxonomySession()?.GetTermStore(searchApp.FindDefaultMMAProxy());
		}

		private TermSet InitTermSet()
		{
			if (TermStore == null)
			{
				ULS.SendTraceTag(1626243u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Failed to locate TermStore.", JobName);
				return null;
			}
			foreach (Group group in TermStore.Groups)
			{
				if (!(group.Id == SearchDictionariesGroupGUID))
				{
					continue;
				}
				foreach (TermSet termSet in group.TermSets)
				{
					if (string.Compare(termSet.Name, TermSetName, StringComparison.Ordinal) == 0)
					{
						return termSet;
					}
				}
			}
			return null;
		}

		internal bool Insert(IEnumerable<SqlDataReader> sqlQuery, int totalTerms)
		{
			int num = 0;
			if (TermSet == null)
			{
				ULS.SendTraceTag(1626244u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Failed to locate TermSet '{1}'.", JobName, TermSetName);
				return false;
			}
			bool flag = false;
			if (!TermSet.IsOpenForTermCreation)
			{
				try
				{
					TermSet.IsOpenForTermCreation = true;
					TermStore.CommitAll();
					flag = true;
				}
				catch (UnauthorizedAccessException ex)
				{
					TermStore.RollbackAll();
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to open term set {0} for term creation: {1} Please add the group 'WSS_ADMIN_WPG' to the term store administrators.", new object[2] { TermSetName, ex.Message }));
				}
				catch (Exception ex2)
				{
					TermStore.RollbackAll();
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to open term set {0} for term creation: {1}", new object[2] { TermSetName, ex2.Message }));
				}
			}
			foreach (SqlDataReader item in sqlQuery)
			{
				num++;
				if (num % 100 == 0)
				{
					ULS.SendTraceTag(1626245u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}: Read {1} of {2} terms from DB", JobName, num, totalTerms);
					TimerJob.UpdateProgress(Convert.ToInt32(Convert.ToDouble(num) / (double)totalTerms * 100.0));
				}
				int @int = item.GetInt32(0);
				string text = item.GetString(1);
				try
				{
					TermSet.CreateTerm(text, @int, Guid.NewGuid());
				}
				catch (Exception ex3)
				{
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to insert term '{0}' into term store: {1}", new object[2] { text, ex3.Message }));
				}
				try
				{
					TermStore.CommitAll();
				}
				catch (TermStoreOperationException ex4)
				{
					if (ex4.Message.StartsWith("There is already a term with the same default label and parent term", StringComparison.Ordinal))
					{
						ULS.SendTraceTag(1626246u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Skipping duplicate term '{1}'.", JobName, text);
						TermStore.RollbackAll();
						continue;
					}
					throw;
				}
			}
			try
			{
				if (flag)
				{
					TermSet.IsOpenForTermCreation = false;
				}
				TermSet.SetCustomProperty("AvailableForDictionaries", "true");
				TermStore.CommitAll();
			}
			catch (Exception ex5)
			{
				TermStore.RollbackAll();
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Failed to commit changes to term set {0}: {1}", new object[2] { TermSetName, ex5.Message }));
			}
			ULS.SendTraceTag(1663119u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}: Read {1} of {2} terms from DB", JobName, num, totalTerms);
			TimerJob.UpdateProgress(100);
			return true;
		}
	}

	private const int MaxRuns = 336;

	private const string ErrorMessage = "The timer job '{0}' found spelling suggestion AlwaysSuggest/Block data in the administration database. In this SharePoint version, the TermStore is used for these spelling suggestion customizations. Please enable the TermStore component if you want to continue using the spelling suggestion customizations, and re-run the timer job '{0}'";

	private const string SelectTermsAlwaysSuggest = "SELECT Locale, Phrase from msslanguageresources where type=8";

	private const string SelectTermsNeverSuggest = "SELECT Locale, Phrase from msslanguageresources where type=3";

	private const string DeleteTerms = "DELETE from msslanguageresources where type=8 OR type=3";

	private static readonly string JobName = Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SpellingCustomizationsUpgradeJobDefinition_Title);

	private static readonly Guid SearchDictionariesGroupGUID = new Guid("D87B6A37-C801-4A36-9046-6296D4779C87");

	public override string DisplayName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingCustomizationsUpgradeJobDefinition_Title);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SpellingCustomizationsUpgradeJobDefinition_Description);

	public SpellingCustomizationsUpgradeJobDefinition()
	{
	}

	public SpellingCustomizationsUpgradeJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
	}

	public static Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition>(GetJobName(application));
	}

	private static string GetJobName(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.Id });
	}

	private static string GetJobTitle(SPPersistedObject application)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0} for Search Application {1}.", new object[2] { JobName, application.DisplayName });
	}

	protected override void SetSchedule()
	{
		base.Schedule = new SPHourlySchedule
		{
			BeginMinute = 10,
			EndMinute = 20
		};
	}

	public override void Delete()
	{
		Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo child = base.SearchApplication.GetChild<Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo>(base.Name);
		if (child != null)
		{
			child.Delete();
			ULS.SendTraceTag(2409307u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Deleted persisted settings for the timer job SpellingCustomizationsUpgradeJobDefinition.");
		}
		base.Delete();
	}

	internal static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.EnsureSearchTimerJob(application, JobName, () => new Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeJobDefinition(application));
	}

	protected override void ExecuteTimerJob()
	{
		if (base.SearchApplication == null)
		{
			ULS.SendTraceTag(1626200u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}: Search application with ID='{1}' wasn't found.", JobName, applicationId);
			return;
		}
		Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo settings = GetSettings();
		if (base.SearchApplication.Status != SPObjectStatus.Online || (base.SearchApplication.IsPaused() != 0 && base.SearchApplication.IsPaused() != 2))
		{
			ULS.SendTraceTag(1626201u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Search application is not online or paused (status: {1})", JobName, base.SearchApplication.Status);
			settings.TotalRuns++;
			return;
		}
		SqlSession sqlSession = new SqlSession(base.SearchApplication.SearchAdminDatabaseConnectionString);
		int num = RunSqlQuery("SELECT Locale, Phrase from msslanguageresources where type=8", sqlSession).Count();
		int num2 = RunSqlQuery("SELECT Locale, Phrase from msslanguageresources where type=3", sqlSession).Count();
		if (num == 0 && num2 == 0)
		{
			ULS.SendTraceTag(1626203u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Did not find any spelling customizations in the Admin DB. Disabling this timer job.", JobName);
			SetDisabled();
			return;
		}
		ULS.SendTraceTag(1626204u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Found spelling customizations ({1} always suggest, {2} never suggest).", JobName, num, num2);
		TermSetWrapper termSetWrapper = new TermSetWrapper(base.SearchApplication, this, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySpellingExclusionsTermSetName));
		TermSetWrapper termSetWrapper2 = new TermSetWrapper(base.SearchApplication, this, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.QuerySpellingInclusionsTermSetName));
		if (termSetWrapper2.Insert(RunSqlQuery("SELECT Locale, Phrase from msslanguageresources where type=8", sqlSession), num) && termSetWrapper.Insert(RunSqlQuery("SELECT Locale, Phrase from msslanguageresources where type=3", sqlSession), num2))
		{
			ULS.SendTraceTag(1626206u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Successfully upgraded spelling customizations.", JobName);
			SetDisabled();
			return;
		}
		settings.TotalRuns++;
		ULS.SendTraceTag(1626207u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}: Checking number of runs {1} vs. {2}", JobName, settings.TotalRuns, 336);
		if (settings.TotalRuns >= 336)
		{
			SetDisabled();
			settings.TotalRuns = 0;
			ULS.SendTraceTag(1626208u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}: Failed to upgrade spelling customizations after {1} attempts; disabling timer job.", JobName, settings.TotalRuns);
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "The timer job '{0}' found spelling suggestion AlwaysSuggest/Block data in the administration database. In this SharePoint version, the TermStore is used for these spelling suggestion customizations. Please enable the TermStore component if you want to continue using the spelling suggestion customizations, and re-run the timer job '{0}'", new object[1] { JobName }));
		}
		string text = string.Format(CultureInfo.InvariantCulture, "{0}: Failed to upgrade spelling customizations; will retry {1} more times.", new object[2]
		{
			JobName,
			336 - settings.TotalRuns
		});
		ULS.SendTraceTag(1626209u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
		throw new InvalidOperationException(text);
	}

	private void SetDisabled()
	{
		base.IsDisabled = true;
		Update();
	}

	private IEnumerable<SqlDataReader> RunSqlQuery(string sqlQuery, SqlSession sqlSession)
	{
		using SqlCommand sqlCmd = new SqlCommand(sqlQuery);
		SqlDataReader reader = null;
		try
		{
			reader = sqlSession.ExecuteReader(sqlCmd);
			while (reader.Read())
			{
				yield return reader;
			}
		}
		finally
		{
			reader?.Close();
		}
	}

	private Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo GetSettings()
	{
		try
		{
			Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo spellingCustomizationsUpgradeInfo = base.SearchApplication.GetChild<Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo>(JobName);
			if (spellingCustomizationsUpgradeInfo == null)
			{
				ULS.SendTraceTag(1626210u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}: Could not retrieve existing settings, trying to create ...", JobName);
				spellingCustomizationsUpgradeInfo = new Microsoft.Office.Server.Search.Administration.SpellingCustomizationsUpgradeInfo(JobName, base.SearchApplication, Guid.NewGuid());
				spellingCustomizationsUpgradeInfo.Update();
			}
			else
			{
				ULS.SendTraceTag(1626211u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "{0}: Found settings; number of runs so far: {1}", JobName, spellingCustomizationsUpgradeInfo.TotalRuns);
			}
			return spellingCustomizationsUpgradeInfo;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1626240u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}: Failed to create persisted spelling dictionary update settings: {1}", JobName, ex.Message);
			throw;
		}
	}
}
