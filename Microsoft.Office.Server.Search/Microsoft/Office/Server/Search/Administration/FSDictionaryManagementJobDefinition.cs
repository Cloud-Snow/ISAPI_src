using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Extended.Administration;
using Microsoft.SharePoint.Search.Extended.Administration.Deployment;
using Microsoft.SharePoint.Search.Extended.Administration.Linguistics;
using Microsoft.SharePoint.Search.Extended.Administration.Store;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("A56F203E-EDC9-456f-A5D8-9DE501F7DE7E")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FSDictionaryManagementJobDefinition : FSAbstractJobDefinitionBase
{
	private class TimerJobData : SPPersistedObject
	{
		[Persisted]
		public bool entityExtractionDeploymentFailed;

		[Persisted]
		public bool spellcheckDeploymentFailed;

		public TimerJobData()
		{
		}

		public TimerJobData(SPService parent, Guid parentId)
			: base("FSDictManJobDefData" + parentId, parent)
		{
		}
	}

	private const string CreationScheduleString = "every 5 minutes";

	[Persisted]
	private TimerJobData timerJobData;

	public override string DisplayName
	{
		get
		{
			SearchServiceApplication application = base.Farm.GetObject(base.SearchAppId) as SearchServiceApplication;
			return GetTitle(application);
		}
	}

	public FSDictionaryManagementJobDefinition()
	{
	}

	public FSDictionaryManagementJobDefinition(SearchServiceApplication searchApp)
		: base(GetName(searchApp), searchApp.Service, searchApp.Id, SPSchedule.FromString("every 5 minutes"))
	{
		timerJobData = new TimerJobData(searchApp.Service, searchApp.Id);
	}

	public override void Update()
	{
		if (null != timerJobData)
		{
			timerJobData.Update();
		}
		base.Update();
	}

	public override void Delete()
	{
		base.Delete();
		if (null != timerJobData)
		{
			timerJobData.Delete();
		}
	}

	public override void Execute(SPJobState jobState)
	{
		bool flag = false;
		Exception ex = null;
		try
		{
			SearchServiceApplication searchServiceApplication = base.Farm.GetObject(base.SearchAppId) as SearchServiceApplication;
			if (searchServiceApplication != null)
			{
				if (FSMasterJobDefinition.ISFastSearchServiceApplication(searchServiceApplication))
				{
					ULS.SendTraceTag(1684811824u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Do Dictionary management jobs for {0}", searchServiceApplication.Name);
					BuildDeployDictionaries(searchServiceApplication);
				}
			}
			else
			{
				flag = true;
			}
		}
		catch (Exception ex2)
		{
			if (ex == null)
			{
				ex = ex2;
			}
			ULS.SendTraceTag(1731293806u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Execute failed. Ex: {1}", new object[2] { "FSDictionaryManagementJobDefinition::Execute", ex2 }));
		}
		finally
		{
			if (flag)
			{
				Delete();
			}
			else
			{
				timerJobData.Update();
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static LinguisticType GetLinguisticsType(LinguisticManagerContext linguisticsManagerContext, string fullName)
	{
		return linguisticsManagerContext.GetType(fullName);
	}

	private void BuildDeployDictionaries(SearchServiceApplication app)
	{
		LinguisticManagerContext linguisticManagerContext = null;
		PersistedDictionaryContext persistedDictionaryContext = null;
		Deployer deployer = null;
		DeploymentContext deploymentContext = null;
		Exception ex = null;
		try
		{
			if (app.FASTAdminProxy == null)
			{
				ULS.SendTraceTag(1731293816u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "FSDictionaryManagementJobDefinition::BuildDeployDictionaries-FASTAdminProxy for SSA {0} is null. Quitting.", app.Name);
				return;
			}
			linguisticManagerContext = app.FASTAdminProxy.LinguisticManagerContext;
			persistedDictionaryContext = app.FASTAdminProxy.PersistedDictionaryContext;
			PersistedDictionaryCollection persistedDictionaries = persistedDictionaryContext.PersistedDictionaries;
			bool flag = timerJobData.spellcheckDeploymentFailed;
			bool flag2 = timerJobData.entityExtractionDeploymentFailed;
			foreach (PersistedDictionary item in persistedDictionaries)
			{
				if (!item.IsDirty())
				{
					continue;
				}
				switch (GetLinguisticsType(linguisticManagerContext, item.Name))
				{
				case LinguisticType.ENTITYEXTRACTION:
					flag2 = true;
					break;
				case LinguisticType.SPELLCHECKING:
					flag = true;
					break;
				default:
					continue;
				}
				CompiledDictionaryContext compiledDictionaryContext = null;
				try
				{
					compiledDictionaryContext = app.FASTAdminProxy.CompiledDictionaryContext;
					CompiledDictionaryManager compiledDictionaryManager = compiledDictionaryContext.GetCompiledDictionaryManager();
					compiledDictionaryManager.Create(item.Name, item.GetEntriesAndSetClean());
				}
				catch (Exception ex2)
				{
					if (ex == null)
					{
						ex = ex2;
					}
					item.SetDirty();
					ULS.SendTraceTag(1731293807u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Error creating CompiledDictionaryManager. Ex: {1}", new object[2] { "FSDictionaryManagementJobDefinition::BuildDeployDictionaries", ex2.Message }));
				}
			}
			if (flag)
			{
				try
				{
					DeployDictionaries(LinguisticType.SPELLCHECKING, ref deploymentContext, ref deployer, app);
					timerJobData.spellcheckDeploymentFailed = false;
				}
				catch (Exception ex3)
				{
					timerJobData.spellcheckDeploymentFailed = true;
					if (ex == null)
					{
						ex = ex3;
					}
					ULS.SendTraceTag(1731293808u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Deploying of Spellcheck Dictionaries failed. Ex: {1}", new object[2] { "FSDictionaryManagementJobDefinition::BuildDeployDictionaries", ex3.Message }));
				}
			}
			if (flag2)
			{
				try
				{
					DeployDictionaries(LinguisticType.ENTITYEXTRACTION, ref deploymentContext, ref deployer, app);
					timerJobData.entityExtractionDeploymentFailed = false;
				}
				catch (Exception ex4)
				{
					timerJobData.entityExtractionDeploymentFailed = true;
					if (ex == null)
					{
						ex = ex4;
					}
					ULS.SendTraceTag(1731293809u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Deploying of Entity Extraction Dictionaries failed. Ex: {1}", new object[2] { "FSDictionaryManagementJobDefinition::BuildDeployDictionaries", ex4.Message }));
				}
			}
		}
		catch (Exception ex5)
		{
			if (ex == null)
			{
				ex = ex5;
			}
			ULS.SendTraceTag(1731293810u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}-Exception Compiling Dictionaries: {1}", new object[2] { "FSDictionaryManagementJobDefinition::BuildDeployDictionaries", ex5.Message }));
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	internal static void DeployDictionaries(LinguisticType type, ref DeploymentContext deploymentContext, ref Deployer deployer, SearchServiceApplication ssa)
	{
		if (ssa == null)
		{
			return;
		}
		if (deployer == null)
		{
			if (deploymentContext == null)
			{
				if (ssa.FASTAdminProxy == null)
				{
					ULS.SendTraceTag(1731293817u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "FSDictionaryManagementJobDefinition::DeployDictionaries-FASTAdminProxy for SSA {0} is null. Quitting.", ssa.Name);
					return;
				}
				deploymentContext = ssa.FASTAdminProxy.DeploymentContext;
			}
			deployer = deploymentContext.Deployer;
		}
		if (deployer == null)
		{
			ULS.SendTraceTag(1684811873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Could not get Deployer Service!");
		}
		else
		{
			deployer.Deploy(type);
		}
	}

	internal static void RegisterJob(SearchServiceApplication searchApp)
	{
		if (searchApp != null)
		{
			FSDictionaryManagementJobDefinition value = searchApp.Service.JobDefinitions.GetValue<FSDictionaryManagementJobDefinition>(GetName(searchApp));
			if (value == null)
			{
				FSDictionaryManagementJobDefinition fSDictionaryManagementJobDefinition = new FSDictionaryManagementJobDefinition(searchApp);
				fSDictionaryManagementJobDefinition.Update();
				ULS.SendTraceTag(1684811874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Added new JobDefinition ({0}) to application '{1}'", fSDictionaryManagementJobDefinition.Title, searchApp.Name);
			}
		}
	}

	internal static string GetName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSDictionaryCompileJob_Name), new object[1] { (application == null) ? "" : application.Id.ToString() });
	}

	internal static string GetTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSDictionaryCompileJob_Title), new object[1] { (application == null) ? "" : application.DisplayName });
	}
}
