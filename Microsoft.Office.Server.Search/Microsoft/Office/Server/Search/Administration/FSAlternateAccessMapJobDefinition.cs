using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Extended.Administration;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("145F7154-D0D2-4209-BD04-96C620563858")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FSAlternateAccessMapJobDefinition : FSAbstractJobDefinitionBase
{
	private const string CreationScheduleString = "every 5 minutes";

	private static string logPrefix = "FSAlternateAccessMapJobDefinition::";

	public override string DisplayName
	{
		get
		{
			SearchServiceApplication application = base.Farm.GetObject(base.SearchAppId) as SearchServiceApplication;
			return GetTitle(application);
		}
	}

	public FSAlternateAccessMapJobDefinition()
	{
	}

	public FSAlternateAccessMapJobDefinition(SearchServiceApplication searchApp)
		: base(GetName(searchApp), searchApp.Service, searchApp.Id, SPSchedule.FromString("every 5 minutes"))
	{
	}

	public override void Execute(SPJobState jobState)
	{
		if (jobState == null)
		{
			throw new ArgumentNullException("jobState");
		}
		bool flag = false;
		Exception ex = null;
		try
		{
			SearchServiceApplication searchServiceApplication = base.Farm.GetObject(base.SearchAppId) as SearchServiceApplication;
			if (searchServiceApplication != null)
			{
				if (FSMasterJobDefinition.ISFastSearchServiceApplication(searchServiceApplication))
				{
					ExtractIsMappedProperties(searchServiceApplication);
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
			ULS.SendTraceTag(1731293798u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}::Execute-Extracting managed properties with IsMapped property from FAST schema failed. Ex: {1}", new object[2] { logPrefix, ex2 }));
		}
		finally
		{
			if (flag)
			{
				Delete();
			}
		}
		if (ex != null)
		{
			throw ex;
		}
	}

	private static void ExtractIsMappedProperties(SearchServiceApplication searchApp)
	{
		Exception ex = null;
		if (searchApp == null)
		{
			ULS.SendTraceTag(1701329017u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, logPrefix + "ExtractIsMappedProperties: unable to fetch IsMapped properties searchapp is null.");
			return;
		}
		if (searchApp.FASTAdminProxy == null)
		{
			ULS.SendTraceTag(1731293814u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, logPrefix + "ExtractIsMappedProperties-FASTAdminProxy for SSA {0} is null. Quitting.", searchApp.Name);
			return;
		}
		SchemaContext schemaContext = searchApp.FASTAdminProxy.SchemaContext;
		if (schemaContext == null)
		{
			ULS.SendTraceTag(1701329018u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, logPrefix + "ExtractIsMappedProperties: unable to fetch IsMapped properties from searchapp {0}. Schema is null.", searchApp.Name);
			return;
		}
		try
		{
			StringBuilder stringBuilder = new StringBuilder();
			foreach (Microsoft.SharePoint.Search.Extended.Administration.Schema.ManagedProperty allManagedProperty in schemaContext.Schema.AllManagedProperties)
			{
				if (allManagedProperty.IsMapped)
				{
					stringBuilder.Append(allManagedProperty.Name + ",");
				}
			}
			string text = stringBuilder.ToString();
			if (text.EndsWith(",", StringComparison.Ordinal))
			{
				text = text.Substring(0, text.Length - 1);
			}
			ULS.SendTraceTag(1701329200u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, logPrefix + "ExtractIsMappedProperties: IsMapped properties {0} set in searchapp {1}", text, searchApp.Name);
			searchApp.Properties[FastServiceApplicationProperties.FASTSearchAlternateAccessMapProperties.ToString("F")] = text;
			searchApp.Update(ensure: true);
		}
		catch (Exception ex2)
		{
			if (ex == null)
			{
				ex = ex2;
			}
			ULS.SendTraceTag(1731293799u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "{0}::ExtractIsMappedProperties: Unable to set Alternate Access Map properties for searchapp {1} -- Ex: {2}", new object[3] { logPrefix, searchApp.Name, ex2.Message }));
		}
		if (ex == null)
		{
			return;
		}
		throw ex;
	}

	internal static string GetTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSAlternateAccessMapJob_Title), new object[1] { (application == null) ? "" : application.DisplayName });
	}

	internal static string GetName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetInvariantCultureString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_FSAlternateAccessMapJob_Name), new object[1] { (application == null) ? "" : application.Id.ToString() });
	}

	public static void RegisterJob(SearchServiceApplication searchApp)
	{
		if (searchApp != null)
		{
			FSAlternateAccessMapJobDefinition value = searchApp.Service.JobDefinitions.GetValue<FSAlternateAccessMapJobDefinition>(GetName(searchApp));
			if (value == null)
			{
				FSAlternateAccessMapJobDefinition fSAlternateAccessMapJobDefinition = new FSAlternateAccessMapJobDefinition(searchApp);
				fSAlternateAccessMapJobDefinition.Update();
				ULS.SendTraceTag(1701329202u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, logPrefix + "RegisterJob: Added new FSAlternateAccessMapJobDefinition ({0}) to application '{1}'", fSAlternateAccessMapJobDefinition.Title, searchApp.Name);
			}
		}
	}
}
