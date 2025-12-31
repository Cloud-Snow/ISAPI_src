using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Query;
using Microsoft.Office.Server.Search.Query.Pipeline;
using Microsoft.Office.Server.Search.Query.Rules;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class ReportAndDataSearchFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(2114880u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportAndDataSearchFeatureReceiver FeatureActivating: start");
		SPWeb webFromFeatureReceiverProperties = GetWebFromFeatureReceiverProperties(properties);
		try
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetSearchServiceApplicationProxy(webFromFeatureReceiverProperties.Site);
			if (searchServiceApplicationProxy != null)
			{
				Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.ProvisionReportsAndDataRule(webFromFeatureReceiverProperties, searchServiceApplicationProxy);
			}
			else
			{
				ULS.SendTraceTag(2114881u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Monitorable, "ReportAndDataSearchFeatureReceiver FeatureActivating: adding work item to provision report and data rule for web {0} after search service is provisioned.", webFromFeatureReceiverProperties.Url);
				Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.AddWorkItemToProvisionReportsAndDataRule(webFromFeatureReceiverProperties);
			}
		}
		catch (Exception ex)
		{
			if (Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.IsExceptionRecoverable(ex))
			{
				ULS.SendTraceTag(2114882u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Monitorable, "ReportAndDataSearchFeatureReceiver FeatureActivating: Unable to provision rule due to {0}. Adding work item to provision report and data rule for web {1} after necessary services are enabled.", ex.ToString(), webFromFeatureReceiverProperties.Url);
				Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.AddWorkItemToProvisionReportsAndDataRule(webFromFeatureReceiverProperties);
			}
			else
			{
				ULS.SendExceptionTag(2114883u, ULSCat.msoulscat_SEARCH_Featurization, ex, "ReportAndDataSearchFeatureReceiver FeatureActivating: failed due to exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
				if (!(ex is SearchObjectDuplicateNameException))
				{
					throw;
				}
			}
		}
		ULS.SendTraceTag(2114884u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportAndDataSearchFeatureReceiver FeatureActivating: end");
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(2114885u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportAndDataSearchFeatureReceiver FeatureDeactivating: start");
		SPWeb webFromFeatureReceiverProperties = GetWebFromFeatureReceiverProperties(properties);
		try
		{
			SearchServiceApplicationProxy searchServiceApplicationProxy = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetSearchServiceApplicationProxy(webFromFeatureReceiverProperties.Site);
			if (searchServiceApplicationProxy != null)
			{
				QueryRuleCollection queryRules = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetQueryRules(webFromFeatureReceiverProperties, searchServiceApplicationProxy);
				Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.RemoveExistingReportsAndDataRule(webFromFeatureReceiverProperties, queryRules);
			}
			else
			{
				ULS.SendTraceTag(2114886u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Monitorable, "ReportAndDataSearchFeatureReceiver FeatureDeactivating: will not remove report and data rule because search service cannot be found.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(2114887u, ULSCat.msoulscat_SEARCH_Featurization, ex, "ReportAndDataSearchFeatureReceiver FeatureDeactivating: failed due to exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
			throw;
		}
		ULS.SendTraceTag(2114888u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ReportAndDataSearchFeatureReceiver FeatureDeactivating: end");
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		ULS.SendTraceTag(2373773u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "ENTER ReportAndDataSearchFeatureReceiver FeatureUpgrading");
		SPWeb webFromFeatureReceiverProperties = GetWebFromFeatureReceiverProperties(properties);
		if (string.IsNullOrEmpty(upgradeActionName))
		{
			throw new ArgumentNullException("upgradeActionName");
		}
		if (upgradeActionName.Equals("UpgradeRefinementConfiguration", StringComparison.OrdinalIgnoreCase))
		{
			UpgradeRefinementConfiguration(webFromFeatureReceiverProperties);
		}
		else if (upgradeActionName.Equals("UpgradeQueryRuleContext", StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				SearchServiceApplicationProxy searchServiceApplicationProxy = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetSearchServiceApplicationProxy(webFromFeatureReceiverProperties.Site);
				if (searchServiceApplicationProxy != null)
				{
					QueryRuleCollection queryRules = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetQueryRules(webFromFeatureReceiverProperties, searchServiceApplicationProxy);
					QueryRule existingReportsAndDataRule = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetExistingReportsAndDataRule(webFromFeatureReceiverProperties, queryRules);
					if (existingReportsAndDataRule != null)
					{
						Source localSharePointSource = Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.GetLocalSharePointSource(webFromFeatureReceiverProperties, searchServiceApplicationProxy);
						existingReportsAndDataRule.CreateSourceContextCondition(localSharePointSource);
						existingReportsAndDataRule.Update(skipReadonlyCheckForSystem: true);
					}
					else
					{
						ULS.SendTraceTag(2425309u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "ReportAndDataSearchFeatureReceiver.FeatureUpgrading() - UpgradeQueryRuleContext could not find an existing query rule, so provisioning it from fresh");
						Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.ProvisionReportsAndDataRule(webFromFeatureReceiverProperties, searchServiceApplicationProxy);
					}
				}
				else
				{
					ULS.SendTraceTag(2425310u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Unexpected, "ReportAndDataSearchFeatureReceiver.FeatureUpgrading() - UpgradeQueryRuleContext no search app proxy can be found, so no upgrade will be done.");
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2425311u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ReportAndDataSearchFeatureReceiver.FeatureUpgrading() - Failed to modify query rule, proceed without blocking spweb upgrade", ex);
			}
		}
		ULS.SendTraceTag(2373774u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.High, "EXIT ReportAndDataSearchFeatureReceiver FeatureUpgrading");
	}

	private static void UpgradeRefinementConfiguration(SPWeb web)
	{
		ULS.SendTraceTag(2373775u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "ENTER ReportAndDataSearchFeatureReceiver UpgradeRefinementConfiguration");
		Microsoft.Office.Server.Search.Administration.ReportsAndDataSearchUtility.PerformResultsWebPageFileUpdateOperation(web, UpgradeRefinementConfigurationCore, "UpgradeRefinementConfiguration", "upgrade refinement configuration");
		ULS.SendTraceTag(2373776u, ULSCat.msoulscat_SEARCH_Featurization, ULSTraceLevel.Medium, "EXIT ReportAndDataSearchFeatureReceiver UpgradeRefinementConfiguration");
	}

	private static void UpgradeRefinementConfigurationCore(SPFile pageFile)
	{
		using SPLimitedWebPartManager sPLimitedWebPartManager = pageFile.GetLimitedWebPartManager(PersonalizationScope.Shared);
		foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in sPLimitedWebPartManager.WebParts)
		{
			if (webPart is RefinementScriptWebPart refinementScriptWebPart)
			{
				refinementScriptWebPart.SelectedRefinementControlsJson = null;
				sPLimitedWebPartManager.SaveChanges(refinementScriptWebPart);
				ULS.SendTraceTag(2373777u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ReportAndDataSearchFeatureReceiver UpgradeRefinementConfiguration: Successfully upgraded refinement configuration for reportsanddata search page");
				break;
			}
		}
	}

	private static SPWeb GetWebFromFeatureReceiverProperties(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.Feature == null)
		{
			throw new ArgumentNullException("properties.Feature");
		}
		if (!(properties.Feature.Parent is SPWeb sPWeb))
		{
			throw new ArgumentNullException("properties.Feature.Parent");
		}
		if (sPWeb.Site == null)
		{
			throw new ArgumentNullException("properties.Feature.Parent.Site");
		}
		if (null == sPWeb.Site.WebApplication)
		{
			throw new ArgumentNullException("properties.Feature.Parent.Site.WebApplication");
		}
		return sPWeb;
	}
}
