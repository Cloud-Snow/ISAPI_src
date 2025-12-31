using System;
using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.ComplianceTask;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPComplianceServiceProvider : ComplianceServiceProvider
{
	private SPExecutionLog executionLog;

	private RuleParser ruleParser;

	private SPContentDatabase contentDatabase;

	private IAuditor auditor;

	public SPComplianceServiceProvider(SPContentDatabase contentDatabase)
	{
		this.contentDatabase = contentDatabase;
	}

	public override PolicyConfigProvider GetPolicyStore(ComplianceItemContainer rootContainer)
	{
		string empty = string.Empty;
		if (rootContainer == null)
		{
			throw new ArgumentNullException("rootContainer");
		}
		if (rootContainer is SPTenantComplianceItemContainer sPTenantComplianceItemContainer)
		{
			empty = sPTenantComplianceItemContainer.PolicyStoreUrl;
		}
		else
		{
			SPSite site;
			if (rootContainer is SPSiteComplianceItemContainer sPSiteComplianceItemContainer)
			{
				site = sPSiteComplianceItemContainer.Site;
			}
			else if (rootContainer is SPWebComplianceItemContainer sPWebComplianceItemContainer)
			{
				site = sPWebComplianceItemContainer.Web.Site;
			}
			else
			{
				SPListComplianceItemContainer sPListComplianceItemContainer = rootContainer as SPListComplianceItemContainer;
				site = sPListComplianceItemContainer.List.ParentWeb.Site;
			}
			if (site == null)
			{
				throw new SPException("Site is null. Cannot determine Policy Store");
			}
			empty = SPComplianceUtility.GetPolicyCenterUrl(site.RootWeb);
		}
		if (string.IsNullOrEmpty(empty))
		{
			ULS.SendTraceTag(4206809u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Empty Policy Store URL returned for container: {0}", rootContainer.Id);
			return null;
		}
		return new SPPolicyStore(empty);
	}

	public override PolicyConfigProvider GetPolicyStore(string tenantId)
	{
		string policyCenterUrl = SPComplianceUtility.GetPolicyCenterUrl(tenantId, contentDatabase.WebApplication);
		if (string.IsNullOrEmpty(policyCenterUrl))
		{
			ULS.SendTraceTag(4806429u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Empty Policy Store URL returned");
			return null;
		}
		return new SPPolicyStore(policyCenterUrl);
	}

	public override ExecutionLog GetExecutionLog()
	{
		if (executionLog == null)
		{
			executionLog = new SPExecutionLog();
		}
		return executionLog;
	}

	public override IAuditor GetAuditor()
	{
		if (auditor == null)
		{
			auditor = new SPPolicyEvaluationReporter();
		}
		return auditor;
	}

	public override ComplianceItemPagedReader GetPagedReader(ComplianceItemContainer container, IEnumerable<ComplianceItemContainer> exclusiveContainers = null)
	{
		if (container is SPListComplianceItemContainer || container is SPSiteComplianceItemContainer || container is SPTenantComplianceItemContainer)
		{
			return new SPSearchComplianceItemPagedReader((SPComplianceItemContainer)container, exclusiveContainers);
		}
		throw new ArgumentException("Container type is not supported by sp paged reader: " + container.GetType().ToString());
	}

	public override RuleParser GetRuleParser()
	{
		if (ruleParser == null)
		{
			ruleParser = new RuleParser(new SPPolicyParserFactory());
		}
		return ruleParser;
	}

	public override ComplianceItemContainer GetComplianceItemContainer(string tenantId, string scope)
	{
		try
		{
			if (string.IsNullOrEmpty(scope) || scope == "All")
			{
				return new SPTenantComplianceItemContainer(siteSubscriptionId: new Guid(tenantId), contentDatabase: contentDatabase, policyStoreUrl: null, jobState: null);
			}
			SPContainerId containerId = SPContainerId.Create(scope);
			SPComplianceUtility.ResolveContainerId(containerId, throwOnError: true, validateOnly: false, out var _, out var itemContainer);
			return itemContainer;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "GetComplianceItemContainer: Exception when getting ComplianceItemContainer. TenantId: {0}. Scope: {1} Exception: {2}", tenantId, scope, ex.ToString());
			throw new PolicyEvaluationTransientException("Error getting ComplianceItemContainer", ex, isPerObjectException: true);
		}
	}

	public override ComplianceItemContainer GetComplianceItemContainer(string tenantId, string scope, string storedBindingDisplayName)
	{
		return GetComplianceItemContainer(tenantId, scope);
	}

	public override ComplianceItemContainer GetComplianceItemContainer(string tenantId, BindingMetadata scopeInfo, bool isExempt)
	{
		ExecutionLog executionLog = GetExecutionLog();
		try
		{
			BindingMetadata bindingMetadata;
			if (scopeInfo.ImmutableIdentity.StartsWith("1;Web;", StringComparison.InvariantCultureIgnoreCase))
			{
				if (scopeInfo.ImmutableIdentity.StartsWith("1;Web;All;All;00000000-0000-0000-0000-000000000000", StringComparison.InvariantCultureIgnoreCase))
				{
					bindingMetadata = new BindingMetadata(null, null, "All", PolicyBindingTypes.Tenant);
					executionLog.LogOneEntry("Dlp.GetComplianceItemContainer", tenantId, string.Empty, ExecutionLog.EventType.Information, "EOP incorrectly resolves tenant level binding", $"EOP incorrectly resolves tenant level binding", null);
				}
				else
				{
					SPContainerId sPContainerId = SPContainerId.Create(scopeInfo.ImmutableIdentity);
					using (SPSite site = new SPSite(sPContainerId.SiteId))
					{
						string immutableIdentity = SPContainerId.CreateFromSite(site).Serialize();
						bindingMetadata = new BindingMetadata(null, null, immutableIdentity);
					}
					executionLog.LogOneEntry("Dlp.GetComplianceItemContainer", tenantId, string.Empty, ExecutionLog.EventType.Information, "EOP incorrectly resolves site level binding", $"EOP incorrectly resolves site level binding", null);
				}
			}
			else
			{
				bindingMetadata = new BindingMetadata(null, null, scopeInfo.ImmutableIdentity, scopeInfo.Type);
			}
			bindingMetadata.Workload = scopeInfo.Workload;
			if (bindingMetadata.Workload != Workload.SharePoint && bindingMetadata.Workload != Workload.OneDriveForBusiness && bindingMetadata.Workload != Workload.SharePointOnPremises)
			{
				executionLog.LogOneEntry("Dlp.GetComplianceItemContainer", tenantId, string.Empty, ExecutionLog.EventType.Information, "EOP incorrectly saves the workload", $"EOP incorrectly saves the workload for {bindingMetadata.Type} level binding as {bindingMetadata.Workload}", null);
				bindingMetadata.Workload = Workload.SharePoint;
				scopeInfo.Workload = Workload.SharePoint;
			}
			SPComplianceItemContainer itemContainer;
			switch (bindingMetadata.Type)
			{
			case PolicyBindingTypes.IndividualResource:
			{
				SPContainerId sPContainerId2 = SPContainerId.Create(bindingMetadata.ImmutableIdentity);
				if (sPContainerId2.ContainerType != SPContainerType.Site)
				{
					throw new NotSupportedException(sPContainerId2.ContainerType.ToString() + " container is not supported!");
				}
				SPComplianceUtility.ResolveContainerId(sPContainerId2, throwOnError: true, validateOnly: false, out var _, out itemContainer);
				break;
			}
			case PolicyBindingTypes.Tenant:
			{
				string policyCenterUrl = SPComplianceUtility.GetPolicyCenterUrl(tenantId, contentDatabase.WebApplication);
				itemContainer = new SPTenantComplianceItemContainer(Guid.Parse(tenantId), policyCenterUrl, bindingMetadata);
				break;
			}
			default:
				throw new NotSupportedException(bindingMetadata.Type.ToString() + " is not supported!");
			}
			itemContainer.IsExempt = isExempt;
			return itemContainer;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "GetComplianceItemContainer: Exception when getting ComplianceItemContainer. TenantId: {0}. Exception: {1}", tenantId, ex.ToString());
			throw new PolicyEvaluationTransientException("Error getting ComplianceItemContainer", ex, isPerObjectException: true);
		}
	}
}
