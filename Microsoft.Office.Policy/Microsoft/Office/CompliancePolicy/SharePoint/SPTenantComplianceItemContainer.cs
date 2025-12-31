using System;
using System.Collections.Generic;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPTenantComplianceItemContainer : SPComplianceItemContainer
{
	private Guid siteSubscriptionId;

	private string policyStoreUrl;

	private SPSiteSubscription siteSubscription;

	private SPContentDatabase contentDatabase;

	private SPJobState jobState;

	private TimerJobUtility tju;

	private Workload workload = (SPGlobal.IsSPO ? Workload.SharePoint : Workload.SharePointOnPremises);

	private SPSite policyStoreSite;

	private bool disposed;

	public Guid SiteSubscriptionId => siteSubscriptionId;

	public SPSiteSubscription SiteSubscription => siteSubscription;

	public string PolicyStoreUrl => policyStoreUrl;

	public override Workload Workload => workload;

	public override string Id => siteSubscriptionId.ToString();

	public override bool HasItems => false;

	public override string Template => string.Empty;

	public override bool SupportsAssociation => false;

	public override bool SupportsTemplateBinding => false;

	public override int Level => 0;

	public override List<ComplianceItemContainer> Ancestors => null;

	public override SPWeb SearchContextWeb
	{
		get
		{
			EnsurePolicyCenterSiteInitialization();
			return policyStoreSite.RootWeb;
		}
	}

	public override string SearchScopePath => null;

	private TimerJobUtility TJUtility
	{
		get
		{
			if (tju == null)
			{
				tju = new TimerJobUtility("PolicyProcessing", jobState);
				tju.CancellationGranularity = IterationGranularity.Item;
				tju.ResumeGranularity = IterationGranularity.List;
			}
			return tju;
		}
	}

	public override Guid WebApplicationId
	{
		get
		{
			EnsurePolicyCenterSiteInitialization();
			return policyStoreSite.WebApplication.Id;
		}
	}

	public SPTenantComplianceItemContainer(Guid tenantId, string policyStoreUrl, BindingMetadata scopeInfo)
	{
		if (string.IsNullOrWhiteSpace(policyStoreUrl))
		{
			throw new ArgumentNullException("policyStoreUrl");
		}
		if (scopeInfo == null)
		{
			throw new ArgumentNullException("scopeInfo");
		}
		siteSubscriptionId = tenantId;
		this.policyStoreUrl = policyStoreUrl;
		workload = scopeInfo.Workload;
	}

	public SPTenantComplianceItemContainer(SPContentDatabase contentDatabase, Guid siteSubscriptionId, string policyStoreUrl, SPJobState jobState)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		if (siteSubscriptionId != Guid.Empty)
		{
			siteSubscription = SPSiteSubscription.Create(siteSubscriptionId);
			if (siteSubscription == null)
			{
				throw new ArgumentException("siteSubscriptionId is invalid");
			}
		}
		this.contentDatabase = contentDatabase;
		this.siteSubscriptionId = siteSubscriptionId;
		if (string.IsNullOrEmpty(policyStoreUrl))
		{
			this.policyStoreUrl = SPComplianceUtility.GetPolicyCenterUrl(siteSubscriptionId, contentDatabase.WebApplication);
		}
		else
		{
			this.policyStoreUrl = policyStoreUrl;
		}
		this.jobState = jobState;
	}

	public override bool SupportsBinding(Workload workLoad, string scope)
	{
		return true;
	}

	public override bool SupportsPolicy(PolicyScenario scenario)
	{
		return false;
	}

	public override void UpdatePolicy(Dictionary<PolicyScenario, List<PolicyRuleConfig>> rules)
	{
	}

	public override bool AddPolicy(PolicyDefinitionConfig definition, PolicyRule rule)
	{
		return false;
	}

	public override bool HasPolicy(Guid policyId, PolicyScenario scenario)
	{
		return false;
	}

	public override bool RemovePolicy(Guid id, PolicyScenario scenario, PolicyRule originalRule = null)
	{
		if (scenario == PolicyScenario.Dlp)
		{
			try
			{
				EnsurePolicyCenterSiteInitialization();
				SPComplianceUtility.UnExecuteDlpRule(originalRule, this, policyStoreSite);
				return base.PolicyApplicationContext.HostStateProvider.IsShuttingDown();
			}
			catch (PolicyEvaluationTransientException ex)
			{
				throw new ComplianceTaskTransientException(ex.Message, ex, UnifiedPolicyErrorCode.InternalError);
			}
			catch (PolicyEvaluationPermanentException ex2)
			{
				throw new ComplianceTaskPermanentException(ex2.Message, ex2, UnifiedPolicyErrorCode.InternalError);
			}
		}
		return false;
	}

	public override bool ForEachChildContainer(Func<ComplianceItemContainer, bool> containerHandler, Func<ComplianceItemContainer, Exception, bool> exHandler)
	{
		bool yielded = false;
		using (new SPMonitoredScope("SPTenantComplianceItemContainer:ForEachChildContainer"))
		{
			try
			{
				if (siteSubscription != null)
				{
					SPPolicyStore policyStore = new SPPolicyStore(policyStoreUrl);
					try
					{
						SPSiteSubscriptionSiteCollection sites = siteSubscription.Sites;
						SPTenantSiteCollectionIterator tenantSitesIterator = new SPTenantSiteCollectionIterator();
						tenantSitesIterator.ProcessSites(sites, delegate(SPSite site)
						{
							SPSiteComplianceItemContainer sPSiteComplianceItemContainer = null;
							try
							{
								sPSiteComplianceItemContainer = new SPSiteComplianceItemContainer(site);
								bool flag = policyStore.GetAssociationForContainerOrTemplate(sPSiteComplianceItemContainer) != null;
								if (SPComplianceUtility.IsSiteLevelPolicyAdminFeatureEnabled(sPSiteComplianceItemContainer.Site) != flag)
								{
									SPComplianceUtility.ToggleSiteLevelPolicyAdminFeature(sPSiteComplianceItemContainer.Site);
								}
							}
							catch (Exception ex2)
							{
								ULS.SendTraceTag(7153234u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Failed to open container for tenant {0}. Exception : {1} ", Id, ex2);
								sPSiteComplianceItemContainer = null;
							}
							try
							{
								if (containerHandler(sPSiteComplianceItemContainer))
								{
									yielded = true;
									tenantSitesIterator.Cancel = true;
									ULS.SendTraceTag(7926862u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Yield to process container {0} for tenant {1}.", (sPSiteComplianceItemContainer == null) ? string.Empty : sPSiteComplianceItemContainer.Id, Id);
									throw new Exception("The task yielded");
								}
							}
							finally
							{
								sPSiteComplianceItemContainer?.Dispose();
							}
						}, (SPSite site1, Exception e) => exHandler(null, e));
					}
					finally
					{
						if (policyStore != null)
						{
							((IDisposable)policyStore).Dispose();
						}
					}
				}
				else
				{
					SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
					foreach (SPWebService item in sPWebServiceCollection)
					{
						foreach (SPWebApplication webApplication in item.WebApplications)
						{
							string policyCenterUrl = SPComplianceUtility.GetPolicyCenterUrl(Guid.Empty, webApplication);
							SPPolicyStore policyStore2 = new SPPolicyStore(policyCenterUrl);
							try
							{
								if (webApplication.IsAdministrationWebApplication)
								{
									continue;
								}
								SPSiteCollection sites2 = webApplication.Sites;
								TJUtility.ProcessSites(sites2, delegate(SPSite site)
								{
									SPSiteComplianceItemContainer sPSiteComplianceItemContainer = null;
									try
									{
										sPSiteComplianceItemContainer = new SPSiteComplianceItemContainer(site, TJUtility);
										bool flag = policyStore2.GetAssociationForContainerOrTemplate(sPSiteComplianceItemContainer) != null;
										if (SPComplianceUtility.IsSiteLevelPolicyAdminFeatureEnabled(sPSiteComplianceItemContainer.Site) != flag)
										{
											SPComplianceUtility.ToggleSiteLevelPolicyAdminFeature(sPSiteComplianceItemContainer.Site);
										}
									}
									catch (Exception ex2)
									{
										ULS.SendTraceTag(7153235u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Failed to open container for tenant {0}. Exception : {1} ", Id, ex2);
										sPSiteComplianceItemContainer = null;
									}
									try
									{
										if (containerHandler(sPSiteComplianceItemContainer))
										{
											yielded = true;
											TJUtility.Cancel = true;
											ULS.SendTraceTag(7926863u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Yield to process container {0} for tenant {1}.", (sPSiteComplianceItemContainer == null) ? string.Empty : sPSiteComplianceItemContainer.Id, Id);
											throw new Exception("The task yielded");
										}
									}
									finally
									{
										sPSiteComplianceItemContainer?.Dispose();
									}
								}, (SPSite site1, Exception e) => exHandler(null, e));
							}
							finally
							{
								if (policyStore2 != null)
								{
									((IDisposable)policyStore2).Dispose();
								}
							}
						}
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6094946u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Policy Processing has failed for Tenant {0}. Exception : {1} ", siteSubscriptionId, ex);
			}
		}
		return yielded;
	}

	protected override void Dispose(bool disposing)
	{
		if (!disposed)
		{
			if (disposing && policyStoreSite != null)
			{
				policyStoreSite.Close();
			}
			policyStoreSite = null;
			disposed = true;
		}
	}

	private void EnsurePolicyCenterSiteInitialization()
	{
		if (policyStoreSite == null)
		{
			policyStoreSite = new SPSite(policyStoreUrl);
		}
	}
}
