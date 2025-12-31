using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPSiteComplianceItemContainer : SPComplianceItemContainer
{
	private SPSite spSite;

	private bool disposed;

	private SPContainerId containerId;

	private string template;

	internal HoldSettings holdSettings;

	private SPSite policyStoreSite;

	internal SPSite Site => spSite;

	public override bool HasItems => false;

	public override bool SupportsTemplateBinding => true;

	public override string Id => containerId.ToString();

	public override List<ComplianceItemContainer> Ancestors => null;

	public override SPWeb SearchContextWeb
	{
		get
		{
			if (policyStoreSite == null)
			{
				policyStoreSite = new SPSite(SPComplianceUtility.GetPolicyCenterUrl(spSite.RootWeb));
			}
			return policyStoreSite.RootWeb;
		}
	}

	public override string SearchScopePath => null;

	public override string Template
	{
		get
		{
			if (string.IsNullOrEmpty(template))
			{
				template = SPComplianceUtility.GetTemplate(spSite);
			}
			return template;
		}
	}

	public override bool SupportsAssociation => true;

	public override int Level => 0;

	public override Guid WebApplicationId => spSite.WebApplication.Id;

	public SPSiteComplianceItemContainer(SPSite spSite)
		: this(spSite, null)
	{
	}

	public SPSiteComplianceItemContainer(SPSite spSite, ContentIterator contentIterator)
	{
		if (spSite == null)
		{
			throw new ArgumentNullException("spSite");
		}
		this.spSite = spSite;
		containerId = SPContainerId.CreateFromSite(spSite);
		holdSettings = new HoldSettings(spSite);
		base.ContentIterator = contentIterator;
	}

	protected override void Dispose(bool disposing)
	{
		if (disposed)
		{
			return;
		}
		if (disposing)
		{
			if (spSite != null)
			{
				spSite.Close();
			}
			if (policyStoreSite != null)
			{
				policyStoreSite.Close();
			}
		}
		spSite = null;
		policyStoreSite = null;
		disposed = true;
	}

	public override bool SupportsPolicy(PolicyScenario scenario)
	{
		if (SPComplianceConstants.ExcludedSiteTemplates.Exists((string template) => template == SPComplianceUtility.GetTemplatePrefix(Template)))
		{
			return false;
		}
		return scenario == PolicyScenario.AuditSettings;
	}

	public override bool ForEachChildContainer(Func<ComplianceItemContainer, bool> containerHandler, Func<ComplianceItemContainer, Exception, bool> exHandler)
	{
		bool yielded = false;
		using (new SPMonitoredScope("SPSiteComplianceItemContainer:ForEachChildContainer"))
		{
			bool flag = false;
			try
			{
				if (spSite.Archived)
				{
					spSite.Archived = false;
					flag = true;
					spSite = new SPSite(spSite.ID);
					ULS.SendTraceTag(4206849u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "The site {0} is in archived mode. Temporarily unlocking for Policy Processing.", Id);
				}
				base.ContentIterator.ProcessSite(spSite, delegate(SPWeb web)
				{
					SPWebComplianceItemContainer sPWebComplianceItemContainer = null;
					try
					{
						sPWebComplianceItemContainer = new SPWebComplianceItemContainer(this, web, base.ContentIterator);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(7153233u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Failed to open container for site {0}. Exception : {1} ", Id, ex2);
					}
					try
					{
						if (containerHandler(sPWebComplianceItemContainer))
						{
							yielded = true;
							ULS.SendTraceTag(7926861u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Yield to process container {0} for tenant {1}.", (sPWebComplianceItemContainer == null) ? string.Empty : sPWebComplianceItemContainer.Id, Id);
							base.ContentIterator.Cancel = true;
							throw new ComplianceTaskTransientException("The task yieled");
						}
					}
					finally
					{
						sPWebComplianceItemContainer?.Dispose();
					}
				}, (SPWeb web1, Exception e) => exHandler(null, e));
			}
			finally
			{
				if (flag)
				{
					try
					{
						spSite.Archived = false;
						spSite.Close();
						ULS.SendTraceTag(4206850u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Policy processing for site {0} is done. Locking the site back.", Id);
					}
					catch (FileNotFoundException ex)
					{
						ULS.SendTraceTag(4206851u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Expiration catches a FileNotFoundException on site {0}. The site might be deleted. Exception: {1}", Id, ex.ToString());
					}
				}
			}
		}
		return yielded;
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "SPSite: {0}", new object[1] { spSite.Url });
	}

	public override void UpdatePolicy(Dictionary<PolicyScenario, List<PolicyRuleConfig>> rules)
	{
		if (rules.ContainsKey(PolicyScenario.Hold))
		{
			using SPWebComplianceItemContainer sPWebComplianceItemContainer = new SPWebComplianceItemContainer(this, spSite.RootWeb);
			sPWebComplianceItemContainer.UpdatePolicy(rules);
		}
		if (rules.ContainsKey(PolicyScenario.AuditSettings))
		{
			SPAuditHelper.UpdatePolicy(rules, spSite);
		}
	}

	public override bool SupportsBinding(Workload workLoad, string scope)
	{
		if (scope == "All")
		{
			return workLoad switch
			{
				Workload.OneDriveForBusiness => Template == "MYSITE", 
				Workload.SharePoint => !SPComplianceConstants.ExcludedSiteTemplates.Contains(SPComplianceUtility.GetTemplatePrefix(Template)), 
				_ => false, 
			};
		}
		return true;
	}

	public override bool AddPolicy(PolicyDefinitionConfig definition, PolicyRule rule)
	{
		if (definition.Scenario == PolicyScenario.Hold)
		{
			using (SPWebComplianceItemContainer sPWebComplianceItemContainer = new SPWebComplianceItemContainer(this, spSite.RootWeb))
			{
				return sPWebComplianceItemContainer.AddPolicy(definition, rule);
			}
		}
		if (definition.Scenario == PolicyScenario.Dlp && base.IsExempt && SPComplianceUtility.IsIPDlpExceptionLocationFlightEnabled())
		{
			UnApplyDlpRule(rule);
		}
		return false;
	}

	public override bool HasPolicy(Guid policyId, PolicyScenario scenario)
	{
		if (scenario == PolicyScenario.Hold)
		{
			return holdSettings.GetPolicyHold(policyId) != null;
		}
		ULS.SendTraceTag(6836766u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "This type {0} does not implement this PolicyScenario: {1} for HasPolicy method", GetType().FullName, scenario);
		return false;
	}

	public override bool RemovePolicy(Guid id, PolicyScenario scenario, PolicyRule originalRule = null)
	{
		switch (scenario)
		{
		case PolicyScenario.Hold:
		{
			using SPWebComplianceItemContainer sPWebComplianceItemContainer = new SPWebComplianceItemContainer(this, spSite.RootWeb);
			return sPWebComplianceItemContainer.RemovePolicy(id, scenario);
		}
		case PolicyScenario.Dlp:
			UnApplyDlpRule(originalRule);
			break;
		}
		return false;
	}

	private bool UnApplyDlpRule(PolicyRule rule)
	{
		try
		{
			if (policyStoreSite == null)
			{
				policyStoreSite = new SPSite(SPComplianceUtility.GetPolicyCenterUrl(spSite.RootWeb));
			}
			SPComplianceUtility.UnExecuteDlpRule(rule, this, policyStoreSite);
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
}
