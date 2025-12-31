using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPWebComplianceItemContainer : SPComplianceItemContainer
{
	private SPSiteComplianceItemContainer parentSite;

	private SPWeb spWeb;

	private bool disposed;

	private SPContainerId containerId;

	private bool isOnHold;

	private List<ComplianceItemContainer> parents;

	internal bool IsOnHold => isOnHold;

	internal SPWeb Web => spWeb;

	public override bool HasItems => false;

	public override SPWeb SearchContextWeb
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public override string SearchScopePath
	{
		get
		{
			throw new NotImplementedException();
		}
	}

	public override bool SupportsTemplateBinding => false;

	public override string Id => containerId.ToString();

	public override List<ComplianceItemContainer> Ancestors
	{
		get
		{
			if (parents == null)
			{
				parents = new List<ComplianceItemContainer>();
				if (spWeb.ParentWeb != null)
				{
					SPWebComplianceItemContainer sPWebComplianceItemContainer = new SPWebComplianceItemContainer(parentSite, spWeb.ParentWeb);
					parents.Add(sPWebComplianceItemContainer);
					parents.AddRange(sPWebComplianceItemContainer.Ancestors);
				}
				else
				{
					parents.Add(parentSite);
				}
			}
			return parents;
		}
	}

	public override string Template => null;

	public override bool SupportsAssociation => false;

	public override int Level => 0;

	public override Guid WebApplicationId => spWeb.Site.WebApplication.Id;

	public SPWebComplianceItemContainer(SPSiteComplianceItemContainer parentSite, SPWeb spWeb)
	{
		if (parentSite == null)
		{
			throw new ArgumentNullException("parentSite");
		}
		if (spWeb == null)
		{
			throw new ArgumentNullException("spWeb");
		}
		Initialize(parentSite, spWeb, null);
	}

	public SPWebComplianceItemContainer(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		Initialize(new SPSiteComplianceItemContainer(web.Site), web, null);
	}

	public SPWebComplianceItemContainer(SPSiteComplianceItemContainer parentSite, SPWeb spWeb, ContentIterator contentIterator)
	{
		if (parentSite == null)
		{
			throw new ArgumentNullException("parentSite");
		}
		if (spWeb == null)
		{
			throw new ArgumentNullException("spWeb");
		}
		Initialize(parentSite, spWeb, contentIterator);
	}

	protected override void Dispose(bool disposing)
	{
		if (!disposed)
		{
			if (disposing && spWeb != null)
			{
				spWeb.Close();
			}
			spWeb = null;
			disposed = true;
		}
	}

	public override bool SupportsPolicy(PolicyScenario scenario)
	{
		if (Web.IsAppWeb)
		{
			return false;
		}
		return true;
	}

	public override bool ForEachChildContainer(Func<ComplianceItemContainer, bool> containerHandler, Func<ComplianceItemContainer, Exception, bool> exHandler)
	{
		bool yielded = false;
		using (new SPMonitoredScope("SPWebComplianceItemContainer:ForEachChildContainer"))
		{
			base.ContentIterator.ProcessLists(spWeb.Lists, delegate(SPList list)
			{
				SPListComplianceItemContainer sPListComplianceItemContainer = null;
				try
				{
					sPListComplianceItemContainer = new SPListComplianceItemContainer(this, list, base.ContentIterator);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7153236u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Failed to open container for web {0}. Exception : {1} ", Id, ex);
					return;
				}
				try
				{
					if (containerHandler(sPListComplianceItemContainer))
					{
						yielded = true;
						ULS.SendTraceTag(7926864u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Yield to process container {0} for tenant {1}.", (sPListComplianceItemContainer == null) ? string.Empty : sPListComplianceItemContainer.Id, Id);
						base.ContentIterator.Cancel = true;
						throw new ComplianceTaskTransientException("The task yielded");
					}
				}
				finally
				{
					sPListComplianceItemContainer?.Dispose();
				}
			}, (SPList list1, Exception e) => exHandler(null, e));
		}
		return yielded;
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.InvariantCulture, "SPWeb: {0}", new object[1] { spWeb.Url });
	}

	public override bool ShouldProcessPeriodicPolicies(int periodicProcessingDays)
	{
		if (periodicProcessingDays <= 0)
		{
			return true;
		}
		DateTime result = DateTime.MinValue;
		if (spWeb.Properties.ContainsKey(SPComplianceConstants.LastPolicyProcessTimeTag) && !DateTime.TryParse(spWeb.Properties[SPComplianceConstants.LastPolicyProcessTimeTag], CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal, out result))
		{
			result = DateTime.MinValue;
		}
		return DateTime.UtcNow.Subtract(result).TotalDays >= (double)periodicProcessingDays;
	}

	public override void UpdatePolicy(Dictionary<PolicyScenario, List<PolicyRuleConfig>> rules)
	{
		rules.TryGetValue(PolicyScenario.Hold, out var value);
		if (value == null)
		{
			return;
		}
		value = (from rule in value
			group rule by new { rule.Identity, rule.PolicyDefinitionConfigId } into source2
			select source2.First()).ToList();
		Dictionary<Guid, HoldInfo> allPolicyHolds = GetAllPolicyHolds(parentSite.holdSettings);
		foreach (PolicyRuleConfig item in value)
		{
			PolicyRule policyRule = SPComplianceUtility.DeSerializePolicyRule(item.RuleBlob);
			if (policyRule != null)
			{
				IEnumerable<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> source = policyRule.Actions.Where((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action a) => a is HoldAction);
				if (source.Count() > 1)
				{
					throw new ComplianceTaskPermanentException(string.Format(CultureInfo.InvariantCulture, "Rule {0} has too many actions for a binding whose Scenario is Hold.  Number of actions: {1}", new object[2]
					{
						policyRule.Name,
						source.Count()
					}), UnifiedPolicyErrorCode.InternalError);
				}
				HoldAction holdAction = (HoldAction)source.FirstOrDefault();
				int num = 0;
				if (holdAction != null)
				{
					num = holdAction.HoldDurationDays;
				}
				if (!(policyRule.Condition is QueryPredicate queryPredicate))
				{
					throw new ComplianceTaskPermanentException(string.Format(CultureInfo.InvariantCulture, "Rule {0} has Hold action but contains no Query Predicate. ", new object[1] { policyRule.Name }), UnifiedPolicyErrorCode.InternalError);
				}
				string text = KqlHelpers.GenerateKqlQuery(queryPredicate, SPComplianceUtility.CommonQueryParameterToSharePointQueryParameterMapping);
				HoldInfo holdInfo = (allPolicyHolds.ContainsKey(item.PolicyDefinitionConfigId) ? allPolicyHolds[item.PolicyDefinitionConfigId] : null);
				ULS.SendTraceTag(6652450u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Site={1};Web={2}. Adding hold: {2}, query: {3}, holdInDays: {4}.", containerId.TenantId, containerId.SiteId, containerId.WebId, item.PolicyDefinitionConfigId, text, num);
				PlaceOnHold(parentSite.holdSettings, holdInfo, item.PolicyDefinitionConfigId, text, CommonUtilities.GetServerRelativeUrlFromFullUrl(Web.Url), num);
				if (holdInfo != null)
				{
					allPolicyHolds.Remove(holdInfo.HoldId);
				}
			}
		}
		foreach (Guid key in allPolicyHolds.Keys)
		{
			ULS.SendTraceTag(6652451u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Site ={1};Web={2}. Removing hold: {2}.", containerId.TenantId, containerId.SiteId, containerId.WebId, key);
			RemoveHold(parentSite.holdSettings, key);
		}
	}

	public override bool SupportsBinding(Workload workLoad, string scope)
	{
		if (scope == "All")
		{
			return false;
		}
		return true;
	}

	public override void SetLastProcessedTime(DateTime processTime)
	{
		if (spWeb.Properties != null)
		{
			if (spWeb.Properties.ContainsKey(SPComplianceConstants.LastPolicyProcessTimeTag))
			{
				spWeb.Properties[SPComplianceConstants.LastPolicyProcessTimeTag] = processTime.ToString();
			}
			else
			{
				spWeb.Properties.Add(SPComplianceConstants.LastPolicyProcessTimeTag, processTime.ToString());
			}
			spWeb.Properties.Update();
		}
	}

	public override bool AddPolicy(PolicyDefinitionConfig definition, PolicyRule rule)
	{
		if (definition == null)
		{
			throw new ComplianceTaskTransientException("Policy definition does not exist", UnifiedPolicyErrorCode.InternalError);
		}
		if (rule == null)
		{
			throw new ComplianceTaskTransientException("Policy rule does not exist", UnifiedPolicyErrorCode.InternalError);
		}
		if (definition.Identity.Equals(Guid.Empty))
		{
			throw new ComplianceTaskTransientException("The Identity property of the definition cannot be an empty Guid.", UnifiedPolicyErrorCode.InternalError);
		}
		if (definition.Scenario == PolicyScenario.DeviceSettings || definition.Scenario == PolicyScenario.Dlp || definition.Scenario == PolicyScenario.Retention)
		{
			ULS.SendTraceTag(4773571u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "This type {0} does not implement this PolicyScenario: {1}", GetType().FullName, definition.Scenario);
			return false;
		}
		if (definition.Scenario == PolicyScenario.Hold)
		{
			if (rule != null)
			{
				IEnumerable<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> source = rule.Actions.Where((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action a) => a is HoldAction);
				if (source.Count() > 1)
				{
					throw new ComplianceTaskPermanentException(string.Format(CultureInfo.InvariantCulture, "Rule {0} has too many actions for a binding whose Scenario is Hold.  Number of actions: {1}", new object[2]
					{
						rule.Name,
						source.Count()
					}), UnifiedPolicyErrorCode.InternalError);
				}
				HoldAction holdAction = (HoldAction)source.FirstOrDefault();
				int num = 0;
				if (holdAction != null)
				{
					num = holdAction.HoldDurationDays;
				}
				if (!(rule.Condition is QueryPredicate queryPredicate))
				{
					throw new ComplianceTaskPermanentException(string.Format(CultureInfo.InvariantCulture, "Rule {0} has Hold action but contains no Query Predicate. ", new object[1] { rule.Name }), UnifiedPolicyErrorCode.InternalError);
				}
				string text = KqlHelpers.GenerateKqlQuery(queryPredicate, SPComplianceUtility.CommonQueryParameterToSharePointQueryParameterMapping);
				ULS.SendTraceTag(6652480u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Site={1};Web={2}. Adding hold: {3}, query: {4}, holdInDays: {5}.", containerId.TenantId, containerId.SiteId, containerId.WebId, definition.Identity, text, num);
				PlaceOnHold(parentSite.holdSettings, definition.Identity, text, CommonUtilities.GetServerRelativeUrlFromFullUrl(Web.Url), num);
				return false;
			}
			throw new ComplianceTaskPermanentException("Rule blob could not be parsed", UnifiedPolicyErrorCode.InternalError);
		}
		ULS.SendTraceTag(4773572u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "There is a new PolicyScenario value, but this code has not been updated to use or ignore it.  PolicyScenario: {0}", definition.Scenario);
		return false;
	}

	public override bool HasPolicy(Guid policyId, PolicyScenario scenario)
	{
		if (scenario == PolicyScenario.Hold)
		{
			return parentSite.holdSettings.GetPolicyHold(policyId) != null;
		}
		ULS.SendTraceTag(6358432u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "This type {0} does not implement this PolicyScenario: {1} for HasPolicy method", GetType().FullName, scenario);
		return false;
	}

	public override bool RemovePolicy(Guid id, PolicyScenario scenario, PolicyRule originalRule = null)
	{
		if (id.Equals(Guid.Empty))
		{
			throw new ArgumentException("The policy id cannot be empty.");
		}
		switch (scenario)
		{
		case PolicyScenario.Retention:
		case PolicyScenario.Dlp:
		case PolicyScenario.DeviceSettings:
			ULS.SendTraceTag(4773573u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Monitorable, "This type {0} does not implement this PolicyScenario: {1}", GetType().FullName, scenario);
			return false;
		case PolicyScenario.Hold:
			ULS.SendTraceTag(6652481u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Tenant={0};Site={1};Web={2}. Removing hold: {3}.", containerId.TenantId, containerId.SiteId, containerId.WebId, id);
			RemoveHold(parentSite.holdSettings, id);
			return false;
		default:
			ULS.SendTraceTag(4773574u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "There is a new PolicyScenario value, but this code has not been updated to use or ignore it.  PolicyScenario: {0}", scenario);
			return false;
		}
	}

	private void Initialize(SPSiteComplianceItemContainer parentSite, SPWeb spWeb, ContentIterator contentIterator)
	{
		this.parentSite = parentSite;
		this.spWeb = spWeb;
		containerId = SPContainerId.CreateFromWeb(spWeb);
		isOnHold = parentSite.holdSettings != null && parentSite.holdSettings.IsOnHold(spWeb.ServerRelativeUrl);
		base.ContentIterator = contentIterator;
	}

	private static void PlaceOnHold(HoldSettings holdSettings, Guid holdIdToUse, string query, string serverRelativeUrl, int holdDurationInDays)
	{
		if (holdSettings == null)
		{
			throw new ArgumentNullException("holdSettings");
		}
		if (Guid.Empty.Equals(holdIdToUse))
		{
			throw new ArgumentException("The holdIdToUse cannot be empty.");
		}
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		if (serverRelativeUrl == null)
		{
			throw new ArgumentNullException("serverRelativeUrl");
		}
		string errorMessage = string.Empty;
		HoldStatus holdStatus = HoldStatus.Failure;
		HoldInfo holdInfo = holdSettings.GetPolicyHold(holdIdToUse);
		if (holdInfo != null)
		{
			holdSettings.PopulateHoldQueryInfo(holdInfo);
			if (!string.Equals(holdInfo.Query, query, StringComparison.Ordinal) || holdDurationInDays != holdInfo.ItemHoldPeriod)
			{
				holdInfo.Query = query;
				holdInfo.Action = DiscoveryActionType.UpdateHold;
				holdInfo.ItemHoldPeriod = holdDurationInDays;
				holdInfo.ItemHoldPeriodType = HoldPeriodType.Day;
				holdInfo.ItemHoldPeriodSourceColumn = HoldPeriodSourceColumn.Modified;
				holdStatus = holdSettings.UpdateHold(holdInfo, out errorMessage);
			}
		}
		else
		{
			holdInfo = new HoldInfo();
			holdInfo.Action = DiscoveryActionType.CreateHold;
			holdInfo.CaseId = HoldInfo.POLICY_BASED_HOLD_CASE_ID;
			holdInfo.Culture = CultureInfo.InvariantCulture;
			holdInfo.HoldAddedDate = DateTime.UtcNow;
			holdInfo.HoldId = holdIdToUse;
			holdInfo.Query = query;
			holdInfo.ServerRelativeUrl = serverRelativeUrl;
			holdInfo.Origin = HoldOrigin.Policy;
			holdInfo.ItemHoldPeriod = holdDurationInDays;
			holdInfo.ItemHoldPeriodType = HoldPeriodType.Day;
			holdInfo.ItemHoldPeriodSourceColumn = HoldPeriodSourceColumn.Modified;
			holdStatus = holdSettings.AddHold(holdInfo, out errorMessage);
		}
		switch (holdStatus)
		{
		case HoldStatus.Success:
			try
			{
				holdSettings.Update();
				ULS.SendTraceTag(4773575u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully added a hold.  Hold added: {0}", holdInfo.ToString());
				break;
			}
			catch (UnauthorizedAccessException innerException)
			{
				ULS.SendTraceTag(5874459u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add or update a policy-based hold as the site was not writeable. Hold: {0}", holdInfo.ToString());
				throw new ComplianceTaskPermanentException("Site is readonly or not accessible", innerException, UnifiedPolicyErrorCode.SiteInReadonlyOrNotAccessible);
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode == -2130245277)
				{
					ULS.SendTraceTag(5874460u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add or update a policy-based hold as the site was out of quota. Hold: {0}", holdInfo.ToString());
					throw new ComplianceTaskPermanentException("Site is out of quota", ex, UnifiedPolicyErrorCode.SiteOutOfQuota);
				}
				ULS.SendTraceTag(5874461u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add or update a policy-based hold as the site threw an unknown exception. Hold: {0}", holdInfo.ToString());
				throw;
			}
		case HoldStatus.Failure:
			ULS.SendTraceTag(4773576u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add a policy-based hold, which happens if the hold already exists.  Hold: {1}. Error message: {0}", errorMessage, holdInfo.ToString());
			break;
		default:
			ULS.SendTraceTag(4773577u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Unexpected status '{0}' returned while attempting to add a policy-based hold.  Hold: {2}. Error message: {1}", holdStatus, errorMessage, holdInfo.ToString());
			break;
		}
	}

	private static void PlaceOnHold(HoldSettings holdSettings, HoldInfo hold, Guid holdIdToUse, string query, string serverRelativeUrl, int holdDurationInDays)
	{
		if (holdSettings == null)
		{
			throw new ArgumentNullException("holdSettings");
		}
		if (query == null)
		{
			throw new ArgumentNullException("query");
		}
		if (serverRelativeUrl == null)
		{
			throw new ArgumentNullException("serverRelativeUrl");
		}
		string errorMessage = string.Empty;
		HoldStatus holdStatus = HoldStatus.Failure;
		if (hold != null)
		{
			holdSettings.PopulateHoldQueryInfo(hold);
			if (!string.Equals(hold.Query, query, StringComparison.Ordinal) || holdDurationInDays != hold.ItemHoldPeriod)
			{
				hold.Query = query;
				hold.Action = DiscoveryActionType.UpdateHold;
				hold.ItemHoldPeriod = holdDurationInDays;
				hold.ItemHoldPeriodType = HoldPeriodType.Day;
				hold.ItemHoldPeriodSourceColumn = HoldPeriodSourceColumn.Modified;
				holdStatus = holdSettings.UpdateHold(hold, out errorMessage);
			}
		}
		else
		{
			hold = new HoldInfo();
			hold.Action = DiscoveryActionType.CreateHold;
			hold.CaseId = HoldInfo.POLICY_BASED_HOLD_CASE_ID;
			hold.Culture = CultureInfo.InvariantCulture;
			hold.HoldAddedDate = DateTime.UtcNow;
			hold.HoldId = holdIdToUse;
			hold.Query = query;
			hold.ServerRelativeUrl = serverRelativeUrl;
			hold.Origin = HoldOrigin.Policy;
			hold.ItemHoldPeriod = holdDurationInDays;
			hold.ItemHoldPeriodType = HoldPeriodType.Day;
			hold.ItemHoldPeriodSourceColumn = HoldPeriodSourceColumn.Modified;
			holdStatus = holdSettings.AddHold(hold, out errorMessage);
		}
		switch (holdStatus)
		{
		case HoldStatus.Success:
			try
			{
				holdSettings.Update();
				ULS.SendTraceTag(6559306u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully added a hold.  Hold added: {0}", hold.ToString());
				break;
			}
			catch (UnauthorizedAccessException innerException)
			{
				ULS.SendTraceTag(6559307u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add or update a policy-based hold as the site was not writeable");
				throw new ComplianceTaskPermanentException("Site is readonly or not accessible", innerException, UnifiedPolicyErrorCode.SiteInReadonlyOrNotAccessible);
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode == -2130245277)
				{
					ULS.SendTraceTag(6559308u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Failed to add or update a policy-based hold as the site was out of quota");
					throw new ComplianceTaskPermanentException("Site is out of quota", ex, UnifiedPolicyErrorCode.SiteOutOfQuota);
				}
				ULS.SendTraceTag(6559309u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Failed to add or update a policy-based hold as the site threw an unknown exception");
				throw;
			}
		case HoldStatus.Failure:
			ULS.SendTraceTag(6559310u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to add a policy-based hold, which happens if the hold already exists.  Error message: {0}", errorMessage);
			break;
		default:
			ULS.SendTraceTag(6559311u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Unexpected status '{0}' returned while attempting to add a policy-based hold.  Error message: {1}", holdStatus, errorMessage);
			break;
		}
	}

	private static void RemoveHold(HoldSettings holdSettings, Guid associatedId)
	{
		if (holdSettings == null)
		{
			throw new ArgumentNullException("holdSettings");
		}
		if (Guid.Empty.Equals(associatedId))
		{
			throw new ArgumentException("The associatedId cannot be empty.");
		}
		HoldInfo policyHold = holdSettings.GetPolicyHold(associatedId);
		if (policyHold == null)
		{
			return;
		}
		string errorMessage;
		HoldStatus holdStatus = holdSettings.ReleaseHold(policyHold, out errorMessage);
		switch (holdStatus)
		{
		case HoldStatus.Success:
			ULS.SendTraceTag(4773578u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Successfully deleted a hold.  Hold deleted: {0}", policyHold.ToString());
			break;
		case HoldStatus.Failure:
			ULS.SendTraceTag(4773579u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Failed in an attempt to delete a policy-based hold because the hold doesn't exist.  Error message: {0}", errorMessage);
			break;
		default:
			ULS.SendTraceTag(4773580u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Unexpected status '{0}' returned while attempting to delete a policy-based hold.  Error message: {1}; Hold to delete: {2}", holdStatus, errorMessage, policyHold.ToString());
			break;
		}
		try
		{
			holdSettings.Update();
		}
		catch (UnauthorizedAccessException innerException)
		{
			ULS.SendTraceTag(6652482u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to release or update a policy-based hold as the site was not writeable. HoldId: {0}", associatedId);
			throw new ComplianceTaskPermanentException("Site is readonly or not accessible", innerException, UnifiedPolicyErrorCode.SiteInReadonlyOrNotAccessible);
		}
		catch (SPException ex)
		{
			if (ex.ErrorCode == -2130245277)
			{
				ULS.SendTraceTag(6652483u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to release or update a policy-based hold as the site was out of quota. HoldId: {0}", associatedId);
				throw new ComplianceTaskPermanentException("Site is out of quota", ex, UnifiedPolicyErrorCode.SiteOutOfQuota);
			}
			ULS.SendTraceTag(6652484u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Failed to release or update a policy-based hold as the site threw an unknown exception. HoldId: {0}", associatedId);
			throw;
		}
	}

	private static Dictionary<Guid, HoldInfo> GetAllPolicyHolds(HoldSettings holdSettings)
	{
		Dictionary<Guid, HoldInfo> dictionary = new Dictionary<Guid, HoldInfo>();
		List<HoldInfo> list = holdSettings.GetAllHolds().FindAll((HoldInfo hold) => hold.Origin == HoldOrigin.Policy);
		foreach (HoldInfo item in list)
		{
			dictionary.Add(item.HoldId, item);
		}
		return dictionary;
	}
}
