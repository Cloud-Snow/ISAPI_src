using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Office.CompliancePolicy.Classification;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.CompliancePolicy.SharePoint.Internal;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPPolicyStoreProxy : IDisposable
{
	private SPWeb web;

	private string policyStoreUrl;

	public string PolicyStoreUrl => policyStoreUrl;

	public SPPolicyStoreProxy(SPWeb web)
		: this(web, SPComplianceUtility.GetPolicyCenterUrl(web))
	{
	}

	internal SPPolicyStoreProxy(SPWeb web, string policyStoreUrl)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		this.web = web;
		this.policyStoreUrl = policyStoreUrl;
	}

	public PolicyDefinitionConfig GetPolicyDefinition(Guid policyDefinitionId, bool throwIfNull = true)
	{
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetPolicyDefinition(policyDefinitionId, throwIfNull));
	}

	public SPPolicyRule GetPolicyRule(Guid policyRuleId, bool throwIfNull = true)
	{
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetPolicyRule(policyRuleId, throwIfNull));
	}

	public List<SPPolicyRule> GetPolicyRules(Guid policyDefinitionId)
	{
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetPolicyRules(policyDefinitionId));
	}

	public PolicyBindingConfig GetPolicyBinding(Guid policyBindingId, bool throwIfNull = true)
	{
		PolicyBindingConfig policyBindingConfig = ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetPolicyBinding(policyBindingId, throwIfNull));
		if (policyBindingConfig != null)
		{
			DoSecurityCheck(policyBindingConfig.Scope.ImmutableIdentity);
		}
		return policyBindingConfig;
	}

	public static SPPolicyBinding CreatePolicyBinding()
	{
		return new SPPolicyBinding();
	}

	public void UpdatePolicyBinding(SPPolicyBinding policyBinding)
	{
		if (policyBinding == null)
		{
			throw new ArgumentNullException("policyBinding");
		}
		DoSecurityCheck(policyBinding.Scope);
		ExecuteOnPolicyStore(readOnly: false, delegate(SPPolicyStore policyStore)
		{
			if (policyBinding.ObjectState != ChangeType.Add)
			{
				SPPolicyBinding sPPolicyBinding = policyStore.GetPolicyBinding(policyBinding.Identity) as SPPolicyBinding;
				DoSecurityCheck(sPPolicyBinding.Scope);
			}
			policyStore.UpdatePolicyBinding(policyBinding);
		});
	}

	public void DeletePolicyBinding(Guid policyBindingId)
	{
		ExecuteOnPolicyStore(readOnly: false, delegate(SPPolicyStore policyStore)
		{
			SPPolicyBinding sPPolicyBinding = policyStore.GetPolicyBinding(policyBindingId) as SPPolicyBinding;
			DoSecurityCheck(sPPolicyBinding.Scope);
			policyStore.DeletePolicyBinding(policyBindingId);
		});
	}

	public PolicyBindingConfig GetEffectiveRetentionBinding(ComplianceItemContainer container)
	{
		if (container == null)
		{
			throw new ArgumentNullException("container");
		}
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetEffectiveRetentionBinding(container));
	}

	public PolicyAssociationConfig GetPolicyAssociation(Guid policyAssociationId)
	{
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetPolicyAssociation(policyAssociationId));
	}

	public PolicyAssociationConfig GetAssociationForContainerOrTemplate(ComplianceItemContainer container)
	{
		if (container == null)
		{
			throw new ArgumentNullException("container");
		}
		return ExecuteOnPolicyStore(readOnly: true, (SPPolicyStore policyStore) => policyStore.GetAssociationForContainerOrTemplate(container));
	}

	public static SPPolicyTipOverrideResult OverridePolicyTip(string itemUrl, SPPolicyTipOverrideUserAction userAction, string justification, string[] rules)
	{
		ULS.SendTraceTag(7608409u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "OverridePolicyTip start. userAction: {0}", userAction);
		if (string.IsNullOrWhiteSpace(itemUrl))
		{
			throw new ArgumentNullException("itemUrl");
		}
		if (rules == null || !rules.Any())
		{
			throw new ArgumentException("rules is null or empty");
		}
		IEnumerable<Guid> ruleIds = rules.Select((string p) => Guid.Parse(p));
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			throw new NotSupportedException("Only web callers are supported!");
		}
		SPWeb sPWeb = SPContext.Current.Web;
		SPListItem listItem = sPWeb.GetListItem(itemUrl);
		if (listItem == null)
		{
			throw new SPException("item not found under the context web!");
		}
		DlpOverrideHelper.DlpOverrideResult overrideResult = new SPPolicyStoreProxy(sPWeb).SetComplianceItemUserAction(listItem, ConvertToUpeUserAction(userAction), justification, ruleIds);
		return ConvertToSPOverrideResult(overrideResult);
	}

	public static SPPolicyEvaluationInfo GetPolicyEvaluationInfo(string itemUrl, SPPolicyScenario policyScenario, SPPolicyEvaluationInfoEnums infos)
	{
		ULS.SendTraceTag(7406867u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "GetPolicyEvaluationInfo start. Requested info: {0}", infos);
		if (string.IsNullOrWhiteSpace(itemUrl))
		{
			throw new ArgumentNullException("itemUrl");
		}
		if (policyScenario != SPPolicyScenario.Dlp)
		{
			throw new NotSupportedException(string.Concat(policyScenario, " is not supported!"));
		}
		if (SPContext.Current == null || SPContext.Current.Web == null)
		{
			throw new NotSupportedException("Only web callers are supported!");
		}
		SPWeb sPWeb = SPContext.Current.Web;
		string policyCenterUrl = SPComplianceUtility.GetPolicyCenterUrl(sPWeb);
		CheckPolicyStoreUrl(policyCenterUrl);
		SPListItem listItem = sPWeb.GetListItem(itemUrl);
		if (listItem == null)
		{
			throw new SPException("item not found under the context web!");
		}
		SPPolicyEvaluationInfo sPPolicyEvaluationInfo = new SPPolicyEvaluationInfo();
		if ((infos & SPPolicyEvaluationInfoEnums.DlpAccessScope) == SPPolicyEvaluationInfoEnums.DlpAccessScope)
		{
			sPPolicyEvaluationInfo.DlpAccessScope = GetAccessScopeForItem(listItem, sPWeb);
		}
		if ((infos & SPPolicyEvaluationInfoEnums.ApplicablePolicies) == SPPolicyEvaluationInfoEnums.ApplicablePolicies)
		{
			sPPolicyEvaluationInfo.ApplicablePolicies = GetApplicablePolicyIdsForItem(listItem, policyCenterUrl, policyScenario);
		}
		if ((infos & SPPolicyEvaluationInfoEnums.OverriddenRules) == SPPolicyEvaluationInfoEnums.OverriddenRules)
		{
			sPPolicyEvaluationInfo.OverriddenRules = GetOverriddenRulesForItem(listItem, policyCenterUrl);
		}
		ULS.SendTraceTag(7406868u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "GetPolicyEvaluationInfo successful");
		return sPPolicyEvaluationInfo;
	}

	internal SPDlpPolicyTip GetComplianceItemPolicyTip(SPListItem item)
	{
		CheckPolicyStoreUrl();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (!item.DoesUserHavePermissions(SPBasePermissions.ViewListItems))
		{
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InsufficientUserPermissionsForItem));
		}
		SPDlpPolicyTip policyTipInfo = null;
		ComplianceItem complianceItem = null;
		IList<PolicyRule> matchedRules = null;
		ExecutionLog logger = new SPExecutionLog();
		string tenantId = string.Empty;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(policyStoreUrl, SPUserToken.SystemAccount);
				Guid? msoTenantId = SPComplianceUtility.GetMsoTenantId(sPSite);
				if (msoTenantId.HasValue)
				{
					tenantId = msoTenantId.Value.ToString();
				}
				else
				{
					logger.LogOneEntry(TaggingUtilities.ReserveTag(9185420u), "GetComplianceItemPolicyTip", string.Empty, string.Empty, ExecutionLog.EventType.Information, "no tenant id", string.Format(CultureInfo.InvariantCulture, "No tenant id available when processing item {0} in web {1} and site {2}", new object[3]
					{
						item.UniqueId,
						item.Web.ID,
						item.Web.Site.ID
					}), null);
				}
				if (LoadItemAndMatchedRules(item, sPSite, logger, tenantId, out complianceItem, out matchedRules))
				{
					Uri complianceUrl = null;
					using (SPPolicyStore sPPolicyStore = new SPPolicyStore(sPSite.RootWeb))
					{
						complianceUrl = sPPolicyStore.ComplianceUrl;
					}
					policyTipInfo = ConstructPolicyTipInfo(complianceItem, matchedRules.First(), logger, tenantId, complianceUrl);
				}
			});
			return policyTipInfo;
		}
		catch (SyncAgentExceptionBase syncAgentExceptionBase)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185421u), "GetComplianceItemPolicyTip", tenantId, string.Empty, ExecutionLog.EventType.Information, "policy loading fails", $"GetComplianceItemPolicyTip for item {item.UniqueId} fails because the policy loading fails", syncAgentExceptionBase);
			throw new SPException(syncAgentExceptionBase.Message, syncAgentExceptionBase);
		}
		catch (PolicyEvaluationExceptionBase policyEvaluationExceptionBase)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185422u), "GetComplianceItemPolicyTip", tenantId, string.Empty, ExecutionLog.EventType.Information, "policy evaluation fails", $"GetComplianceItemPolicyTip for item {item.UniqueId} fails because the policy evaluation fails", policyEvaluationExceptionBase);
			throw new SPException(policyEvaluationExceptionBase.Message, policyEvaluationExceptionBase);
		}
		catch (SPException exception)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185423u), "GetComplianceItemPolicyTip", tenantId, string.Empty, ExecutionLog.EventType.Information, "GetComplianceItemPolicyTip fails", $"GetComplianceItemPolicyTip for item {item.UniqueId} fails", exception);
			throw;
		}
	}

	internal DlpOverrideHelper.DlpOverrideResult SetComplianceItemUserAction(SPListItem item, ComplianceItemUserAction userAction, string justification, IEnumerable<Guid> ruleIds = null)
	{
		CheckPolicyStoreUrl();
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (!item.DoesUserHavePermissions(SPBasePermissions.EditListItems))
		{
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InsufficientUserPermissionsForItem));
		}
		ExecutionLog logger = new SPExecutionLog();
		string tenantId = string.Empty;
		ComplianceItem complianceItem = null;
		IList<PolicyRule> matchedRules = null;
		DlpOverrideHelper.DlpOverrideResult result = DlpOverrideHelper.DlpOverrideResult.None;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite policyCenterSite = new SPSite(policyStoreUrl, SPUserToken.SystemAccount);
				Guid? msoTenantId = SPComplianceUtility.GetMsoTenantId(policyCenterSite);
				if (msoTenantId.HasValue)
				{
					tenantId = msoTenantId.Value.ToString();
				}
				else
				{
					logger.LogOneEntry(TaggingUtilities.ReserveTag(9185424u), "SetComplianceItemUserAction", string.Empty, string.Empty, ExecutionLog.EventType.Information, "no tenant id", string.Format(CultureInfo.InvariantCulture, "No tenant id available when processing item {0} in web {1} and site {2}", new object[3]
					{
						item.UniqueId,
						item.Web.ID,
						item.Web.Site.ID
					}), null);
				}
				if (LoadItemAndMatchedRules(item, policyCenterSite, logger, tenantId, out complianceItem, out matchedRules, ruleIds))
				{
					result = DlpOverrideHelper.ReportFalsePositiveAndOverride(matchedRules, complianceItem, userAction, justification, tenantId, logger, new SPPolicyParserFactory(), new SPPolicyEvaluationReporter(), ruleIds != null);
				}
			});
			return result;
		}
		catch (SyncAgentExceptionBase syncAgentExceptionBase)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185425u), "SetComplianceItemUserAction", tenantId, string.Empty, ExecutionLog.EventType.Information, "policy loading fails", $"override for item {item.UniqueId} fails because the policy loading fails", syncAgentExceptionBase);
			throw new SPException(syncAgentExceptionBase.Message, syncAgentExceptionBase);
		}
		catch (PolicyEvaluationExceptionBase policyEvaluationExceptionBase)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185426u), "SetComplianceItemUserAction", tenantId, string.Empty, ExecutionLog.EventType.Information, "policy evaluation fails", $"override for item {item.UniqueId} fails because the policy evaluation fails", policyEvaluationExceptionBase);
			throw new SPException(policyEvaluationExceptionBase.Message, policyEvaluationExceptionBase);
		}
		catch (SPException exception)
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185427u), "SetComplianceItemUserAction", tenantId, string.Empty, ExecutionLog.EventType.Information, "override fails", $"override for item {item.UniqueId} fails", exception);
			throw;
		}
	}

	internal static SPDlpAccessScope GetAccessScopeForItem(SPSecurableObject securableObject, SPWeb web)
	{
		bool flag = false;
		bool flag2 = false;
		using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.BrowseUserInfo))
		{
			AccessInformation accessInformation = AccessInformation.ParseFromSecurableObject(securableObject, web, AccessInformationOptions.None);
			flag = accessInformation.IsSharedWithGuest;
			if (!flag)
			{
				foreach (SPObjectSharingInformationUser user in accessInformation.Users)
				{
					if (user.User.IsShareByEmailGuestUser)
					{
						flag2 = true;
						break;
					}
				}
			}
		}
		if (!flag && !flag2 && !HasAnonymousPerms(securableObject))
		{
			return SPDlpAccessScope.InternalUsersOnly;
		}
		return SPDlpAccessScope.IncludeExternalUsers;
	}

	internal static bool HasAnonymousPerms(SPSecurableObject securableObject)
	{
		SPBasePermissions sPBasePermissions = SPBasePermissions.EmptyMask;
		SPSecurableObject firstUniqueAncestorSecurableObject = securableObject.FirstUniqueAncestorSecurableObject;
		if (firstUniqueAncestorSecurableObject is SPWeb sPWeb)
		{
			sPBasePermissions = sPWeb.AnonymousPermMask64;
		}
		else if (firstUniqueAncestorSecurableObject is SPList sPList)
		{
			sPBasePermissions = sPList.AnonymousPermMask64;
		}
		return (sPBasePermissions & SPBasePermissions.ViewListItems) == SPBasePermissions.ViewListItems;
	}

	public void Dispose()
	{
		GC.SuppressFinalize(this);
	}

	internal static string[] GetOverriddenRulesForItem(SPListItem spListItem, string policyCenterUr)
	{
		ComplianceItem item = new SPListItemComplianceItem(spListItem);
		IEnumerable<Guid> overriddenRules = DlpOverrideHelper.GetOverriddenRules(item);
		return overriddenRules.Select((Guid p) => p.ToString()).ToArray();
	}

	internal static string[] GetApplicablePolicyIdsForItem(SPListItem item, string policyCenterUrl, SPPolicyScenario policyScenario)
	{
		IEnumerable<Guid> source = new List<Guid>();
		SPExecutionLog sPExecutionLog = new SPExecutionLog();
		using (SPSite sPSite = new SPSite(policyCenterUrl, SPUserToken.SystemAccount))
		{
			Guid? msoTenantId = SPComplianceUtility.GetMsoTenantId(sPSite);
			string text = (msoTenantId.HasValue ? msoTenantId.ToString() : null);
			using PolicyConfigProvider crudMgr = new SPPolicyStore(sPSite.RootWeb);
			string siteGroup = SPComplianceUtility.GetSiteGroup(item.Web.WebTemplateId);
			if (siteGroup == null)
			{
				sPExecutionLog.LogOneEntry(TaggingUtilities.ReserveTag(9185428u), "GetApplicablePolicyIdsForItem", text, string.Empty, ExecutionLog.EventType.Information, "web template of this item is not supported by DLP", $"GetApplicablePolicyIdsForItem: web template {item.Web.WebTemplateId} of item {item.UniqueId} of tenant {text} is not supported by DLP", null);
				throw new SPException("Web template of this item is not supported by DLP");
			}
			SPListItemComplianceItem sourceItem = new SPListItemComplianceItem(item, siteGroup);
			SPBindingEvaluator sPBindingEvaluator = new SPBindingEvaluator(crudMgr, policyScenario.ToUpeScenario());
			BindingEvaluationContext context = new BindingEvaluationContext(sourceItem, text, sPExecutionLog);
			source = sPBindingEvaluator.GetApplicablePolicies(context);
		}
		return source.Select((Guid p) => p.ToString()).ToArray();
	}

	internal bool LoadItemAndMatchedRules(SPListItem spListItem, SPSite policyCenterSite, ExecutionLog logger, string tenantId, out ComplianceItem complianceItem, out IList<PolicyRule> matchedRules, IEnumerable<Guid> ruleIds = null)
	{
		complianceItem = null;
		matchedRules = new List<PolicyRule>();
		IList<KeyValuePair<PolicyDefinitionConfig, KeyValuePair<IList<PolicyRule>, IList<PolicyBindingConfig>>>> list = null;
		using (new SPMonitoredScope("SPPolicyStoreProxy:LoadItemAndMatchedRules"))
		{
			ComplianceItemProperties policyTag = null;
			if (spListItem.ParentList.Fields.Contains(IPFieldIds.UnifiedCompliancePolicyProperties))
			{
				string text = spListItem[IPFieldIds.UnifiedCompliancePolicyProperties] as string;
				if (!string.IsNullOrWhiteSpace(text))
				{
					try
					{
						policyTag = ComplianceItemProperties.Deserialize(text);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(8257670u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "UnifiedCompliancePolicyProperties is corrupt. Reset as null.", ex);
					}
				}
			}
			list = DlpOverrideHelper.LoadPolicyConfigurationsForOverrideWorkflow(new SPPolicyStore(policyCenterSite.RootWeb), new RuleParser(new SPPolicyParserFactory()), policyTag, logger, spListItem.UniqueId.ToString(), tenantId, ruleIds);
			if (!list.Any())
			{
				logger.LogOneEntry(TaggingUtilities.ReserveTag(9185429u), "LoadItemAndMatchedRules", tenantId, string.Empty, ExecutionLog.EventType.Information, "no qualified rule", $"Override/ ShowPolicyTip for Item {spListItem.UniqueId} of tenant {tenantId} is skipped because there's no qualified rule", null);
				return false;
			}
		}
		if (ruleIds == null)
		{
			complianceItem = GetComplianceItemBySearch(spListItem, list.SelectMany((KeyValuePair<PolicyDefinitionConfig, KeyValuePair<IList<PolicyRule>, IList<PolicyBindingConfig>>> p) => p.Value.Key), policyCenterSite, logger, tenantId);
			PolicyEvaluationContext policyEvaluationContext = PolicyEvaluationContext.Create(complianceItem);
			policyEvaluationContext.ApplicationMode = PolicyApplicationMode.ExecuteAction;
			policyEvaluationContext.ClassificationStore = new ClassificationRuleStoreImpl();
			matchedRules = DlpOverrideHelper.GetMatchedRules(policyEvaluationContext, list);
		}
		else
		{
			complianceItem = new SPListItemComplianceItem(spListItem);
			matchedRules = list.SelectMany((KeyValuePair<PolicyDefinitionConfig, KeyValuePair<IList<PolicyRule>, IList<PolicyBindingConfig>>> p) => p.Value.Key).ToList();
		}
		if (!matchedRules.Any())
		{
			logger.LogOneEntry(TaggingUtilities.ReserveTag(9185430u), "LoadItemAndMatchedRules", tenantId, string.Empty, ExecutionLog.EventType.Information, "item does not hit any rule", $"Override/ ShowPolicyTip for item {spListItem.UniqueId} of tenant {tenantId} is skipped because it no longer hits any rule", null);
			return false;
		}
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		if (currentUser != null)
		{
			complianceItem.RuleOverrideActionUser = currentUser.Email;
		}
		return true;
	}

	internal static ComplianceItem GetComplianceItemBySearch(SPListItem spListItem, IEnumerable<PolicyRule> rules, SPSite policyCenterSite, ExecutionLog logger, string tenantId, bool throwIfNotFound = true)
	{
		HashSet<string> hashSet = new HashSet<string>(SearchPropertyNames.DefaultProperties);
		ISet<string> metadataNames = new HashSet<string>();
		if (rules.Any())
		{
			foreach (PolicyRule rule in rules)
			{
				hashSet.UnionWith(SPComplianceUtility.ExtractSearchPropertiesFromCondition(rule.Condition, metadataNames));
			}
		}
		ISearchProvider searchEngine = SearchAndProcessUtilities.GetSearchEngine(policyCenterSite);
		SearchParameters searchParameters = new SearchParameters();
		searchParameters.KeywordQuery = string.Concat("UniqueID=\"{", spListItem.UniqueId, "}\"");
		searchParameters.EnableQueryRules = false;
		searchParameters.EnableStemming = false;
		searchParameters.SearchProperties = hashSet;
		searchParameters.PageSize = 1;
		using (new SPMonitoredScope("SPPolicyStoreProxy:GetComplianceItemBySearch"))
		{
			ISearchEnumerator searchEnumerator = searchEngine.PerformSearch(searchParameters, policyCenterSite.RootWeb);
			if (!searchEnumerator.MoveNext())
			{
				if (throwIfNotFound)
				{
					SPException ex = new SPException("Override/ ShowPolicyTip error: item not found");
					logger.LogOneEntry(TaggingUtilities.ReserveTag(9185431u), "GetComplianceItemBySearch", tenantId, string.Empty, ExecutionLog.EventType.Error, "item is not found unexpectedly", $"Override/ ShowPolicyTip error: item {spListItem.UniqueId} of tenant {tenantId} is not found", ex);
					throw ex;
				}
				return null;
			}
			IDictionary<string, object> searchResult = searchEnumerator.Current as IDictionary<string, object>;
			return new SPListItemComplianceItem(spListItem, searchResult, metadataNames);
		}
	}

	internal static SPDlpPolicyTip ConstructPolicyTipInfo(ComplianceItem complianceItem, PolicyRule rule, ExecutionLog logger, string tenantId, Uri complianceUrl)
	{
		IEnumerable<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> effectiveActions = PolicyUtils.GetEffectiveActions(rule);
		NotifyUserAction notifyUserAction = effectiveActions.First((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action action) => action is NotifyUserAction) as NotifyUserAction;
		string appliedActionsText = null;
		if (effectiveActions.Any((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action p) => PolicyUtils.IsRestrictiveAction(p) && complianceItem.ComplianceItemProperties.Rules[rule.ImmutableId].Actions.ContainsKey(p.Name)))
		{
			appliedActionsText = SPGenerateIncidentReportAction.ActionDescription.First().Value;
		}
		PolicyEvaluationContext policyEvaluationContext = PolicyEvaluationContext.Create(complianceItem);
		policyEvaluationContext.ClassificationStore = new ClassificationRuleStoreImpl();
		policyEvaluationContext.CurrentRule = rule;
		string[] matchedConditionDescriptions = SPGenerateIncidentReportAction.GetMatchedConditionsDescriptions(policyEvaluationContext).ToArray();
		SPRuleOverrideOptions overrideOptions = SPComplianceUtility.ConvertToSpOverrideOptions(notifyUserAction.OverrideOption);
		SPDlpPolicyTip sPDlpPolicyTip = new SPDlpPolicyTip();
		sPDlpPolicyTip.GeneralText = notifyUserAction.PolicyTipContent.First().Value;
		sPDlpPolicyTip.OverrideOptions = overrideOptions;
		sPDlpPolicyTip.AppliedActionsText = appliedActionsText;
		sPDlpPolicyTip.ComplianceUrl = complianceUrl;
		sPDlpPolicyTip.LastProcessedTime = complianceItem.ComplianceItemProperties.LastPolicyEvaluatedTimeUtc;
		sPDlpPolicyTip.MatchedConditionDescriptions = matchedConditionDescriptions;
		return sPDlpPolicyTip;
	}

	internal bool DoSecurityCheck(string containerId, bool throwIfFails = true)
	{
		SPContainerId containerId2 = SPComplianceUtility.DeSerializeSPContainerId(containerId);
		return DoSecurityCheck(containerId2, throwIfFails);
	}

	internal bool DoSecurityCheck(SPContainerId containerId, bool throwIfFails = true)
	{
		if (!web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			if (throwIfFails)
			{
				throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_InsufficientUserPermissions));
			}
			return false;
		}
		if ((containerId.SiteId == Guid.Empty || web.Site.ID == containerId.SiteId || web.Site.Url == containerId.SiteUrl.ToString()) && (containerId.WebId == Guid.Empty || web.ID == containerId.WebId))
		{
			return true;
		}
		if (throwIfFails)
		{
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_ScopeNotPermitted));
		}
		return false;
	}

	internal void CheckPolicyStoreUrl()
	{
		CheckPolicyStoreUrl(policyStoreUrl);
	}

	internal static void CheckPolicyStoreUrl(string policyCenterUrl)
	{
		if (string.IsNullOrEmpty(policyCenterUrl))
		{
			throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.SiteLevelPolicy_PolicyStoreUrlNull));
		}
	}

	internal static ComplianceItemUserAction ConvertToUpeUserAction(SPPolicyTipOverrideUserAction spUserAction)
	{
		return spUserAction switch
		{
			SPPolicyTipOverrideUserAction.Override => ComplianceItemUserAction.Override, 
			SPPolicyTipOverrideUserAction.ReportFalsePositive => ComplianceItemUserAction.ReportFalsePositive, 
			SPPolicyTipOverrideUserAction.ReportFalsePositiveAndOverride => ComplianceItemUserAction.ReportFalsePositiveAndOverride, 
			_ => throw new NotSupportedException(string.Concat(spUserAction, " is not supported for user action!")), 
		};
	}

	internal static SPPolicyTipOverrideResult ConvertToSPOverrideResult(DlpOverrideHelper.DlpOverrideResult overrideResult)
	{
		return overrideResult switch
		{
			DlpOverrideHelper.DlpOverrideResult.None => SPPolicyTipOverrideResult.None, 
			DlpOverrideHelper.DlpOverrideResult.FalsePositiveReported => SPPolicyTipOverrideResult.FalsePositiveReported, 
			DlpOverrideHelper.DlpOverrideResult.Overridden => SPPolicyTipOverrideResult.Overridden, 
			DlpOverrideHelper.DlpOverrideResult.FalsePositiveReportedAndOverridden => SPPolicyTipOverrideResult.FalsePositiveReportedAndOverridden, 
			_ => throw new NotSupportedException(string.Concat(overrideResult, " is not supported for override result!")), 
		};
	}

	private T ExecuteOnPolicyStore<T>(bool readOnly, Func<SPPolicyStore, T> action) where T : class
	{
		T result = null;
		ExecuteOnPolicyStore(readOnly, delegate(SPPolicyStore policyStore)
		{
			result = action(policyStore);
		});
		return result;
	}

	private void ExecuteOnPolicyStore(bool readOnly, Action<SPPolicyStore> action)
	{
		CheckPolicyStoreUrl();
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(policyStoreUrl, SPUserToken.SystemAccount);
			using SPWeb sPWeb = sPSite.OpenWeb();
			if (sPWeb == null)
			{
				ULS.SendTraceTag(9049750u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "ExecuteOnPolicyStore: Policy center root web not available.");
				throw new InvalidOperationException("Policy center root web not available.");
			}
			using SPPolicyStore obj = new SPPolicyStore(sPWeb);
			if (!readOnly)
			{
				sPSite.AllowUnsafeUpdates = true;
				sPSite.RootWeb.AllowUnsafeUpdates = true;
			}
			action(obj);
		});
	}
}
