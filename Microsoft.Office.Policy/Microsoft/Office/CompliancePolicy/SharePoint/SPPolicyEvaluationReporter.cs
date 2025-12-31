using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using Microsoft.Office.Audit.Schema.SLAPI.Compliance;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.JsonUtilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPPolicyEvaluationReporter : IPolicyEvaluationReporter, IAuditor
{
	private const string TimeFormat = "yyyy-MM-ddTHH:mm:ss.fffZ";

	private PolicyEvaluationContext evaluationContext;

	private string lastSeenTenantId;

	private string msoTenantId;

	public PolicyEvaluationContext EvaluationContext
	{
		get
		{
			return evaluationContext;
		}
		set
		{
			if (value == null)
			{
				throw new ArgumentNullException("EvaluationContext");
			}
			evaluationContext = value;
		}
	}

	public bool LogOneEntry()
	{
		if (EvaluationContext == null)
		{
			SPExecutionLog sPExecutionLog = new SPExecutionLog();
			sPExecutionLog.LogOneEntry(TaggingUtilities.ReserveTag(9185419u), "UPE", Guid.Empty.ToString(), string.Empty, ExecutionLog.EventType.Error, string.Empty, "The EvaluationContext is not set.  This is an error because the EvaluationContext contains the information necessary to write a reporting entry.", null);
			return false;
		}
		try
		{
			PolicyRule currentRule = EvaluationContext.CurrentRule;
			if (currentRule == null)
			{
				throw new InvalidOperationException("this.EvaluationContext did not have a CurrentRule.");
			}
			string text = PolicyUtils.GetSingleValueRuleTagValue(currentRule, "policyId");
			if (text == null)
			{
				EvaluationContext.TraceAndLogError(null, "No policyId associated with the current rule in the evaluation context.  Using the empty string for the policy ID for the purposes of reporting.  Current rule ID: {0}", currentRule.ImmutableId);
				text = string.Empty;
			}
			if (!(EvaluationContext.SourceItem is SPListItemComplianceItem { ListItem: var listItem } sPListItemComplianceItem))
			{
				throw new InvalidOperationException("this.EvaluationContext.SourceItem was not set or was not an SPListItemComplianceItem.");
			}
			if (listItem == null)
			{
				throw new InvalidOperationException("this.EvaluationContext.SourceItem.listItem was not set.");
			}
			SPWeb web = listItem.Web;
			if (web == null)
			{
				throw new InvalidOperationException("this.EvaluationContext.SourceItem.listItem.Web was not set.");
			}
			SPSite site = web.Site;
			if (site == null)
			{
				throw new InvalidOperationException("this.EvaluationContext.SourceItem.listItem.Web.Site was not set.");
			}
			long fileSize = 0L;
			if (listItem.File == null)
			{
				EvaluationContext.TraceAndLogVerbose("this.EvaluationContext.SourceItem.listItem.File was not set.  This is expected in cases where the item is not a file (such as a blog entry).  We will assume the size is zero.");
			}
			else
			{
				fileSize = listItem.File.Length;
			}
			if (lastSeenTenantId != EvaluationContext.TenantId)
			{
				lastSeenTenantId = EvaluationContext.TenantId;
				msoTenantId = SPComplianceUtility.GetMsoTenantIdFromSiteSubscription(site);
			}
			string workload = (string.Equals(EvaluationContext.SourceItem.WorkloadIdentifier, "SharePoint") ? "SPO" : "ODB");
			string[] array = null;
			string[] array2 = null;
			if (!EvaluationContext.RulesEvaluationHistory.History.Any())
			{
				EvaluationContext.TraceAndLogInformation("There were no action results.  This situation might occur when we are either retrying actions or retrying reporting.  We will report all actions for the rule, but this may result in double-reporting.");
				array = ActionsToActionNames(currentRule.Actions);
			}
			else
			{
				IList<ActionExecutionResult> actions = EvaluationContext.RulesEvaluationHistory.History.First((RuleEvaluationResult p) => p.RuleId == currentRule.ImmutableId).Actions;
				IList<ActionExecutionResult> list = new List<ActionExecutionResult>();
				IList<ActionExecutionResult> list2 = new List<ActionExecutionResult>();
				foreach (ActionExecutionResult item in actions)
				{
					if (item.IsExecute)
					{
						list.Add(item);
					}
					else
					{
						list2.Add(item);
					}
				}
				if (list.Count > 0)
				{
					array = ActionsToActionNames(list);
				}
				if (list2.Count > 0)
				{
					array2 = ActionsToActionNames(list2);
				}
			}
			string internalDataString = CreateInternalDataString();
			if (array != null)
			{
				ComplianceDLPSharePointAuditRecord auditRecord = new ComplianceDLPSharePointAuditRecord();
				string categoryIdentifiersString = CreateCategoryIdentifiersString(msoTenantId, workload, web.Site.SiteId.ToString(), listItem.UniqueId.ToString(), "DLPRuleMatch", auditRecord);
				string customDataString = CreateCustomDataString(text, currentRule, array, fileSize, sPListItemComplianceItem, listItem, web, auditRecord);
				WriteSlapiLog(categoryIdentifiersString, customDataString, internalDataString);
				WriteUnifiedAuditRecord(auditRecord);
				EvaluationContext.TraceAndLogInformation("SPPolicyEvaluationReporter::LogOneEntry: Performed-action reporting entry written.");
			}
			if (array2 != null)
			{
				ComplianceDLPSharePointAuditRecord auditRecord2 = new ComplianceDLPSharePointAuditRecord();
				string categoryIdentifiersString2 = CreateCategoryIdentifiersString(msoTenantId, workload, web.Site.SiteId.ToString(), listItem.UniqueId.ToString(), "DLPRuleUndo", auditRecord2);
				string customDataString2 = CreateCustomDataString(text, currentRule, array2, fileSize, sPListItemComplianceItem, listItem, web, auditRecord2);
				WriteSlapiLog(categoryIdentifiersString2, customDataString2, internalDataString);
				WriteUnifiedAuditRecord(auditRecord2);
				EvaluationContext.TraceAndLogInformation("SPPolicyEvaluationReporter::LogOneEntry: Undone-action reporting entry written.");
			}
			if (array == null && array2 == null)
			{
				EvaluationContext.TraceAndLogError(null, "There were no actions associated with this rule in the evaluation history, even though there is an evaluation history.  Rule ID: {0}, item ID: {1}", currentRule.ImmutableId, listItem.UniqueId);
				return false;
			}
			return true;
		}
		catch (ThreadAbortException)
		{
			return false;
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			EvaluationContext.TraceAndLogError(ex3, string.Empty);
			return false;
		}
	}

	private static void WriteSlapiLog(string categoryIdentifiersString, string customDataString, string internalDataString)
	{
		if (SPGlobal.IsSPO)
		{
			DLPPolicyLog usageEvent = CreateLogEntry(categoryIdentifiersString, customDataString, internalDataString);
			SPSimpleUsageEventLog.WriteLog(usageEvent);
		}
	}

	private static void WriteUnifiedAuditRecord(ComplianceDLPSharePointAuditRecord auditRecord)
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.IPDlpUnifiedAudit))
		{
			auditRecord.UpdateProperties();
			SPAuditLog.WriteBaseAuditRecord(auditRecord);
		}
	}

	internal string[] ActionsToActionNames(IList<ActionExecutionResult> actions)
	{
		string[] array = new string[actions.Count];
		for (int i = 0; i < array.Length; i++)
		{
			array[i] = actions[i].Name;
		}
		return array;
	}

	internal string[] ActionsToActionNames(IList<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> actions)
	{
		string[] array = new string[actions.Count];
		for (int i = 0; i < array.Length; i++)
		{
			array[i] = actions[i].Name;
		}
		return array;
	}

	internal string CreateCustomDataString(string policyId, PolicyRule rule, string[] actions, long fileSize, SPListItemComplianceItem policyItem, SPListItem listItem, SPWeb web, ComplianceDLPSharePointAuditRecord auditRecord)
	{
		string[] array = GenerateClassificationArray(EvaluationContext.SourceItem.ClassificationDiscovered, rule);
		bool value = policyItem.AccessScope.HasFlag(AccessScope.IncludeExternalUsers);
		Guid immutableId = rule.ImmutableId;
		string text = rule.ReportSeverityLevel.ToString();
		string text2 = TranslateRuleMode(rule.Mode);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DlpId", policyId);
		dictionary.Add("RuleId", immutableId.ToString());
		dictionary.Add("SensitiveType", array);
		dictionary.Add("Action", actions);
		dictionary.Add("Sev", text);
		dictionary.Add("IsViewableByExternalUsers", value.ToString(CultureInfo.InvariantCulture).ToLowerInvariant());
		dictionary.Add("Mode", text2);
		Dictionary<string, object> dictionary2 = dictionary;
		if (Guid.TryParse(policyId, out var result))
		{
			auditRecord.PolicyId = result;
		}
		else
		{
			ULS.SendTraceTag(8704086u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Malformed PolicyId: {0}", policyId);
		}
		auditRecord.RuleId = result;
		auditRecord.SensitiveTypes = new List<string>(array);
		auditRecord.Actions = new List<string>(actions);
		auditRecord.Severity = text;
		auditRecord.IsViewableByExternalUsers = value;
		auditRecord.RuleMode = text2;
		PopulateOverrideAction(dictionary2, policyItem.RuleOverrideAction, EvaluationContext, auditRecord);
		auditRecord.ItemCreationTime = EvaluationContext.SourceItem.WhenCreatedUtc;
		dictionary2.Add("CreateTime", EvaluationContext.SourceItem.WhenCreatedUtc.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture));
		auditRecord.ItemLastModifiedTime = EvaluationContext.SourceItem.WhenLastModifiedUtc;
		dictionary2.Add("LastModifiedTime", EvaluationContext.SourceItem.WhenLastModifiedUtc.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture));
		auditRecord.FileSize = fileSize;
		dictionary2.Add("FileSize", fileSize);
		auditRecord.FileName = listItem.Name;
		dictionary2.Add("<FileName>", listItem.Name);
		string value2 = (auditRecord.FilePathUrl = web.GetFullUrlFromUrl(listItem.Url).AbsoluteUri);
		dictionary2.Add("<FilePathUrl>", value2);
		auditRecord.ItemLastModifiedBy = policyItem.LastModifier;
		dictionary2.Add("<LastModifiedBy>", policyItem.LastModifier);
		if (policyItem.RuleOverrideJustificationText != null)
		{
			dictionary2.Add("<OverrideReason>", policyItem.RuleOverrideJustificationText);
			auditRecord.OverrideReason = policyItem.RuleOverrideJustificationText;
		}
		if (policyItem.RuleOverrideActionUser != null)
		{
			dictionary2.Add("<From>", policyItem.RuleOverrideActionUser);
			auditRecord.OverrideBy = policyItem.RuleOverrideActionUser;
		}
		auditRecord.FileOwner = EvaluationContext.SourceItem.Creator;
		dictionary2.Add("<Owner>", EvaluationContext.SourceItem.Creator);
		return new Serializer().SerializeToJson(dictionary2);
	}

	internal static void PopulateOverrideAction(Dictionary<string, object> customData, ComplianceItemUserAction? ruleOverrideAction, PolicyEvaluationContext logHolder, ComplianceDLPSharePointAuditRecord auditRecord)
	{
		if (ruleOverrideAction.HasValue)
		{
			string text;
			switch (ruleOverrideAction)
			{
			case ComplianceItemUserAction.Override:
				text = "Overrides";
				break;
			case ComplianceItemUserAction.ReportFalsePositive:
			case ComplianceItemUserAction.ReportFalsePositiveAndOverride:
				text = "FalsePositives";
				break;
			default:
				text = string.Empty;
				break;
			}
			if (!string.IsNullOrEmpty(text))
			{
				customData.Add("OverrideType", text);
				auditRecord.OverrideType = text;
			}
			else
			{
				logHolder.TraceAndLogError(null, "Unknown value for RuleOverrideAction on the SPListItemComplianceItem object.  Maybe the enumeration was updated without updating this part of the code.  Value:{0}", ruleOverrideAction);
			}
		}
	}

	internal static string CreateInternalDataString()
	{
		return new Serializer().SerializeToJson(new Dictionary<string, object>
		{
			{
				"MachineName",
				Environment.MachineName
			},
			{
				"LogTime",
				DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture)
			}
		});
	}

	internal static DLPPolicyLog CreateLogEntry(string categoryIdentifiers, string customData, string internalData)
	{
		return new DLPPolicyLog(categoryIdentifiers, customData, internalData);
	}

	internal static string CreateCategoryIdentifiersString(string tenantId, string workload, string siteId, string itemUniqueId, string eventType, ComplianceDLPSharePointAuditRecord auditRecord)
	{
		auditRecord.Operation = eventType;
		if (Guid.TryParse(tenantId, out var result))
		{
			auditRecord.OrganizationId = result;
		}
		else
		{
			ULS.SendTraceTag(8704087u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Malformed TenantId: {0}", tenantId);
		}
		auditRecord.Scope = siteId;
		auditRecord.ItemId = itemUniqueId;
		auditRecord.Source = workload;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("EventTime", DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture));
		dictionary.Add("TenantId", tenantId);
		dictionary.Add("Agent", "DLP");
		dictionary.Add("Source", workload);
		dictionary.Add("Scope", siteId);
		dictionary.Add("ItemId", itemUniqueId);
		dictionary.Add("EventType", eventType);
		dictionary.Add("LineId", 1);
		Dictionary<string, object> o = dictionary;
		return new Serializer().SerializeToJson(o);
	}

	internal static string[] CreateActionsArray(IList<ActionExecutionResult> actionResults)
	{
		string[] array = new string[actionResults.Count];
		for (int i = 0; i < array.Length; i++)
		{
			array[i] = actionResults[i].Name;
		}
		return array;
	}

	internal static string CreateActionsString(IList<string> actionNames)
	{
		StringBuilder stringBuilder = new StringBuilder("[");
		int count = actionNames.Count;
		if (count > 0)
		{
			stringBuilder.Append("\"");
			stringBuilder.Append(actionNames[0]);
			stringBuilder.Append("\"");
		}
		for (int i = 1; i < count; i++)
		{
			stringBuilder.Append(", \"");
			stringBuilder.Append(actionNames[i]);
			stringBuilder.Append("\"");
		}
		stringBuilder.Append("]");
		return stringBuilder.ToString();
	}

	internal static string TranslateRuleMode(RuleMode untranslatedMode)
	{
		return untranslatedMode switch
		{
			RuleMode.Audit => "TestWithoutNotifyUser", 
			RuleMode.AuditAndNotify => "TestWithNotifyUser", 
			RuleMode.Enforce => "Enable", 
			_ => untranslatedMode.ToString(), 
		};
	}

	internal static string[] GenerateClassificationArray(IDictionary<Guid, ClassificationResult> classificationResultsDictionary, PolicyRule rule)
	{
		if (classificationResultsDictionary == null || classificationResultsDictionary.Values == null)
		{
			return new string[0];
		}
		HashSet<Guid> classificationsFromCondition = PolicyUtils.GetClassificationsFromCondition(rule.Condition);
		IList<ClassificationResult> list = new List<ClassificationResult>();
		foreach (Guid item in classificationsFromCondition)
		{
			if (classificationResultsDictionary.ContainsKey(item))
			{
				list.Add(classificationResultsDictionary[item]);
			}
		}
		string[] array = new string[list.Count];
		for (int i = 0; i < array.Length; i++)
		{
			array[i] = CreateSingleClassification(list[i]);
		}
		return array;
	}

	internal static string CreateSingleClassification(ClassificationResult classification)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("Id=");
		stringBuilder.Append(classification.ClassificationId);
		stringBuilder.Append(";Count=");
		stringBuilder.Append(classification.Count);
		stringBuilder.Append(";Confidence=");
		stringBuilder.Append(classification.Confidence);
		return stringBuilder.ToString();
	}
}
