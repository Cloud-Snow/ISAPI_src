using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Microsoft.Office.CompliancePolicy.Classification;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPGenerateIncidentReportAction : GenerateIncidentReportAction
{
	internal delegate void ErrorTracerDelegate(string errorInfo);

	private static class SpecialRecipients
	{
		internal const string LastModifier = "LastModifier";

		internal const string Owner = "Owner";

		internal const string SiteAdmin = "SiteAdmin";
	}

	internal static class ContentTitles
	{
		internal const string Subject = "Rule detected - ";

		internal const string MessageHeader = "A match of one or more of your organization's policy rules has been detected. Details:";

		internal const string Workload = "Service: ";

		internal const string MatchedItem = "Matched item: ";

		internal const string Title = "Title: ";

		internal const string DocumentAuthor = "Document author: ";

		internal const string DocumentLastModifier = "Person who last modified document: ";

		internal const string Severity = "Severity: ";

		internal const string MatchedCondition = "Condition matched: ";

		internal const string SensitiveInformationCondition = "Contains sensitive information";

		internal const string RuleMatched = "Rule matched: ";

		internal const string RuleActions = "Rule actions: ";

		internal const string PolicyName = "Policy name: ";

		internal const string PolicyId = "Policy ID: ";

		internal const string Detection = "Detected: {0}, Count: {1}, Confidence: {2}";

		internal const string AppliedActionsTitle = "";
	}

	internal const string LineTerminator = "<br />\r\n";

	internal const string DoubleLineTerminator = "<br />\r\n<br />\r\n";

	internal const string ReportSenderAddress = "<>";

	private const int MaxClassificationMatchLineCount = 20;

	private static string[] specialRecipients = new string[3] { "LastModifier", "Owner", "SiteAdmin" };

	internal static Dictionary<Type, string> ActionDescription = new Dictionary<Type, string> { 
	{
		typeof(SPBlockAccessAction),
		"Access to this item is blocked for everyone except its owner, last modifier, and the site owner."
	} };

	public SPGenerateIncidentReportAction(List<Argument> arguments, string externalName = null)
		: base(arguments, externalName)
	{
	}

	public override bool ShouldApplyToItem(ComplianceItem item)
	{
		if (base.ShouldApplyToItem(item))
		{
			return SPComplianceUtility.IsUnifiedDlpSendMailFlightEnabled();
		}
		return false;
	}

	protected override ExecutionControl OnExecute(PolicyEvaluationContext context)
	{
		context.TraceAndLogVerbose("SPGenerateInidentReportAction OnExecute");
		try
		{
			if (!ShouldApplyToItem(context.SourceItem))
			{
				context.TraceAndLogInformation("Mail notification is skipped for Item {0}", context.SourceItem.Id);
				return ExecutionControl.Execute;
			}
			SPListItemComplianceItem sPListItemComplianceItem = SPComplianceUtility.GetSPListItemComplianceItem(context);
			SPWeb web = sPListItemComplianceItem.ListItem.Web;
			string text = "Rule detected - " + context.CurrentRule.Name;
			string emailBody = GenerateContent(context, base.ContentOptions);
			ISet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			foreach (string recipient in base.RecipientList)
			{
				IEnumerable<string> enumerable = GetSpecialRecipients(recipient, web, sPListItemComplianceItem, delegate(string errorInfo)
				{
					context.TraceAndLogError(null, errorInfo);
				});
				foreach (string item in enumerable)
				{
					if (!string.IsNullOrWhiteSpace(item))
					{
						if (!set.Contains(item))
						{
							if (!CommonUtilities.SendEmail(web, item, text, emailBody, "text/html"))
							{
								throw new PolicyEvaluationTransientException($"SPGenerateIncidentReportAction: Mail send failed. Subject: '{text}'. Recipient: '{item}'", null, isPerObjectException: true);
							}
							set.Add(item);
							context.TraceAndLogInformation("Incident Report mail sent. Subject: '{0}'. Recipient: '{1}'", text, IsSpecialRecipient(recipient) ? recipient : string.Empty);
						}
						else
						{
							context.TraceAndLogVerbose("Incident Report skipping duplicate recipient '{0}' - '{1}'", item, recipient);
						}
					}
					else
					{
						context.TraceAndLogInformation("Incident Report skipping blank recipient '{0}' - '{1}'", item, recipient);
					}
				}
			}
			return ExecutionControl.Execute;
		}
		catch (SPException innerException)
		{
			throw new PolicyEvaluationTransientException("SPGenerateIncidentReportAction OnExecute SPException", innerException, isPerObjectException: true);
		}
	}

	internal static string GenerateContent(PolicyEvaluationContext context, GirContentOptions contentOptions)
	{
		StringBuilder stringBuilder = new StringBuilder(4096);
		stringBuilder.Append("A match of one or more of your organization's policy rules has been detected. Details:");
		stringBuilder.Append("<br />\r\n<br />\r\n");
		if ((contentOptions & GirContentOptions.Workload) != 0)
		{
			stringBuilder.Append("Service: ");
			stringBuilder.Append(context.SourceItem.WorkloadIdentifier);
			stringBuilder.Append("<br />\r\n");
		}
		SPListItemComplianceItem sPListItemComplianceItem = SPComplianceUtility.GetSPListItemComplianceItem(context);
		if ((contentOptions & GirContentOptions.MatchedItem) != 0)
		{
			stringBuilder.Append("Matched item: ");
			stringBuilder.Append('"');
			stringBuilder.Append(GetItemUrl(sPListItemComplianceItem.ListItem, sPListItemComplianceItem.ListItem.Web));
			stringBuilder.Append('"');
			stringBuilder.Append("<br />\r\n");
		}
		if ((contentOptions & GirContentOptions.Title) != 0)
		{
			stringBuilder.Append("Title: ");
			stringBuilder.Append(sPListItemComplianceItem.ListItem.Name);
			stringBuilder.Append("<br />\r\n");
		}
		if ((contentOptions & GirContentOptions.DocumentAuthor) != 0)
		{
			stringBuilder.Append("Document author: ");
			stringBuilder.Append(sPListItemComplianceItem.Creator);
			stringBuilder.Append("<br />\r\n");
		}
		if ((contentOptions & GirContentOptions.DocumentLastModifier) != 0)
		{
			stringBuilder.Append("Person who last modified document: ");
			stringBuilder.Append(sPListItemComplianceItem.LastModifier);
			stringBuilder.Append("<br />\r\n");
		}
		if ((contentOptions & GirContentOptions.Severity) != 0)
		{
			stringBuilder.Append("Severity: ");
			stringBuilder.Append(context.CurrentRule.ReportSeverityLevel.ToString());
			stringBuilder.Append("<br />\r\n");
		}
		stringBuilder.Append("<br />\r\n");
		if ((contentOptions & GirContentOptions.Detections) != 0)
		{
			stringBuilder.Append("Condition matched: ");
			IEnumerable<string> matchingClassifications = PolicyUtils.GetMatchingClassifications(context);
			if (matchingClassifications.Any())
			{
				stringBuilder.Append("Contains sensitive information");
			}
			stringBuilder.Append("<br />\r\n<br />\r\n");
		}
		if ((contentOptions & GirContentOptions.RulesMatched) != 0)
		{
			AddMatchedRulesToString(stringBuilder, context);
		}
		return stringBuilder.ToString();
	}

	internal static IEnumerable<string> GetSpecialRecipients(string recipient, SPWeb web, SPListItemComplianceItem spComplianceItem, ErrorTracerDelegate traceError)
	{
		if ("LastModifier".Equals(recipient, StringComparison.OrdinalIgnoreCase))
		{
			SPUser editor = spComplianceItem.Editor;
			if (editor != null)
			{
				if (spComplianceItem.ListItem.DoesUserHavePermissions(editor, SPBasePermissions.EditListItems))
				{
					List<string> list = new List<string>();
					list.Add(editor.Email);
					return list;
				}
				traceError("LastModifier doesn't have edit access");
			}
			else
			{
				traceError("LastModifier is not set");
			}
		}
		else if ("Owner".Equals(recipient, StringComparison.OrdinalIgnoreCase))
		{
			SPUser author = spComplianceItem.Author;
			if (author != null)
			{
				if (spComplianceItem.ListItem.DoesUserHavePermissions(author, SPBasePermissions.EditListItems))
				{
					List<string> list2 = new List<string>();
					list2.Add(author.Email);
					return list2;
				}
				traceError("Owner doesn't have edit access");
			}
			else
			{
				traceError("Owner is not set");
			}
		}
		else
		{
			if (!"SiteAdmin".Equals(recipient, StringComparison.OrdinalIgnoreCase))
			{
				List<string> list3 = new List<string>();
				list3.Add(recipient);
				return list3;
			}
			if (web.SiteAdministrators != null && web.SiteAdministrators.Count > 0)
			{
				List<string> list4 = new List<string>(web.SiteAdministrators.Count);
				{
					foreach (SPUser siteAdministrator in web.SiteAdministrators)
					{
						list4.Add(siteAdministrator.Email);
					}
					return list4;
				}
			}
		}
		return new List<string>();
	}

	internal static bool IsSpecialRecipient(string recipient)
	{
		return specialRecipients.Any((string specialRecipient) => string.Equals(recipient, specialRecipient, StringComparison.InvariantCultureIgnoreCase));
	}

	internal static string GetItemUrl(SPListItem spItem, SPWeb web)
	{
		return CommonUtilities.ConcatUrls(spItem.Web.Url, spItem.Url);
	}

	internal static string GetPolicyTipUrl(SPListItem spItem, SPWeb web)
	{
		if (spItem.File != null && spItem.File.ParentFolder != null)
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}?policyTipForListItemId={1}&RootFolder={2}", new object[3]
			{
				SPHttpUtility.UrlPathEncode(SPUtility.GetFullUrl(spItem.ParentList.ParentWeb.Site, spItem.ParentList.DefaultViewUrl), allowHashParameter: false),
				spItem.ID,
				SPHttpUtility.UrlPathEncode(spItem.File.ParentFolder.Url, allowHashParameter: false)
			});
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}?policyTipForListItemId={1}", new object[2]
		{
			SPHttpUtility.UrlPathEncode(SPUtility.GetFullUrl(spItem.ParentList.ParentWeb.Site, spItem.ParentList.DefaultViewUrl), allowHashParameter: false),
			spItem.ID
		});
	}

	internal static string GetItemName(SPListItem spItem, int maxLen = int.MaxValue)
	{
		if (spItem.Name.Length > maxLen)
		{
			return spItem.Name.Substring(0, maxLen);
		}
		return spItem.Name;
	}

	internal static IEnumerable<string> GetMatchedConditionsDescriptions(PolicyEvaluationContext context)
	{
		List<string> list = new List<string>();
		if (!(context.CurrentRule.Condition is AndCondition andCondition))
		{
			throw new PolicyEvaluationTransientException("SPGenerateIncidentReportAction: unexpected rule condition");
		}
		foreach (Condition subCondition in andCondition.SubConditions)
		{
			if (subCondition.GetType() == typeof(ContentContainsSensitiveInformationPredicate))
			{
				list.Add(GetMatchedClassifications(context));
			}
			else if (subCondition.GetType() == typeof(EqualPredicate))
			{
				list.Add(GetMatchedAccessScope((EqualPredicate)subCondition, context));
			}
			else if (subCondition.GetType() == typeof(ContentMetadataContainsPredicate))
			{
				list.Add("Item contains sensitive document properties");
			}
			else if (subCondition.GetType() != typeof(TrueCondition))
			{
				context.TraceAndLogError(null, "SPGenerateIncidentReportAction: unknown condition type: '{0}. Rule Id'{1}'", subCondition.GetType(), context.CurrentRule.ImmutableId);
			}
		}
		return list;
	}

	internal static string GetMatchedConditions(PolicyEvaluationContext context)
	{
		StringBuilder stringBuilder = new StringBuilder(512);
		foreach (string matchedConditionsDescription in GetMatchedConditionsDescriptions(context))
		{
			stringBuilder.AppendLine($"<li>{matchedConditionsDescription}</li>");
		}
		return $"<ul>{stringBuilder.ToString()}</ul>";
	}

	internal static string GetMatchedClassifications(PolicyEvaluationContext context)
	{
		IEnumerable<string> matchingClassifications = PolicyUtils.GetMatchingClassifications(context);
		return "Item contains the following sensitive information: " + string.Join(", ", matchingClassifications.Take(20));
	}

	internal static string GetMatchedAccessScope(PredicateCondition condition, PolicyEvaluationContext context)
	{
		EqualPredicate equalPredicate = (EqualPredicate)condition;
		if (string.Equals(equalPredicate.Property.Name, "Item.AccessScope", StringComparison.InvariantCultureIgnoreCase))
		{
			if (AccessScope.IncludeExternalUsers == (AccessScope)equalPredicate.Value.ParsedValue)
			{
				return "Item is shared with people outside your organization";
			}
			return "Item is shared with people within your organization";
		}
		context.TraceAndLogError(null, "SPGenerateIncidentReportAction: unknown EqualPredicate property: '{0}. Rule Id'{1}'", equalPredicate.Property.Name, context.CurrentRule.ImmutableId);
		return string.Empty;
	}

	internal static void AddMatchedRulesToString(StringBuilder sb, PolicyEvaluationContext context)
	{
		if (context.SourceItem.ComplianceItemProperties == null)
		{
			throw new ArgumentNullException("context.SourceItem.ComplianceItemProperties");
		}
		foreach (Guid ruleId in context.SourceItem.ComplianceItemProperties.Rules.Keys)
		{
			ICollection<PolicyRule> rules = context.Rules;
			Func<PolicyRule, bool> predicate = (PolicyRule r) => r.ImmutableId == ruleId;
			PolicyRule policyRule = rules.FirstOrDefault(predicate);
			if (policyRule != null)
			{
				sb.Append("Rule matched: ");
				sb.Append(policyRule.Name);
				sb.Append("<br />\r\n");
				sb.Append("Rule actions: ");
				sb.Append(GetActionsFromRule(policyRule));
				sb.Append("<br />\r\n");
				sb.Append("Policy name: ");
				sb.Append(PolicyUtils.GetSingleValueRuleTagValue(policyRule, "policyName"));
				sb.Append("<br />\r\n");
				sb.Append("Policy ID: ");
				sb.Append(PolicyUtils.GetSingleValueRuleTagValue(policyRule, "policyId"));
				sb.Append("<br />\r\n");
				IEnumerable<string> matchingClassifications = PolicyUtils.GetMatchingClassifications(context);
				foreach (string item in matchingClassifications)
				{
					RuleDefinitionDetails ruleDetails = context.ClassificationStore.GetRuleDetails(item);
					ClassificationResult classificationResult = context.SourceItem.ClassificationDiscovered[ruleDetails.RuleId];
					sb.Append($"Detected: {item}, Count: {classificationResult.Count}, Confidence: {classificationResult.Confidence}");
					sb.Append("<br />\r\n");
				}
			}
			else
			{
				context.TraceAndLogInformation("Rule '{0}' not found in current rule set. Skipping for Incident Report Generation", ruleId);
			}
		}
	}

	internal static string GetActionsFromRule(PolicyRule rule)
	{
		return string.Join(", ", rule.Actions.Select((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action a) => a.Name));
	}

	internal static string GetAppliedActions(PolicyEvaluationContext context)
	{
		IList<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> appliedRestrictiveActions = GetAppliedRestrictiveActions(context);
		if (!appliedRestrictiveActions.Any())
		{
			return string.Empty;
		}
		return string.Join("<br />\r\n", appliedRestrictiveActions.Select((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action a) => (!ActionDescription.ContainsKey(a.GetType())) ? a.ExternalName : ActionDescription[a.GetType()])) ?? "";
	}

	internal static IList<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> GetAppliedRestrictiveActions(PolicyEvaluationContext context)
	{
		List<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action> list = new List<Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action>();
		if (context.SourceItem.ComplianceItemProperties == null || context.SourceItem.ComplianceItemProperties.Rules == null)
		{
			context.TraceAndLogVerbose("SPGenerateInidentReportAction: no rule data is available for the item");
			return list;
		}
		foreach (KeyValuePair<Guid, ComplianceItemRuleInfo> ruleInfo in context.SourceItem.ComplianceItemProperties.Rules)
		{
			KeyValuePair<Guid, ComplianceItemRuleInfo> keyValuePair = ruleInfo;
			if (keyValuePair.Value.Actions == null)
			{
				continue;
			}
			KeyValuePair<Guid, ComplianceItemRuleInfo> keyValuePair2 = ruleInfo;
			foreach (string appliedActionName in keyValuePair2.Value.Actions.Select((KeyValuePair<string, ComplianceItemActionInfo> keyValuePair5) => keyValuePair5.Value.ActionName))
			{
				PolicyRule policyRule = context.Rules.FirstOrDefault(delegate(PolicyRule r)
				{
					Guid immutableId = r.ImmutableId;
					KeyValuePair<Guid, ComplianceItemRuleInfo> keyValuePair5 = ruleInfo;
					return immutableId == keyValuePair5.Key;
				});
				if (policyRule != null)
				{
					Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action action = policyRule.Actions.FirstOrDefault((Microsoft.Office.CompliancePolicy.PolicyEvaluation.Action a) => string.Equals(a.Name, appliedActionName, StringComparison.InvariantCultureIgnoreCase));
					if (action != null)
					{
						if (PolicyUtils.IsRestrictiveAction(action))
						{
							list.Add(action);
						}
						continue;
					}
					object[] array = new object[2] { appliedActionName, null };
					KeyValuePair<Guid, ComplianceItemRuleInfo> keyValuePair3 = ruleInfo;
					array[1] = keyValuePair3.Key;
					context.TraceAndLogError(null, "SPGenerateIncidentReportAction: no matching acion '{0}' found for rule '{1}'", array);
				}
				else
				{
					object[] array2 = new object[1];
					KeyValuePair<Guid, ComplianceItemRuleInfo> keyValuePair4 = ruleInfo;
					array2[0] = keyValuePair4.Key;
					context.TraceAndLogError(null, "SPGenerateIncidentReportAction: no matching rule fount in context. Rule Id'{0}'", array2);
				}
			}
		}
		return list;
	}
}
