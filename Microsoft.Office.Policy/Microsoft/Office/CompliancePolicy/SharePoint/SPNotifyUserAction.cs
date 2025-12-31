using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Microsoft.Office.CompliancePolicy.ComplianceData;
using Microsoft.Office.CompliancePolicy.PolicyEvaluation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

public class SPNotifyUserAction : NotifyUserAction
{
	private static readonly List<string> dynamicParameters = new List<string> { "%%MatchedConditions%%", "%%ContentUrl%%", "%%ContentName%%", "%%AppliedActions%%" };

	private static int MaxNameLength = 128;

	public SPNotifyUserAction(List<Argument> arguments, string externalName = null)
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
		context.TraceAndLogVerbose("SPNotifyUserAction action OnExecute");
		try
		{
			if (!ShouldApplyToItem(context.SourceItem))
			{
				context.TraceAndLogInformation("Mail notification is skipped for Item {0}", context.SourceItem.Id);
				return ExecutionControl.Execute;
			}
			SPListItemComplianceItem sPListItemComplianceItem = SPComplianceUtility.GetSPListItemComplianceItem(context);
			SPWeb web = sPListItemComplianceItem.ListItem.Web;
			string contentTemplate = (SPGenerateIncidentReportAction.GetAppliedRestrictiveActions(context).Any() ? NotifyUserAction.DefaultEmailSubjectWithBlockAccessApplied : NotifyUserAction.DefaultEmailSubjectWithNoRestrictiveActionApplied);
			string text = GenerateContent(contentTemplate, context);
			string emailBody = GenerateContent(base.EmailContent, context);
			ISet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			foreach (string recipient in base.RecipientList)
			{
				IEnumerable<string> specialRecipients = SPGenerateIncidentReportAction.GetSpecialRecipients(recipient, web, sPListItemComplianceItem, delegate(string errorInfo)
				{
					context.TraceAndLogError(null, errorInfo);
				});
				foreach (string item in specialRecipients)
				{
					if (!string.IsNullOrWhiteSpace(item))
					{
						if (!set.Contains(item))
						{
							if (!CommonUtilities.SendEmail(web, item, text, emailBody, "text/html"))
							{
								throw new PolicyEvaluationTransientException($"SPNotifyUserAction: Mail send failed. Subject: '{text}'. Recipient: '{item}'", null, isPerObjectException: true);
							}
							set.Add(item);
							context.TraceAndLogInformation("Mail sent. Subject: '{0}'. Recipient: '{1}'", text, SPGenerateIncidentReportAction.IsSpecialRecipient(recipient) ? recipient : string.Empty);
						}
						else
						{
							context.TraceAndLogVerbose("Notify User Send Mail :: skipping duplicate recipient '{0}' - '{1}'", item, recipient);
						}
					}
					else
					{
						context.TraceAndLogInformation("Notify User Send Mail :: skipping blank recipient '{0}' - '{1}'", item, recipient);
					}
				}
			}
			return ExecutionControl.Execute;
		}
		catch (SPException innerException)
		{
			throw new PolicyEvaluationTransientException("SPNotifyUserAction OnExecute SPException", innerException, isPerObjectException: true);
		}
	}

	internal static string GenerateContent(string contentTemplate, PolicyEvaluationContext context)
	{
		return dynamicParameters.Aggregate(contentTemplate, (string current, string parameter) => Regex.Replace(current, parameter, GetParameterValue(parameter, context), RegexOptions.IgnoreCase));
	}

	internal static string GetParameterValue(string parameter, PolicyEvaluationContext context)
	{
		SPListItem spItem;
		SPWeb spWeb = SPComplianceUtility.GetSpWeb(context, out spItem);
		return parameter switch
		{
			"%%AppliedActions%%" => SPGenerateIncidentReportAction.GetAppliedActions(context), 
			"%%MatchedConditions%%" => SPGenerateIncidentReportAction.GetMatchedConditions(context), 
			"%%ContentUrl%%" => SPGenerateIncidentReportAction.GetPolicyTipUrl(spItem, spWeb), 
			"%%ContentName%%" => SPGenerateIncidentReportAction.GetItemName(spItem, MaxNameLength), 
			_ => throw new PolicyEvaluationPermanentException($"Invalid parameter name: '{parameter}'"), 
		};
	}
}
