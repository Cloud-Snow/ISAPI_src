using System;
using System.Globalization;
using System.Text;
using System.Xml;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

internal class EmailNotificationOnProjectDeletionExpirationAction : BaseExpirationAction
{
	private const char EmailSeparator = ';';

	protected override ExpirationPostActions RunExpirationWithPostActions(SPListItem item, XmlNode parametersData, DateTime expireDate)
	{
		ULS.SendTraceTag(885324u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Enter EmailNotificationOnProjectDeletionExpirationAction::RunExpirationWithPostActions");
		Guid projectWebGuidProperty = ProjectPolicyItemListUtility.GetProjectWebGuidProperty(item);
		SPContentType contentType = item.ContentType;
		ProjectPolicy projectPolicy = ProjectPolicy.GetProjectPolicy(contentType);
		SPSite site = item.ParentList.ParentWeb.Site;
		SPWeb sPWeb = null;
		bool flag = false;
		try
		{
			sPWeb = site.OpenWeb(projectWebGuidProperty);
			if (sPWeb != null)
			{
				string emailRecipient = GetEmailRecipient(sPWeb);
				string emailSubject = projectPolicy.EmailSubject;
				DateTime value = ProjectPolicyItemListUtility.GetProjectExpirationDateProperty(item).Value;
				string teamMailBoxId = string.Empty;
				bool flag2 = ProjectPolicyTeamMailBoxActionTimerJobUtility.TryGetTeamMailBoxId(sPWeb, out teamMailBoxId);
				string empty = string.Empty;
				empty = (flag2 ? ((!string.IsNullOrEmpty(projectPolicy.EmailBodyWithTeamMailbox)) ? GetEmailBody(projectPolicy.EmailBodyWithTeamMailbox, sPWeb, teamMailBoxId, value) : Utility.GetResourceString(PolicyResourceManager.Ids.ProjectPolicyEmailNotificationBodyWithTeamMailbox, sPWeb.Url, teamMailBoxId, value.ToString())) : ((!string.IsNullOrEmpty(projectPolicy.EmailBody)) ? GetEmailBody(projectPolicy.EmailBody, sPWeb, value) : Utility.GetResourceString(PolicyResourceManager.Ids.ProjectPolicyEmailNotificationBody, sPWeb.Url, value.ToString())));
				flag = CommonUtilities.SendEmail(sPWeb, emailRecipient, emailSubject, empty, "text/html");
			}
		}
		catch (Exception ex)
		{
			flag = false;
			ULS.SendExceptionTag(885325u, ULSCat.msoulscat_DLC_Policy, ex, "EmailNotificationOnProjectDeletionExpirationAction::RunExpirationWithPostActions: catches an exception.");
			throw;
		}
		finally
		{
			if (!flag)
			{
				ULS.SendTraceTag(885326u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "EmailNotificationOnProjectDeletionExpirationAction::RunExpirationWithPostActions: Failed to send email notification on the expiration of the project with id {0}.", projectWebGuidProperty.ToString());
			}
			sPWeb?.Close();
		}
		ULS.SendTraceTag(885327u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Leave EmailNotificationOnProjectDeletionExpirationAction::RunExpirationWithPostActions.");
		return BaseExpirationAction.GetDefaultExpirationPostActions(item);
	}

	private static void AddEmail(StringBuilder sb, SPUser user)
	{
		if (user != null && !string.IsNullOrEmpty(user.Email))
		{
			sb.Append(user.Email);
			sb.Append(';');
		}
	}

	private static string GetEmailRecipient(SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (web.AssociatedOwnerGroup != null && web.AssociatedOwnerGroup.Users != null && web.AssociatedOwnerGroup.Users.Count > 0)
		{
			foreach (SPUser user in web.AssociatedOwnerGroup.Users)
			{
				AddEmail(stringBuilder, user);
			}
		}
		if (web.IsRootWeb)
		{
			AddEmail(stringBuilder, web.Site.Owner);
			AddEmail(stringBuilder, web.Site.SecondaryContact);
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Remove(stringBuilder.Length - 1, 1);
		}
		else if (web.Author != null && !string.IsNullOrEmpty(web.Author.Email))
		{
			stringBuilder.Append(web.Author.Email);
		}
		return stringBuilder.ToString();
	}

	private static string GetEmailBody(string emailBody, SPWeb web, string teamMailboxId, DateTime deleteDate)
	{
		string text = emailBody;
		text = text.Replace(string.Format(CultureInfo.InvariantCulture, "<!--{0}-->", new object[1] { "SiteUrl" }), web.Url);
		if (!string.IsNullOrEmpty(teamMailboxId))
		{
			text = text.Replace(string.Format(CultureInfo.InvariantCulture, "<!--{0}-->", new object[1] { "TeamMailboxId" }), teamMailboxId);
		}
		return text.Replace(string.Format(CultureInfo.InvariantCulture, "<!--{0}-->", new object[1] { "SiteDeleteDate" }), deleteDate.ToString());
	}

	private static string GetEmailBody(string emailBody, SPWeb web, DateTime deleteDate)
	{
		return GetEmailBody(emailBody, web, null, deleteDate);
	}
}
