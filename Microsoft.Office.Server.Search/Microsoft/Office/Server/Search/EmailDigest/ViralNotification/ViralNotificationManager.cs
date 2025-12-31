using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Mail;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.EmailDigest;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest.ViralNotification;

internal class ViralNotificationManager : Microsoft.Office.Server.Search.EmailDigest.Common.ManagerBase
{
	private const string ULSPrefix = "ViralNotificationManager::";

	private readonly Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationSmtpExecutor viralNotificationSmtpExecutor;

	private static UserProfileManager userProfileManager;

	private readonly Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationTenantCache viralNotificationTenantCache;

	private readonly Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationRecipientSource viralNotificationRecipientSource;

	internal ViralNotificationManager(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationRecipientSource viralNotificationRecipientSource, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationSmtpExecutor viralNotificationSmtpExecutor, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationTenantCache viralNotificationTenantCache, SPServiceContext serviceContext)
	{
		this.viralNotificationSmtpExecutor = viralNotificationSmtpExecutor;
		this.viralNotificationTenantCache = viralNotificationTenantCache;
		this.viralNotificationRecipientSource = viralNotificationRecipientSource;
		ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(serviceContext);
		if (profileLoader == null)
		{
			throw new NullReferenceException("profileLoader");
		}
		userProfileManager = profileLoader.GetUserProfileManager();
	}

	internal void ProcessViralNotificationRecipientsOnSite(SPSite funSite)
	{
		using (new SPMonitoredScope("ViralNotificationManager::ProcessViralNotificationRecipientsOnSite", TraceSeverity.Medium))
		{
			List<ViralNotificationRecipient> viralNotificationRecipients = viralNotificationRecipientSource.GetViralNotificationRecipients();
			ULS.SendTraceTag(7644299u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationManager::got people to process. Count:{0}", viralNotificationRecipients.Count);
			GenerateAndSendViralNotifications(viralNotificationRecipients);
			List<string> people = (from Person in viralNotificationRecipients
				where Person.Processed
				select Person.UserId).ToList();
			viralNotificationRecipientSource.UpdateViralNotificationSentTime(people);
		}
	}

	private void GenerateAndSendViralNotifications(IEnumerable<ViralNotificationRecipient> people)
	{
		foreach (ViralNotificationRecipient person in people)
		{
			using (new SPMonitoredScope("ViralNotificationManager::ViralNotificationRecipient", TraceSeverity.Medium))
			{
				try
				{
					if (string.IsNullOrEmpty(person.UserId))
					{
						ULS.SendTraceTag(7644300u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationManager::User has no email defined");
						continue;
					}
					if (IsCurrentUserOptedOut(person.UserId, userProfileManager))
					{
						ULS.SendTraceTag(7644301u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationManager::User opted out of viral notification. Skip");
						continue;
					}
					ULS.SendTraceTag(7644302u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationManager::Processing user");
					using Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent = CreateViralNotificationContent(person);
					if (viralNotificationContent == null)
					{
						ULS.SendTraceTag(7644303u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "ViralNotificationManager::content is null. skip");
						continue;
					}
					string emailBody = GenerateHtml(viralNotificationContent, viralNotificationContent.ViralEmailXslt);
					using MailMessage msg = viralNotificationSmtpExecutor.CreateEmail(viralNotificationContent, emailBody, person.UserId);
					viralNotificationSmtpExecutor.TrySendEmail(msg);
					person.Processed = true;
					ULS.SendTraceTag(7644304u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ViralNotificationManager::called SendMail for user");
				}
				catch (SPException ex)
				{
					person.Processed = false;
					ULS.SendTraceTag(7644305u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Processing failed. Exception: {0}", ex);
				}
			}
		}
	}

	protected void PopulateLinkToDelve(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content)
	{
		content.LinkToDelve = Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.GetDelveProfileRedirectUrl(viralNotificationTenantCache.DelveUserPath, content);
	}

	private void PopulateCurrentUserHostUrl(string currentUserEmail)
	{
		if (string.IsNullOrEmpty(viralNotificationTenantCache.DelveUserPath))
		{
			viralNotificationTenantCache.DelveUserPath = viralNotificationRecipientSource.GetCurrentUserHostUrl(currentUserEmail);
		}
	}

	public Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent CreateViralNotificationContent(ViralNotificationRecipient viralNotificationRecipient)
	{
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent viralNotificationContent = new Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent();
		try
		{
			PopulateDelveIcon(viralNotificationContent, viralNotificationTenantCache, "Delve_1.4xTiny", ".png");
			PopulateContentId(viralNotificationContent);
			PopulateViralEmailType(viralNotificationContent);
			PopulateCurrentUserHostUrl(viralNotificationRecipient.UserId);
			PopulateLinkToDelve(viralNotificationContent);
			PopulateLinkToLearnMoreDelve(viralNotificationContent);
			PopulateLinkToUnsubscribe(viralNotificationContent, viralNotificationTenantCache);
			PopulateUnsubscribeText(viralNotificationContent, Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.CommonStrings()["Unsubscribe"]);
			PopulateEmailText(viralNotificationContent, viralNotificationRecipient);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644306u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "ViralNotificationManager::Failed to process user: {0}", ex);
		}
		return viralNotificationContent;
	}

	private void PopulateEmailText(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content, ViralNotificationRecipient viralNotificationRecipient)
	{
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.SetViralEmailText(content, viralNotificationRecipient);
	}

	private void PopulateLinkToLearnMoreDelve(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content)
	{
		content.LinkToLearnMoreDelve = Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.GetLearnMoreDelveRedirectUrl(viralNotificationTenantCache.DelveUserPath, content);
	}

	private void PopulateViralEmailType(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content)
	{
		Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.GetRandomEmailType(content);
	}

	protected void PopulateLinkToUnsubscribe(Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationContent content, TenantCacheBase tenantCache)
	{
		content.LinkToUnsubscribe = Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.GetUnsubscribeLink(tenantCache.DelveUserPath, content);
	}
}
