using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Mail;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.IdentityModel;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.EmailDigest;

internal class EmailDigestManager : Microsoft.Office.Server.Search.EmailDigest.Common.ManagerBase
{
	private const string ULSPrefix = "EmailDigestManager::";

	private readonly Microsoft.Office.Server.Search.EmailDigest.IDocumentDataSource documentDataSource;

	private readonly Microsoft.Office.Server.Search.EmailDigest.IPeopleDataSource peopleDataSource;

	private readonly Microsoft.Office.Server.Search.EmailDigest.IDocumentPreviewSource documentPreviewSource;

	private readonly Microsoft.Office.Server.Search.EmailDigest.IProfilePictureSource profilePictureSource;

	private readonly Microsoft.Office.Server.Search.EmailDigest.SmtpExecutor smtpExecutor;

	private static UserProfileManager userProfileManager;

	private readonly Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache emailDigestTenantCache;

	public EmailDigestManager(Microsoft.Office.Server.Search.EmailDigest.IDocumentDataSource documentDataSource, Microsoft.Office.Server.Search.EmailDigest.IPeopleDataSource peopleDataSource, Microsoft.Office.Server.Search.EmailDigest.IDocumentPreviewSource documentPreviewSource, Microsoft.Office.Server.Search.EmailDigest.IProfilePictureSource profilePictureSource, Microsoft.Office.Server.Search.EmailDigest.SmtpExecutor smtpExecutor, Microsoft.Office.Server.Search.EmailDigest.EmailDigestTenantCache emailDigestTenantCache, SPServiceContext serviceContext)
		: base("EmailDigestManager::")
	{
		this.documentDataSource = documentDataSource;
		this.peopleDataSource = peopleDataSource;
		this.documentPreviewSource = documentPreviewSource;
		this.profilePictureSource = profilePictureSource;
		this.smtpExecutor = smtpExecutor;
		this.emailDigestTenantCache = emailDigestTenantCache;
		ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(serviceContext);
		if (profileLoader == null)
		{
			throw new NullReferenceException("profileLoader");
		}
		userProfileManager = profileLoader.GetUserProfileManager();
	}

	public Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent CreateEmailDigestContent(SPUserToken userToken, string currentUserEmail)
	{
		Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent emailDigestContent = new Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent();
		SPIdentityContext sPIdentityContext = SPIdentityContext.Create(userToken);
		ULS.SendTraceTag(7644111u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestManager::created user identity");
		try
		{
			using (sPIdentityContext.Impersonate())
			{
				PopulateDelveIcon(emailDigestContent, emailDigestTenantCache, "Delve_1.4xTiny", ".png");
				PopulateContentId(emailDigestContent);
				PopulateDocuments(emailDigestContent);
				PopulateCurrentUserHostUrl(currentUserEmail);
				PopulateLinkToDelve(emailDigestContent, emailDigestTenantCache.DelveUserPath);
				PopulateLinkToUnsubscribe(emailDigestContent, emailDigestTenantCache);
				PopulateUnsubscribeText(emailDigestContent, Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.CommonStrings()["Unsubscribe"]);
				PopulateDocumentPreviewsAndLinks(emailDigestContent);
				PopulateDocumentTidbits(emailDigestContent);
				PopulateUserPicturesAndProfileLinks(emailDigestContent);
			}
		}
		catch (NotSupportedException ex)
		{
			ULS.SendTraceTag(7644112u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestManager::Failed to impersonate user: {0}", ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(7644113u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "EmailDigestManager::Failed to process user: {0}", ex2);
		}
		return emailDigestContent;
	}

	protected void PopulateLinkToDelve(Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase content, string userPath)
	{
		content.LinkToDelve = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetRedirectUrl(emailDigestTenantCache.DelveUserPath, content.Id);
	}

	private void PopulateDocuments(Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent content)
	{
		using (new SPMonitoredScope("EmailDigestManager::GetEmailDigestDocuments", TraceSeverity.Medium))
		{
			content.Documents = documentDataSource.GetEmailDigestDocuments();
		}
	}

	private void PopulateUserPicturesAndProfileLinks(Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent content)
	{
		using (new SPMonitoredScope("EmailDigestManager::GetUserPictureAndProfileLink", TraceSeverity.Medium))
		{
			foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument item in content.Documents.Where((Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document) => document.TidbitData != null))
			{
				string text = ((item.TidbitData.Person == null) ? string.Empty : item.TidbitData.Person.Email);
				item.TidbitData.UserPicture = profilePictureSource.GetDocumentProfilePicture(text);
				if (text != string.Empty)
				{
					string delveUserPath = string.Format(CultureInfo.InvariantCulture, "{0}?p={1}", new object[2]
					{
						emailDigestTenantCache.DelveUserPath,
						Uri.EscapeUriString(text)
					});
					item.TidbitData.LinkToPersonsDelve = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetRedirectUrl(delveUserPath, content.Id, item.DocId);
				}
			}
		}
	}

	private void PopulateDocumentTidbits(Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent content)
	{
		using (new SPMonitoredScope("EmailDigestManager::GetDocumentTidbit", TraceSeverity.Medium))
		{
			List<string> list = new List<string>();
			foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document in content.Documents)
			{
				document.DocTypePicture = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetDocumentTypePicture(document.DocType);
				document.TidbitData = Microsoft.Office.Server.Search.EmailDigest.EmailDigestTidbitProcessor.GetTidbitData(document);
				if (document.TidbitData != null && !string.IsNullOrEmpty(document.TidbitData.IndexUserId))
				{
					list.Add(document.TidbitData.IndexUserId);
				}
			}
			documentDataSource.GetActorDataFromIndex(list, content.Documents);
		}
	}

	private void PopulateDocumentPreviewsAndLinks(Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent content)
	{
		using (new SPMonitoredScope("EmailDigestManager::GetDocumentPreviewForDocuments", TraceSeverity.Medium))
		{
			foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestDocument document in content.Documents)
			{
				document.DocumentPreview = documentPreviewSource.GetDocumentPreview(document);
				document.ServerRedirectedUrl = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetRedirectUrl(document.ServerRedirectedUrl, content.Id, document.DocId);
				document.Path = Microsoft.Office.Server.Search.EmailDigest.EmailDigestUtils.GetRedirectUrl(document.Path, content.Id, document.DocId);
			}
		}
	}

	private void PopulateCurrentUserHostUrl(string currentUserEmail)
	{
		if (string.IsNullOrEmpty(emailDigestTenantCache.DelveUserPath))
		{
			emailDigestTenantCache.DelveUserPath = peopleDataSource.GetCurrentUserHostUrl(currentUserEmail);
		}
	}

	public void ProcessEmailDigestRecipientsOnSite(SPSite funSite)
	{
		using (new SPMonitoredScope("EmailDigestManager::ProcessEmailDigestRecipientsOnSite", TraceSeverity.Medium))
		{
			List<Microsoft.Office.Server.Search.EmailDigest.EmailDigestPerson> emailDigestRecipients = peopleDataSource.GetEmailDigestRecipients();
			ULS.SendTraceTag(7644114u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestManager::got people to process. Count:{0}", emailDigestRecipients.Count);
			GenerateAndSendEmailDigests(funSite, emailDigestRecipients);
			peopleDataSource.UpdateEmailDigestSentTime(emailDigestRecipients);
		}
	}

	private void GenerateAndSendEmailDigests(SPSite funSite, IEnumerable<Microsoft.Office.Server.Search.EmailDigest.EmailDigestPerson> people)
	{
		foreach (Microsoft.Office.Server.Search.EmailDigest.EmailDigestPerson person in people)
		{
			using (new SPMonitoredScope("EmailDigestManager::ProcessPerson", TraceSeverity.Medium))
			{
				try
				{
					SPUserToken userToken = funSite.RootWeb.GetUserToken(person.AccountName);
					if (string.IsNullOrEmpty(person.Email))
					{
						ULS.SendTraceTag(7644115u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestManager::User has no email defined");
						continue;
					}
					if (IsCurrentUserOptedOut(person.Email, userProfileManager))
					{
						ULS.SendTraceTag(7644116u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestManager::User opted out of email digest. Skip");
						continue;
					}
					ULS.SendTraceTag(7644117u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestManager::Processing user");
					using Microsoft.Office.Server.Search.EmailDigest.EmailDigestContent emailDigestContent = CreateEmailDigestContent(userToken, person.Email);
					if (emailDigestContent == null)
					{
						ULS.SendTraceTag(7644118u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestManager::content is null. skip");
						continue;
					}
					if (emailDigestContent.Documents == null)
					{
						ULS.SendTraceTag(7644119u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestManager::content.Documents is null. skip");
						continue;
					}
					if (emailDigestContent.Documents.Count < 6)
					{
						ULS.SendTraceTag(7644120u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "EmailDigestManager::Only {0} documents in feed. skip", emailDigestContent.Documents.Count);
						continue;
					}
					string emailBody = GenerateHtml(emailDigestContent, new Microsoft.Office.Server.Search.EmailDigest.WeeklyEmailDigestXslt());
					using MailMessage msg = smtpExecutor.CreateEmail(emailDigestContent, emailBody, person.Email);
					smtpExecutor.TrySendEmail(msg);
					person.Processed = true;
					ULS.SendTraceTag(7644121u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EmailDigestManager::called SendMail for user");
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(7644122u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Processing failed. Exception: {0}", ex);
				}
			}
		}
	}
}
