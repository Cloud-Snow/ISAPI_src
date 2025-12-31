using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("2CE5656B-D0C2-442e-B80B-DB2820C43AA4")]
internal class MySiteEmailJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	private const string strEmailBigFontStyle = "font-size: 1.2em;";

	private const int numSuggestedColleagues = 3;

	private const int numSuggestedKeywords = 12;

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_MySiteEmailJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_MySiteEmailJobDescriptionV15");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleMonthly(15, 22);

	public MySiteEmailJob()
	{
	}

	internal MySiteEmailJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "MySiteSuggestionEmailJob")
	{
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		if (userProfileApplication == null)
		{
			ULS.SendTraceTag(1667904627u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: UserprofileApp is null");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(userProfileApplication);
		checked
		{
			foreach (Guid partitionID in userProfileApplication.PartitionIDs)
			{
				UserProfileManager userProfileManager = new UserProfileManager(proxy, partitionID, IgnoreUserPrivacy: true);
				int num = 0;
				using (SPSite sPSite = new SPSite(userProfileManager.MySiteHostUrl))
				{
					num = sPSite.CompatibilityLevel;
				}
				using SPSiteAdministration sPSiteAdministration = userProfileApplication.GetCentralAdminSite();
				using SPSite sPSite2 = new SPSite(sPSiteAdministration.Url);
				using SPWeb sPWeb = sPSite2.RootWeb;
				foreach (UserProfile item in userProfileManager)
				{
					if (item.RemotePersonalSiteHostUrl != null)
					{
						continue;
					}
					if (string.IsNullOrEmpty((string)item["WorkEmail"].Value))
					{
						ULS.SendTraceTag(1731293028u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.VerboseEx, "MySiteEmailJob: skipping user without email address: {0}", item["AccountName"].Value.ToString());
						continue;
					}
					bool flag = false;
					int num2 = 30;
					DateTime dateTime = ((item["SPS-LastColleagueAdded"].Value != null) ? ((DateTime)item["SPS-LastColleagueAdded"].Value) : DateTime.MinValue);
					bool flag2 = dateTime <= DateTime.UtcNow.AddDays(-num2);
					DateTime dateTime2 = ((item["SPS-LastKeywordAdded"].Value != null) ? ((DateTime)item["SPS-LastKeywordAdded"].Value) : DateTime.MinValue);
					bool flag3 = dateTime2 <= DateTime.UtcNow.AddDays(-num2);
					if (flag2 || flag3)
					{
						flag = true;
						if (item["SPS-EmailOptin"].Value != null)
						{
							flag = ((int)item["SPS-EmailOptin"].Value & 4) == 0;
						}
					}
					if (!flag)
					{
						continue;
					}
					string mySiteEmailSenderName = proxy.GetMySiteEmailSenderName(partitionID);
					if (num >= 15)
					{
						bool flag4 = false;
						MailMessage mailMessage = null;
						try
						{
							mailMessage = CreateMySiteSuggestionsMailMessage(item, userProfileManager, sPWeb, flag2, flag3);
							if (mailMessage == null)
							{
								continue;
							}
							using SPSmtpClient smtpClient = new SPSmtpClient(sPSite2);
							if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.TryCreateMailAddress(mySiteEmailSenderName, out var mailAddress))
							{
								mailMessage.From = mailAddress;
							}
							flag4 = SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage);
						}
						finally
						{
							if (mailMessage != null)
							{
								SPMailMessageHelper.DisposeAttachmentStreams(mailMessage);
								mailMessage.Dispose();
							}
							if (!flag4)
							{
								ULS.SendTraceTag(1651013u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "CreateMySiteSuggestionsMailMessage() Failed. ToEmail: '{0}'", item["WorkEmail"].Value);
							}
						}
					}
					else
					{
						SendV4MySiteSuggestionsMail(item, userProfileManager, sPWeb, mySiteEmailSenderName, flag2, flag3);
					}
				}
			}
		}
	}

	private static MailMessage CreateMySiteSuggestionsMailMessage(UserProfile user, UserProfileManager profileManager, SPWeb web, bool fShowColleagues, bool fShowKeywords)
	{
		string text = (string)user["WorkEmail"].Value;
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		CultureInfo emailCultureForRecipient = SPMailMessageHelper.GetEmailCultureForRecipient(web, text);
		List<EmbeddedAttachment> list = new List<EmbeddedAttachment>();
		string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_SubjectV15", emailCultureForRecipient);
		StringBuilder stringBuilder = new StringBuilder();
		string sourceUrl = ((user.PublicUrl != null) ? user.PublicUrl.AbsoluteUri : web.Url);
		string editProfileUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetEditProfileUrl(SPServiceContext.GetContext(web.Site), sourceUrl);
		if (fShowColleagues)
		{
			try
			{
				int num = 0;
				Suggestion[] suggestions = user.Suggestions.GetSuggestions(SuggestionType.AnalyticsColleague, SuggestionStatus.Suggested);
				if (suggestions.Length > 0)
				{
					num = AppendSuggestedColleaguesHtml(stringBuilder, emailCultureForRecipient, suggestions, user, profileManager, list);
				}
				if (num <= 0)
				{
					return null;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1651014u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: exception fetching colleague suggestions for user {0} : {1}", user["AccountName"].Value.ToString(), ex.ToString());
			}
		}
		if (fShowKeywords)
		{
			try
			{
				Microsoft.Office.Server.UserProfiles.KeywordManagementUtility keywordManagementUtility = new Microsoft.Office.Server.UserProfiles.KeywordManagementUtility(user);
				string[] keywordSuggestions = keywordManagementUtility.GetKeywordSuggestions(fRemoveExistingResponsibility: true, fRemoveExistingInterests: true, 12);
				if (keywordSuggestions.Length > 0)
				{
					AppendSuggestedKeywordsHtml(stringBuilder, emailCultureForRecipient, keywordSuggestions, editProfileUrl);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1651015u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: exception fetching keyword suggestions for user {0} : {1}", user["AccountName"].Value.ToString(), ex2.ToString());
			}
		}
		if (stringBuilder.Length > 0)
		{
			AppendSuggestionsFooterHtml(stringBuilder, emailCultureForRecipient, web, editProfileUrl);
			return SPMailMessageHelper.GetSocialNotificationMailMessage(web, string.Empty, string.Empty, useSenderAddressAsFromAddress: false, text, emailCultureForRecipient, stringWithCultureInfo, string.Empty, stringBuilder.ToString(), string.Empty, list);
		}
		return null;
	}

	private static int AppendSuggestedColleaguesHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, Suggestion[] suggestedColleagues, UserProfile user, UserProfileManager profileManager, List<EmbeddedAttachment> embeddedImages)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 3px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_HeaderFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_HeaderFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_ColleaguesHeaderV15", emailCulture)));
		descriptionBuilder.Append("</div>");
		descriptionBuilder.Append("<div style=\"margin-bottom: 19px;\">");
		descriptionBuilder.AppendFormat(emailCulture, "<table border=\"0\" cellspacing=\"0\" cellpadding=\"8\" dir=\"{0}\">", new object[1] { SPResource.GetString(emailCulture, "DirectionDirValue") });
		Hashtable hashtable = new Hashtable();
		int num = 0;
		foreach (Suggestion suggestion in suggestedColleagues)
		{
			if (num >= 3)
			{
				break;
			}
			try
			{
				UserProfile userProfile = profileManager.GetUserProfile(suggestion.Value);
				if (!hashtable.ContainsKey(userProfile.ID) && !user.ID.Equals(userProfile.ID) && !user.Colleagues.IsColleague(userProfile.ID))
				{
					AppendSuggestedColleagueHtml(descriptionBuilder, emailCulture, userProfile, embeddedImages);
					num = checked(num + 1);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2200647u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "MySiteEmailJob: exception adding user {0} to suggestion email : {1}", suggestion.Value, ex.ToString());
			}
		}
		descriptionBuilder.Append("</table></div>");
		return num;
	}

	private static void AppendSuggestedColleagueHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, UserProfile profile, List<EmbeddedAttachment> embeddedImages)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<tr><td align=\"{0}\" valign=\"top\" width=\"0\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		string imageUrl = (string)profile["PictureURL"].Value;
		string text = "UserPicture_" + profile.ID.ToString("N");
		Stream stream = SPMailMessageHelper.AddImageAttachmentFromContentDatabase(imageUrl, text, embeddedImages);
		if (stream != null)
		{
			descriptionBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" width=\"72\" />", new object[1] { text });
		}
		descriptionBuilder.AppendFormat(emailCulture, "</td><td align=\"{0}\" valign=\"top\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		string displayName = profile.DisplayName;
		string absoluteUri = profile.PublicUrl.AbsoluteUri;
		string valueToEncode = (string)profile["Title"].Value;
		string valueToEncode2 = (string)profile["Department"].Value;
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\"><a href=\"{2}\">{3}</a><br/>{4}<br/>{5}</div>", StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_UserDetailsFontSizeV15", emailCulture), StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_UserDetailsFontFamilyV15", emailCulture).Replace('"', '\''), absoluteUri, SPHttpUtility.HtmlEncode(displayName), SPHttpUtility.HtmlEncode(valueToEncode), SPHttpUtility.HtmlEncode(valueToEncode2));
		descriptionBuilder.Append("</td></tr>");
	}

	private static void AppendSuggestedKeywordsHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, string[] suggestedKeywords, string editProfileUrl)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_HeaderFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_HeaderFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.Append(SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_KeywordHeaderV15", emailCulture)));
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; margin-top: 6px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_DefaultFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_DefaultFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		foreach (string valueToEncode in suggestedKeywords)
		{
			descriptionBuilder.Append("<li>");
			descriptionBuilder.Append(SPHttpUtility.HtmlEncode(valueToEncode));
			descriptionBuilder.Append("</li>");
		}
		descriptionBuilder.Append("</div>");
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; margin-top: 7px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_DefaultFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_DefaultFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_KeywordDescriptionV15", emailCulture)), "<a href=\"" + editProfileUrl + "\">", "</a>", "<a href=\"" + editProfileUrl + "\">", "</a>");
		descriptionBuilder.Append("</div>");
		descriptionBuilder.Append("</div>");
	}

	private static void AppendSuggestionsFooterHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, SPWeb web, string editProfileUrl)
	{
		string strUrl = web.Url + "/" + SPUtility.ContextLayoutsFolder + "/help.aspx";
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "Lcid", emailCulture.LCID.ToString(CultureInfo.InvariantCulture));
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "Key", "WSSEndUser_SuggestedKeyWords");
		strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "ShowNav", "true");
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; margin-top: 32px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_FooterFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_FooterFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_FooterSettingsV15", emailCulture)), new object[2]
		{
			"<a href=\"" + editProfileUrl + "?emailpref=1\">",
			"</a>"
		});
		descriptionBuilder.Append("<br/><br/>");
		descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_Suggestions_FooterHelpV15", emailCulture)), new object[2]
		{
			"<a href=\"" + strUrl + "\">",
			"</a>"
		});
		descriptionBuilder.Append("</div>");
	}

	private static void SendV4MySiteSuggestionsMail(UserProfile user, UserProfileManager profileManager, SPWeb rootWeb, string mySiteEmailSenderName, bool fShowColleagues, bool fShowKeywords)
	{
		string text = string.Empty;
		if (fShowColleagues)
		{
			try
			{
				Suggestion[] suggestions = user.Suggestions.GetSuggestions(SuggestionType.AnalyticsColleague, SuggestionStatus.Suggested);
				if (suggestions.Length > 0)
				{
					text = GenerateColleagueEmailBodyV4(suggestions, profileManager, user, 3);
				}
				if (string.IsNullOrEmpty(text))
				{
					fShowColleagues = false;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667904628u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: exception fetching colleague suggesions for user {0} : {1}", user["AccountName"].Value.ToString(), ex.ToString());
			}
		}
		if (fShowKeywords)
		{
			try
			{
				string text2 = string.Empty;
				Microsoft.Office.Server.UserProfiles.KeywordManagementUtility keywordManagementUtility = new Microsoft.Office.Server.UserProfiles.KeywordManagementUtility(user);
				string[] keywordSuggestions = keywordManagementUtility.GetKeywordSuggestions(fRemoveExistingResponsibility: true, fRemoveExistingInterests: true, 12);
				if (keywordSuggestions.Length > 0)
				{
					text2 = GenerateKeywordEmailBodyV4(keywordSuggestions, user);
				}
				if (string.IsNullOrEmpty(text2))
				{
					fShowKeywords = false;
				}
				else
				{
					text += text2;
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1667904629u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: exception fetching keyword suggestions for user {0} : {1}", user["AccountName"].Value.ToString(), ex2.ToString());
			}
		}
		if (!string.IsNullOrEmpty(text))
		{
			text += GetMySiteEmailSuggestionHelpV4(user);
			string mySiteEmailFooterTextV = GetMySiteEmailFooterTextV4();
			text += mySiteEmailFooterTextV;
		}
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		StringDictionary stringDictionary = new StringDictionary();
		stringDictionary.Add("to", (string)user["WorkEmail"].Value);
		string value = ((fShowKeywords && fShowColleagues) ? StringResourceManager.GetString("Email_Suggestions_Title") : ((!fShowColleagues) ? StringResourceManager.GetString("Email_KeywordSuggestions_Title") : StringResourceManager.GetString("Email_ColleagueSuggestions_Title")));
		stringDictionary.Add("subject", value);
		if (!string.IsNullOrEmpty(mySiteEmailSenderName))
		{
			stringDictionary.Add("from", mySiteEmailSenderName);
		}
		try
		{
			if (!SPUtility.SendEmail(rootWeb, stringDictionary, text))
			{
				ULS.SendTraceTag(1681420653u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Unexpected, "MySiteEmailJob: SendEmail for user {0} failed unexpectedly. Check the outbound SMTP server. Aborting the job since this will likely fail for other users too.", user["AccountName"].Value.ToString());
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1667904630u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.High, "MySiteEmailJob: SendEmail for user {0} failed with exception : {1}", user["AccountName"].Value.ToString(), ex3.ToString());
		}
	}

	private static string GenerateColleagueEmailBodyV4(Suggestion[] arrColleagues, UserProfileManager profileMgr, UserProfile user, int numSuggestions)
	{
		Hashtable hashtable = new Hashtable();
		int num = 0;
		string text = string.Empty;
		StringBuilder stringBuilder = new StringBuilder();
		foreach (Suggestion suggestion in arrColleagues)
		{
			try
			{
				UserProfile userProfile = profileMgr.GetUserProfile(suggestion.Value);
				if (!hashtable.ContainsKey(userProfile.ID) && !user.ID.Equals(userProfile.ID) && !user.Colleagues.IsColleague(userProfile.ID))
				{
					string text2 = (string)userProfile["PreferredName"].Value;
					string absoluteUri = userProfile.PublicUrl.AbsoluteUri;
					string valueToEncode = (string)userProfile["Title"].Value;
					string valueToEncode2 = (string)userProfile["Department"].Value;
					stringBuilder.AppendLine("<div><div><a href='" + SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(absoluteUri)) + "'>");
					stringBuilder.AppendLine(SPHttpUtility.HtmlEncode(text2));
					stringBuilder.AppendLine("</a></div><div>");
					stringBuilder.AppendLine(SPHttpUtility.HtmlEncode(valueToEncode));
					stringBuilder.AppendLine("</div><div>");
					stringBuilder.AppendLine(SPHttpUtility.HtmlEncode(valueToEncode2));
					stringBuilder.AppendLine("</div></div>");
					stringBuilder.AppendLine("<br/>");
					hashtable[userProfile.ID] = userProfile.ID;
					text = text + ";" + text2;
					if ((num = checked(num + 1)) == numSuggestions)
					{
						break;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2959134u, ULSCat.msoulscat_SPS_People, ULSTraceLevel.Medium, "MySiteEmailJob: exception adding user {0} to suggestion email : {1}", suggestion.Value, ex.ToString());
			}
		}
		string result = string.Empty;
		if (stringBuilder.Length > 0)
		{
			string urlToEncode = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalLayoutsUrl(user, "QuickLinks.aspx") + "?Mode=Suggestion&Data=" + text;
			string valueToEncode3 = StringResourceManager.GetString("Email_Suggestions_Colleague");
			StringBuilder stringBuilder2 = new StringBuilder();
			stringBuilder2.AppendLine("<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\">");
			stringBuilder2.AppendLine("<div style=\"font-size: 1.2em;\">" + SPHttpUtility.NoEncode(valueToEncode3) + "</div><br/>");
			stringBuilder2.AppendLine(stringBuilder.ToString());
			stringBuilder2.AppendLine("<br/>");
			stringBuilder2.AppendLine("<a href='" + SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(urlToEncode)) + "' >" + SPHttpUtility.NoEncode(StringResourceManager.GetString("Email_AllColleagueSuggestions_Text")) + "</a><br/>");
			stringBuilder2.AppendLine("</div><br/>");
			stringBuilder2.AppendLine(GetAddColleagueEmailHelpText(user));
			stringBuilder2.AppendLine("<br/>");
			result = stringBuilder2.ToString();
		}
		return result;
	}

	internal static string GetAddColleagueEmailHelpText(UserProfile user)
	{
		string urlToEncode = UrlUtility.EnsureTrailingSlash(user.UserProfileManager.MySiteHostUrl) + "default.aspx";
		string valueToEncode = StringResourceManager.GetString("Email_Suggestions_ColleagueHeader1");
		string format = StringResourceManager.GetString("Email_Suggestions_ColleagueHeader2");
		format = string.Format(CultureInfo.CurrentCulture, format, new object[2]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(user.PublicUrl.AbsoluteUri)),
			SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(urlToEncode))
		});
		return "<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\"><div style=\"font-size: 1.2em;\">" + SPHttpUtility.NoEncode(valueToEncode) + "</div>" + SPHttpUtility.NoEncode(format) + "</div>";
	}

	private static string GenerateKeywordEmailBodyV4(string[] arrKeywords, UserProfile user)
	{
		string valueToEncode = StringResourceManager.GetString("Email_Suggestions_Keyword");
		StringBuilder stringBuilder = new StringBuilder();
		string urlToEncode = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalLayoutsUrl(user, "EditProfile.aspx") + "?keywords=1";
		string urlToEncode2 = UrlUtility.EnsureTrailingSlash(user.UserProfileManager.MySiteHostUrl) + "default.aspx";
		stringBuilder.AppendLine("<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\">");
		stringBuilder.AppendLine("<div style=\"font-size: 1.2em;\">" + SPHttpUtility.NoEncode(valueToEncode) + "</div><br/>");
		foreach (string valueToEncode2 in arrKeywords)
		{
			stringBuilder.AppendLine("<div>");
			stringBuilder.AppendLine(SPHttpUtility.HtmlEncode(valueToEncode2));
			stringBuilder.AppendLine("</div>");
		}
		stringBuilder.AppendLine("<br/>");
		stringBuilder.AppendLine("<a href='" + SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(urlToEncode)) + "'>" + SPHttpUtility.NoEncode(StringResourceManager.GetString("Email_AllKeywordSuggestions_Text")) + "</a><br/>");
		stringBuilder.AppendLine("</div><br/>");
		string valueToEncode3 = StringResourceManager.GetString("Email_Suggestions_KeywordHeader1");
		string format = StringResourceManager.GetString("Email_Suggestions_KeywordHeader2");
		format = string.Format(CultureInfo.CurrentCulture, format, new object[2]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(user.PublicUrl.ToString())),
			SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(urlToEncode2))
		});
		format = "<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\"><div style=\"font-size: 1.2em;\">" + SPHttpUtility.NoEncode(valueToEncode3) + "</div>" + SPHttpUtility.NoEncode(format) + "</div>";
		stringBuilder.AppendLine(format);
		stringBuilder.AppendLine("</div>");
		return stringBuilder.ToString();
	}

	private static string GetMySiteEmailSuggestionHelpV4(UserProfile user)
	{
		string text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalLayoutsUrl(user, "EditProfile.aspx") + "?emailpref=1";
		string text2 = UrlUtility.EnsureTrailingSlash(user.UserProfileManager.MySiteHostUrl) + "default.aspx";
		string mySitePortalLayoutsUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetMySitePortalLayoutsUrl(user, "help.aspx");
		mySitePortalLayoutsUrl = UrlUtility.SafeAppendQueryStringParameter(mySitePortalLayoutsUrl, "Lcid", CultureInfo.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture));
		mySitePortalLayoutsUrl = UrlUtility.SafeAppendQueryStringParameter(mySitePortalLayoutsUrl, "Key", "WSSEndUSer_SuggestedKeyWords");
		mySitePortalLayoutsUrl = UrlUtility.SafeAppendQueryStringParameter(mySitePortalLayoutsUrl, "ShowNav", "true");
		string valueToEncode = StringResourceManager.GetString("Email_SuggestionHelp_Text1");
		string format = StringResourceManager.GetString("Email_SuggestionHelp_Text2");
		format = string.Format(CultureInfo.CurrentCulture, format, new object[3] { mySitePortalLayoutsUrl, text, text2 });
		return "<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\"><div style=\"font-size: 1.2em;\">" + SPHttpUtility.NoEncode(valueToEncode) + "</div>" + SPHttpUtility.NoEncode(format) + "</div>";
	}

	internal static string GetMySiteEmailFooterTextV4()
	{
		return "<br/><div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\">" + StringResourceManager.GetString("Email_Footer_Text") + "</div>";
	}
}
