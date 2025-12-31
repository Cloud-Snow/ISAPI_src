using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Text;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

internal static class FeedNotificationUtils
{
	internal static void AddSocialPostNotification(SPWeb web, SPSocialPostCreationData postData)
	{
		if (web != null)
		{
			SPUser currentUser = web.CurrentUser;
			if (currentUser != null)
			{
				CommonFeedNotificationUtils.AddFeedNotification(currentUser, web, ActivitiesPrivacyOptions.DiscussionPost, postData);
			}
		}
	}

	public static void AddCommunityBestReplyNotification(SPWeb web, SPListItem listItem, SPListItem memberItem)
	{
		if (web == null)
		{
			return;
		}
		SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(web, memberItem[CommunitiesConstants.MemberFieldName] as string);
		if (sPFieldUserValue == null)
		{
			return;
		}
		SPUser user = sPFieldUserValue.User;
		if (user != null)
		{
			string securityUrl = null;
			List<SPSocialPostDefinitionDataItem> definitionDataItems = new List<SPSocialPostDefinitionDataItem>();
			definitionDataItems.Add(CommonFeedNotificationUtils.GetDataItemForListItem(web, listItem, out securityUrl, "{Post}"));
			definitionDataItems.Add(CommonFeedNotificationUtils.GetDataItemForSite(web));
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				CommonFeedNotificationUtils.AddFeedNotification(user, web, "Microsoft.SharePoint.Microfeed.CommunityBestReply", ActivitiesPrivacyOptions.DiscussionPost, definitionDataItems.ToArray(), new Uri(securityUrl));
			});
		}
	}

	public static void AddCommunityNewMemberNotification(SPWeb web)
	{
		if (web != null)
		{
			SPUser currentUser = web.CurrentUser;
			if (currentUser != null)
			{
				List<SPSocialPostDefinitionDataItem> list = new List<SPSocialPostDefinitionDataItem>();
				list.Add(CommonFeedNotificationUtils.GetDataItemForSite(web));
				CommonFeedNotificationUtils.AddFeedNotification(currentUser, web, "Microsoft.SharePoint.Microfeed.CommunityNewMember", ActivitiesPrivacyOptions.DiscussionPost, list.ToArray(), new Uri(web.Url));
			}
		}
	}

	public static void AddCommunityLevelChangeNotification(SPWeb web, SPListItem memberItem, int newLevel)
	{
		if (web == null)
		{
			return;
		}
		SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(web, memberItem[CommunitiesConstants.MemberFieldName] as string);
		if (sPFieldUserValue == null)
		{
			return;
		}
		SPUser user = sPFieldUserValue.User;
		if (user != null)
		{
			List<SPSocialPostDefinitionDataItem> definitionDataItems = new List<SPSocialPostDefinitionDataItem>();
			definitionDataItems.Add(CommonFeedNotificationUtils.GetDataItemForSite(web));
			definitionDataItems.Add(new SPSocialPostDefinitionDataItem
			{
				ItemType = SPSocialPostDefinitionDataItemType.Text,
				PlaceholderName = "{Level}",
				Text = newLevel.ToString(CultureInfo.InvariantCulture)
			});
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				CommonFeedNotificationUtils.AddFeedNotification(user, web, "Microsoft.SharePoint.Microfeed.CommunityLevelChange", ActivitiesPrivacyOptions.DiscussionPost, definitionDataItems.ToArray(), new Uri(web.Url));
			});
		}
	}

	public static void AddNewBlogNotification(SPWeb web, SPListItem listItem, string newTitle)
	{
		if (web == null)
		{
			return;
		}
		SPUser user = GetAuthor(web, listItem);
		if (user == null)
		{
			return;
		}
		string securityUrl = null;
		List<SPSocialPostDefinitionDataItem> definitionDataItems = new List<SPSocialPostDefinitionDataItem>();
		definitionDataItems.Add(CommonFeedNotificationUtils.GetDataItemForListItem(web, listItem, out securityUrl, "{Blog}", newTitle));
		definitionDataItems.Add(CommonFeedNotificationUtils.GetDataItemForSite(web));
		if (web.CurrentUser != null && !web.CurrentUser.UserToken.CompareUser(user.UserToken))
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				CommonFeedNotificationUtils.AddFeedNotification(user, web, "Microsoft.SharePoint.Microfeed.NewBlogPost", ActivitiesPrivacyOptions.BlogPost, definitionDataItems.ToArray(), new Uri(securityUrl));
			});
		}
		else
		{
			CommonFeedNotificationUtils.AddFeedNotification(user, web, "Microsoft.SharePoint.Microfeed.NewBlogPost", ActivitiesPrivacyOptions.BlogPost, definitionDataItems.ToArray(), new Uri(securityUrl));
		}
	}

	private static bool ShouldSendReplyNotification(SPWeb communityWeb, SPListItem reply, SPUser topicAuthor)
	{
		bool flag = true;
		string value = string.Empty;
		if (reply.Fields.Contains(SPBuiltInFieldId.EmailSender))
		{
			value = reply[SPBuiltInFieldId.EmailSender] as string;
		}
		flag &= string.IsNullOrEmpty(value);
		SPUser author = GetAuthor(communityWeb, reply);
		return flag & (topicAuthor != null && author != null && !topicAuthor.UserToken.CompareUser(author.UserToken));
	}

	public static bool SendEmailNotificationOnReply(SPWeb communityWeb, SPListItem topic, SPListItem reply)
	{
		bool flag = false;
		try
		{
			SPUser author = GetAuthor(communityWeb, topic);
			if (ShouldSendReplyNotification(communityWeb, reply, author))
			{
				UserProfile userProfile = CommonFeedNotificationUtils.GetUserProfile(communityWeb, author);
				if (userProfile != null && (userProfile.EmailOptin & 0x40) == 0)
				{
					UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(CommonFeedNotificationUtils.GetServiceContext(communityWeb));
					string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, userProfile.PartitionID);
					using SPSite sPSite = new SPSite(mySitePortalUrl);
					MailMessage mailMessage = null;
					try
					{
						string mySiteEmailSenderName = proxy.GetMySiteEmailSenderName(userProfile.PartitionID);
						mailMessage = CreateReplyNotificationMailMessage(sPSite.RootWeb, mySiteEmailSenderName, communityWeb, author, topic, reply, mySitePortalUrl);
						using SPSmtpClient smtpClient = new SPSmtpClient(communityWeb.Site);
						flag = SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage);
						if (!flag)
						{
							ULS.SendTraceTag(1950362u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedNotificationUtils.SendEmailNotificationOnReply: Failed to send email to {0}", mailMessage.To.ToString());
						}
					}
					finally
					{
						if (mailMessage != null)
						{
							SPMailMessageHelper.DisposeAttachmentStreams(mailMessage);
							mailMessage.Dispose();
						}
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1950363u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "FeedNotificationUtils.SendEmailNotificationOnReply(): exception while sending email notification: {0}", ex.ToString());
		}
		return flag;
	}

	private static MailMessage CreateReplyNotificationMailMessage(SPWeb mySiteHostRootWeb, string mySiteEmailSenderName, SPWeb communityWeb, SPUser topicAuthor, SPListItem topic, SPListItem reply, string mySiteHostUrl)
	{
		string email = topicAuthor.Email;
		using (new SPMonitoredScope("CreateReplyNotificationMailMessage (recipient: " + email + ")"))
		{
			CultureInfo emailCultureForRecipient = SPMailMessageHelper.GetEmailCultureForRecipient(communityWeb, email);
			SPUser author = GetAuthor(communityWeb, reply);
			UserProfile userProfile = CommonFeedNotificationUtils.GetUserProfile(communityWeb, author);
			string personalUrl = string.Empty;
			if (userProfile != null)
			{
				personalUrl = userProfile.PersonalUrl.ToString();
			}
			string text = topic[SPBuiltInFieldId.Title].ToString();
			string topicUrl = SPUrlUtility.CombineUrl(communityWeb.Url, topic.Url);
			SPListItem itemById = communityWeb.SiteUserInfoList.GetItemById(author.ID);
			if (itemById != null)
			{
				string text2 = (string)itemById[SPBuiltInFieldId.Title];
				List<EmbeddedAttachment> list = new List<EmbeddedAttachment>();
				string subject = string.Format(emailCultureForRecipient, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetStringWithCultureInfo(Microsoft.SharePoint.Portal.WebControls.LocStringId.Discussion_ReplyNotification_Subject, emailCultureForRecipient), new object[2] { text2, text });
				StringBuilder stringBuilder = new StringBuilder();
				AppendTitleHtml(stringBuilder, emailCultureForRecipient, topicUrl, text, text2);
				AppendEmailDescription(stringBuilder, emailCultureForRecipient, text2, list, itemById, reply, personalUrl);
				AppendDiscussionLinkHtml(stringBuilder, emailCultureForRecipient, topicUrl);
				AppendEmailFooter(stringBuilder, emailCultureForRecipient, mySiteHostUrl);
				MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(mySiteHostRootWeb, author.Email, author.Name, useSenderAddressAsFromAddress: false, email, emailCultureForRecipient, subject, string.Empty, stringBuilder.ToString(), string.Empty, list);
				if (UserProfileGlobal.TryCreateMailAddress(mySiteEmailSenderName, out var mailAddress))
				{
					socialNotificationMailMessage.From = mailAddress;
				}
				return socialNotificationMailMessage;
			}
			ULS.SendTraceTag(1950364u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "FeedNotificationUtils.CreateReplyNotificationMailMessage: UserInfoListItem is null");
			return null;
		}
	}

	private static void AppendEmailDescription(StringBuilder descriptionBuilder, CultureInfo emailCulture, string replyAuthorPreferredName, List<EmbeddedAttachment> embeddedImages, SPListItem userInfoListItem, SPListItem reply, string personalUrl)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: #3b3b3b; margin-bottom: 16px;\">", new object[2]
		{
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontSize", emailCulture),
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontFamily", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.AppendFormat(emailCulture, "<table border=\"0\" cellspacing=\"0\" cellpadding=\"4\" dir=\"{0}\">", new object[1] { SPResource.GetString(emailCulture, "DirectionDirValue") });
		descriptionBuilder.Append("<tr>");
		descriptionBuilder.AppendFormat(emailCulture, "<td align=\"{0}\" valign=\"top\" width=\"0\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		string text = (string)userInfoListItem[SPBuiltInFieldId.Picture];
		string text2 = "ReplyAuthorPicture";
		Stream stream = null;
		if (!string.IsNullOrEmpty(text))
		{
			SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(text);
			stream = SPMailMessageHelper.AddImageAttachmentFromContentDatabase(sPFieldUrlValue.Url, text2, embeddedImages);
		}
		else
		{
			stream = SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("person.gif", text2, embeddedImages);
		}
		if (stream != null)
		{
			descriptionBuilder.AppendFormat(emailCulture, "<img src=\"cid:{0}\" width=\"48\" />", new object[1] { text2 });
		}
		descriptionBuilder.AppendFormat(emailCulture, "</td><td align=\"{0}\" valign=\"top\">", new object[1] { SPResource.GetString(emailCulture, "AlignLeft") });
		descriptionBuilder.Append("<div>");
		descriptionBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { personalUrl });
		descriptionBuilder.Append(SPHttpUtility.HtmlEncode(replyAuthorPreferredName));
		descriptionBuilder.Append("</a>");
		descriptionBuilder.Append("</div>");
		descriptionBuilder.Append("<div>");
		descriptionBuilder.Append(reply[SPBuiltInFieldId.Body].ToString());
		descriptionBuilder.Append("</div>");
		descriptionBuilder.Append("</td></tr>");
		descriptionBuilder.Append("</table>");
		descriptionBuilder.Append("</div>");
	}

	private static void AppendTitleHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, string topicUrl, string topicTitle, string replyAuthorPreferredName)
	{
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: #3b3b3b; margin-bottom: 16px;\">", new object[2]
		{
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontSize", emailCulture),
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_DefaultFontFamily", emailCulture).Replace('"', '\'')
		});
		string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2] { topicUrl, topicTitle });
		htmlBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetStringWithCultureInfo(Microsoft.SharePoint.Portal.WebControls.LocStringId.Discussion_ReplyNotification_Subject, emailCulture)), new object[2] { replyAuthorPreferredName, text });
		htmlBuilder.Append("</div>");
	}

	private static void AppendDiscussionLinkHtml(StringBuilder htmlBuilder, CultureInfo emailCulture, string topicUrl)
	{
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: #3b3b3b; margin-bottom: 24px;\">", new object[2]
		{
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ThreadLinkFontSize", emailCulture),
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_ThreadLinkFontFamily", emailCulture).Replace('"', '\'')
		});
		htmlBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			topicUrl,
			SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetStringWithCultureInfo(Microsoft.SharePoint.Portal.WebControls.LocStringId.Discussion_ReplyNotification_SeeDiscussion, emailCulture))
		});
		htmlBuilder.Append("</div>");
	}

	private static void AppendEmailFooter(StringBuilder htmlBuilder, CultureInfo emailCulture, string mySiteHostUrl)
	{
		htmlBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; background-color: #ddd; padding: 4px;\">", new object[2]
		{
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_FooterFontSize", emailCulture),
			Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_MicroFeed_FooterFontFamily", emailCulture).Replace('"', '\'')
		});
		string text = mySiteHostUrl + "/" + SPUtility.ContextLayoutsFolder + "/EditProfile.aspx?emailpref=1";
		htmlBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Internal.Resources.StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FooterV15", emailCulture)), new object[2]
		{
			string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { text }),
			"</a>"
		});
		htmlBuilder.Append("</div>");
	}

	public static SPUser GetAuthor(SPWeb web, SPListItem item)
	{
		SPUser result = null;
		string text = item[SPBuiltInFieldId.Author].ToString();
		if (!string.IsNullOrEmpty(text))
		{
			SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(web, text);
			if (sPFieldUserValue != null && sPFieldUserValue.User != null)
			{
				result = sPFieldUserValue.User;
			}
		}
		return result;
	}

	public static void AddEventReceiver(SPEventReceiverDefinitionCollection eventReceivers, Type receiverType, SPEventReceiverType type, int sequenceNumber, SPEventReceiverSynchronization synchronization)
	{
		if (!HasEventReceiver(eventReceivers, receiverType.FullName, type))
		{
			SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers.Add();
			sPEventReceiverDefinition.Name = receiverType.FullName;
			sPEventReceiverDefinition.Type = type;
			sPEventReceiverDefinition.Assembly = receiverType.Assembly.FullName;
			sPEventReceiverDefinition.Class = receiverType.FullName;
			sPEventReceiverDefinition.SequenceNumber = sequenceNumber;
			sPEventReceiverDefinition.Synchronization = synchronization;
			sPEventReceiverDefinition.Update();
		}
	}

	private static bool HasEventReceiver(SPEventReceiverDefinitionCollection eventReceivers, string name, SPEventReceiverType type)
	{
		bool result = false;
		for (int i = 0; i < eventReceivers.Count; i = checked(i + 1))
		{
			if (eventReceivers[i].Name == name && eventReceivers[i].Type == type)
			{
				result = true;
			}
		}
		return result;
	}
}
