using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Email;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Groups;
using Microsoft.SharePoint.Sharing;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

internal static class SPSharingEmailHelper
{
	private class SendSharingMailMessageStateObsolete
	{
		internal readonly IEnumerable<System.Net.Mail.MailMessage> MailMessages;

		internal readonly Guid SiteId;

		internal readonly bool EmailImproSlapiOn;

		internal readonly SPUserToken CurrentUserToken;

		internal readonly SPUserInfo? CurrentUserInfo;

		internal readonly bool UseEwsIfFromCurrentUser;

		internal SendSharingMailMessageStateObsolete(IEnumerable<System.Net.Mail.MailMessage> mailMessages, Guid siteId, bool emailImproSlapiOn, SPContext context, bool useEwsIfFromCurrentUser)
		{
			MailMessages = mailMessages;
			SiteId = siteId;
			EmailImproSlapiOn = emailImproSlapiOn;
			SPUser sPUser = ((context != null && context.Web != null) ? context.Web.CurrentUser : null);
			if (sPUser != null)
			{
				CurrentUserToken = sPUser.UserToken;
				CurrentUserInfo = new SPUserInfo
				{
					LoginName = sPUser.LoginName,
					Name = sPUser.Name,
					Email = sPUser.Email,
					Notes = sPUser.Notes
				};
			}
			else
			{
				CurrentUserToken = null;
				CurrentUserInfo = null;
			}
			UseEwsIfFromCurrentUser = useEwsIfFromCurrentUser;
		}
	}

	private class SendSharingMailMessageState
	{
		internal readonly IEnumerable<MailMessageData> MailMessages;

		internal readonly Guid SiteId;

		internal readonly bool EmailImproSlapiOn;

		internal readonly SPUserToken CurrentUserToken;

		internal readonly SPUserInfo? CurrentUserInfo;

		internal readonly bool UseEwsIfFromCurrentUser;

		internal readonly bool replaceFollowWithDelve;

		internal readonly string SenderName;

		internal readonly DelegateControl DelveLinkGeneratorControl;

		internal readonly string MySiteHostUrl;

		internal readonly HttpWebRequest AadHttpWebRequest;

		internal readonly bool IsAadObjectSupportEnabled;

		internal readonly string UserName;

		internal readonly Guid TenantId;

		internal SendSharingMailMessageState(IEnumerable<MailMessageData> mailMessages, Guid siteId, bool emailImproSlapiOn, SPContext context, bool useEwsIfFromCurrentUser, bool replaceFollowWithDelve, string senderName, HttpWebRequest aadHttpWebRequest, DelegateControl dc, bool isAadObjectSupportEnabled, string userName, Guid tenantId)
		{
			MailMessages = mailMessages;
			SiteId = siteId;
			EmailImproSlapiOn = emailImproSlapiOn;
			SPUser sPUser = ((context != null && context.Web != null) ? context.Web.CurrentUser : null);
			if (sPUser != null)
			{
				CurrentUserToken = sPUser.UserToken;
				CurrentUserInfo = new SPUserInfo
				{
					LoginName = sPUser.LoginName,
					Name = sPUser.Name,
					Email = sPUser.Email,
					Notes = sPUser.Notes
				};
			}
			else
			{
				CurrentUserToken = null;
				CurrentUserInfo = null;
			}
			UseEwsIfFromCurrentUser = useEwsIfFromCurrentUser;
			this.replaceFollowWithDelve = replaceFollowWithDelve;
			SenderName = senderName;
			AadHttpWebRequest = aadHttpWebRequest;
			DelveLinkGeneratorControl = dc;
			IsAadObjectSupportEnabled = isAadObjectSupportEnabled;
			UserName = userName;
			TenantId = tenantId;
			MySiteHostUrl = MySiteUtility.GetMySiteHostUrl();
		}
	}

	private class MailMessageData
	{
		internal System.Net.Mail.MailMessage MailMessage;

		internal int FollowLinkLength;

		internal CultureInfo EmailCulture;

		internal bool IsInternalMail;
	}

	internal static string SENDER_PICTURE_CONTENT_ID = "SenderPicture";

	internal static string DOCUMENT_PREVIEW_CONTENT_ID = "DocumentPreview";

	internal static string BRANDING_ID = "AdvertisingBranding";

	internal static string FollowSiteQuery = "FollowSite";

	internal static string FollowDocQuery = "FollowDocument";

	internal static string SiteNameQuery = "SiteName";

	internal static string ItemIDQuery = "ItemID";

	internal static string ListIDQuery = "ListID";

	internal static string DocNameQuery = "DocName";

	internal static string ApproveAccessRequestActionQuery = "ApproveAccessRequest";

	internal static string AccessRequestIDQuery = "AccessRequestID";

	internal static bool SendRequestorNotification(SPCachedItemEventProperties eventProperties, string objRequestedTitle, SPUser reqByUser, SPUser reqForUser, string message, bool isMessageUpdate, int status)
	{
		ULS.SendTraceTag(7094549u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendRequestorNotification: Start");
		try
		{
			SPWeb web = eventProperties.Web;
			if (web == null || reqByUser == null || reqForUser == null)
			{
				return false;
			}
			SPListItem listItem = eventProperties.ListItem;
			SPObjectType requestedType = SPAccessRequestsUtility.DetermineSPObjectTypeRequested(listItem);
			bool isRequestOnBehalfMode = reqByUser.ID != reqForUser.ID;
			string text = reqForUser.Name;
			if (string.IsNullOrEmpty(text))
			{
				text = reqForUser.LoginName;
			}
			string strSubject = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_EmailSubjectToRequestor", objRequestedTitle);
			string bodyForEmailToRequestor = GetBodyForEmailToRequestor(listItem, requestedType, web, isMessageUpdate, status);
			if (!isMessageUpdate)
			{
				message = GetRequestorStatusChangeMessage(objRequestedTitle, text, isRequestOnBehalfMode, status);
			}
			return SendAccessRequestsEmail(eventProperties, null, message, reqByUser, null, strSubject, bodyForEmailToRequestor);
		}
		catch (SPException exception)
		{
			LogException("SendRequestorNotification", exception);
			return false;
		}
	}

	internal static bool SendSiteOwnerNotification(SPCachedItemEventProperties eventProperties, string objRequestedTitle, SPUser reqByUser, SPUser reqForUser, string message)
	{
		ULS.SendTraceTag(7094550u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendSiteOwnerNotification: Start");
		try
		{
			SPWeb web = eventProperties.Web;
			if (web == null || reqByUser == null || reqForUser == null)
			{
				return false;
			}
			string text = string.Empty;
			string[] array = null;
			if (SPContext.Current != null)
			{
				string text2 = web.AllProperties["GroupId"] as string;
				if (!string.IsNullOrEmpty(text2))
				{
					array = TryGetGroupAdminMailAddresses(text2, web);
					if (array == null)
					{
						return false;
					}
				}
				else
				{
					text = web.GetRequestAccessEmail();
				}
			}
			else
			{
				text = web.GetRequestAccessEmail();
			}
			string b = SPResource.GetString(CultureInfo.CurrentUICulture, "SomeoneExampleCom");
			if (array == null && string.Equals(text, b, StringComparison.OrdinalIgnoreCase))
			{
				if (web.Site != null && web.Site.Owner != null && !string.IsNullOrEmpty(web.Site.Owner.Email))
				{
					text = web.Site.Owner.Email;
				}
				if (string.Equals(text, b, StringComparison.OrdinalIgnoreCase))
				{
					ULS.SendTraceTag(7094551u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Failed to send access request email, neither the specified access request email address nor the site collection owner have a valid email address. Address must be something other than 'someone@example.com'.");
					return false;
				}
			}
			string text3 = reqByUser.Name;
			if (string.IsNullOrEmpty(text3))
			{
				text3 = reqByUser.LoginName;
			}
			string text4 = reqForUser.Name;
			if (string.IsNullOrEmpty(text4))
			{
				text4 = reqForUser.LoginName;
			}
			string empty = string.Empty;
			empty = ((reqByUser.ID == reqForUser.ID) ? GetSharingEmailSubjectForAccessRequest(objRequestedTitle, text3) : GetSharingEmailSubjectForAccessRequestOnBehalf(text3, objRequestedTitle, text4));
			string empty2 = string.Empty;
			SPListItem listItem = eventProperties.ListItem;
			int valueAsInt = 0;
			bool flag = SPAccessRequestsUtility.TryParseValueAsInt(listItem[SPAccessRequestsUtility.FieldIds.PermissionLevelRequested], out valueAsInt);
			bool flag2 = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AccessRequestOneClickEmailApproval);
			if (SPContext.Current != null && flag2 && flag)
			{
				string accReqID = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestId];
				empty2 = GetBodyForOneClickApprovalEmailToSiteOwner(web, accReqID);
			}
			else
			{
				empty2 = GetBodyForEmailToSiteOwner(web);
			}
			if (array == null)
			{
				return SendAccessRequestsEmail(eventProperties, reqByUser, message, null, text, empty, empty2);
			}
			bool flag3 = false;
			string[] array2 = array;
			foreach (string recipientEmailAddress in array2)
			{
				try
				{
					flag3 |= SendAccessRequestsEmail(eventProperties, reqByUser, message, null, recipientEmailAddress, empty, empty2);
				}
				catch (FormatException ex)
				{
					ULS.SendTraceTag(8185812u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, $"FormatException thrown sending access request email to one owner out of many: {ex.ToString()}");
				}
			}
			return flag3;
		}
		catch (SPException exception)
		{
			LogException("SendSiteOwnerNotification", exception);
			return false;
		}
	}

	private static string[] TryGetGroupAdminMailAddresses(string groupIdStr, SPWeb web)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("GetGroupMailForSiteOwnerNotification", TaggingUtilities.ReserveTag(8185813u), TaggingUtilities.ReserveTag(8185814u), TaggingUtilities.ReserveTag(8185815u));
		try
		{
			if (Guid.TryParse(groupIdStr, out var result))
			{
				string[] groupAdminEmails = FederatedDirectoryUtilities.GetGroupAdminEmails(result, web);
				if (groupAdminEmails.Length == 0)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8185816u), "No group admin emails were returned at all");
					return null;
				}
				sPReliabilityMonitor.Success();
				return groupAdminEmails;
			}
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8185817u), "GroupId was not a valid Guid");
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8185818u), ex);
		}
		return null;
	}

	private static string GetSharingEmailSubjectForAccessRequestOnBehalf(string reqByDisplayName, string objRequestedTitle, string reqForUserDisplayName)
	{
		return SPResource.GetString(CultureInfo.CurrentUICulture, "AccReqOnBehalf_EmailSubjectToOwner", reqByDisplayName, objRequestedTitle, reqForUserDisplayName);
	}

	internal static bool TryGetInvitationLink(SPCachedItemEventProperties properties, out Uri invitationLink)
	{
		bool flag = false;
		invitationLink = null;
		try
		{
			if (properties == null)
			{
				ULS.SendTraceTag(7094552u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: parameters properties is null.");
				return false;
			}
			SPListItem listItem = properties.ListItem;
			SPWeb web = properties.Web;
			return TryGetInvitationLink(web, listItem, out invitationLink);
		}
		catch (SPException exception)
		{
			LogException("TryGetInvitationLink", exception);
			return false;
		}
	}

	internal static bool TryGetInvitationLink(SPWeb web, SPListItem item, out Uri invitationLink)
	{
		bool result = false;
		invitationLink = null;
		try
		{
			if (web == null)
			{
				ULS.SendTraceTag(7094553u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: parameter web is null.");
				return false;
			}
			if (item == null)
			{
				ULS.SendTraceTag(7094554u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: parameter item is null.");
				return false;
			}
			RequestedObjectInfo requestedObjectInfo = SPAccessRequestsOperationHandler.FindUniquelyPermissionedObjectRequested(item, web);
			if (requestedObjectInfo.Site == null)
			{
				ULS.SendTraceTag(7094555u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: Could not get site object.");
			}
			else if (!requestedObjectInfo.Site.ShareByEmailEnabled)
			{
				ULS.SendTraceTag(7094556u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "TryGetInvitationLink: ShareByEmail is disabled.");
			}
			else
			{
				string text = (string)item[SPAccessRequestsUtility.FieldIds.RequestId];
				if (string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(7094557u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: Invitation id is empty.");
				}
				else
				{
					invitationLink = SPAccessRequestsUtility.GetInvitationLink(web, requestedObjectInfo.List, requestedObjectInfo.ListItem, text);
					if (null == invitationLink)
					{
						ULS.SendTraceTag(7094558u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "TryGetInvitationLink: Could not get invitation link.");
					}
					else
					{
						result = true;
					}
				}
			}
		}
		catch (SPException exception)
		{
			LogException("TryGetInvitationLink", exception);
			result = false;
		}
		return result;
	}

	internal static bool SendInvitation(SPCachedItemEventProperties properties, bool isMessageUpdate)
	{
		try
		{
			bool result = false;
			SPListItem listItem = properties.ListItem;
			SPWeb web = properties.Web;
			RequestedObjectInfo requestedObjectInfo = SPAccessRequestsOperationHandler.FindUniquelyPermissionedObjectRequested(listItem, web);
			if (requestedObjectInfo.Site != null && requestedObjectInfo.Site.ShareByEmailEnabled)
			{
				SPUser user = null;
				int userId = (int)listItem[SPAccessRequestsUtility.FieldIds.RequestedByUserId];
				if (SPAccessRequestsUtility.TryGetSiteSPUserFromId(web, userId, out user))
				{
					string name = user.Name;
					string text = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedFor];
					string messageBody = GetMessageBody(listItem);
					string text2 = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestedObjectTitle];
					string invitationId = (string)listItem[SPAccessRequestsUtility.FieldIds.RequestId];
					Uri invitationLink = SPAccessRequestsUtility.GetInvitationLink(web, requestedObjectInfo.List, requestedObjectInfo.ListItem, invitationId);
					string text3 = ((invitationLink != null) ? invitationLink.AbsoluteUri : null);
					ULS.SendTraceTag(7094559u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Getting invitation email provider to send an invitation to '{0}'", text);
					ISendInvitationMail invitationMailSender = SendInvitationMailProvider.InvitationMailSender;
					if (invitationMailSender == null)
					{
						ULS.SendTraceTag(7094560u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Sending invitations is not supported in this configuration");
						throw new InvalidOperationException("Failed to send an invitation email");
					}
					if (requestedObjectInfo.ListItem != null)
					{
						AnonymousLinkType anonymousLinkType;
						string sharingLinkFromInvitation = SPAccessRequestsUtility.GetSharingLinkFromInvitation(properties, requestedObjectInfo.SecurableObject, out anonymousLinkType);
						result = (string.IsNullOrEmpty(sharingLinkFromInvitation) ? invitationMailSender.SendAuthenticatedItemSharingMail(name, text, messageBody, text2, text3) : invitationMailSender.SendAnonymousItemSharingMail(name, text, messageBody, text2, sharingLinkFromInvitation, text3));
					}
					else
					{
						result = invitationMailSender.SendSiteSharingMail(name, text, messageBody, text2, text3);
					}
				}
			}
			else
			{
				ULS.SendTraceTag(7094561u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Target resource is in a site where share-by-email is not enabled.  Invitation email will not be sent.");
			}
			return result;
		}
		catch (SPException exception)
		{
			LogException("SendInvitation", exception);
			return false;
		}
	}

	internal static string GetMessageBody(SPListItem listitem)
	{
		string text;
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.ExtendedWelcomeEmailBody))
		{
			try
			{
				text = listitem[SPAccessRequestsUtility.FieldIds.ExtendedWelcomeEmailBody] as string;
			}
			catch (ArgumentException ex)
			{
				ULS.SendExceptionTag(7094562u, ULSCat.msoulscat_WSS_General, ex, "Exception getting the value of the ExtendedWelcomeEmailBody.");
				text = null;
			}
			if (string.IsNullOrEmpty(text))
			{
				text = listitem[SPAccessRequestsUtility.FieldIds.WelcomeEmailBody] as string;
				ULS.ShipAssertTag(7094563u, ULSCat.msoulscat_WSS_General, text != null && text.Length < 255, "ExtendedWelcomeBodyField: For some reason we could not get any text out of the ExtendedWelcomeEmailBody field.  We have fallen back to getting the text out of the WelcomeEmailBody field but this field is limited to just {0} chars.  The text we got out of this field is exactly {1} chars.  This means that it is likly that we had to trim the full text to get it to fit into the WelcomeEmailBody field which is is of type SPFieldType.Text.  \nIf an OCE ever gets this message because a customer has noticed there welcomeEmailBody text has been clipped here are a few things you should check out: \n \t1) Check to make sure that the ExtendedWelcomeEmailBody flight is on. \n\t2) Check to see if the AccessRequest list has the field ExtendedWelcomeEmailBody field. \n\t3) Check to see that the ExtendedWelcomeEmailBody field is of type SPFieldType.Note. \n", 255.ToString(CultureInfo.InvariantCulture), (text != null) ? text.Length.ToString(CultureInfo.InvariantCulture) : "NaN");
			}
		}
		else
		{
			text = (string)listitem[SPAccessRequestsUtility.FieldIds.WelcomeEmailBody];
		}
		return text;
	}

	internal static void SendResourceIsAvailableNotification(SPWeb web, SPSecurableObject objRequested, string customMessage, List<SPUser> userList, List<string> externalEmailAddressList, string anonymousUrl, SPUser sender, bool ccSender, CachedSenderInformation senderInfo = null)
	{
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveAadObjectSupport))
		{
			SendResourceIsAvailableNotificationInternal(web, objRequested, customMessage, userList, externalEmailAddressList, anonymousUrl, sender, ccSender, senderInfo);
		}
		else
		{
			SendResourceIsAvailableNotificationObsolete(web, objRequested, customMessage, userList, externalEmailAddressList, anonymousUrl, sender, ccSender, senderInfo);
		}
	}

	internal static void SendResourceIsAvailableNotificationObsolete(SPWeb web, SPSecurableObject objRequested, string customMessage, List<SPUser> userList, List<string> externalEmailAddressList, string anonymousUrl, SPUser sender, bool ccSender, CachedSenderInformation senderInfo = null)
	{
		if ((userList == null || userList.Count == 0) && (externalEmailAddressList == null || externalEmailAddressList.Count == 0))
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(7094592u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::SendResourceIsAvailableNotification: No recipients found, userList{0}, externalEmailAddressList{1}", (userList == null) ? "=[[null]]" : ".Count=0", (externalEmailAddressList == null) ? "=[[null]]" : ".Count=0");
			}
			return;
		}
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU25) && externalEmailAddressList != null && externalEmailAddressList.Count > 0)
		{
			ULS.SendTraceTag(8777875u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::SendResourceIsAvailableNotification: externalEmailAddressList contains emails");
		}
		using (new SPMonitoredScope("SPSharingEmailHelper.SendResourceIsAvailableNotification"))
		{
			if (sender == null)
			{
				sender = web.CurrentUser;
			}
			if (objRequested is SPListItem item)
			{
				if (sender != null)
				{
					SPSharingGeneratedAlerts.AddAlert(sender, item);
				}
				SPSharingGeneratedAlerts.AddAlert(userList, item);
			}
			GetSenderInfo(senderInfo, web, sender, out var senderFullName, out var _);
			GetNotificationMessageComponentsObsolete(web, objRequested, sender, out var itemTitle, out var itemDirectLinkText, out var directUrl, out var followUrl, out var delveUrl, out var _, out var sharingDefaultMessageResource, out var sharingDirectLinkResource, out var sharingFollowLinkResource, out var sharingDelveLinkResource, out var isSiteShare);
			List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AdvertiseNativeAppsInSharingEmails))
			{
				SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("sharingemaillogo.png", BRANDING_ID, embeddedAttachments);
			}
			Stream stream = null;
			Stream stream2 = null;
			bool displaySenderPicture = stream2 != null;
			bool displayPreviewImage = stream != null;
			string sharingEmailSidebarHtml = GetSharingEmailSidebarHtml(displaySenderPicture);
			Dictionary<CultureInfo, string> subjectDict = new Dictionary<CultureInfo, string>();
			Dictionary<CultureInfo, string> descriptionHtmlDict = new Dictionary<CultureInfo, string>();
			Dictionary<CultureInfo, string> customMessageHtmlDict = new Dictionary<CultureInfo, string>();
			List<System.Net.Mail.MailMessage> mailMessages = new List<System.Net.Mail.MailMessage>();
			CultureInfo currentUICulture = CultureInfo.CurrentUICulture;
			bool flag = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPGroups_SharingEmailImprovements);
			bool emailImproSlapiOn = false;
			if (flag && userList != null && userList.Count > 0)
			{
				ULS.SendTraceTag(7094593u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification(): Start email send with new behavior of 1 email for all internal users and CC sender.");
				SPReliabilityMonitorBase.WriteStartTag(7094594u, "Sharing Email Improvements");
				emailImproSlapiOn = true;
			}
			GetInternalMailToSendObsolete(web, customMessage, userList, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, delveUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, sharingDelveLinkResource, isSiteShare, embeddedAttachments, displayPreviewImage, sharingEmailSidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, mailMessages, currentUICulture, flag, ccSender);
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
			{
				StringBuilder stringBuilder = new StringBuilder();
				foreach (SPUser user in userList)
				{
					stringBuilder.Append(user.Email + ";");
				}
				ULS.SendTraceTag(7094595u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification: userList email addresses after GetInternalMailToSend(): {0}", (stringBuilder.Length == 0) ? "[[No Value]]" : stringBuilder.ToString());
			}
			GetExternalMailToSendObsolete(web, customMessage, externalEmailAddressList, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, isSiteShare, embeddedAttachments, displayPreviewImage, sharingEmailSidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, mailMessages, currentUICulture);
			ULS.SendTraceTag(7094596u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification: MailTo External Users email addresses after GetExternalMailToSend(): {0}", (externalEmailAddressList == null || externalEmailAddressList.Count == 0) ? "[[No Value]]" : string.Join(";", externalEmailAddressList.ToArray()));
			bool useEwsIfFromCurrentUser = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EnableEWSForSharingEmails) && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OutgoingMailViaDelegateControl);
			SendSharingMailMessageObsolete(mailMessages, web, emailImproSlapiOn, useEwsIfFromCurrentUser);
		}
	}

	internal static void SendResourceIsAvailableNotificationInternal(SPWeb web, SPSecurableObject objRequested, string customMessage, List<SPUser> userList, List<string> externalEmailAddressList, string anonymousUrl, SPUser sender, bool ccSender, CachedSenderInformation senderInfo = null)
	{
		if ((userList == null || userList.Count == 0) && (externalEmailAddressList == null || externalEmailAddressList.Count == 0))
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(8777876u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::SendResourceIsAvailableNotification: No recipients found, userList{0}, externalEmailAddressList{1}", (userList == null) ? "=[[null]]" : ".Count=0", (externalEmailAddressList == null) ? "=[[null]]" : ".Count=0");
			}
			return;
		}
		if (externalEmailAddressList != null && externalEmailAddressList.Count > 0)
		{
			ULS.SendTraceTag(8777877u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::SendResourceIsAvailableNotification: externalEmailAddressList contains emails");
		}
		using (new SPMonitoredScope("SPSharingEmailHelper.SendResourceIsAvailableNotification"))
		{
			if (sender == null)
			{
				sender = web.CurrentUser;
			}
			if (objRequested is SPListItem item)
			{
				if (sender != null)
				{
					SPSharingGeneratedAlerts.AddAlert(sender, item);
				}
				SPSharingGeneratedAlerts.AddAlert(userList, item);
			}
			GetSenderInfo(senderInfo, web, sender, out var senderFullName, out var _);
			GetNotificationMessageComponents(web, objRequested, out var itemTitle, out var itemDirectLinkText, out var directUrl, out var followUrl, out var _, out var sharingDefaultMessageResource, out var sharingDirectLinkResource, out var sharingFollowLinkResource, out var isSiteShare, out var useFollowOrDelveFooter);
			List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
			if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AdvertiseNativeAppsInSharingEmails))
			{
				SPMailMessageHelper.AddImageAttachmentFromLayoutsFolder("sharingemaillogo.png", BRANDING_ID, embeddedAttachments);
			}
			Stream stream = null;
			Stream stream2 = null;
			bool displaySenderPicture = stream2 != null;
			bool displayPreviewImage = stream != null;
			string sharingEmailSidebarHtml = GetSharingEmailSidebarHtml(displaySenderPicture);
			Dictionary<CultureInfo, string> subjectDict = new Dictionary<CultureInfo, string>();
			Dictionary<CultureInfo, string> descriptionHtmlDict = new Dictionary<CultureInfo, string>();
			Dictionary<CultureInfo, string> customMessageHtmlDict = new Dictionary<CultureInfo, string>();
			List<MailMessageData> mailMessages = new List<MailMessageData>();
			CultureInfo defaultWebCulture = ((!VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU26)) ? SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, null) : CultureInfo.CurrentUICulture);
			bool flag = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPGroups_SharingEmailImprovements);
			bool emailImproSlapiOn = false;
			if (flag && userList != null && userList.Count > 0)
			{
				ULS.SendTraceTag(8777878u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification(): Start email send with new behavior of 1 email for all internal users and CC sender.");
				SPReliabilityMonitorBase.WriteStartTag(8777879u, "Sharing Email Improvements");
				emailImproSlapiOn = true;
			}
			GetInternalMailToSend(web, customMessage, userList, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, isSiteShare, embeddedAttachments, displayPreviewImage, sharingEmailSidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, mailMessages, defaultWebCulture, flag, ccSender);
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium))
			{
				StringBuilder stringBuilder = new StringBuilder();
				foreach (SPUser user in userList)
				{
					stringBuilder.Append(user.Email + ";");
				}
				ULS.SendTraceTag(8777880u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification: userList email addresses after GetInternalMailToSend(): {0}", (stringBuilder.Length == 0) ? "[[No Value]]" : stringBuilder.ToString());
			}
			GetExternalMailToSend(web, customMessage, externalEmailAddressList, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, isSiteShare, embeddedAttachments, displayPreviewImage, sharingEmailSidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, mailMessages, defaultWebCulture);
			ULS.SendTraceTag(8777881u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::SendResourceIsAvailableNotification: MailTo External Users email addresses after GetExternalMailToSend(): {0}", (externalEmailAddressList == null || externalEmailAddressList.Count == 0) ? "[[No Value]]" : string.Join(";", externalEmailAddressList.ToArray()));
			bool useEwsIfFromCurrentUser = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EnableEWSForSharingEmails) && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OutgoingMailViaDelegateControl);
			SendSharingMailMessage(mailMessages, web, emailImproSlapiOn, useEwsIfFromCurrentUser, useFollowOrDelveFooter, sender.Name);
		}
	}

	internal static bool AccessRequestEmailImprovementsEnabled()
	{
		if (SPContext.Current != null)
		{
			return VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AccessRequestEmailImprovements);
		}
		return false;
	}

	internal static void SendSharerAccessRequestListEmailObsolete(SPSecurableObject objRequested, SPWeb web, SPUser requester, List<string> userDisplayNames)
	{
		List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
		GetNotificationMessageComponentsObsolete(web, objRequested, requester, out var itemTitle, out var itemDirectLinkText, out var directUrl, out var _, out var _, out var _, out var _, out var _, out var _, out var _, out var _);
		CultureInfo bestMatchCultureInfoForUser = SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, requester);
		string recipientAddress = ((requester != null) ? requester.Email : string.Empty);
		string subject = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailSubject", itemTitle);
		StringBuilder stringBuilder = new StringBuilder();
		string text = string.Format(CultureInfo.InvariantCulture, "<a href =\"{0}\">{1}</a>", new object[2]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(directUrl, allowHashParameter: true)),
			itemDirectLinkText
		});
		stringBuilder.Append(SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailBody1", text));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(string.Join("<br/>", userDisplayNames.ToArray()));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailBody2", text));
		System.Net.Mail.MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(web, string.Empty, string.Empty, useSenderAddressAsFromAddress: true, recipientAddress, bestMatchCultureInfoForUser, subject, string.Empty, string.Empty, stringBuilder.ToString(), embeddedAttachments);
		if (socialNotificationMailMessage != null)
		{
			List<System.Net.Mail.MailMessage> list = new List<System.Net.Mail.MailMessage>();
			list.Add(socialNotificationMailMessage);
			SendSharingMailMessageObsolete(list, web, emailImproSlapiOn: false);
		}
		else
		{
			ULS.SendTraceTag(7094597u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper.SendSharerAccessRequestListEmail: The mailMessage object is null.");
		}
	}

	internal static void SendSharerAccessRequestListEmail(SPSecurableObject objRequested, SPWeb web, SPUser requester, List<string> userDisplayNames)
	{
		List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
		GetNotificationMessageComponents(web, objRequested, out var itemTitle, out var itemDirectLinkText, out var directUrl, out var _, out var _, out var _, out var _, out var _, out var _, out var _);
		CultureInfo bestMatchCultureInfoForUser = SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, requester);
		string recipientAddress = ((requester != null) ? requester.Email : string.Empty);
		string subject = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailSubject", itemTitle);
		StringBuilder stringBuilder = new StringBuilder();
		string text = string.Format(CultureInfo.InvariantCulture, "<a href =\"{0}\">{1}</a>", new object[2]
		{
			SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(directUrl, allowHashParameter: true)),
			itemDirectLinkText
		});
		stringBuilder.Append(SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailBody1", text));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(string.Join("<br/>", userDisplayNames.ToArray()));
		stringBuilder.Append("<br/><br/>");
		stringBuilder.Append(SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_SharerListNoticeEmailBody2", text));
		System.Net.Mail.MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(web, string.Empty, string.Empty, useSenderAddressAsFromAddress: true, recipientAddress, bestMatchCultureInfoForUser, subject, string.Empty, string.Empty, stringBuilder.ToString(), embeddedAttachments);
		if (socialNotificationMailMessage != null)
		{
			List<MailMessageData> list = new List<MailMessageData>();
			MailMessageData mailMessageData = new MailMessageData();
			mailMessageData.MailMessage = socialNotificationMailMessage;
			list.Add(mailMessageData);
			SendSharingMailMessage(list, web, emailImproSlapiOn: false);
		}
		else
		{
			ULS.SendTraceTag(8777882u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper.SendSharerAccessRequestListEmail: The mailMessage object is null.");
		}
	}

	private static void SendSharingMailMessageObsolete(IEnumerable<System.Net.Mail.MailMessage> mailMessages, SPWeb web, bool emailImproSlapiOn, bool useEwsIfFromCurrentUser = false)
	{
		if (mailMessages != null && web != null)
		{
			if (IsSharingEmailSendAsyncEnabled())
			{
				SendSharingMailMessageAsyncObsolete(mailMessages, web, emailImproSlapiOn, useEwsIfFromCurrentUser);
			}
			else
			{
				SendSharingMailMessageCoreObsolete(mailMessages, web.Site, emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, null, null, useEwsIfFromCurrentUser);
			}
			return;
		}
		if (emailImproSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(7927298u, "SPSharingEmailHelper::SendSharingMailMessage: Mail message list and/or web are null; will not send messages.");
		}
		ULS.SendTraceTag(7222690u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper::SendSharingMailMessage: Mail message list and/or web are null; will not send messages.  mailMessages == null: {0}; web == null: {1}", mailMessages == null, web == null);
	}

	private static void SendSharingMailMessage(IEnumerable<MailMessageData> mailMessages, SPWeb web, bool emailImproSlapiOn, bool useEwsIfFromCurrentUser = false, bool useFollowOrDelveFooter = false, string senderName = "")
	{
		if (mailMessages != null && web != null)
		{
			if (IsSharingEmailSendAsyncEnabled())
			{
				SendSharingMailMessageAsync(mailMessages, web, emailImproSlapiOn, useEwsIfFromCurrentUser, useFollowOrDelveFooter, senderName);
			}
			else
			{
				SendSharingMailMessageCore(mailMessages, web.Site, emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, null, null, useEwsIfFromCurrentUser);
			}
			return;
		}
		if (emailImproSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(8777883u, "SPSharingEmailHelper::SendSharingMailMessage: Mail message list and/or web are null; will not send messages.");
		}
		ULS.SendTraceTag(8777884u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper::SendSharingMailMessage: Mail message list and/or web are null; will not send messages.  mailMessages == null: {0}; web == null: {1}", mailMessages == null, web == null);
	}

	private static bool IsSharingEmailSendAsyncEnabled()
	{
		bool flag = SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharingEmailSendAsync);
		if (flag)
		{
			ULS.SendTraceTag(7222691u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper.IsSharingEmailSendAsyncEnabled: Returning true - the SharingEmailSendAsync flight is enabled.");
		}
		return flag;
	}

	private static void SendSharingMailMessageAsyncObsolete(IEnumerable<System.Net.Mail.MailMessage> mailMessages, SPWeb web, bool emailImproSlapiOn, bool useEwsIfFromCurrentUser = false)
	{
		bool flag;
		if (web.CurrentUser == null)
		{
			flag = false;
			ULS.SendTraceTag(7222720u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SendSharingMailMessage::SendSharingMailMessageAsync: Current user is null, so unable to create a work item to send the notification.  Will send synchronously.");
		}
		else
		{
			SendSharingMailMessageStateObsolete state = new SendSharingMailMessageStateObsolete(mailMessages, web.Site.ID, emailImproSlapiOn, SPContext.Current, useEwsIfFromCurrentUser);
			flag = SPThreadPool.QueueUserWorkItemWithCurrentContext(SendSharingMailMessageWorkItemObsolete, state, web.CurrentUser.UserToken);
			if (!flag)
			{
				ULS.SendTraceTag(7222721u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SendSharingMailMessage::SendSharingMailMessageAsync: Unable to queue a work item to send the notification.  Will send synchronously.");
			}
			else
			{
				bool seiSuccessLogged = false;
				foreach (System.Net.Mail.MailMessage mailMessage in mailMessages)
				{
					LogSuccessMonitoring(emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, ref seiSuccessLogged, mailMessage);
				}
			}
		}
		if (!flag)
		{
			SendSharingMailMessageCoreObsolete(mailMessages, web.Site, emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, null, null, useEwsIfFromCurrentUser);
		}
	}

	private static void SendSharingMailMessageAsync(IEnumerable<MailMessageData> mailMessages, SPWeb web, bool emailImproSlapiOn, bool useEwsIfFromCurrentUser = false, bool useFollowOrDelveFooter = false, string senderName = "")
	{
		bool replaceFollowWithDelve = false;
		bool flag;
		if (web.CurrentUser == null)
		{
			flag = false;
			ULS.SendTraceTag(8777885u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SendSharingMailMessage::SendSharingMailMessageAsync: Current user is null, so unable to create a work item to send the notification.  Will send synchronously.");
		}
		else
		{
			HttpWebRequest aadHttpWebRequest = null;
			string userName = string.Empty;
			Guid tenantId = Guid.Empty;
			DelegateControl delegateControl = new DelegateControl();
			if (useFollowOrDelveFooter)
			{
				try
				{
					delegateControl.ControlId = "SharingEmailDelveLinkGeneratorControl";
					delegateControl.CreateChildControlsInternal();
					Dictionary<string, object> dictionary = new Dictionary<string, object>();
					dictionary.Add("MainThreadCall", true);
					delegateControl.CallFormInitForChildren(dictionary);
					replaceFollowWithDelve = (bool)dictionary["FlightAndTenantCheckOn"];
					userName = (string)dictionary["UserName"];
					aadHttpWebRequest = (HttpWebRequest)dictionary["AadHttpWebRequest"];
					tenantId = (Guid)dictionary["CurrentTenantId"];
				}
				catch (Exception ex)
				{
					replaceFollowWithDelve = false;
					ULS.SendTraceTag(8777886u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception using Delve Link delegate control in main thread: {0}", ex);
				}
			}
			bool isAadObjectSupportEnabled = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveAadObjectSupport);
			SendSharingMailMessageState state = new SendSharingMailMessageState(mailMessages, web.Site.ID, emailImproSlapiOn, SPContext.Current, useEwsIfFromCurrentUser, replaceFollowWithDelve, senderName, aadHttpWebRequest, delegateControl, isAadObjectSupportEnabled, userName, tenantId);
			flag = SPThreadPool.QueueUserWorkItemWithCurrentContext(SendSharingMailMessageWorkItem, state, web.CurrentUser.UserToken);
			if (!flag)
			{
				ULS.SendTraceTag(8777887u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SendSharingMailMessage::SendSharingMailMessageAsync: Unable to queue a work item to send the notification.  Will send synchronously.");
			}
			else
			{
				bool seiSuccessLogged = false;
				foreach (MailMessageData mailMessage2 in mailMessages)
				{
					System.Net.Mail.MailMessage mailMessage = mailMessage2.MailMessage;
					LogSuccessMonitoring(emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, ref seiSuccessLogged, mailMessage);
				}
			}
		}
		if (!flag)
		{
			SendSharingMailMessageCore(mailMessages, web.Site, emailImproSlapiOn, isUserWorkItem: false, isUserWorkItemSlapiOn: false, null, null, useEwsIfFromCurrentUser);
		}
	}

	private static void SendSharingMailMessageWorkItemObsolete(object state)
	{
		bool flag = false;
		bool flag2 = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU25);
		try
		{
			SendSharingMailMessageStateObsolete sendSharingMailMessageStateObsolete = (SendSharingMailMessageStateObsolete)state;
			flag = sendSharingMailMessageStateObsolete.EmailImproSlapiOn;
			if (flag2)
			{
				SPReliabilityMonitorBase.WriteStartTag(8733002u, "Sharing Email Improvements Work Item");
			}
			using SPSite site = new SPSite(sendSharingMailMessageStateObsolete.SiteId);
			SendSharingMailMessageCoreObsolete(sendSharingMailMessageStateObsolete.MailMessages, site, flag, isUserWorkItem: true, flag2, sendSharingMailMessageStateObsolete.CurrentUserToken, sendSharingMailMessageStateObsolete.CurrentUserInfo, sendSharingMailMessageStateObsolete.UseEwsIfFromCurrentUser);
		}
		catch (Exception ex)
		{
			string text = "SPSharingEmailHelper::SendSharingMailMessageWorkItem: Failed sending the sharing mails during the work item.  Will not retry.";
			ULS.SendExceptionTag(7222722u, ULSCat.msoulscat_WSS_General, ex, text);
			if (flag2)
			{
				SPReliabilityMonitorBase.WriteFailureTag(8733003u, text);
			}
			throw;
		}
	}

	private static void SendSharingMailMessageWorkItem(object state)
	{
		bool flag = false;
		bool flag2 = VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU25);
		try
		{
			SendSharingMailMessageState sendSharingMailMessageState = (SendSharingMailMessageState)state;
			flag = sendSharingMailMessageState.EmailImproSlapiOn;
			if (flag2)
			{
				SPReliabilityMonitorBase.WriteStartTag(8777888u, "Sharing Email Improvements Work Item");
			}
			bool isAadObjectSupportEnabled = sendSharingMailMessageState.IsAadObjectSupportEnabled;
			if (sendSharingMailMessageState.replaceFollowWithDelve && sendSharingMailMessageState.AadHttpWebRequest != null && sendSharingMailMessageState.DelveLinkGeneratorControl != null && (isAadObjectSupportEnabled || OfficeGraphUtil.IsDocumentSharingEnabledWithDelveLink))
			{
				using (new SPMonitoredScope("SPSharingEmailHelper-GenerateMyDelveUrl-Total", TraceSeverity.Medium))
				{
					string mySiteHostUrl = sendSharingMailMessageState.MySiteHostUrl;
					Guid sharingClickTrackingGuid = Guid.NewGuid();
					if (!string.IsNullOrWhiteSpace(mySiteHostUrl))
					{
						string mySiteLayoutUrl = SPUrlUtility.CombineUrl(mySiteHostUrl, SPUtility.ContextLayoutsFolder);
						string text = GenerateMyDelveUrl(mySiteLayoutUrl, sharingClickTrackingGuid, sendSharingMailMessageState.AadHttpWebRequest, sendSharingMailMessageState.DelveLinkGeneratorControl, isAadObjectSupportEnabled, sendSharingMailMessageState.UserName, sendSharingMailMessageState.TenantId);
						if (!string.IsNullOrEmpty(text))
						{
							string sharingDelveLinkResource = "SharingLinkRelatedDelveUser";
							foreach (MailMessageData mailMessage2 in sendSharingMailMessageState.MailMessages)
							{
								if (!mailMessage2.IsInternalMail)
								{
									continue;
								}
								System.Net.Mail.MailMessage mailMessage = mailMessage2.MailMessage;
								List<AlternateView> list = new List<AlternateView>();
								if (mailMessage.AlternateViews.Count <= 0)
								{
									continue;
								}
								foreach (AlternateView alternateView in mailMessage.AlternateViews)
								{
									Stream contentStream = alternateView.ContentStream;
									byte[] array = new byte[contentStream.Length];
									Encoding encoding = Encoding.GetEncoding(alternateView.ContentType.CharSet);
									string text2 = encoding.GetString(array, 0, contentStream.Read(array, 0, array.Length));
									int num = text2.IndexOf("<div id=\"Follow\"", StringComparison.OrdinalIgnoreCase);
									if (num > -1)
									{
										string text3 = text2.Substring(0, num);
										string text4 = text2.Substring(num + mailMessage2.FollowLinkLength);
										string delveLinkHtml = GetDelveLinkHtml(text, sendSharingMailMessageState.SenderName, sharingDelveLinkResource, mailMessage2.EmailCulture);
										string content = text3 + delveLinkHtml + text4;
										list.Add(AlternateView.CreateAlternateViewFromString(content, encoding, alternateView.ContentType.MediaType));
									}
									else
									{
										ULS.SendTraceTag(8777889u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Sharing a document with delve footer failed, Follow div not found");
									}
								}
								if (list.Count <= 0)
								{
									continue;
								}
								mailMessage.AlternateViews.Clear();
								foreach (AlternateView item in list)
								{
									mailMessage.AlternateViews.Add(item);
								}
							}
							ULS.SendTraceTag(7094618u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sharing a document with delve document footer : {0}", sharingClickTrackingGuid.ToString());
						}
					}
					else
					{
						ULS.SendTraceTag(7094619u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Sharing a document with delve footer failed due to not being able to determine mySiteHostUrl : {0}", sharingClickTrackingGuid.ToString());
						SPReliabilityMonitorBase.WriteFailureTag(7094620u, "Sharing a document with delve footer failed due to not being able to determine mySiteHostUrl");
					}
				}
			}
			using SPSite site = new SPSite(sendSharingMailMessageState.SiteId);
			SendSharingMailMessageCore(sendSharingMailMessageState.MailMessages, site, flag, isUserWorkItem: true, flag2, sendSharingMailMessageState.CurrentUserToken, sendSharingMailMessageState.CurrentUserInfo, sendSharingMailMessageState.UseEwsIfFromCurrentUser);
		}
		catch (Exception ex)
		{
			string text5 = "SPSharingEmailHelper::SendSharingMailMessageWorkItem: Failed sending the sharing mails during the work item.  Will not retry.";
			ULS.SendExceptionTag(8777890u, ULSCat.msoulscat_WSS_General, ex, text5);
			if (flag2)
			{
				SPReliabilityMonitorBase.WriteFailureTag(8777891u, text5);
			}
			throw;
		}
	}

	private static void SendSharingMailMessageCoreObsolete(IEnumerable<System.Net.Mail.MailMessage> mailMessages, SPSite site, bool emailImproSlapiOn, bool isUserWorkItem, bool isUserWorkItemSlapiOn, SPUserToken currentUserToken = null, SPUserInfo? currentUserInfo = null, bool useEwsIfFromCurrentUser = false)
	{
		if (mailMessages != null && site != null)
		{
			using (SPSmtpClient smtpClient = new SPSmtpClient(site))
			{
				bool seiSuccessLogged = false;
				foreach (System.Net.Mail.MailMessage mailMessage in mailMessages)
				{
					ULS.SendTraceTag(7094598u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper.SendSharingMailMessageCore: Sending email to {0}", mailMessage.To.ToString());
					if (!SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage, currentUserToken, currentUserInfo, useEwsIfFromCurrentUser))
					{
						ULS.SendTraceTag(7094599u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email to {0}", mailMessage.To.ToString());
						if (!isUserWorkItem && emailImproSlapiOn)
						{
							SPReliabilityMonitorBase.WriteFailureTag(7927299u, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email.");
						}
						else if (isUserWorkItem && isUserWorkItemSlapiOn)
						{
							SPReliabilityMonitorBase.WriteFailureTag(8733004u, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email.");
						}
					}
					else if (!isUserWorkItem || isUserWorkItemSlapiOn)
					{
						LogSuccessMonitoring(emailImproSlapiOn, isUserWorkItem, isUserWorkItemSlapiOn, ref seiSuccessLogged, mailMessage);
					}
				}
				return;
			}
		}
		if (!isUserWorkItem && emailImproSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(7927300u, "SPSharingEmailHelper::SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.");
		}
		else if (isUserWorkItem && isUserWorkItemSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(8733005u, "SPSharingEmailHelper.SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.");
		}
		ULS.SendTraceTag(7222723u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper::SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.  mailMessages == null: {0}; site == null: {1}", mailMessages == null, site == null);
	}

	private static void SendSharingMailMessageCore(IEnumerable<MailMessageData> mailMessages, SPSite site, bool emailImproSlapiOn, bool isUserWorkItem, bool isUserWorkItemSlapiOn, SPUserToken currentUserToken = null, SPUserInfo? currentUserInfo = null, bool useEwsIfFromCurrentUser = false)
	{
		if (mailMessages != null && site != null)
		{
			using (SPSmtpClient smtpClient = new SPSmtpClient(site))
			{
				bool seiSuccessLogged = false;
				foreach (MailMessageData mailMessage2 in mailMessages)
				{
					System.Net.Mail.MailMessage mailMessage = mailMessage2.MailMessage;
					ULS.SendTraceTag(8777920u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper.SendSharingMailMessageCore: Sending email to {0}", mailMessage.To.ToString());
					if (!SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage, currentUserToken, currentUserInfo, useEwsIfFromCurrentUser))
					{
						ULS.SendTraceTag(8777921u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email to {0}", mailMessage.To.ToString());
						if (!isUserWorkItem && emailImproSlapiOn)
						{
							SPReliabilityMonitorBase.WriteFailureTag(8777922u, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email.");
						}
						else if (isUserWorkItem && isUserWorkItemSlapiOn)
						{
							SPReliabilityMonitorBase.WriteFailureTag(8777923u, "SPSharingEmailHelper.SendSharingMailMessageCore: Failed to send email.");
						}
					}
					else if (!isUserWorkItem || isUserWorkItemSlapiOn)
					{
						LogSuccessMonitoring(emailImproSlapiOn, isUserWorkItem, isUserWorkItemSlapiOn, ref seiSuccessLogged, mailMessage);
					}
				}
				return;
			}
		}
		if (!isUserWorkItem && emailImproSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(8777924u, "SPSharingEmailHelper::SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.");
		}
		else if (isUserWorkItem && isUserWorkItemSlapiOn)
		{
			SPReliabilityMonitorBase.WriteFailureTag(8777925u, "SPSharingEmailHelper.SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.");
		}
		ULS.SendTraceTag(8777926u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper::SendSharingMailMessageCore: Mail message list and/or site are null; will not send messages.  mailMessages == null: {0}; site == null: {1}", mailMessages == null, site == null);
	}

	private static void LogSuccessMonitoring(bool emailImproSlapiOn, bool isUserWorkItem, bool isUserWorkItemSlapiOn, ref bool seiSuccessLogged, System.Net.Mail.MailMessage mailMessage)
	{
		if (emailImproSlapiOn && mailMessage.CC.Count == 1)
		{
			if (!seiSuccessLogged)
			{
				if (isUserWorkItem)
				{
					if (isUserWorkItemSlapiOn)
					{
						ULS.SendTraceTag(8733006u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::LogSuccessMonitoring(): Email sent successfully with new behavior of 1 email for all internal users and CC sender.");
						SPReliabilityMonitorBase.WriteSuccessTag(8733007u, "Sharing Email Improvements Work Item");
					}
				}
				else
				{
					ULS.SendTraceTag(7094600u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::LogSuccessMonitoring(): Email sent successfully with new behavior of 1 email for all internal users and CC sender.");
					SPReliabilityMonitorBase.WriteSuccessTag(7094601u, "Sharing Email Improvements");
				}
				seiSuccessLogged = true;
			}
			else if (isUserWorkItem)
			{
				if (isUserWorkItemSlapiOn)
				{
					SPReliabilityMonitorBase.WriteFailureTag(8733008u, "SPSharingEmailHelper::LogSuccessMonitoring(): Found more than one sharing email during the work item");
					ULS.SendTraceTag(8733009u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::LogSuccessMonitoring(): Found more than one sharing email, mailMessage.To='{0}' mailMessage.CC='{1}'", (mailMessage.To == null) ? "[[No Value]]" : mailMessage.To.ToString(), (mailMessage.CC == null) ? "[[No Value]]" : mailMessage.CC.ToString());
				}
			}
			else
			{
				SPReliabilityMonitorBase.WriteFailureTag(7927301u, "SPSharingEmailHelper::LogSuccessMonitoring(): Found more than one sharing email");
				ULS.SendTraceTag(7094602u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::LogSuccessMonitoring(): Found more than one sharing email, mailMessage.To='{0}' mailMessage.CC='{1}'", (mailMessage.To == null) ? "[[No Value]]" : mailMessage.To.ToString(), (mailMessage.CC == null) ? "[[No Value]]" : mailMessage.CC.ToString());
			}
		}
		else if (isUserWorkItem)
		{
			if (isUserWorkItemSlapiOn)
			{
				ULS.SendTraceTag(8733010u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSharingEmailHelper::LogSuccessMonitoring(): Email sent successfully with old behavior of sending 1 email per user.");
			}
		}
		else
		{
			ULS.SendTraceTag(7094603u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSharingEmailHelper::LogSuccessMonitoring(): Email sent successfully with old behavior of sending 1 email per user.");
		}
	}

	private static void GetExternalMailToSendObsolete(SPWeb web, string customMessage, List<string> externalEmailAddressList, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, bool isSiteShare, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, List<System.Net.Mail.MailMessage> mailMessages, CultureInfo defaultWebCulture)
	{
		if (externalEmailAddressList == null)
		{
			return;
		}
		foreach (string externalEmailAddress in externalEmailAddressList)
		{
			if (SPDocumentSharingManager.IsValidEmail(externalEmailAddress))
			{
				System.Net.Mail.MailMessage mailMessage = ConstructLocalizedMailMessageObsolete(web, customMessage, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, null, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, null, embeddedAttachments, displayPreviewImage, sidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, externalEmailAddress, defaultWebCulture, isSiteShare);
				if (mailMessage != null)
				{
					mailMessages.Add(mailMessage);
				}
			}
		}
	}

	private static void GetExternalMailToSend(SPWeb web, string customMessage, List<string> externalEmailAddressList, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, bool isSiteShare, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, List<MailMessageData> mailMessages, CultureInfo defaultWebCulture)
	{
		if (externalEmailAddressList == null)
		{
			return;
		}
		foreach (string externalEmailAddress in externalEmailAddressList)
		{
			if (SPDocumentSharingManager.IsValidEmail(externalEmailAddress))
			{
				int followLinkLength;
				System.Net.Mail.MailMessage mailMessage = ConstructLocalizedMailMessage(web, customMessage, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, embeddedAttachments, displayPreviewImage, sidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, externalEmailAddress, defaultWebCulture, isSiteShare, out followLinkLength);
				if (mailMessage != null)
				{
					MailMessageData mailMessageData = new MailMessageData();
					mailMessageData.MailMessage = mailMessage;
					mailMessageData.IsInternalMail = false;
					mailMessages.Add(mailMessageData);
				}
			}
		}
	}

	private static string PiiName(SPUser mailToUser)
	{
		if (!string.IsNullOrEmpty(mailToUser.Name))
		{
			return string.Format(CultureInfo.InvariantCulture, "{0}@domain.com", new object[1] { mailToUser.Name.Replace(" ", "_") });
		}
		return "[[No Value]]";
	}

	private static void GetInternalMailToSendObsolete(SPWeb web, string customMessage, List<SPUser> userList, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string delveUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, string sharingDelveLinkResource, bool isSiteShare, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, List<System.Net.Mail.MailMessage> mailMessages, CultureInfo defaultWebCulture, bool emailImproFeatureOn, bool ccSender)
	{
		if (userList == null)
		{
			return;
		}
		System.Net.Mail.MailMessage mailMessage = null;
		foreach (SPUser user in userList)
		{
			string text = user.Email;
			if (string.IsNullOrWhiteSpace(text))
			{
				ULS.SendTraceTag(7094604u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper::GetInternalMailToSend(): user email was unusable - falling back to other properties.");
				text = user.EmailWithFallback;
			}
			if (string.IsNullOrWhiteSpace(text))
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium) && (user.Name == null || (!user.Name.Equals(SPResource.GetString("AllUsersExceptExternalClaimValue")) && !user.Name.Equals(SPResource.GetString("AllUsersAuthenticatedClaimValue")) && !user.Name.Contains(string.Format(CultureInfo.CurrentCulture, SPResource.GetString("AllUserClaimValue"), new object[1] { "" }).TrimEnd(')')) && !user.Name.Equals(SPResource.GetString("AllUsersAuthenticatedClaimValue_15")))))
				{
					ULS.SendTraceTag(7094605u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::GetInternalMailToSend(): User ID='{0}' (with User loginname='{1}', name='{2}' has no valid email address.", user.ID, user.LoginName, PiiName(user));
				}
				continue;
			}
			if (SPUnifiedGroup.IsUnifiedGroup(user) && (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EnableEWSForSharingEmails) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OutgoingMailViaDelegateControl)))
			{
				ULS.SendTraceTag(7094606u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSharingEmailHelper::GetInternalMailToSend(): User ID='{0}' (with User loginname='{1}', name='{2}') represents a Unified Group. Skipping sending mail to this principal.", user.ID, user.LoginName, PiiName(user));
				continue;
			}
			ULS.SendTraceTag(7094607u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::GetInternalMailToSend(): Found user email '{0}'", string.IsNullOrEmpty(text) ? "[[No Value]]" : text);
			CultureInfo emailCulture = defaultWebCulture;
			if (!emailImproFeatureOn)
			{
				emailCulture = SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, user);
			}
			if (mailMessage == null)
			{
				mailMessage = ConstructLocalizedMailMessageObsolete(web, customMessage, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, delveUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, sharingDelveLinkResource, embeddedAttachments, displayPreviewImage, sidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, text, emailCulture, isSiteShare);
				if (!emailImproFeatureOn && mailMessage != null)
				{
					mailMessages.Add(mailMessage);
					mailMessage = null;
				}
			}
			else
			{
				mailMessage.To.Add(text);
			}
		}
		if (emailImproFeatureOn && mailMessage != null)
		{
			if (!string.IsNullOrWhiteSpace(sender.Email) && ccSender)
			{
				mailMessage.CC.Add(sender.Email);
			}
			mailMessages.Add(mailMessage);
		}
	}

	private static void GetInternalMailToSend(SPWeb web, string customMessage, List<SPUser> userList, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, bool isSiteShare, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, List<MailMessageData> mailMessages, CultureInfo defaultWebCulture, bool emailImproFeatureOn, bool ccSender)
	{
		if (userList == null)
		{
			return;
		}
		System.Net.Mail.MailMessage mailMessage = null;
		int followLinkLength = 0;
		foreach (SPUser user in userList)
		{
			string text = user.Email;
			if (string.IsNullOrWhiteSpace(text))
			{
				ULS.SendTraceTag(8777927u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper::GetInternalMailToSend(): user email was unusable - falling back to other properties.");
				text = user.EmailWithFallback;
			}
			if (string.IsNullOrWhiteSpace(text))
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium) && (user.Name == null || (!user.Name.Equals(SPResource.GetString("AllUsersExceptExternalClaimValue")) && !user.Name.Equals(SPResource.GetString("AllUsersAuthenticatedClaimValue")) && !user.Name.Contains(string.Format(CultureInfo.CurrentCulture, SPResource.GetString("AllUserClaimValue"), new object[1] { "" }).TrimEnd(')')) && !user.Name.Equals(SPResource.GetString("AllUsersAuthenticatedClaimValue_15")))))
				{
					ULS.SendTraceTag(8777928u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingEmailHelper::GetInternalMailToSend(): User ID='{0}' (with User loginname='{1}', name='{2}' has no valid email address.", user.ID, user.LoginName, PiiName(user));
				}
				continue;
			}
			if (SPUnifiedGroup.IsUnifiedGroup(user) && (SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.EnableEWSForSharingEmails) || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.OutgoingMailViaDelegateControl)))
			{
				ULS.SendTraceTag(8777929u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSharingEmailHelper::GetInternalMailToSend(): User ID='{0}' (with User loginname='{1}', name='{2}') represents a Unified Group. Skipping sending mail to this principal.", user.ID, user.LoginName, PiiName(user));
				continue;
			}
			ULS.SendTraceTag(8777930u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper::GetInternalMailToSend(): Found user email '{0}'", string.IsNullOrEmpty(text) ? "[[No Value]]" : text);
			CultureInfo emailCulture = defaultWebCulture;
			if (!emailImproFeatureOn)
			{
				emailCulture = SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, user);
			}
			if (mailMessage == null)
			{
				mailMessage = ConstructLocalizedMailMessage(web, customMessage, anonymousUrl, sender, senderFullName, itemTitle, itemDirectLinkText, directUrl, followUrl, sharingDefaultMessageResource, sharingDirectLinkResource, sharingFollowLinkResource, embeddedAttachments, displayPreviewImage, sidebarHtml, subjectDict, descriptionHtmlDict, customMessageHtmlDict, text, emailCulture, isSiteShare, out followLinkLength);
				if (!emailImproFeatureOn && mailMessage != null)
				{
					MailMessageData mailMessageData = new MailMessageData();
					mailMessageData.MailMessage = mailMessage;
					mailMessageData.EmailCulture = emailCulture;
					mailMessageData.IsInternalMail = true;
					mailMessageData.FollowLinkLength = followLinkLength;
					mailMessages.Add(mailMessageData);
					mailMessage = null;
				}
			}
			else
			{
				mailMessage.To.Add(text);
			}
		}
		if (emailImproFeatureOn && mailMessage != null)
		{
			if (!string.IsNullOrWhiteSpace(sender.Email) && ccSender)
			{
				mailMessage.CC.Add(sender.Email);
			}
			MailMessageData mailMessageData2 = new MailMessageData();
			mailMessageData2.MailMessage = mailMessage;
			mailMessageData2.EmailCulture = defaultWebCulture;
			mailMessageData2.IsInternalMail = true;
			mailMessageData2.FollowLinkLength = followLinkLength;
			mailMessages.Add(mailMessageData2);
		}
	}

	private static System.Net.Mail.MailMessage ConstructLocalizedMailMessageObsolete(SPWeb web, string customMessage, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string delveUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, string sharingDelveLinkResource, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, string mailToEmailAddress, CultureInfo emailCulture, bool isSiteShare)
	{
		string text;
		string text2;
		string text3;
		if (!subjectDict.ContainsKey(emailCulture))
		{
			text = GetSharingEmailDescriptionHtmlObsolete(emailCulture, displayPreviewImage, directUrl, followUrl, anonymousUrl, delveUrl, sharingDirectLinkResource, sharingFollowLinkResource, itemDirectLinkText, sharingDelveLinkResource, sender.Name);
			text2 = GetSharingEmailCustomMessageHtml(emailCulture, customMessage, sharingDefaultMessageResource, senderFullName);
			text3 = GetSharingEmailSubject(emailCulture, senderFullName, itemTitle, isSiteShare);
			subjectDict.Add(emailCulture, text3);
			descriptionHtmlDict.Add(emailCulture, text);
			customMessageHtmlDict.Add(emailCulture, text2);
		}
		else
		{
			text3 = subjectDict[emailCulture];
			text = descriptionHtmlDict[emailCulture];
			text2 = customMessageHtmlDict[emailCulture];
		}
		return SPMailMessageHelper.GetSocialNotificationMailMessage(web, sender.Email, sender.Name, useSenderAddressAsFromAddress: true, mailToEmailAddress, emailCulture, text3, sidebarHtml, text, text2, embeddedAttachments);
	}

	private static System.Net.Mail.MailMessage ConstructLocalizedMailMessage(SPWeb web, string customMessage, string anonymousUrl, SPUser sender, string senderFullName, string itemTitle, string itemDirectLinkText, string directUrl, string followUrl, string sharingDefaultMessageResource, string sharingDirectLinkResource, string sharingFollowLinkResource, List<EmbeddedAttachment> embeddedAttachments, bool displayPreviewImage, string sidebarHtml, Dictionary<CultureInfo, string> subjectDict, Dictionary<CultureInfo, string> descriptionHtmlDict, Dictionary<CultureInfo, string> customMessageHtmlDict, string mailToEmailAddress, CultureInfo emailCulture, bool isSiteShare, out int followLinkLength)
	{
		followLinkLength = 0;
		string text;
		string text2;
		string text3;
		if (!subjectDict.ContainsKey(emailCulture))
		{
			text = GetSharingEmailDescriptionHtml(emailCulture, displayPreviewImage, directUrl, followUrl, anonymousUrl, sharingDirectLinkResource, sharingFollowLinkResource, itemDirectLinkText, out followLinkLength);
			text2 = GetSharingEmailCustomMessageHtml(emailCulture, customMessage, sharingDefaultMessageResource, senderFullName);
			text3 = GetSharingEmailSubject(emailCulture, senderFullName, itemTitle, isSiteShare);
			subjectDict.Add(emailCulture, text3);
			descriptionHtmlDict.Add(emailCulture, text);
			customMessageHtmlDict.Add(emailCulture, text2);
		}
		else
		{
			text3 = subjectDict[emailCulture];
			text = descriptionHtmlDict[emailCulture];
			text2 = customMessageHtmlDict[emailCulture];
		}
		return SPMailMessageHelper.GetSocialNotificationMailMessage(web, sender.Email, sender.Name, useSenderAddressAsFromAddress: true, mailToEmailAddress, emailCulture, text3, sidebarHtml, text, text2, embeddedAttachments);
	}

	private static bool IsUseEwsForAccessRequestsEmailEnabled()
	{
		bool flag = false;
		if (SPContext.Current != null)
		{
			flag = VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.UseEwsForAccessRequestsEmail);
		}
		else
		{
			VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
			if (globalSnapshot != null)
			{
				IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.UseEwsForAccessRequestsEmail, new KeyValuePair<string, string>[0]);
				if (expFeature != null)
				{
					flag = expFeature.Enabled;
				}
			}
		}
		if (flag)
		{
			ULS.SendTraceTag(7475873u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper.IsUseEwsForAccessRequestsEmail: Returning true - the UseEwsForAccessRequestsEmail flight is enabled.");
		}
		return flag;
	}

	internal static bool SendAccessRequestsEmail(SPCachedItemEventProperties eventProperties, SPUser sender, string message, SPUser recipient, string recipientEmailAddress, string strSubject, string body)
	{
		ULS.SendTraceTag(7094608u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendAccessRequestsEmail: Start");
		SPWeb web = eventProperties.Web;
		CultureInfo bestMatchCultureInfoForUser = SPMailMessageHelper.GetBestMatchCultureInfoForUser(web, recipient);
		StringBuilder stringBuilder = new StringBuilder();
		AppendResourceLinkHtml(bestMatchCultureInfoForUser, body, stringBuilder);
		List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
		string senderFullName = string.Empty;
		string senderPictureUrl = string.Empty;
		if (sender != null)
		{
			GetSenderInfo(eventProperties.SenderInfo, web, sender, out senderFullName, out senderPictureUrl);
		}
		else
		{
			senderFullName = SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_EmailOwnerDefaultName");
			eventProperties.CacheSenderInfo(senderFullName, null);
		}
		string text = "recipient.Email: " + ((recipient == null) ? "recipient is null" : recipient.Email);
		text = text + ", recipientEmailAddress: " + recipientEmailAddress;
		text = text + ", sender.Email: " + ((sender == null) ? "sender is null" : sender.Email);
		text = text + ", senderName: " + senderFullName;
		text = text + ", emailCulture: " + bestMatchCultureInfoForUser.Name;
		text = text + ", subject: " + strSubject;
		ULS.SendTraceTag(7094609u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendAccessRequestsEmail: {0}", text);
		using (Stream stream = SPMailMessageHelper.AddImageAttachmentFromContentDatabase(senderPictureUrl, SENDER_PICTURE_CONTENT_ID, embeddedAttachments))
		{
			string sidebarHtml = string.Empty;
			if (stream != null)
			{
				sidebarHtml = GetSharingEmailSidebarHtml(displaySenderPicture: true);
			}
			string sharingEmailCustomMessageHtml = GetSharingEmailCustomMessageHtml(bestMatchCultureInfoForUser, message, string.Empty, senderFullName);
			string senderAddress = ((sender != null) ? sender.Email : string.Empty);
			System.Net.Mail.MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(web, senderAddress, senderFullName, useSenderAddressAsFromAddress: true, (recipient == null) ? recipientEmailAddress : recipient.Email, bestMatchCultureInfoForUser, strSubject, sidebarHtml, stringBuilder.ToString(), sharingEmailCustomMessageHtml, embeddedAttachments);
			if (socialNotificationMailMessage != null)
			{
				bool useEwsIfFromCurrentUser = false;
				bool doNotSaveCopy = false;
				SPUserToken currentUserToken = null;
				SPUserInfo? currentUserInfo = null;
				if (sender != null && sender.UserToken != null && IsUseEwsForAccessRequestsEmailEnabled())
				{
					currentUserToken = sender.UserToken;
					currentUserInfo = new SPUserInfo
					{
						LoginName = sender.LoginName,
						Name = sender.Name,
						Email = sender.Email,
						Notes = sender.Notes
					};
					doNotSaveCopy = true;
					useEwsIfFromCurrentUser = true;
				}
				ULS.SendTraceTag(7094610u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendAccessRequestsEmail: Attempting to send email to '{0}'", socialNotificationMailMessage.To.ToString());
				using SPSmtpClient smtpClient = new SPSmtpClient(web.Site);
				ULS.SendTraceTag(7094611u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper.SendAccessRequestsEmail: Sending email to '{0}'", socialNotificationMailMessage.To.ToString());
				if (!SPMailMessageHelper.TrySendMailMessage(smtpClient, socialNotificationMailMessage, currentUserToken, currentUserInfo, useEwsIfFromCurrentUser, doNotSaveCopy))
				{
					ULS.SendTraceTag(7094612u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingEmailHelper.SendAccessRequestsEmail: Failed to send email to '{0}'", socialNotificationMailMessage.To.ToString());
					return false;
				}
			}
			else
			{
				ULS.SendTraceTag(7094613u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper.SendAccessRequestsEmail: mailMessage is null");
			}
		}
		return true;
	}

	internal static bool ReturnInvitationLinkFeatureEnabled()
	{
		bool flag = false;
		VariantConfigurationSnapshot variantConfigurationSnapshot = null;
		IExpFeatureToggle expFeatureToggle = null;
		try
		{
			if ((variantConfigurationSnapshot = VariantConfiguration.GetGlobalSnapshot()) == null)
			{
				ULS.SendTraceTag(7094614u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Couldn't get snapshot for global context.");
			}
			else if ((expFeatureToggle = variantConfigurationSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.GuestReturnInvitationLink, new KeyValuePair<string, string>[0])) == null)
			{
				ULS.SendTraceTag(7094615u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Couldn't get feature toggle. FeatureID: '{0}'", ExpFeatureId.GuestReturnInvitationLink);
			}
			else
			{
				flag = expFeatureToggle.Enabled;
				ULS.SendTraceTag(7094616u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Got feature toggle. Toggle: '{0}'", flag);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7094617u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception getting variant configuration snapshot. Exception: '{0}'.", ex);
			flag = false;
		}
		return flag;
	}

	internal static void GetDelveLinkHtmlObsolete(string delveUrl, string senderName, string sharingDelveLinkResource, CultureInfo emailCulture, StringBuilder descriptionBuilder)
	{
		if (!string.IsNullOrEmpty(delveUrl) && !string.IsNullOrEmpty(sharingDelveLinkResource))
		{
			descriptionBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
			{
				SPHttpUtility.UrlPathEncode(delveUrl, allowHashParameter: true, encodeUnicodeCharacters: false),
				senderName
			});
			descriptionBuilder.Append(SPResource.GetString(emailCulture, sharingDelveLinkResource, text));
			descriptionBuilder.Append("</div>");
		}
	}

	internal static string GetDelveLinkHtml(string delveUrl, string senderName, string sharingDelveLinkResource, CultureInfo emailCulture)
	{
		if (!string.IsNullOrEmpty(delveUrl) && !string.IsNullOrEmpty(sharingDelveLinkResource))
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
			{
				SPHttpUtility.UrlPathEncode(delveUrl, allowHashParameter: true, encodeUnicodeCharacters: false),
				senderName
			});
			stringBuilder.Append(SPResource.GetString(emailCulture, sharingDelveLinkResource, text));
			stringBuilder.Append("</div>");
			return stringBuilder.ToString();
		}
		return string.Empty;
	}

	private static void GetSenderInfo(CachedSenderInformation senderInfo, SPWeb web, SPUser user, out string senderFullName, out string senderPictureUrl)
	{
		if (senderInfo != null && senderInfo.SenderInfoCached)
		{
			senderFullName = senderInfo.SenderFullName;
			senderPictureUrl = senderInfo.SenderPictureUrl;
			return;
		}
		if (web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
		{
			GetSenderInfoCore(web, user, out senderFullName, out senderPictureUrl);
		}
		else
		{
			string senderFullNameAsSytem = null;
			string senderPictureUrlAsSystem = null;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(web.Site.ID);
				using SPWeb web2 = sPSite.OpenWeb(web.ID);
				GetSenderInfoCore(web2, user, out senderFullNameAsSytem, out senderPictureUrlAsSystem);
			});
			senderFullName = senderFullNameAsSytem;
			senderPictureUrl = senderPictureUrlAsSystem;
		}
		senderInfo?.CacheSenderInfo(senderFullName, senderPictureUrl);
	}

	private static void GetSenderInfoCore(SPWeb web, SPUser user, out string senderFullName, out string senderPictureUrl)
	{
		senderFullName = string.Empty;
		senderPictureUrl = string.Empty;
		SPListItem itemById = web.SiteUserInfoList.GetItemById(user.ID);
		SPObjectSharingInformation.GetUserInfoDetails(user, itemById, out senderFullName, out senderPictureUrl, out var _, out var _, out var _, out var _, out var _);
	}

	private static void GetNotificationMessageComponentsObsolete(SPWeb web, SPSecurableObject objRequested, SPUser senderUser, out string itemTitle, out string itemDirectLinkText, out string directUrl, out string followUrl, out string delveUrl, out string previewUrl, out string sharingDefaultMessageResource, out string sharingDirectLinkResource, out string sharingFollowLinkResource, out string sharingDelveLinkResource, out bool isSiteShare)
	{
		itemTitle = string.Empty;
		itemDirectLinkText = string.Empty;
		directUrl = string.Empty;
		followUrl = string.Empty;
		delveUrl = string.Empty;
		previewUrl = string.Empty;
		sharingDefaultMessageResource = string.Empty;
		sharingDirectLinkResource = string.Empty;
		sharingFollowLinkResource = string.Empty;
		sharingDelveLinkResource = string.Empty;
		isSiteShare = false;
		SPWeb sPWeb = ((objRequested != null) ? (objRequested as SPWeb) : web);
		SPList sPList = objRequested as SPList;
		SPListItem sPListItem = objRequested as SPListItem;
		if (sPWeb != null)
		{
			itemTitle = sPWeb.Title;
			itemDirectLinkText = sPWeb.Title;
			directUrl = sPWeb.Url;
			sharingDefaultMessageResource = "SharingDefaultMessageSite";
			sharingDirectLinkResource = "SharingLinkDirect";
			isSiteShare = true;
			if (SPUtility.IsEmailFollowLinkEnabled(sPWeb))
			{
				sharingFollowLinkResource = "SharingLinkFollowSiteContent";
				followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(directUrl, FollowSiteQuery, "1");
				followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, SiteNameQuery, itemDirectLinkText);
			}
		}
		else if (sPList != null)
		{
			SPAccessRequestsUtility.GetListTitleAndUrl(web, sPList, out itemTitle, out itemDirectLinkText, out directUrl);
			sharingDirectLinkResource = "SharingLinkDirect";
			if (sPList.BaseType == SPBaseType.DocumentLibrary)
			{
				sharingDefaultMessageResource = "SharingDefaultMessageDocumentLibrary";
			}
			else
			{
				sharingDefaultMessageResource = "SharingDefaultMessageList";
			}
		}
		else
		{
			if (sPListItem == null)
			{
				return;
			}
			if (sPListItem.ParentList.BaseType == SPBaseType.DocumentLibrary)
			{
				SPAccessRequestsUtility.GetDocumentTitleAndUrl(web, sPListItem, out itemTitle, out itemDirectLinkText, out directUrl, out previewUrl, forEmail: true);
				if (sPListItem.Folder != null)
				{
					sharingDefaultMessageResource = "SharingDefaultMessageFolder";
					sharingDirectLinkResource = "SharingLinkDirect";
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AddToOneDrive))
					{
						sharingFollowLinkResource = "SharingLinkAddToOneDrive";
						string mySiteHostUrl = MySiteUtility.GetMySiteHostUrl();
						if (!string.IsNullOrWhiteSpace(mySiteHostUrl))
						{
							followUrl = SPUrlUtility.CombineUrl(mySiteHostUrl, SPUtility.ContextLayoutsFolder);
							followUrl = SPUrlUtility.CombineUrl(followUrl, "mysite.aspx");
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MySiteRedirect", "AllDocuments");
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountSiteId", sPListItem.ParentList.ParentWeb.Site.ID);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountWebId", sPListItem.ParentList.ParentWeb.ID);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountItemUniqueId", sPListItem.UniqueId);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountItemTitle", itemDirectLinkText);
						}
					}
					return;
				}
				sharingDefaultMessageResource = "SharingDefaultMessageDocument";
				sharingDirectLinkResource = "SharingLinkDocumentDirect";
				if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveAadObjectSupport) || OfficeGraphUtil.IsDocumentSharingEnabledWithDelveLink)
				{
					using (new SPMonitoredScope("SPSharingEmailHelper-GenerateMyDelveUrl-Total", TraceSeverity.Medium))
					{
						string mySiteHostUrl2 = MySiteUtility.GetMySiteHostUrl();
						Guid sharingClickTrackingGuid = Guid.NewGuid();
						if (!string.IsNullOrWhiteSpace(mySiteHostUrl2))
						{
							string mySiteLayoutUrl = SPUrlUtility.CombineUrl(mySiteHostUrl2, SPUtility.ContextLayoutsFolder);
							delveUrl = GenerateMyDelveUrlObsolete(mySiteLayoutUrl, senderUser.SipAddress, sharingClickTrackingGuid);
							sharingDelveLinkResource = "SharingLinkRelatedDelveUser";
							ULS.SendTraceTag(8777931u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sharing a document with delve document footer : {0}", sharingClickTrackingGuid.ToString());
						}
						else
						{
							ULS.SendTraceTag(8777932u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Sharing a document delve document footer failed due to not being able to determine mySiteHostUrl : {0}", sharingClickTrackingGuid.ToString());
							SPReliabilityMonitorBase.WriteFailureTag(8777933u, "Sharing a document delve document footer failed due to not being able to determine mySiteHostUrl");
						}
					}
				}
				if (string.IsNullOrEmpty(delveUrl) && SPUtility.IsEmailFollowLinkEnabled(sPListItem.ParentList.ParentWeb))
				{
					sharingFollowLinkResource = "SharingLinkFollowDocContent";
					followUrl = sPListItem.ParentList.ParentWeb.Site.MakeFullUrl(sPListItem.ParentList.DefaultViewUrl);
					followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, FollowDocQuery, "1");
					followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, ItemIDQuery, sPListItem.ID);
					followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, ListIDQuery, sPListItem.ParentList.ID);
					followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, DocNameQuery, itemDirectLinkText);
					ULS.SendTraceTag(7094621u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sharing a document with follow document footer");
				}
			}
			else
			{
				itemTitle = sPListItem.Title;
				itemDirectLinkText = sPListItem.Title;
				directUrl = GetListItemUrl(web, sPListItem);
				sharingDefaultMessageResource = "SharingDefaultMessageListItem";
				sharingDirectLinkResource = "SharingLinkDirect";
			}
		}
	}

	private static void GetNotificationMessageComponents(SPWeb web, SPSecurableObject objRequested, out string itemTitle, out string itemDirectLinkText, out string directUrl, out string followUrl, out string previewUrl, out string sharingDefaultMessageResource, out string sharingDirectLinkResource, out string sharingFollowLinkResource, out bool isSiteShare, out bool useFollowOrDelveFooter)
	{
		itemTitle = string.Empty;
		itemDirectLinkText = string.Empty;
		directUrl = string.Empty;
		followUrl = string.Empty;
		previewUrl = string.Empty;
		sharingDefaultMessageResource = string.Empty;
		sharingDirectLinkResource = string.Empty;
		sharingFollowLinkResource = string.Empty;
		isSiteShare = false;
		useFollowOrDelveFooter = false;
		SPWeb sPWeb = ((objRequested != null) ? (objRequested as SPWeb) : web);
		SPList sPList = objRequested as SPList;
		SPListItem sPListItem = objRequested as SPListItem;
		if (sPWeb != null)
		{
			itemTitle = sPWeb.Title;
			itemDirectLinkText = sPWeb.Title;
			directUrl = sPWeb.Url;
			sharingDefaultMessageResource = "SharingDefaultMessageSite";
			sharingDirectLinkResource = "SharingLinkDirect";
			isSiteShare = true;
			if (SPUtility.IsEmailFollowLinkEnabled(sPWeb))
			{
				sharingFollowLinkResource = "SharingLinkFollowSiteContent";
				followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(directUrl, FollowSiteQuery, "1");
				followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, SiteNameQuery, itemDirectLinkText);
			}
		}
		else if (sPList != null)
		{
			SPAccessRequestsUtility.GetListTitleAndUrl(web, sPList, out itemTitle, out itemDirectLinkText, out directUrl);
			sharingDirectLinkResource = "SharingLinkDirect";
			if (sPList.BaseType == SPBaseType.DocumentLibrary)
			{
				sharingDefaultMessageResource = "SharingDefaultMessageDocumentLibrary";
			}
			else
			{
				sharingDefaultMessageResource = "SharingDefaultMessageList";
			}
		}
		else
		{
			if (sPListItem == null)
			{
				return;
			}
			if (sPListItem.ParentList.BaseType == SPBaseType.DocumentLibrary)
			{
				SPAccessRequestsUtility.GetDocumentTitleAndUrl(web, sPListItem, out itemTitle, out itemDirectLinkText, out directUrl, out previewUrl, forEmail: true);
				if (sPListItem.Folder != null)
				{
					sharingDefaultMessageResource = "SharingDefaultMessageFolder";
					sharingDirectLinkResource = "SharingLinkDirect";
					if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AddToOneDrive))
					{
						sharingFollowLinkResource = "SharingLinkAddToOneDrive";
						string mySiteHostUrl = MySiteUtility.GetMySiteHostUrl();
						if (!string.IsNullOrWhiteSpace(mySiteHostUrl))
						{
							followUrl = SPUrlUtility.CombineUrl(mySiteHostUrl, SPUtility.ContextLayoutsFolder);
							followUrl = SPUrlUtility.CombineUrl(followUrl, "mysite.aspx");
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MySiteRedirect", "AllDocuments");
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountSiteId", sPListItem.ParentList.ParentWeb.Site.ID);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountWebId", sPListItem.ParentList.ParentWeb.ID);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountItemUniqueId", sPListItem.UniqueId);
							followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, "MountItemTitle", itemDirectLinkText);
						}
					}
				}
				else
				{
					sharingDefaultMessageResource = "SharingDefaultMessageDocument";
					sharingDirectLinkResource = "SharingLinkDocumentDirect";
					useFollowOrDelveFooter = true;
					if (SPUtility.IsEmailFollowLinkEnabled(sPListItem.ParentList.ParentWeb))
					{
						sharingFollowLinkResource = "SharingLinkFollowDocContent";
						followUrl = sPListItem.ParentList.ParentWeb.Site.MakeFullUrl(sPListItem.ParentList.DefaultViewUrl);
						followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, FollowDocQuery, "1");
						followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, ItemIDQuery, sPListItem.ID);
						followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, ListIDQuery, sPListItem.ParentList.ID);
						followUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(followUrl, DocNameQuery, itemDirectLinkText);
						ULS.SendTraceTag(8777934u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Sharing a document with follow/Delve document footer");
					}
				}
			}
			else
			{
				itemTitle = sPListItem.Title;
				itemDirectLinkText = sPListItem.Title;
				directUrl = GetListItemUrl(web, sPListItem);
				sharingDefaultMessageResource = "SharingDefaultMessageListItem";
				sharingDirectLinkResource = "SharingLinkDirect";
			}
		}
	}

	internal static string GenerateMyDelveUrlObsolete(string mySiteLayoutUrl, string email, Guid sharingClickTrackingGuid)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSharingEmailHelper-GenerateMyDelveUrl", TaggingUtilities.ReserveTag(8261794u), TaggingUtilities.ReserveTag(8261795u), TaggingUtilities.ReserveTag(8261824u));
		string text = SPUrlUtility.CombineUrl(mySiteLayoutUrl, "me.aspx");
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DelveAadObjectSupport))
		{
			try
			{
				using (new SPMonitoredScope("SPSharingEmailHelper-GenerateMyDelveUrl-AadParameter", TraceSeverity.Medium))
				{
					string result = GenerateAadBasedDelveUrlObsolete(text, sharingClickTrackingGuid);
					sPReliabilityMonitor.Success();
					return result;
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8261825u), ex);
				text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "p", email);
				return SPUtilityInternal.AppendQueryStringParameterToUrl(text, "origin", sharingClickTrackingGuid.ToString());
			}
		}
		text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "p", email);
		sPReliabilityMonitor.Success();
		return SPUtilityInternal.AppendQueryStringParameterToUrl(text, "origin", sharingClickTrackingGuid.ToString());
	}

	internal static string GenerateMyDelveUrl(string mySiteLayoutUrl, Guid sharingClickTrackingGuid, HttpWebRequest aadHttpWebRequest, DelegateControl dc, bool isAadObjectSupportEnabled, string userName, Guid tenantId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SPSharingEmailHelper-GenerateMyDelveUrl", TaggingUtilities.ReserveTag(8777935u), TaggingUtilities.ReserveTag(8777936u), TaggingUtilities.ReserveTag(8777937u));
		string text = SPUrlUtility.CombineUrl(mySiteLayoutUrl, "me.aspx");
		if (isAadObjectSupportEnabled)
		{
			try
			{
				using (new SPMonitoredScope("SPSharingEmailHelper-GenerateMyDelveUrl-AadParameter", TraceSeverity.Medium))
				{
					string result = GenerateAadBasedDelveUrl(text, sharingClickTrackingGuid, aadHttpWebRequest, dc, userName, tenantId);
					sPReliabilityMonitor.Success();
					return result;
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8777938u), ex);
				text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "p", userName);
				return SPUtilityInternal.AppendQueryStringParameterToUrl(text, "origin", sharingClickTrackingGuid.ToString());
			}
		}
		text = SPUtilityInternal.AppendQueryStringParameterToUrl(text, "p", userName);
		sPReliabilityMonitor.Success();
		return SPUtilityInternal.AppendQueryStringParameterToUrl(text, "origin", sharingClickTrackingGuid.ToString());
	}

	private static string GenerateAadBasedDelveUrlObsolete(string delvePageUrl, Guid sharingClickTrackingGuid)
	{
		DelegateControl delegateControl = new DelegateControl();
		delegateControl.ControlId = "SharingEmailDelveLinkGeneratorControl";
		ULS.SendTraceTag(8261826u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper - Calling SharingEmailDelveLinkGenerator delegate control");
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DelvePageUrl", delvePageUrl);
		dictionary.Add("TrackingGuid", sharingClickTrackingGuid);
		delegateControl.CreateChildControlsInternal();
		delegateControl.CallFormInitForChildren(dictionary);
		return (string)dictionary["ResultUrl"];
	}

	private static string GenerateAadBasedDelveUrl(string delvePageUrl, Guid sharingClickTrackingGuid, HttpWebRequest aadHttpWebRequest, DelegateControl dc, string userName, Guid tenantId)
	{
		ULS.SendTraceTag(8777939u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingEmailHelper - Calling SharingEmailDelveLinkGenerator delegate control");
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DelvePageUrl", delvePageUrl);
		dictionary.Add("TrackingGuid", sharingClickTrackingGuid);
		dictionary.Add("AadHttpWebRequest", aadHttpWebRequest);
		dictionary.Add("UserName", userName);
		dictionary.Add("CurrentTenantId", tenantId);
		dc.CallFormInitForChildren(dictionary);
		dc.Dispose();
		return (string)dictionary["ResultUrl"];
	}

	private static string GetListItemUrl(SPWeb web, SPListItem item)
	{
		string baseUrlPath = SPUrlUtility.CombineUrl(web.Url, SPUtility.ContextLayoutsFolder);
		baseUrlPath = SPUrlUtility.CombineUrl(baseUrlPath, "listform.aspx");
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(string.Empty);
		nameValueCollection["ListId"] = SPHttpUtility.UrlPathEncode(item.ParentList.InternalName, allowHashParameter: false);
		nameValueCollection["ID"] = item.ID.ToString(CultureInfo.InvariantCulture);
		nameValueCollection["PageType"] = PAGETYPE.PAGE_DISPLAYFORM.ToString("D");
		return string.Format(CultureInfo.InvariantCulture, "{0}?{1}", new object[2]
		{
			baseUrlPath,
			nameValueCollection.ToString()
		});
	}

	private static string GetSharingEmailSubjectForAccessRequest(string objRequestedTitle, string reqByDisplayName)
	{
		return SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_EmailSubjectToOwner", reqByDisplayName, objRequestedTitle);
	}

	private static string GetSharingEmailSubject(CultureInfo emailCulture, string senderFullName, string itemTitle, bool isSiteShare)
	{
		if (!isSiteShare)
		{
			return SPResource.GetString(emailCulture, "SharingSubjectDocument", senderFullName, itemTitle);
		}
		return SPResource.GetString(emailCulture, "SharingSubjectSite", senderFullName, itemTitle);
	}

	private static string GetSharingEmailSidebarHtml(bool displaySenderPicture)
	{
		string result = string.Empty;
		if (displaySenderPicture)
		{
			result = string.Format(CultureInfo.InvariantCulture, "<img src=\"cid:{0}\" width=\"96\" />", new object[1] { SENDER_PICTURE_CONTENT_ID });
		}
		return result;
	}

	private static string GetSharingEmailDescriptionHtmlObsolete(CultureInfo emailCulture, bool displayPreviewImage, string directUrl, string followUrl, string anonymousUrl, string delveUrl, string sharingDirectLinkResource, string sharingFollowLinkResource, string itemDirectLinkText, string sharingDelveLinkResource, string senderName)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("<table border=\"0\" cellpadding=\"0\" cellspacing=\"0\" dir=\"{0}\"><tr><td align=\"{1}\" valign=\"top\">", SPResource.GetString(emailCulture, "DirectionDirValue"), SPResource.GetString(emailCulture, "AlignLeft"));
		if (displayPreviewImage)
		{
			stringBuilder.Append("<div style=\"margin-right: 16px;\">");
			stringBuilder.AppendFormat("<img src=\"cid:{0}\" width=\"144\" style=\"box-shadow: 0px 0px 6px #7f7f7f;\" />", DOCUMENT_PREVIEW_CONTENT_ID);
			stringBuilder.Append("</div>");
			stringBuilder.AppendFormat("</td><td align=\"{0}\" valign=\"top\">", SPResource.GetString(emailCulture, "AlignLeft"));
		}
		string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			SPHttpUtility.UrlPathEncode(directUrl, allowHashParameter: true, encodeUnicodeCharacters: false),
			SPHttpUtility.HtmlEncode(itemDirectLinkText)
		});
		AppendResourceLinkHtml(emailCulture, SPResource.GetString(emailCulture, sharingDirectLinkResource, text), stringBuilder);
		stringBuilder.Append("</div>");
		if (!string.IsNullOrEmpty(anonymousUrl))
		{
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 22px\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text2 = SPHttpUtility.UrlPathEncode(anonymousUrl, allowHashParameter: true, encodeUnicodeCharacters: false);
			stringBuilder.Append(SPResource.GetString(emailCulture, "SharingLinkDocumentAnonymous", text2));
			stringBuilder.Append("</div>");
		}
		if (!string.IsNullOrEmpty(followUrl))
		{
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text3 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { SPHttpUtility.UrlPathEncode(followUrl, allowHashParameter: true, encodeUnicodeCharacters: false) });
			stringBuilder.Append(SPResource.GetString(emailCulture, sharingFollowLinkResource, text3, "</a>"));
			stringBuilder.Append("</div>");
		}
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AdvertiseNativeAppsInSharingEmails))
		{
			stringBuilder.Append("<hr style=\"width:100%;size:2;color:\"" + SPMailMessageHelper.DefaultTextColor + "\" />");
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text4 = SPHttpUtility.UrlPathEncode("https://bnc.lt/download-OneDrive-businessA", allowHashParameter: true, encodeUnicodeCharacters: false);
			string text5 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { text4 });
			string text6 = SPHttpUtility.HtmlEncode(SPResource.GetString(emailCulture, "SharingLinkNativeAppAdvertisementAltText"));
			string text7 = string.Format(emailCulture, "<a href=\"{0}\"><img src=\"cid:{1}\" alt=\"{2}\"/></a>", new object[3] { text4, BRANDING_ID, text6 });
			stringBuilder.Append(SPResource.GetString(emailCulture, "SharingLinkNativeAppAdvertisement", text5, "</a>", text7));
			stringBuilder.Append("</div>");
		}
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.PulseWebOneDriveEmailSharing))
		{
			GetDelveLinkHtmlObsolete(delveUrl, senderName, sharingDelveLinkResource, emailCulture, stringBuilder);
		}
		stringBuilder.Append("</td></tr></table>");
		return stringBuilder.ToString();
	}

	private static string GetSharingEmailDescriptionHtml(CultureInfo emailCulture, bool displayPreviewImage, string directUrl, string followUrl, string anonymousUrl, string sharingDirectLinkResource, string sharingFollowLinkResource, string itemDirectLinkText, out int followLinkLength)
	{
		followLinkLength = 0;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("<table border=\"0\" cellpadding=\"0\" cellspacing=\"0\" dir=\"{0}\"><tr><td align=\"{1}\" valign=\"top\">", SPResource.GetString(emailCulture, "DirectionDirValue"), SPResource.GetString(emailCulture, "AlignLeft"));
		if (displayPreviewImage)
		{
			stringBuilder.Append("<div style=\"margin-right: 16px;\">");
			stringBuilder.AppendFormat("<img src=\"cid:{0}\" width=\"144\" style=\"box-shadow: 0px 0px 6px #7f7f7f;\" />", DOCUMENT_PREVIEW_CONTENT_ID);
			stringBuilder.Append("</div>");
			stringBuilder.AppendFormat("</td><td align=\"{0}\" valign=\"top\">", SPResource.GetString(emailCulture, "AlignLeft"));
		}
		string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			SPHttpUtility.UrlPathEncode(directUrl, allowHashParameter: true, encodeUnicodeCharacters: false),
			SPHttpUtility.HtmlEncode(itemDirectLinkText)
		});
		AppendResourceLinkHtml(emailCulture, SPResource.GetString(emailCulture, sharingDirectLinkResource, text), stringBuilder);
		stringBuilder.Append("</div>");
		if (!string.IsNullOrEmpty(anonymousUrl))
		{
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 22px\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text2 = SPHttpUtility.UrlPathEncode(anonymousUrl, allowHashParameter: true, encodeUnicodeCharacters: false);
			stringBuilder.Append(SPResource.GetString(emailCulture, "SharingLinkDocumentAnonymous", text2));
			stringBuilder.Append("</div>");
		}
		if (!string.IsNullOrEmpty(followUrl))
		{
			stringBuilder.AppendFormat("<div id=\"Follow\" style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text3 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { SPHttpUtility.UrlPathEncode(followUrl, allowHashParameter: true, encodeUnicodeCharacters: false) });
			stringBuilder.Append(SPResource.GetString(emailCulture, sharingFollowLinkResource, text3, "</a>"));
			stringBuilder.Append("</div>");
		}
		if (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.AdvertiseNativeAppsInSharingEmails))
		{
			stringBuilder.Append("<hr style=\"width:100%;size:2;color:\"" + SPMailMessageHelper.DefaultTextColor + "\" />");
			stringBuilder.AppendFormat("<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", SPResource.GetString(emailCulture, "SharingLinkAnonymousFontSize"), SPResource.GetString(emailCulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''));
			string text4 = SPHttpUtility.UrlPathEncode("https://bnc.lt/download-OneDrive-businessA", allowHashParameter: true, encodeUnicodeCharacters: false);
			string text5 = string.Format(emailCulture, "<a href=\"{0}\">", new object[1] { text4 });
			string text6 = SPHttpUtility.HtmlEncode(SPResource.GetString(emailCulture, "SharingLinkNativeAppAdvertisementAltText"));
			string text7 = string.Format(emailCulture, "<a href=\"{0}\"><img src=\"cid:{1}\" alt=\"{2}\"/></a>", new object[3] { text4, BRANDING_ID, text6 });
			stringBuilder.Append(SPResource.GetString(emailCulture, "SharingLinkNativeAppAdvertisement", text5, "</a>", text7));
			stringBuilder.Append("</div>");
		}
		stringBuilder.Append("</td></tr></table>");
		return stringBuilder.ToString();
	}

	private static void AppendResourceLinkHtml(CultureInfo emailCulture, string linkToStyle, StringBuilder descriptionBuilder)
	{
		string format = "<div style=\"margin-bottom: 8px; font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + ";\">";
		descriptionBuilder.AppendFormat(format, SPResource.GetString(emailCulture, "SharingLinkDirectFontSize"), SPResource.GetString(emailCulture, "SharingLinkDirectFontFamily").Replace('"', '\''));
		descriptionBuilder.Append(linkToStyle);
		descriptionBuilder.Append("</div>");
	}

	private static string GetSharingEmailCustomMessageHtml(CultureInfo emailCulture, string customMessage, string sharingDefaultMessageResource, string senderFullName)
	{
		string text = string.Empty;
		if (!string.IsNullOrEmpty(customMessage))
		{
			text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(customMessage.Trim(), allowHtmlTags: false);
		}
		if (string.IsNullOrEmpty(text))
		{
			text = SPHttpUtility.HtmlEncode(SPResource.GetString(emailCulture, sharingDefaultMessageResource, senderFullName));
		}
		return text;
	}

	private static string GetBodyForEmailToRequestor(SPListItem request, SPObjectType requestedType, SPWeb web, bool isMessageUpdate, int status)
	{
		string empty = string.Empty;
		if (isMessageUpdate)
		{
			string urlToPendingRequestsPage = SPAccessRequestsUtility.GetUrlToPendingRequestsPage(web, SPAccessRequestsUtility.RequestsPageType.PersonalViewOfPermissions);
			return empty + GetHyperLinkForEmail(urlToPendingRequestsPage, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_PromptForRequestorResponse"));
		}
		if (status == 1)
		{
			string urlFromFieldUrlValueString = SPAccessRequestsUtility.GetUrlFromFieldUrlValueString(request[SPAccessRequestsUtility.FieldIds.RequestedObjectUrl] as string);
			string text = "AccReq_VisitSiteMessage";
			return empty + GetHyperLinkForEmail(urlFromFieldUrlValueString, SPResource.GetString(CultureInfo.CurrentUICulture, requestedType switch
			{
				SPObjectType.Item => "AccReq_VisitItemMessage", 
				SPObjectType.Web => "AccReq_VisitSiteMessage", 
				SPObjectType.List => "AccReq_VisitListMessage", 
				_ => "AccReq_VisitSiteMessage", 
			}));
		}
		string urlToPendingRequestsPage2 = SPAccessRequestsUtility.GetUrlToPendingRequestsPage(web, SPAccessRequestsUtility.RequestsPageType.PersonalViewOfPermissions);
		return empty + GetHyperLinkForEmail(urlToPendingRequestsPage2, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_RequestAgainMessage"));
	}

	private static string GetBodyForEmailToSiteOwner(SPWeb web)
	{
		string empty = string.Empty;
		string urlToPendingRequestsPage = SPAccessRequestsUtility.GetUrlToPendingRequestsPage(web, SPAccessRequestsUtility.RequestsPageType.PendingRequestsAndInvitations);
		empty += GetHyperLinkForEmail(urlToPendingRequestsPage, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_PromptForOwnerResponse"));
		if (SPAccessRequestsUtility.ShouldDisplayMembersCanShareAttractUI(web))
		{
			empty += GetBodyForMembersCanShareAttractUI(web);
		}
		return empty;
	}

	private static string GetBodyForOneClickApprovalEmailToSiteOwner(SPWeb web, string accReqID)
	{
		string empty = string.Empty;
		string urlToPendingRequestsPage = SPAccessRequestsUtility.GetUrlToPendingRequestsPage(web, SPAccessRequestsUtility.RequestsPageType.PendingRequestsAndInvitations);
		string strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(urlToPendingRequestsPage, ApproveAccessRequestActionQuery, "true");
		string strUrl2 = SPUtilityInternal.AppendQueryStringParameterToUrl(urlToPendingRequestsPage, ApproveAccessRequestActionQuery, "false");
		if (string.IsNullOrEmpty(accReqID))
		{
			strUrl = urlToPendingRequestsPage;
			strUrl2 = urlToPendingRequestsPage;
		}
		else
		{
			strUrl = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl, AccessRequestIDQuery, accReqID);
			strUrl2 = SPUtilityInternal.AppendQueryStringParameterToUrl(strUrl2, AccessRequestIDQuery, accReqID);
		}
		empty += string.Format(CultureInfo.InvariantCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_AccOrDenyEmailBodyLink"), "<a href =\"" + SPHttpUtility.UrlPathEncode(strUrl, allowHashParameter: true) + "\">", "</a>", "<a href =\"" + SPHttpUtility.UrlPathEncode(strUrl2, allowHashParameter: true) + "\">", "</a>");
		if (SPAccessRequestsUtility.ShouldDisplayMembersCanShareAttractUI(web))
		{
			empty += GetBodyForMembersCanShareAttractUI(web);
		}
		return empty;
	}

	private static string GetBodyForMembersCanShareAttractUI(SPWeb web)
	{
		string empty = string.Empty;
		string serverRelativeUrl = web.ServerRelativeUrl;
		serverRelativeUrl = SPUrlUtility.CombineUrl(serverRelativeUrl, SPUtility.GetLayoutsFolder(web));
		serverRelativeUrl = SPUrlUtility.CombineUrl(serverRelativeUrl, "setrqacc.aspx?type=web");
		serverRelativeUrl = SPUtility.GetFullUrl(web.Site, serverRelativeUrl);
		empty += string.Format(CultureInfo.InvariantCulture, "<div style=\"font-size: {0}; font-family: {1}; color: {2}; margin-top: 16px\">", new object[3]
		{
			SPResource.GetString(CultureInfo.CurrentUICulture, "SharingLinkAnonymousFontSize"),
			SPResource.GetString(CultureInfo.CurrentUICulture, "SharingLinkAnonymousFontFamily").Replace('"', '\''),
			SPMailMessageHelper.DefaultTextColor
		});
		empty += string.Format(CultureInfo.InvariantCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_AdvertiseMembersCanShare"), new object[2]
		{
			"<a href =\"" + SPHttpUtility.UrlPathEncode(serverRelativeUrl, allowHashParameter: true) + "\">",
			"</a>"
		});
		return empty + "</div>";
	}

	private static string GetRequestorStatusChangeMessage(string objRequestedTitle, string reqForDisplayName, bool isRequestOnBehalfMode, int status)
	{
		string empty = string.Empty;
		if (status == 1)
		{
			if (isRequestOnBehalfMode)
			{
				return string.Format(CultureInfo.InvariantCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "AccReqOnBehalf_MessageToRequestorOnApproval"), new object[2] { reqForDisplayName, objRequestedTitle });
			}
			return SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_MessageToRequestorOnApproval", objRequestedTitle);
		}
		if (isRequestOnBehalfMode)
		{
			return SPResource.GetString(CultureInfo.CurrentUICulture, "AccReqOnBehalf_MessageToRequestorOnDenial", objRequestedTitle);
		}
		return SPResource.GetString(CultureInfo.CurrentUICulture, "AccReq_MessageToRequestorOnDenial", objRequestedTitle);
	}

	private static string GetHyperLinkForEmail(string fullUrl, string hyperlinkTitle)
	{
		return "<a href = \"" + SPHttpUtility.UrlPathEncode(fullUrl, allowHashParameter: true) + "\">" + hyperlinkTitle + "</a>";
	}

	private static void AppendMessageLine(StringBuilder message, string line)
	{
		message.Append(line);
		message.Append("<br />");
	}

	private static void LogException(string method, Exception exception)
	{
		ULS.SendTraceTag(7094622u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingEmailHelper." + method + ": " + exception.ToString());
	}
}
