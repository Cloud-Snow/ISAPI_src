using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Microfeed;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Provides methods to add, delete, retrieve, and manage a user's colleagues.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ColleagueManager : PrivacyItemManagerBase<Colleague>
{
	internal const string FollowPersonQuery = "FollowPerson";

	/// <summary>Gets the default privacy policy associated with the colleagues in the <see cref="T:Microsoft.Office.Server.UserProfiles.ColleagueManager" /> object.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyItem" /> object that contains the default policy.</returns>
	public override PrivacyPolicyItem DefaultPolicy => (PrivacyPolicyItem)PrivacyPolicyManager.GetInstance(m_objOwnerProfile.ProfileManager)[PrivacyPolicyIdConstants.MyColleaguesOnMySite];

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.Colleague" /> object for the specified user profile.</summary>
	/// <returns>A Colleague object.</returns>
	/// <param name="userProfile">The UserProfile object of the colleague.</param>
	public Colleague this[UserProfile userProfile]
	{
		get
		{
			if (userProfile == null)
			{
				throw new ArgumentNullException("userProfile");
			}
			Colleague[] items = GetItems();
			foreach (Colleague colleague in items)
			{
				if (colleague.Profile.ID.Equals(userProfile.ID))
				{
					return colleague;
				}
			}
			throw new PrivacyItemNotFoundException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs5V15" : "Exception_mylinks_cs5"));
		}
	}

	internal int MySiteHostCompatibilityVersion => m_objOwnerProfile.PrivacyItemLoader.MySiteHostCompatibilityVersion;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ColleagueManager" /> class.</summary>
	/// <param name="userProfile">The <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object of the colleague.</param>
	public ColleagueManager(UserProfile userProfile)
		: base(userProfile, Microsoft.Office.Server.UserProfiles.InternalQueryType.Colleagues)
	{
	}

	internal override Colleague[] GetItemsFromPrivacyItemLoader(Microsoft.Office.Server.UserProfiles.PrivacyItemLoader privacyItemLoader, Privacy privacyLevel)
	{
		return privacyItemLoader.GetColleagues(privacyLevel).ToArray();
	}

	/// <summary>Gets the list of groups this colleague is under.</summary>
	/// <returns>A list of groups this colleague is under.</returns>
	public override StringCollection GetGroupList()
	{
		StringCollection groupList = base.GetGroupList();
		groupList.Add(Microsoft.Office.Server.UserProfiles.QuickLinksConstants.LocString_PeersGroup);
		AppendUniqueGroupList(groupList);
		return groupList;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="dataTable">.</param>
	protected internal override void ModifyDataTable(DataTable dataTable)
	{
		dataTable.Columns.Add("ColleagueRecordId", typeof(long));
		dataTable.Columns.Add("LinkUserID", typeof(Guid));
		dataTable.Columns.Add("PreferredName", typeof(string));
		dataTable.Columns.Add("PersonTitle", typeof(string));
		dataTable.Columns.Add("Email", typeof(string));
		dataTable.Columns.Add("SipAddress", typeof(string));
		dataTable.Columns.Add("NTName", typeof(string));
		dataTable.Columns.Add("ContentClass", typeof(string));
		dataTable.Columns.Add("PictureURL", typeof(string));
		dataTable.Columns.Add("Department", typeof(string));
		if (base.HasRightsToPrivacy)
		{
			dataTable.Columns.Add("LinkUserIdIsWorkgroup", typeof(bool));
		}
	}

	/// <summary>Updates the colleague in the user profile store.</summary>
	/// <param name="dataRow">The DataRow in the user profile store to update.</param>
	/// <param name="privacyItem">The modified colleague.</param>
	protected internal override void ModifyDataRow(DataRow dataRow, Colleague privacyItem)
	{
		dataRow["ColleagueRecordId"] = privacyItem.Profile.RecordId;
		dataRow["LinkUserID"] = privacyItem.Profile.ID;
		dataRow["PreferredName"] = privacyItem.Profile["PreferredName"].Value;
		dataRow["Email"] = privacyItem.Profile["WorkEmail"].Value;
		dataRow["SipAddress"] = privacyItem.Profile["SPS-SipAddress"].Value;
		dataRow["NTName"] = privacyItem.Profile["AccountName"].Value;
		dataRow["PictureURL"] = privacyItem.Profile["PictureURL"].Value;
		dataRow["Title"] = privacyItem.Profile["Title"].Value;
		dataRow["Department"] = privacyItem.Profile["Department"].Value;
		dataRow["ContentClass"] = "urn:content-class:SPSPeople";
		if (dataRow.Table.Columns.Contains("LinkUserIdIsWorkgroup"))
		{
			dataRow["LinkUserIdIsWorkgroup"] = privacyItem.IsInWorkGroup;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item"></param>
	protected internal override object RepresentedObjectUniqueIdentifier(Colleague item)
	{
		return item.Profile.ID;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item1"></param>
	/// <param name="item2"></param>
	protected internal override bool RepresentedObjectEquals(Colleague item1, Colleague item2)
	{
		return item1.Profile.ID.Equals(item2.Profile.ID);
	}

	internal static UserProfile GetUserProfileForColleague(Colleague colleague)
	{
		return colleague.Profile;
	}

	/// <summary>Creates a <see cref="T:Microsoft.Office.Server.UserProfiles.Colleague" /> object with the specified type and privacy level.</summary>
	/// <returns>A newly created <see cref="T:Microsoft.Office.Server.UserProfiles.Colleague" /> object.</returns>
	/// <param name="colleague">The <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> object of the colleague.</param>
	/// <param name="colleagueGroupType">One of the following: Peer, UserSpecified, or General.</param>
	/// <param name="strGroup">The name of the group the colleague should be under.</param>
	/// <param name="isInWorkgroup">Determines whether the colleague should be part of a work group.</param>
	/// <param name="privacyLevel">The privacy level of the colleague.</param>
	public Colleague Create(UserProfile colleague, ColleagueGroupType colleagueGroupType, string strGroup, bool isInWorkgroup, Privacy privacyLevel)
	{
		return CreateWithOrWithoutEmailNotification(colleague, colleagueGroupType, strGroup, isInWorkgroup, privacyLevel, sendEmail: true);
	}

	public Colleague CreateWithoutEmailNotification(UserProfile colleague, ColleagueGroupType colleagueGroupType, string strGroup, bool isInWorkgroup, Privacy privacyLevel)
	{
		return CreateWithOrWithoutEmailNotification(colleague, colleagueGroupType, strGroup, isInWorkgroup, privacyLevel, sendEmail: false);
	}

	private Colleague CreateWithOrWithoutEmailNotification(UserProfile colleague, ColleagueGroupType colleagueGroupType, string strGroup, bool isInWorkgroup, Privacy privacyLevel, bool sendEmail)
	{
		if (colleague == null)
		{
			throw new ArgumentNullException("colleague");
		}
		Microsoft.Office.Server.UserProfiles.ColleagueCreatePrerequisiteData colleagueCreatePrerequisiteData = m_objOwnerProfile.PrivacyItemLoader.CheckColleagueManagerCreatePrerequisites(colleague);
		if (colleagueCreatePrerequisiteData.IsFollowing)
		{
			throw new PrivacyItemExistsException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs4V15" : "Exception_mylinks_cs4"));
		}
		int peopleFollowingLimit = m_objOwnerProfile.ProfileManager.UserProfileApplicationProxy.PeopleFollowingLimit;
		if (colleagueCreatePrerequisiteData.ColleagueCount >= peopleFollowingLimit)
		{
			throw new PrivacyItemLimitReachedException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("Exception_mylinks_cs29"), new object[1] { peopleFollowingLimit }));
		}
		Colleague colleague2 = new Colleague(m_objOwnerProfile, colleague, colleagueGroupType, strGroup, isInWorkgroup, privacyLevel);
		if (MySiteHostCompatibilityVersion >= 15 && m_objOwnerProfile.FeedPrivacyActivity.HasFlag(Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.FollowPerson))
		{
			CreateNewFollowingMicroBlog(colleague2);
		}
		if (sendEmail)
		{
			try
			{
				SendColleagueAddEmailNotification(colleague, MySiteHostCompatibilityVersion, colleagueCreatePrerequisiteData.IsFollowedBy, isInWorkgroup, privacyLevel);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1673160u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SendColleagueAddEmailNotification() Failed. ToEmail: '{0}' Exception: {1}", colleague["WorkEmail"].Value, ex.ToString());
			}
		}
		return colleague2;
	}

	private static void CreateNewFollowingMicroBlog(Colleague newItem)
	{
		try
		{
			SPMicrofeedManager sPMicrofeedManager = new SPMicrofeedManager();
			SPMicrofeedPostOptions sPMicrofeedPostOptions = new SPMicrofeedPostOptions();
			sPMicrofeedPostOptions.DefinitionName = "Microsoft.SharePoint.Microfeed.ColleagueFollowing";
			sPMicrofeedPostOptions.PeopleList.Add(newItem.Profile.AccountName);
			sPMicrofeedPostOptions.ContentFormattingOption = SPMicrofeedContentFormattingOption.None;
			sPMicrofeedManager.Post(sPMicrofeedPostOptions);
		}
		catch
		{
			ULS.SendTraceTag(1050146u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ColleagueManager.CreateFollowingMicroBlog() Failed for :'{0}'", newItem.Profile.AccountName);
		}
	}

	private void SendColleagueAddEmailNotification(UserProfile toProfile, int mySiteHostCompatibilityVersion, bool isNowBidirectionalRelationship, bool isInWorkgroup, Privacy privacyLevel)
	{
		bool flag = null != toProfile["WorkEmail"].Value;
		if (flag && toProfile["SPS-EmailOptin"].Value != null)
		{
			flag = ((int)toProfile["SPS-EmailOptin"].Value & 2) == 0;
		}
		if (!flag)
		{
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(SPServiceContext.Current);
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(SPServiceContext.Current);
		string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, rawPartitionID);
		string mySiteEmailSenderName = proxy.GetMySiteEmailSenderName(rawPartitionID);
		if (mySiteHostCompatibilityVersion >= 15)
		{
			bool flag2 = false;
			MailMessage mailMessage = null;
			try
			{
				using SPSite sPSite = new SPSite(mySitePortalUrl);
				mailMessage = CreateColleagueAddNotificationMailMessage(sPSite, mySiteEmailSenderName, toProfile, isNowBidirectionalRelationship);
				using SPSmtpClient smtpClient = new SPSmtpClient(sPSite);
				flag2 = SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage);
				return;
			}
			finally
			{
				if (mailMessage != null)
				{
					SPMailMessageHelper.DisposeAttachmentStreams(mailMessage);
					mailMessage.Dispose();
				}
				if (!flag2)
				{
					ULS.SendTraceTag(1651017u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SendColleagueAddEmailNotification() Failed. ToEmail: '{0}'", toProfile["WorkEmail"].Value);
				}
			}
		}
		SendV4ColleagueAddEmailNotification(mySitePortalUrl, mySiteEmailSenderName, toProfile, isNowBidirectionalRelationship, isInWorkgroup, privacyLevel);
	}

	private MailMessage CreateColleagueAddNotificationMailMessage(SPSite mySiteHost, string mySiteEmailSenderName, UserProfile toProfile, bool isNowBidirectionalRelationship)
	{
		string displayName = m_objOwnerProfile.DisplayName;
		string adderProfileUrl = SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(m_objOwnerProfile.PublicUrl.AbsoluteUri));
		string senderAddress = (string)m_objOwnerProfile["WorkEmail"].Value;
		string recipientAddress = (string)toProfile["WorkEmail"].Value;
		CultureInfo emailCultureForRecipient = SPMailMessageHelper.GetEmailCultureForRecipient(mySiteHost.RootWeb, recipientAddress);
		List<EmbeddedAttachment> embeddedAttachments = new List<EmbeddedAttachment>();
		string sourceUrl = ((toProfile.PublicUrl != null) ? toProfile.PublicUrl.AbsoluteUri : m_objOwnerProfile.PublicUrl.AbsoluteUri);
		string editProfileUrl = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetEditProfileUrl(SPServiceContext.Current, sourceUrl, "Preferences");
		string publicProfileUrl = MobileUrlUtility.GetPublicProfileUrl(m_objOwnerProfile.AccountName);
		string subject = string.Format(emailCultureForRecipient, StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_SubjectV15", emailCultureForRecipient), new object[1] { displayName });
		string imageUrl = (string)m_objOwnerProfile["PictureURL"].Value;
		string text = "AdderPicture_" + m_objOwnerProfile.ID.ToString("N");
		Stream stream = SPMailMessageHelper.AddImageAttachmentFromContentDatabase(imageUrl, text, embeddedAttachments);
		string sidebarHtml = string.Empty;
		if (stream != null)
		{
			sidebarHtml = string.Format(emailCultureForRecipient, "<img src=\"cid:{0}\" width=\"96\" />", new object[1] { text });
		}
		StringBuilder stringBuilder = new StringBuilder();
		AppendColleagueBodyHtml(stringBuilder, emailCultureForRecipient, displayName, adderProfileUrl, publicProfileUrl, isNowBidirectionalRelationship);
		AppendColleagueFooterHtml(stringBuilder, emailCultureForRecipient, editProfileUrl);
		MailMessage socialNotificationMailMessage = SPMailMessageHelper.GetSocialNotificationMailMessage(mySiteHost.RootWeb, senderAddress, displayName, useSenderAddressAsFromAddress: false, recipientAddress, emailCultureForRecipient, subject, sidebarHtml, stringBuilder.ToString(), string.Empty, embeddedAttachments);
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.TryCreateMailAddress(mySiteEmailSenderName, out var mailAddress))
		{
			socialNotificationMailMessage.From = mailAddress;
		}
		return socialNotificationMailMessage;
	}

	private static void AppendColleagueBodyHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, string adderName, string adderProfileUrl, string mobileAdderProfileUrl, bool isNowBidirectionalRelationship)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 21px;\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_DefaultFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_DefaultFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_HeaderV15", emailCulture)), new object[1] { string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2] { adderProfileUrl, adderName }) });
		if (isNowBidirectionalRelationship)
		{
			AppendWebAndMobileLinkHtml(descriptionBuilder, emailCulture, adderProfileUrl, mobileAdderProfileUrl);
		}
		descriptionBuilder.Append("</div>");
		if (isNowBidirectionalRelationship)
		{
			descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 2px;\">", new object[2]
			{
				StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_DefaultFontSizeV15", emailCulture),
				StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_DefaultFontFamilyV15", emailCulture).Replace('"', '\'')
			});
			descriptionBuilder.Append(SPHttpUtility.HtmlEncode(string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_AlreadyBidirectionalV15", emailCulture), new object[1] { adderName })));
			descriptionBuilder.Append("</div>");
		}
		else
		{
			string text = UrlUtility.SafeAppendQueryStringParameter(adderProfileUrl, "FollowPerson", "1");
			descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.DefaultTextColor + "; margin-bottom: 2px;\">", new object[2]
			{
				StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FollowLinkFontSizeV15", emailCulture),
				StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FollowLinkFontFamilyV15", emailCulture).Replace('"', '\'')
			});
			descriptionBuilder.AppendFormat(emailCulture, "<a href=\"{0}\">", new object[1] { text });
			descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(string.Format(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_NotBidirectionalV15", emailCulture), new object[1] { adderName })));
			descriptionBuilder.Append("</a>");
			descriptionBuilder.Append("</div>");
			AppendWebAndMobileLinkHtml(descriptionBuilder, emailCulture, text, mobileAdderProfileUrl);
		}
	}

	private static void AppendWebAndMobileLinkHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, string adderProfileUrl, string mobileAdderProfileUrl)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; color: " + SPMailMessageHelper.SubtleTextColor + ";\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_ContentLinkFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_ContentLinkFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		string text = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			adderProfileUrl,
			StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Web", emailCulture)
		});
		string text2 = string.Format(emailCulture, "<a href=\"{0}\">{1}</a>", new object[2]
		{
			mobileAdderProfileUrl,
			StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Mobile", emailCulture)
		});
		descriptionBuilder.AppendFormat(emailCulture, StringResourceManager.GetStringWithCultureInfo("Email_ContentLink_Format", emailCulture), new object[2] { text, text2 });
		descriptionBuilder.Append("</div>");
	}

	private static void AppendColleagueFooterHtml(StringBuilder descriptionBuilder, CultureInfo emailCulture, string emailSettingsUrl)
	{
		descriptionBuilder.AppendFormat(emailCulture, "<div style=\"font-size: {0}; font-family: {1}; margin-top: 20px; color: " + SPMailMessageHelper.DefaultTextColor + ";\">", new object[2]
		{
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FooterFontSizeV15", emailCulture),
			StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FooterFontFamilyV15", emailCulture).Replace('"', '\'')
		});
		descriptionBuilder.AppendFormat(emailCulture, SPHttpUtility.HtmlEncode(StringResourceManager.GetStringWithCultureInfo("Email_AddColleague_FooterV15", emailCulture)), new object[2]
		{
			"<a href=\"" + emailSettingsUrl + "\">",
			"</a>"
		});
		descriptionBuilder.Append("</div>");
	}

	private void SendV4ColleagueAddEmailNotification(string mySiteHostUrl, string mySiteEmailSenderName, UserProfile toProfile, bool isNowBidirectionalRelationship, bool isInWorkgroup, Privacy privacyLevel)
	{
		bool flag = !isNowBidirectionalRelationship;
		if (flag)
		{
			flag = privacyLevel == Privacy.Public || privacyLevel == Privacy.Contacts || (privacyLevel == Privacy.Organization && isInWorkgroup) || (privacyLevel == Privacy.Manager && m_objOwnerProfile.GetManager() == toProfile);
		}
		if (!flag)
		{
			return;
		}
		using SPSite sPSite = new SPSite(mySiteHostUrl);
		string text = m_objOwnerProfile["PreferredName"].Value.ToString();
		string text2 = "<a href='" + SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(m_objOwnerProfile.PublicUrl.AbsoluteUri)) + "'>" + SPHttpUtility.HtmlEncode(text) + "</a>";
		string text3 = UrlUtility.EnsureTrailingSlash(mySiteHostUrl) + "default.aspx";
		string text4 = sPSite.RootWeb.Url + "/" + SPUtility.ContextLayoutsFolder + "/EditProfile.aspx?emailpref=1";
		string value = (string)toProfile["WorkEmail"].Value;
		string format = StringResourceManager.GetString("Email_AddColleague_Title");
		format = string.Format(CultureInfo.InvariantCulture, format, new object[1] { text });
		string format2 = StringResourceManager.GetString("Email_AddColleague_Body");
		format2 = string.Format(CultureInfo.InvariantCulture, format2, new object[3] { text2, text3, text4 });
		format2 += "<br/><br/>";
		if (!isNowBidirectionalRelationship)
		{
			format2 += Microsoft.Office.Server.UserProfiles.MySiteEmailJob.GetAddColleagueEmailHelpText(toProfile);
		}
		format2 += Microsoft.Office.Server.UserProfiles.MySiteEmailJob.GetMySiteEmailFooterTextV4();
		format2 = "<div style=\"" + Microsoft.Office.Server.Administration.UserProfileApplication.MySiteEmailFontStyle + "\">" + format2 + "</div>";
		bool flag2 = true;
		try
		{
			StringDictionary stringDictionary = new StringDictionary();
			stringDictionary.Add("to", value);
			stringDictionary.Add("content-type", "text/html");
			stringDictionary.Add("subject", format);
			if (!string.IsNullOrEmpty(mySiteEmailSenderName))
			{
				stringDictionary.Add("from", mySiteEmailSenderName);
			}
			flag2 = SPUtility.SendEmail(sPSite.RootWeb, stringDictionary, format2);
		}
		finally
		{
			if (!flag2)
			{
				ULS.SendTraceTag(942961784u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ColleagueManager.SendMail() Failed. EmailSubject:'{0}', EmailBody:'{1}'", format, format2);
			}
		}
	}

	/// <summary>Determines whether the specified user is a colleague of this colleague.</summary>
	/// <returns>true if the specified user is a colleague of this colleague; otherwise, false.</returns>
	/// <param name="userId">A valid user ID.</param>
	public bool IsColleague(Guid userId)
	{
		if (m_objOwnerProfile.PrivacyItemLoader.ColleaguesLoaded())
		{
			Colleague[] items = GetItems();
			foreach (Colleague colleague in items)
			{
				if (colleague.Profile.ID.Equals(userId))
				{
					return true;
				}
			}
			return false;
		}
		return m_objOwnerProfile.PrivacyItemLoader.CheckColleagueRelationship(userId);
	}

	public bool IsColleague(long recordID)
	{
		if (m_objOwnerProfile.PrivacyItemLoader.ColleagueIDsLoaded())
		{
			return m_objOwnerProfile.PrivacyItemLoader.GetColleagueIDs().Contains(recordID);
		}
		return m_objOwnerProfile.PrivacyItemLoader.CheckColleagueRelationship(recordID);
	}

	internal Hashtable GetSuggestionsFromEmail(List<string> emails)
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		long lFailedCount = 0L;
		Hashtable hashtable = new Hashtable();
		List<UserProfile> bulkUserProfilesByEmail = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfilesByEmail(m_objOwnerProfile.ProfileManager, emails, includeNullsForUnresolvableUsers: false, ref lFailedCount);
		foreach (UserProfile item in bulkUserProfilesByEmail)
		{
			if (item != null)
			{
				string text = (string)item["WorkEmail"].Value;
				string text2 = (string)item["SPS-SipAddress"].Value;
				if (!string.IsNullOrEmpty(text))
				{
					hashtable[text] = item;
				}
				if (!string.IsNullOrEmpty(text2))
				{
					hashtable[text2] = item;
				}
			}
		}
		return hashtable;
	}

	internal Hashtable GetSuggestionsFromMemberships()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		Hashtable hashtable = new Hashtable();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "membership_getColleagueSuggestions");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
			List<double> list = new List<double>();
			List<long> list2 = new List<long>();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
				while (sqlDataReader.Read())
				{
					double item = (double)sqlDataReader["Weight"];
					long item2 = (long)sqlDataReader["RecordId"];
					list.Add(item);
					list2.Add(item2);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869375335u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling GetSuggestionsFromMemberships for user '{0}': {1}.", m_objOwnerProfile.ID.ToString(), ex);
				throw new PrivacyItemDataException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs7V15" : "Exception_mylinks_cs7"));
			}
			if (list2 != null && list2.Count > 0)
			{
				long lFailedCount = 0L;
				int num = 0;
				List<UserProfile> list3 = null;
				list3 = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objOwnerProfile.ProfileManager, list2, includeNullsForUnresolvableUsers: true, ref lFailedCount);
				if (list.Count != list3.Count)
				{
					ULS.SendTraceTag(1681221168u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Mismatch in count of user profiles and weights.");
				}
				foreach (UserProfile item3 in list3)
				{
					if (item3 != null)
					{
						hashtable[item3] = list[num];
						num = checked(num + 1);
					}
				}
			}
		}
		return hashtable;
	}

	/// <summary>Gets the colleague's colleagues.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> objects that represents the colleague's colleagues.</returns>
	public UserProfile[] GetColleaguesOfColleagues()
	{
		Microsoft.Office.Server.UserProfiles.MembershipGlobal.ValidateIsSelfOrAdminForRead(m_objOwnerProfile);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "QuickLinksRetrieveColleaguesOfColleagues");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@RecordId", SqlDbType.BigInt).Value = m_objOwnerProfile.RecordId;
			List<long> list = new List<long>();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
				while (sqlDataReader.Read())
				{
					long item = (long)sqlDataReader["ColleagueRecordId"];
					list.Add(item);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1869375338u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading links array for user '{0}': {1}", m_objOwnerProfile.ID.ToString(), ex);
				throw new PrivacyItemDataException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs8V15" : "Exception_mylinks_cs8"));
			}
			List<UserProfile> list2 = null;
			if (list != null && list.Count > 0)
			{
				long lFailedCount = 0L;
				list2 = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objOwnerProfile.ProfileManager, list, includeNullsForUnresolvableUsers: false, ref lFailedCount);
				if (list2 == null)
				{
					ULS.SendTraceTag(1681221169u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error loading the colleague of colleague profiles for user '{0}' - UserProfileCache.GetBulkUserProfiles returned null", m_objOwnerProfile.ID.ToString());
					throw new PrivacyItemDataException(StringResourceManager.GetString((MySiteHostCompatibilityVersion >= 15) ? "Exception_mylinks_cs8V15" : "Exception_mylinks_cs8"));
				}
				return list2.ToArray();
			}
		}
		return new UserProfile[0];
	}

	/// <summary>Gets the colleagues that the user and the colleague have in common or share.</summary>
	/// <returns>An array of <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> objects that represents the colleagues the user and the colleague have in common or share. </returns>
	public UserProfile[] GetCommonColleagues()
	{
		return GetCommonColleagues(null);
	}

	internal UserProfile[] GetCommonColleagues(int? mySiteHostCompatibilityVersion = null)
	{
		ProfileLoader profileLoader = ProfileLoader.GetProfileLoader(m_objOwnerProfile.UserProfileManager.UserProfileApplicationProxy, m_objOwnerProfile.UserProfileManager.PartitionID);
		profileLoader.LoadFullProfile = true;
		UserProfile userProfile = profileLoader.GetUserProfile();
		List<long> colleagueIDs = GetColleagueIDs(userProfile, userProfile.RecordId, mySiteHostCompatibilityVersion);
		List<long> colleagueIDs2 = GetColleagueIDs(m_objOwnerProfile, userProfile.RecordId, mySiteHostCompatibilityVersion);
		List<long> recordIdList = new List<long>(colleagueIDs.Intersect(colleagueIDs2));
		List<UserProfile> list = new List<UserProfile>();
		long lFailedCount = 0L;
		list = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_objOwnerProfile.UserProfileManager, recordIdList, includeNullsForUnresolvableUsers: false, ref lFailedCount);
		return list.ToArray();
	}

	private static List<long> GetColleagueIDs(UserProfile profile, long viewerRecordId, int? mySiteHostCompatibilityVersion)
	{
		List<long> list = null;
		if (profile.ColleagueData != null)
		{
			list = new List<long>();
			foreach (Microsoft.Office.Server.UserProfiles.ColleagueData colleagueDatum in profile.ColleagueData)
			{
				int mySiteHostCompatibilityVersion2 = mySiteHostCompatibilityVersion ?? profile.UserProfileManager.MySiteHostCompatibilityLevel;
				Privacy colleaguePrivacy = profile.PrivacyItemLoader.GetColleaguePrivacy(colleagueDatum.ColleaguePrivacyLevel, viewerRecordId, colleagueDatum.RecordID, mySiteHostCompatibilityVersion2);
				if ((int)((uint)colleaguePrivacy & (uint)profile.ViewerRights) > 0)
				{
					list.Add(colleagueDatum.RecordID);
				}
			}
		}
		else
		{
			list = profile.PrivacyItemLoader.GetColleagueIDs(mySiteHostCompatibilityVersion);
		}
		return list;
	}
}
