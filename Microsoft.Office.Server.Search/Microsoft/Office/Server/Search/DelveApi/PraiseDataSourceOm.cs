using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Mail;
using System.Runtime.Serialization;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Email;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.DataModel.Praise;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Microsoft.Office.Server.Search.EmailDigest.Common;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.DelveApi;

internal sealed class PraiseDataSourceOm : Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.IPraiseDataSource, IDisposable
{
	[DataContract]
	private sealed class PraiseEmailContent : Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase
	{
		private Dictionary<string, string> commonStrings;

		[DataMember]
		internal Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem Item { get; set; }

		[DataMember]
		internal string DelvePageUrl { get; set; }

		[DataMember]
		internal override Dictionary<string, string> CommonStrings => commonStrings ?? (commonStrings = new Dictionary<string, string>(4));
	}

	private sealed class PraiseEmailNotificationXslt : Microsoft.Office.Server.Search.EmailDigest.Common.EmailXsltBase
	{
		private const string XsltFilename = "PraiseEmailNotification.xslt";

		private const string UlsPrefix = "PraiseEmailNotificationXslt";

		internal static readonly PraiseEmailNotificationXslt Current = new PraiseEmailNotificationXslt();

		private PraiseEmailNotificationXslt()
			: base("PraiseEmailNotification.xslt", "PraiseEmailNotificationXslt")
		{
		}
	}

	private sealed class PraiseEmailNotification
	{
		private static readonly DataContractSerializer PraiseEmailContentXmlSerializer = new DataContractSerializer(typeof(PraiseEmailContent));

		private readonly SPContext spContext;

		internal readonly SPUser From;

		internal readonly SPUser To;

		internal readonly Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem PraiseItem;

		internal string Subject
		{
			get
			{
				string strId = (PraiseItem.BadgeId.HasValue ? ("L_Praise_Badge_" + PraiseItem.BadgeId.Value.ToString(CultureInfo.InvariantCulture) + "_Title_Text") : "PraiseEmailDefaultSubject");
				return Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(strId);
			}
		}

		internal static string Footer => Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId("PraiseEmailFooter");

		private string BadgeFileName
		{
			get
			{
				if (!PraiseItem.BadgeId.HasValue)
				{
					return null;
				}
				string path = "PraiseBadge" + PraiseItem.BadgeId.Value.ToString(CultureInfo.InvariantCulture) + ".png";
				string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath("template\\images", spContext.Site.CompatibilityLevel);
				return Path.Combine(versionedGenericSetupPath, path);
			}
		}

		private string DelvePageUrl
		{
			get
			{
				string baseUrlPath = SPUrlUtility.CombineUrl(spContext.Web.Url, SPUtility.GetLayoutsFolder(spContext.Site));
				return SPUrlUtility.CombineUrl(baseUrlPath, "me.aspx");
			}
		}

		private static void AddBadgeAttachment(Stream content, MailMessage mailMessage)
		{
			if (content != null)
			{
				Attachment item = new Attachment(content, "badge", "image/png");
				mailMessage.Attachments.Add(item);
			}
		}

		private static Stream LoadBadgeIcon(string fileName)
		{
			Stream result = null;
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-Praise-LoadBadgeIcon", TaggingUtilities.ReserveTag(8209231u), TaggingUtilities.ReserveTag(8209232u), TaggingUtilities.ReserveTag(8209233u)))
			{
				try
				{
					result = File.OpenRead(fileName);
					sPReliabilityMonitor.Success();
				}
				catch (IOException ex)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8209234u), ex);
				}
			}
			return result;
		}

		private static void Send(MailMessage mailMessage, Guid siteId, SPUserToken userToken, SPUserInfo userInfo, SPReliabilityMonitor monitor)
		{
			using (SPSite site = new SPSite(siteId))
			{
				using SPSmtpClient smtpClient = new SPSmtpClient(site);
				if (!SPMailMessageHelper.TrySendMailMessage(smtpClient, mailMessage, userToken, userInfo, useEwsIfFromCurrentUser: true))
				{
					monitor.ExpectedFailure(TaggingUtilities.ReserveTag(8209235u), "Failed to send Praise e-mail notification.");
					return;
				}
			}
			monitor.Success();
		}

		private static void Send(MailMessage mailMessage, Guid siteId, SPUserToken userToken, SPUserInfo userInfo, string badgeFile)
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-Praise-SendEmailNotification-Send", TaggingUtilities.ReserveTag(8209236u), TaggingUtilities.ReserveTag(8209237u), TaggingUtilities.ReserveTag(8209238u));
			Stream stream = null;
			try
			{
				if (badgeFile != null)
				{
					stream = LoadBadgeIcon(badgeFile);
					AddBadgeAttachment(stream, mailMessage);
				}
				Send(mailMessage, siteId, userToken, userInfo, sPReliabilityMonitor);
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8209239u), ex);
			}
			finally
			{
				stream?.Dispose();
			}
		}

		internal PraiseEmailNotification(SPContext spContext, SPUser from, SPUser to, Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem praiseItem)
		{
			this.spContext = spContext;
			From = from;
			To = to;
			PraiseItem = praiseItem;
		}

		private string CreateBody()
		{
			PraiseEmailContent praiseEmailContent = new PraiseEmailContent();
			praiseEmailContent.Item = PraiseItem;
			praiseEmailContent.DelvePageUrl = DelvePageUrl;
			praiseEmailContent.CommonStrings.Add("Subject", Subject);
			praiseEmailContent.CommonStrings.Add("Footer", Footer);
			PraiseEmailContent graph = praiseEmailContent;
			using MemoryStream memoryStream = new MemoryStream(1024);
			PraiseEmailContentXmlSerializer.WriteObject(memoryStream, graph);
			memoryStream.Position = 0L;
			return PraiseEmailNotificationXslt.Current.GetHtml(memoryStream);
		}

		private static bool TryGetManagerMailAddress(SPUser user, out MailAddress mailAddress)
		{
			using (new SPMonitoredScope("Praise:TryGetManagerMailAddress", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
			{
				UserProfileManager userProfileManager = new UserProfileManager(ServerContext.Current);
				UserProfile userProfile = userProfileManager.GetUserProfile(user.LoginName);
				UserProfile manager = userProfile.GetManager();
				string input = manager["WorkEmail"].Value as string;
				return SPMailMessageHelper.TryCreateMailAddress(input, out mailAddress);
			}
		}

		private MailMessage CreateMailMessage(MailAddress from, MailAddress to)
		{
			string body = CreateBody();
			MailMessage mailMessage = new MailMessage(from, to);
			mailMessage.Subject = Subject;
			mailMessage.Body = body;
			mailMessage.IsBodyHtml = true;
			MailMessage mailMessage2 = mailMessage;
			if (TryGetManagerMailAddress(To, out var mailAddress))
			{
				mailMessage2.CC.Add(mailAddress);
			}
			if (TryGetManagerMailAddress(From, out mailAddress))
			{
				mailMessage2.CC.Add(mailAddress);
			}
			return mailMessage2;
		}

		internal void SendAsync()
		{
			if (!SPMailMessageHelper.TryCreateMailAddress(From.Email, out var result) || !SPMailMessageHelper.TryCreateMailAddress(To.Email, out var result2))
			{
				ULS.SendTraceTag(8209240u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Monitorable, "Skipping praise e-mail notification because the sender or recipient e-mail address is invalid.");
				return;
			}
			MailMessage mailMessage = CreateMailMessage(result, result2);
			Guid siteId = spContext.Site.ID;
			SPUserToken userToken = From.UserToken;
			SPUserInfo userInfo = new SPUserInfo
			{
				LoginName = From.LoginName,
				Name = From.Name,
				Email = From.Email
			};
			Task.Factory.StartNew(delegate
			{
				Send(mailMessage, siteId, userToken, userInfo, BadgeFileName);
			});
		}
	}

	private const string ListName = "Praise";

	private const string ListDesc = "All praise";

	private const string FromFieldName = "From";

	private const string ToFieldName = "To";

	private const string BadgeIdFieldName = "BadgeId";

	private const string VisibleFieldName = "Visible";

	private const string PostedDateFieldName = "PostedDate";

	private const string MessageFieldName = "Message";

	private const string LikesFieldName = "Likes";

	private SPTenantStore tenantStore;

	private readonly SPContext spContext;

	private SPList list;

	private SPWeb funWeb;

	private readonly Dictionary<string, string> userNameLookup = new Dictionary<string, string>(8);

	private SPList List => list ?? (list = GetList());

	private SPWeb FunWeb => funWeb ?? (funWeb = tenantStore.FundamentalWeb);

	private SPUser CurrentUser => spContext.Web.CurrentUser;

	private static SPField AddListField(SPFieldCollection fields, string name, SPFieldType type, string defaultValue, bool required, bool indexed)
	{
		SPField sPField = fields.CreateNewField(type.ToString(), name);
		if (defaultValue != null)
		{
			sPField.DefaultValue = defaultValue;
		}
		sPField.Required = required;
		sPField.Indexed = indexed;
		return sPField;
	}

	private static void AddListFields(SPList list)
	{
		SPFieldCollection fields = list.Fields;
		fields.Add(AddListField(fields, "From", SPFieldType.User, null, required: true, indexed: true));
		fields.Add(AddListField(fields, "To", SPFieldType.User, null, required: true, indexed: true));
		fields.Add(AddListField(fields, "BadgeId", SPFieldType.Number, null, required: false, indexed: false));
		fields.Add(AddListField(fields, "Visible", SPFieldType.Boolean, "true", required: false, indexed: false));
		fields.Add(AddListField(fields, "PostedDate", SPFieldType.DateTime, "[Today]", required: true, indexed: true));
		SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)AddListField(fields, "Message", SPFieldType.Note, string.Empty, required: true, indexed: false);
		sPFieldMultiLineText.RichText = false;
		fields.Add(sPFieldMultiLineText);
		SPFieldLookup sPFieldLookup = (SPFieldLookup)AddListField(fields, "Likes", SPFieldType.User, null, required: false, indexed: false);
		sPFieldLookup.AllowMultipleValues = true;
		fields.Add(sPFieldLookup);
	}

	private static SPListItemCollection GetPraiseByQuery(SPList list, SPQuery query)
	{
		SPListItemCollection result = null;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, query, delegate(SPListItemCollection items)
		{
			result = items;
		}, delegate(SPListItemCollection items, Exception e)
		{
			ULS.SendExceptionTag(7907268u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, e, "GetPraiseByQuery lookup query failed.");
			return true;
		});
		return result;
	}

	private static void AppendQueryIndex(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, SPUser user, StringBuilder queryBuilder)
	{
		if (direction < (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Given | Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Received))
		{
			queryBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Eq><FieldRef Name='{0}' LookupId='TRUE'/><Value Type='Integer'>{1}</Value></Eq>", new object[2]
			{
				(direction == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection.Received) ? "To" : "From",
				user.ID
			});
			return;
		}
		queryBuilder.Append("<Or>");
		queryBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Eq><FieldRef Name='{0}' LookupId='TRUE'/><Value Type='Integer'>{1}</Value></Eq>", new object[2] { "From", user.ID });
		queryBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Eq><FieldRef Name='{0}' LookupId='TRUE'/><Value Type='Integer'>{1}</Value></Eq>", new object[2] { "To", user.ID });
		queryBuilder.Append("</Or>");
	}

	private static void AppendDateFilter(DateTime date, string op, StringBuilder queryBuilder)
	{
		queryBuilder.Append('<').Append(op).Append('>');
		queryBuilder.Append("<FieldRef Name='PostedDate'/><Value IncludeTimeValue='TRUE' Type='DateTime'>");
		queryBuilder.Append(SPUtility.CreateISO8601DateTimeFromSystemDateTime(date));
		queryBuilder.Append("</Value></").Append(op).Append('>');
	}

	private static void AppendQueryDateRange(DateTime? startDate, DateTime? endDate, StringBuilder queryBuilder)
	{
		bool flag = startDate.HasValue && endDate.HasValue;
		if (flag)
		{
			queryBuilder.Append("<And>");
		}
		if (startDate.HasValue)
		{
			AppendDateFilter(startDate.Value, "Geq", queryBuilder);
		}
		if (endDate.HasValue)
		{
			AppendDateFilter(endDate.Value, "Leq", queryBuilder);
		}
		if (flag)
		{
			queryBuilder.Append("</And>");
		}
	}

	private static SPQuery CreateQuery(SPUser user, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, DateTime? startDate, DateTime? endDate)
	{
		StringBuilder stringBuilder = new StringBuilder("<Where>", 384);
		bool flag = startDate.HasValue || endDate.HasValue;
		if (flag)
		{
			stringBuilder.Append("<And>");
		}
		AppendQueryIndex(direction, user, stringBuilder);
		if (flag)
		{
			AppendQueryDateRange(startDate, endDate, stringBuilder);
			stringBuilder.Append("</And>");
		}
		stringBuilder.Append("</Where>").Append(ContentIterator.ItemEnumerationOrderByNVPField);
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = stringBuilder.ToString();
		return sPQuery;
	}

	private static SPQuery CreateQuery(Guid praiseId)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name='UniqueId'/><Value Type='Lookup'>" + praiseId.ToString("d") + "</Value></Eq></Where>";
		sPQuery.RowLimit = 1u;
		return sPQuery;
	}

	private static string GetUserName(SPUser user)
	{
		return UserProfile.GetUserName(user.LoginName);
	}

	private static bool IsUserOptedOutOfEmail(SPUser user)
	{
		return false;
	}

	public PraiseDataSourceOm(SPContext spContext)
	{
		if (spContext == null)
		{
			throw new ArgumentNullException("spContext");
		}
		if (spContext.Web == null)
		{
			throw new ArgumentException("spContext.Web cannot be null.", "spContext");
		}
		this.spContext = spContext;
		tenantStore = SPTenantStore.LoadFromSiteSubscriptionId(spContext.SiteSubscription.Id.Id);
	}

	private SPList GetList()
	{
		return tenantStore.TryGetList("Praise");
	}

	private SPList TryEnsureList()
	{
		try
		{
			tenantStore.RefreshTenantStore();
			SPList sPList = GetList();
			if (sPList == null)
			{
				sPList = tenantStore.AddGenericList("Praise", "All praise");
				AddListFields(sPList);
				sPList.Update();
			}
			return sPList;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7907269u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ex, "Failed to find and create the Praise list.");
		}
		return null;
	}

	private SPList EnsureListWithRetries()
	{
		SPList sPList = null;
		for (int i = 0; i < 3; i++)
		{
			sPList = TryEnsureList();
			if (sPList != null)
			{
				return sPList;
			}
			int num = 200 * (i + 1);
			ULS.SendTraceTag(7907270u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "Failed to get Praise list on retry: {0}. Retrying in {1} ms...", i, num);
			Thread.Sleep(num);
		}
		return sPList;
	}

	private SPList EnsureList()
	{
		SPList sPList = GetList() ?? EnsureListWithRetries();
		if (sPList != null)
		{
			return sPList;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.PraiseFailed, "Unable to retrieve Praise data.");
	}

	private string GetLoginName(string userName)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("DelveApi-Request-Praise-GetLoginName", TaggingUtilities.ReserveTag(7907271u), TaggingUtilities.ReserveTag(7907272u), TaggingUtilities.ReserveTag(7907273u));
		SPPrincipalInfo principal = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			principal = SPUtility.ResolvePrincipal(FunWeb, userName, SPPrincipalType.User, SPPrincipalSource.MembershipProvider, null, inputIsEmailOnly: false);
		});
		if (principal != null)
		{
			sPReliabilityMonitor.Success();
			return principal.LoginName;
		}
		Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException ex = new Microsoft.Office.Server.Search.DelveApi.MiddleTierInternalServerErrorException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.PraiseFailed, "Failed to resolve principal.");
		sPReliabilityMonitor.DelveApiFailure(ex, TaggingUtilities.ReserveTag(7907274u), TaggingUtilities.ReserveTag(7907275u));
		throw ex;
	}

	private SPUser EnsureUser(string loginName)
	{
		SPUser user = null;
		SPWeb web = FunWeb;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID, web.Site.Zone);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			user = sPWeb.EnsureUser(loginName);
		});
		return user;
	}

	private string ParseUserName(string fieldValue)
	{
		if (!userNameLookup.TryGetValue(fieldValue, out var value))
		{
			value = GetUserName(new SPFieldUserValue(FunWeb, fieldValue).User);
			userNameLookup[fieldValue] = value;
		}
		return value;
	}

	private IList<string> ParseLikes(SPFieldUserValueCollection users)
	{
		if (users == null)
		{
			return new string[0];
		}
		List<string> likes = new List<string>(users.Count);
		users.ForEach(delegate(SPFieldUserValue u)
		{
			likes.Add(GetUserName(u.User));
		});
		return likes;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem ParsePraiseItem(SPListItem item)
	{
		string senderAccountName = ParseUserName(item["From"].ToString());
		string[] recipientsAccountNames = new string[1] { ParseUserName(item["To"].ToString()) };
		int num = Convert.ToInt32(item["BadgeId"]);
		SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)item.Fields.GetField("Message");
		string fieldValueAsText = sPFieldMultiLineText.GetFieldValueAsText(item["Message"]);
		IList<string> likes = ParseLikes(item["Likes"] as SPFieldUserValueCollection);
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem praiseItem = new Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem();
		praiseItem.Id = item.UniqueId;
		praiseItem.SenderAccountName = senderAccountName;
		praiseItem.RecipientsAccountNames = recipientsAccountNames;
		praiseItem.BadgeId = ((num == 0) ? ((int?)null) : new int?(num));
		praiseItem.Visible = (bool)item["Visible"];
		praiseItem.PostDate = (DateTime)item["PostedDate"];
		praiseItem.Message = fieldValueAsText;
		praiseItem.Likes = likes;
		return praiseItem;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[] ParsePraiseItems(SPListItemCollection items)
	{
		int count = items.Count;
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[] array = new Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[count];
		for (int i = 0; i < count; i++)
		{
			array[i] = ParsePraiseItem(items[i]);
		}
		return array;
	}

	private void ProcessEmailNotification(bool? skipEmailNotification, SPUser from, SPUser to, Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem praiseItem)
	{
		if ((skipEmailNotification.HasValue && skipEmailNotification.Value) || IsUserOptedOutOfEmail(to))
		{
			ULS.SendTraceTag(8209241u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "This user has opted out of Praise e-mail notifications, or ?skipEmailNotification=true was specified");
			return;
		}
		PraiseEmailNotification praiseEmailNotification = new PraiseEmailNotification(spContext, from, to, praiseItem);
		praiseEmailNotification.SendAsync();
	}

	private SPListItem AddListItem(SPUser from, SPUser to, int? badgeId, string message, bool visible = true, DateTime? postedDate = null)
	{
		SPList sPList = EnsureList();
		SPListItem sPListItem = sPList.Items.Add();
		sPListItem["From"] = new SPFieldUserValue(FunWeb, from.ID, from.LoginName);
		sPListItem["To"] = new SPFieldUserValue(FunWeb, to.ID, to.LoginName);
		if (badgeId.HasValue)
		{
			sPListItem["BadgeId"] = badgeId.Value;
		}
		sPListItem["Message"] = message;
		sPListItem["Visible"] = visible;
		sPListItem["PostedDate"] = (postedDate.HasValue ? postedDate.Value : DateTime.UtcNow);
		sPListItem.Update();
		return sPListItem;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem ProcessPostPraise(string userName, int? badgeId, string message, bool? skipEmailNotification)
	{
		SPUser from = EnsureUser(CurrentUser.LoginName);
		SPUser to = EnsureUser(GetLoginName(userName));
		if (from.LoginName.Equals(to.LoginName, StringComparison.Ordinal))
		{
			throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.ParameterValueNotValid, "A user cannot praise themself.");
		}
		SPListItem item = null;
		SecurityUtilities.RunWithAllowUnsafeUpdates(FunWeb, delegate
		{
			item = AddListItem(from, to, badgeId, message);
		});
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem praiseItem = ParsePraiseItem(item);
		ProcessEmailNotification(skipEmailNotification, from, to, praiseItem);
		return praiseItem;
	}

	private Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem ProcessLikeUnlike(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange like, SPListItem item)
	{
		SecurityUtilities.RunWithAllowUnsafeUpdates(FunWeb, delegate
		{
			SPUser currentUser = EnsureUser(CurrentUser.LoginName);
			SPWeb web = FunWeb;
			SPFieldUserValueCollection sPFieldUserValueCollection = item["Likes"] as SPFieldUserValueCollection;
			if (sPFieldUserValueCollection != null)
			{
				sPFieldUserValueCollection.RemoveAll((SPFieldUserValue u) => u.LookupId == currentUser.ID);
			}
			else
			{
				sPFieldUserValueCollection = new SPFieldUserValueCollection();
			}
			if (like == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange.Like)
			{
				SPFieldUserValue item2 = new SPFieldUserValue(web, currentUser.ID, currentUser.LoginName);
				sPFieldUserValueCollection.Add(item2);
			}
			item["Likes"] = sPFieldUserValueCollection;
			item.Update();
		});
		return ParsePraiseItem(item);
	}

	public Task<Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[]> GetPraiseAsync(string userName, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseDirection direction, DateTime? startDate, DateTime? endDate)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[] array = null;
		using (new SPMonitoredScope("Praise:GetPraise", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			SPList sPList = List;
			if (sPList != null)
			{
				SPUser user = EnsureUser(GetLoginName(userName));
				SPQuery query = CreateQuery(user, direction, startDate, endDate);
				SPListItemCollection praiseByQuery = GetPraiseByQuery(sPList, query);
				array = ParsePraiseItems(praiseByQuery);
			}
		}
		return Task.FromResult(array ?? new Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem[0]);
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem PostPraise(string userName, int? badgeId, string message, bool? skipEmailNotification)
	{
		if (string.IsNullOrEmpty(userName))
		{
			throw new ArgumentException("userName");
		}
		if (string.IsNullOrEmpty(message))
		{
			throw new ArgumentException("message");
		}
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem result = null;
		using (new SPMonitoredScope("Praise:PostPraise", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			result = ProcessPostPraise(userName, badgeId, message, skipEmailNotification);
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>(2);
		dictionary.Add("Badge", badgeId);
		dictionary.Add("MessageLength", message.Length);
		Dictionary<string, object> properties = dictionary;
		SPUserEngagement.WriteLog("PostPraise", properties);
		return result;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem SetPraiseLikeUnlike(Guid praiseId, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange like)
	{
		Microsoft.Office.Server.Search.DelveApi.DataModel.Praise.PraiseItem result = null;
		using (new SPMonitoredScope("Praise:LikeUnlike", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			SPList sPList = List;
			if (sPList != null)
			{
				SPQuery query = CreateQuery(praiseId);
				SPListItemCollection praiseByQuery = GetPraiseByQuery(sPList, query);
				if (praiseByQuery.Count == 1)
				{
					SPListItem item = praiseByQuery[0];
					result = ProcessLikeUnlike(like, item);
				}
			}
		}
		SPUserEngagement.WriteLog((like == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.PraiseLikeChange.Like) ? "LikePraise" : "UnlikePraise");
		return result;
	}

	public void Dispose()
	{
		if (funWeb != null)
		{
			funWeb.Dispose();
			funWeb = null;
		}
		if (tenantStore != null)
		{
			tenantStore.Dispose();
			tenantStore = null;
		}
		GC.SuppressFinalize(this);
	}
}
