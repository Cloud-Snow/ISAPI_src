using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Net;
using System.Text;
using System.Web;
using System.Web.Script.Services;
using System.Web.Services;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Internal;

[ScriptService]
[WebService(Namespace = "http://microsoft.com/webservices/SharePointPortalServer/AsynchronousWebPartService")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
public class AsynchronousWebPartService : WebService
{
	public class DocumentInfo
	{
		public string CreatedBy;

		public string AuthorProfileUrl;

		public DateTime CreatedDate;

		public string CreatedDateText;

		public string CreatedTimeText;

		public string Url;

		public string Title;

		public string SiteUrl;

		public string SiteTitle;

		public string AuthorTag;

		public DocumentInfo()
		{
		}
	}

	public class FreeBusyStatus
	{
		public string EmailAddress;

		public string CurrentEventType;

		public string NextEventType;

		public string NextEventTime;

		public string ImageUrl;

		public FreeBusyStatus()
		{
		}
	}

	[WebMethod]
	public FreeBusyStatus GetFreeBusyStatusForOneUser(string emailAddress)
	{
		if (string.IsNullOrEmpty(emailAddress))
		{
			return null;
		}
		FreeBusyStatus freeBusyStatus = new FreeBusyStatus();
		freeBusyStatus.EmailAddress = emailAddress;
		checked
		{
			try
			{
				DateTime currentTimeForFreeBusy = GetCurrentTimeForFreeBusy(15);
				SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
				SPTimeZoneInformation information = contextWeb.RegionalSettings.TimeZone.Information;
				GetUserAvailabilityResponseType getUserAvailabilityResponseType = IssueWebServiceRequest(emailAddress, information, null, currentTimeForFreeBusy, 15, 8);
				if (getUserAvailabilityResponseType.FreeBusyResponseArray == null || getUserAvailabilityResponseType.FreeBusyResponseArray.Length == 0)
				{
					return null;
				}
				string mergedFreeBusy = getUserAvailabilityResponseType.FreeBusyResponseArray[0].FreeBusyView.MergedFreeBusy;
				char c = mergedFreeBusy[0];
				char type = c;
				int num = 0;
				string text = mergedFreeBusy;
				foreach (char c2 in text)
				{
					if (c2 != c)
					{
						type = c2;
						break;
					}
					num++;
				}
				freeBusyStatus.CurrentEventType = GetFreeBusyEventTypeString(c);
				freeBusyStatus.NextEventType = GetFreeBusyEventTypeString(type);
				freeBusyStatus.NextEventTime = currentTimeForFreeBusy.AddMinutes(15 * num).ToShortTimeString();
				freeBusyStatus.ImageUrl = GetFreeBusyImageUrl(c);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(825518186u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetFreeBusyStatus(): Exception thrown: {0}.", ex);
			}
			return freeBusyStatus;
		}
	}

	[WebMethod]
	public string[] GetOofStatusForMultipleUsers(string[] emailAddresses)
	{
		List<string> list = new List<string>();
		if (emailAddresses == null || emailAddresses.Length == 0)
		{
			return null;
		}
		string text = null;
		List<List<MailboxData>> list2 = new List<List<MailboxData>>();
		List<MailboxData> list3 = null;
		for (int i = 0; i < emailAddresses.Length; i = checked(i + 1))
		{
			if (i % 25 == 0)
			{
				if (list3 != null)
				{
					list2.Add(list3);
				}
				list3 = new List<MailboxData>();
			}
			MailboxData mailboxData = new MailboxData();
			mailboxData.Email = new EmailAddress();
			mailboxData.Email.Address = emailAddresses[i];
			list3.Add(mailboxData);
			if (string.IsNullOrEmpty(text))
			{
				text = mailboxData.Email.Address;
			}
		}
		if (list3 != null && list3.Count > 0)
		{
			list2.Add(list3);
		}
		try
		{
			foreach (List<MailboxData> item in list2)
			{
				DateTime currentTimeForFreeBusy = GetCurrentTimeForFreeBusy(60);
				SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
				SPTimeZoneInformation information = contextWeb.RegionalSettings.TimeZone.Information;
				GetUserAvailabilityResponseType getUserAvailabilityResponseType = IssueWebServiceRequest(text, information, item, currentTimeForFreeBusy, 60, 1);
				for (int j = 0; j < getUserAvailabilityResponseType.FreeBusyResponseArray.Length; j = checked(j + 1))
				{
					bool flag = true;
					FreeBusyResponseType freeBusyResponseType = getUserAvailabilityResponseType.FreeBusyResponseArray[j];
					string mergedFreeBusy = freeBusyResponseType.FreeBusyView.MergedFreeBusy;
					if (string.IsNullOrEmpty(mergedFreeBusy))
					{
						continue;
					}
					string text2 = mergedFreeBusy;
					foreach (char c in text2)
					{
						if (c != '3')
						{
							flag = false;
							break;
						}
					}
					if (flag)
					{
						list.Add(item[j].Email.Address);
					}
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(825518187u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetOofStatusForMultipleUsers(): Exception loading OOF free busy status for colleagues: {0}.", ex);
		}
		return list.ToArray();
	}

	[WebMethod]
	public string GetRssFeed(string rssUrl)
	{
		return "Hello World";
	}

	internal void GetNewDocuments(string sbQuery, ref List<DocumentInfo> newDocuments)
	{
		SearchServiceApplicationProxy searchServiceApplicationProxy = null;
		try
		{
			searchServiceApplicationProxy = (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);
		}
		catch (SearchServiceNotFoundException ex)
		{
			ULS.SendTraceTag(1667904633u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetNewDocuments(): SearchService not found: {0}.", ex);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1667904634u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetNewDocuments(): Exception to fetch SearchProxy: {0}.", ex2);
			throw;
		}
		if (searchServiceApplicationProxy == null)
		{
			return;
		}
		ResultTableCollection resultTableCollection;
		using (FullTextSqlQuery fullTextSqlQuery = new FullTextSqlQuery(searchServiceApplicationProxy))
		{
			fullTextSqlQuery.QueryText = sbQuery.ToString();
			fullTextSqlQuery.TrimDuplicates = true;
			fullTextSqlQuery.ResultTypes = ResultType.RelevantResults;
			fullTextSqlQuery.RowLimit = 100;
			fullTextSqlQuery.StartRow = 0;
			fullTextSqlQuery.Hint = QueryHint.OptimizeWithFullTextIndex;
			resultTableCollection = fullTextSqlQuery.Execute();
		}
		IDataReader dataReader = resultTableCollection[ResultType.RelevantResults];
		while (dataReader.Read())
		{
			if (UserProfileGlobal.GetSafeBool(dataReader["isDocument"]))
			{
				string safeString = UserProfileGlobal.GetSafeString(dataReader["path"]);
				string safeString2 = UserProfileGlobal.GetSafeString(dataReader["doctitle"]);
				string safeString3 = UserProfileGlobal.GetSafeString(dataReader["docauthor"]);
				string safeString4 = UserProfileGlobal.GetSafeString(dataReader["sitename"]);
				string safeString5 = UserProfileGlobal.GetSafeString(dataReader["sitetitle"]);
				DateTime date = (DateTime)dataReader["write"];
				SPWeb web = SPContext.Current.Web;
				DateTime date2 = web.RegionalSettings.TimeZone.LocalTimeToUTC(date);
				date = web.RegionalSettings.TimeZone.UTCToLocalTime(date2);
				DocumentInfo documentInfo = new DocumentInfo();
				documentInfo.CreatedBy = safeString3;
				documentInfo.AuthorProfileUrl = UserProfileGlobal.GetUserProfileURL("?preferredname=", documentInfo.CreatedBy);
				documentInfo.CreatedDate = date;
				documentInfo.CreatedDateText = date.ToLongDateString();
				documentInfo.CreatedTimeText = date.ToShortTimeString();
				documentInfo.Url = SPHttpUtility.UrlPathEncode(safeString, allowHashParameter: false);
				documentInfo.Title = safeString2;
				documentInfo.SiteUrl = SPHttpUtility.UrlPathEncode(safeString4, allowHashParameter: false);
				documentInfo.SiteTitle = safeString5;
				newDocuments.Add(documentInfo);
			}
		}
	}

	[WebMethod]
	public DocumentInfo[] GetNewDocumentsByColleagues(string[] strColleagePrefName, int maxNumToDisplay)
	{
		List<DocumentInfo> newDocuments = new List<DocumentInfo>();
		try
		{
			string value = "select top " + maxNumToDisplay + " write, path, sitename, sitetitle, doctitle, docauthor, isdocument from scope() where ";
			StringBuilder stringBuilder = new StringBuilder(8192);
			int num = 7600;
			new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
			int i = 0;
			while (i < strColleagePrefName.Length)
			{
				stringBuilder.Length = 0;
				stringBuilder.Append(value);
				stringBuilder.Append(" (");
				bool flag = true;
				for (; i < strColleagePrefName.Length; i = checked(i + 1))
				{
					if (stringBuilder.Length >= num)
					{
						break;
					}
					if (!flag)
					{
						stringBuilder.Append(" OR ");
					}
					flag = false;
					string text = strColleagePrefName[i];
					stringBuilder.Append("(docauthor = '");
					stringBuilder.Append(text.Replace("'", "''").Replace("(", "\\(").Replace(")", "\\)"));
					stringBuilder.Append("')");
				}
				stringBuilder.Append(") order by write desc");
				GetNewDocuments(stringBuilder.ToString(), ref newDocuments);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(897087540u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetNewDocumentsByColleagues(): Exception thrown: {0}.", ex);
		}
		return newDocuments.ToArray();
	}

	[WebMethod]
	public DocumentInfo[] GetNewDocumentsByUser(string preferredName, int maxNumToDisplay)
	{
		List<DocumentInfo> newDocuments = new List<DocumentInfo>();
		try
		{
			string value = "select top " + maxNumToDisplay + " write, path, sitename, sitetitle, doctitle, docauthor, isdocument from scope() where ";
			StringBuilder stringBuilder = new StringBuilder(8192);
			stringBuilder.Append(value);
			stringBuilder.Append("(docauthor = '");
			stringBuilder.Append(preferredName.Replace("'", "''").Replace("(", "\\(").Replace(")", "\\)"));
			stringBuilder.Append("') order by write desc");
			GetNewDocuments(stringBuilder.ToString(), ref newDocuments);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(897087541u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService.GetNewDocumentsByUser(): Exception thrown: {0}.", ex);
		}
		return newDocuments.ToArray();
	}

	private static string GetFreeBusyEventTypeString(char type)
	{
		return type switch
		{
			'0' => StringResourceManager.GetString(LocStringId.FreeBusyStatus_Free), 
			'1' => StringResourceManager.GetString(LocStringId.FreeBusyStatus_Tenative), 
			'2' => StringResourceManager.GetString(LocStringId.FreeBusyStatus_Busy), 
			'3' => StringResourceManager.GetString(LocStringId.FreeBusyStatus_OutOfOffice), 
			'9' => string.Empty, 
			_ => string.Empty, 
		};
	}

	private static string GetFreeBusyImageUrl(char type)
	{
		switch (type)
		{
		case '0':
		case '1':
		case '2':
			return "/_layouts/images/calendar.gif";
		case '3':
			return "/_layouts/images/coll_oof.gif";
		case '9':
			return string.Empty;
		default:
			return string.Empty;
		}
	}

	internal static DateTime GetCurrentTimeForFreeBusy(int accuracyIntervalInMinutes)
	{
		DateTime now = DateTime.Now;
		checked
		{
			now = now.AddMinutes(unchecked(now.Minute % accuracyIntervalInMinutes) * -1);
			return new DateTime(now.Year, now.Month, now.Day, now.Hour, now.Minute, 0);
		}
	}

	internal static GetUserAvailabilityResponseType IssueWebServiceRequest(string emailAddress, SPTimeZoneInformation timeZoneInfo, List<MailboxData> mailboxes, DateTime currentTime, int accuracyIntervalInMinutes, int durationInHours)
	{
		GetUserAvailabilityResponseType response = null;
		SPSecurity.RunWithElevatedPrivileges(checked(delegate
		{
			ExchangeAutodiscover exchangeAutodiscover = new ExchangeAutodiscover(emailAddress);
			string availabilityUrl = exchangeAutodiscover.GetAvailabilityUrl(CredentialCache.DefaultNetworkCredentials);
			if (!string.IsNullOrEmpty(availabilityUrl))
			{
				ExchangeServiceBinding exchangeServiceBinding = new ExchangeServiceBinding(availabilityUrl)
				{
					Credentials = CredentialCache.DefaultNetworkCredentials
				};
				Duration timeWindow = new Duration
				{
					StartTime = currentTime,
					EndTime = currentTime.AddHours(durationInHours)
				};
				FreeBusyViewOptionsType freeBusyViewOptions = new FreeBusyViewOptionsType
				{
					TimeWindow = timeWindow,
					RequestedViewSpecified = true,
					MergedFreeBusyIntervalInMinutes = accuracyIntervalInMinutes,
					RequestedView = FreeBusyViewType.MergedOnly,
					MergedFreeBusyIntervalInMinutesSpecified = true
				};
				if (mailboxes == null)
				{
					mailboxes = new List<MailboxData>();
					MailboxData mailboxData = new MailboxData();
					mailboxData.Email = new EmailAddress();
					mailboxData.Email.Address = emailAddress;
					mailboxes.Add(mailboxData);
				}
				GetUserAvailabilityRequestType getUserAvailabilityRequestType = new GetUserAvailabilityRequestType();
				getUserAvailabilityRequestType.TimeZone = new SerializableTimeZone();
				getUserAvailabilityRequestType.TimeZone.Bias = timeZoneInfo.Bias;
				getUserAvailabilityRequestType.TimeZone.StandardTime = new SerializableTimeZoneTime();
				getUserAvailabilityRequestType.TimeZone.StandardTime.Bias = timeZoneInfo.StandardBias;
				getUserAvailabilityRequestType.TimeZone.StandardTime.DayOfWeek = ConvertDayOfWeekToString(timeZoneInfo.StandardDate.DayOfWeek);
				getUserAvailabilityRequestType.TimeZone.StandardTime.DayOrder = (short)timeZoneInfo.StandardDate.Day;
				getUserAvailabilityRequestType.TimeZone.StandardTime.Month = (short)timeZoneInfo.StandardDate.Month;
				getUserAvailabilityRequestType.TimeZone.StandardTime.Time = GetTimeComponentAsString(timeZoneInfo.StandardDate);
				getUserAvailabilityRequestType.TimeZone.DaylightTime = new SerializableTimeZoneTime();
				getUserAvailabilityRequestType.TimeZone.DaylightTime.Bias = timeZoneInfo.DaylightBias;
				getUserAvailabilityRequestType.TimeZone.DaylightTime.DayOfWeek = ConvertDayOfWeekToString(timeZoneInfo.DaylightDate.DayOfWeek);
				getUserAvailabilityRequestType.TimeZone.DaylightTime.DayOrder = (short)timeZoneInfo.DaylightDate.Day;
				getUserAvailabilityRequestType.TimeZone.DaylightTime.Month = (short)timeZoneInfo.DaylightDate.Month;
				getUserAvailabilityRequestType.TimeZone.DaylightTime.Time = GetTimeComponentAsString(timeZoneInfo.DaylightDate);
				getUserAvailabilityRequestType.MailboxDataArray = mailboxes.ToArray();
				getUserAvailabilityRequestType.FreeBusyViewOptions = freeBusyViewOptions;
				try
				{
					response = exchangeServiceBinding.GetUserAvailability(getUserAvailabilityRequestType);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1668101495u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "AsynchronousWebPartService: GetUserAvailability(): Exception thrown: {0}.", ex.ToString());
				}
			}
		}));
		return response;
	}

	private static string ConvertDayOfWeekToString(uint dayOfWeek)
	{
		return dayOfWeek switch
		{
			0u => "Sunday", 
			1u => "Monday", 
			2u => "Tuesday", 
			3u => "Wednesday", 
			4u => "Thursday", 
			5u => "Friday", 
			6u => "Saturday", 
			_ => string.Empty, 
		};
	}

	private static string GetTimeComponentAsString(SPSystemTime datetime)
	{
		return datetime.Hour.ToString("00", CultureInfo.InvariantCulture) + ":" + datetime.Minute.ToString("00", CultureInfo.InvariantCulture) + ":" + datetime.Second.ToString("00", CultureInfo.InvariantCulture);
	}

	public AsynchronousWebPartService()
	{
	}
}
