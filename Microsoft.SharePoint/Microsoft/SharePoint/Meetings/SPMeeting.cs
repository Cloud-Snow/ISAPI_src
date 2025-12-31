using System;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Meetings;

/// <summary>Provides methods and properties for working with Meeting Workspace sites.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMeeting
{
	/// <summary>Lists the special values for the meeting instance ID that corresponds to a special meeting instance or to multiple meeting instances. These values can be used for the MeetingInstanceId property of the <see cref="T:Microsoft.SharePoint.SPQuery" /> class.</summary>
	public enum SpecialInstance
	{
		/// <summary>Indicates the meeting instance is unspecified. The first upcoming meeting occurrence is used in this case.</summary>
		UnSpecified = -3,
		/// <summary>Indicates all meeting occurrences that have been activated in the workspace, including the meeting entry representing the meeting series, provided a series is linked to the workspace.</summary>
		AllWithSeries,
		/// <summary>Indicates all meeting occurrences that have been activated in the workspace, excluding the meeting entry representing the meeting series.</summary>
		AllButSeries,
		/// <summary>Indicates the meeting entry corresponding to the meeting series, provided a series is linked to the workspace.</summary>
		Series
	}

	internal enum MeetingCountFilter
	{
		None = -1,
		ToLinkSingleMeeting,
		ToLinkRecurringMeeting
	}

	public const short MeetingCountRecurring = -1;

	internal const short MeetingCountInvalid = -2;

	private const string m_strItemQuery = "<View ModerationType=\"Moderator\"><Query><Where><Eq><FieldRef Name=\"ID\"></FieldRef><Value Type=\"Integer\"> |0</Value></Eq></Where></Query><ViewFields><FieldRef Name=\"ID\" /><FieldRef Name=\"GUID\" /><FieldRef Name=\"WorkspaceLink\" /><FieldRef Name=\"Workspace\" /></ViewFields></View>";

	private SPWeb m_Web;

	private bool m_fInitInstanceInfo;

	private int m_nMtgInstanceID = -3;

	private object[,] m_arrMultipleMeetingDoclibRootFolders;

	private string m_strPageOwningListId;

	/// <summary>Gets the meetings count for the Web site associated with the <see cref="T:Microsoft.SharePoint.Meetings.SPMeeting" /> object. A value of -1 indicates that the workspace contains a recurring meeting; a value of 0 (zero) indicates no meeting; and a value greater than 1 indicates one or more single-instance meetings.</summary>
	/// <returns>A 16-bit integer that specifies the meetings count for the Web site associated with the SPMeeting object. </returns>
	public short MeetingCount => m_Web.MeetingCount;

	/// <summary>Gets or sets the instance ID of a meeting.</summary>
	/// <returns>A 32-bit integer that specifies the instance ID of the meeting. </returns>
	public int InstanceId
	{
		get
		{
			if (!IsMeetingWorkspaceWeb(m_Web))
			{
				return -3;
			}
			if (m_nMtgInstanceID == -3)
			{
				InitInstanceInfo();
				m_Web.Request.GetMtgInstanceID(m_Web.Url, out m_nMtgInstanceID);
			}
			return m_nMtgInstanceID;
		}
		set
		{
			m_Web.Request.SetMtgInstanceID(m_Web.Url, value);
			m_nMtgInstanceID = -3;
		}
	}

	private SPMeeting()
	{
	}

	internal SPMeeting(SPWeb web)
	{
		m_Web = web;
	}

	/// <summary>Returns an initialized <see cref="T:Microsoft.SharePoint.Meetings.SPMeeting" /> object for the specified Web site. This is the correct way to obtain an SPMeeting object, because it ensures that the associated Web site has been initialized.</summary>
	/// <returns>An <see cref="Microsoft.SharePoint.Meetings.SPMeeting" /> object for the specified Web site. </returns>
	/// <param name="web">The Web site for which you want to retrieve the meeting information.</param>
	public static SPMeeting GetMeetingInformation(SPWeb web)
	{
		return web.MeetingInformation;
	}

	/// <summary>Determines whether the specified Web site was created by using a Meeting Workspace template.</summary>
	/// <returns>A Boolean value that indicates whether the specified Web site was created by using a Meeting Workspace template. </returns>
	/// <param name="web">The Web site for which you want to determine whether a Meeting Workspace template was used as a basis.</param>
	public static bool IsMeetingWorkspaceWeb(SPWeb web)
	{
		if (web != null)
		{
			return web.WebTemplateId == 2;
		}
		return false;
	}

	public static string GetItemMeetingInstanceId(SPListItem item)
	{
		string text = null;
		if (IsMeetingWorkspaceWeb(item.Web))
		{
			try
			{
				SPList parentList = item.ParentList;
				if (parentList.BaseType != SPBaseType.DocumentLibrary)
				{
					text = item[SPBuiltInFieldId.InstanceID].ToString();
				}
				else
				{
					string text2 = (string)item[SPBuiltInFieldId.FileRef];
					text2 = text2.Remove(0, parentList.RootFolderUrl.Length);
					Utility.SplitUrl(text2, out var dirName, out var _);
					if (dirName != null)
					{
						int num = dirName.IndexOf('/');
						if (num == -1 && dirName.Length == 8)
						{
							text = dirName;
						}
						else if (num == 8)
						{
							text = dirName.Substring(0, 8);
						}
					}
				}
			}
			catch (InvalidCastException)
			{
				text = null;
			}
			catch (ArgumentException)
			{
				text = null;
			}
			if (text == null)
			{
				text = string.Empty;
			}
		}
		return text;
	}

	internal void InitInstanceInfo()
	{
		if (m_fInitInstanceInfo || !IsMeetingWorkspaceWeb(m_Web))
		{
			return;
		}
		HttpContext current = HttpContext.Current;
		if (current == null)
		{
			return;
		}
		int num = -3;
		NameValueCollection queryString = current.Request.QueryString;
		if (queryString != null)
		{
			string[] values = queryString.GetValues("InstanceID");
			if (values != null)
			{
				if (values.Length == 1 && values[0] != string.Empty && !SPUtility.StsCompareStrings(values[0], "ALL"))
				{
					num = int.Parse(values[0]);
				}
				else if (values.Length > 1)
				{
					num = ((m_Web.MeetingCount != -1) ? int.Parse(values[0]) : int.Parse(values[1]));
				}
			}
		}
		string text = null;
		HttpCookieCollection cookies = current.Request.Cookies;
		if (cookies != null)
		{
			HttpCookie httpCookie = cookies["MtgInstance"];
			if (httpCookie != null)
			{
				text = HttpUtility.UrlDecode(httpCookie.Value);
				if (text != null)
				{
					m_Web.Request.SetVar(m_Web.Url, "MtgInstance", text);
				}
			}
		}
		if (num != -3 || text != null)
		{
			m_Web.Request.SetMtgInstanceID(m_Web.Url, num);
		}
		m_fInitInstanceInfo = true;
	}

	internal string MakeInstanceFolder(string strFolder)
	{
		if (strFolder == null)
		{
			return null;
		}
		if (InstanceId != -3)
		{
			return strFolder + "/" + InstanceId;
		}
		return strFolder;
	}

	internal void SetMultipleMeetingDoclibRootFolders(object[,] arrMultipleMeetingDoclibRootFolders, string strPageOwningListId)
	{
		if (arrMultipleMeetingDoclibRootFolders != null && arrMultipleMeetingDoclibRootFolders.Length != 0)
		{
			m_arrMultipleMeetingDoclibRootFolders = arrMultipleMeetingDoclibRootFolders;
			m_strPageOwningListId = strPageOwningListId;
		}
	}

	internal string GetListViewRootFolder(string strListId, string strRootFolderParameter, string strViewInstanceID)
	{
		if (strRootFolderParameter != null && strRootFolderParameter != string.Empty)
		{
			return strRootFolderParameter;
		}
		if (SPUtility.StsCompareStrings(strViewInstanceID, "ALL"))
		{
			return null;
		}
		if (m_arrMultipleMeetingDoclibRootFolders == null)
		{
			return null;
		}
		if (strListId == null)
		{
			strListId = m_strPageOwningListId;
		}
		if (strListId != null)
		{
			string text = null;
			int length = m_arrMultipleMeetingDoclibRootFolders.GetLength(1);
			for (int i = 0; i < length; i++)
			{
				if (SPUtility.StsCompareStrings((string)m_arrMultipleMeetingDoclibRootFolders[0, i], strListId))
				{
					text = (string)m_arrMultipleMeetingDoclibRootFolders[1, i];
					break;
				}
			}
			if (text != null && text != string.Empty)
			{
				return MakeInstanceFolder(text);
			}
		}
		return null;
	}

	/// <summary>Associates a meeting represented in Internet Calendar (iCal) format with the Meeting Workspace site on the specified Microsoft server.</summary>
	/// <returns>A 32-bit integer that represents the instance ID of the meeting. </returns>
	/// <param name="icalText">The iCal representation of the meeting to associate with the Meeting Workspace site.</param>
	/// <param name="organizer">The e-mail address, specified as email_address@domain.ext, of the meeting organizer.</param>
	/// <param name="nMeetingCount">The output parameter that contains the count of the meetings.</param>
	/// <param name="attendeeUpdateStatus">The output parameter that contains the attendee update status.</param>
	/// <param name="attendeeUpdateMessage">The output parameter that contains the attendee update message.</param>
	/// <param name="AttendeeEmailsUnresolved">The output parameter that contains the unresolved e-mail addresses.</param>
	public int Add(string icalText, string organizer, out short nMeetingCount, out int attendeeUpdateStatus, out string attendeeUpdateMessage, out string[] AttendeeEmailsUnresolved)
	{
		int plInstanceID = -1;
		m_Web.Request.AddMeetingFromICal(m_Web.Url, icalText, organizer, out plInstanceID, out nMeetingCount, out attendeeUpdateStatus, out attendeeUpdateMessage, out var pvarAttendeeEmailsUnresolved);
		AttendeeEmailsUnresolved = (string[])pvarAttendeeEmailsUnresolved;
		return plInstanceID;
	}

	/// <summary>Associates a meeting with the Meeting Workspace site on the specified Microsoft server.</summary>
	/// <returns>A 32-bit integer that represents the instance ID of the meeting. </returns>
	/// <param name="organizer">The e-mail address, specified as email_address@domain.ext, for the meeting organizer.</param>
	/// <param name="uid">A persistent GUID for the calendar component.</param>
	/// <param name="sequence">An integer used to determine the ordering of updates in case they arrive out of sequence. Updates with a lower-than-current sequence are discarded.</param>
	/// <param name="dateStamp">The date and time that the instance of the</param>
	/// <param name="title">The title (subject) of the meeting.</param>
	/// <param name="location">The location of the meeting.</param>
	/// <param name="dateStart">The start date and time for the meeting, expressed in UTC.</param>
	/// <param name="dateEnd">The end date and time for the meeting, expressed in Coordinated Universal Time (UTC).</param>
	/// <param name="nonGregorian">if the calendar is set to a format other than Gregorian; otherwise,</param>
	/// <param name="nMeetingCount">The output parameter that contains the count of the meetings.</param>
	public int Add(string organizer, string uid, uint sequence, string dateStamp, string title, string location, string dateStart, string dateEnd, bool nonGregorian, out short nMeetingCount)
	{
		int plInstanceID = -1;
		m_Web.Request.AddMeeting(m_Web.Url, organizer, uid, sequence, dateStamp, title, location, dateStart, dateEnd, nonGregorian, out plInstanceID, out nMeetingCount);
		return plInstanceID;
	}

	/// <summary>Updates meeting information stored in Internet Calendar (iCal) format.</summary>
	/// <param name="icalText">The iCal representation of the updated meeting.</param>
	/// <param name="ignoreAttendees">true to skip processing of the Internet Calendar (iCal) attendee list; otherwise, false</param>
	/// <param name="attendeeUpdateStatus">A string that contains the error code for attendee list processing issues, such as when all users are not resolved, or when the list exceeds the user quota. Possible values include the following: 0 — NOERROR 0x81020080 — TP_E_MTGATTENDEES_ALLUSERSNOTRESOLVED 0x81020081 — TP_E_MTGATTENDEES_ADDATTENDEESOVERQUOTA</param>
	/// <param name="attendeeUpdateMessage">A string that contains the attendee list processing error message. The value of this parameter corresponds with the value.</param>
	/// <param name="AttendeeEmailsUnresolved">A string array that contains attendee e-mail strings that fail to be resolved as users of Windows SharePoint Services.</param>
	public void Update(string icalText, bool ignoreAttendees, out int attendeeUpdateStatus, out string attendeeUpdateMessage, out string[] AttendeeEmailsUnresolved)
	{
		m_Web.Request.UpdateMeetingFromICal(m_Web.Url, icalText, ignoreAttendees, out attendeeUpdateStatus, out attendeeUpdateMessage, out var pvarAttendeeEmailsUnresolved);
		AttendeeEmailsUnresolved = (string[])pvarAttendeeEmailsUnresolved;
	}

	/// <summary>Updates meeting information.</summary>
	/// <param name="uid">A persistent GUID for the calendar component.</param>
	/// <param name="sequence">An integer used to determine the ordering of updates in case they arrive out of sequence. Updates with a lower-than-current sequence are discarded.</param>
	/// <param name="dateStamp">The date and time that the instance of the iCalendar object was created.</param>
	/// <param name="title">The title (subject) of the meeting.</param>
	/// <param name="location">The location of the meeting.</param>
	/// <param name="dateStart">The start date and time for the meeting, expressed in Coordinated Universal Time (UTC).</param>
	/// <param name="dateEnd">The end date and time for the meeting, expressed in Coordinated Universal Time (UTC).</param>
	/// <param name="nonGregorian">true if the calendar is set to a format other than Gregorian; otherwise, false</param>
	public void Update(string uid, uint sequence, string dateStamp, string title, string location, string dateStart, string dateEnd, bool nonGregorian)
	{
		m_Web.Request.UpdateMeeting(m_Web.Url, uid, sequence, dateStamp, title, location, dateStart, dateEnd, nonGregorian);
	}

	/// <summary>Removes the association between a meeting and a Meeting Workspace site.</summary>
	/// <param name="uid">A persistent GUID for the calendar component.</param>
	/// <param name="recurrenceID">The recurrence ID for the meeting that needs its association removed.</param>
	/// <param name="sequence">An integer used to determine the ordering of updates in case they arrive out of sequence. Updates with a lower-than-current sequence are discarded.</param>
	/// <param name="dateStamp">The date and time that the instance of the iCalendar object was created expressed in Coordinated Universal Time (UTC).</param>
	/// <param name="cancelMeeting">true if you want to delete a meeting.</param>
	public void Cancel(string uid, uint recurrenceID, uint sequence, string dateStamp, bool cancelMeeting)
	{
		m_Web.Request.CancelMeeting(m_Web.Url, uid, (int)recurrenceID, sequence, dateStamp, cancelMeeting);
	}

	/// <param name="uid"></param>
	public void Restore(string uid)
	{
		m_Web.Request.RelinkMeeting(m_Web.Url, uid);
	}

	/// <summary>Sets the attendee response for a meeting.</summary>
	/// <param name="attendeeId">The e-mail address, specified as, for the responding user.</param>
	/// <param name="uid">A persistent GUID for the calendar component.</param>
	/// <param name="recurrenceId">The recurrence ID for the meeting.</param>
	/// <param name="sequence">An integer that is used to determine the ordering of updates in case they arrive out of sequence. Updates with a lower-than-current sequence are discarded.</param>
	/// <param name="dateStamp">The date and time that the instance of the</param>
	/// <param name="response">The response from the responding user (Accepted, Tentative, or Declined).</param>
	public void SetAttendeeResponse(string attendeeId, string uid, uint recurrenceId, uint sequence, string dateStamp, uint response)
	{
		m_Web.Request.SetAttendeeResponse(m_Web.Url, attendeeId, uid, (int)recurrenceId, sequence, dateStamp, response);
	}

	/// <summary>Lists the Meeting Workspace sites located in the root directory of the specified Microsoft server at the specified site location.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWebCollection" /> object that contains the collection of Meeting Workspace sites. </returns>
	/// <param name="bToLinkRecurringMeeting">true if the meeting is recurring; otherwise, false.</param>
	public SPWebCollection GetWorkspacesToLinkTo(bool bToLinkRecurringMeeting)
	{
		return m_Web.GetSubwebsFiltered(SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.AddAndCustomizePages | SPBasePermissions.ManageSubwebs | SPBasePermissions.ManagePermissions | SPBasePermissions.BrowseDirectories | SPBasePermissions.ManageWeb, SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.DeleteListItems | SPBasePermissions.ManageSubwebs, 2, -1, bToLinkRecurringMeeting ? MeetingCountFilter.ToLinkRecurringMeeting : MeetingCountFilter.ToLinkSingleMeeting);
	}

	/// <param name="eventWeb">The Web site that has the event to be linked. </param>
	/// <param name="strEventListId">The identifier of the list on the web that has the event to be linked.</param>
	/// <param name="eventItemId">The item identifier of the event that has to be linked.</param>
	/// <param name="strEventWorkspaceLinkField">The field on the Meeting Workspace site with which the event has to be linked.</param>
	/// <param name="strEventWorkspaceLinkURLField">The URL of the field on the Meeting Workspace site with which the event has to be linked.</param>
	public string LinkWithEvent(SPWeb eventWeb, string strEventListId, int eventItemId, string strEventWorkspaceLinkField, string strEventWorkspaceLinkURLField)
	{
		string text = m_Web.Url;
		if (strEventListId != null)
		{
			int num = GetMeetingInformation(eventWeb).AddFromEvent(text, strEventListId, eventItemId);
			if (num > 0)
			{
				text = text + "?InstanceID=" + num;
			}
			if (strEventWorkspaceLinkField != null && strEventWorkspaceLinkURLField != null)
			{
				string title = m_Web.Title;
				UpdateEventCPL(eventWeb, text, title, strEventListId, eventItemId, strEventWorkspaceLinkField, strEventWorkspaceLinkURLField);
			}
		}
		return text;
	}

	private int AddFromEvent(string mwsUrl, string listId, int itemId)
	{
		int num = -1;
		return m_Web.Request.AddMeetingFromEvent(m_Web.Url, mwsUrl, listId, itemId);
	}

	private void UpdateEventCPL(SPWeb web, string mwsUrl, string urlDescription, string listId, int itemId, string fieldSource, string cpLinkSource)
	{
		Guid uniqueID = new Guid(listId);
		SPList sPList = web.Lists[uniqueID];
		SPQuery sPQuery = new SPQuery();
		sPQuery.IncludeMandatoryColumns = true;
		sPQuery.ViewXml = "<View ModerationType=\"Moderator\"><Query><Where><Eq><FieldRef Name=\"ID\"></FieldRef><Value Type=\"Integer\"> |0</Value></Eq></Where></Query><ViewFields><FieldRef Name=\"ID\" /><FieldRef Name=\"GUID\" /><FieldRef Name=\"WorkspaceLink\" /><FieldRef Name=\"Workspace\" /></ViewFields></View>".Replace("|0", itemId.ToString());
		SPListItemCollection items = sPList.GetItems(sPQuery);
		SPListItem sPListItem = items[0];
		string value = mwsUrl.Replace(",", ",,") + ", " + urlDescription;
		sPListItem.SetValue(fieldSource, true, protectFields: false);
		sPListItem.SetValue(cpLinkSource, value, protectFields: false);
		sPListItem.Update();
	}

	/// <summary>Adds a page with the specified title and instanceID to the Meeting Workspace site.</summary>
	/// <param name="title">The title for the new page.</param>
	/// <param name="instanceId">The instanceID for the new page.</param>
	/// <param name="newPageUrl">The URL to the new page on the Meeting Workspace site.</param>
	public void AddPage(string title, int instanceId, out string newPageUrl)
	{
		SPDocumentLibrary homepageLib = MtgUtility.GetHomepageLib(m_Web);
		string text = homepageLib.RootFolder.Url;
		if (instanceId > 0)
		{
			InstanceId = instanceId;
			text = MakeInstanceFolder(text);
		}
		m_Web.Request.AddWebPartPageToLibrary(m_Web.Url, title, homepageLib.ID.ToString("B"), instanceId <= 0);
		string text2 = title + ".aspx";
		newPageUrl = MtgUtility.GetServerRelativeUrl(m_Web) + text + "/" + text2;
		try
		{
			SPListCollection lists = m_Web.Lists;
			foreach (SPList item in lists)
			{
				if (item.BaseTemplate == SPListTemplateType.Meetings)
				{
					Uri fullUrlFromUrl = m_Web.GetFullUrlFromUrl(text + "/" + text2);
					using SPLimitedWebPartManager sPLimitedWebPartManager = m_Web.GetLimitedWebPartManagerInternal(fullUrlFromUrl, PageView.Shared, forRender: false, includeHidden: true);
					SPWebPartManager webPartManager = sPLimitedWebPartManager.WebPartManager;
					ListViewWebPart listViewWebPart = new ListViewWebPart();
					listViewWebPart.ChromeType = PartChromeType.None;
					listViewWebPart.ListName = item.InternalName;
					listViewWebPart.Title = item.Title;
					SPSupersetWebPart superset = new SPSupersetWebPart(listViewWebPart, "MeetingSummary", 0);
					webPartManager.AddWebPartInternal(superset, 0, null, throwIfLocked: false);
					ListViewWebPart listViewWebPart2 = new ListViewWebPart();
					listViewWebPart2.ChromeType = PartChromeType.None;
					listViewWebPart2.ListName = item.InternalName;
					listViewWebPart2.Title = item.Title;
					superset = new SPSupersetWebPart(listViewWebPart2, "MeetingNavigator", 0);
					webPartManager.AddWebPartInternal(superset, 2, null, throwIfLocked: false);
					break;
				}
			}
		}
		catch
		{
			SPFolder folder = m_Web.GetFolder(text);
			folder.Files.Delete(text2);
			newPageUrl = null;
			throw;
		}
	}
}
