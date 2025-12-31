using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Text;
using Microsoft.Exchange.Data.ContentTypes.iCalendar;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

internal class SPCalendarEmailHandler : SPEmailHandler
{
	private class FieldValues : Dictionary<object, object>
	{
	}

	private struct VEventData
	{
		public FieldValues fields;

		public StringCollection fieldsToAdjustUtc;

		public bool isRecurring;

		public bool isException;

		public bool isAllDayEvent;

		public int sequence;

		public DateTime datestamp;
	}

	private static readonly Guid[] EmailCalendarFields = new Guid[3]
	{
		SPBuiltInFieldId.EmailCalendarUid,
		SPBuiltInFieldId.EmailCalendarSequence,
		SPBuiltInFieldId.EmailCalendarDateStamp
	};

	private SPList m_List;

	public SPCalendarEmailHandler(SPList list)
	{
		m_List = list;
	}

	private void ParseVCalendarProperties(CalendarPropertyReader pr, out bool isCancellation)
	{
		isCancellation = false;
		while (pr.ReadNextProperty())
		{
			PropertyId propertyId = pr.PropertyId;
			if (propertyId == PropertyId.Method)
			{
				isCancellation = pr.ReadValueAsString().Equals("CANCEL", StringComparison.OrdinalIgnoreCase);
			}
		}
	}

	private void ParseVTimeZoneProperties(CalendarReader cr, out ushort sptzid)
	{
		SPSystemTime beginDate = new SPSystemTime(0, 0, 0, 0, 0, 0, 0, 0);
		SPSystemTime beginDate2 = new SPSystemTime(0, 0, 0, 0, 0, 0, 0, 0);
		int bias = 0;
		int bias2 = 0;
		cr.ReadFirstChildComponent();
		do
		{
			switch (cr.ComponentId)
			{
			case ComponentId.Standard:
				ParseTimeZoneComponent(cr.PropertyReader, out beginDate2, out bias);
				break;
			case ComponentId.Daylight:
				ParseTimeZoneComponent(cr.PropertyReader, out beginDate, out bias2);
				break;
			}
		}
		while (cr.ReadNextSiblingComponent());
		sptzid = m_List.ParentWeb.RegionalSettings.GetTimeZoneID(new SPTimeZoneInformation(bias, beginDate2, 0, beginDate, bias2 - bias));
	}

	private void ParseTimeZoneComponent(CalendarPropertyReader pr, out SPSystemTime beginDate, out int bias)
	{
		bias = 0;
		ushort iMonth = 0;
		ushort iDayOfWeek = 0;
		ushort iDay = 0;
		ushort iHour = 0;
		ushort iMinute = 0;
		ushort iSecond = 0;
		while (pr.ReadNextProperty())
		{
			switch (pr.PropertyId)
			{
			case PropertyId.DateTimeStart:
			{
				DateTime dateTime = pr.ReadValueAsDateTime();
				iHour = Convert.ToUInt16(dateTime.Hour);
				iMinute = Convert.ToUInt16(dateTime.Minute);
				iSecond = Convert.ToUInt16(dateTime.Second);
				break;
			}
			case PropertyId.RecurrenceRule:
			{
				Recurrence recurrence = pr.ReadValueAsRecurrence();
				iMonth = Convert.ToUInt16(recurrence.ByMonth[0]);
				iDayOfWeek = WeekdayNumber(recurrence.ByDayList[0].Day);
				int num = Convert.ToInt16(recurrence.ByDayList[0].OccurrenceNumber);
				iDay = (ushort)((num == -1) ? 5u : ((uint)num));
				break;
			}
			case PropertyId.TimeZoneOffsetTo:
				bias = -1 * Convert.ToInt32(pr.ReadValueAsTimeSpan().TotalMinutes);
				break;
			}
		}
		beginDate = new SPSystemTime(0, iMonth, iDayOfWeek, iDay, iHour, iMinute, iSecond, 0);
	}

	private void ParseVEventProperties(CalendarPropertyReader pr, out FieldValues fields, out StringCollection fieldsToAdjustUtc, out bool isException, out bool isRecurring, out int sequence, out DateTime datestamp, out bool isAllDayEvent)
	{
		fields = new FieldValues();
		fieldsToAdjustUtc = new StringCollection();
		isException = false;
		isRecurring = false;
		sequence = 0;
		datestamp = DateTime.MaxValue;
		isAllDayEvent = false;
		while (pr.ReadNextProperty())
		{
			switch (pr.Name)
			{
			case "RRULE":
			{
				string value = CalendarRecurrenceToSharePointXml(pr.ReadValueAsRecurrence());
				fields["RecurrenceData"] = value;
				fields["fRecurrence"] = -1;
				fields["UID"] = Guid.NewGuid();
				fields["EventType"] = 1;
				isRecurring = true;
				break;
			}
			case "SUMMARY":
				fields["Title"] = pr.ReadValueAsString();
				break;
			case "DTSTART":
			{
				fields["EventDate"] = ReadDateTimeAndCheckTimeZone(pr, out var hasTimeZone3, ref isAllDayEvent);
				if (hasTimeZone3)
				{
					fieldsToAdjustUtc.Add("EventDate");
				}
				break;
			}
			case "DTEND":
			{
				fields["EndDate"] = ReadDateTimeAndCheckTimeZone(pr, out var hasTimeZone4, ref isAllDayEvent);
				if (hasTimeZone4)
				{
					fieldsToAdjustUtc.Add("EndDate");
				}
				break;
			}
			case "X-MICROSOFT-CDO-ALLDAYEVENT":
			{
				string text = pr.ReadValueAsString();
				if (text.ToUpperInvariant() == "TRUE")
				{
					fields["fAllDayEvent"] = true;
					fields["TimeZone"] = 0;
					isAllDayEvent = true;
				}
				break;
			}
			case "RECURRENCE-ID":
			{
				bool isAllDayEvent3 = false;
				fields["RecurrenceID"] = ReadDateTimeAndCheckTimeZone(pr, out var hasTimeZone2, ref isAllDayEvent3);
				if (hasTimeZone2)
				{
					fieldsToAdjustUtc.Add("RecurrenceID");
				}
				isException = true;
				break;
			}
			case "DESCRIPTION":
				fields["Description"] = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(pr.ReadValueAsString(), allowHtmlTags: false);
				break;
			case "LOCATION":
				fields["Location"] = pr.ReadValueAsString();
				break;
			case "UID":
				fields[SPBuiltInFieldId.EmailCalendarUid] = pr.ReadValueAsString();
				break;
			case "SEQUENCE":
				sequence = pr.ReadValueAsInt32();
				break;
			case "DTSTAMP":
			{
				bool isAllDayEvent2 = false;
				datestamp = CalendarDateTimeToDateTime(ReadDateTimeAndCheckTimeZone(pr, out var _, ref isAllDayEvent2));
				break;
			}
			}
		}
	}

	public override SPEmailHandlerResult ProcessMessage(SPEmailMessage message)
	{
		SPBasePermissions acutalPermission = SPBasePermissions.EmptyMask;
		SPUser user = SPEmailHandler.EnsureUserAndCheckPermissions(m_List, null, m_List.ParentWeb, message.Sender, SPBasePermissions.AddListItems, out acutalPermission);
		bool isCancellation = false;
		ushort sptzid = 0;
		List<VEventData> list = new List<VEventData>();
		CalendarReader calendarReader = new CalendarReader(message.GetBodyWithContentType("text/calendar"), "utf-8", CalendarComplianceMode.Loose);
		try
		{
			while (calendarReader.ReadNextComponent())
			{
				switch (calendarReader.ComponentId)
				{
				case ComponentId.VCalendar:
					ParseVCalendarProperties(calendarReader.PropertyReader, out isCancellation);
					break;
				case ComponentId.VEvent:
				{
					FieldValues fields = null;
					StringCollection fieldsToAdjustUtc = null;
					bool isRecurring = false;
					bool isException = false;
					bool isAllDayEvent = false;
					int sequence = 0;
					DateTime datestamp = DateTime.MaxValue;
					ParseVEventProperties(calendarReader.PropertyReader, out fields, out fieldsToAdjustUtc, out isException, out isRecurring, out sequence, out datestamp, out isAllDayEvent);
					list.Add(new VEventData
					{
						fields = fields,
						fieldsToAdjustUtc = fieldsToAdjustUtc,
						isRecurring = isRecurring,
						isException = isException,
						isAllDayEvent = isAllDayEvent,
						sequence = sequence,
						datestamp = datestamp
					});
					break;
				}
				case ComponentId.VTimeZone:
					ParseVTimeZoneProperties(calendarReader, out sptzid);
					break;
				}
			}
		}
		catch (InvalidCalendarDataException)
		{
		}
		for (int i = 0; i < list.Count; i++)
		{
			ProcessVEvent(list[i], isCancellation, sptzid, message, user, acutalPermission);
		}
		return SPEmailHandlerResult.DeleteMessageNow;
	}

	public override void EnsureFields()
	{
		SPFieldCollection fields = m_List.Fields;
		Guid[] emailFields = SPEmailHandler.EmailFields;
		foreach (Guid fieldGuid in emailFields)
		{
			SPEmailHandler.EnsureField(fields, fieldGuid);
		}
		Guid[] emailCalendarFields = EmailCalendarFields;
		foreach (Guid fieldGuid2 in emailCalendarFields)
		{
			SPEmailHandler.EnsureField(fields, fieldGuid2);
		}
	}

	public override void FinishBatch()
	{
	}

	public override void LogSuccess()
	{
		SQM.DpIncrementOne(SQMDP.DATAID_EMAILHANDLECALENDAR);
	}

	public override void LogFailure()
	{
		SQM.DpIncrementOne(SQMDP.DATAID_EMAILWARNCALENDAR);
	}

	private DateTime ReadDateTimeAndCheckTimeZone(CalendarPropertyReader pr, out bool hasTimeZone, ref bool isAllDayEvent)
	{
		bool flag = false;
		hasTimeZone = false;
		CalendarParameterReader parameterReader = pr.ParameterReader;
		while (parameterReader.ReadNextParameter())
		{
			if (parameterReader.Name == "VALUE" && parameterReader.ReadValue() == "DATE")
			{
				flag = true;
			}
			if (parameterReader.Name == "TZID")
			{
				hasTimeZone = true;
			}
		}
		if (flag && !hasTimeZone)
		{
			isAllDayEvent = true;
		}
		if (flag)
		{
			return pr.ReadValueAsDateTime(CalendarValueType.Date);
		}
		return pr.ReadValueAsDateTime(CalendarValueType.DateTime);
	}

	private void SetSequenceFields(SPListItem item, int sequence, DateTime datestamp)
	{
		if (sequence > 0)
		{
			item[SPBuiltInFieldId.EmailCalendarSequence] = sequence;
		}
		if (datestamp < DateTime.MaxValue)
		{
			item[SPBuiltInFieldId.EmailCalendarDateStamp] = datestamp;
		}
	}

	private SPListItem FindItemToUpdate(FieldValues fields, SPListItemCollection existingItems, out bool isUpdate)
	{
		foreach (SPListItem existingItem in existingItems)
		{
			if (ridsMatch(existingItem, fields))
			{
				isUpdate = true;
				return existingItem;
			}
		}
		isUpdate = false;
		SPQuery trivialQuery = SPQuery.TrivialQuery;
		trivialQuery.DatesInUtc = true;
		return m_List.GetItems(trivialQuery).Add();
	}

	private bool ridsMatch(SPListItem item, FieldValues fields)
	{
		if (!fields.ContainsKey("RecurrenceID"))
		{
			return item["RecurrenceID"] == null;
		}
		if (item["RecurrenceID"] != null)
		{
			return (DateTime)item["RecurrenceID"] == (DateTime)fields["RecurrenceID"];
		}
		return false;
	}

	private SPListItemCollection GetExistingItems(string uid)
	{
		SPField sPField = m_List.Fields[SPBuiltInFieldId.EmailCalendarUid];
		string internalName = sPField.InternalName;
		string query = "<Where><Eq><FieldRef Name=\"" + internalName + "\"/><Value Type=\"Text\">" + SPEncode.HtmlEncode(uid) + "</Value></Eq></Where>";
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = query;
		sPQuery.DatesInUtc = true;
		return m_List.GetItems(sPQuery);
	}

	private void SetExceptionFields(FieldValues fields, bool isUpdate, bool isCancellation, bool isAllDayEvent, SPListItem master, SPListItem exception)
	{
		if (isUpdate)
		{
			fields.Remove("RecurrenceData");
		}
		else
		{
			fields["RecurrenceData"] = master["RecurrenceData"];
			fields["UID"] = master["UID"];
			fields["MasterSeriesItemID"] = master.ID;
			fields["fRecurrence"] = -1;
			fields["TimeZone"] = (isAllDayEvent ? ((object)0) : master["TimeZone"]);
		}
		fields["EventType"] = (isCancellation ? 3 : 4);
		SetMeetingFields(fields, exception);
		exception.SetExtraInfo("NewForms", "1", "NewForms#");
		string strName;
		SPRecurrenceEventType sPRecurrenceEventType;
		if (isUpdate)
		{
			strName = "Modify:fRecurrence";
			sPRecurrenceEventType = SPRecurrenceEventType.Event_STSExcp_Modify;
		}
		else if (isCancellation)
		{
			strName = "DeletedException:fRecurrence";
			sPRecurrenceEventType = SPRecurrenceEventType.Event_STS_Occurrence;
		}
		else
		{
			strName = "NewModify:fRecurrence";
			sPRecurrenceEventType = SPRecurrenceEventType.Event_STS_Occurrence;
		}
		exception.SetExtraInfo(strName, "TRUE", "RecurrencePattern#");
		int num = (int)sPRecurrenceEventType;
		exception.SetExtraInfo("Type:fRecurrence", num.ToString(CultureInfo.InvariantCulture), "RecurrencePattern#");
	}

	private void SetMeetingFields(FieldValues fields, SPListItem item)
	{
		foreach (KeyValuePair<object, object> field in fields)
		{
			if (field.Key is Guid)
			{
				item[(Guid)field.Key] = field.Value;
			}
			else
			{
				item[(string)field.Key] = field.Value;
			}
		}
	}

	private void SetMasterFields(SPListItem item, bool isMasterUpdate)
	{
		item.SetExtraInfo("NewForms", "1", "NewForms#");
		item.SetExtraInfo("Type:fRecurrence", 1.ToString(CultureInfo.InvariantCulture), "RecurrencePattern#");
		item.SetExtraInfo("EndDateRangeType:fRecurrence", 0.ToString(CultureInfo.InvariantCulture), "RecurrencePattern#");
		if (isMasterUpdate && item["RecurrenceData"] != null)
		{
			SetOldMasterFields(item);
		}
	}

	private void SetOldMasterFields(SPListItem item)
	{
		item.SetExtraInfo("Old_RecurrenceData:fRecurrence", (string)item["RecurrenceData"], "RecurrencePattern#");
		item.SetExtraInfo("oldStartDate:fRecurrence", SPUtility.CreateISO8601DateTimeFromSystemDateTime((DateTime)item["EventDate"]), "RecurrencePattern#");
	}

	private void ProcessVEvent(VEventData data, bool isCancellation, ushort tzid, SPEmailMessage message, SPUser user, SPBasePermissions actualPerm)
	{
		FieldValues fields = data.fields;
		StringCollection fieldsToAdjustUtc = data.fieldsToAdjustUtc;
		bool isRecurring = data.isRecurring;
		bool isException = data.isException;
		bool isAllDayEvent = data.isAllDayEvent;
		int sequence = data.sequence;
		DateTime dateTime = data.datestamp;
		if (isAllDayEvent)
		{
			fields["fAllDayEvent"] = true;
			fields["TimeZone"] = 0;
			fields["EndDate"] = ((DateTime)fields["EndDate"]).AddMinutes(-1.0);
		}
		else
		{
			StringEnumerator enumerator = fieldsToAdjustUtc.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					fields[current] = SPTimeZone.ConvertToUTC((DateTime)fields[current], tzid);
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
		}
		if (dateTime == DateTime.MaxValue)
		{
			DateTime? date = message.Date;
			if (date.HasValue)
			{
				dateTime = date.Value;
			}
		}
		else
		{
			dateTime = SPTimeZone.ConvertToUTC(dateTime, tzid);
		}
		SPListItemCollection existingItems = GetExistingItems((string)fields[SPBuiltInFieldId.EmailCalendarUid]);
		SPListItem sPListItem = null;
		foreach (SPListItem item in existingItems)
		{
			if (item["RecurrenceID"] != null)
			{
				continue;
			}
			sPListItem = item;
			if ((sequence > 0 && sPListItem[SPBuiltInFieldId.EmailCalendarSequence] != null && sequence < (int)sPListItem[SPBuiltInFieldId.EmailCalendarSequence]) || (sequence == 0 && sPListItem[SPBuiltInFieldId.EmailCalendarDateStamp] != null && dateTime < (DateTime)sPListItem[SPBuiltInFieldId.EmailCalendarDateStamp]))
			{
				return;
			}
			if (isException)
			{
				SetSequenceFields(sPListItem, sequence, dateTime);
				sPListItem.SystemUpdate();
			}
			break;
		}
		bool isUpdate;
		SPListItem sPListItem3 = FindItemToUpdate(fields, existingItems, out isUpdate);
		if (isUpdate)
		{
			if (user != null)
			{
				sPListItem3["Editor"] = user.ID;
			}
			StringCollection stringCollection = new StringCollection();
			foreach (string attachment in sPListItem3.Attachments)
			{
				stringCollection.Add(attachment);
			}
			StringEnumerator enumerator4 = stringCollection.GetEnumerator();
			try
			{
				while (enumerator4.MoveNext())
				{
					string current2 = enumerator4.Current;
					sPListItem3.Attachments.Delete(current2);
				}
			}
			finally
			{
				if (enumerator4 is IDisposable disposable2)
				{
					disposable2.Dispose();
				}
			}
		}
		else
		{
			SPEmailHandler.SetStandardHeaderFields(message, sPListItem3);
			SPEmailHandler.SetUserIdFields(message.Sender, user, sPListItem3);
		}
		SPEmailHandler.ProcessAttachmentsAndUpdateItem(message, sPListItem3, null, 0 == (actualPerm & SPBasePermissions.AddAndCustomizePages));
		if (isException && sPListItem != null)
		{
			SetExceptionFields(fields, isUpdate, isCancellation, isAllDayEvent, sPListItem, sPListItem3);
		}
		else
		{
			if (isCancellation)
			{
				sPListItem3["EventCanceled"] = true;
			}
			if (isRecurring)
			{
				SetMasterFields(sPListItem3, isUpdate);
				fields["EmailHeaders"] = sPListItem3[SPBuiltInFieldId.EmailHeaders];
			}
			else if (isUpdate && sPListItem3["RecurrenceData"] != null)
			{
				fields["RecurrenceData"] = null;
				fields["fRecurrence"] = null;
				fields["UID"] = null;
				fields["EventType"] = null;
				SetOldMasterFields(sPListItem3);
			}
			SetMeetingFields(fields, sPListItem3);
			SetSequenceFields(sPListItem3, sequence, dateTime);
		}
		sPListItem3.Update();
	}

	private static void AppendMonths(StringBuilder sb, int[] months)
	{
		AppendNumbers(sb, months, "month");
	}

	private static void AppendDays(StringBuilder sb, int[] days)
	{
		AppendNumbers(sb, days, "day");
	}

	private static void AppendNumbers(StringBuilder sb, int[] nums, string label)
	{
		foreach (int num in nums)
		{
			sb.Append(label);
			sb.Append("='");
			sb.Append(num.ToString(CultureInfo.InvariantCulture));
			sb.Append("' ");
		}
	}

	private static void AppendByDayList(StringBuilder sb, Recurrence.ByDay[] bdl)
	{
		string text = RecognizeSpecialDayList(bdl);
		if (text != null)
		{
			sb.Append(text);
			sb.Append("='TRUE' ");
			return;
		}
		foreach (Recurrence.ByDay byDay in bdl)
		{
			sb.Append(WeekdayName(byDay.Day));
			sb.Append("='TRUE' ");
		}
	}

	private static string WeekdayName(DayOfWeek dow)
	{
		return dow switch
		{
			DayOfWeek.Sunday => "su", 
			DayOfWeek.Monday => "mo", 
			DayOfWeek.Tuesday => "tu", 
			DayOfWeek.Wednesday => "we", 
			DayOfWeek.Thursday => "th", 
			DayOfWeek.Friday => "fr", 
			DayOfWeek.Saturday => "sa", 
			_ => string.Empty, 
		};
	}

	private static ushort WeekdayNumber(DayOfWeek dow)
	{
		return dow switch
		{
			DayOfWeek.Sunday => 0, 
			DayOfWeek.Monday => 1, 
			DayOfWeek.Tuesday => 2, 
			DayOfWeek.Wednesday => 3, 
			DayOfWeek.Thursday => 4, 
			DayOfWeek.Friday => 5, 
			DayOfWeek.Saturday => 6, 
			_ => 0, 
		};
	}

	private static string RecognizeSpecialDayList(Recurrence.ByDay[] bdl)
	{
		if (bdl == null)
		{
			return null;
		}
		Dictionary<DayOfWeek, bool> dictionary = new Dictionary<DayOfWeek, bool>();
		foreach (Recurrence.ByDay byDay in bdl)
		{
			dictionary[byDay.Day] = true;
		}
		if (dictionary.Count == 5 && dictionary.ContainsKey(DayOfWeek.Monday) && dictionary.ContainsKey(DayOfWeek.Tuesday) && dictionary.ContainsKey(DayOfWeek.Wednesday) && dictionary.ContainsKey(DayOfWeek.Thursday) && dictionary.ContainsKey(DayOfWeek.Friday))
		{
			return "weekday";
		}
		if (dictionary.Count == 2 && dictionary.ContainsKey(DayOfWeek.Saturday) && dictionary.ContainsKey(DayOfWeek.Sunday))
		{
			return "weekend_day";
		}
		return null;
	}

	private static void AppendWeekdayOfMonth(StringBuilder sb, int[] weekdays)
	{
		foreach (int num in weekdays)
		{
			sb.Append("weekdayOfMonth='");
			switch (num)
			{
			case 1:
				sb.Append("first");
				break;
			case 2:
				sb.Append("second");
				break;
			case 3:
				sb.Append("third");
				break;
			case 4:
				sb.Append("fourth");
				break;
			case -1:
				sb.Append("last");
				break;
			}
			sb.Append("' ");
		}
	}

	private static DateTime CalendarDateTimeToDateTime(object dt)
	{
		if (dt is DateTime)
		{
			return (DateTime)dt;
		}
		throw new ArgumentException();
	}

	internal static string CalendarRecurrenceToSharePointXml(Recurrence calrec)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<recurrence><rule><firstDayOfWeek>su</firstDayOfWeek><repeat>");
		bool flag = false;
		switch (calrec.Frequency)
		{
		case Frequency.Daily:
		{
			stringBuilder.Append("<daily ");
			string text = RecognizeSpecialDayList(calrec.ByDayList);
			if (text != null)
			{
				stringBuilder.Append(text);
				stringBuilder.Append("='TRUE' ");
				flag = true;
			}
			else
			{
				stringBuilder.Append("dayFrequency='");
			}
			break;
		}
		case Frequency.Yearly:
			if ((calrec.AvailableProperties & RecurrenceProperties.ByDay) == 0)
			{
				stringBuilder.Append("<yearly ");
				AppendMonths(stringBuilder, calrec.ByMonth);
				AppendDays(stringBuilder, calrec.ByMonthDay);
			}
			else
			{
				stringBuilder.Append("<yearlyByDay ");
				AppendByDayList(stringBuilder, calrec.ByDayList);
				int[] weekdays = ((calrec.BySetPosition.Length <= 0) ? new int[1] { calrec.ByDayList[0].OccurrenceNumber } : calrec.BySetPosition);
				AppendWeekdayOfMonth(stringBuilder, weekdays);
				AppendMonths(stringBuilder, calrec.ByMonth);
			}
			stringBuilder.Append("yearFrequency='");
			break;
		case Frequency.Monthly:
			if ((calrec.AvailableProperties & RecurrenceProperties.ByDay) == 0)
			{
				stringBuilder.Append("<monthly ");
				AppendDays(stringBuilder, calrec.ByMonthDay);
			}
			else
			{
				stringBuilder.Append("<monthlyByDay ");
				AppendByDayList(stringBuilder, calrec.ByDayList);
				int[] array = calrec.BySetPosition;
				if (array == null)
				{
					array = new int[1] { calrec.ByDayList[0].OccurrenceNumber };
				}
				AppendWeekdayOfMonth(stringBuilder, array);
			}
			stringBuilder.Append("monthFrequency='");
			break;
		case Frequency.Weekly:
			if (RecognizeSpecialDayList(calrec.ByDayList) != null)
			{
				stringBuilder.Append("<daily ");
				AppendByDayList(stringBuilder, calrec.ByDayList);
				flag = true;
			}
			else
			{
				stringBuilder.Append("<weekly ");
				AppendByDayList(stringBuilder, calrec.ByDayList);
				stringBuilder.Append("weekFrequency='");
			}
			break;
		}
		if (!flag)
		{
			stringBuilder.Append(calrec.Interval);
			stringBuilder.Append("' ");
		}
		stringBuilder.Append("/></repeat>");
		if ((calrec.AvailableProperties & RecurrenceProperties.Count) != RecurrenceProperties.None)
		{
			stringBuilder.Append("<repeatInstances>");
			stringBuilder.Append(calrec.Count.ToString(CultureInfo.InvariantCulture));
			stringBuilder.Append("</repeatInstances>");
		}
		else if ((calrec.AvailableProperties & RecurrenceProperties.UntilDate) != RecurrenceProperties.None)
		{
			stringBuilder.Append("<windowEnd>");
			stringBuilder.Append(SPUtility.CreateISO8601DateTimeFromSystemDateTime(calrec.UntilDate));
			stringBuilder.Append("</windowEnd><repeatForever>FALSE</repeatForever>");
		}
		else if ((calrec.AvailableProperties & RecurrenceProperties.UntilDateTime) != RecurrenceProperties.None)
		{
			stringBuilder.Append("<windowEnd>");
			stringBuilder.Append(SPUtility.CreateISO8601DateTimeFromSystemDateTime(calrec.UntilDateTime));
			stringBuilder.Append("</windowEnd><repeatForever>FALSE</repeatForever>");
		}
		else
		{
			stringBuilder.Append("<repeatForever>FALSE</repeatForever>");
		}
		stringBuilder.Append("</rule></recurrence>");
		return stringBuilder.ToString();
	}
}
