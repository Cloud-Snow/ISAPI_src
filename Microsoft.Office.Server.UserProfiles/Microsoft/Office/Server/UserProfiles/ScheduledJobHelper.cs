using System;
using System.Globalization;
using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.UserProfiles;

internal class ScheduledJobHelper
{
	internal static SPSchedule GetScheduleHourly()
	{
		return GetScheduleHourly(0);
	}

	internal static SPSchedule GetScheduleHourly(int minute)
	{
		SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
		sPHourlySchedule.BeginMinute = minute;
		sPHourlySchedule.EndMinute = sPHourlySchedule.BeginMinute;
		return sPHourlySchedule;
	}

	internal static SPSchedule GetScheduleDaily(int hour)
	{
		DateTime dateTimeForSchedule = GetDateTimeForSchedule(hour);
		SPDailySchedule sPDailySchedule = new SPDailySchedule();
		sPDailySchedule.BeginHour = dateTimeForSchedule.Hour;
		sPDailySchedule.EndHour = sPDailySchedule.BeginHour;
		sPDailySchedule.BeginMinute = 0;
		sPDailySchedule.EndMinute = sPDailySchedule.BeginMinute;
		return sPDailySchedule;
	}

	internal static SPSchedule GetScheduleWeekly(DayOfWeek dayOfWeek, int hour)
	{
		DateTime dateTimeForSchedule = GetDateTimeForSchedule(dayOfWeek, hour);
		SPWeeklySchedule sPWeeklySchedule = new SPWeeklySchedule();
		sPWeeklySchedule.BeginDayOfWeek = dateTimeForSchedule.DayOfWeek;
		sPWeeklySchedule.EndDayOfWeek = sPWeeklySchedule.BeginDayOfWeek;
		sPWeeklySchedule.BeginHour = dateTimeForSchedule.Hour;
		sPWeeklySchedule.EndHour = sPWeeklySchedule.BeginHour;
		return sPWeeklySchedule;
	}

	internal static SPSchedule GetScheduleMonthly(int dayOfMonth, int hour)
	{
		DateTime dateTimeForSchedule = GetDateTimeForSchedule(dayOfMonth, hour);
		SPMonthlySchedule sPMonthlySchedule = new SPMonthlySchedule();
		sPMonthlySchedule.BeginDay = dateTimeForSchedule.Day;
		sPMonthlySchedule.EndDay = sPMonthlySchedule.BeginDay;
		sPMonthlySchedule.BeginHour = dateTimeForSchedule.Hour;
		sPMonthlySchedule.EndHour = sPMonthlySchedule.BeginHour;
		return sPMonthlySchedule;
	}

	internal static DateTime GetDateTimeForSchedule(int hour)
	{
		return DateTime.ParseExact(hour.ToString(CultureInfo.InvariantCulture) + ":00", "H:mm", CultureInfo.InvariantCulture);
	}

	internal static DateTime GetDateTimeForSchedule(DayOfWeek dayOfWeek, int hour)
	{
		DateTime dateTime = DateTime.ParseExact(hour.ToString(CultureInfo.InvariantCulture) + ":00", "H:mm", CultureInfo.InvariantCulture);
		return dateTime.AddDays(checked(dayOfWeek - dateTime.DayOfWeek));
	}

	internal static DateTime GetDateTimeForSchedule(int dayOfMonth, int hour)
	{
		string s = hour.ToString(CultureInfo.InvariantCulture) + " " + dayOfMonth.ToString(CultureInfo.InvariantCulture) + " 1";
		return DateTime.ParseExact(s, "H d M", CultureInfo.InvariantCulture);
	}

	private static TimeSpan GetTimeSpanDifferenceBetweenLocalAndUtc()
	{
		TimeSpan zero = TimeSpan.Zero;
		if (HttpContext.Current != null)
		{
			SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
			int minutes = checked((int)Math.Round(SPUtility.GetTimeSpanFromTimeZone(contextWeb.RegionalSettings.TimeZone).TotalSeconds / 60.0));
			zero = new TimeSpan(0, minutes, 0);
		}
		else
		{
			DateTime now = DateTime.Now;
			zero = now.Subtract(now.ToUniversalTime());
		}
		return zero;
	}

	internal static DateTime ConvertFromLocalToUtc(DateTime dateTime)
	{
		TimeSpan timeSpanDifferenceBetweenLocalAndUtc = GetTimeSpanDifferenceBetweenLocalAndUtc();
		return dateTime.Subtract(timeSpanDifferenceBetweenLocalAndUtc);
	}

	internal static DateTime ConvertFromUtcToLocal(DateTime dateTime)
	{
		TimeSpan timeSpanDifferenceBetweenLocalAndUtc = GetTimeSpanDifferenceBetweenLocalAndUtc();
		return dateTime.Add(timeSpanDifferenceBetweenLocalAndUtc);
	}
}
