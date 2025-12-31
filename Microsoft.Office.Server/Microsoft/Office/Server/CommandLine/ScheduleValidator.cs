using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.CommandLine;

internal class ScheduleValidator : ParameterValidator
{
	public override string Validate(Field[] fields)
	{
		string strFailureMessage = base.Validate(fields);
		if (strFailureMessage == null)
		{
			ValidatedValue(fields[0].Value, ref strFailureMessage);
		}
		return strFailureMessage;
	}

	internal override object ValidatedValue(string strIn, ref string strFailureMessage)
	{
		string[] array = strIn.Split(':');
		if (array.Length == 2 && array[0].Length == 1)
		{
			string text = array[0];
			string text2 = array[1];
			int num = -1;
			try
			{
				num = int.Parse(text2, CultureInfo.InvariantCulture);
			}
			catch (FormatException)
			{
				strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_Schedule_Error_BadNumberFormat"), new object[1] { text2 });
				return null;
			}
			switch (text)
			{
			case "m":
			case "M":
			{
				if (num < 1 || num > 59)
				{
					strFailureMessage = StringResourceManager.GetString("Validator_Schedule_Error_BadMinuteValue");
					return null;
				}
				SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
				sPMinuteSchedule.Interval = num;
				return sPMinuteSchedule;
			}
			case "h":
			case "H":
			{
				if (num < 0 || num > 59)
				{
					strFailureMessage = StringResourceManager.GetString("Validator_Schedule_Error_BadHourlyValue");
					return null;
				}
				SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
				sPHourlySchedule.BeginMinute = num;
				sPHourlySchedule.EndMinute = num;
				return sPHourlySchedule;
			}
			case "d":
			case "D":
			{
				SPDailySchedule sPDailySchedule = new SPDailySchedule();
				if (num < 0 || num > 23)
				{
					strFailureMessage = StringResourceManager.GetString("Validator_Schedule_Error_BadDailyValue");
					return null;
				}
				sPDailySchedule.BeginHour = num;
				sPDailySchedule.EndHour = num;
				return sPDailySchedule;
			}
			default:
				strFailureMessage = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Validator_Schedule_Error_BadScheduleType"), new object[1] { text });
				return null;
			}
		}
		try
		{
			return SPSchedule.FromString(strIn);
		}
		catch (Exception ex2)
		{
			strFailureMessage = StringResourceManager.GetString("Validator_Schedule_Error_BadScheduleFormat");
			ULS.SendExceptionTag(913912678u, ULSCat.msoulscat_validators_cs, ex2);
			return null;
		}
	}
}
