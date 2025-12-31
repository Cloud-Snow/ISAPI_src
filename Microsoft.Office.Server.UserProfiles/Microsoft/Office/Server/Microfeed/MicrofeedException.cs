using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[Obsolete("Please use SPSocialException instead", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MicrofeedException : SPException
{
	private const string Err = "MBErr";

	private const string ErrMsg = "MBErrMsg";

	private const string ErrExcpMsg = "MBErrExcpMsg";

	private const string ErrExcpDateTime = "MBDateTime";

	private const string ErrCorrelationID = "MBCorrelationID";

	public SPMicrofeedStatusCode Status => (SPMicrofeedStatusCode)Data["MBErr"];

	public string Error => (string)Data["MBErrMsg"];

	public string ErrDateTime => (string)Data["MBDateTime"];

	public string CorrelationID => (string)Data["MBCorrelationID"];

	public string ExceptionMessage => (string)Data["MBErrExcpMsg"];

	private static string CorrelationIDText => string.Format(CultureInfo.InvariantCulture, "{0}{1}", new object[2]
	{
		SPResource.GetString(CultureInfo.CurrentCulture, "ErrorPageRequestGuid"),
		ULS.CorrelationGetVisibleID().ToString()
	});

	private static string ErrorDateTimeText
	{
		get
		{
			DateTime utcNow = DateTime.UtcNow;
			DateTime dateTime = ((SPContext.Current != null) ? SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime(utcNow) : utcNow);
			return string.Format(CultureInfo.InvariantCulture, "{0} : {1}", new object[2]
			{
				SPResource.GetString(CultureInfo.CurrentCulture, "CheckListSchema_datetime"),
				dateTime.ToString("G", CultureInfo.CurrentCulture)
			});
		}
	}

	public MicrofeedException(SPMicrofeedStatusCode error)
		: this(error, "")
	{
	}

	public MicrofeedException(SPMicrofeedStatusCode error, string errorMessage)
		: base(Enum.GetName(typeof(SPMicrofeedStatusCode), error) + " : " + errorMessage + " : " + CorrelationIDText + " : " + ErrorDateTimeText, (int)error)
	{
		Source = Enum.GetName(typeof(SPMicrofeedStatusCode), error);
		Data.Add("MBErr", error);
		Data.Add("MBErrMsg", errorMessage);
		Data.Add("MBDateTime", ErrorDateTimeText);
		Data.Add("MBCorrelationID", CorrelationIDText);
	}

	public MicrofeedException(SPMicrofeedStatusCode error, Exception excp)
		: this(error, "", excp)
	{
	}

	public MicrofeedException(SPMicrofeedStatusCode error, string errorMessage, Exception excp)
		: base(Enum.GetName(typeof(SPMicrofeedStatusCode), error) + " : " + errorMessage + "( " + excp.Message + " ) : " + CorrelationIDText + " : " + ErrorDateTimeText, (int)error)
	{
		Source = Enum.GetName(typeof(SPMicrofeedStatusCode), error);
		Data.Add("MBErr", error);
		Data.Add("MBErrMsg", errorMessage);
		Data.Add("MBDateTime", ErrorDateTimeText);
		Data.Add("MBCorrelationID", CorrelationIDText);
		Data.Add("MBErrExcpMsg", excp.Message);
	}
}
