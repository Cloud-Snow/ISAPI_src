using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Applications.GroupBoard.WebControls;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Mobile.WebControls;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains date and time values. </summary>
[ClientCallableType(Name = "FieldDateTime", ServerTypeId = "{4F9DC9B4-D900-40eb-94B9-008ABBFB22E1}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldDateTime : SPField
{
	private const string FromFieldName = "From";

	private const string UntilFieldName = "Until";

	private SPRegionalSettings m_regionalSettings;

	private SPTimeZone m_timeZone;

	private DateOptions m_dateOptions;

	private Dictionary<string, object> m_fieldSchema;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(DateTime);

	/// <summary>Gets a preview value of field data for a design-time view of the field control in Display and Edit modes when there is no list item data associated with the field.</summary>
	/// <returns>An object that represents a preview value of field data.</returns>
	public override object PreviewValueTyped => DateTime.Now;

	/// <summary>Gets the field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.BaseFieldControl" /> object that represents the control.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = null;
			bool flag = base.Fields.List != null && base.Fields.List.BaseTemplate == SPListTemplateType.Whereabouts;
			baseFieldControl = ((flag && base.InternalName == "From") ? new FromField() : ((!flag || !(base.InternalName == "Until")) ? new DateTimeField() : new UntilField()));
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl FieldRenderingMobileControl => new Microsoft.SharePoint.MobileControls.SPMobileDateTimeField();

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override Microsoft.SharePoint.Mobile.WebControls.SPMobileBaseFieldControl FieldRenderingMobileWebControl => new Microsoft.SharePoint.Mobile.WebControls.SPMobileDateTimeField();

	/// <summary>Gets or sets the type of calendar that is used to display the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPCalendarType" /> value that specifies the type of calendar.</returns>
	[ClientCallable(Name = "DateTimeCalendarType")]
	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.Custom, Value = "If the list has an external data source, the value MUST be CalendarType.None")]
	public SPCalendarType CalendarType
	{
		get
		{
			if (!base.HasExternalDataSource && GetFieldIntValue("CalType", out var outInt))
			{
				return (SPCalendarType)outInt;
			}
			return SPCalendarType.None;
		}
		set
		{
			SetFieldIntValue("CalType", (int)value);
		}
	}

	/// <summary>Gets or sets the type of date and time format that is used in the field. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPDateTimeFieldFormatType" /> value that specifies the type of date and time format.</returns>
	[ClientCallable]
	public SPDateTimeFieldFormatType DisplayFormat
	{
		get
		{
			SPDateTimeFieldFormatType result = SPDateTimeFieldFormatType.DateTime;
			if (!base.HasExternalDataSource)
			{
				string fieldAttributeValue = GetFieldAttributeValue("Format", 16);
				if (!string.IsNullOrEmpty(fieldAttributeValue) && (fieldAttributeValue == "DateOnly" || fieldAttributeValue == "DateTime"))
				{
					result = (SPDateTimeFieldFormatType)Enum.Parse(typeof(SPDateTimeFieldFormatType), fieldAttributeValue);
				}
			}
			return result;
		}
		set
		{
			SetFieldAttributeValue("Format", Enum.GetName(SPDateTimeFieldFormatType.DateOnly.GetType(), value));
		}
	}

	[ClientCallable]
	public SPDateTimeFieldFriendlyFormatType FriendlyDisplayFormat
	{
		get
		{
			SPDateTimeFieldFriendlyFormatType result = SPDateTimeFieldFriendlyFormatType.Unspecified;
			if (!base.HasExternalDataSource)
			{
				string fieldAttributeValue = GetFieldAttributeValue("FriendlyDisplayFormat", 42);
				if (!string.IsNullOrEmpty(fieldAttributeValue))
				{
					switch (fieldAttributeValue)
					{
					case "Unspecified":
					case "Disabled":
					case "Relative":
						result = (SPDateTimeFieldFriendlyFormatType)Enum.Parse(typeof(SPDateTimeFieldFriendlyFormatType), fieldAttributeValue);
						break;
					}
				}
			}
			return result;
		}
		set
		{
			SetFieldAttributeValue("FriendlyDisplayFormat", Enum.GetName(SPDateTimeFieldFriendlyFormatType.Unspecified.GetType(), value));
		}
	}

	/// <summary>Gets the default value object based on the field type.</summary>
	/// <returns>An object that represents the default value object.</returns>
	public override object DefaultValueTyped
	{
		get
		{
			string text = (string)base.DefaultValueTyped;
			if (string.IsNullOrEmpty(text))
			{
				return null;
			}
			if (SPUtility.StsCompareStrings(text, "[Today]"))
			{
				SPWeb web = base.Fields.Web;
				SPTimeZone timeZone = SPContext.GetContext(web).RegionalSettings.TimeZone;
				DateTime dateTime = timeZone.UTCToLocalTime(DateTime.UtcNow);
				if (DisplayFormat != SPDateTimeFieldFormatType.DateOnly)
				{
					dateTime = dateTime.AddHours(1.0);
				}
				DateTime dateTime2 = new DateTime(dateTime.Year, dateTime.Month, dateTime.Day, dateTime.Hour, 0, 0, new GregorianCalendar());
				return dateTime2;
			}
			try
			{
				DateTime dateTime3 = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(text);
				if (DefaultValue == null || DisplayFormat != SPDateTimeFieldFormatType.DateTime)
				{
					return dateTime3;
				}
				SPWeb web2 = base.Fields.Web;
				SPTimeZone timeZone2 = SPContext.GetContext(web2).RegionalSettings.TimeZone;
				return timeZone2.UTCToLocalTime(dateTime3);
			}
			catch (FormatException)
			{
				return null;
			}
		}
	}

	private SPRegionalSettings RegionalSettings
	{
		get
		{
			if (m_regionalSettings == null && base.Fields.Web != null)
			{
				if (base.Fields.Web.CurrentUser != null && base.Fields.Web.CurrentUser.RegionalSettings != null)
				{
					m_regionalSettings = base.Fields.Web.CurrentUser.RegionalSettings;
				}
				else
				{
					m_regionalSettings = base.Fields.Web.RegionalSettings;
				}
			}
			return m_regionalSettings;
		}
	}

	private SPTimeZone TimeZone
	{
		get
		{
			if (m_timeZone == null)
			{
				SPRegionalSettings regionalSettings = RegionalSettings;
				if (regionalSettings != null)
				{
					m_timeZone = regionalSettings.TimeZone;
				}
			}
			return m_timeZone;
		}
	}

	private string TimeZoneDifference
	{
		get
		{
			SPTimeZone timeZone = TimeZone;
			if (timeZone != null)
			{
				DateTime utcNow = DateTime.UtcNow;
				return timeZone.UTCToLocalTime(utcNow).Subtract(utcNow).ToString();
			}
			return string.Empty;
		}
	}

	private SPCalendarType CSRFieldCalendarType
	{
		get
		{
			if (CalendarType != SPCalendarType.None)
			{
				return CalendarType;
			}
			return (SPCalendarType)(((int?)RegionalSettings?.CalendarType) ?? ((int)CalendarType));
		}
	}

	private DateOptions DateOptions
	{
		get
		{
			if (m_dateOptions == null)
			{
				SPRegionalSettings regionalSettings = RegionalSettings;
				if (regionalSettings != null)
				{
					m_dateOptions = new DateOptions(regionalSettings.LocaleId.ToString(CultureInfo.InvariantCulture), CSRFieldCalendarType, SPUtility.BitsToString(regionalSettings.WorkDays, 7), (regionalSettings.FirstDayOfWeek >= 0) ? regionalSettings.FirstDayOfWeek.ToString(CultureInfo.InvariantCulture) : null, regionalSettings.AdjustHijriDays.ToString(CultureInfo.InvariantCulture), (regionalSettings.TimeZone.ID >= 0) ? TimeZoneDifference : null, null);
				}
			}
			return m_dateOptions;
		}
	}

	public override string JSLink
	{
		get
		{
			string jSLink = base.JSLink;
			if (!string.IsNullOrEmpty(jSLink))
			{
				return jSLink;
			}
			if (GetType() == typeof(SPFieldDateTime) && FieldRenderingControl.GetType() == typeof(DateTimeField))
			{
				return "clienttemplates.js";
			}
			return string.Empty;
		}
		set
		{
			base.JSLink = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> class based on the specified field collection and field name.</summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the DateTime field.</param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldDateTime(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldDateTime" /> class based on the specified field collection, type name, and field name. Use this constructor to create a field that does not exist in the collection. </summary>
	/// <param name="fields">An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the field collection in which to create the DateTime field.</param>
	/// <param name="typeName">A string that specifies the name of the field type definition, for example, SPFieldType.DateTime.ToString()</param>
	/// <param name="displayName">A string that contains the display name of the new field.</param>
	public SPFieldDateTime(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	internal SPFieldDateTime(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	internal SPFieldDateTime(SPFieldCollection fields, int index, string typeName)
		: base(fields, index, typeName)
	{
	}

	/// <summary>Returns the specified field data value, expressed in Coordinated Universal Time (UTC) format, as a string based on the specified date and time value, parent Web site, and Windows SharePoint Services date format.</summary>
	/// <returns>A string that contains the field data value.</returns>
	/// <param name="data">A System.DateTime structure that represents the data value to convert in UTC format, as follows: YYYY-MM-DDTHH:MM:SSZ..</param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" />object that represents the Web site that contains the field.</param>
	/// <param name="dateformat">An <see cref="T:Microsoft.SharePoint.Utilities.SPDateFormat" /> value that specifies the date format.</param>
	public static string GetFieldValueAsText(DateTime data, SPWeb web, SPDateFormat dateformat)
	{
		return SPUtility.FormatDate(web, data, dateformat);
	}

	/// <summary>Returns the specified field data value, expressed in Coordinated Universal Time (UTC) format, as a string.</summary>
	/// <returns>A string that contains the field data value.</returns>
	/// <param name="value">An object that represents the data value to convert in UTC format, as follows: YYYY-MM-DDTHH:MM:SSZ.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null || value is DBNull)
		{
			return string.Empty;
		}
		DateTime data = (DateTime)value;
		return GetFieldValueAsText(data, base.Fields.Web, (DisplayFormat != SPDateTimeFieldFormatType.DateTime) ? SPDateFormat.DateOnly : SPDateFormat.DateTime);
	}

	/// <summary>Returns the field value in HTML format based on the specified DateTime value, Web site, and date format in order to render the field value directly on the page.</summary>
	/// <returns>A string that contains the value in HTML format.</returns>
	/// <param name="data">A System.DateTime object that represents the DateTime value to convert.</param>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site that contains the field.</param>
	/// <param name="dateformat">An <see cref="T:Microsoft.SharePoint.Utilities.SPDateFormat" /> value that specifies the date and time format.</param>
	public static string GetFieldValueAsHtml(DateTime data, SPWeb web, SPDateFormat dateformat)
	{
		return SPHttpUtility.HtmlEncode(GetFieldValueAsText(data, web, dateformat));
	}

	public override void ParseAndSetValue(SPListItem item, string value)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		item[base.InternalName] = ParseValue(item, value);
	}

	public override object ParseValue(SPListItem item, string value)
	{
		return ParseValueInternal(item, value, bDefaultDateToday: true);
	}

	private object ParseValueInternal(SPListItem item, string value, bool bDefaultDateToday)
	{
		CheckRequiredValue(value);
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		SPWeb parentWeb = base.ParentList.ParentWeb;
		DateTime maxValue = DateTime.MaxValue;
		try
		{
			maxValue = ParseDateTime(parentWeb, DateOptions, value, bDefaultDateToday);
		}
		catch (ArgumentException)
		{
			DateTime date = new DateTime(2012, 2, 23, 14, 25, 0);
			if (DisplayFormat == SPDateTimeFieldFormatType.DateOnly)
			{
				throw new SPFieldValidationException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "SPFieldDateTime_ValidationErrorDateOnly"), new object[1] { SPSharedDateUtils.ComputeDateRangeString(DateOptions, date) }));
			}
			throw new SPFieldValidationException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "SPFieldDateTime_ValidationErrorDateTime"), new object[1] { parentWeb.Request.FormatDateAsStringCore(parentWeb.Url, date, (short)CSRFieldCalendarType, 0, bToWebLocalTime: false) }));
		}
		if (maxValue != DateTime.MaxValue && item.ListItems.QueryInternal.DatesInUtc)
		{
			SPContext context = SPContext.GetContext(parentWeb);
			maxValue = context.RegionalSettings.TimeZone.LocalTimeToUTC(maxValue);
		}
		return maxValue;
	}

	private static DateTime ParseDateTime(SPWeb web, DateOptions spDateOptions, string value, bool bDefaultDateToday)
	{
		string text = value.Trim();
		if (text != value)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(1701525300u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException));
		}
		SPContext context = SPContext.GetContext(web);
		string text2 = null;
		string text3 = null;
		string timeSeparator = context.RegionalSettings.TimeSeparator;
		if (spDateOptions == null)
		{
			spDateOptions = context.RegionalSettings.DateOptions;
		}
		int num = 0;
		DateTime dateTime2;
		if ((!string.IsNullOrEmpty(timeSeparator) && (num = value.IndexOf(timeSeparator, StringComparison.Ordinal)) >= 0) || (!string.IsNullOrEmpty(context.RegionalSettings.DateOptions.AMDesignator) && (num = value.IndexOf(context.RegionalSettings.DateOptions.AMDesignator, StringComparison.Ordinal)) >= 0) || (!string.IsNullOrEmpty(context.RegionalSettings.DateOptions.PMDesignator) && (num = value.IndexOf(context.RegionalSettings.DateOptions.PMDesignator, StringComparison.Ordinal)) >= 0))
		{
			while (num >= 0 && value[num] != ' ')
			{
				num--;
			}
			text2 = value.Substring(0, num + 1);
			if (string.IsNullOrEmpty(text2))
			{
				if (!bDefaultDateToday)
				{
					return DateTime.MaxValue;
				}
				SPTimeZone timeZone = context.RegionalSettings.TimeZone;
				DateTime dateTime = timeZone.UTCToLocalTime(DateTime.UtcNow);
				dateTime2 = new DateTime(dateTime.Year, dateTime.Month, dateTime.Day);
			}
			else
			{
				dateTime2 = SPUtility.ParseDate(web, spDateOptions, text2, SPDateFormat.DateOnly, bToUTC: false);
			}
			text3 = value.Substring(num + 1, value.Length - num - 1);
			text3 = text3.Trim();
		}
		else
		{
			text2 = value;
			dateTime2 = SPUtility.ParseDate(web, spDateOptions, text2, SPDateFormat.DateOnly, bToUTC: false);
		}
		DateTime dtTime = dateTime2;
		if (!string.IsNullOrEmpty(text3))
		{
			bool flag = (((string.IsNullOrEmpty(context.RegionalSettings.DateOptions.AMDesignator) || text3.IndexOf(context.RegionalSettings.DateOptions.AMDesignator, StringComparison.Ordinal) < 0) && (string.IsNullOrEmpty(context.RegionalSettings.DateOptions.PMDesignator) || text3.IndexOf(context.RegionalSettings.DateOptions.PMDesignator, StringComparison.Ordinal) < 0)) ? true : false);
			string format = (flag ? context.RegionalSettings.DateOptions.TimePattern24Hour : context.RegionalSettings.DateOptions.TimePattern12Hour);
			if (!context.RegionalSettings.DateOptions.ParseTime(text3, format, ref dtTime))
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(1701525301u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException));
			}
		}
		if (dtTime == DateTime.MaxValue)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(1701525302u, ULSCat.msoulscat_WSS_General, "value", typeof(ArgumentException));
		}
		return dtTime;
	}

	/// <summary>Converts the field value object into a validated, serialized string.</summary>
	/// <returns>A string that serializes the value object.</returns>
	/// <param name="value">An object that represents the value object to convert.</param>
	public override string GetValidatedString(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return ((!(value is string)) ? ((DateTime)value) : DateTime.Parse(value.ToString(), DateTimeFormatInfo.InvariantInfo)).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", DateTimeFormatInfo.InvariantInfo);
	}

	public override object GetFieldValue(string value)
	{
		if (base.ParentList == null || base.ParentList.ParentWeb == null)
		{
			return null;
		}
		return GetFieldValueInternal(base.ParentList.ParentWeb, value, (DisplayFormat == SPDateTimeFieldFormatType.DateOnly) ? SPDateFormat.DateOnly : SPDateFormat.DateTime, bToUtc: false);
	}

	internal static DateTime GetFieldValueInternal(SPWeb web, string value, SPDateFormat dateFormat, bool bToUtc)
	{
		DateTime result;
		try
		{
			result = SPUtility.ParseDate(web, value, dateFormat, bToUtc);
			if (result == DateTime.MaxValue || result == DateTime.MinValue)
			{
				throw new SPException();
			}
		}
		catch (Exception)
		{
			try
			{
				result = SPUtility.CreateSystemDateTimeFromXmlDataDateTimeFormat(value, fPreserveMilliseconds: true);
			}
			catch (Exception)
			{
				if (!DateTime.TryParse(value, CultureInfo.InvariantCulture, bToUtc ? DateTimeStyles.AdjustToUniversal : DateTimeStyles.None, out result))
				{
					result = DateTime.MinValue;
				}
			}
		}
		return result;
	}

	internal override int Compare(string lhs, string rhs, params object[] argsRest)
	{
		int num = 0;
		if (string.IsNullOrEmpty(lhs) || string.IsNullOrEmpty(rhs))
		{
			if (!string.IsNullOrEmpty(lhs))
			{
				return 1;
			}
			if (!string.IsNullOrEmpty(rhs))
			{
				return -1;
			}
			return 0;
		}
		SPDateFormat sPDateFormat = SPDateFormat.DateTime;
		bool bToUtc = true;
		if (argsRest.Length > 0 && argsRest[0] is SPDateFormat)
		{
			sPDateFormat = (SPDateFormat)argsRest[0];
		}
		if (argsRest.Length > 1 && argsRest[1] is bool)
		{
			bToUtc = (bool)argsRest[1];
		}
		DateTime fieldValueInternal = GetFieldValueInternal(base.ParentList.ParentWeb, lhs, SPDateFormat.DateTime, bToUtc);
		DateTime fieldValueInternal2 = GetFieldValueInternal(base.ParentList.ParentWeb, rhs, SPDateFormat.DateTime, bToUtc);
		if (sPDateFormat == SPDateFormat.DateOnly)
		{
			return fieldValueInternal.Date.CompareTo(fieldValueInternal2.Date);
		}
		return fieldValueInternal.CompareTo(fieldValueInternal2);
	}

	internal static object GetDateTimeFromObject(SPWeb web, SPDateFormat df, object objValue, bool bToUtc)
	{
		if (objValue == null || objValue is DBNull)
		{
			return null;
		}
		DateTime dateTime = ((!(objValue is DateTime)) ? GetFieldValueInternal(web, objValue as string, df, bToUtc) : ((DateTime)objValue));
		return dateTime;
	}

	internal override bool IsOperationSupported(SPDataCompOp op)
	{
		if (op != SPDataCompOp.Eq && op != SPDataCompOp.Neq && op != SPDataCompOp.Gt && op != SPDataCompOp.Lt && op != SPDataCompOp.Geq && op != SPDataCompOp.Leq && op != SPDataCompOp.IsNull)
		{
			return op == SPDataCompOp.IsNotNull;
		}
		return true;
	}

	public override Dictionary<string, object> GetJsonClientFormFieldSchema(SPControlMode mode)
	{
		if (m_fieldSchema == null)
		{
			m_fieldSchema = base.GetJsonClientFormFieldSchema(mode);
			if (mode == SPControlMode.New || mode == SPControlMode.Edit)
			{
				m_fieldSchema["DisplayFormat"] = DisplayFormat;
				SPRegionalSettings regionalSettings = RegionalSettings;
				if (regionalSettings != null)
				{
					SPCalendarType cSRFieldCalendarType = CSRFieldCalendarType;
					m_fieldSchema["CalendarType"] = cSRFieldCalendarType;
					m_fieldSchema["ShowWeekNumber"] = regionalSettings.ShowWeeks;
					m_fieldSchema["TimeSeparator"] = regionalSettings.TimeSeparator;
					m_fieldSchema["TimeZoneDifference"] = TimeZoneDifference;
					m_fieldSchema["FirstDayOfWeek"] = regionalSettings.FirstDayOfWeek;
					m_fieldSchema["FirstWeekOfYear"] = regionalSettings.FirstWeekOfYear;
					m_fieldSchema["HijriAdjustment"] = regionalSettings.AdjustHijriDays;
					m_fieldSchema["WorkWeek"] = SPUtility.BitsToString(regionalSettings.WorkDays, 7);
					m_fieldSchema["LocaleId"] = regionalSettings.LocaleId.ToString(CultureInfo.InvariantCulture);
					m_fieldSchema["LanguageId"] = Thread.CurrentThread.CurrentUICulture.LCID.ToString(CultureInfo.InvariantCulture);
					DateTime minDate = DateTime.MinValue;
					DateTime maxDate = DateTime.MaxValue;
					SPSharedDateUtils.ComputeMinMaxDateTime(ref minDate, ref maxDate, cSRFieldCalendarType);
					m_fieldSchema["MinJDay"] = SPSharedDateUtils.LocalDateToJulianDay(minDate);
					m_fieldSchema["MaxJDay"] = SPSharedDateUtils.LocalDateToJulianDay(maxDate);
					if (DisplayFormat == SPDateTimeFieldFormatType.DateTime && DateOptions != null)
					{
						m_fieldSchema["HoursMode24"] = regionalSettings.Time24;
						m_fieldSchema["HoursOptions"] = DateOptions.GetHoursString(regionalSettings.Time24, hasMinutes: false);
					}
				}
			}
		}
		return m_fieldSchema;
	}

	public override object ValidateAndParseValue(SPListItem item, string value)
	{
		object obj = ParseValueInternal(item, value, bDefaultDateToday: false);
		if (obj == null)
		{
			if (base.Required)
			{
				throw new SPFieldValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "MissingRequiredField"));
			}
			return null;
		}
		DateTime dateTime = (DateTime)obj;
		DateTime minDate = DateTime.MinValue;
		DateTime maxDate = DateTime.MaxValue;
		SPSharedDateUtils.ComputeMinMaxDateTime(ref minDate, ref maxDate, CSRFieldCalendarType);
		if (dateTime == DateTime.MaxValue)
		{
			throw new SPFieldValidationException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "ErrorMessageValidatorRange"), new object[2]
			{
				SPSharedDateUtils.ComputeDateRangeString(DateOptions, minDate),
				SPSharedDateUtils.ComputeDateRangeString(DateOptions, maxDate)
			}));
		}
		if (!(dateTime >= minDate) || (dateTime.Year >= maxDate.Year && (dateTime.Year != maxDate.Year || (dateTime.Month >= maxDate.Month && (dateTime.Month != maxDate.Month || dateTime.Day > maxDate.Day)))))
		{
			throw new SPFieldValidationException(string.Format(CultureInfo.CurrentCulture, SPResource.GetString(CultureInfo.CurrentUICulture, "ErrorMessageValidatorRange"), new object[2]
			{
				SPSharedDateUtils.ComputeDateRangeString(DateOptions, minDate),
				SPSharedDateUtils.ComputeDateRangeString(DateOptions, maxDate)
			}));
		}
		return dateTime;
	}

	public override object GetFieldValueForClientRender(SPItem item, SPControlMode mode)
	{
		if (item == null || mode == SPControlMode.Invalid)
		{
			return string.Empty;
		}
		object obj = ((mode == SPControlMode.New) ? DefaultValueTyped : item[base.InternalName]);
		DateTime dateTime = SPUtility.ComputeUniqueFieldDateTime(base.Fields.List, this, item, mode, RegionalSettings);
		if (dateTime != DateTime.MinValue)
		{
			obj = TimeZone.UTCToLocalTime(dateTime);
		}
		if (obj == null)
		{
			return string.Empty;
		}
		DateTime date = (DateTime)obj;
		if (mode == SPControlMode.Display)
		{
			SPWeb web = base.Fields.Web;
			SPDateFormat fmtDate = ((DisplayFormat != SPDateTimeFieldFormatType.DateTime) ? SPDateFormat.DateOnly : SPDateFormat.DateTime);
			return web.Request.FormatDateAsStringCore(web.Url, date, (short)CSRFieldCalendarType, (int)fmtDate, bToWebLocalTime: false);
		}
		if (base.HasExternalDataSource && date.Kind == DateTimeKind.Utc)
		{
			date = date.ToLocalTime();
		}
		string text = string.Empty;
		SimpleDate simpleDate = SPSharedDateUtils.ConvertDateTimeToSimpleDate(RegionalSettings, DateOptions, date);
		try
		{
			text = DateOptions.GetShortDateString(simpleDate);
		}
		catch
		{
		}
		return text + " " + date.Hour + RegionalSettings.TimeSeparator + date.Minute;
	}
}
