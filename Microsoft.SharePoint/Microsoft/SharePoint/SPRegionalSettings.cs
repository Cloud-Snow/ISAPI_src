using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents regional settings that are used on the server that is running Windows SharePoint Services.</summary>
[ClientCallableType(Name = "RegionalSettings", ServerTypeId = "84c424a9-a1d6-46ba-8398-c46257ecd25b", SampleUrl = "{apiroot}/web/RegionalSettings")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPRegionalSettings
{
	private static SPVolatileCache<uint, SPLanguage> s_serverLanguageCache = new SPVolatileCache<uint, SPLanguage>();

	private static SPReaderWriterLock s_tzKeyNameLock = new SPReaderWriterLock("TimeZoneKeyNameToTzid");

	private static Dictionary<string, ushort> s_timeZoneConversionCache;

	private SPWeb m_web;

	private int m_lcid;

	private ushort m_nTimeZoneID;

	private SPTimeZone m_TimeZone;

	private DateOptions m_DateOptions;

	private bool m_bTime24;

	private short m_nCalendarType;

	private short m_nAdjustHijriDays;

	private short m_nCollation;

	private uint m_lcidCollation;

	private CultureInfo m_ciCollation;

	private short m_nAltCalendarType;

	private bool m_bShowWeeks;

	private short m_nFirstWeekOfYear;

	private uint m_nFirstDayOfWeek;

	private short m_nWorkDays;

	private short m_nWorkDayStartHour = 8;

	private short m_nWorkDayEndHour = 17;

	private object[,] m_LocaleInfoObj;

	private int m_nLangAttributes;

	private int m_nUILangAttributes;

	private bool m_bIsRTL;

	private bool m_bIsUIRTL;

	private bool m_bIsEastAsia;

	private bool m_bLangAttribsInited;

	private bool m_bIsDirty;

	private bool m_bIsUserRegionalSetting;

	/// <summary>Gets or sets the locale ID in use on the server.  </summary>
	/// <returns>An unsigned 32-bit integer that specifies the locale ID.</returns>
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint LocaleId
	{
		get
		{
			return (uint)m_lcid;
		}
		set
		{
			m_bIsDirty = true;
			m_lcid = (int)value;
			if (m_web != null && !m_bIsUserRegionalSetting)
			{
				m_web.LocaleId = m_lcid;
			}
		}
	}

	/// <summary>Gets the time zone that is used on the server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPTimeZone" /> object that represents the time zone.</returns>
	[ClientCallableProperty]
	public SPTimeZone TimeZone
	{
		get
		{
			if (m_TimeZone == null)
			{
				m_TimeZone = new SPTimeZone(m_nTimeZoneID);
			}
			return m_TimeZone;
		}
		internal set
		{
			if (value == null)
			{
				m_nTimeZoneID = 0;
			}
			else
			{
				m_nTimeZoneID = value.ID;
			}
			m_bIsDirty = true;
		}
	}

	internal DateOptions DateOptions
	{
		get
		{
			if (m_DateOptions == null)
			{
				m_DateOptions = new DateOptions(LocaleId.ToString(CultureInfo.InvariantCulture), (SPCalendarType)CalendarType, null, null, AdjustHijriDays.ToString(CultureInfo.InvariantCulture), null, null);
			}
			return m_DateOptions;
		}
	}

	/// <summary>Gets or sets the calendar type that is used on the server. </summary>
	/// <returns>A 16-bit integer that specifies the type of calendar.</returns>
	[ClientCallableProperty]
	public short CalendarType
	{
		get
		{
			return m_nCalendarType;
		}
		set
		{
			m_bIsDirty = true;
			m_nCalendarType = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to use a 24-hour time format in representing the hours of the day. </summary>
	/// <returns>true if the hours of the day are represented in 24-hour format; otherwise, false to display in 12 hour AM/PM format.</returns>
	[ClientCallableProperty]
	public bool Time24
	{
		get
		{
			return m_bTime24;
		}
		set
		{
			m_bIsDirty = true;
			m_bTime24 = value;
		}
	}

	/// <summary>Gets or sets the number of days to extend or reduce the current month in Hijri calendars. </summary>
	/// <returns>A 16-bit integer that specifies the number of days.</returns>
	[ClientCallableProperty]
	public short AdjustHijriDays
	{
		get
		{
			return m_nAdjustHijriDays;
		}
		set
		{
			m_bIsDirty = true;
			m_nAdjustHijriDays = value;
		}
	}

	/// <summary>Gets or sets the collation that is used on the site. </summary>
	/// <returns>A 16-bit integer that specifies the collation.</returns>
	[ClientCallableProperty]
	public short Collation
	{
		get
		{
			return m_nCollation;
		}
		set
		{
			m_bIsDirty = true;
			m_nCollation = value;
		}
	}

	/// <summary>Gets the locale identifier (LCID) for the collation rules that are used on the site. </summary>
	/// <returns>A 32-bit integer that indicates the collation LCID.</returns>
	[ClientCallableProperty(SetProperty = false, RESTfulPropertyType = typeof(int))]
	public uint CollationLCID => m_lcidCollation;

	internal CultureInfo CollationCultureInfo
	{
		get
		{
			if (m_ciCollation == null)
			{
				m_ciCollation = new CultureInfo((int)m_lcidCollation);
			}
			return m_ciCollation;
		}
	}

	/// <summary>Gets or sets an alternate calendar type that is used on the server.  </summary>
	/// <returns>A 16-bit integer that specifies the type of alternate calendar.</returns>
	[ClientCallableProperty]
	public short AlternateCalendarType
	{
		get
		{
			return m_nAltCalendarType;
		}
		set
		{
			m_bIsDirty = true;
			m_nAltCalendarType = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to display the week number in day or week views of a calendar. </summary>
	/// <returns>true to display weeks on the calendar; otherwise, false.</returns>
	[ClientCallableProperty]
	public bool ShowWeeks
	{
		get
		{
			return m_bShowWeeks;
		}
		set
		{
			m_bIsDirty = true;
			m_bShowWeeks = value;
		}
	}

	/// <summary>Gets or sets the first week of the year used in calendars on the server. </summary>
	/// <returns>A 16-bit integer that specifies the first week of the year.</returns>
	[ClientCallableProperty]
	public short FirstWeekOfYear
	{
		get
		{
			return m_nFirstWeekOfYear;
		}
		set
		{
			if (value >= 0 && value <= 2)
			{
				m_bIsDirty = true;
				m_nFirstWeekOfYear = value;
				return;
			}
			throw new ArgumentException("FirstWeekOfYearOutOfRange");
		}
	}

	/// <summary>Gets or sets a number that represents the work days of Web site calendars.</summary>
	/// <returns>A 16-bit integer that specifies the work days of the Web site calendars.</returns>
	[ClientCallableProperty]
	public short WorkDays
	{
		get
		{
			return m_nWorkDays;
		}
		set
		{
			m_bIsDirty = true;
			m_nWorkDays = value;
		}
	}

	/// <summary>Gets or sets the default hour at which the work day starts on the calendar that is in use on the server.    </summary>
	/// <returns>A 16-bit integer that specifies the default hour at which the work day starts. </returns>
	[ClientCallableProperty]
	public short WorkDayStartHour
	{
		get
		{
			return m_nWorkDayStartHour;
		}
		set
		{
			m_bIsDirty = true;
			m_nWorkDayStartHour = value;
		}
	}

	/// <summary>Gets or sets the default hour at which the work day ends on the calendar that is in use on the server.  </summary>
	/// <returns>A 16-bit integer that specifies the default hour at which the work day ends. </returns>
	[ClientCallableProperty]
	public short WorkDayEndHour
	{
		get
		{
			return m_nWorkDayEndHour;
		}
		set
		{
			m_bIsDirty = true;
			m_nWorkDayEndHour = value;
		}
	}

	/// <summary>Gets the string that is used to represent A.M. on the server. </summary>
	/// <returns>A string that specifies how A.M. is represented.</returns>
	[ClientCallableProperty]
	public string AM => GetLocaleInfo(40);

	/// <summary>Gets the string that is used to represent P.M. on the server. </summary>
	/// <returns>A string that specifies how P.M. is represented.</returns>
	[ClientCallableProperty]
	public string PM => GetLocaleInfo(41);

	/// <summary>Gets the separator that is used for dates on the server. </summary>
	/// <returns>A string that specifies the date separator.</returns>
	[ClientCallableProperty]
	public string DateSeparator => GetLocaleInfo(29);

	/// <summary>Gets the time separator that is used on the server. </summary>
	/// <returns>A string that indicates the time separator.</returns>
	[ClientCallableProperty]
	public string TimeSeparator => GetLocaleInfo(30);

	/// <summary>Gets the separator that is used for decimals on the server. </summary>
	/// <returns>A string that specifies the decimal separator.</returns>
	[ClientCallableProperty]
	public string DecimalSeparator => GetLocaleInfo(14);

	/// <summary>Gets the thousand separator used for numbers on the server. </summary>
	/// <returns>A string that specifies the thousand separator.</returns>
	[ClientCallableProperty]
	public string ThousandSeparator => GetLocaleInfo(15);

	[ClientCallableProperty]
	public string ListSeparator => GetLocaleInfo(12);

	/// <summary>Gets the separator that is used in grouping digits. </summary>
	/// <returns>A string that contains the separator.</returns>
	[ClientCallableProperty]
	public string DigitGrouping => GetLocaleInfo(16);

	/// <summary>Gets the symbol that is used to represent a positive sign on the server. </summary>
	/// <returns>A string that specifies the positive sign.</returns>
	[ClientCallableProperty]
	public string PositiveSign => GetLocaleInfo(80);

	/// <summary>Gets the symbol that is used to represent a negative sign on the server. </summary>
	/// <returns>A string that specifies the negative sign.</returns>
	[ClientCallableProperty]
	public string NegativeSign => GetLocaleInfo(81);

	/// <summary>Gets the negative number mode that is used for displaying negative numbers in calculated fields based on the locale of the server. </summary>
	/// <returns>An unsigned 32-bit integer that indicates the negative number mode.</returns>
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint NegNumberMode => Convert.ToUInt16(GetLocaleInfo(4112));

	/// <summary>Gets the date format that is used on the server. </summary>
	/// <returns>An unsigned 32-bit integer that specifies the date format.</returns>
	[ClientCallableProperty(SetProperty = false, RESTfulPropertyType = typeof(int))]
	public uint DateFormat => Convert.ToUInt16(GetLocaleInfo(33));

	/// <summary>Gets or sets the first day of the week used in calendars on the server. </summary>
	/// <returns>An unsigned 32-bit integer that indicates the first day of the week. The following values are possible: 0 -- Sunday 1 -- Monday 2 -- Tuesday 3 -- Wednesday 4 -- Thursday 5 -- Friday 6 -- Saturday </returns>
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint FirstDayOfWeek
	{
		get
		{
			if (m_nFirstDayOfWeek < 0 || m_nFirstDayOfWeek > 6)
			{
				m_nFirstDayOfWeek = (uint)((Convert.ToInt16(GetLocaleInfo(4108), CultureInfo.InvariantCulture) + 1) % 7);
			}
			return m_nFirstDayOfWeek;
		}
		set
		{
			if (value >= 0 && value <= 6)
			{
				m_bIsDirty = true;
				m_nFirstDayOfWeek = value;
				return;
			}
			throw new ArgumentException("FirstDayOfWeekOutOfRange");
		}
	}

	/// <summary>Gets a value that indicates whether A.M. and P.M. appear before or after the time string. </summary>
	/// <returns>An unsigned 32-bit integer that indicates the position of A.M. or P.M. in relation to the time string, where 0 indicates after and 1 indicates before.</returns>
	[ClientCallableProperty(SetProperty = false, RESTfulPropertyType = typeof(int))]
	public uint TimeMarkerPosition => Convert.ToUInt16(GetLocaleInfo(4101));

	/// <summary>Gets the collection of languages used in a server farm. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguageCollection" /> object that represents the languages.</returns>
	public SPLanguageCollection InstalledLanguages => SPLanguageSettings.GetInstalledLanguages(m_web.Request, m_web.Url, m_web.Site.CompatibilityLevel, (uint)CultureInfo.CurrentUICulture.LCID);

	/// <summary>Gets the collection of language packs that are installed on the server.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguageCollection" /> object that represents the installed language packs.</returns>
	[Obsolete("Use SPLanguageSettings::GetGlobalInstalledLanguages instead")]
	[SubsetCallableIncludeObsoleteMember]
	public static SPLanguageCollection GlobalInstalledLanguages => SPLanguageSettings.GetGlobalInstalledLanguages(SPUtility.ContextCompatibilityLevel);

	/// <summary>Gets the language in which Windows SharePoint Services 2.0 was originally installed. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguage" /> object that represents the language.</returns>
	public static SPLanguage GlobalServerLanguage
	{
		get
		{
			using SPRequestAny sPRequestAny = SPFarm.RequestAny;
			return GetServerLanguage(sPRequestAny.Request, null, 0u);
		}
	}

	/// <summary>Gets the time zones that are recognized on the server that is running Windows SharePoint Services 2.0. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPTimeZoneCollection" /> object that represents the time zones that are recognized on the Windows SharePoint Services 2.0 server. This list of time zones is different from the Windows Server time zones.</returns>
	public static SPTimeZoneCollection GlobalTimeZones
	{
		get
		{
			object[,] regionalOptions;
			using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
			{
				regionalOptions = GetRegionalOptions(sPRequestAny.Request, null, SPRegionalSettingsType.TimeZones, 0u);
			}
			return new SPTimeZoneCollection(regionalOptions);
		}
	}

	/// <summary>Gets the language that is used on the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLanguage" /> object that represents the language.</returns>
	public SPLanguage ServerLanguage => GetServerLanguage(m_web.Request, m_web.Url, m_web.Language);

	/// <summary>Gets the collection of time zones used in a server farm. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPTimeZoneCollection" /> object that represents the time zones.</returns>
	[ClientCallableProperty]
	public SPTimeZoneCollection TimeZones
	{
		get
		{
			object[,] regionalOptions = GetRegionalOptions(m_web, SPRegionalSettingsType.TimeZones, 0u);
			return new SPTimeZoneCollection(regionalOptions);
		}
	}

	/// <summary>Gets the collection of locales used in a server farm. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPLocaleCollection" /> object that represents the locales.</returns>
	public SPLocaleCollection Locales
	{
		get
		{
			object[,] regionalOptions = GetRegionalOptions(m_web, SPRegionalSettingsType.Locales, 0u);
			return new SPLocaleCollection(regionalOptions);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the Web site locale uses a right-to-left language.  </summary>
	/// <returns>true if the Web site locale uses a right-to-left language; otherwise, false.</returns>
	[ClientCallableProperty]
	public bool IsRightToLeft
	{
		get
		{
			InitLanguageAttributes();
			return m_bIsRTL;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the Web site user interface (UI) uses a right-to-left language. </summary>
	/// <returns>true if the Web site UI uses a right-to-left language; otherwise, false.</returns>
	[ClientCallableProperty]
	public bool IsUIRightToLeft
	{
		get
		{
			InitLanguageAttributes();
			return m_bIsUIRTL;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the Web site locale is an East Asian locale.   </summary>
	/// <returns>true if the Web site locale is an East Asian locale; otherwise, false.</returns>
	[ClientCallableProperty]
	public bool IsEastAsia
	{
		get
		{
			InitLanguageAttributes();
			return m_bIsEastAsia;
		}
	}

	internal bool IsDirty
	{
		get
		{
			if (!m_bIsDirty)
			{
				if (m_TimeZone != null)
				{
					return m_TimeZone.ID != m_nTimeZoneID;
				}
				return false;
			}
			return true;
		}
		set
		{
			m_bIsDirty = value;
			if (!value && m_TimeZone != null)
			{
				m_nTimeZoneID = m_TimeZone.ID;
			}
		}
	}

	internal bool IsUserRegionalSetting
	{
		get
		{
			return m_bIsUserRegionalSetting;
		}
		set
		{
			m_bIsUserRegionalSetting = value;
		}
	}

	internal SPRegionalSettings(SPWeb web, int lcid, ushort nTimeZoneID, bool bTime24, short nCalType, short nAdjHijriDays, short nCollation, uint lcidCollation, short nAltCalType, bool nShowWeeks, short nFirstWeekOfYear, uint nFirstDayOfWeek, short nWorkDays, short nWorkDayStartHour, short nWorkDayEndHour, bool bIsUserRegionalSetting)
	{
		m_web = web;
		m_lcid = lcid;
		m_nTimeZoneID = nTimeZoneID;
		m_bTime24 = bTime24;
		m_nCalendarType = nCalType;
		m_nAdjustHijriDays = nAdjHijriDays;
		m_nCollation = nCollation;
		m_lcidCollation = lcidCollation;
		m_nAltCalendarType = nAltCalType;
		m_bShowWeeks = nShowWeeks;
		m_nFirstWeekOfYear = nFirstWeekOfYear;
		m_nFirstDayOfWeek = nFirstDayOfWeek;
		m_nWorkDays = nWorkDays;
		m_nWorkDayStartHour = nWorkDayStartHour;
		m_nWorkDayEndHour = nWorkDayEndHour;
		m_bIsUserRegionalSetting = bIsUserRegionalSetting;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> class for the specified Web site.</summary>
	/// <param name="web">An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site from which to retrieve regional settings.</param>
	public SPRegionalSettings(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException();
		}
		m_web = web;
		m_lcid = (int)web.RegionalSettings.LocaleId;
		m_nTimeZoneID = web.RegionalSettings.TimeZone.ID;
		m_bTime24 = web.RegionalSettings.Time24;
		m_nCalendarType = web.RegionalSettings.CalendarType;
		m_nAdjustHijriDays = web.RegionalSettings.AdjustHijriDays;
		m_nCollation = web.RegionalSettings.Collation;
		m_lcidCollation = web.RegionalSettings.CollationLCID;
		m_nAltCalendarType = web.RegionalSettings.AlternateCalendarType;
		m_bShowWeeks = web.RegionalSettings.ShowWeeks;
		m_nFirstWeekOfYear = web.RegionalSettings.FirstWeekOfYear;
		m_nFirstDayOfWeek = web.RegionalSettings.FirstDayOfWeek;
		m_nWorkDays = web.RegionalSettings.WorkDays;
		m_nWorkDayStartHour = web.RegionalSettings.WorkDayStartHour;
		m_nWorkDayEndHour = web.RegionalSettings.WorkDayEndHour;
		m_bIsDirty = true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> class based on the specified Web site.</summary>
	/// <param name="web"></param>
	/// <param name="bIsUserRegionalSetting">true to specify that the regional settings pertain to a user; otherwise, false to specify that the regional settings pertain to a Web site. </param>
	public SPRegionalSettings(SPWeb web, bool bIsUserRegionalSetting)
		: this(web)
	{
		m_bIsUserRegionalSetting = bIsUserRegionalSetting;
	}

	[ClientCallable]
	internal void Update()
	{
		m_web.Update();
	}

	internal void SetCollationLCID(uint lcidCollation)
	{
		m_lcidCollation = lcidCollation;
	}

	private string GetLocaleInfo(ushort LCType)
	{
		if (m_LocaleInfoObj == null)
		{
			m_LocaleInfoObj = (object[,])m_web.Request.ListRegionalOptions(3u, 50u, m_web.Site.CompatibilityLevel, m_web.Url);
		}
		int length = m_LocaleInfoObj.GetLength(1);
		int num = 0;
		for (int i = 0; i < length; i++)
		{
			if (Convert.ToUInt16(m_LocaleInfoObj[0, i], CultureInfo.InvariantCulture) == LCType)
			{
				num = i;
				break;
			}
		}
		return (string)m_LocaleInfoObj[1, num];
	}

	internal object[,] GetCurrencyList()
	{
		return (object[,])m_web.Request.ListRegionalOptions(4u, 0u, m_web.Site.CompatibilityLevel, m_web.Url);
	}

	internal static SPLanguage GetServerLanguage(SPRequest req, string url, uint language)
	{
		SPLanguage sPLanguage = s_serverLanguageCache[language];
		if (sPLanguage == null)
		{
			object[,] array = (object[,])req.ListRegionalOptions(2u, 3u, 15, url);
			int lcid = Convert.ToInt32(array[0, 0], CultureInfo.InvariantCulture);
			string name = Convert.ToString(array[1, 0], CultureInfo.InvariantCulture);
			string pbstrLanguageTag = null;
			req.GetLanguageTag((uint)lcid, out pbstrLanguageTag);
			sPLanguage = new SPLanguage(lcid, name, pbstrLanguageTag);
			s_serverLanguageCache[language] = sPLanguage;
		}
		return sPLanguage;
	}

	/// <summary>Returns the default collation used on the site based on the specified locale identifier (LCID). </summary>
	/// <returns>A 32-bit integer that represents the collation.</returns>
	/// <param name="lcid"></param>
	public int GetDefaultCollation(int lcid)
	{
		object[,] regionalOptions = GetRegionalOptions(m_web, SPRegionalSettingsType.Collations, (uint)lcid);
		return Convert.ToInt32(regionalOptions[0, 0], CultureInfo.InvariantCulture);
	}

	/// <summary>Returns a Boolean value that specifies whether the 24-hour time format is the default format for representing time on the site. </summary>
	/// <returns>true if the 24-hour time format is the default format; otherwise, false.</returns>
	/// <param name="lcid"></param>
	public bool GetDefaultTime24(uint lcid)
	{
		m_web.Request.GetLanguageAttributes(lcid, out var plValue);
		if ((plValue & 1) == 0)
		{
			return false;
		}
		return true;
	}

	internal static bool GetDefaultTime24Static(uint lcid)
	{
		int plValue;
		using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
		{
			sPRequestAny.Request.GetLanguageAttributes(lcid, out plValue);
		}
		if ((plValue & 1) == 0)
		{
			return false;
		}
		return true;
	}

	/// <summary>Returns the default calendar type for the specified locale ID.  </summary>
	/// <returns>A 32-bit integer that indicates the default calendar type for the specified locale ID.</returns>
	/// <param name="localeId">A 32-bit integer that specifies the locale ID.  </param>
	public int GetDefaultCalendarType(int localeId)
	{
		object[,] regionalOptions = GetRegionalOptions(m_web, SPRegionalSettingsType.CalendarType, (uint)localeId);
		return Convert.ToInt32(regionalOptions[0, 0], CultureInfo.InvariantCulture);
	}

	public static ushort GetTimeZoneIDByKeyName(string keyName)
	{
		if (s_timeZoneConversionCache == null)
		{
			using (s_tzKeyNameLock.AcquireWriterLock())
			{
				if (s_timeZoneConversionCache == null)
				{
					SPTimeZoneCollection globalTimeZones = GlobalTimeZones;
					Dictionary<string, ushort> dictionary = new Dictionary<string, ushort>(globalTimeZones.Count);
					foreach (SPTimeZone item in globalTimeZones)
					{
						if (!string.IsNullOrEmpty(item.KeyName))
						{
							dictionary[item.KeyName] = item.ID;
						}
					}
					s_timeZoneConversionCache = dictionary;
				}
			}
		}
		return s_timeZoneConversionCache[keyName];
	}

	/// <summary>Returns the ID of the time zone used on the site based on the specified time zone settings. </summary>
	/// <returns>An unsigned 16-bit integer ID that specifies the time zone.</returns>
	/// <param name="tzi"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.Struct)]
	public ushort GetTimeZoneID(SPTimeZoneInformation tzi)
	{
		int[] array = new int[3];
		ushort[] array2 = new ushort[8];
		ushort[] array3 = new ushort[8];
		array[0] = tzi.Bias;
		array[1] = tzi.StandardBias;
		array[2] = tzi.DaylightBias;
		array2[0] = tzi.StandardDate.Year;
		array2[1] = tzi.StandardDate.Month;
		array2[2] = tzi.StandardDate.DayOfWeek;
		array2[3] = tzi.StandardDate.Day;
		array2[4] = tzi.StandardDate.Hour;
		array2[5] = tzi.StandardDate.Minute;
		array2[6] = tzi.StandardDate.Second;
		array2[7] = tzi.StandardDate.Milliseconds;
		array3[0] = tzi.DaylightDate.Year;
		array3[1] = tzi.DaylightDate.Month;
		array3[2] = tzi.DaylightDate.DayOfWeek;
		array3[3] = tzi.DaylightDate.Day;
		array3[4] = tzi.DaylightDate.Hour;
		array3[5] = tzi.DaylightDate.Minute;
		array3[6] = tzi.DaylightDate.Second;
		array3[7] = tzi.DaylightDate.Milliseconds;
		ushort pwTimeZoneID = ushort.MaxValue;
		object pvarBias = array;
		object pvarStandardDate = array2;
		object pvarDaylightDate = array3;
		string pbstrDescription = null;
		m_web.Request.GetTimeZoneInfo((int)m_web.Language, ref pwTimeZoneID, ref pvarBias, ref pvarStandardDate, ref pvarDaylightDate, out pbstrDescription, out pbstrDescription);
		return pwTimeZoneID;
	}

	internal static object[,] GetLocaleInfo(SPWeb web)
	{
		return GetRegionalOptions(web, SPRegionalSettingsType.Locales, 50u);
	}

	private int GetLanguageAttributes(uint lcid)
	{
		m_web.Request.GetLanguageAttributes(lcid, out var plValue);
		return plValue;
	}

	private void InitLanguageAttributes()
	{
		if (!m_bLangAttribsInited)
		{
			m_nLangAttributes = GetLanguageAttributes((uint)m_web.Locale.LCID);
			m_bIsRTL = (((m_nLangAttributes & 2) != 0) ? true : false);
			m_bIsEastAsia = (((m_nLangAttributes & 4) != 0) ? true : false);
			m_nUILangAttributes = ((m_web.Language == (uint)m_web.Locale.LCID) ? m_nLangAttributes : GetLanguageAttributes(m_web.Language));
			m_bIsUIRTL = (((m_nUILangAttributes & 2) != 0) ? true : false);
			m_bLangAttribsInited = true;
		}
	}

	private static object[,] GetRegionalOptions(SPWeb web, SPRegionalSettingsType dwType, uint dwOption)
	{
		return (object[,])web.Request.ListRegionalOptions((uint)dwType, dwOption, web.Site.CompatibilityLevel, web.Url);
	}

	internal static object[,] GetRegionalOptions(SPRequest req, string url, SPRegionalSettingsType dwType, uint dwOption)
	{
		return (object[,])req.ListRegionalOptions((uint)dwType, dwOption, 0, url);
	}

	/// <summary>Returns a Boolean value that indicates whether the locale ID represents a right-to-left language.</summary>
	/// <returns>true if the locale ID represents a right-to-left language; otherwise, false.</returns>
	/// <param name="LocaleId">A 32-bit integer that specifies the locale ID.</param>
	public static bool IsRightToLeftLocale(int LocaleId)
	{
		if (LocaleId != 1025)
		{
			return LocaleId == 1037;
		}
		return true;
	}
}
