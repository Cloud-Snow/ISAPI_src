using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents the time zone setting that is implemented on a SharePoint Web site. </summary>
[ClientCallableType(Name = "TimeZone", ServerTypeId = "5519d02c-ce37-4b91-b61d-a1cefe0fc85e", FactoryType = typeof(SPObjectFactory), ObjectIdentityPropertyName = "CanonicalId", EntityKeyPropertyNames = "Id", SampleUrl = "{apiroot}/web/RegionalSettings/TimeZones({timzoneid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPTimeZone
{
	private ushort m_wID;

	private string m_keyName;

	private string m_strDisplay;

	private SPTimeZoneInformation m_tzi;

	private bool m_bInit;

	[ClientCallableProperty]
	internal int Id => ID;

	internal string CanonicalId => SPObjectFactory.GetTimeZoneCanonicalId(this);

	/// <summary>Gets or sets the ID of the time zone.</summary>
	/// <returns>A 16-bit integer that specifies the ID.</returns>
	public ushort ID
	{
		get
		{
			return m_wID;
		}
		set
		{
			m_wID = value;
			m_strDisplay = null;
			m_bInit = false;
		}
	}

	/// <summary>Gets the description for the time zone.</summary>
	/// <returns>A string that contains the description.</returns>
	[ClientCallableProperty]
	public string Description
	{
		get
		{
			if (!m_bInit && m_strDisplay == null)
			{
				EnsureTZData();
			}
			return m_strDisplay;
		}
	}

	internal string KeyName
	{
		get
		{
			EnsureTZData();
			return m_keyName;
		}
	}

	/// <summary>Gets information about the time zone.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPTimeZoneInformation" /> structure that contains information about the time zone.</returns>
	[ClientCallableProperty]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.Struct)]
	public SPTimeZoneInformation Information
	{
		get
		{
			EnsureTZData();
			return m_tzi;
		}
	}

	private SPTimeZone()
	{
	}

	internal SPTimeZone(ushort wID, string strDisplay)
	{
		m_wID = wID;
		m_strDisplay = strDisplay;
	}

	internal SPTimeZone(ushort wID)
		: this(wID, null)
	{
	}

	/// <summary>Converts the specified DateTime value from local time to Coordinated Universal Time (UTC).</summary>
	/// <returns>A System.DateTime object that contains the date converted to UTC.</returns>
	/// <param name="date">A System.DateTime object that represents the local date and time value to convert.</param>
	[ClientCallableMethod(OperationType = OperationType.Read)]
	public DateTime LocalTimeToUTC(DateTime date)
	{
		return ConvertToUTC(date, m_wID);
	}

	internal static DateTime ConvertToUTC(DateTime date, ushort tzid)
	{
		long pdate = date.Ticks;
		using SPRequestAny sPRequestAny = SPFarm.RequestAny;
		sPRequestAny.Request.TZConvertDate(ref pdate, bToLocalTime: false, tzid);
		DateTime value = new DateTime(pdate);
		return DateTime.SpecifyKind(value, DateTimeKind.Utc);
	}

	/// <summary>Converts the specified DateTime value from Coordinated Universal Time (UTC) to local time.</summary>
	/// <returns>A System.DateTime structure that contains the date and time converted to their local values.</returns>
	/// <param name="date"></param>
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[SecurityPermission(SecurityAction.Assert, UnmanagedCode = true)]
	public DateTime UTCToLocalTime(DateTime date)
	{
		long pdate = date.Ticks;
		using SPRequestAny sPRequestAny = SPFarm.RequestAny;
		sPRequestAny.Request.TZConvertDate(ref pdate, bToLocalTime: true, m_wID);
		DateTime value = new DateTime(pdate);
		return DateTime.SpecifyKind(value, DateTimeKind.Unspecified);
	}

	protected internal void EnsureTZData()
	{
		if (m_bInit)
		{
			return;
		}
		object pvarBias = null;
		object pvarStandardDate = null;
		object pvarDaylightDate = null;
		string pbstrDescription = null;
		string pbstrKeyName = string.Empty;
		if (m_wID == ushort.MaxValue)
		{
			m_bInit = true;
			return;
		}
		ushort pwTimeZoneID = m_wID;
		using (SPRequestAny sPRequestAny = SPFarm.RequestAny)
		{
			sPRequestAny.Request.GetTimeZoneInfo(CultureInfo.CurrentUICulture.LCID, ref pwTimeZoneID, ref pvarBias, ref pvarStandardDate, ref pvarDaylightDate, out pbstrDescription, out pbstrKeyName);
		}
		int[] array = (int[])pvarBias;
		ushort[] array2 = (ushort[])pvarStandardDate;
		ushort[] array3 = (ushort[])pvarDaylightDate;
		m_tzi = new SPTimeZoneInformation(array[0], new SPSystemTime(array2[0], array2[1], array2[2], array2[3], array2[4], array2[5], array2[6], array2[7]), array[1], new SPSystemTime(array3[0], array3[1], array3[2], array3[3], array3[4], array3[5], array3[6], array3[7]), array[2]);
		m_wID = pwTimeZoneID;
		m_strDisplay = pbstrDescription;
		m_keyName = pbstrKeyName;
		m_bInit = true;
	}
}
