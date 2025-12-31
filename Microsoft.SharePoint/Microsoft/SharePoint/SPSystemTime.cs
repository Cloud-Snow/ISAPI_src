namespace Microsoft.SharePoint;

/// <summary>Provides properties used to define system date and time values. </summary>
public struct SPSystemTime
{
	private ushort m_iYear;

	private ushort m_iMonth;

	private ushort m_iDayOfWeek;

	private ushort m_iDay;

	private ushort m_iHour;

	private ushort m_iMinute;

	private ushort m_iSecond;

	private ushort m_iMilliseconds;

	/// <summary>Gets or sets the year.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the year.</returns>
	public ushort Year
	{
		get
		{
			return m_iYear;
		}
		set
		{
			m_iYear = value;
		}
	}

	/// <summary>Gets or sets the month.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the month.</returns>
	public ushort Month
	{
		get
		{
			return m_iMonth;
		}
		set
		{
			m_iMonth = value;
		}
	}

	/// <summary>Gets or sets the day of the week.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the day of the week.</returns>
	public ushort DayOfWeek
	{
		get
		{
			return m_iDayOfWeek;
		}
		set
		{
			m_iDayOfWeek = value;
		}
	}

	/// <summary>Gets or sets the day.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the day.</returns>
	public ushort Day
	{
		get
		{
			return m_iDay;
		}
		set
		{
			m_iDay = value;
		}
	}

	/// <summary>Gets or sets the hour.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the hour.</returns>
	public ushort Hour
	{
		get
		{
			return m_iHour;
		}
		set
		{
			m_iHour = value;
		}
	}

	/// <summary>Gets or sets the minute.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the minute.</returns>
	public ushort Minute
	{
		get
		{
			return m_iMinute;
		}
		set
		{
			m_iMinute = value;
		}
	}

	/// <summary>Gets or sets the second.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the second.</returns>
	public ushort Second
	{
		get
		{
			return m_iSecond;
		}
		set
		{
			m_iSecond = value;
		}
	}

	/// <summary>Gets or sets the milliseconds.</summary>
	/// <returns>An unsigned 16-bit integer that specifies the milliseconds.</returns>
	public ushort Milliseconds
	{
		get
		{
			return m_iMilliseconds;
		}
		set
		{
			m_iMilliseconds = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPSystemTime" /> structure.</summary>
	/// <param name="iYear">An unsigned 16-bit integer that specifies the year.</param>
	/// <param name="iMonth">An unsigned 16-bit integer that specifies the month.</param>
	/// <param name="iDayOfWeek">An unsigned 16-bit integer that specifies the day of the week.</param>
	/// <param name="iDay">An unsigned 16-bit integer that specifies the day.</param>
	/// <param name="iHour">An unsigned 16-bit integer that specifies the hour.</param>
	/// <param name="iMinute">An unsigned 16-bit integer that specifies the minute.</param>
	/// <param name="iSecond">An unsigned 16-bit integer that specifies the second.</param>
	/// <param name="iMilliseconds">An unsigned 16-bit integer that specifies the milliseconds.</param>
	public SPSystemTime(ushort iYear, ushort iMonth, ushort iDayOfWeek, ushort iDay, ushort iHour, ushort iMinute, ushort iSecond, ushort iMilliseconds)
	{
		m_iYear = iYear;
		m_iMonth = iMonth;
		m_iDayOfWeek = iDayOfWeek;
		m_iDay = iDay;
		m_iHour = iHour;
		m_iMinute = iMinute;
		m_iSecond = iSecond;
		m_iMilliseconds = iMilliseconds;
	}
}
