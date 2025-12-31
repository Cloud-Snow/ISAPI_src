namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents a date value containing the year, month, and day in any local calendar.</summary>
public struct SimpleDate
{
	private int m_Year;

	private int m_Month;

	private int m_Day;

	private int m_Era;

	private int m_hashValue;

	/// <summary>Gets or sets the integer year value of the date.</summary>
	public int Year
	{
		get
		{
			return m_Year;
		}
		set
		{
			m_Year = value;
		}
	}

	/// <summary>Gets or sets the integer month value of the date.</summary>
	public int Month
	{
		get
		{
			return m_Month;
		}
		set
		{
			m_Month = value;
		}
	}

	/// <summary>Gets or sets the integer day value of the date.</summary>
	public int Day
	{
		get
		{
			return m_Day;
		}
		set
		{
			m_Day = value;
		}
	}

	/// <summary>Gets or sets the integer era value of the date.</summary>
	public int Era
	{
		get
		{
			return m_Era;
		}
		set
		{
			m_Era = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> class using the specified year, month, day and era values.</summary>
	/// <param name="year">A 32-bit integer representing a year. </param>
	/// <param name="month">A 32-bit integer representing a month.</param>
	/// <param name="day">A 32-bit integer representing a day.</param>
	/// <param name="era">A 32-bit integer representing an era.</param>
	public SimpleDate(int year, int month, int day, int era)
	{
		m_Year = year;
		m_Month = month;
		m_Day = day;
		m_Era = era;
		m_hashValue = year + month + day + era;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> class using the specified year, month and day values.</summary>
	/// <param name="year">A 32-bit integer representing a year. </param>
	/// <param name="month">A 32-bit integer representing a month.</param>
	/// <param name="day">A 32-bit integer representing a day.</param>
	public SimpleDate(int year, int month, int day)
	{
		m_Year = year;
		m_Month = month;
		m_Day = day;
		m_Era = 1;
		m_hashValue = year + month + day;
	}

	/// <summary>Returns a Boolean value indicating whether one <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> value is greater than another.</summary>
	/// <returns>true if the value of the first SimpleDate is greater than the value of the second; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator >(SimpleDate di0, SimpleDate di)
	{
		if (di0.Era <= di.Era)
		{
			if (di0.Era == di.Era)
			{
				if (di0.Year <= di.Year)
				{
					if (di0.Year == di.Year)
					{
						if (di0.Month <= di.Month)
						{
							if (di0.Month == di.Month)
							{
								return di0.Day > di.Day;
							}
							return false;
						}
						return true;
					}
					return false;
				}
				return true;
			}
			return false;
		}
		return true;
	}

	/// <summary>Returns a Boolean value indicating whether one <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> value is less than another.</summary>
	/// <returns>true if the value of the first SimpleDate is less than the value of the second; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator <(SimpleDate di0, SimpleDate di)
	{
		if (di0.Era >= di.Era)
		{
			if (di0.Era == di.Era)
			{
				if (di0.Year >= di.Year)
				{
					if (di0.Year == di.Year)
					{
						if (di0.Month >= di.Month)
						{
							if (di0.Month == di.Month)
							{
								return di0.Day < di.Day;
							}
							return false;
						}
						return true;
					}
					return false;
				}
				return true;
			}
			return false;
		}
		return true;
	}

	/// <summary>Returns a Boolean value indicating whether one <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> value is greater than or equal to another.</summary>
	/// <returns>true if the value of the first SimpleDate is greater than or equal to the value of the second; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator >=(SimpleDate di0, SimpleDate di)
	{
		return !(di0 < di);
	}

	/// <summary>Returns a Boolean value indicating whether one <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> value is less than or equal to another.</summary>
	/// <returns>true if the value of the first SimpleDate is less than or equal to the value of the second; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator <=(SimpleDate di0, SimpleDate di)
	{
		return !(di0 > di);
	}

	/// <summary>Returns a Boolean value indicating whether two <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> values are equivalent.</summary>
	/// <returns>true if the values are equivalent; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator ==(SimpleDate di0, SimpleDate di)
	{
		if (di0.Year == di.Year && di0.Month == di.Month)
		{
			return di0.Day == di.Day;
		}
		return false;
	}

	/// <summary>Returns a Boolean value indicating whether two <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> values are not equivalent.</summary>
	/// <returns>true if the values are not equivalent; otherwise, false.</returns>
	/// <param name="di0">A SimpleDate object to evaluate. </param>
	/// <param name="di">A SimpleDate object to evaluate. </param>
	public static bool operator !=(SimpleDate di0, SimpleDate di)
	{
		return !(di0 == di);
	}

	/// <summary>Returns a Boolean value indicating whether the values of the <see cref="T:Microsoft.SharePoint.Utilities.SimpleDate" /> and the specified SimpleDate object are equivalent.</summary>
	/// <returns>true if the values are equivalent; otherwise, false.</returns>
	/// <param name="o">A SimpleDate object to evaluate. </param>
	public override bool Equals(object o)
	{
		return this == (SimpleDate)o;
	}

	/// <summary>Returns the hash code for the date.</summary>
	/// <returns>A 32-bit signed integer hash code. </returns>
	public override int GetHashCode()
	{
		return m_hashValue;
	}
}
