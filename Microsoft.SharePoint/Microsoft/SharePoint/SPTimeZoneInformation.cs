using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Provides fields used to define a time zone.</summary>
[ClientCallableType(Name = "TimeZoneInformation", ServerTypeId = "09e18222-7e4d-488b-811d-6ef43f31d17f", ValueObject = true)]
public struct SPTimeZoneInformation
{
	private int m_iBias;

	private SPSystemTime m_stStandardDate;

	private int m_iStandardBias;

	private SPSystemTime m_stDaylightDate;

	private int m_iDaylightBias;

	/// <summary>Gets the bias in the number of minutes that the time zone differs from Coordinated Universal Time (UTC).</summary>
	/// <returns>A 32-bit integer that specifies the bias in minutes.</returns>
	[ClientCallableProperty]
	public int Bias => m_iBias;

	/// <summary>Gets the date on which standard time begins for the time zone.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPSystemTime" /> object that represents the date.</returns>
	public SPSystemTime StandardDate => m_stStandardDate;

	/// <summary>Gets the bias in the number of minutes that standard time for the time zone differs from coordinated universal time (UTC).</summary>
	/// <returns>A 32-bit integer that specifies the bias in minutes.</returns>
	[ClientCallableProperty]
	public int StandardBias => m_iStandardBias;

	/// <summary>Gets the date on which daylight time begins for the time zone.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPSystemTime" /> object that represents the date.</returns>
	public SPSystemTime DaylightDate => m_stDaylightDate;

	/// <summary>Gets the bias in the number of minutes that daylight time for the time zone differs from Coordinated Universal Time (UTC).</summary>
	/// <returns>A 32-bit integer that specifies the bias in minutes.</returns>
	[ClientCallableProperty]
	public int DaylightBias => m_iDaylightBias;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPTimeZoneInformation" /> structure.</summary>
	/// <param name="iBias">A 32-bit integer that specifies the bias in the number of minutes that the time zone differs from Coordinated Universal Time (UTC).</param>
	/// <param name="stStandardDate">A <see cref="T:Microsoft.SharePoint.SPSystemTime" /> structure that contains the date on which standard time begins for the time zone.</param>
	/// <param name="iStandardBias">A 32-bit integer that specifies the bias in the number of minutes that standard time for the time zone differs from UTC</param>
	/// <param name="stDaylightDate">A <see cref="T:Microsoft.SharePoint.SPSystemTime" /> structure that contains the date on which daylight time begins for the time zone.</param>
	/// <param name="iDaylightBias">A 32-bit integer that specifies the bias in the number of minutes that dayllight time for the time zone differs from UTC.</param>
	public SPTimeZoneInformation(int iBias, SPSystemTime stStandardDate, int iStandardBias, SPSystemTime stDaylightDate, int iDaylightBias)
	{
		m_iBias = iBias;
		m_stStandardDate = stStandardDate;
		m_iStandardBias = iStandardBias;
		m_stDaylightDate = stDaylightDate;
		m_iDaylightBias = iDaylightBias;
	}
}
