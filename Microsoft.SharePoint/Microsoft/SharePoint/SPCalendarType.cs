using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the calendar type. </summary>
[ClientCallableType(Name = "CalendarType", ServerTypeId = "{CD94D520-94F8-4bed-84A2-EA49EEDA9B93}")]
[SubsetCallableType]
public enum SPCalendarType
{
	/// <summary>No type specified. Value=0.</summary>
	None = 0,
	/// <summary>Gregorian. Value=1.</summary>
	Gregorian = 1,
	/// <summary>Japanese Emperor Era. Value=3.</summary>
	Japan = 3,
	/// <summary>Taiwan Era. Value=4.</summary>
	Taiwan = 4,
	/// <summary>Korean Tangun Era. Value=5.</summary>
	Korea = 5,
	/// <summary>Hijri (Arabic lunar). Value=6.</summary>
	Hijri = 6,
	/// <summary>Thai. Value=7.</summary>
	Thai = 7,
	/// <summary>Hebrew (lunar). Value=8.</summary>
	Hebrew = 8,
	/// <summary>Gregorian Middle East French. Value=9.</summary>
	GregorianMEFrench = 9,
	/// <summary>Gregorian Arabic. Value=10.</summary>
	GregorianArabic = 10,
	/// <summary>Gregorian transliterated English. Value=11.</summary>
	GregorianXLITEnglish = 11,
	/// <summary>Gregorian transliterated French. Value=12.</summary>
	GregorianXLITFrench = 12,
	/// <summary>Korean and Japanese lunar. Value=14.</summary>
	KoreaJapanLunar = 14,
	/// <summary>Chinese lunar. Value=15.</summary>
	ChineseLunar = 15,
	/// <summary>Saka Era. Value=16.</summary>
	SakaEra = 16,
	UmAlQura = 23
}
