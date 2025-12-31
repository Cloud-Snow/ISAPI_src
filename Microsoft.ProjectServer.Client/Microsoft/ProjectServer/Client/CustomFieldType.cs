namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the type for an enterprise custom field.</summary>
public enum CustomFieldType
{
	/// <summary>Value=9. Value in 1/100 dollars.</summary>
	COST = 9,
	/// <summary>Value=4. A date value. HIWORD contains days offset from 1/1/84. LOWORD contains minute off-set, ranging from 0 to 1440, from 12:00 A.M. (midnight).</summary>
	DATE = 4,
	/// <summary>Value=27. A date value; if no time is included, the default finish time is used. HIWORD contains days offset from 1/1/84. LOWORD contains minute off-set, ranging from 0 to 1440, from 12:00 A.M. (midnight).</summary>
	FINISHDATE = 27,
	/// <summary>Value=6. Value in 1/10 minutes.</summary>
	DURATION = 6,
	/// <summary>Value=17. Index into yes/no string table.</summary>
	FLAG = 17,
	/// <summary>Value=15. A number value.</summary>
	NUMBER = 15,
	/// <summary>Value=21. A string value.</summary>
	TEXT = 21
}
