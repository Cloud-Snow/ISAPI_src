namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the time unit of the resource rate; that is, the rate per time unit, such as dollars per hour.</summary>
public enum StandardRateFormat
{
	/// <summary>Value=1. The resource rate is per minute.</summary>
	Minute = 1,
	/// <summary>Value=2. The resource rate is per hour.</summary>
	Hour = 2,
	/// <summary>Value=3. The resource rate is per day.</summary>
	Day = 3,
	/// <summary>Value=4. The resource rate is per week.</summary>
	Week = 4,
	/// <summary>Value=5. The resource rate is per month.</summary>
	Month = 5,
	/// <summary>Value=7. The resource rate is per year.</summary>
	Year = 7,
	/// <summary>Value=8. The resource is a material; it does not have a rate per time unit.</summary>
	Material = 8
}
