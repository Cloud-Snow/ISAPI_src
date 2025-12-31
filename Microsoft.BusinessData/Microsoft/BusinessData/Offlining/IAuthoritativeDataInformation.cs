using System;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines properties that handle authoritative data.</summary>
public interface IAuthoritativeDataInformation
{
	/// <summary>Indicates whether the authoritative data is fresh, stale, obsolete, or invalid.</summary>
	/// <returns>The status of the authoritative data.</returns>
	AuthoritativeDataStatus Status { get; }

	/// <summary>Retrieves the number of refresh retry attempts.</summary>
	/// <returns>The refresh retry count.</returns>
	int RetryCount { get; }

	/// <summary>Retrieves the timestamp that reflects the last time the authoritative fields were refreshed from the back-end. </summary>
	/// <returns>The timestamp of the last refresh of the authoritative fields.</returns>
	DateTime LastRefreshed { get; }

	/// <summary>Retrieves the time at which the next refresh will be made.</summary>
	/// <returns>The time of the next refresh.</returns>
	DateTime ExpireAfter { get; }

	/// <summary>Retrieves the exception information for the last refresh attempt if it failed. </summary>
	/// <returns>The exception information for the last refresh attempt. If the last refresh attempt succeeded, the exception information is null.</returns>
	Exception LastException { get; }
}
