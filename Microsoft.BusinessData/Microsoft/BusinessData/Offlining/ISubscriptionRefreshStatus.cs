using System;

namespace Microsoft.BusinessData.Offlining;

/// <summary>Represents an interface that defines the subscription refresh status.</summary>
public interface ISubscriptionRefreshStatus
{
	/// <summary>Determines whether this is a high-priority subscription.</summary>
	/// <returns>true if high priority; otherwise, false.</returns>
	bool HighPriority { get; }

	/// <summary>Gets the refresh status of the subscription.</summary>
	/// <returns>The refresh status of the subscription.</returns>
	RefreshStatus RefreshStatus { get; }

	/// <summary>Indicates when the subscription refresh ended.</summary>
	/// <returns>A value that indicates the ending time of the last refresh.</returns>
	DateTime? LastRefreshed { get; }
}
