namespace Microsoft.BusinessData.Offlining;

/// <summary>Defines properties that handle item processing.</summary>
public interface IProgressSummary
{
	/// <summary>Retrieves the total number of items to process.</summary>
	/// <returns>The total number of items to process.</returns>
	int Total { get; }

	/// <summary>Retrieves the number of items that are pending processing.</summary>
	/// <returns>The number of pending items.</returns>
	int Pending { get; }

	/// <summary>Retrieves the number of items that failed processing.</summary>
	/// <returns>The number of items that failed processing.</returns>
	int Failed { get; }
}
