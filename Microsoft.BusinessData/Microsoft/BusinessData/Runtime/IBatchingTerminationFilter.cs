namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines a property to control batch termination.</summary>
public interface IBatchingTerminationFilter : IOutputFilter, IFilter
{
	/// <summary>Checks to see if the batch process is terminated.</summary>
	/// <returns>true if terminated; otherwise, false.</returns>
	bool IsTerminated { get; }
}
