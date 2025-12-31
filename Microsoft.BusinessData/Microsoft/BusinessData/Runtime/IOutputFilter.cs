using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a filter that holds additional values post method execution.</summary>
public interface IOutputFilter : IFilter
{
	/// <summary>Gets the output type descriptor.</summary>
	/// <returns>The output type descriptor.</returns>
	ITypeDescriptor OutputTypeDescriptor { get; }

	/// <summary>Gets the value of the output filter.</summary>
	/// <returns>The value of the output filter.</returns>
	object Value { get; }
}
