using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents the runtime filter.</summary>
public interface IFilter
{
	/// <summary>Gets the localized display name of this filter.</summary>
	/// <returns>The localized display name of this filter.</returns>
	string LocalizedDisplayName { get; }

	/// <summary>Gets the filter descriptor associated with this filter.</summary>
	/// <returns>The filter descriptor.</returns>
	IFilterDescriptor FilterDescriptor { get; }
}
