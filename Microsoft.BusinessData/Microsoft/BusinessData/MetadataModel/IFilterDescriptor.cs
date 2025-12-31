using System;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Describes the metadata of a filter.</summary>
public interface IFilterDescriptor : IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the type of the filter.</summary>
	/// <returns>The type of the filter.</returns>
	Type FilterType { get; }

	/// <summary>Retrieves the type of the filter implementation.</summary>
	/// <returns>The type of the filter implementation.</returns>
	FilterType Type { get; }

	/// <summary>Retrieves the Field object in the view that is affected by the result of this filter, described by dot path notation.</summary>
	/// <returns>The field affected by the result of the filter.</returns>
	string FilterField { get; }

	/// <summary>Returns the method that has this filter.</summary>
	/// <returns>The method that has this filter.</returns>
	IMethod GetMethod();

	/// <summary>Retrieves the type descriptors associated with this filter.</summary>
	/// <returns>The type descriptors associated with the filter.</returns>
	ITypeDescriptorCollection GetTypeDescriptors();
}
