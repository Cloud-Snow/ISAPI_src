using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines methods and properties that handle a method instance on an entity.</summary>
public interface IMethodInstance : IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the type of the method instance.</summary>
	/// <returns>The type of the method instance.</returns>
	MethodInstanceType MethodInstanceType { get; }

	/// <summary>Determines whether the method instance has a return type descriptor.</summary>
	/// <returns>true if it has a return type descriptor; otherwise, false.</returns>
	bool HasReturnTypeDescriptor { get; }

	/// <summary>Determines whether this method instance is the default instance. </summary>
	/// <returns>true if it is the default; otherwise, false.</returns>
	bool IsDefault { get; }

	/// <summary>Gets the method that this instance belongs to.</summary>
	/// <returns>The method this instance belongs to.</returns>
	IMethod GetMethod();

	/// <summary>Gets the type descriptor of this method instance.</summary>
	/// <returns>The type descriptor of this method instance.</returns>
	ITypeDescriptor GetReturnTypeDescriptor();

	/// <summary>Gets the filters of this method instance.</summary>
	/// <returns>A collection of filters of the method.</returns>
	IFilterCollection GetFilters();
}
