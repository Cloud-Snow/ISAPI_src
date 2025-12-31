using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines a data type that is used as a parameter on methods.</summary>
public interface ITypeDescriptor : IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the name of the type.</summary>
	/// <returns>The name of the type.</returns>
	string TypeName { get; }

	/// <summary>Retrieves the interpreted type name.</summary>
	/// <returns>A string that contains the interpreted type name.</returns>
	string InterpretedTypeName { get; }

	/// <summary>Determines whether the described type is a collection.</summary>
	/// <returns>true if the type is a collection; otherwise, false.</returns>
	bool IsCollection { get; }

	/// <summary>Determines whether this type descriptor or one of its children defines an identifier.</summary>
	/// <returns>true if the type descriptor or one of its children defines an identifier; otherwise, false.</returns>
	bool ContainsIdentifier { get; }

	/// <summary>Determines whether this type descriptor or one of its children contains a filter descriptor.</summary>
	/// <returns>true if the type descriptor or one of its children contains a filter descriptor; otherwise, false.</returns>
	bool ContainsFilterDescriptor { get; }

	/// <summary>Determines whether this type descriptor object has an identifier set.</summary>
	/// <returns>true if the type descriptor object has an identifier set; otherwise, false.</returns>
	bool IsIdentifierSet { get; }

	/// <summary>Determines whether this type descriptor object has an association set.</summary>
	/// <returns>true if this type descriptor has an association set; otherwise, false.</returns>
	bool IsAssociationSet { get; }

	/// <summary>Determines whether this type descriptor object has a filter descriptor set.</summary>
	/// <returns>true if the type descriptor object has a filter descriptor set; otherwise, false.</returns>
	bool IsFilterDescriptorSet { get; }

	/// <summary>Retrieves the name of the field on the line-of-business (LOB) application.</summary>
	/// <returns>The name of the field on the LOB application.</returns>
	string LobName { get; }

	/// <summary>Determines whether this type descriptor object is read-only.</summary>
	/// <returns>true if the type descriptor object is read-only; otherwise, false.</returns>
	bool IsReadOnly { get; }

	bool IsSortInput { get; }

	/// <summary>Determines whether this type descriptor or one of its children is read-only.</summary>
	/// <returns>true if this type descriptor or one of its children is read-only; otherwise, false.</returns>
	bool ContainsReadOnly { get; }

	/// <summary>Retrieves flags of this type descriptor.</summary>
	/// <returns>Flags of the type descriptor.</returns>
	TypeDescriptorFlags Flags { get; }

	/// <summary>Returns the parameter of this type descriptor.</summary>
	/// <returns>The parameter of this type descriptor.</returns>
	IParameter GetParameter();

	/// <summary>Returns the identifier of the type descriptor, if it is set.</summary>
	/// <returns>The identifier of the type descriptor.</returns>
	IIdentifier GetIdentifier();

	/// <summary>Returns the association of this type descriptor, if it is set.</summary>
	/// <returns>The association of the type descriptor.</returns>
	IAssociation GetAssociation();

	/// <summary>Retrieves the filter descriptors of this type descriptor, if any are set.</summary>
	/// <returns>The filter descriptors of the type descriptor.</returns>
	IFilterDescriptor GetFilterDescriptor();

	/// <summary>Returns the parent type descriptor, if this type descriptor object is not a top-level (root) object.</summary>
	/// <returns>The parent type descriptor.</returns>
	ITypeDescriptor GetParentTypeDescriptor();

	/// <summary>Determines whether this type descriptor is a top-level (root) object.</summary>
	/// <returns>true if the type descriptor is a root; otherwise, false.</returns>
	bool IsRoot();

	/// <summary>Determines whether this type descriptor is a leaf.</summary>
	/// <returns>true if the type descriptor is a leaf; otherwise, false.</returns>
	bool IsLeaf();

	/// <summary>Returns the child type descriptor objects.</summary>
	/// <returns>The collection of the child type descriptors.</returns>
	ITypeDescriptorCollection GetChildTypeDescriptors();

	/// <summary>Attempts to get the type descriptor, and the return value tells you if it is successful.</summary>
	/// <returns>true if the value is found; otherwise, false.</returns>
	/// <param name="forMethodInstance">The given method instance.</param>
	/// <param name="value">The returned default value.</param>
	bool TryGetDefaultValue(IMethodInstance forMethodInstance, out object value);
}
