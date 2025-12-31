using System;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents an interface for instantiating, setting, and getting values from objects in abstract type systems.</summary>
public interface ITypeReflector
{
	/// <summary>Instantiates a type in the external system's type system as described by the provided TypeDescriptor using default values in the given scope of the MethodInstance.</summary>
	/// <returns>An instantiated type corresponding to the type descriptor for the given method instance.</returns>
	/// <param name="typeDescriptor">A recursive structure describing the type to be created.</param>
	/// <param name="methodInstance">The MethodInstance for which this type is being created.
	/// </param>
	object Instantiate(ITypeDescriptor typeDescriptor, IMethodInstance methodInstance);

	/// <summary>Instantiates a collection type in the external system's type system as described by the provided TypeDescriptor object using default values in the given the scope of the MethodInstance object.</summary>
	/// <returns>An instantiated collection that corresponds to the type descriptor for the given method instance.</returns>
	/// <param name="collectionTypeDescriptor">Recursive structure describing the collection type to be created (IList or array).</param>
	/// <param name="size">The number of empty elements in the instantiated collection.</param>
	/// <param name="methodInstance">The MethodInstance for which this type is being created.</param>
	object Instantiate(ITypeDescriptor collectionTypeDescriptor, int size, IMethodInstance methodInstance);

	/// <summary>Instantiates a type in the external system's type system as described by the provided TypeDescriptor object, using no default values.</summary>
	/// <returns>An instantiated type corresponding to the type descriptor.</returns>
	/// <param name="typeDescriptor">A recursive structure describing the type to be created.</param>
	object Instantiate(ITypeDescriptor typeDescriptor);

	/// <summary>Instantiates a collection type in the external system's type system as described by the provided TypeDescriptor object using no default values.</summary>
	/// <returns>An instantiated collection corresponding to the type descriptor.</returns>
	/// <param name="collectionTypeDescriptor">A recursive structure describing the collection type to be created (IList or array).</param>
	/// <param name="size">The number of empty elements in the instantiated collection.</param>
	object Instantiate(ITypeDescriptor collectionTypeDescriptor, int size);

	/// <summary>Extracts a portion of an instance in the external system's type system represented by the given TypeDescriptor object that represents the top level of the instance.</summary>
	/// <returns>The instance that is extracted according to the subtype that corresponds to the  type descriptor that is passed in.</returns>
	/// <param name="typeDescriptor">A type descriptor that is not at the top level that defines the part of the instance to extract.</param>
	/// <param name="instanceRootTypeDescriptor">The top-level type descriptor that describes the instance.</param>
	/// <param name="instance">An instance of a type corresponding to the top-level type descriptor for the type descriptor that is passed in.</param>
	object Get(ITypeDescriptor typeDescriptor, ITypeDescriptor instanceRootTypeDescriptor, object instance);

	/// <summary>Extracts an instance in the external system's type system specified by the given TypeDescriptor object that represents the collection instance from the specified index.</summary>
	/// <returns>The index of the specified member of the collection.</returns>
	/// <param name="collectionTypeDescriptor">A type descriptor that defines a collection; typically, this is not a top-level type descriptor.</param>
	/// <param name="instanceRootTypeDescriptor">The top-level type descriptor that describes the instance.</param>
	/// <param name="instance">An instance of a type corresponding to the top-level type descriptor for the type descriptor that is passed in.</param>
	/// <param name="index">The member of the collection to return.</param>
	object Get(ITypeDescriptor collectionTypeDescriptor, ITypeDescriptor instanceRootTypeDescriptor, object instance, int index);

	/// <summary>Sets a portion of an instance in the external system's type system represented by the given TypeDescriptor object that represents the top level of the instance.</summary>
	/// <param name="typeDescriptor">A type descriptor that defines the subtype to be set; typically, this is not a top-level type descriptor.</param>
	/// <param name="instanceRootTypeDescriptor">The top-level type descriptor that describes the instance.</param>
	/// <param name="instance">An instance of a type corresponding to the top-level type descriptor for the type descriptor that is passed in.</param>
	/// <param name="value">An instance of a type corresponding to the type descriptor that is passed in.</param>
	void Set(ITypeDescriptor typeDescriptor, ITypeDescriptor instanceRootTypeDescriptor, ref object instance, object value);

	/// <summary>Sets an instance in the external system's type system specified by the given TypeDescriptor object that represents the collection instance at the specified index.</summary>
	/// <param name="typeDescriptor">A type descriptor that defines a collection; typically, this is not a  top-level type descriptor.</param>
	/// <param name="instanceRootTypeDescriptor">The top-level type descriptor that describes the instance.</param>
	/// <param name="instance">An instance of a .NET Framework type corresponding to the top-level type descriptor for the type descriptor that is passed in.</param>
	/// <param name="value">An instance of a .NET Framework type corresponding to the type descriptor that is passed in.</param>
	/// <param name="index">The member of the collection to set.</param>
	void Set(ITypeDescriptor typeDescriptor, ITypeDescriptor instanceRootTypeDescriptor, ref object instance, object value, int index);

	/// <summary>Gets the number of items in the collection.</summary>
	/// <returns>The number of items in the collection.</returns>
	/// <param name="collectionTypeDescriptor">A type descriptor that corresponds to this collection.</param>
	/// <param name="instance">An instance of the collection.</param>
	int GetCollectionSize(ITypeDescriptor collectionTypeDescriptor, object instance);

	/// <summary>Gets the actual .NET Framework type of the TypeDescriptor object.</summary>
	/// <returns>A .NET Framework type.</returns>
	/// <param name="typeDescriptor">A type descriptor.</param>
	Type GetDotNetType(ITypeDescriptor typeDescriptor);

	/// <summary>Gets the actual abstract type name resolution used by the GetDotNetType method.</summary>
	/// <returns>A .NET Framework type.</returns>
	/// <param name="abstractTypeName">The abstract type name.</param>
	/// <param name="lobSystemStruct">The LobSystem object that contains the reference to the abstract type name.</param>
	Type ResolveDotNetType(string abstractTypeName, ILobSystemStruct lobSystemStruct);
}
