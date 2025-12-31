using System;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Infrastructure;

/// <summary>Provides a way to create custom type reflectors to decipher the value contained by a TypeDescriptor object in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ITypeReflector
{
	/// <summary>Creates an instance of a Type corresponding to the TypeDescriptor object for the specified method instance.</summary>
	/// <returns>An instance of a Type.</returns>
	/// <param name="typeDescriptor">A TypeDescriptor object that represents the recursive structure describing the Type to be created.</param>
	/// <param name="methodInstance">A MethodInstance object for which this Type is being created.</param>
	object Instantiate(TypeDescriptor typeDescriptor, MethodInstance methodInstance);

	object Instantiate(TypeDescriptor collectionTypeDescriptor, int size, MethodInstance methodInstance);

	/// <summary>Returns the instance that is extracted according to the SubType that corresponds to the specified TypeDescriptor object.</summary>
	/// <returns>An object representing the instance extracted from the TypeDescriptor object.</returns>
	/// <param name="typeDescriptor">A TypeDescriptor object that is not the root object that defines what part of the instance to extract from the root TypeDescriptor object.</param>
	/// <param name="instanceRootTypeDescriptor">The root TypeDescriptor object that describes the instance.</param>
	/// <param name="instance">An instance of a Type object that corresponds to the root TypeDescriptor object of the TypeDescriptor instance that is passed in.</param>
	object Get(TypeDescriptor typeDescriptor, TypeDescriptor instanceRootTypeDescriptor, object instance);

	object Get(TypeDescriptor collectionTypeDescriptor, TypeDescriptor instanceRootTypeDescriptor, object instance, int index);

	/// <summary>Sets the value of the specified TypeDescriptor object in the root TypeDescriptor object.</summary>
	/// <param name="typeDescriptor">A TypeDescriptor object that is not the root TypeDescriptor object that defines the subtype to be set.</param>
	/// <param name="instanceRootTypeDescriptor">The root TypeDescriptor object that describes the instance.</param>
	/// <param name="instance">An instance of a Type corresponding to the root TypeDescriptor object of the TypeDescriptor object that is passed in.</param>
	/// <param name="value">An instance of a Type corresponding to the TypeDescriptor object that is passed in.</param>
	void Set(TypeDescriptor typeDescriptor, TypeDescriptor instanceRootTypeDescriptor, ref object instance, object value);

	void Set(TypeDescriptor typeDescriptor, TypeDescriptor instanceRootTypeDescriptor, ref object instance, object value, int index);

	/// <summary>Returns the actual .NET Type of the TypeDescriptor object.</summary>
	/// <returns>A .NET Type.</returns>
	/// <param name="typeDescriptor">A TypeDescriptor object.</param>
	Type GetDotNetType(TypeDescriptor typeDescriptor);

	/// <summary>Provides the actual abstract type name resolution used by the GetDotNetType method.</summary>
	/// <returns>The .NET type name.</returns>
	/// <param name="abstractTypeName">The abstract type name.</param>
	Type ResolveDotNetType(string abstractTypeName);
}
