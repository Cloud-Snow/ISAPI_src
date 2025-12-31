using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the in, in-out, out, and return parameters of each method.</summary>
public interface IParameter : IMetadataObject, IMetadataStruct
{
	/// <summary>Gets the direction of the parameter.</summary>
	/// <returns>The direction of the parameter.</returns>
	DirectionType Direction { get; }

	/// <summary>Gets the ordinal number of the parameter in the method signature.</summary>
	/// <returns>The ordinal number of the parameter.</returns>
	byte OrdinalNumber { get; }

	/// <summary>Gets the TypeReflector object of the TypeDescriptor object.</summary>
	/// <returns>The TypeReflector object.</returns>
	ITypeReflector TypeReflector { get; }

	/// <summary>Gets the method that this object is a parameter of.</summary>
	/// <returns>The method that this object is a parameter of.</returns>
	IMethod GetMethod();

	/// <summary>Gets the top-level (root) type descriptor object.</summary>
	/// <returns>The root type descriptor object.</returns>
	ITypeDescriptor GetRootTypeDescriptor();

	/// <summary>Creates an instance of this parameter with the default value associated with the specified method instance by using the TypeReflector object associated with the parameter.</summary>
	/// <returns>An instance of the parameter.</returns>
	/// <param name="forMethodInstance">The MethodInstance object.
	/// </param>
	object CreateDefaultInstance(IMethodInstance forMethodInstance);
}
