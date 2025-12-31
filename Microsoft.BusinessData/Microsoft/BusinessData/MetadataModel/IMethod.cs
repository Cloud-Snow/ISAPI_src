using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Defines properties and methods that handle a method on an entity.</summary>
public interface IMethod : IMetadataObject, IMetadataStruct
{
	/// <summary>Determines whether the method is static.</summary>
	/// <returns>true if the method is static; otherwise, false.</returns>
	bool IsStatic { get; }

	/// <summary>Retrieves the name of the method on the Lob side.</summary>
	/// <returns>The name of the method on the Lob side.</returns>
	string LobName { get; }

	/// <summary>Returns the data class of this method.</summary>
	/// <returns>The data class of this method.</returns>
	IDataClass GetDataClass();

	/// <summary>Returns the method instances of this method.</summary>
	/// <returns>A collection of method instances.</returns>
	INamedMethodInstanceDictionary GetMethodInstances();

	/// <summary>Returns the parameters of this method.</summary>
	/// <returns>A collection of parameters of the method.</returns>
	IParameterCollection GetParameters();

	/// <summary>Returns the filter descriptors of this method.</summary>
	/// <returns>A collection of filter descriptors.</returns>
	IFilterDescriptorCollection GetFilterDescriptors();

	/// <summary>Returns the system filter descriptors of this method.</summary>
	/// <returns>A collection of filter descriptors.</returns>
	IFilterDescriptorCollection GetSystemFilterDescriptors();

	/// <summary>Returns the filters for this method for the given method instance.</summary>
	/// <returns>A collection of filters.</returns>
	/// <param name="methodInstance">The method instance.</param>
	IFilterCollection GetFilters(IMethodInstance methodInstance);

	/// <summary>Creates default values of the parameters for the given method instance.</summary>
	/// <returns>The object array containing parameters.</returns>
	/// <param name="methodInstance">The method instance.</param>
	object[] CreateDefaultParameterInstances(IMethodInstance methodInstance);
}
