using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an interface to handle the proxy generation.</summary>
public interface ISystemProxyGenerator
{
	/// <summary>Generates the proxy assembly for the given external system, with its given properties. </summary>
	/// <returns>Pair element either contains the proxy as a byte array or the assembly object.</returns>
	/// <param name="lobSystemStruct">The given external system.</param>
	/// <param name="lobSystemProperties">The given external system properties.</param>
	ProxyGenerationResult GenerateProxyAssembly(ILobSystemStruct lobSystemStruct, INamedPropertyDictionary lobSystemProperties);
}
