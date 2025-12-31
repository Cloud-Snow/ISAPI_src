using System.Collections.Generic;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an interface that allows the user to extract the proxy assembly and its dependent assembly bytes from the external system store.</summary>
public interface ISystemProxyAssemblyManager
{
	byte[] RetreiveAssemblyBytes(byte[] storedBytes, out IList<byte[]> dependentAssemblies);
}
