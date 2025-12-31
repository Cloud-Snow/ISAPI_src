namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Defines properties that retrieve information on the secure store provider.</summary>
public interface ISecureStoreProviderInformation
{
	/// <summary>Gets the assembly name of the provider.</summary>
	/// <returns>The assembly name of the provider.</returns>
	string AssemblyName { get; }

	/// <summary>Gets the version information.</summary>
	/// <returns>The version information.</returns>
	string Version { get; }

	/// <summary>Gets the vendor information.</summary>
	/// <returns>The vendor information.</returns>
	string Vendor { get; }
}
