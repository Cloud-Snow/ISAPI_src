using System.Collections.ObjectModel;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Extends the <see cref="T:Microsoft.BusinessData.Infrastructure.SecureStore.ISecureStoreProvider" /> interface by adding the target application information.</summary>
public interface ISecureStoreProviderExtended : ISecureStoreProvider, IConnectionSettingsProvider
{
	/// <summary>Gets a list of target applications.</summary>
	/// <returns>A list of target applications.</returns>
	ReadOnlyCollection<ITargetApplicationDefinition> GetTargetApplications();

	/// <summary>Retrieves a single target application definition.</summary>
	/// <returns>The metadata (information) about the specified target application. </returns>
	/// <param name="appId">The target application identifier.</param>
	ITargetApplicationDefinition GetTargetApplication(string appId);

	/// <summary>Retrieves the credential fields returned for the specified target application.</summary>
	/// <returns>The collection of target application fields.</returns>
	/// <param name="appId">The target application identifier.</param>
	ReadOnlyCollection<ITargetApplicationField> GetTargetApplicationFields(string appId);
}
