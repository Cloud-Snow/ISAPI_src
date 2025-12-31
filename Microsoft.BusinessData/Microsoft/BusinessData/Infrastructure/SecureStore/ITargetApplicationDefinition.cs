using System;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Defines properties that retrieve information on the target application.</summary>
public interface ITargetApplicationDefinition
{
	/// <summary>Retrieves the target application name.</summary>
	/// <returns>The target application name.</returns>
	string Name { get; }

	/// <summary>Retrieves the type of the target application.</summary>
	/// <returns>The target application type.</returns>
	TargetApplicationType Type { get; }

	/// <summary>Retrieves the friendly name of the application.</summary>
	/// <returns>The application friendly name.</returns>
	string FriendlyName { get; }

	/// <summary>Retrieves the e-mail information for the contact.</summary>
	/// <returns>The e-mail information for the contact.</returns>
	string ContactEmail { get; }

	/// <summary>Retrieves the Uniform Resource Indicator (URI) for managing the credentials.</summary>
	/// <returns>The URI for managing the credentials.</returns>
	Uri CredentialManagementUrl { get; }
}
