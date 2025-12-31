using System;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines methods that handle the system property validator.</summary>
public interface ISystemPropertyValidator
{
	/// <summary>Validates an external system property.</summary>
	/// <param name="name">The name of the property.</param>
	/// <param name="value">A reference to the property value.</param>
	/// <param name="metadataObjectName">The name of the metadata object.</param>
	/// <param name="metadataObjectType">The type of the metadata object.</param>
	void ValidateLobSystemProperty(string name, ref object value, string metadataObjectName, Type metadataObjectType);

	/// <summary>Validates an external system instance property.</summary>
	/// <param name="name">The name of the property.</param>
	/// <param name="value">A reference to the property value.</param>
	/// <param name="metadataObjectName">The name of the metadata object.</param>
	/// <param name="metadataObjectType">The type of the metadata object.</param>
	void ValidateLobSystemInstanceProperty(string name, ref object value, string metadataObjectName, Type metadataObjectType);
}
