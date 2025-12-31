using System;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a single property that is reported by the shim.</summary>
public sealed class AdministrableProperty
{
	private string uiName;

	private string propertyName;

	private string uiDescription;

	private Type uiType;

	private Type propertyType;

	private bool isRequired;

	/// <summary>The name of the property that should be displayed in the user interface (UI).</summary>
	/// <returns>The UI name of the property.</returns>
	public string DisplayName => uiName;

	/// <summary>Type in which the property should be displayed in UI.</summary>
	/// <returns>The type of the property.</returns>
	public Type DisplayType => uiType;

	/// <summary>Description of the property that should be displayed in the user interface (UI).</summary>
	/// <returns>The description of the property.</returns>
	public string Description => Description;

	/// <summary>The name of the property in metadata.</summary>
	/// <returns>The name of the property in metadata.</returns>
	public string PropertyName => propertyName;

	/// <summary>The type of the property in metadata.</summary>
	/// <returns>The type of the property in metadata.</returns>
	public Type PropertyType => propertyType;

	/// <summary>Specifies if this property is required in the metadata.</summary>
	/// <returns>true if required; otherwise, false.</returns>
	public bool IsRequired => isRequired;

	/// <summary>Constructs a new instance of the class.</summary>
	/// <param name="displayName">The display name of the property.</param>
	/// <param name="description">The description of the property.</param>
	/// <param name="displayType">The type in which the property should be displayed.</param>
	/// <param name="propertyName">The name of the property in the metadata.</param>
	/// <param name="propertyType">The type of the property in the metadata.</param>
	/// <param name="isRequired">Specifies if this property is required for the shim to function.</param>
	public AdministrableProperty(string displayName, string description, Type displayType, string propertyName, Type propertyType, bool isRequired)
	{
		if (displayName == null)
		{
			throw new ArgumentNullException("displayName");
		}
		if (description == null)
		{
			throw new ArgumentNullException("description");
		}
		if (displayType == null)
		{
			throw new ArgumentNullException("displayType");
		}
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (propertyType == null)
		{
			throw new ArgumentNullException("propertyType");
		}
		this.isRequired = isRequired;
		this.propertyName = propertyName;
		this.propertyType = propertyType;
		uiName = displayName;
		uiType = displayType;
		uiDescription = description;
	}
}
