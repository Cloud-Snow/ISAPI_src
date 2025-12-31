using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents a collection of field/value pairs in a view.</summary>
public interface IFieldValueDictionary
{
	/// <summary>Gets the view of this field value dictionary.</summary>
	/// <returns>The view of the field value dictionary.</returns>
	IView ViewDefinition { get; }

	/// <summary>Gets or sets the value of the field specified by the dot notation.</summary>
	/// <returns>The value of the field specified by the dot notation.</returns>
	/// <param name="fieldDotNotation">The field specified by the dot notation.</param>
	object this[string fieldDotNotation] { get; set; }

	/// <summary>Gets or sets the value for the specified field.</summary>
	/// <returns>The field value.</returns>
	/// <param name="field">The field to get or set.</param>
	object this[IField field] { get; set; }

	/// <summary>Retrieves the values in XML form.</summary>
	/// <returns>The XML values.</returns>
	string ToXml();

	/// <summary>Sets the values in this dictionary from given XML.</summary>
	/// <param name="xml">A string containing XML data.</param>
	void FromXml(string xml);

	/// <summary>Calculates the hash code from the values.</summary>
	/// <returns>The hash code.</returns>
	HashCode CalculateHashCode();

	/// <summary>Creates a new instance of the object the dot notation points to.</summary>
	/// <returns>The instantiated object.</returns>
	/// <param name="fieldDotNotation">The path to the object.</param>
	object CreateInstance(string fieldDotNotation);

	/// <summary>Creates a new instance of the collection the dot notation points to.</summary>
	/// <returns>The instantiated collection.</returns>
	/// <param name="fieldDotNotation">The path to the collection.</param>
	/// <param name="size">The size of the collection.</param>
	object CreateCollectionInstance(string fieldDotNotation, int size);

	/// <summary>Returns the size of the collection that dot notation points to.</summary>
	/// <returns>The size of the collection.</returns>
	/// <param name="fieldDotNotation">The path to the collection.</param>
	int GetCollectionSize(string fieldDotNotation);
}
