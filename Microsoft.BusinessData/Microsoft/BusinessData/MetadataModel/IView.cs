using System;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a collection of fields, where fields are the data members of an entity.</summary>
public interface IView
{
	/// <summary>Gets the name of this View object. </summary>
	/// <returns>The name of this View object.</returns>
	string Name { get; }

	/// <summary>Gets the collection of fields in the view.</summary>
	/// <returns>The collection of fields in the view.</returns>
	IFieldCollection Fields { get; }

	/// <summary>Retrieves the name of the specific finder MethodInstance that this view is tied to.</summary>
	/// <returns>The name of the specific finder MethodInstance.</returns>
	string RelatedSpecificFinderName { get; }

	/// <summary>Gets the entity the view belongs to.</summary>
	/// <returns>The entity the view belongs to.</returns>
	IEntity Entity { get; }

	/// <summary>Gets a field value dictionary that contains the default values for this view.</summary>
	/// <returns>The field value dictionary that contains the default values for this view.</returns>
	IFieldValueDictionary GetDefaultValues();

	/// <summary>Gets the XML schema of the view.</summary>
	/// <returns>The XML schema of the view.</returns>
	string GetXmlSchema();

	/// <summary>Gets the TypeDescriptor object that corresponds to the given dot notation.</summary>
	/// <returns>The TypeDescriptor object that corresponds to the given dot notation.</returns>
	/// <param name="fieldDotNotation">The given dot notation.</param>
	ITypeDescriptor GetTypeDescriptor(string fieldDotNotation);

	/// <summary>Gets the common language runtime type of the TypeDescriptor object that corresponds to a given dot notation.</summary>
	/// <returns>The common language runtime type of the TypeDescriptor.</returns>
	/// <param name="fieldDotNotation">The given dot notation.</param>
	Type GetType(string fieldDotNotation);

	/// <summary>Verifies whether the given dot notation maps to a TypeDescriptor object on this view.</summary>
	/// <returns>true if the given dot notation maps to a type descriptor on this view; otherwise, false.</returns>
	/// <param name="fieldDotNotation">The given dot notation.</param>
	bool Verify(string fieldDotNotation);
}
