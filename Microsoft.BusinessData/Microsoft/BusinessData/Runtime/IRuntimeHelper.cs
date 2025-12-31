using System.Collections;
using System.Collections.Generic;
using System.Data;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Defines various helpers for the Open Information Model (OIM) runtime.</summary>
public interface IRuntimeHelper
{
	/// <summary>Extracts Identity from an IFieldValueDictionary object.</summary>
	/// <returns>The extracted identity.</returns>
	/// <param name="fields">The FieldValueDictionary object that stores values of a view, which has identity.</param>
	Identity ExtractIdentity(IFieldValueDictionary fields);

	/// <summary>Gets the first metadata object in the enumeration.</summary>
	/// <returns>The first item in the enumeration.</returns>
	/// <param name="collection">Enumerable collection of objects.</param>
	/// <typeparam name="T">Type of the metadata object collection.</typeparam>
	T GetFirstItem<T>(IEnumerable collection) where T : class, IMetadataObject;

	/// <summary>Gets the metadata objects of the given type which define a property with the given name and value.</summary>
	/// <returns>An array of metadata objects that define the given property.</returns>
	/// <param name="collection">Enumerable collection of objects.</param>
	/// <param name="propertyName">Name of the property to look for.</param>
	/// <typeparam name="T">Type of the metadata object collection.</typeparam>
	T[] FilterMetadataObjectsByProperty<T>(IEnumerable<T> collection, string propertyName) where T : class, IMetadataObject;

	/// <summary>Gets the metadata objects of the given type which define a property with the given name and value.</summary>
	/// <returns>An array of metadata objects that define the given property with given value.</returns>
	/// <param name="collection">Numerable collection of objects.</param>
	/// <param name="propertyName">Name of the property to look for.</param>
	/// <param name="propertyValue">Value for the property to look for.</param>
	/// <typeparam name="T">Type of the metadata object collection.</typeparam>
	T[] FilterMetadataObjectsByProperty<T>(IEnumerable<T> collection, string propertyName, object propertyValue) where T : class, IMetadataObject;

	/// <summary>Checks to see if the EntityInstanceReference references the specified external content type in the specified namespace.</summary>
	/// <returns>true if the reference is from an external content type with the specified namespace and name; otherwise, false.</returns>
	/// <param name="reference">The reference to validate.</param>
	/// <param name="entityNamespace">Namespace of the external content type.</param>
	/// <param name="entityName">Name of the external content type.</param>
	bool VerifyEntityInstanceReference(EntityInstanceReference reference, string entityNamespace, string entityName);

	/// <summary>Checks to see if the EntityInstanceReference references the specifed external content type in the specified namespace and specific finder name.</summary>
	/// <returns>true if the reference is from an external content type with the specified namespace and name, and from the specific finder; otherwise, false.</returns>
	/// <param name="reference">The reference to validate.</param>
	/// <param name="entityNamespace">Namespace of the external content type.</param>
	/// <param name="entityName">Name of the external content type.</param>
	/// <param name="specificFinderName">Name of the specific finder.</param>
	bool VerifyEntityInstanceReference(EntityInstanceReference reference, string entityNamespace, string entityName, string specificFinderName);

	/// <summary>Checks to see if the EntityInstanceReference references the specified external system instance.</summary>
	/// <returns>true if the reference is from the specified external system instance; otherwise, false.</returns>
	/// <param name="reference">The reference to validate.</param>
	/// <param name="lobsystemInstanceName">external system instance name.</param>
	bool VerifyEntityInstanceReference(EntityInstanceReference reference, string lobsystemInstanceName);

	/// <summary>Picks the user input filter which has the given filter descriptor name from the filter collection.</summary>
	/// <returns>The available user input filter.</returns>
	/// <param name="filters">The collection of filters.</param>
	/// <param name="name">The name of the filter descriptor.</param>
	IUserInputFilter GetUserInputFilterByName(IFilterCollection filters, string name);

	IOutputFilter GetOutputFilterByName(IFilterCollection filters, string name);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource, bool createSerializedIdColumn);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource, int rowCount);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource, int rowCount, bool createSerializedIdColumn);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource, int offsetFromStart, int rowCount);

	DataTable CreateDataTable(IEntityInstanceEnumerator dataSource, int offsetFromStart, int rowCount, bool createSerializedIdColumn);
}
