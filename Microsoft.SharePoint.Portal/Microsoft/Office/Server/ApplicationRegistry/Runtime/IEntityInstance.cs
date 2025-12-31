using System;
using System.Collections.Generic;
using System.Data;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Runtime;

/// <summary>Represents instances of business objects, for example, customer #88697 and order #1000 in a back-end business application.  The most important implementor of this interface is AbstractEntityInstance, which in turn is subclassed by WebServiceEntityInstance and DbEntityInstance. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IEntityInstance : IInstance
{
	/// <summary>Gets the entity this is an instance of.</summary>
	/// <returns>An Entity object that this is an instance of.</returns>
	Entity Entity { get; }

	/// <summary>Gets the entity instance as a DataTable object with a single row of data containing the fields in the entity instance.</summary>
	/// <returns>A System.Data.DataTable object with one data row.</returns>
	DataTable EntityAsDataTable { get; }

	/// <summary>Exposes the entity instance as a DataTable object with formatting of the complex fields in the entity instance.</summary>
	/// <returns>A DataTable object.</returns>
	DataTable EntityAsFormattedDataTable { get; }

	/// <summary>Gets the identifier values of the entity instance.</summary>
	/// <returns>A list of objects containing the identifier values. For entities with a single identifier, this is a single value. For entities with more than one identifier, this method returns all the identifier values.</returns>
	IList<object> GetIdentifierValues();

	/// <summary>Gets the value of the specified field after applying complex formatting.</summary>
	/// <returns>A Field object that represents the flattened complex structure.</returns>
	/// <param name="field">A Field object in the entity instance that represents a complex structure.</param>
	object GetFormatted(Field field);

	/// <summary>Gets the value of the field with the specified name after applying complex formatting.</summary>
	/// <returns>A Field object that represents the flattened complex structure.</returns>
	/// <param name="fieldName">The name of a Field object in the entity instance that represents a complex structure.</param>
	object GetFormatted(string fieldName);

	/// <summary>Exposes the entity instance as a DataRow object in the specified DataTable object.</summary>
	/// <returns>A System.Data.DataRow object.</returns>
	/// <param name="tableToAddRowTo">The DataTable object to add the entity instance as a row to.</param>
	DataRow EntityAsDataRow(DataTable tableToAddRowTo);

	/// <summary>Exposes the entity instance as a DataRow object in the specified DataTable object with formatting of the complex fields in the entity instance.</summary>
	/// <returns>A DataRow object containing all the fields in the entity instance.</returns>
	/// <param name="tableToAddRowTo">The DataTable object to add the entity instance as a row to.</param>
	DataRow EntityAsFormattedDataRow(DataTable tableToAddRowTo);

	/// <summary>Gets the same entity instance in the specified view.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstance" /> object that represents the same entity instance but in a different view—with a different set of fields as per the schema of the view.</returns>
	/// <param name="viewName">The name of the view.</param>
	IEntityInstance GetView(string viewName);

	/// <summary>Gets the associated entity instances for this entity instance for the association specified by the name.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstanceEnumerator" /> object containing the related entity instances for this entity instance.</returns>
	/// <param name="associationName">A valid association name for this entity.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(string associationName);

	/// <summary>Gets the associated entity instances for this entity instance for the specified association.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstanceEnumerator" /> object containing the related entity instances for this entity instance.</returns>
	/// <param name="association">A valid Association object for this entity.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(Association association);

	/// <summary>Gets the fully parameterized action URL populated with entity instance fields for the specified action.</summary>
	/// <returns>The action URL.</returns>
	/// <param name="action">An Action object.</param>
	string GetActionUrl(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.Action action);

	/// <summary>Gets a filtered set of associated entity instances for this entity instance for the specified association.</summary>
	/// <returns>An <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Runtime.IEntityInstanceEnumerator" /> object containing the filtered related entity instances for this entity instance.</returns>
	/// <param name="association">A valid Association object for this entity.</param>
	/// <param name="filters">A valid FilterCollection object with the filters to apply to the result set of the association method.</param>
	IEntityInstanceEnumerator GetAssociatedInstances(Association association, FilterCollection filters);
}
