using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of persisted objects that depend on a common object.</summary>
/// <typeparam name="T"></typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPPersistedDependencyCollection<T> : SPPersistedObjectCollection<T> where T : SPPersistedObject
{
	internal override SPPersistedObjectCollectionType CollectionType => SPPersistedObjectCollectionType.Dependency;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedDependencyCollection" /> class to create a collection of objects of a specific type that depend on the specified object.</summary>
	/// <param name="dependee">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the object on which the collection depends.</param>
	public SPPersistedDependencyCollection(SPPersistedObject dependee)
		: base(dependee)
	{
	}

	internal override SqlDataReader InitializeFromDatabase()
	{
		Type typeFromHandle = typeof(T);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getDependentObjectsByBaseClass(typeFromHandle.GUID, base.Parent.Id);
		return base.Parent.ConfigurationDatabase.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
	}
}
