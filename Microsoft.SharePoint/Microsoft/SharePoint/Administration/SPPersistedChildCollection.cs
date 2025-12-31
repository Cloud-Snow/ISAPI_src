using System;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> objects that have a common parent.</summary>
/// <typeparam name="T"></typeparam>
[Guid("081935FA-0049-42a6-8060-572FA8B64B2E")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPPersistedChildCollection<T> : SPPersistedObjectCollection<T> where T : SPPersistedObject
{
	/// <summary>Adds an object to the collection.</summary>
	/// <returns>An object that represents the object that is added.</returns>
	/// <param name="newObj">The object to add to the collection.</param>
	public virtual T Add(T newObj)
	{
		return Add(newObj, ensure: false);
	}

	/// <summary>Adds an object to the collection and, if the object already exists, reinitializes it with the data of the existing object.</summary>
	/// <returns>An object that represents the object that is added.</returns>
	/// <param name="newObj">The object to add to the collection. If the object exists in the collection, it is reinitialized with the data of this object.</param>
	public virtual T Ensure(T newObj)
	{
		return Add(newObj, ensure: true);
	}

	/// <summary>Deletes an object from the collection.</summary>
	/// <param name="id">A System.Guid object that specifies the object to remove from the collection.</param>
	public virtual void Remove(Guid id)
	{
		T val = base[id];
		if (val != null)
		{
			val.Delete();
		}
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPersistedChildCollection`1" /> class to create a collection of objects of a given type that are owned by the specified parent object.</summary>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent persisted object.</param>
	protected SPPersistedChildCollection(SPPersistedObject parent)
		: base(parent)
	{
	}

	protected SPPersistedChildCollection(SPPersistedObject parent, Comparison<T> comparison)
		: base(parent, comparison)
	{
	}

	private T Add(T newObj, bool ensure)
	{
		if (null == newObj)
		{
			throw new ArgumentNullException("newObj");
		}
		if (newObj.PersistedStoreProvider != base.Parent.PersistedStoreProvider)
		{
			if (!(base.Parent.PersistedStoreProvider is SPConfigurationDatabase) || (newObj.PersistedStoreProvider != null && !(newObj.PersistedStoreProvider is SPConfigurationDatabase)))
			{
				ULS.SendTraceTag(1651324982u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "The SPPersistedObject, {0}, has a PersistedStoreProvider, {1}, that doesn't match the collection store provider, {2}.", newObj.ToString(), (newObj.PersistedStoreProvider != null) ? newObj.PersistedStoreProvider.ToString() : "null", (base.Parent.PersistedStoreProvider != null) ? base.Parent.PersistedStoreProvider.ToString() : "null");
				throw new ArgumentException("newObj");
			}
			ISPPersistedStoreProvider persistedStoreProvider = base.Parent.PersistedStoreProvider;
			newObj.PersistedStoreProvider = persistedStoreProvider;
		}
		Guid id = base.Parent.Id;
		newObj.ParentId = id;
		newObj.Update(ensure);
		return newObj;
	}

	internal override SqlDataReader InitializeFromDatabase()
	{
		Type typeFromHandle = typeof(T);
		using SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getObjectsByBaseClass(typeFromHandle.GUID, base.Parent.Id);
		return base.Parent.ConfigurationDatabase.SqlSession.ExecuteReader(sPSqlCommand, retryForDeadLock: true);
	}
}
