using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Linq.Provider;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Provides LINQ (Language Integrated Query) access to, and change tracking for, the lists and document libraries of a Windows SharePoint Services "14" Web site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DataContext : IDisposable
{
	private struct LoadedList
	{
		public IBaseList List;

		public Func<IBaseList> GetList;

		public string Url;
	}

	private bool disposed;

	private SPDataConnection dataConnection;

	private bool crossSiteCollection;

	private bool objectTrackingEnabled;

	internal SPDataConnection DataConnection
	{
		get
		{
			if (dataConnection == null)
			{
				dataConnection = new SPServerDataConnection(Web, crossSiteCollection);
			}
			return dataConnection;
		}
	}

	private Dictionary<string, Dictionary<Type, LoadedList>> LoadedLists { get; set; }

	/// <summary>Gets a collection of objects that represent discrepancies between the current client value and the current database value of a field in a list item.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictCollection" /> each of whose members represents a discrepancy.</returns>
	public ChangeConflictCollection ChangeConflicts { get; internal set; }

	/// <summary>Gets or sets a value indicating whether the LINQ to SharePoint provider should allow delay loading of <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" /> and <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" /> objects.</summary>
	/// <returns>true, if delayed loading should be used; false otherwise. The default is true.</returns>
	public bool DeferredLoadingEnabled { get; set; }

	/// <summary>Gets the full URL of the Web site whose data is represented by the <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> object.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the full URL of the Web site.</returns>
	public string Web { get; private set; }

	/// <summary>Gets or sets an object that will write the Collaborative Application Markup Language (CAML) query that results from the translation of the LINQ query.</summary>
	/// <returns>A <see cref="T:System.IO.TextWriter" /> that can be called to write the CAML query.</returns>
	public TextWriter Log { get; set; }

	/// <summary>Gets or sets a value that indicates whether changes in objects are tracked.</summary>
	/// <returns>true, if changes are tracked; false otherwise.</returns>
	public bool ObjectTrackingEnabled
	{
		get
		{
			return objectTrackingEnabled;
		}
		set
		{
			if (IsObjectTrackingEnabledReadOnly)
			{
				ULS.SendTraceTag(6875092u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Object tracking is not enabled");
				throw new InvalidOperationException(Resources.GetString("ObjectTrackingEnabledCannotBeChanged"));
			}
			objectTrackingEnabled = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether inefficient queries are allowed against the lists represented by the <see cref="T:Microsoft.SharePoint.Linq.DataContext" />.</summary>
	/// <returns>true, if inefficient queries are allowed; false otherwise. The default is false.</returns>
	internal bool AllowInefficientQueries { get; set; }

	internal bool IsObjectTrackingEnabledReadOnly { get; set; }

	internal EntityTracker EntityTracker { get; private set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> class that provides access and change tracking for the specified Web site. </summary>
	/// <param name="requestUrl">The URL of a Windows SharePoint Services "14" Web site.</param>
	public DataContext(string requestUrl)
		: this(requestUrl, crossSiteCollection: false)
	{
	}

	public DataContext(string requestUrl, bool crossSiteCollection)
	{
		Web = requestUrl;
		ObjectTrackingEnabled = true;
		DeferredLoadingEnabled = true;
		EntityTracker = new EntityTracker(this);
		LoadedLists = new Dictionary<string, Dictionary<Type, LoadedList>>();
		this.crossSiteCollection = crossSiteCollection;
	}

	/// <summary>Returns an object that represents the specified list and is queryable by LINQ (Language Integrated Query).</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Linq.EntityList`1" /> that represents the list.</returns>
	/// <param name="listName">The name of the list.</param>
	/// <typeparam name="T">The content type of the list items.</typeparam>
	public virtual EntityList<T> GetList<T>(string listName)
	{
		if (string.IsNullOrEmpty(listName))
		{
			throw new ArgumentNullException("listName");
		}
		return (EntityList<T>)GetList<T>(listName, () => GetUrl(null, listName), () => new EntityList<T>(this, DataConnection.GetList(null, listName), SPItemMappingInfo.Create(typeof(T))), checkUrl: false);
	}

	internal string GetUrl(string url, string listName)
	{
		if (url != null && url.StartsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			return url + "/" + listName;
		}
		return DataConnection.DefaultWebUrl + (string.IsNullOrEmpty(url) ? string.Empty : ("/" + url)) + "/" + listName;
	}

	internal IBaseList GetList<T>(string listName, Func<string> getUrl, Func<IBaseList> getList, bool checkUrl)
	{
		if (!LoadedLists.TryGetValue(listName, out var value))
		{
			value = new Dictionary<Type, LoadedList>();
			LoadedLists.Add(listName, value);
		}
		if (!value.TryGetValue(typeof(T), out var value2))
		{
			value2.List = getList();
			value2.GetList = getList;
			value2.Url = getUrl();
			value.Add(typeof(T), value2);
		}
		else if (checkUrl && !string.Equals(getUrl(), value2.Url, StringComparison.OrdinalIgnoreCase))
		{
			Type typeFromHandle = typeof(T);
			ULS.SendTraceTag(6875079u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "List of type '{0}', name '{1}' already exist at url '{2}'", typeFromHandle.FullName, listName, value2.Url);
			throw new InvalidOperationException(Resources.GetString("TypeAlreadyAssociatedWithList", typeFromHandle, listName, value2.Url));
		}
		return value2.List;
	}

	/// <summary>Enables continued reading and writing to an <see cref="T:Microsoft.SharePoint.Linq.EntityList`1" /> even after it has been moved to another Web site.</summary>
	/// <param name="newListName">The new name of the list.</param>
	/// <param name="newWebUrl">The URL of the Web site to which the list was moved.</param>
	/// <param name="oldListName">The old name of the list.</param>
	/// <typeparam name="T">The type of the list items.</typeparam>
	public void RegisterList<T>(string newListName, string newWebUrl, string oldListName)
	{
		if (string.IsNullOrEmpty(newListName))
		{
			throw new ArgumentNullException("newListName");
		}
		if (string.IsNullOrEmpty(oldListName))
		{
			throw new ArgumentNullException("oldListName");
		}
		GetList<T>(oldListName, () => GetUrl(newWebUrl, newListName), () => new EntityList<T>(this, DataConnection.GetList(newWebUrl, newListName, oldListName), SPItemMappingInfo.Create(typeof(T))), checkUrl: true);
	}

	/// <summary>Enables continued reading and writing to an <see cref="T:Microsoft.SharePoint.Linq.EntityList`1" /> even after it has been renamed.</summary>
	/// <param name="newListName">The new name of the list.</param>
	/// <param name="oldListName">The old name of the list.</param>
	/// <typeparam name="T">The type of the list items.</typeparam>
	public void RegisterList<T>(string newListName, string oldListName)
	{
		if (string.IsNullOrEmpty(newListName))
		{
			throw new ArgumentNullException("newListName");
		}
		if (string.IsNullOrEmpty(oldListName))
		{
			throw new ArgumentNullException("oldListName");
		}
		GetList<T>(oldListName, () => GetUrl(null, newListName), () => new EntityList<T>(this, DataConnection.GetList(null, newListName, oldListName), SPItemMappingInfo.Create(typeof(T))), checkUrl: true);
	}

	/// <summary>Persists to the content database changes made by the current user to one or more lists using the specified failure mode; or, if a concurrency conflict is found, populates the <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> property.</summary>
	/// <exception cref="T:System.InvalidOperationException">
	///   <see cref="P:Microsoft.SharePoint.Linq.DataContext.ObjectTrackingEnabled" /> is false- or -At least one conflict in <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> from the last time <see cref="Overload:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" /> was called is not yet resolved.</exception>
	/// <exception cref="T:Microsoft.SharePoint.Linq.ChangeConflictException">There is a concurrency conflict.</exception>
	public void SubmitChanges()
	{
		SubmitChanges(ConflictMode.FailOnFirstConflict);
	}

	/// <summary>Persists to the content database changes made by the current user to one or more lists using the specified failure mode; or, if a concurrency conflict is found, populates the <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> property.</summary>
	/// <param name="failureMode">A value that specifies when a concurrency conflict should stop the attempt to persist changes and roll back any changes already made.</param>
	/// <exception cref="T:System.InvalidOperationException">
	///   <see cref="P:Microsoft.SharePoint.Linq.DataContext.ObjectTrackingEnabled" /> is false- or -At least one conflict in <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> from the last time <see cref="Overload:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" /> was called is not yet resolved.</exception>
	/// <exception cref="T:Microsoft.SharePoint.Linq.ChangeConflictException">There is a concurrency conflict.</exception>
	public void SubmitChanges(ConflictMode failureMode)
	{
		SubmitChanges(failureMode, systemUpdate: false);
	}

	/// <summary>Persists, to the content database, changes made by the current user to one or more lists using the specified failure mode and the specified indication of whether the versions of changed list items should be incremented; or, if a concurrency conflict is found, populates the <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> property.</summary>
	/// <param name="failureMode">A value that specifies when a concurrency conflict should stop the attempt to persist changes and roll back any changes already made.</param>
	/// <param name="overwriteVersion">true to not increment the version of a changed item, false to increment it.</param>
	/// <exception cref="T:System.InvalidOperationException">
	///   <see cref="P:Microsoft.SharePoint.Linq.DataContext.ObjectTrackingEnabled" /> is false- or -At least one conflict in <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" /> from the last time <see cref="Overload:Microsoft.SharePoint.Linq.DataContext.SubmitChanges" /> was called is not yet resolved.</exception>
	/// <exception cref="T:Microsoft.SharePoint.Linq.ChangeConflictException">There is a concurrency conflict.</exception>
	public void SubmitChanges(ConflictMode failureMode, bool systemUpdate)
	{
		if (!ObjectTrackingEnabled)
		{
			ULS.SendTraceTag(6875080u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "ObjectTracking is not enabled");
			throw new InvalidOperationException(Resources.GetString("ObjectTrackingEnabledNeedsToBeSet"));
		}
		if (ChangeConflicts != null)
		{
			if (ChangeConflicts.Any((ObjectChangeConflict occ) => !occ.IsResolved))
			{
				ULS.SendTraceTag(6875081u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Conflicts must be resolved before changes are submitted");
				throw new InvalidOperationException(Resources.GetString("ResolveConflictsBeforeSubmit"));
			}
			ChangeConflicts.Clear();
		}
		try
		{
			EntityTracker.SubmitChanges(failureMode, systemUpdate);
		}
		catch (ChangeConflictException ex)
		{
			Util.LogException(TaggingUtilities.ReserveTag(6875082u), ex);
			ProcessChangeConflicts();
			throw;
		}
		if (ChangeConflicts != null && ChangeConflicts.Count > 0)
		{
			ProcessChangeConflicts();
			ULS.SendTraceTag(6875083u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Object is not in sync with database");
			throw new ChangeConflictException(Resources.GetString("ValuesOutOfSyncWithDB"));
		}
	}

	private void ProcessChangeConflicts()
	{
		IDictionary<SPDataList, IList<ObjectChangeConflict>> dictionary = new Dictionary<SPDataList, IList<ObjectChangeConflict>>();
		foreach (ObjectChangeConflict changeConflict in ChangeConflicts)
		{
			if (!dictionary.TryGetValue(changeConflict.EntityRef.List, out var value))
			{
				value = new List<ObjectChangeConflict>();
				dictionary.Add(changeConflict.EntityRef.List, value);
			}
			value.Add(changeConflict);
		}
		foreach (KeyValuePair<SPDataList, IList<ObjectChangeConflict>> x in dictionary)
		{
			KeyValuePair<SPDataList, IList<ObjectChangeConflict>> keyValuePair = x;
			SPItemMappingInfo itemMappingInfo = keyValuePair.Value.First().EntityRef.ItemMappingInfo;
			KeyValuePair<SPDataList, IList<ObjectChangeConflict>> keyValuePair2 = x;
			foreach (IEnumerable<ObjectChangeConflict> item in keyValuePair2.Value.Batcher(100))
			{
				IEnumerable<KeyValuePair<ObjectChangeConflict, EntityId>> enumerable = item.Select(delegate(ObjectChangeConflict occ)
				{
					SPItemMappingInfo sPItemMappingInfo = itemMappingInfo;
					object entity = occ.EntityRef.Entity;
					KeyValuePair<SPDataList, IList<ObjectChangeConflict>> keyValuePair4 = x;
					return new KeyValuePair<ObjectChangeConflict, EntityId>(occ, sPItemMappingInfo.GetId(entity, keyValuePair4.Key.Name));
				});
				SPDataQuery query = Util.BuildFetchEntitiesQuery(itemMappingInfo.IdPropertyMap.ToFieldRef(null), enumerable.Select((KeyValuePair<ObjectChangeConflict, EntityId> kvp) => kvp.Value));
				KeyValuePair<SPDataList, IList<ObjectChangeConflict>> keyValuePair3 = x;
				IEnumerable<SPListItem> sPDataListItems = SPQueryable.GetSPDataListItems(this, keyValuePair3.Key, query);
				IEnumerable<KeyValuePair<SPListItem, EntityId>> inner = sPDataListItems.Select(delegate(SPListItem item)
				{
					SPItemMappingInfo sPItemMappingInfo = itemMappingInfo;
					KeyValuePair<SPDataList, IList<ObjectChangeConflict>> keyValuePair4 = x;
					return new KeyValuePair<SPListItem, EntityId>(item, sPItemMappingInfo.GetId(item, keyValuePair4.Key.Name));
				});
				var enumerable2 = from occEid in enumerable
					join itemEid in inner on occEid.Value equals itemEid.Value into foundEids
					from foundEid in foundEids.DefaultIfEmpty()
					select new
					{
						ObjectChangeConflict = occEid.Key,
						Item = foundEid.Key
					};
				foreach (var item2 in enumerable2)
				{
					if (item2.Item == null)
					{
						item2.ObjectChangeConflict.IsDeleted = true;
						EntityTracker.Delete(item2.ObjectChangeConflict.EntityRef.Entity, EntityState.Deleted);
					}
					else
					{
						item2.ObjectChangeConflict.InitializeMemberChangeConflicts(item2.Item);
					}
				}
			}
		}
	}

	/// <summary>Refreshes an array of entities with the latest data from the content database according to the specified mode.</summary>
	/// <param name="mode">A value that specifies how to resolve differences between the current client values and the database values.</param>
	/// <param name="entities">The entities that are refreshed.</param>
	public void Refresh(RefreshMode mode, params object[] entities)
	{
		Refresh(mode, entities.AsEnumerable());
	}

	/// <summary>Refreshes a collection of entities with the latest data from the content database according to the specified mode.</summary>
	/// <param name="mode">A value that specifies how to resolve differences between the current client values and the database values.</param>
	/// <param name="entities">The entities that are refreshed.</param>
	public void Refresh(RefreshMode mode, IEnumerable entities)
	{
		if (entities == null)
		{
			throw new ArgumentNullException("entities");
		}
		if (!ObjectTrackingEnabled)
		{
			ULS.SendTraceTag(6875084u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Object tracking is not enabled");
			throw new InvalidOperationException(Resources.GetString("ObjectTrackingEnabledNeedsToBeSet"));
		}
		IDictionary<SPDataList, IList<EntityRef>> dictionary = new Dictionary<SPDataList, IList<EntityRef>>();
		foreach (object entity2 in entities)
		{
			if (!EntityTracker.TryGetId(entity2, out var eid) || !EntityTracker.TryGetRef(eid, out var eref))
			{
				ULS.SendTraceTag(6875085u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Entity '{0}' cannot be found", entity2);
				throw new InvalidOperationException(Resources.GetString("CannotFindEntity"));
			}
			if (eref.ItemMappingInfo == null || !eref.ItemMappingInfo.IsUpdatable)
			{
				ULS.SendTraceTag(6875086u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Entity with id '{0}' cannot be updated", eid.Value());
				throw new InvalidOperationException(Resources.GetString("CannotRefreshUnupdatableEntity"));
			}
			if (!dictionary.TryGetValue(eref.List, out var value))
			{
				value = new List<EntityRef>();
				dictionary.Add(eref.List, value);
			}
			value.Add(eref);
		}
		foreach (KeyValuePair<SPDataList, IList<EntityRef>> x in dictionary)
		{
			KeyValuePair<SPDataList, IList<EntityRef>> keyValuePair = x;
			SPItemMappingInfo itemMappingInfo = keyValuePair.Value.First().ItemMappingInfo;
			KeyValuePair<SPDataList, IList<EntityRef>> keyValuePair2 = x;
			foreach (IEnumerable<EntityRef> item in keyValuePair2.Value.Batcher(100))
			{
				IEnumerable<KeyValuePair<EntityRef, EntityId>> enumerable = item.Select(delegate(EntityRef entityRef)
				{
					SPItemMappingInfo sPItemMappingInfo = itemMappingInfo;
					object entity = entityRef.Entity;
					KeyValuePair<SPDataList, IList<EntityRef>> keyValuePair4 = x;
					return new KeyValuePair<EntityRef, EntityId>(entityRef, sPItemMappingInfo.GetId(entity, keyValuePair4.Key.Name));
				});
				SPDataQuery query = Util.BuildFetchEntitiesQuery(itemMappingInfo.IdPropertyMap.ToFieldRef(null), enumerable.Select((KeyValuePair<EntityRef, EntityId> kvp) => kvp.Value));
				KeyValuePair<SPDataList, IList<EntityRef>> keyValuePair3 = x;
				IEnumerable<SPListItem> sPDataListItems = SPQueryable.GetSPDataListItems(this, keyValuePair3.Key, query);
				IEnumerable<KeyValuePair<SPListItem, EntityId>> inner = sPDataListItems.Select(delegate(SPListItem item)
				{
					SPItemMappingInfo sPItemMappingInfo = itemMappingInfo;
					KeyValuePair<SPDataList, IList<EntityRef>> keyValuePair4 = x;
					return new KeyValuePair<SPListItem, EntityId>(item, sPItemMappingInfo.GetId(item, keyValuePair4.Key.Name));
				});
				var enumerable2 = from erefEid in enumerable
					join itemEid in inner on erefEid.Value equals itemEid.Value into foundEids
					from foundEid in foundEids.DefaultIfEmpty()
					select new
					{
						EntityRef = erefEid.Key,
						Item = foundEid.Key
					};
				foreach (var item2 in enumerable2)
				{
					if (item2.Item == null)
					{
						EntityTracker.Delete(item2.EntityRef.Entity, EntityState.Deleted);
						continue;
					}
					ObjectChangeConflict objectChangeConflict = new ObjectChangeConflict(item2.EntityRef);
					objectChangeConflict.InitializeMemberChangeConflicts(item2.Item);
					objectChangeConflict.Resolve(mode);
				}
			}
		}
	}

	/// <summary>Refreshes the specified entity with the latest data from the content database according to the specified mode.</summary>
	/// <param name="mode">A value that specifies how to resolve differences between the current client values and the database values.</param>
	/// <param name="entity">The object that is refreshed.</param>
	public void Refresh(RefreshMode mode, object entity)
	{
		if (entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		if (!ObjectTrackingEnabled)
		{
			ULS.SendTraceTag(6875087u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Object tracking is not enabled");
			throw new InvalidOperationException(Resources.GetString("ObjectTrackingEnabledNeedsToBeSet"));
		}
		if (!EntityTracker.TryGetId(entity, out var eid) || !EntityTracker.TryGetRef(eid, out var eref))
		{
			ULS.SendTraceTag(6875088u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Cannot find object '{0}'", entity);
			throw new InvalidOperationException(Resources.GetString("CannotFindEntity"));
		}
		if (eref.ItemMappingInfo == null || !eref.ItemMappingInfo.IsUpdatable)
		{
			ULS.SendTraceTag(6875089u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Entity with id '{0}' cannot be refreshed", eid.Value());
			throw new InvalidOperationException(Resources.GetString("CannotRefreshUnupdatableEntity"));
		}
		SPDataQuery query = Util.BuildFetchEntitiesQuery(eref.ItemMappingInfo.IdPropertyMap.ToFieldRef(null), eid.GetElementAsEnumerable());
		SPListItem sPListItem = SPQueryable.GetSPDataListItems(this, eref.List, query).FirstOrDefault();
		if (sPListItem == null)
		{
			EntityTracker.Delete(entity, EntityState.Deleted);
			return;
		}
		ObjectChangeConflict objectChangeConflict = new ObjectChangeConflict(eref);
		objectChangeConflict.InitializeMemberChangeConflicts(sPListItem);
		objectChangeConflict.Resolve(mode);
	}

	internal virtual SPItemMappingInfo GetItemMappingInfo(Type entityType, string listName)
	{
		return SPItemMappingInfo.Create(entityType);
	}

	internal SPDataList GetLatestList(string listName)
	{
		if (!LoadedLists.TryGetValue(listName, out var value))
		{
			ULS.SendTraceTag(6875090u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "List with name = '{0}' cannot be found", listName);
			throw new InvalidOperationException(Resources.GetString("CannotFindList", listName));
		}
		LoadedList loadedList = value.Values.FirstOrDefault();
		if (loadedList.Equals(default(LoadedList)))
		{
			ULS.SendTraceTag(6875091u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "List with name = '{0}' cannot be found", listName);
			throw new InvalidOperationException(Resources.GetString("CannotFindList", listName));
		}
		return loadedList.GetList().DataList;
	}

	/// <summary>Releases all managed and unmanaged resources used by the <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> object.</summary>
	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	/// <summary>Releases all unmanaged resources used by the <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> object and possibly also the managed resources as specified.</summary>
	/// <param name="disposing">true to release both managed and unmanaged resources, false to release only unmanaged resources.</param>
	protected virtual void Dispose(bool disposing)
	{
		if (!disposed)
		{
			if (disposing && dataConnection != null)
			{
				dataConnection.Dispose();
			}
			disposed = true;
		}
	}

	/// <summary>Releases all unmanaged resources used by the <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> object.</summary>
	~DataContext()
	{
		Dispose(disposing: false);
	}
}
