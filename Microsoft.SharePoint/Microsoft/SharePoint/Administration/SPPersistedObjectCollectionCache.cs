using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Threading;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal static class SPPersistedObjectCollectionCache
{
	private static SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>> s_ChildCollectionCache = new SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>>();

	private static SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>> s_DependencyCollectionCache = new SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>>();

	private static object s_cacheLock = new object();

	internal static SPCachePerformanceProvider s_CollectionCacheProvider = new SPCachePerformanceProvider();

	internal static string CacheDirectory => SPAdministrationServiceUtilities.ConfigurationCacheDirectoryPath + "ObjectCollection\\";

	internal static string CollectionCacheFileExtension => ".rsv";

	internal static string DisableFileCacheFlag => "Disabled";

	internal static string PermanentlyDisableFileCacheFlag => "PermanentlyDisabled";

	internal static bool FileCacheEnabled
	{
		get
		{
			if (!File.Exists(Path.Combine(CacheDirectory, DisableFileCacheFlag)))
			{
				return !File.Exists(Path.Combine(CacheDirectory, PermanentlyDisableFileCacheFlag));
			}
			return false;
		}
		set
		{
			using (SecurityContext.RevertToSelf())
			{
				bool flag = File.Exists(Path.Combine(CacheDirectory, DisableFileCacheFlag));
				bool flag2 = File.Exists(Path.Combine(CacheDirectory, PermanentlyDisableFileCacheFlag));
				if (value && flag && !flag2)
				{
					ULS.SendTraceTag(6563276u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.set_FileCacheEnabled: Enabling collection file cache.");
					try
					{
						DeleteCollectionCacheFiles();
						SPServer.DeleteFileOrDirectory(new FileInfo(Path.Combine(CacheDirectory, DisableFileCacheFlag)));
						return;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6686723u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache: Cannot enabled file cache. Exception: {0}", ex);
						return;
					}
				}
				if (value || flag)
				{
					return;
				}
				ULS.SendTraceTag(6686724u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.set_FileCacheEnabled: Disabling collection file cache and delete all cache files.");
				try
				{
					EnsureCacheDirectoryExists();
					DeleteCollectionCacheFiles();
					using FileStream fileStream = SPServer.OpenFile(new FileInfo(Path.Combine(CacheDirectory, DisableFileCacheFlag)), forWriting: true);
					fileStream.Flush();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(6686725u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache: Cannot disable file cache. Exception: {0}", ex2);
				}
			}
		}
	}

	public static void EnsureCacheDirectoryExists()
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(CacheDirectory);
		if (!directoryInfo.Exists)
		{
			try
			{
				SPServer.CreateDirectory(CacheDirectory, SPAclGroupAccessLevel.WSSWPG_ReadExecute);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6686726u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "Cannot create collection cache folder. Exception: {0}", ex);
			}
		}
	}

	public static List<Guid> Get<T>(SPPersistedObjectCollection<T> collection) where T : SPPersistedObject
	{
		SPVolatileCache<Guid, List<Guid>> sPVolatileCache = null;
		List<Guid> list = null;
		switch (collection.CollectionType)
		{
		case SPPersistedObjectCollectionType.Children:
			sPVolatileCache = s_ChildCollectionCache[typeof(T)];
			break;
		case SPPersistedObjectCollectionType.Dependency:
			sPVolatileCache = s_DependencyCollectionCache[typeof(T)];
			break;
		}
		ULS.SendTraceTag(6686727u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Get: object type={0}, collection={1}", typeof(T), collection);
		if (sPVolatileCache != null)
		{
			s_CollectionCacheProvider.IncrementMemoryCacheCounter();
			list = sPVolatileCache[collection.Parent.Id];
			if (list != null)
			{
				ULS.SendTraceTag(6686728u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Get: memory cache hit. objectIDs count={0}", list.Count);
			}
		}
		if (list == null)
		{
			if (FileCacheEnabled)
			{
				FileInfo fileInfo = GetFileInfo(collection);
				if (fileInfo != null && fileInfo.Exists)
				{
					s_CollectionCacheProvider.IncrementFileCacheCounter();
					list = FetchObjectCollectionFromFile(fileInfo);
					if (list != null)
					{
						ULS.SendTraceTag(6686729u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Get: look up file ({0}). objectIDs count={1}", GetFileInfo(collection).Name, list.Count);
					}
				}
			}
			if (list == null)
			{
				s_CollectionCacheProvider.IncrementDBReadCounter();
				list = FetchObjectCollectionFromDatabase(collection);
				if (list != null && list.Count > 0 && FileCacheEnabled)
				{
					ULS.SendTraceTag(6686730u, ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Get: got SQL result. objectIDs count={0}", list.Count);
					ULSTraceLevel level = (SPSecurity.CurrentProcessIsWebServer() ? ULSTraceLevel.High : ULSTraceLevel.Medium);
					ULS.SendTraceTag(6563278u, ULSCat.msoulscat_WSS_ConfigDB, level, "SPPersistedObjectCollectionCache: Missed memory and file cache, falling back to SQL query. CollectionType={0}, ObjectType={1}, CollectionParentId={2}, Object Count={3}, Stack={4}", collection.CollectionType, typeof(T), collection.Parent.Id, list.Count, SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigDB, level));
					PutObjectCollectionToFile(GetFileInfo(collection), list);
				}
			}
			if (list != null)
			{
				Set(collection, list);
			}
			else
			{
				ULS.SendTraceTag(6686731u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Get: cannot get result from SQL or file cache.");
				list = new List<Guid>();
			}
		}
		return list;
	}

	public static void Set<T>(SPPersistedObjectCollection<T> collection, List<Guid> list) where T : SPPersistedObject
	{
		ULS.SendTraceTag(6686732u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.Set: object type={0}, collection={1}, objectIDs count={2}", typeof(T), collection, list.Count);
		SPVolatileCache<Guid, List<Guid>> sPVolatileCache = null;
		switch (collection.CollectionType)
		{
		case SPPersistedObjectCollectionType.Children:
			sPVolatileCache = s_ChildCollectionCache[typeof(T)];
			break;
		case SPPersistedObjectCollectionType.Dependency:
			sPVolatileCache = s_DependencyCollectionCache[typeof(T)];
			break;
		}
		if (sPVolatileCache == null)
		{
			sPVolatileCache = new SPVolatileCache<Guid, List<Guid>>();
			switch (collection.CollectionType)
			{
			case SPPersistedObjectCollectionType.Children:
				s_ChildCollectionCache[typeof(T)] = sPVolatileCache;
				break;
			case SPPersistedObjectCollectionType.Dependency:
				s_DependencyCollectionCache[typeof(T)] = sPVolatileCache;
				break;
			}
		}
		sPVolatileCache[collection.Parent.Id] = list;
		s_CollectionCacheProvider.IncrementMemoryUpdateCounter();
	}

	public static void Clear()
	{
		Clear(invalidateFileCache: true);
	}

	public static void Clear(bool invalidateFileCache)
	{
		ULS.SendTraceTag(6563279u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache: Clearing config collection caches, invalidateFileCache={0}.", invalidateFileCache);
		using (new SPLoggingLockTag(7399300u, s_cacheLock))
		{
			s_DependencyCollectionCache.Clear();
			s_ChildCollectionCache.Clear();
			s_CollectionCacheProvider.IncrementCacheClearCounter();
		}
		if (!invalidateFileCache)
		{
			return;
		}
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				DeleteCollectionCacheFiles();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6563280u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache: Clear config collection file cache failed. {0}", ex);
		}
	}

	public static FileInfo GetFileInfo<T>(SPPersistedObjectCollection<T> collection) where T : SPPersistedObject
	{
		FileInfo result = null;
		if (collection != null && collection.Parent != null)
		{
			SPConfigurationDatabase configurationDatabase = collection.Parent.ConfigurationDatabase;
			if (configurationDatabase != null)
			{
				result = GetFileInfo(collection.CollectionType, collection.Parent.Id, typeof(T));
			}
		}
		return result;
	}

	public static FileInfo GetFileInfo(SPPersistedObjectCollectionType collectionType, Guid collectionParentId, Type objectType)
	{
		return new FileInfo(Path.Combine(CacheDirectory, string.Format(CultureInfo.InvariantCulture, "{0}_{1}_{2}{3}", objectType.GUID, collectionParentId, collectionType, CollectionCacheFileExtension)));
	}

	public static bool TryParseFileInfo(FileInfo collectionFileInfo, out SPPersistedObjectCollectionType collectionType, out Guid collectionParentId, out Guid objectTypeGuid)
	{
		collectionType = SPPersistedObjectCollectionType.Children;
		collectionParentId = Guid.Empty;
		objectTypeGuid = Guid.Empty;
		if (collectionFileInfo == null)
		{
			return false;
		}
		if (collectionFileInfo == null || string.IsNullOrEmpty(collectionFileInfo.Name) || !CollectionCacheFileExtension.Equals(collectionFileInfo.Extension, StringComparison.InvariantCultureIgnoreCase))
		{
			return false;
		}
		try
		{
			string[] array = Path.GetFileNameWithoutExtension(collectionFileInfo.Name).Split("_".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
			if (array != null && array.Length == 3)
			{
				objectTypeGuid = Guid.Parse(array[0]);
				collectionParentId = Guid.Parse(array[1]);
				collectionType = (SPPersistedObjectCollectionType)Enum.Parse(typeof(SPPersistedObjectCollectionType), array[2]);
				return true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6563281u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache.TryParseFileInfo: exception: {0}", ex);
		}
		return false;
	}

	public static void RefreshCache(SPConfigurationDatabase configDb)
	{
		if (configDb == null)
		{
			ULS.SendTraceTag(6563282u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache.RefreshCache: null parameter 'configDb'.");
			return;
		}
		if (!FileCacheEnabled)
		{
			ULS.SendTraceTag(6563283u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.RefreshCache: skipping refresh file cache due to file cache not enabled.");
			return;
		}
		using (new SPMonitoredScope("Refreshing object collection file cache.", TraceSeverity.Medium))
		{
			try
			{
				DirectoryInfo directoryInfo = new DirectoryInfo(CacheDirectory);
				if (directoryInfo != null && directoryInfo.Exists)
				{
					FileInfo[] files = directoryInfo.GetFiles("*" + CollectionCacheFileExtension);
					int num = 0;
					FileInfo[] array = files;
					foreach (FileInfo fileInfo in array)
					{
						try
						{
							num++;
							if (TryParseFileInfo(fileInfo, out var collectionType, out var collectionParentId, out var objectTypeGuid))
							{
								SPPersistedObject sPPersistedObject = configDb.GetObject(collectionParentId);
								if (sPPersistedObject == null)
								{
									SPServer.DeleteFileOrDirectory(fileInfo);
									continue;
								}
								List<Guid> objectIds = null;
								if (fileInfo != null && fileInfo.Exists)
								{
									objectIds = FetchObjectCollectionFromFile(fileInfo);
								}
								List<Guid> list = FetchObjectCollectionFromDatabase(configDb, collectionType, collectionParentId, objectTypeGuid);
								if (list != null && !CompareObjectIdListEqual(list, objectIds))
								{
									if (list.Count > 0)
									{
										PutObjectCollectionToFile(fileInfo, list);
									}
									else
									{
										SPServer.DeleteFileOrDirectory(fileInfo);
									}
								}
							}
							else
							{
								ULS.SendTraceTag(6563284u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache.RefreshCache: Skipping unrecognized object collection file name: {0}", fileInfo.FullName);
							}
						}
						catch (IOException ex)
						{
							ULS.SendTraceTag(6563285u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache.RefreshCache: Skipping the file {0} due to IOException: {1}", fileInfo.FullName, ex.Message);
						}
					}
					ULS.SendTraceTag(8217352u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.RefreshCache: Processed {0} collection files.", num);
				}
				else
				{
					ULS.SendTraceTag(6563286u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.RefreshCache: cache folder doesn't exist. it should be at {0}", CacheDirectory);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6563287u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "Exception in SPPersistedObjectCollectionCache.RefreshCache. Exception message :{0}", ex2.Message);
				throw;
			}
		}
	}

	public static void OnFileCacheChangeEvent(SPConfigurationDatabase configDb, FileSystemEventArgs changeEvent)
	{
		if (configDb == null || changeEvent == null || string.IsNullOrEmpty(changeEvent.Name))
		{
			ULS.SendTraceTag(6563288u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "SPPersistedObjectCollectionCache.OnFileCacheChangeEvent: null parameters. configDb={0}, changeEvent={1}", configDb, changeEvent);
			return;
		}
		if (!FileCacheEnabled)
		{
			ULS.SendTraceTag(6563289u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.OnFileCacheChangeEvent: skipping file update due to file cache not enabled.");
			return;
		}
		ULS.SendTraceTag(6563290u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.OnFileCacheChangeEvent: starting. Changed file: {0}, change type: {1}", changeEvent.Name, changeEvent.ChangeType);
		FileInfo fileInfo = new FileInfo(Path.Combine(CacheDirectory, changeEvent.Name));
		if (TryParseFileInfo(fileInfo, out var collectionType, out var collectionParentId, out var objectTypeGuid))
		{
			List<Guid> objectIdList = null;
			switch (changeEvent.ChangeType)
			{
			case WatcherChangeTypes.Created:
			case WatcherChangeTypes.Changed:
				if (fileInfo != null && fileInfo.Exists)
				{
					objectIdList = FetchObjectCollectionFromFile(fileInfo);
				}
				break;
			case WatcherChangeTypes.Deleted:
				objectIdList = null;
				break;
			}
			UpdateCollectionCache(collectionType, collectionParentId, objectTypeGuid, objectIdList);
		}
		else
		{
			ULS.SendTraceTag(6563291u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.OnFileCacheChangeEvent: Cannot parse collection cache file name {0}", fileInfo.Name);
		}
	}

	public static void InvalidateCache(SPPersistedObject obj, bool updateFileCache)
	{
		if (obj == null)
		{
			ULS.SendTraceTag(6563292u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.InvalidateCache: null parameter obj.");
		}
		else
		{
			InvalidateCache(obj.PersistedStoreProvider as SPConfigurationDatabase, obj.Id, obj.GetType(), SPPersistedObjectChangeEvent.Create, updateFileCache);
		}
	}

	public static void InvalidateCache(SPConfigurationDatabase configDb, Guid objectId, Type objectType, SPPersistedObjectChangeEvent changeType, bool updateFileCache)
	{
		if (configDb == null || objectId == Guid.Empty || objectType == null)
		{
			ULS.SendTraceTag(6563298u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.InvalidateCache: invalid parameter configDb={0}, objectId={1}, objectType={2}", configDb, objectId, objectType);
			return;
		}
		using (new SPLoggingLockTag(7399302u, s_cacheLock))
		{
			using (new SPMonitoredScope("Invalidating object collection file cache according to change type", TraceSeverity.Medium))
			{
				Dictionary<FileInfo, List<Guid>> dictionary = new Dictionary<FileInfo, List<Guid>>();
				UpdateChildCollectionCacheForObject(configDb, objectId, objectType, changeType, dictionary);
				UpdateDependencyCollectionCacheForObject(configDb, objectId, objectType, changeType, dictionary);
				if (!FileCacheEnabled || !updateFileCache)
				{
					return;
				}
				foreach (KeyValuePair<FileInfo, List<Guid>> item in dictionary)
				{
					PutObjectCollectionToFile(item.Key, item.Value);
				}
			}
		}
	}

	public static void GetPerfCounters(out long memoryReadCount, out long fileReadCount, out long dbReadCount, out long cacheClearCount, out long memoryWriteCount, out long fileWriteCount)
	{
		memoryReadCount = s_CollectionCacheProvider.GetMemoryCacheCounter();
		fileReadCount = s_CollectionCacheProvider.GetFileCacheCounter();
		dbReadCount = s_CollectionCacheProvider.GetDBReadCounter();
		cacheClearCount = s_CollectionCacheProvider.GetCacheClearCounter();
		memoryWriteCount = s_CollectionCacheProvider.GetMemoryUpdateCounter();
		fileWriteCount = s_CollectionCacheProvider.GetFileUpdateCounter();
	}

	private static List<Guid> FetchObjectCollectionFromDatabase(SPConfigurationDatabase configDb, SPPersistedObjectCollectionType collectionType, Guid collectionParentId, Guid objectTypeGuid)
	{
		List<Guid> list = new List<Guid>();
		if (configDb == null || collectionParentId == Guid.Empty || objectTypeGuid == Guid.Empty)
		{
			ULS.SendTraceTag(6563328u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.FetchObjectCollectionFromDatabase: invalid parameter configDb={0}, collectionParentId={1}, objectTypeGuid={2}", configDb, collectionParentId, objectTypeGuid);
			return list;
		}
		switch (collectionType)
		{
		case SPPersistedObjectCollectionType.Children:
		{
			using (SPSqlCommand sPSqlCommand2 = SPStoredProceduresConfig.proc_getObjectsByBaseClass(objectTypeGuid, collectionParentId))
			{
				using SqlDataReader sqlDataReader2 = configDb.SqlSession.ExecuteReader(sPSqlCommand2, retryForDeadLock: true);
				while (sqlDataReader2.Read())
				{
					list.Add(sqlDataReader2.GetGuid(0));
				}
			}
			break;
		}
		case SPPersistedObjectCollectionType.Dependency:
		{
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresConfig.proc_getDependentObjectsByBaseClass(objectTypeGuid, collectionParentId))
			{
				using SqlDataReader sqlDataReader = configDb.SqlSession.ExecuteReader(sPSqlCommand, CommandBehavior.CloseConnection);
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetGuid(0));
				}
			}
			break;
		}
		}
		return list;
	}

	private static List<Guid> FetchObjectCollectionFromDatabase<T>(SPPersistedObjectCollection<T> persistedCollection) where T : SPPersistedObject
	{
		List<Guid> list = new List<Guid>();
		if (persistedCollection == null)
		{
			ULS.SendTraceTag(6563329u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.FetchObjectCollectionFromDatabase: null parameter persistedCollection");
			return list;
		}
		using (SqlDataReader sqlDataReader = persistedCollection.InitializeFromDatabase())
		{
			while (sqlDataReader.Read())
			{
				list.Add(sqlDataReader.GetGuid(0));
			}
		}
		if (persistedCollection.Comparison != null && list.Count > 0)
		{
			try
			{
				List<T> list2 = new List<T>();
				foreach (Guid item in list)
				{
					T value = persistedCollection.GetValue<T>(item);
					if (value != null)
					{
						list2.Add(value);
					}
				}
				list2.Sort(persistedCollection.Comparison);
				list.Clear();
				foreach (T item2 in list2)
				{
					T current2 = item2;
					list.Add(current2.Id);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6563330u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "Sorting the collection of type {0} failed with the following error {1}.", typeof(T).ToString(), ex.ToString());
			}
		}
		return list;
	}

	private static List<Guid> FetchObjectCollectionFromFile(FileInfo collectionCacheFileInfo)
	{
		List<Guid> list = null;
		if (collectionCacheFileInfo == null || !collectionCacheFileInfo.Exists)
		{
			ULS.SendTraceTag(6563331u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.FetchObjectCollectionFromFile: non-exist collection cache file={0}, stack={1}", collectionCacheFileInfo, SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium));
			return list;
		}
		int num = 0;
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				if (collectionCacheFileInfo != null && collectionCacheFileInfo.Exists)
				{
					collectionCacheFileInfo.Refresh();
					if (!collectionCacheFileInfo.Exists)
					{
						return null;
					}
					while (num < SPConstants.MaxFileAccessAttempts >> 1)
					{
						try
						{
							using FileStream fileStream = collectionCacheFileInfo.Open(FileMode.Open, FileAccess.Read, FileShare.Read);
							if (fileStream == null)
							{
								continue;
							}
							using (StreamReader streamReader = new StreamReader(fileStream))
							{
								list = new List<Guid>();
								while (!streamReader.EndOfStream)
								{
									string text = streamReader.ReadLine().Trim();
									if (!string.IsNullOrEmpty(text))
									{
										Guid result = Guid.Empty;
										if (!Guid.TryParse(text, out result))
										{
											ULS.SendTraceTag(7148641u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.FetchObjectCollectionFromFile: corrupted line \"{0}\", file={1}, stack={2}", text, collectionCacheFileInfo, SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium));
											list = null;
											break;
										}
										list.Add(result);
									}
								}
							}
							break;
						}
						catch (IOException ex)
						{
							ULS.SendTraceTag(8176064u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.FetchObjectCollectionFromFile() got IOException. Try # {0}. Message: {1}", num, ex.Message);
							Thread.Sleep(SPServer.GetDelay(num));
							num++;
						}
					}
				}
			}
		}
		catch (UnauthorizedAccessException)
		{
		}
		catch (FileNotFoundException)
		{
		}
		catch (DirectoryNotFoundException)
		{
		}
		catch (Exception)
		{
			throw;
		}
		return list;
	}

	private static void PutObjectCollectionToFile(FileInfo collectionFileInfo, List<Guid> objIds)
	{
		if (collectionFileInfo == null || objIds == null)
		{
			ULS.SendTraceTag(6563332u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.PutObjectCollectionToFile: invalid parameters collectionFileInfo={0}, objIds={1}", collectionFileInfo, objIds);
			return;
		}
		if (!SPSecurity.AdministrationAllowedInCurrentProcess)
		{
			ULS.SendTraceTag(7148642u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.PutObjectCollectionToFile: no-op since current process is not administrative process.");
			return;
		}
		try
		{
			using (SecurityContext.RevertToSelf())
			{
				EnsureCacheDirectoryExists();
				if (collectionFileInfo != null)
				{
					string fullName = collectionFileInfo.FullName;
					FileInfo fileInfo = new FileInfo(fullName + "_tmp");
					int num = 0;
					while (num < SPConstants.MaxFileAccessAttempts)
					{
						try
						{
							using FileStream fileStream = fileInfo.Open(FileMode.Create, FileAccess.ReadWrite, FileShare.Delete);
							if (fileStream != null)
							{
								using StreamWriter streamWriter = new StreamWriter(fileStream);
								foreach (Guid objId in objIds)
								{
									streamWriter.WriteLine(objId);
								}
								streamWriter.Flush();
							}
							SPServer.CopyFile(fileInfo, fullName, overwrite: true);
							ULS.SendTraceTag(6563333u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.PutObjectCollectionToFile(...) successed. Updated file {0}, object ID count={1}", fullName, objIds.Count);
							File.Delete(fullName + "_tmp");
						}
						catch (IOException ex)
						{
							ULS.SendTraceTag(7148643u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "SPPersistedObjectCollectionCache.PutObjectCollectionToFile(...) got IOException. Try # {0}. Message: {1}", num, ex.Message);
							Thread.Sleep(SPServer.GetDelay(num));
							num++;
							continue;
						}
						break;
					}
				}
			}
			s_CollectionCacheProvider.IncrementFileUpdateCounter();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6563334u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache:PutObjectCollectionToFile: An persisted object collection item could not be added to the configuration file system cache.  The item will be placed in the cache on the next fetch. {0}", ex2.ToString());
		}
	}

	private static bool UpdateDependencyCollectionCacheForObject(SPConfigurationDatabase configDb, Guid objectId, Type objectType, SPPersistedObjectChangeEvent changeType, Dictionary<FileInfo, List<Guid>> hotCollections)
	{
		bool result = false;
		if (configDb == null || objectId == Guid.Empty || hotCollections == null)
		{
			ULS.SendTraceTag(6563335u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.UpdateDependencyCollectionCacheForObject: invalid parameters configDb={0}, objectId={1}, objectType={2}, changeType={3}, hotCollections={4}", configDb, objectId, objectType, changeType, hotCollections);
			return result;
		}
		using (new SPMonitoredScope("Updating dependency collection file cache.", TraceSeverity.Medium))
		{
			SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>> sPVolatileCache = s_DependencyCollectionCache;
			if (changeType != SPPersistedObjectChangeEvent.Delete)
			{
				configDb.GetObject(objectId, checkInMemoryCache: true, checkFileSystemCache: true);
			}
			Type[] keys = sPVolatileCache.Keys;
			foreach (Type type in keys)
			{
				if (sPVolatileCache[type] == null)
				{
					continue;
				}
				Guid[] keys2 = sPVolatileCache[type].Keys;
				foreach (Guid guid in keys2)
				{
					if (!(guid == objectId))
					{
						continue;
					}
					sPVolatileCache[type].Invalidate(guid);
					FileInfo fileInfo = GetFileInfo(SPPersistedObjectCollectionType.Dependency, guid, type);
					if (fileInfo.Exists)
					{
						try
						{
							SPServer.DeleteFileOrDirectory(fileInfo);
						}
						catch
						{
							ULS.SendTraceTag(6686733u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Unexpected, "Cannot delete file {0} to invalidate file cache, clearing all caches", fileInfo.Name);
							Clear();
						}
					}
				}
			}
			Type[] keys3 = sPVolatileCache.Keys;
			foreach (Type type2 in keys3)
			{
				SPVolatileCache<Guid, List<Guid>> sPVolatileCache2 = sPVolatileCache[type2];
				if (sPVolatileCache2 == null)
				{
					continue;
				}
				Guid[] keys4 = sPVolatileCache2.Keys;
				foreach (Guid guid2 in keys4)
				{
					s_CollectionCacheProvider.IncrementDBReadCounter();
					List<Guid> list = FetchObjectCollectionFromDatabase(configDb, SPPersistedObjectCollectionType.Dependency, guid2, type2.GUID);
					if (list != null)
					{
						ULS.SendTraceTag(8176065u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.UpdateDependencyCollectionCacheForObject: Got {0} objects from DB", list.Count);
						sPVolatileCache2[guid2] = list;
					}
					result = true;
					FileInfo fileInfo2 = GetFileInfo(SPPersistedObjectCollectionType.Dependency, guid2, type2);
					if (!hotCollections.ContainsKey(fileInfo2))
					{
						hotCollections.Add(fileInfo2, sPVolatileCache2[guid2]);
					}
				}
			}
			return result;
		}
	}

	private static bool UpdateChildCollectionCacheForObject(SPConfigurationDatabase configDb, Guid objectId, Type objectType, SPPersistedObjectChangeEvent changeType, Dictionary<FileInfo, List<Guid>> hotCollections)
	{
		bool result = false;
		if (configDb == null || objectId == Guid.Empty || objectType == null || hotCollections == null)
		{
			ULS.SendTraceTag(6563336u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.UpdateChildCollectionCacheForObject: invalid parameters configDb={0}, objectId={1}, objectType={2}, changeType={3}, hotCollections={4}", configDb, objectId, objectType, changeType, hotCollections);
			return result;
		}
		using (new SPMonitoredScope("Updating child collection file cache.", TraceSeverity.Medium))
		{
			SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>> sPVolatileCache = s_ChildCollectionCache;
			if (changeType != SPPersistedObjectChangeEvent.Delete)
			{
				SPPersistedObject sPPersistedObject = configDb.GetObject(objectId, checkInMemoryCache: true, checkFileSystemCache: true);
				if (sPPersistedObject != null)
				{
					Guid parentId = sPPersistedObject.ParentId;
					if (sPVolatileCache[objectType] == null)
					{
						sPVolatileCache[objectType] = new SPVolatileCache<Guid, List<Guid>>();
					}
					Type[] keys = sPVolatileCache.Keys;
					foreach (Type type in keys)
					{
						if (sPVolatileCache[type] == null || (!objectType.Equals(type) && !objectType.IsSubclassOf(type)))
						{
							continue;
						}
						s_CollectionCacheProvider.IncrementDBReadCounter();
						List<Guid> list = FetchObjectCollectionFromDatabase(configDb, SPPersistedObjectCollectionType.Children, parentId, type.GUID);
						if (list != null)
						{
							ULS.SendTraceTag(8176066u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "SPPersistedObjectCollectionCache.UpdateChildCollectionCacheForObject: Got {0} objects from DB", list.Count);
							result = true;
							FileInfo fileInfo = GetFileInfo(SPPersistedObjectCollectionType.Children, parentId, type);
							if (!hotCollections.ContainsKey(fileInfo))
							{
								hotCollections.Add(fileInfo, null);
							}
							hotCollections[fileInfo] = list;
						}
						else
						{
							list = new List<Guid>();
						}
						sPVolatileCache[type][parentId] = list;
					}
				}
			}
			else
			{
				Type[] keys2 = sPVolatileCache.Keys;
				foreach (Type type2 in keys2)
				{
					if (sPVolatileCache[type2] == null || (!objectType.Equals(type2) && !objectType.IsSubclassOf(type2)))
					{
						continue;
					}
					Guid[] keys3 = sPVolatileCache[type2].Keys;
					foreach (Guid guid in keys3)
					{
						if (sPVolatileCache[type2][guid] != null && sPVolatileCache[type2][guid].Contains(objectId))
						{
							List<Guid> list2 = new List<Guid>(sPVolatileCache[type2][guid]);
							list2.Remove(objectId);
							sPVolatileCache[type2][guid] = list2;
							result = true;
							FileInfo fileInfo2 = GetFileInfo(SPPersistedObjectCollectionType.Children, guid, type2);
							if (!hotCollections.ContainsKey(fileInfo2))
							{
								hotCollections.Add(fileInfo2, null);
							}
							hotCollections[fileInfo2] = sPVolatileCache[type2][guid];
						}
					}
				}
			}
		}
		return result;
	}

	private static void UpdateCollectionCache(SPPersistedObjectCollectionType collectionType, Guid collectionParentId, Guid objectTypeGuid, List<Guid> objectIdList)
	{
		if (collectionParentId == Guid.Empty || objectTypeGuid == Guid.Empty)
		{
			ULS.SendTraceTag(6563337u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "SPPersistedObjectCollectionCache.UpdateCollectionCache: invalid parameters collectionParentId={0}, objectTypeGuid={1}", collectionParentId, objectTypeGuid);
			return;
		}
		SPVolatileCache<Type, SPVolatileCache<Guid, List<Guid>>> sPVolatileCache = ((collectionType == SPPersistedObjectCollectionType.Children) ? s_ChildCollectionCache : s_DependencyCollectionCache);
		Type[] keys = sPVolatileCache.Keys;
		foreach (Type type in keys)
		{
			if (type.GUID.Equals(objectTypeGuid))
			{
				SPVolatileCache<Guid, List<Guid>> sPVolatileCache2 = sPVolatileCache[type];
				if (sPVolatileCache2 != null && sPVolatileCache2.ContainsKey(collectionParentId))
				{
					sPVolatileCache2[collectionParentId] = objectIdList;
				}
				break;
			}
		}
	}

	private static bool CompareObjectIdListEqual(List<Guid> objectIds1, List<Guid> objectIds2)
	{
		if (objectIds1 == null && objectIds2 == null)
		{
			return true;
		}
		if (objectIds1 == null || objectIds2 == null)
		{
			return false;
		}
		if (objectIds1.Count != objectIds2.Count)
		{
			return false;
		}
		HashSet<Guid> hashSet = new HashSet<Guid>(objectIds2);
		foreach (Guid item in objectIds1)
		{
			if (!hashSet.Contains(item))
			{
				return false;
			}
		}
		return true;
	}

	private static void DeleteCollectionCacheFiles()
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(CacheDirectory);
		if (directoryInfo != null && directoryInfo.Exists)
		{
			FileInfo[] files = directoryInfo.GetFiles("*" + CollectionCacheFileExtension);
			FileInfo[] array = files;
			foreach (FileInfo fi in array)
			{
				SPServer.DeleteFileOrDirectory(fi);
			}
		}
		s_CollectionCacheProvider.IncrementCacheClearCounter();
	}
}
