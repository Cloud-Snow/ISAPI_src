using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.Common.Utils.Concurrent.Reactor;
using Microsoft.Ceres.ContentEngine.Util.Collections;
using Microsoft.Ceres.ContentEngine.Util.Exceptions;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Ceres.Evaluation.DataModel;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.DataModel.Types.BuiltIn;
using Microsoft.Ceres.Evaluation.Processing;
using Microsoft.Ceres.Evaluation.Processing.Producers;
using Microsoft.Ceres.Flighting;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.ContentProcessing.Operators;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentProcessing.Evaluators;

internal class PropertyReporterEvaluator : ProducerEvaluator<PropertyReporterOperator>
{
	internal enum QueryType
	{
		GetCategories,
		GetCrawledProperty,
		CreateCrawledProperty,
		GrantAccessToCrawledProperty,
		GetManagedProperties,
		CreateManagedProperty,
		GrantAccessToManagedProperty,
		CreateMapping,
		SetManagedProperty
	}

	internal class PropertyReporterEvaluatorStats
	{
		private object reporterLock = new object();

		internal static readonly int DocBatchCount = 1000;

		internal static readonly int QueryTypesCount = 9;

		private long[] timeQuerying = new long[QueryTypesCount];

		private int[] queryCount = new int[QueryTypesCount];

		private long timeWaitingForLock;

		private long timeWaitForBlockedQueue;

		private int docCount;

		private int cacheCallsCount;

		private int cacheMissesCount;

		private int crawledPropsProcessedCount;

		private int skipSeenCrawledPropCount;

		private int notReportedCrawledPropertyCount;

		public void IncDocCount()
		{
			Interlocked.Increment(ref docCount);
		}

		public void IncLockTimeCount(long lockWait)
		{
			Interlocked.Add(ref timeWaitingForLock, lockWait);
		}

		public void IncTimeWaitForBlockedQueue(long waitTime)
		{
			Interlocked.Add(ref timeWaitForBlockedQueue, waitTime);
		}

		public void IncCacheCallsCount()
		{
			Interlocked.Increment(ref cacheCallsCount);
		}

		public void IncCacheMissesCount()
		{
			Interlocked.Increment(ref cacheMissesCount);
		}

		public void IncCrawledPropsProcessedCount()
		{
			Interlocked.Increment(ref crawledPropsProcessedCount);
		}

		public void IncSkipSeenCrawledPropCount()
		{
			Interlocked.Increment(ref skipSeenCrawledPropCount);
		}

		public void IncNotReportedCrawledPropertyCount()
		{
			Interlocked.Increment(ref notReportedCrawledPropertyCount);
		}

		public void IncQueryWatch(QueryType queryType, long ms)
		{
			Interlocked.Add(ref timeQuerying[(int)queryType], ms);
			Interlocked.Increment(ref queryCount[(int)queryType]);
		}

		public bool LogAndResetStatisticsIfNeeded(string logPrefix, string componentName)
		{
			if (docCount < DocBatchCount)
			{
				return false;
			}
			lock (reporterLock)
			{
				if (docCount < DocBatchCount)
				{
					return false;
				}
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(5001809u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, CreateLogMessage(logPrefix, componentName));
				}
				Interlocked.Exchange(ref docCount, 0);
				Interlocked.Exchange(ref cacheCallsCount, 0);
				Interlocked.Exchange(ref cacheMissesCount, 0);
				Interlocked.Exchange(ref crawledPropsProcessedCount, 0);
				Interlocked.Exchange(ref skipSeenCrawledPropCount, 0);
				Interlocked.Exchange(ref notReportedCrawledPropertyCount, 0);
				Interlocked.Exchange(ref timeWaitingForLock, 0L);
				Interlocked.Exchange(ref timeWaitForBlockedQueue, 0L);
				Interlocked.Exchange(ref timeQuerying, new long[QueryTypesCount]);
				Interlocked.Exchange(ref queryCount, new int[QueryTypesCount]);
				return true;
			}
		}

		internal string CreateLogMessage(string logPrefix, string componentName)
		{
			int reporterQueueLength = PropertyReporterProducer.ReporterQueueLength;
			string text = "Statistics: DocsProcessed={0}, LockWaitTime={23}ms, CrawledPropsProcessed={1}, CrawledPropsMoreThanOnce={2}, CrawledPropsNotReported={3}, CacheCalls={22}, CacheMisses={4}, SqlQueriesTime={5}ms.\r\nSQLTimeBreakdown: GetCategories={6}ms per {7}, GetCrawledProp={8}ms per {9}, CreateCrawledProp={10}ms per {11}, GrantAccessCrawledProp={12}ms per {13}, GetManagedProp={14}ms per {15}, CreateManagedProp={16}ms per {17}, GrantAccessManagedProp={18}ms per {19}, CreateMapping={20}ms per {21}, WaitForQ={24}ms, ReporterQueueLength={25}.";
			TimeSpan timeSpan = SumQueryTime();
			return string.Format(logPrefix + " " + componentName + " : " + text, docCount, crawledPropsProcessedCount, skipSeenCrawledPropCount, notReportedCrawledPropertyCount, cacheMissesCount, (int)timeSpan.TotalMilliseconds, (int)timeQuerying[0], queryCount[0], (int)timeQuerying[1], queryCount[1], (int)timeQuerying[2], queryCount[2], (int)timeQuerying[3], queryCount[3], (int)timeQuerying[4], queryCount[4], (int)timeQuerying[5], queryCount[5], (int)timeQuerying[6], queryCount[6], (int)timeQuerying[7], queryCount[7], cacheCallsCount, (int)timeWaitingForLock, timeWaitForBlockedQueue, reporterQueueLength);
		}

		internal void GetDocStats(out TimeSpan lockWait, out int count)
		{
			lockWait = TimeSpan.FromMilliseconds(timeWaitingForLock);
			count = docCount;
		}

		internal void GetCacheStats(out int cacheCallsCount, out int cacheMissesCount, out int crawledPropsProcessedCount, out int skipSeenCrawledPropCount, out int notReportedCrawledPropertyCount)
		{
			cacheCallsCount = this.cacheCallsCount;
			cacheMissesCount = this.cacheMissesCount;
			crawledPropsProcessedCount = this.crawledPropsProcessedCount;
			skipSeenCrawledPropCount = this.skipSeenCrawledPropCount;
			notReportedCrawledPropertyCount = this.notReportedCrawledPropertyCount;
		}

		internal void GetQueryStats(QueryType queryType, out long time, out int count)
		{
			time = timeQuerying[(int)queryType];
			count = queryCount[(int)queryType];
		}

		private TimeSpan SumQueryTime()
		{
			long num = 0L;
			for (int i = 0; i < timeQuerying.Length; i++)
			{
				num += timeQuerying[i];
			}
			return TimeSpan.FromMilliseconds(num);
		}
	}

	internal class PropertyReporterProducer : SingleOutputProducer<PropertyReporterOperator>
	{
		internal class SchemaInfo
		{
			private Dictionary<Guid, Category> cacheCreateCrawledCategories = new Dictionary<Guid, Category>();

			private readonly ISet<string> seenCrawledProperties;

			private DateTime lastRefresh = DateTime.MinValue;

			private readonly ReaderWriterLock _seenCrawledPropertiesRwLock = new ReaderWriterLock();

			private readonly ReaderWriterLock _crawledPropertyRwLock = new ReaderWriterLock();

			private readonly ReaderWriterLock _managedPropertyRwLock = new ReaderWriterLock();

			internal SchemaInfoKey Key { get; set; }

			internal Schema Schema { get; set; }

			public DateTime LastCategoryRefresh
			{
				get
				{
					return lastRefresh;
				}
				set
				{
					lastRefresh = value;
				}
			}

			public SchemaInfo(int crawledPropertiesFirstLevel)
			{
				if (crawledPropertiesFirstLevel <= 1)
				{
					seenCrawledProperties = new HashSet<string>();
				}
				else
				{
					seenCrawledProperties = new TwoLevelHashSet<string>(crawledPropertiesFirstLevel, StringComparer.InvariantCultureIgnoreCase);
				}
			}

			internal bool TryAddToSeenCrawledProperties(string name)
			{
				string item = name.ToLowerInvariant();
				try
				{
					_seenCrawledPropertiesRwLock.AcquireWriterLock(-1);
					try
					{
						if (seenCrawledProperties.Contains(item))
						{
							return false;
						}
						return seenCrawledProperties.Add(item);
					}
					finally
					{
						_seenCrawledPropertiesRwLock.ReleaseLock();
					}
				}
				catch (ApplicationException)
				{
					return false;
				}
			}

			internal bool HaveSeenProperty(string name)
			{
				string item = name.ToLowerInvariant();
				try
				{
					_seenCrawledPropertiesRwLock.AcquireReaderLock(2500);
					try
					{
						return seenCrawledProperties.Contains(item);
					}
					finally
					{
						_seenCrawledPropertiesRwLock.ReleaseLock();
					}
				}
				catch (ApplicationException)
				{
					return false;
				}
			}

			internal Category GetCategory(Guid category)
			{
				if (!(DateTime.UtcNow.Subtract(lastRefresh).TotalSeconds < 60.0))
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
					{
						ULS.SendTraceTag(4071816u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : Refreshing crawled property category cache.");
					}
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						_crawledPropertyRwLock.AcquireReaderLock(-1);
						cacheCreateCrawledCategories = Schema.GetPropSets();
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.GetCategories, stopwatch.ElapsedMilliseconds);
						_crawledPropertyRwLock.ReleaseLock();
					}
					lastRefresh = DateTime.UtcNow;
				}
				if (cacheCreateCrawledCategories.TryGetValue(category, out var value))
				{
					return value;
				}
				throw CreateException("Unable to find propset " + category, int.MinValue);
			}

			internal bool TryGetManagedProperty(out ManagedProperty property, params string[] names)
			{
				property = null;
				ManagedPropertyCollection managedPropertyCollection = null;
				Stopwatch stopwatch = new Stopwatch();
				try
				{
					if (!Schema.AreManagedPropertiesInitialized)
					{
						stopwatch.Start();
					}
					_managedPropertyRwLock.AcquireWriterLock(-1);
					managedPropertyCollection = Schema.AllManagedProperties;
				}
				finally
				{
					if (stopwatch.IsRunning)
					{
						processingStastics.IncQueryWatch(QueryType.GetManagedProperties, stopwatch.ElapsedMilliseconds);
					}
					_managedPropertyRwLock.ReleaseLock();
				}
				try
				{
					_managedPropertyRwLock.AcquireReaderLock(-1);
					foreach (string text in names)
					{
						if (managedPropertyCollection.Contains(text))
						{
							if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
							{
								ULS.SendTraceTag(5001810u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : Managed Property [{0}] already exists in schema Id [{1}].", text, Schema.GetSchemaIdForRead());
							}
							property = managedPropertyCollection[text];
							return true;
						}
					}
				}
				finally
				{
					_managedPropertyRwLock.ReleaseLock();
				}
				return false;
			}

			internal CrawledProperty GetCrawledProperty(Guid category, string name)
			{
				try
				{
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						_crawledPropertyRwLock.AcquireReaderLock(-1);
						return Schema.Database.GetCrawledProperty(Schema, category, name);
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.GetCrawledProperty, stopwatch.ElapsedMilliseconds);
						_crawledPropertyRwLock.ReleaseLock();
					}
				}
				catch (ObjectNotFoundException)
				{
					ULS.SendTraceTag(5326851u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, logPrefix + " " + componentName + " : Could not find crawled property {0} from propset {1} in schema {2} and tenant {3}. One will be created!", name, category, Schema.GetSchemaIdForRead(), Key.TenantId);
				}
				catch (DatabaseException ex2)
				{
					string message = $"Unable to query for crawled property {name}, propset {category} : {ex2.Message}";
					throw CreateException(message, ex2.SqlErrorNumber);
				}
				return null;
			}

			internal CrawledProperty CreateCrawledProperty(Guid category, string name, Category cat)
			{
				CrawledProperty result = null;
				try
				{
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						_crawledPropertyRwLock.AcquireWriterLock(-1);
						result = cat.CreateCrawledPropertyInternal(name, isNameEnum: false, category);
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.CreateCrawledProperty, stopwatch.ElapsedMilliseconds);
						_crawledPropertyRwLock.ReleaseLock();
					}
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(4071818u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : Created new crawled property {0}, propset {1}, tenant {2}", name, category, Key.TenantId);
					}
				}
				catch (InvalidNameException ex)
				{
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable))
					{
						ULS.SendTraceTag(4071819u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, logPrefix + " " + componentName + " : Failed to create crawled property {0}, propset {1}, the name is not valid: {2}", name, category, ex.Message);
					}
					return null;
				}
				catch (DatabaseException ex2)
				{
					if (ex2.SqlErrorNumber != 2627)
					{
						string message = $"Unable to create crawled property {name}, propset {category} : {ex2.Message}";
						throw CreateException(message, ex2.SqlErrorNumber);
					}
					try
					{
						Stopwatch stopwatch2 = Stopwatch.StartNew();
						try
						{
							_crawledPropertyRwLock.AcquireReaderLock(-1);
							result = cat.GetCrawledPropertyInternal(category, name);
						}
						finally
						{
							processingStastics.IncQueryWatch(QueryType.GetCrawledProperty, stopwatch2.ElapsedMilliseconds);
							_crawledPropertyRwLock.ReleaseLock();
						}
					}
					catch (ObjectNotFoundException)
					{
						string message2 = $"The system reported a violation of primary key when creating the crawled property {category}:{name}, but the property can still not be found.";
						throw CreateException(message2, int.MinValue);
					}
				}
				catch (Exception arg)
				{
					string message3 = $"Unable to create crawled property {name}, propset {category} : {arg}";
					throw CreateException(message3, int.MinValue);
				}
				return result;
			}

			internal void GrantAccessToCrawledPropertyForTenant(CrawledProperty crawledProperty)
			{
				if (!Schema.IsTenant)
				{
					return;
				}
				try
				{
					bool flag = false;
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						_crawledPropertyRwLock.AcquireWriterLock(-1);
						flag = Schema.Database.GrantAccessToCrawledPropertyForTenant(Schema.GetSchemaIdForWrite(), crawledProperty.crawledPropertyId);
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.GrantAccessToCrawledProperty, stopwatch.ElapsedMilliseconds);
						_crawledPropertyRwLock.ReleaseLock();
					}
					if (flag)
					{
						ULS.SendTraceTag(4498017u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : Granted access for tenant {0} to crawled property {1} in propset {2}", Schema.TenantId, crawledProperty.Name, crawledProperty.Propset);
					}
				}
				catch (DatabaseException ex)
				{
					if (ex.SqlErrorNumber != 2627)
					{
						string message = $"Unable to grant access to crawled property {crawledProperty.Name} for tenant {Schema.TenantId}: {ex.Message}";
						throw CreateException(message, ex.SqlErrorNumber);
					}
				}
				catch (Exception ex2)
				{
					string message2 = $"Unable to grant access to crawled property {crawledProperty.Name} for tenant {Schema.TenantId}: {ex2.Message}";
					throw CreateException(message2, int.MinValue);
				}
			}

			internal void GrantAccessToManagedPropertyForTenant(ManagedProperty managedProperty)
			{
				if (!Schema.IsTenant)
				{
					return;
				}
				try
				{
					bool flag = false;
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						_managedPropertyRwLock.AcquireWriterLock(-1);
						flag = Schema.Database.GrantAccessToManagedPropertyForTenant(Schema.GetSchemaIdForWrite(), managedProperty.PID);
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.GrantAccessToManagedProperty, stopwatch.ElapsedMilliseconds);
						_managedPropertyRwLock.ReleaseLock();
					}
					if (flag)
					{
						ULS.SendTraceTag(4498018u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : Granted access for tenant {0} to managed property Id {1}", Schema.TenantId, managedProperty.PID);
					}
				}
				catch (DatabaseException ex)
				{
					if (ex.SqlErrorNumber != 2627)
					{
						string message = $"Unable to grant access to managed property ID {managedProperty.PID} for tenant {Schema.TenantId}: {ex.Message}";
						throw CreateException(message, ex.SqlErrorNumber);
					}
				}
				catch (Exception ex2)
				{
					string message2 = $"Unable to grant access to managed property ID {managedProperty.ID} for tenant {Schema.TenantId}: {ex2.Message}";
					throw CreateException(message2, int.MinValue);
				}
			}

			internal ManagedProperty ReportManagedProperty(string name, ITypeDescriptor type, CrawledProperty crawledProperty, Category category)
			{
				ManagedDataType managedDataType = MapToManagedDataType(type);
				ManagedPropertyCollection allManagedProperties;
				ManagedProperty managedProperty;
				try
				{
					Stopwatch stopwatch = Stopwatch.StartNew();
					try
					{
						defaultSchemaInfo._managedPropertyRwLock.AcquireWriterLock(-1);
						allManagedProperties = defaultSchemaInfo.Schema.AllManagedProperties;
						managedProperty = allManagedProperties.CreateInternal(name, managedDataType);
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.CreateManagedProperty, stopwatch.ElapsedMilliseconds);
						defaultSchemaInfo._managedPropertyRwLock.ReleaseLock();
					}
					managedProperty.Queryable = category.Queryable;
					managedProperty.Searchable = category.FullTextQueriable;
					managedProperty.Retrievable = category.Retrievable;
					managedProperty.HasMultipleValues = category.MultipleValues;
					if (name.EndsWith("OWSHTML", StringComparison.OrdinalIgnoreCase) || name.EndsWith("OWSMTXT", StringComparison.OrdinalIgnoreCase))
					{
						managedProperty.MaxCharactersInPropertyStoreForRetrieval = 2097152;
					}
					if (name.EndsWith("OWSUSER", StringComparison.OrdinalIgnoreCase))
					{
						managedProperty.HasMultipleValues = true;
					}
					if (!name.EndsWith("OWSUSER", StringComparison.OrdinalIgnoreCase))
					{
						managedProperty.SafeForAnonymous = true;
					}
					managedProperty.UpdateInternal(checkSecurity: false);
					if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
					{
						ULS.SendTraceTag(4071824u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : Created new managed property {0}, type {1}", name, managedDataType);
					}
					if (Schema.IsCentralAdmin && !Schema.Database.SqlConfig.HasTable("MSSManagedPropertyAccess"))
					{
						Stopwatch stopwatch2 = Stopwatch.StartNew();
						try
						{
							_managedPropertyRwLock.AcquireWriterLock(-1);
							Schema.Database.SetManagedPropertyInternal(managedProperty.PID, managedProperty.noDelete, managedProperty.noMap, hidden: true, managedProperty.isReadOnly);
						}
						finally
						{
							processingStastics.IncQueryWatch(QueryType.SetManagedProperty, stopwatch2.ElapsedMilliseconds);
							_managedPropertyRwLock.ReleaseLock();
						}
					}
				}
				catch (DatabaseException ex)
				{
					if (ex.SqlErrorNumber != 2627)
					{
						string message = $"Unable to create managed property {name}: {ex.Message}";
						throw CreateException(message, ex.SqlErrorNumber);
					}
					Stopwatch stopwatch3 = Stopwatch.StartNew();
					try
					{
						defaultSchemaInfo._managedPropertyRwLock.AcquireWriterLock(-1);
						defaultSchemaInfo.Schema.ResetManagedProperties();
						allManagedProperties = defaultSchemaInfo.Schema.AllManagedProperties;
					}
					finally
					{
						defaultSchemaInfo._managedPropertyRwLock.ReleaseLock();
						processingStastics.IncQueryWatch(QueryType.GetManagedProperties, stopwatch3.ElapsedMilliseconds);
					}
					bool flag = false;
					try
					{
						defaultSchemaInfo._managedPropertyRwLock.AcquireReaderLock(-1);
						flag = allManagedProperties.Contains(name);
					}
					finally
					{
						defaultSchemaInfo._managedPropertyRwLock.ReleaseLock();
					}
					if (!flag)
					{
						if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
						{
							ULS.SendTraceTag(5326852u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : Managed property {3} not found. Default schema has {0} managed properties, tenant schema {1} without modifications:[{4}] and has {2} managed properties.", allManagedProperties.Count, Schema.GetSchemaIdForRead(), Schema.AllManagedProperties.Count, name, Schema.IsTenantWithoutModifications);
						}
						string message2 = $"The system reported a violation of primary key when creating the managed property {name}, but the property can still not be found.";
						throw CreateException(message2, int.MinValue);
					}
					managedProperty = allManagedProperties[name];
				}
				catch (Exception ex2)
				{
					string message3 = $"Unable to create managed property {name}: {ex2.Message}";
					throw CreateException(message3, int.MinValue);
				}
				try
				{
					Mapping mapping = new Mapping();
					mapping.CrawledPropset = crawledProperty.Propset;
					mapping.CrawledPropertyName = crawledProperty.name;
					mapping.ManagedPid = managedProperty.PID;
					Mapping mapping2 = mapping;
					Stopwatch stopwatch4 = Stopwatch.StartNew();
					try
					{
						defaultSchemaInfo._managedPropertyRwLock.AcquireWriterLock(-1);
						MappingCollection mappings = managedProperty.GetMappings();
						if (!mappings.Contains(mapping2))
						{
							mappings.Add(mapping2);
							managedProperty.SetMappingsInternal(mappings);
						}
					}
					finally
					{
						processingStastics.IncQueryWatch(QueryType.CreateMapping, stopwatch4.ElapsedMilliseconds);
						defaultSchemaInfo._managedPropertyRwLock.ReleaseLock();
					}
				}
				catch (DatabaseException ex3)
				{
					if (ex3.SqlErrorNumber != 2601 && ex3.SqlErrorNumber != 2627)
					{
						string message4 = $"Unable to create property mapping from {name} to {crawledProperty.Name} : {ex3.Message}";
						throw CreateException(message4, ex3.SqlErrorNumber);
					}
				}
				catch (Exception ex4)
				{
					string message5 = $"Unable to create property mapping from {name} to {crawledProperty.Name} : {ex4.Message}";
					throw CreateException(message5, int.MinValue);
				}
				return managedProperty;
			}

			public override bool Equals(object obj)
			{
				if (obj == null)
				{
					return false;
				}
				if (!(obj is SchemaInfo schemaInfo))
				{
					return false;
				}
				return Key.Equals(schemaInfo.Key);
			}

			public override int GetHashCode()
			{
				return Key.GetHashCode();
			}
		}

		internal class SchemaInfoKey
		{
			internal Guid TenantId { get; set; }

			public override bool Equals(object obj)
			{
				if (obj == null)
				{
					return false;
				}
				if (!(obj is SchemaInfoKey schemaInfoKey))
				{
					return false;
				}
				return schemaInfoKey.TenantId == TenantId;
			}

			public override int GetHashCode()
			{
				return TenantId.GetHashCode();
			}
		}

		private class BucketInfo
		{
			public string Name { get; set; }

			public ITypeDescriptor Type { get; set; }
		}

		private class RecordInfo
		{
			public Guid TenantID { get; set; }

			public IList<BucketInfo> BucketFields { get; set; }

			public Guid CorrelationID { get; set; }

			public RecordInfo(Guid id)
			{
				TenantID = id;
				BucketFields = new List<BucketInfo>();
			}
		}

		private const int SqlViolationOfUniqueIndex = 2601;

		private const int SqlViolationOfPrimaryKey = 2627;

		private const int True = 1;

		private const int False = 0;

		private static LRUCache<SchemaInfoKey, SchemaInfo> schemaCache;

		private static string logPrefix;

		private static readonly string componentName = typeof(PropertyReporterProducer).Name;

		private static SearchServiceApplication searchApp = null;

		private static SchemaInfo defaultSchemaInfo;

		private int tenantIdFieldIndex = -1;

		private int[] bucketFieldPositions;

		private static DateTime now;

		private static PropertyReporterEvaluatorStats processingStastics = new PropertyReporterEvaluatorStats();

		private static long procssedDocs;

		private static long elapsedMS;

		private static Reactor<RecordInfo> _reactor;

		private static BlockingReactorQueue<RecordInfo> _reactorQueue;

		private static int _isInitialized = 0;

		private static int _managedPropertiesFirstLevelCacheSize;

		private static int _crawledPropertiesFirstLevelCacheSize;

		private static short _schemaCacheSize;

		private static readonly object staticLock = new object();

		private static readonly HashSet<int> TransientSqlErrors = new HashSet<int> { -1, 2, 53, 233, 3906, 10061 };

		private static readonly Guid progressGuid = new Guid("810D9028-FDF1-4139-989A-87E93208B100");

		private static object loggerLock = new object();

		internal static int ReporterQueueLength => _reactorQueue.Count;

		internal PropertyReporterProducer(IEvaluationContext context)
		{
			logPrefix = context.GetEvaluationConfig().LogPrefix;
			if (!AreGlobalsInitialized())
			{
				if (base.Operator == null)
				{
					InitNoOperator();
				}
				else
				{
					InitWithOperator();
				}
				Interlocked.CompareExchange(ref _reactorQueue, new BlockingReactorQueue<RecordInfo>(50000, Blocked), null);
				Interlocked.CompareExchange(ref _reactor, new Reactor<RecordInfo>(ReportProperties, ErrorHandler, _reactorQueue, new ThreadPoolReactorPolicy<RecordInfo>()), null);
			}
		}

		private void InitWithOperator()
		{
			_managedPropertiesFirstLevelCacheSize = base.Operator.ManagedPropertiesFirstLevelCacheSize;
			_crawledPropertiesFirstLevelCacheSize = base.Operator.CrawledPropertiesFirstLevelCacheSize;
			_schemaCacheSize = (short)base.Operator.SchemaCacheSize;
		}

		private static void InitNoOperator()
		{
			_managedPropertiesFirstLevelCacheSize = 10;
			_crawledPropertiesFirstLevelCacheSize = 10;
			_schemaCacheSize = 10;
		}

		protected override void Initialize()
		{
			base.Initialize();
			lock (staticLock)
			{
				if (searchApp == null)
				{
					InitSearchApp();
				}
				if (schemaCache == null)
				{
					InitSchemaCache();
				}
			}
			List<int> list = new List<int>();
			for (int i = 0; i < base.InputProperties.RecordSetType.RecordType.Count; i++)
			{
				if (base.InputProperties.RecordSetType.RecordType[i].Type == BuiltInTypes.BucketType)
				{
					list.Add(i);
				}
			}
			bucketFieldPositions = list.ToArray();
			if (!string.IsNullOrEmpty(base.Operator.TenantIdField))
			{
				tenantIdFieldIndex = base.InputProperties.RecordSetType.RecordType.Position(base.Operator.TenantIdField);
			}
		}

		private static bool AreGlobalsInitialized()
		{
			return Interlocked.CompareExchange(ref _isInitialized, 1, 0) == 1;
		}

		private static void InitializeSearchAppIfNeeded()
		{
			SearchServiceApplication searchServiceApplication = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(CtsSharepointEvaluatorBinder.LocalNode);
			if (!(searchApp != null) || !object.ReferenceEquals(searchApp, searchServiceApplication))
			{
				ULS.SendTraceTag(4071810u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, logPrefix + " " + componentName + " : SSA object has changed");
				searchApp = searchServiceApplication;
				if (searchApp == null)
				{
					throw new EvaluationException("Unable to locate Search Service Application");
				}
			}
		}

		private static void InitSearchApp()
		{
			searchApp = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetSearchServiceApplication(CtsSharepointEvaluatorBinder.LocalNode);
			if (searchApp == null)
			{
				throw new EvaluationException("Unable to locate Search Service Application");
			}
		}

		private static void InitSchemaCache()
		{
			if (searchApp == null)
			{
				InitSearchApp();
			}
			Schema schema = new Schema(searchApp, includeHiddenProperties: true);
			schema.ManagedPropertiesFirstLevelCount = _managedPropertiesFirstLevelCacheSize;
			Schema schema2 = schema;
			SchemaInfoKey schemaInfoKey = new SchemaInfoKey();
			schemaInfoKey.TenantId = Guid.Empty;
			SchemaInfoKey key = schemaInfoKey;
			SchemaInfo schemaInfo = new SchemaInfo(_crawledPropertiesFirstLevelCacheSize);
			schemaInfo.Key = key;
			schemaInfo.Schema = schema2;
			SchemaInfo schemaInfo2 = schemaInfo;
			defaultSchemaInfo = schemaInfo2;
			schemaCache = new LRUCache<SchemaInfoKey, SchemaInfo>(_schemaCacheSize);
		}

		private Guid GetTenantIdFromRecord(IRecord r)
		{
			Guid result = Guid.Empty;
			if (tenantIdFieldIndex >= 0 && !Fields.IsNull(r[tenantIdFieldIndex]))
			{
				result = ((IGuidField)r[tenantIdFieldIndex]).PrimitiveGuidValue;
			}
			return result;
		}

		private static SchemaInfo GetSchemaInfoFromTenantId(Guid tenantId)
		{
			if (defaultSchemaInfo == null)
			{
				InitSchemaCache();
			}
			if (tenantId == Guid.Empty)
			{
				return defaultSchemaInfo;
			}
			SchemaInfoKey key = new SchemaInfoKey
			{
				TenantId = tenantId
			};
			processingStastics.IncCacheCallsCount();
			lock (staticLock)
			{
				Lazy<SchemaInfo> item = new Lazy<SchemaInfo>(() => CreateSchemaInfo(key));
				return schemaCache.GetOrAdd(key, item);
			}
		}

		private static SchemaInfo CreateSchemaInfo(SchemaInfoKey key)
		{
			processingStastics.IncCacheMissesCount();
			Schema schema = new Schema(searchApp, includeHiddenProperties: true, schemaSpecificManagedPropertiesOnly: true, key.TenantId, Guid.Empty);
			schema.ManagedPropertiesFirstLevelCount = _managedPropertiesFirstLevelCacheSize;
			Schema schema2 = schema;
			SchemaInfo schemaInfo = new SchemaInfo(_crawledPropertiesFirstLevelCacheSize);
			schemaInfo.Key = key;
			schemaInfo.Schema = schema2;
			return schemaInfo;
		}

		private static void ReportProperties(RecordInfo info)
		{
			Stopwatch stopwatch = Stopwatch.StartNew();
			TryReportCrawledProperties(info);
			Interlocked.Add(ref elapsedMS, stopwatch.ElapsedMilliseconds);
			Interlocked.Increment(ref procssedDocs);
			MaybeLogReportProgress();
		}

		private static void MaybeLogReportProgress()
		{
			if (procssedDocs < 1000)
			{
				return;
			}
			lock (loggerLock)
			{
				if (procssedDocs >= 1000)
				{
					long num = Interlocked.Exchange(ref procssedDocs, 0L);
					long num2 = Interlocked.Exchange(ref elapsedMS, 0L);
					ULS.CorrelationStart(progressGuid);
					double num3 = num2 / num;
					TimeSpan timeSpan = TimeSpan.FromMilliseconds(num2);
					ULS.SendTraceTag(6050121u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, $"{logPrefix} {componentName} : Processed {num} docs in {timeSpan} with average of {num3} ms per task");
					ULS.CorrelationEnd();
				}
			}
		}

		public override void ProcessRecord(IRecord record)
		{
			try
			{
				if (!VariantConfigurationCache.IsFeatureEnabled(ExpFeatureId.SchemaRedesignDisablePropertyReporter, GetTenantIdFromRecord(record).ToString()) && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo())
				{
					RecordInfo info = CreateRecordInfo(record);
					AddRecordInfoToQueue(info);
				}
				SetNextRecord(record);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(6050122u, ULSCat.msoulscat_SEARCH_ContentProcessing, ex, "{0}: Error when creating property record info. ", logPrefix);
				throw;
			}
		}

		private static void AddRecordInfoToQueue(RecordInfo info)
		{
			if (info.BucketFields.Count > 0)
			{
				Stopwatch stopwatch = Stopwatch.StartNew();
				_reactor.RunAsync(info);
				processingStastics.IncTimeWaitForBlockedQueue(stopwatch.ElapsedMilliseconds);
			}
			processingStastics.IncDocCount();
		}

		private RecordInfo CreateRecordInfo(IRecord record)
		{
			Guid tenantIdFromRecord = GetTenantIdFromRecord(record);
			Stopwatch stopwatch = Stopwatch.StartNew();
			SchemaInfo schemaInfoFromTenantId = GetSchemaInfoFromTenantId(tenantIdFromRecord);
			processingStastics.IncLockTimeCount(stopwatch.ElapsedMilliseconds);
			RecordInfo recordInfo = new RecordInfo(tenantIdFromRecord);
			recordInfo.CorrelationID = ULS.CorrelationGet();
			for (int i = 0; i < bucketFieldPositions.Length; i++)
			{
				IBucketField bucketField = (IBucketField)record[bucketFieldPositions[i]];
				for (int j = 0; j < bucketField.FieldCount; j++)
				{
					if (ShouldQueueProperty(schemaInfoFromTenantId, bucketField.Name(j)))
					{
						ULS.SendTraceTag(6050123u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, "{0}: Queuing unseen property {1}", logPrefix, bucketField.Name(j));
						recordInfo.BucketFields.Add(new BucketInfo
						{
							Name = bucketField.Name(j),
							Type = bucketField.GetType(j)
						});
					}
				}
			}
			return recordInfo;
		}

		private bool ShouldQueueProperty(SchemaInfo schemaInfo, string bucketName)
		{
			if (!CheckFieldName(bucketName, out var category, out var _))
			{
				return false;
			}
			if (!ShouldAutoCreateCrawledProperties(category, out var _))
			{
				return false;
			}
			return !schemaInfo.HaveSeenProperty(bucketName);
		}

		private static void ErrorHandler(RecordInfo info, Exception e)
		{
			ULS.SendExceptionTag(6050124u, ULSCat.msoulscat_SEARCH_ContentProcessing, e, "{0}: Error when reporting properties. ", logPrefix);
		}

		private static void Blocked(object sender, TimeSpan timeSpan)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(6050125u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "{0}: Adding to queue was blocked for {1}", logPrefix, timeSpan);
			}
		}

		private static void TryReportCrawledProperties(RecordInfo recordInfo)
		{
			InitializeSearchAppIfNeeded();
			now = DateTime.UtcNow;
			if (recordInfo != null)
			{
				ULS.CorrelationStart(recordInfo.CorrelationID);
				SchemaInfo schemaInfoFromTenantId = GetSchemaInfoFromTenantId(recordInfo.TenantID);
				foreach (BucketInfo bucketField in recordInfo.BucketFields)
				{
					TryReportIfUnseenCrawledProperty(schemaInfoFromTenantId, bucketField);
				}
			}
			processingStastics.LogAndResetStatisticsIfNeeded(logPrefix, componentName);
		}

		private static void TryReportIfUnseenCrawledProperty(SchemaInfo schemaInfo, BucketInfo bucket)
		{
			if (schemaInfo.TryAddToSeenCrawledProperties(bucket.Name))
			{
				ULS.SendTraceTag(6050126u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, "{0}: Trying to report unseen property {1}", logPrefix, bucket.Name);
				TryReportCrawledProperty(schemaInfo, bucket.Name, bucket.Type);
			}
			else
			{
				ULS.SendTraceTag(6050127u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, "{0}: Not reporting seen property {1}", logPrefix, bucket.Name);
				processingStastics.IncSkipSeenCrawledPropCount();
			}
		}

		private static void TryReportCrawledProperty(SchemaInfo schemaInfo, string bucketName, ITypeDescriptor bucketType)
		{
			try
			{
				if (CheckFieldName(bucketName, out var category, out var propertyName))
				{
					ReportCrawledProperty(schemaInfo, category, propertyName, bucketName, bucketType);
				}
			}
			catch (Exception ex)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium))
				{
					ULS.SendTraceTag(6050128u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "{0}: {1}. {2}", logPrefix, ex.Message, ex.ToString());
				}
			}
		}

		private static bool CheckFieldName(string name, out Guid category, out string propertyName)
		{
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(4071812u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : Checking field {0}", name);
			}
			category = Guid.Empty;
			propertyName = null;
			if (string.IsNullOrEmpty(name))
			{
				return false;
			}
			string[] array = name.Split(':');
			if (array.Length < 2)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
				{
					ULS.SendTraceTag(4071813u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : {0} does not have two parts", name);
				}
				return false;
			}
			if (!Guid.TryParse(array[0], out category))
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
				{
					ULS.SendTraceTag(4071814u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : {0} first part is not Guid", name);
				}
				return false;
			}
			propertyName = string.Empty;
			for (int i = 1; i < array.Length; i++)
			{
				if (i > 1)
				{
					propertyName += ":";
				}
				propertyName += array[i];
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
			{
				ULS.SendTraceTag(4071815u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : {0} propertyname is {1}", name, propertyName);
			}
			return true;
		}

		private static bool ShouldAutoCreateCrawledProperties(Guid category, out Category categoryRet)
		{
			categoryRet = defaultSchemaInfo.GetCategory(category);
			if (categoryRet == null)
			{
				return false;
			}
			return categoryRet.DiscoverNewProperties;
		}

		private static Exception CreateException(string message, int errorNumber)
		{
			string text = ((errorNumber == int.MinValue) ? message : $"{message}. Sql Error Code {errorNumber}");
			if (TransientSqlErrors.Contains(errorNumber))
			{
				return CtsProcessingErrors.CreateError(3130, text);
			}
			return CtsProcessingErrors.CreateError(3131, text);
		}

		private static void ReportCrawledProperty(SchemaInfo schemaInfo, Guid category, string name, string fullName, ITypeDescriptor type)
		{
			if (!ShouldAutoCreateCrawledProperties(category, out var categoryRet))
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx))
				{
					ULS.SendTraceTag(4071817u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.VerboseEx, logPrefix + " " + componentName + " : Crawled properties should not be auto created for category {0}", category);
				}
				processingStastics.IncNotReportedCrawledPropertyCount();
				return;
			}
			processingStastics.IncCrawledPropsProcessedCount();
			if (!string.IsNullOrEmpty(name) && name.StartsWith("#"))
			{
				name = name.Substring(1);
			}
			CrawledProperty crawledProperty = schemaInfo.GetCrawledProperty(category, name);
			if (crawledProperty == null)
			{
				crawledProperty = schemaInfo.CreateCrawledProperty(category, name, categoryRet);
				if (crawledProperty == null)
				{
					return;
				}
			}
			schemaInfo.GrantAccessToCrawledPropertyForTenant(crawledProperty);
			if (categoryRet.AutoCreateNewManagedProperties)
			{
				ManagedProperty managedProperty = ReportManagedProperty(schemaInfo, name, type, crawledProperty, categoryRet);
				if (managedProperty != null)
				{
					schemaInfo.GrantAccessToManagedPropertyForTenant(managedProperty);
				}
			}
			else if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(4071820u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, logPrefix + " " + componentName + " : Category {0} is not configured to auto create managed properties.", category);
			}
		}

		private static ManagedProperty ReportManagedProperty(SchemaInfo schemaInfo, string propertyName, ITypeDescriptor type, CrawledProperty crawledProperty, Category category)
		{
			string text = AutoCreatedPropertyUtils.CrawledPropertyNameToManagedPropertyName(propertyName);
			ManagedDataType managedDataType = MapToManagedDataType(type);
			if (managedDataType != ManagedDataType.Text)
			{
				if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable))
				{
					ULS.SendTraceTag(4071821u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, logPrefix + " " + componentName + " : Unable to create managed property {0}. The type {1} is not supported. Only Text is supported.", text, type);
				}
				return null;
			}
			string text2 = text;
			if (defaultSchemaInfo.TryGetManagedProperty(out var property, text, text2))
			{
				return property;
			}
			if (schemaInfo.TryGetManagedProperty(out property, text, text2))
			{
				return property;
			}
			return schemaInfo.ReportManagedProperty(text, type, crawledProperty, category);
		}

		private static ManagedDataType MapToManagedDataType(ITypeDescriptor type)
		{
			if (type == BuiltInTypes.BlobType)
			{
				return ManagedDataType.Binary;
			}
			if (type == BuiltInTypes.BooleanType)
			{
				return ManagedDataType.YesNo;
			}
			if (type == BuiltInTypes.DateTimeType)
			{
				return ManagedDataType.DateTime;
			}
			if (type == BuiltInTypes.DecimalType)
			{
				return ManagedDataType.Decimal;
			}
			if (type == BuiltInTypes.DoubleType)
			{
				return ManagedDataType.Double;
			}
			if (type == BuiltInTypes.GuidType)
			{
				return ManagedDataType.Text;
			}
			if (type == BuiltInTypes.Int32Type)
			{
				return ManagedDataType.Integer;
			}
			if (type == BuiltInTypes.Int64Type)
			{
				return ManagedDataType.Integer;
			}
			if (type == BuiltInTypes.StringType)
			{
				return ManagedDataType.Text;
			}
			if (type is ListType)
			{
				ListType listType = type as ListType;
				ITypeDescriptor type2 = listType.GenericArguments[0];
				ManagedDataType managedDataType = MapToManagedDataType(type2);
				if (managedDataType != ManagedDataType.Unsupported)
				{
					return managedDataType;
				}
			}
			if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable))
			{
				ULS.SendTraceTag(4071825u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Monitorable, logPrefix + " " + componentName + " : Unsupported type {0} when converting to managed type.", type.TypeName);
			}
			return ManagedDataType.Unsupported;
		}
	}

	protected override IRecordProducer GetProducer(PropertyReporterOperator op, IRecordSetTypeDescriptor type, IEvaluationContext context)
	{
		return new PropertyReporterProducer(context);
	}
}
