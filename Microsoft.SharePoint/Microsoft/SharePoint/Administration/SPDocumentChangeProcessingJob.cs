using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[Guid("49d3a870-7f4c-438c-a0a4-fd33918e8f12")]
internal abstract class SPDocumentChangeProcessingJob : SPContentDatabaseJobDefinition
{
	[Serializable]
	internal class SPDocPageToken
	{
		private Stack<Tuple<Guid, Guid, Guid, Guid>> m_folderPageStack = new Stack<Tuple<Guid, Guid, Guid, Guid>>();

		public Stack<Tuple<Guid, Guid, Guid, Guid>> FolderEnumStack => m_folderPageStack;

		public SPChangeToken ChangeToken { get; set; }

		internal SPDocPageToken()
		{
		}

		public static SPDocPageToken Parse(string str)
		{
			if (str == null)
			{
				return new SPDocPageToken();
			}
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			using MemoryStream memoryStream = new MemoryStream(Convert.FromBase64String(str));
			memoryStream.Position = 0L;
			return (SPDocPageToken)binaryFormatter.Deserialize(memoryStream);
		}

		public string ToProgressString(SPContentDatabase db)
		{
			if (ChangeToken == null)
			{
				return string.Format(CultureInfo.InvariantCulture, "[CorrelationId={0}][DB={1}]STARTING", new object[2]
				{
					ULS.CorrelationGetVisibleID(),
					db.Name
				});
			}
			return string.Format(CultureInfo.InvariantCulture, "[CorrelationId={0}][DB={1}][Token={2}]", new object[3]
			{
				ULS.CorrelationGetVisibleID(),
				db.Name,
				ChangeToken
			});
		}

		public override string ToString()
		{
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			using MemoryStream memoryStream = new MemoryStream();
			binaryFormatter.Serialize(memoryStream, this);
			return Convert.ToBase64String(memoryStream.ToArray());
		}
	}

	private class SPDocToProcess
	{
		private Guid m_siteId;

		private Guid m_webId;

		private Guid m_docId;

		private DateTime m_changedUTCTime = DateTime.MaxValue;

		public DateTime ChangeTime => m_changedUTCTime;

		public Guid SiteId => m_siteId;

		public Guid WebId => m_webId;

		public Guid DocId => m_docId;

		public SPDocToProcess(Guid siteId, Guid webId, Guid docId, DateTime changedTimeUTC)
		{
			m_changedUTCTime = changedTimeUTC;
			m_siteId = siteId;
			m_webId = webId;
			m_docId = docId;
		}
	}

	private class SPDocToProcessComparer : Comparer<SPDocToProcess>
	{
		public override int Compare(SPDocToProcess doc1, SPDocToProcess doc2)
		{
			int num = doc1.SiteId.CompareTo(doc2.SiteId);
			if (num != 0)
			{
				return num;
			}
			num = doc1.WebId.CompareTo(doc2.WebId);
			if (num != 0)
			{
				return num;
			}
			return doc1.DocId.CompareTo(doc2.DocId);
		}
	}

	[Persisted]
	private string m_uniqueTokenName;

	public sealed override bool EnableBackup => true;

	public override string DisplayName => null;

	protected SPDocumentChangeProcessingJob()
	{
	}

	protected SPDocumentChangeProcessingJob(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
		m_uniqueTokenName = GetUniqueTokenName(GetType());
	}

	protected abstract void Process(SPFileSlim doc);

	protected abstract SPChangeQuery CreateChangeQuery();

	internal abstract void OnError(SPContentDatabase database, Guid siteId, Guid docId, int histVersion, Exception ex);

	internal abstract void OnError(SPContentDatabase database, Guid siteId, Guid docId, SPFileLevel level, Exception ex);

	internal virtual void OnDocProcessingStarting(Guid siteId, Guid docId, DateTime enqueueTime)
	{
	}

	protected abstract SPSqlCommand CreateEnumerationQuery(SPContentDatabase database, Guid siteId, Guid parentId, Guid lastDocId);

	protected abstract SPSqlCommand CreateCurrentFileStreamQuery(SPContentDatabase database, Guid siteId, Guid docId);

	protected abstract SPSqlCommand CreateHistoricalFileStreamQuery(Guid siteId, Guid docId, int lastHistVersion);

	protected virtual bool CanExecute(SPContentDatabase db, SPJobState jobState)
	{
		if (SPContentDatabaseJobDefinition.CanProcessContentDatabase(db) && db.SupportsDocProcessTimerJobStorProcs && db.SupportsDocProcessTimerJobTVFs)
		{
			return !jobState.ShouldStop;
		}
		return false;
	}

	public override void Execute(SPContentDatabase db, SPJobState jobState)
	{
		if (!CanExecute(db, jobState))
		{
			return;
		}
		SPDocPageToken token = null;
		try
		{
			token = SPDocPageToken.Parse(db.GetDatabaseInformation(m_uniqueTokenName));
			DateTime dateTime = DateTime.Now + new TimeSpan(0, base.JobRunTime, 0);
			SortedSet<SPDocToProcess> docs = null;
			bool hasMoreChanges;
			do
			{
				hasMoreChanges = true;
				if (token.FolderEnumStack.Count != 0)
				{
					GetNextFolderBatch(db, ref token, out docs);
				}
				else
				{
					GetNextChangeBatch(db, ref token, out docs, out hasMoreChanges);
					if (!hasMoreChanges)
					{
						ULS.SendTraceTag(4257669u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[{0}] Up to date on changes in {1}", GetType().FullName, db.Name);
					}
				}
				ProcessDocs(db, docs);
			}
			while (DateTime.Now < dateTime && (hasMoreChanges || token.FolderEnumStack.Count != 0) && CanExecute(db, jobState));
			db.SetDatabaseInformation(m_uniqueTokenName, token.ToString());
		}
		finally
		{
			ULS.SendTraceTag(4257670u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "[{0}] Progress: {1} Goal: [{2}]", GetType().FullName, token.ToProgressString(db), db.CurrentChangeToken.ToString());
		}
	}

	public DateTime GetLastProcessedFileDTM(SPContentDatabase db)
	{
		if (db == null)
		{
			throw new ArgumentNullException("db");
		}
		SPDocPageToken sPDocPageToken = SPDocPageToken.Parse(db.GetDatabaseInformation(m_uniqueTokenName));
		if (sPDocPageToken != null)
		{
			SPChangeToken changeToken = sPDocPageToken.ChangeToken;
			if (changeToken != null)
			{
				return changeToken.ChangeTime;
			}
		}
		return DateTime.MinValue;
	}

	private void GetNextFolderBatch(SPContentDatabase db, ref SPDocPageToken token, out SortedSet<SPDocToProcess> docs)
	{
		docs = new SortedSet<SPDocToProcess>(new SPDocToProcessComparer());
		int num = 0;
		while (num < base.FetchLimit && token.FolderEnumStack.Count > 0)
		{
			Tuple<Guid, Guid, Guid, Guid> tuple = token.FolderEnumStack.Pop();
			Guid item = tuple.Item1;
			Guid item2 = tuple.Item2;
			Guid item3 = tuple.Item3;
			Guid item4 = tuple.Item4;
			SPSqlRowset sPSqlRowset = null;
			using (SPSqlCommand sPSqlCommand = CreateEnumerationQuery(db, item, item3, item4))
			{
				sPSqlRowset = db.SqlSession.ExecuteReaderWithValues(sPSqlCommand)[0];
				num += sPSqlRowset.RowCount;
			}
			if (sPSqlRowset.RowCount == 0)
			{
				continue;
			}
			for (int i = 0; i < sPSqlRowset.RowCount; i++)
			{
				if (sPSqlRowset.GetValue<bool>(i, 2))
				{
					token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(item, sPSqlRowset.GetValue<Guid>(i, 0), sPSqlRowset.GetValue<Guid>(i, 1), Guid.Empty));
				}
				else
				{
					docs.Add(new SPDocToProcess(item, sPSqlRowset.GetValue<Guid>(i, 0), sPSqlRowset.GetValue<Guid>(i, 1), DateTime.UtcNow));
				}
			}
			token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(item, item2, item3, sPSqlRowset.GetValue<Guid>(sPSqlRowset.RowCount - 1, 1)));
		}
	}

	private static bool IsValidContainerChange(SPChangeType t)
	{
		if (t != SPChangeType.Add && t != SPChangeType.Restore && t != SPChangeType.Rename)
		{
			return t == SPChangeType.MoveInto;
		}
		return true;
	}

	private void GetNextChangeBatch(SPContentDatabase db, ref SPDocPageToken token, out SortedSet<SPDocToProcess> docs, out bool hasMoreChanges)
	{
		docs = new SortedSet<SPDocToProcess>(new SPDocToProcessComparer());
		SPChangeQuery sPChangeQuery = CreateChangeQuery();
		if (token.ChangeToken != null)
		{
			sPChangeQuery.ChangeTokenStart = token.ChangeToken;
		}
		else if (SPFarm.CheckFlag(ServerDebugFlags.StartAVSyncJobAtBeginningOfCL))
		{
			sPChangeQuery.ChangeTokenStart = null;
		}
		else
		{
			SPChangeToken changeTokenStart = (token.ChangeToken = db.CurrentChangeToken);
			sPChangeQuery.ChangeTokenStart = changeTokenStart;
		}
		SPChangeCollection changes = db.GetChanges(sPChangeQuery);
		hasMoreChanges = changes.Count != 0;
		foreach (SPChange item in changes)
		{
			try
			{
				if (item is SPChangeSite)
				{
					if (IsValidContainerChange(item.ChangeType))
					{
						token.ChangeToken = item.ChangeToken;
						token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(item.SiteId, Guid.Empty, Guid.Empty, Guid.Empty));
						break;
					}
				}
				else if (item is SPChangeWeb)
				{
					if (IsValidContainerChange(item.ChangeType))
					{
						SPChangeWeb sPChangeWeb = item as SPChangeWeb;
						token.ChangeToken = item.ChangeToken;
						token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(sPChangeWeb.SiteId, sPChangeWeb.Id, sPChangeWeb.RootFolderId, Guid.Empty));
						break;
					}
				}
				else if (item is SPChangeList)
				{
					if (IsValidContainerChange(item.ChangeType))
					{
						SPChangeList sPChangeList = item as SPChangeList;
						token.ChangeToken = item.ChangeToken;
						token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(sPChangeList.SiteId, sPChangeList.WebId, sPChangeList.RootFolderId, Guid.Empty));
						break;
					}
				}
				else if (item is SPChangeItem)
				{
					SPChangeItem sPChangeItem = item as SPChangeItem;
					if (sPChangeItem.DocsType == SPFileSystemObjectType.File)
					{
						docs.Add(new SPDocToProcess(sPChangeItem.SiteId, sPChangeItem.WebId, sPChangeItem.UniqueId, sPChangeItem.Time));
					}
					else if (sPChangeItem.DocsType == SPFileSystemObjectType.Folder)
					{
						if (IsValidContainerChange(item.ChangeType))
						{
							token.ChangeToken = item.ChangeToken;
							token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(sPChangeItem.SiteId, sPChangeItem.WebId, sPChangeItem.UniqueId, Guid.Empty));
							break;
						}
					}
					else
					{
						ULS.SendTraceTag(4257671u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "[{0}] Could not process change number {1} with type {2} on {3}", GetType().FullName, item.ChangeNumber, item.ChangeType, db.Name);
					}
				}
				else if (item is SPChangeFolder)
				{
					if (IsValidContainerChange(item.ChangeType))
					{
						SPChangeFolder sPChangeFolder = item as SPChangeFolder;
						token.ChangeToken = item.ChangeToken;
						token.FolderEnumStack.Push(new Tuple<Guid, Guid, Guid, Guid>(sPChangeFolder.SiteId, sPChangeFolder.WebId, sPChangeFolder.UniqueId, Guid.Empty));
						break;
					}
				}
				else if (item is SPChangeFile)
				{
					SPChangeFile sPChangeFile = item as SPChangeFile;
					docs.Add(new SPDocToProcess(sPChangeFile.SiteId, sPChangeFile.WebId, sPChangeFile.UniqueId, sPChangeFile.Time));
				}
				else
				{
					ULS.SendTraceTag(4257672u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "[{0}] Could not process change number {1} with type {2} on {3}", GetType().FullName, item.ChangeNumber, item.ChangeType, db.Name);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4257673u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "[{0}] Could not process change number {1} on {2}. {3}", GetType().FullName, item.ChangeNumber, db.Name, ex);
			}
			token.ChangeToken = item.ChangeToken;
		}
	}

	private void ProcessDocs(SPContentDatabase database, SortedSet<SPDocToProcess> docs)
	{
		foreach (SPDocToProcess doc3 in docs)
		{
			try
			{
				OnDocProcessingStarting(doc3.SiteId, doc3.DocId, doc3.ChangeTime);
				List<SPSqlRowset> list = null;
				using (SPSqlCommand sPSqlCommand = CreateCurrentFileStreamQuery(database, doc3.SiteId, doc3.DocId))
				{
					list = database.SqlSession.ExecuteReaderWithValues(sPSqlCommand);
				}
				if (list[0].RowCount != 1)
				{
					continue;
				}
				string fileUrl = "/" + list[0].GetValue<string>(0, 0);
				for (int i = 0; i < list[1].RowCount; i++)
				{
					byte value = list[1].GetValue<byte>(i, 0);
					try
					{
						SPFileSlim doc = new SPFileSlim(database.Name, doc3.SiteId, doc3.DocId, fileUrl, (SPFileLevel)value, 0);
						Process(doc);
					}
					catch (Exception ex)
					{
						OnError(database, doc3.SiteId, doc3.DocId, (SPFileLevel)value, ex);
					}
				}
				int lastHistVersion = 0;
				while (true)
				{
					using (SPSqlCommand sPSqlCommand2 = CreateHistoricalFileStreamQuery(doc3.SiteId, doc3.DocId, lastHistVersion))
					{
						list = database.SqlSession.ExecuteReaderWithValues(sPSqlCommand2);
					}
					if (list[0].RowCount == 0)
					{
						break;
					}
					for (int j = 0; j < list[0].RowCount; j++)
					{
						int value2 = list[0].GetValue<int>(j, 0);
						try
						{
							SPFileSlim doc2 = new SPFileSlim(database.Name, doc3.SiteId, doc3.DocId, fileUrl, (SPFileLevel)0, value2);
							Process(doc2);
						}
						catch (Exception ex2)
						{
							OnError(database, doc3.SiteId, doc3.DocId, value2, ex2);
						}
					}
					lastHistVersion = list[0].GetValue<int>(list[0].RowCount - 1, 0);
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(4257677u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "[{0}] Could not process doc ({1}, {2}, {3}) on {4}. {5}", GetType().FullName, doc3.SiteId, doc3.WebId, doc3.DocId, database.Name, ex3);
			}
		}
	}

	internal static void FixChangeToken<T>(SPContentDatabase database) where T : SPDocumentChangeProcessingJob
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableDBIdFixupInAVJobToken))
		{
			return;
		}
		if (database == null)
		{
			throw new ArgumentNullException("database");
		}
		string uniqueTokenName = GetUniqueTokenName<T>();
		string databaseInformation = database.GetDatabaseInformation(uniqueTokenName);
		if (!string.IsNullOrEmpty(databaseInformation))
		{
			SPDocPageToken sPDocPageToken = SPDocPageToken.Parse(databaseInformation);
			if (!(sPDocPageToken.ChangeToken.ScopeId == database.Id))
			{
				SPChangeToken changeToken = sPDocPageToken.ChangeToken;
				changeToken = new SPChangeToken(1, changeToken.Scope, database.Id, changeToken.ChangeNumber, changeToken.ChangeTime);
				sPDocPageToken.ChangeToken = changeToken;
				database.SetDatabaseInformation(uniqueTokenName, sPDocPageToken.ToString());
			}
		}
	}

	private static string GetUniqueTokenName<T>() where T : SPDocumentChangeProcessingJob
	{
		return GetUniqueTokenName(typeof(T));
	}

	private static string GetUniqueTokenName(Type t)
	{
		return t.Name + "_Token";
	}
}
