using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Serialization;
using Cobalt;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal sealed class SPFilePostProcessorJob : SPDocumentChangeProcessingWorkItemJob
{
	internal struct FileDetails
	{
		internal Guid SiteId;

		internal Guid DocId;

		internal Guid WebId;

		internal Guid ListId;

		internal Guid ParentId;

		internal string ServerRelativeUrl;

		internal int Size;

		internal SPFileLevel Level;

		internal byte StreamSchema;

		internal int RbsCollectionId;

		internal long MetadataNextBsn;

		internal int EtagVersion;

		internal int ContentVersion;

		internal long NextBsn;

		internal bool Exists;
	}

	internal class SPFileSlimToProcess : SPFileSystemEnumerator.SPFileSlimToProcess
	{
		internal FileDetails? FileDetails { get; set; }

		internal SPFileSlimToProcess(Guid siteId, string serverRelativeUrl, Guid docId, SPFileLevel level, int histVer, FileDetails fileDetails)
			: base(siteId, docId, level, histVer, serverRelativeUrl)
		{
			FileDetails = fileDetails;
		}

		internal SPFileSlimToProcess(Guid siteId, string serverRelativeUrl, Guid docId, SPFileLevel level, int histVer)
			: base(siteId, docId, level, histVer, serverRelativeUrl)
		{
		}
	}

	internal class SPFileSystemEnumeratorHost : ISPFileSystemEnumeratorHost
	{
		private long m_fetchLimit;

		private bool m_shouldIgnoreExistingThumbnails;

		public long FetchLimit => m_fetchLimit;

		internal SPFileSystemEnumeratorHost(long fetchLimit, SPFilePostProcessorJobPayload payload)
		{
			if (fetchLimit <= 0)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7374300u, ULSCat.msoulscat_WSS_Files, "fetchLimit", typeof(ArgumentOutOfRangeException));
			}
			if (payload == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7374301u, ULSCat.msoulscat_WSS_Files, "payload", typeof(ArgumentNullException));
			}
			m_fetchLimit = fetchLimit;
			m_shouldIgnoreExistingThumbnails = !string.IsNullOrEmpty(payload.ForceReprocessExtensions);
		}

		public bool EnumerateFolder(SPContentDatabase database, Guid siteId, Guid parentId, ref Guid lastDocId, out List<SPFileSystemEnumerator.SPDocToProcess> files, out List<SPFileSystemEnumerator.SPFolderToProcess> folders)
		{
			files = new List<SPFileSystemEnumerator.SPDocToProcess>();
			folders = new List<SPFileSystemEnumerator.SPFolderToProcess>();
			using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_EnumChildrenForPostProcessing(siteId, parentId, lastDocId, FetchLimit))
			{
				List<SPSqlRowset> list = database.SqlSession.ExecuteReaderWithValues(sPSqlCommand);
				if (list.Count != 1 || list[0].RowCount == 0)
				{
					return false;
				}
				for (int i = 0; i < list[0].RowCount; i++)
				{
					string value = list[0].GetValue<string>(i, 0);
					Guid value2 = list[0].GetValue<Guid>(i, 1);
					Guid value3 = list[0].GetValue<Guid>(i, 2);
					if (list[0].GetValue<bool>(i, 3))
					{
						folders.Add(new SPFileSystemEnumerator.SPFolderToProcess(siteId, value2, value3, Guid.Empty));
					}
					else
					{
						string extension = SPFileExtensionUtil.NormalizeFileType(Path.GetExtension(value));
						if (CanExtensionBePostProcessed(database.WebApplication, extension))
						{
							files.Add(new SPFileSystemEnumerator.SPDocToProcess(siteId, value2, value3, value));
						}
					}
					lastDocId = value3;
				}
			}
			return true;
		}

		public List<SPFileSystemEnumerator.SPFileSlimToProcess> EnumerateCurrentStreams(SPContentDatabase database, Guid siteId, Guid docId)
		{
			if (database == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7374302u, ULSCat.msoulscat_WSS_Files, "database", typeof(ArgumentNullException));
			}
			List<SPFileSystemEnumerator.SPFileSlimToProcess> list = new List<SPFileSystemEnumerator.SPFileSlimToProcess>();
			using SPSqlCommand sPSqlCommand = CreateGetPostProcessFileDetailsSqlCommand(database, siteId, docId, null, m_shouldIgnoreExistingThumbnails);
			List<SPSqlRowset> list2 = database.SqlSession.ExecuteReaderWithValues(sPSqlCommand);
			for (int i = 0; i < list2[0].RowCount; i++)
			{
				FileDetails details = new FileDetails
				{
					SiteId = siteId,
					DocId = docId
				};
				ReadFileDetailsRow(list2[0], i, ref details);
				if (details.Exists)
				{
					SPFileSlimToProcess item = new SPFileSlimToProcess(siteId, details.ServerRelativeUrl, docId, details.Level, 0, details);
					list.Add(item);
				}
			}
			return list;
		}

		internal static SPSqlCommand CreateGetPostProcessFileDetailsSqlCommand(SPContentDatabase database, Guid siteId, Guid docId, byte? level, bool ignoreExistingPreviews)
		{
			if (database == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7374303u, ULSCat.msoulscat_WSS_Files, "database", typeof(ArgumentNullException));
			}
			bool? ignoreExistingPreview = null;
			if (database.StoredProceduresSchemaVersion >= new Version("16.0.71.0"))
			{
				ignoreExistingPreview = ignoreExistingPreviews;
			}
			return SPStoredProceduresContent.proc_GetPostProcessFileDetails(siteId, docId, level, ignoreExistingPreview);
		}
	}

	internal interface ISPFileSlimProcessor
	{
		void Process(SPFileSystemEnumerator.SPFileSlimToProcess fileSlim, SPContentDatabase database, SPFilePostProcessorJobPayload payload, ref SPSite cachedSite, ref SPWeb cachedWeb);
	}

	internal class SPFileSlimProcessor : ISPFileSlimProcessor
	{
		private enum FileProcessingNotNeededReason
		{
			None,
			FileDoesNotExistOrAlreadyPostProcessed,
			ExtensionNotSupported
		}

		public void Process(SPFileSystemEnumerator.SPFileSlimToProcess fileSlim, SPContentDatabase database, SPFilePostProcessorJobPayload payload, ref SPSite cachedSite, ref SPWeb cachedWeb)
		{
			if (fileSlim == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7120157u, ULSCat.msoulscat_WSS_Files, "fileSlim", typeof(ArgumentNullException));
			}
			if (database == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7120158u, ULSCat.msoulscat_WSS_Files, "database", typeof(ArgumentNullException));
			}
			if (payload == null)
			{
				SPUtility.ThrowArgumentExceptionWithTraceTag(7374304u, ULSCat.msoulscat_WSS_Files, "payload", typeof(ArgumentNullException));
			}
			SPFileSlimToProcess sPFileSlimToProcess = fileSlim as SPFileSlimToProcess;
			if (sPFileSlimToProcess == null)
			{
				sPFileSlimToProcess = new SPFileSlimToProcess(fileSlim.SiteId, fileSlim.ServerRelativeUrl, fileSlim.DocId, fileSlim.Level, fileSlim.HistVer);
			}
			FileProcessingNotNeededReason reason = FileProcessingNotNeededReason.None;
			if (!NeedsProcessing(sPFileSlimToProcess, database, payload, out reason))
			{
				ULS.SendTraceTag(7120159u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Further processing is not needed [DocId:{0}] [SiteId:{1}]. Reason - {2}.", fileSlim.DocId, fileSlim.SiteId, reason.ToString());
			}
			else
			{
				DoProcess(sPFileSlimToProcess, payload, ref cachedSite, ref cachedWeb);
			}
		}

		private bool NeedsProcessing(SPFileSlimToProcess fileSlim, SPContentDatabase database, SPFilePostProcessorJobPayload payload, out FileProcessingNotNeededReason reason)
		{
			reason = FileProcessingNotNeededReason.None;
			bool flag = false;
			string text = null;
			SPWebApplication webApplication = database.WebApplication;
			if (!string.IsNullOrEmpty(fileSlim.ServerRelativeUrl))
			{
				text = Path.GetExtension(fileSlim.ServerRelativeUrl).TrimStart('.');
				if (!CanExtensionBePostProcessed(webApplication, text))
				{
					reason = FileProcessingNotNeededReason.ExtensionNotSupported;
					return false;
				}
				flag = true;
			}
			EnsureFileDetails(fileSlim, database, payload);
			FileDetails value = fileSlim.FileDetails.Value;
			if (!value.Exists)
			{
				reason = FileProcessingNotNeededReason.FileDoesNotExistOrAlreadyPostProcessed;
				return false;
			}
			if (!flag)
			{
				text = Path.GetExtension(value.ServerRelativeUrl).TrimStart('.');
				if (!CanExtensionBePostProcessed(webApplication, text))
				{
					reason = FileProcessingNotNeededReason.ExtensionNotSupported;
					return false;
				}
			}
			return true;
		}

		private void EnsureFileDetails(SPFileSlimToProcess fileSlim, SPContentDatabase database, SPFilePostProcessorJobPayload payload)
		{
			if (!fileSlim.FileDetails.HasValue)
			{
				fileSlim.FileDetails = GetFileDetails(database, fileSlim.SiteId, fileSlim.DocId, fileSlim.Level, !string.IsNullOrEmpty(payload.ForceReprocessExtensions));
			}
		}

		private void DoProcess(SPFileSlimToProcess fileSlim, SPFilePostProcessorJobPayload payload, ref SPSite cachedSite, ref SPWeb cachedWeb)
		{
			EnsureProperWeb(fileSlim, ref cachedSite, ref cachedWeb);
			EnsureFileDetails(fileSlim, cachedSite.ContentDatabase, payload);
			FileDetails value = fileSlim.FileDetails.Value;
			SPFileHistVerAlternateStreamSource histFile = new SPFileHistVerAlternateStreamSource(cachedWeb, value);
			bool flag = !string.IsNullOrEmpty(payload.ForceReprocessExtensions);
			SPFileAlternateStreamStore sPFileAlternateStreamStore = SPFileAlternateStreamStore.Create(histFile);
			using (SPAuditLog.SuppressActivityLoggingScope.Create())
			{
				using (sPFileAlternateStreamStore.OpenAlternateStream("74508fd7-9820-49b3-9c40-d4047c957104", 0u, !flag, throwOnWriteStreamFails: true))
				{
				}
			}
		}

		private void EnsureProperWeb(SPFileSlimToProcess fileSlim, ref SPSite cachedSite, ref SPWeb cachedWeb)
		{
			using (new SPMonitoredScope("SPFilePostProcessorJob.EnsureProperWeb"))
			{
				if (cachedSite == null || cachedSite.ID != fileSlim.SiteId)
				{
					cachedSite = new SPSite(fileSlim.SiteId, SPUserToken.SystemAccount);
				}
				if (cachedWeb == null || cachedWeb.ID != fileSlim.FileDetails.Value.WebId)
				{
					cachedWeb = cachedSite.OpenWeb(fileSlim.FileDetails.Value.WebId);
				}
			}
		}
	}

	internal const string DefaultName = "job-file-post-processor";

	private const string RootNodeName = "Data";

	private const string IsFolderNodeName = "IsFolder";

	private const string LevelNodeName = "Level";

	private const string StateNodeName = "State";

	private const string ForceReprocessExtensionsNodeName = "ForceReprocessExtns";

	private const string ForceReprocessExtensionsWildcard = "*";

	internal static Guid WorkItemTypeId = new Guid("26E3E6E1-0C0D-4384-A3D5-447FD61B300B");

	private ISPFileSlimProcessor m_fileSlimProcessor = new SPFileSlimProcessor();

	public override string DisplayName => SPResource.GetString("FilePostProcessorJobTitle");

	public override string Description => SPResource.GetString("FilePostProcessorJobDescription");

	public SPFilePostProcessorJob()
	{
	}

	public SPFilePostProcessorJob(SPWebApplication webApp)
		: this("job-file-post-processor", webApp)
	{
	}

	public SPFilePostProcessorJob(string name, SPWebApplication webApp)
		: base(name, webApp, SPJobLockType.ContentDatabase)
	{
	}

	internal SPFilePostProcessorJob(ISPFileSlimProcessor fileSlimProcessor, ISPFileSystemEnumeratorFactory fileSystemEnumeratorFactory)
		: base(fileSystemEnumeratorFactory)
	{
		m_fileSlimProcessor = fileSlimProcessor;
	}

	public override Guid WorkItemType()
	{
		return WorkItemTypeId;
	}

	internal static bool CanExtensionBePostProcessed(SPWebApplication webapp, string extension)
	{
		if (webapp == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7120154u, ULSCat.msoulscat_WSS_Files, "webapp", typeof(ArgumentNullException));
		}
		if (string.IsNullOrEmpty(extension))
		{
			return false;
		}
		if (!IsEnabled(webapp))
		{
			return false;
		}
		if (!webapp.InternalFileSavePostProcessExtensions.ContainExtension(extension))
		{
			return false;
		}
		byte partition;
		Guid partitionGuid;
		ExtendedGuid streamId;
		SPAlternateStreamProvider alternateStreamProvider = SPFileAlternateStreamStore.GetAlternateStreamProvider(webapp, "74508fd7-9820-49b3-9c40-d4047c957104", 0u, extension, out partition, out partitionGuid, out streamId, throwOnNotFound: false);
		return alternateStreamProvider != null;
	}

	protected override bool IsEnabled(SPContentDatabase database)
	{
		if (database.StoredProceduresSchemaVersion >= new Version("16.0.67.0"))
		{
			return IsEnabled(database.WebApplication);
		}
		return false;
	}

	protected override ISPFileSystemEnumeratorHost GetFileSystemEnumeratorHost(SPDocumentChangeProcessingWorkItemPayload payload)
	{
		return new SPFileSystemEnumeratorHost(base.FetchLimit, payload as SPFilePostProcessorJobPayload);
	}

	protected override void Process(SPContentDatabase database, SPFileSystemEnumerator.SPFileSlimToProcess file, SPDocumentChangeProcessingWorkItemPayload payload, ref SPSite cachedSite, ref SPWeb cachedWeb)
	{
		if (database == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7120155u, ULSCat.msoulscat_WSS_Files, "database", typeof(ArgumentNullException));
		}
		if (file == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7120156u, ULSCat.msoulscat_WSS_Files, "file", typeof(ArgumentNullException));
		}
		m_fileSlimProcessor.Process(file, database, payload as SPFilePostProcessorJobPayload, ref cachedSite, ref cachedWeb);
	}

	protected override string SerializeWorkItemState(SPDocumentChangeProcessingWorkItemPayload payload, ISPFileSystemEnumerator enumerator)
	{
		SPFilePostProcessorJobPayload sPFilePostProcessorJobPayload = payload as SPFilePostProcessorJobPayload;
		if (sPFilePostProcessorJobPayload == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7374297u, ULSCat.msoulscat_WSS_Files, "payload", typeof(ArgumentNullException));
		}
		if (enumerator == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7374298u, ULSCat.msoulscat_WSS_Files, "enumerator", typeof(ArgumentNullException));
		}
		XElement xElement = new XElement("Data");
		xElement.Add(new XElement("IsFolder", payload.IsFolder ? 1 : 0));
		if (!string.IsNullOrEmpty(sPFilePostProcessorJobPayload.ForceReprocessExtensions))
		{
			xElement.Add(new XElement("ForceReprocessExtns", sPFilePostProcessorJobPayload.ForceReprocessExtensions));
		}
		XElement xElement2 = new XElement("State");
		enumerator.SerializeStateTo(xElement2);
		xElement.Add(xElement2);
		StringBuilder stringBuilder = new StringBuilder();
		using (XmlWriter writer = XmlWriter.Create(stringBuilder, new XmlWriterSettings
		{
			OmitXmlDeclaration = true
		}))
		{
			XmlSerializerNamespaces xmlSerializerNamespaces = new XmlSerializerNamespaces();
			xmlSerializerNamespaces.Add(string.Empty, string.Empty);
			xElement.WriteTo(writer);
		}
		return stringBuilder.ToString();
	}

	protected override SPDocumentChangeProcessingWorkItemPayload ParseTextPayload(string textPayload)
	{
		SPFilePostProcessorJobPayload sPFilePostProcessorJobPayload = new SPFilePostProcessorJobPayload();
		using (XmlReader reader = XmlReader.Create(new StringReader(textPayload)))
		{
			XElement xElement = XElement.Load(reader);
			XElement xElement2 = xElement.Element("IsFolder");
			if (xElement2 != null)
			{
				sPFilePostProcessorJobPayload.IsFolder = int.Parse(xElement2.Value, CultureInfo.InvariantCulture) == 1;
			}
			XElement xElement3 = xElement.Element("Level");
			if (xElement3 != null)
			{
				sPFilePostProcessorJobPayload.FileLevel = byte.Parse(xElement3.Value, CultureInfo.InvariantCulture);
			}
			sPFilePostProcessorJobPayload.EnumerationStateNode = xElement.Element("State");
			XElement xElement4 = xElement.Element("ForceReprocessExtns");
			if (xElement4 != null && !string.IsNullOrEmpty(xElement4.Value))
			{
				sPFilePostProcessorJobPayload.ForceReprocessExtensions = xElement4.Value;
			}
		}
		return sPFilePostProcessorJobPayload;
	}

	private static bool IsEnabled(SPWebApplication webApp)
	{
		if (!SPFarm.Local.ServerDebugFlags.Contains(25029))
		{
			return webApp.FileSavePostProcessExtensions.Count > 0;
		}
		return false;
	}

	internal static FileDetails GetFileDetails(SPContentDatabase database, Guid siteId, Guid docId, SPFileLevel level, bool shouldIgnoreExistingPreviews)
	{
		if (database == null)
		{
			SPUtility.ThrowArgumentExceptionWithTraceTag(7374299u, ULSCat.msoulscat_WSS_Files, "database", typeof(ArgumentNullException));
		}
		FileDetails details = default(FileDetails);
		using (SPSqlCommand sPSqlCommand = SPFileSystemEnumeratorHost.CreateGetPostProcessFileDetailsSqlCommand(database, siteId, docId, (byte)level, shouldIgnoreExistingPreviews))
		{
			List<SPSqlRowset> list = null;
			list = database.SqlSession.ExecuteReaderWithValues(sPSqlCommand);
			if (list[0].RowCount == 1)
			{
				details.SiteId = siteId;
				details.DocId = docId;
				ReadFileDetailsRow(list[0], 0, ref details);
			}
		}
		return details;
	}

	private static void ReadFileDetailsRow(SPSqlRowset rs, int row, ref FileDetails details)
	{
		object[] row2 = rs.GetRow(row);
		if (row2 != null && row2.Length > 11 && row2[11] == DBNull.Value)
		{
			ULS.SendTraceTag(7464853u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: File has Size=NULL. Ignore file.");
			details.Exists = false;
			return;
		}
		details.ServerRelativeUrl = "/" + rs.GetValue<string>(row, 0);
		details.ListId = rs.GetValue<Guid>(row, 1);
		details.ParentId = rs.GetValue<Guid>(row, 2);
		details.WebId = rs.GetValue<Guid>(row, 3);
		details.NextBsn = rs.GetValue<long>(row, 4);
		details.MetadataNextBsn = rs.GetValue<long>(row, 5);
		details.RbsCollectionId = rs.GetValue<int>(row, 6);
		details.ContentVersion = rs.GetValue<int>(row, 7);
		details.EtagVersion = rs.GetValue<int>(row, 9);
		details.Level = (SPFileLevel)rs.GetValue<byte>(row, 10);
		details.Size = rs.GetValue<int>(row, 11);
		details.StreamSchema = rs.GetValue<byte>(row, 12);
		details.Exists = true;
	}
}
