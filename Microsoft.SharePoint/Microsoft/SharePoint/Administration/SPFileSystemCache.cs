using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using System.Xml.Linq;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPFileSystemCache : SPCache<Guid, SPPersistedObject>, ISPFileSystemCache
{
	private static string s_ObjectFileDeclaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"no\" ?>";

	private static string s_XmlFormatString = "<PersistedObject id=\"{0}\" parentId=\"{1}\" classId=\"{2}\" name=\"{3}\" status=\"{4}\" version=\"{5}\">";

	private string m_CacheDirectory;

	private SPConfigurationDatabase m_ConfigurationDatabase;

	bool ISPFileSystemCache.Initialized
	{
		get
		{
			if (m_CacheDirectory != null)
			{
				return m_ConfigurationDatabase != null;
			}
			return false;
		}
	}

	string ISPFileSystemCache.CacheDirectory => m_CacheDirectory;

	bool ISPFileSystemCache.Enabled
	{
		get
		{
			return Enabled;
		}
		set
		{
			Enabled = value;
		}
	}

	internal ISPFileSystemCache ISPFSCache => this;

	protected override SPPersistedObject GetValue(Guid id)
	{
		if (!ISPFSCache.Initialized)
		{
			return null;
		}
		return FetchObjectFromFileSystem(id);
	}

	protected override void SetValue(Guid id, SPPersistedObject obj)
	{
		PutObjectInFileSystem(obj);
	}

	protected override bool RemoveByKey(Guid id)
	{
		FileInfo fileInfoFromId = GetFileInfoFromId(id);
		bool exists = fileInfoFromId.Exists;
		if (exists)
		{
			SPServer.DeleteFileOrDirectory(fileInfoFromId);
		}
		return exists;
	}

	internal override bool Invalidate(Guid id)
	{
		return Invalidate(id, "NONE");
	}

	internal bool Invalidate(Guid id, string reason)
	{
		if (!ISPFSCache.Enabled)
		{
			return false;
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium))
		{
			ULS.SendTraceTag(8217351u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "SPFileSystemCache:Invalidating the cache for [{0}] due to [{1}] with stack trace:{2}.", new object[3]
			{
				id,
				reason,
				SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigDB, ULSTraceLevel.Verbose)
			}));
		}
		FileInfo fileInfoFromId = GetFileInfoFromId(id);
		bool exists = fileInfoFromId.Exists;
		if (exists)
		{
			File.SetLastWriteTime(fileInfoFromId.FullName, DateTime.Now);
		}
		return exists;
	}

	internal Guid GetParentId(Guid id)
	{
		FetchObjectFromFileSystem(id, idFieldsOnly: true, out var objParentId);
		return objParentId;
	}

	internal SPFileSystemCache()
	{
		Enabled = true;
	}

	internal void Initialize(SPConfigurationDatabase configurationDatabase)
	{
		m_ConfigurationDatabase = configurationDatabase;
		m_CacheDirectory = m_ConfigurationDatabase.CachePath;
	}

	private SPPersistedObject FetchObjectFromFileSystem(Guid id)
	{
		Guid objParentId;
		return FetchObjectFromFileSystem(id, idFieldsOnly: false, out objParentId);
	}

	[FileIOPermission(SecurityAction.Assert, Unrestricted = true)]
	private SPPersistedObject FetchObjectFromFileSystem(Guid id, bool idFieldsOnly, out Guid objParentId)
	{
		SPPersistedObject sPPersistedObject = null;
		objParentId = Guid.Empty;
		FileInfo fileInfoFromId = GetFileInfoFromId(id);
		try
		{
			SPMonitoredScope scope;
			using (scope = new SPMonitoredScope(TaggingUtilities.ReserveTag(7612191u), ULSCat.msoulscat_WSS_ConfigCache, TraceSeverity.Medium, string.Format(CultureInfo.InvariantCulture, "FetchObjectFromFileSystem: Fetching object [{0}], IdFieldsOnly = [{1}].", new object[2] { id, idFieldsOnly }), new SPCPUCycleCounter()))
			{
				using (SecurityContext.RevertToSelf())
				{
					if (!fileInfoFromId.Exists)
					{
						return null;
					}
					using FileStream fileStream = SPServer.OpenFile(fileInfoFromId, forWriting: false);
					if (fileStream == null)
					{
						return null;
					}
					using XmlTextReader xmlTextReader = new XmlTextReader(fileStream);
					xmlTextReader.MoveToContent();
					Guid id2 = new Guid(xmlTextReader.GetAttribute("id"));
					Guid parentId = (objParentId = new Guid(xmlTextReader.GetAttribute("parentId")));
					Guid classId = new Guid(xmlTextReader.GetAttribute("classId"));
					string name = XmlConvert.DecodeName(xmlTextReader.GetAttribute("name"));
					SPObjectStatus status = (SPObjectStatus)int.Parse(xmlTextReader.GetAttribute("status"), NumberFormatInfo.InvariantInfo);
					long version = long.Parse(xmlTextReader.GetAttribute("version"), NumberFormatInfo.InvariantInfo);
					if (!idFieldsOnly)
					{
						if (SPAutoSerializingObject.UseNewDeserializer)
						{
							xmlTextReader.Read();
							if (!xmlTextReader.IsStartElement() || !(xmlTextReader.Name == "object"))
							{
								throw new FormatException($"Improperly formed config  XML for SPPersistedObject {id}: -- expected <object> element.");
							}
							using XmlReader reader = xmlTextReader.ReadSubtree();
							XElement xElement = XElement.Load(reader);
							sPPersistedObject = (SPPersistedObject)SPPersistedObject.GetInstance(xElement, classId, m_ConfigurationDatabase.AutoResolveMissingTypes);
							if (sPPersistedObject != null)
							{
								sPPersistedObject.Initialize(m_ConfigurationDatabase, id2, parentId, name, status, version, xElement);
								VerifyDeserialization(sPPersistedObject, xElement);
							}
						}
						else
						{
							XmlDocument xmlDocument = new XmlDocument();
							xmlTextReader.Read();
							xmlDocument.Load(xmlTextReader);
							sPPersistedObject = (SPPersistedObject)SPPersistedObject.GetInstance(xmlDocument.DocumentElement, classId, m_ConfigurationDatabase.AutoResolveMissingTypes);
							if (sPPersistedObject != null)
							{
								sPPersistedObject.Initialize(m_ConfigurationDatabase, id2, parentId, name, status, version, xmlDocument);
							}
						}
					}
				}
			}
			if (sPPersistedObject != null && !idFieldsOnly)
			{
				SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(sPPersistedObject.Id, sPPersistedObject.GetType().GUID.ToString(), sPPersistedObject.Name, SPPersistedObjectOperation.FetchObjectFromFileSystem, 0, scope);
			}
		}
		catch (UnauthorizedAccessException)
		{
			sPPersistedObject = null;
		}
		catch (XmlException)
		{
			sPPersistedObject = null;
		}
		catch (FileNotFoundException)
		{
			sPPersistedObject = null;
		}
		catch (DirectoryNotFoundException)
		{
			sPPersistedObject = null;
		}
		catch (Exception)
		{
			sPPersistedObject = null;
			throw;
		}
		return sPPersistedObject;
	}

	private void VerifyDeserialization(SPPersistedObject obj, XElement oldState)
	{
		try
		{
			ULSTraceLevel level = ULSTraceLevel.Verbose;
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_ConfigCache, level))
			{
				XmlDocument stateXml = obj.GetStateXml(isDemote: false);
				string text = oldState.ToString();
				XElement xElement;
				string text2;
				using (XmlNodeReader reader = new XmlNodeReader(stateXml))
				{
					xElement = XElement.Load(reader);
					text2 = xElement.ToString();
				}
				if (!XNode.DeepEquals(oldState, xElement))
				{
					ULS.SendTraceTag(8128289u, ULSCat.msoulscat_WSS_ConfigCache, level, "Reserialized XML document not equal to original XML source: old [{0}] != new [{1}]", text, text2);
				}
			}
		}
		catch (Exception)
		{
		}
	}

	private void PutObjectInFileSystem(SPPersistedObject obj)
	{
		object[] array = new object[SPConstants.ObjectTableColumns];
		int num = 0;
		array[num++] = obj.Id;
		array[num++] = obj.ParentId;
		array[num++] = obj.GetType().GUID;
		array[num++] = XmlConvert.EncodeLocalName(obj.Name);
		array[num++] = (int)obj.Status;
		array[num++] = obj.Version.ToString(NumberFormatInfo.InvariantInfo);
		try
		{
			SPMonitoredScope scope;
			using (scope = new SPMonitoredScope(false, TaggingUtilities.ReserveTag(7612192u), ULSCat.msoulscat_WSS_ConfigCache, SPDiagnosticsService.TraceSeverityToULSTraceSeverity(TraceSeverity.Medium), string.Format(CultureInfo.InvariantCulture, "PutObjectInFileSystem: Storing object [{0}] with id [{1}] and version [{2}].", new object[3] { obj, obj.Id, obj.Version }), true, true, true, null, new SPCPUCycleCounter()))
			{
				using (SecurityContext.RevertToSelf())
				{
					string fullName = GetFileInfoFromId(obj.Id).FullName;
					FileInfo fi = new FileInfo(fullName + ".tmp");
					using (StreamWriter streamWriter = new StreamWriter(SPServer.OpenFile(fi, forWriting: true)))
					{
						streamWriter.WriteLine(s_ObjectFileDeclaration);
						streamWriter.WriteLine(s_XmlFormatString, array);
						streamWriter.WriteLine(obj.GetStateXml().InnerXml);
						streamWriter.WriteLine("</PersistedObject>");
						streamWriter.Flush();
					}
					SPServer.CopyFile(fi, fullName, overwrite: true);
					SPServer.DeleteFileOrDirectory(new FileInfo(fullName + ".tmp"));
				}
			}
			SPPersistedObjectStatisticsProvider.LogSPPersistedObjectStatistic(obj.Id, obj.GetType().GUID.ToString(), obj.Name, SPPersistedObjectOperation.PutObjectInFileSystem, 0, scope);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1719040053u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "An item could not be added to the configuration file system cache.  The item will be placed in the cache on the next fetch. {0}", ex.ToString());
		}
	}

	private FileInfo GetFileInfoFromId(Guid objectId)
	{
		string cacheDirectory = m_CacheDirectory;
		new FileIOPermission(FileIOPermissionAccess.Read, cacheDirectory).Assert();
		return new FileInfo(cacheDirectory + objectId.ToString() + ".xml");
	}
}
