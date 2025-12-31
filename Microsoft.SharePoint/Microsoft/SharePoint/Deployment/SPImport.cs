using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Supports importing specified content into a Windows SharePoint Services site collection using a migration package (.cmp) file in XML format.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPImport : SPDeployment
{
	private class XmlReaderAndStream
	{
		public XmlReader XmlReader;

		public Stream Stream;

		public void Close()
		{
			if (Stream != null)
			{
				Stream.Close();
			}
			if (XmlReader != null)
			{
				XmlReader.Close();
			}
		}
	}

	private const int MaxObjectFailureThreshold = 100;

	private SPImportSettings m_settings;

	private PersistentSqlSession m_sqlSession;

	private SPExportSettings m_exportSettings;

	private string ImportName = SPResource.GetString("Import");

	private DateTime m_lastCheckpointUpdateTime = DateTime.MinValue;

	private DateTime m_initialCheckpointUpdateTime = DateTime.MinValue;

	private DateTime m_lastCheckJobExistenceTime = DateTime.MinValue;

	private bool m_reachedRetryObject;

	private int m_totalExpectedSPObjects;

	internal override string Name => ImportName;

	/// <summary>Gets or sets import settings on the <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> object.</summary>
	/// <returns>Returns a <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> object that contains the specified import settings.</returns>
	public SPImportSettings Settings
	{
		get
		{
			if (m_settings == null)
			{
				Settings = new SPImportSettings();
			}
			return m_settings;
		}
		set
		{
			m_settings = value;
		}
	}

	internal ImportObjectManager ObjectManager
	{
		get
		{
			return m_objectManager as ImportObjectManager;
		}
		private set
		{
			m_objectManager = value;
		}
	}

	/// <summary>An event that is raised when the import operation is about to extract files from the content migration (.cmp) file.</summary>
	public event EventHandler<SPDeploymentEventArgs> Uncompressing;

	/// <summary>An event that is raised when the specified object has been successfully imported.</summary>
	public event EventHandler<SPObjectImportedEventArgs> ObjectImported;

	/// <summary>Initializes a nonparameterized instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImport" /> class.</summary>
	public SPImport()
	{
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImport" /> class with the desired <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> values passed in.</summary>
	/// <param name="settings">
	///   <see cref="T:Microsoft.SharePoint.Deployment.SPImportSettings" /> object with the desired import settings.</param>
	public SPImport(SPImportSettings settings)
	{
		Settings = settings;
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImport" /> class that specifies the URL of the source web and the location of the content migration package.</summary>
	/// <param name="sourceSiteUrl">Specifies the URL for the import source site collection.</param>
	/// <param name="dataFileLocation">Specifies the location of the export files.</param>
	/// <param name="baseDataFileName">Specifies the name of the output migration (.cmp) file provided by the export operation. If the file was segmented on export, this property specifies the name of the first file in the chain of migration package files.If the FileCompression property is set to false, this property is ignored.</param>
	public SPImport(Uri sourceSiteUrl, string dataFileLocation, string baseDataFileName)
	{
		Settings = new SPImportSettings(sourceSiteUrl, dataFileLocation, baseDataFileName);
	}

	/// <summary>Lauches the import operation.</summary>
	public override void Run()
	{
		bool flag = false;
		DateTime now = DateTime.Now;
		try
		{
			Settings.Logger.Deployment = this;
			Settings.Logger.Statistics.Reset();
			Settings.Logger.JobId = Settings.JobId;
			Settings.Logger.AzureQueueReportUri = Settings.AzureQueueReportUri;
			Settings.Logger.IngestionTaskKey = Settings.IngestionTaskKey;
			Log(DeploymentLogSeverity.None, SPResource.GetString("StartTime", now));
			Log(DeploymentLogSeverity.None, SPResource.GetString("CorrelationId", ULS.CorrelationGetVisibleID().ToString()));
			Log(DeploymentLogSeverity.Important, SPResource.GetString("InitializingImportExport", ImportName));
			Settings.Logger.RealTimeLogger.AddDebugQueue(Settings.AzureQueueDebugUri);
			InitializeImport();
			Settings.Logger.RealTimeLogger.LogJobStart(Settings.SiteId.ToString(), Settings.SiteUrl, Settings.WebId.ToString(), Settings.DbId.ToString(), Settings.SubscriptionId.ToString(), Settings.InRetryMode);
			CheckCancel();
			if (Settings.FileCompression)
			{
				OnUncompressing();
				((ImportDataFileManager)base.DataFileManager).Uncompress(base.Site.Request);
			}
			Audit(start: true);
			SPImportContext.Current.Status = SPDeploymentStatus.InProgress;
			EnsureVersion();
			ObjectManager.DeserializeViewForms(Settings.UseConstrainedXSDValidation);
			VerifyRequirements();
			CheckCancel();
			DeserializeExportSettings();
			Settings.Validate(m_exportSettings);
			DeserializeSystemData();
			m_schemaVersion.Validate(m_site);
			DeserializeUserGroupMap();
			if (!ObjectManager.ResolvedAllGroups)
			{
				Log(DeploymentLogSeverity.Verbose, string.Format(CultureInfo.InvariantCulture, "Final group fixup."));
				ObjectManager.IsFinalGroupFixup = true;
				DeserializeUserGroupMap();
				ObjectManager.IsFinalGroupFixup = false;
			}
			DeserializeLookupListMap();
			ObjectManager.Context.ViewForms.Deserialize(Settings.UseConstrainedXSDValidation);
			SPImportObjectCollection rootObjects = DeserializeRootObjectMap();
			CheckCancel();
			Log(DeploymentLogSeverity.Important, SPResource.GetString("StartingContentImport"));
			OnStarted(new SPDeploymentEventArgs(SPDeploymentStatus.Started, base.ObjectsProcessed, base.ObjectsTotal, base.DataFileManager.DataFilePath, rootObjects));
			Log(DeploymentLogSeverity.Progress, SPResource.GetString("ObjectsImport"));
			DeserializeObjects();
			base.ObjectsTotal = base.ObjectsProcessed;
			flag = true;
		}
		catch (UnauthorizedAccessException ex)
		{
			Settings.Logger.Log(DeploymentLogSeverity.FatalError, ex, throwNewException: false);
			SPGlobal.HandleUnauthorizedAccessException(ex);
			throw;
		}
		catch (SPException exception)
		{
			Settings.Logger.Log(DeploymentLogSeverity.FatalError, exception, throwNewException: false);
			throw;
		}
		catch (Exception exception2)
		{
			Settings.Logger.Log(DeploymentLogSeverity.FatalError, exception2, throwNewException: false);
			throw;
		}
		finally
		{
			Audit(start: false);
			SPImportContext.Current.Status = SPDeploymentStatus.Completed;
			SPImportContext.Current.IsRunning = false;
			SPImportContext.Current.RetainObjectIdentity = false;
			if (m_sqlSession != null)
			{
				m_sqlSession.Dispose();
			}
			if (ObjectManager != null)
			{
				((PersistentSqlSession)ObjectManager.ReadOnlySqlSession).Dispose();
			}
			if (base.DataFileManager != null)
			{
				base.DataFileManager.DeleteTempDirectory();
			}
			OnCompleted();
			if (flag)
			{
				Log(DeploymentLogSeverity.Important, SPResource.GetString("CompletedImportExport", ImportName));
			}
			else
			{
				Log(DeploymentLogSeverity.Important, SPResource.GetString("FatallyCompletedImportExport", ImportName));
			}
			DateTime now2 = DateTime.Now;
			Log(DeploymentLogSeverity.None, SPResource.GetString("FinishTime", now2));
			TimeSpan timeSpan = now2 - now;
			Log(DeploymentLogSeverity.None, string.Format(CultureInfo.InvariantCulture, "Duration: {0}", new object[1] { SPDeployment.FormatTimeSpan(now2 - now) }));
			Log(DeploymentLogSeverity.None, string.Format(CultureInfo.InvariantCulture, "Byte imported: {0:N} at {1:N} bytes per second", new object[2]
			{
				Settings.Logger.Statistics.ByteProcessed,
				(double)Settings.Logger.Statistics.ByteProcessed / timeSpan.TotalSeconds
			}));
			if (base.ObjectsTotal > 0)
			{
				Log(DeploymentLogSeverity.None, string.Format(CultureInfo.InvariantCulture, "Total Objects: {0}", new object[1] { base.ObjectsTotal }));
			}
			Log(DeploymentLogSeverity.None, SPResource.GetString("BackupRestoreWarningCount", Settings.Logger.Statistics.Warnings));
			Log(DeploymentLogSeverity.None, SPResource.GetString("BackupRestoreErrorCount", Settings.Logger.Statistics.Errors));
			if (base.Site != null)
			{
				base.Site.Close();
				base.Site = null;
			}
			Settings.Logger.RealTimeLogger.LogJobEnd(Settings.Logger.Statistics.FilesCreated, Settings.Logger.Statistics.ByteProcessed, base.ObjectsProcessed, Settings.Logger.Statistics.Errors, Settings.Logger.Statistics.Warnings, Settings.AzureContainerManifestUri, m_totalExpectedSPObjects);
		}
	}

	/// <summary>Do not use. This method is not implemented in the current version of Windows SharePoint Services.</summary>
	public override void Cancel()
	{
		base.Cancel();
		Log(DeploymentLogSeverity.Progress, SPResource.GetString("CancelingImportExport"));
		Settings.Logger.RealTimeLogger.LogJobCancel();
	}

	private void Log(DeploymentLogSeverity severity, string message)
	{
		Settings.Logger.Log(severity, message);
	}

	private void InitializeImport()
	{
		if (!SPUtilityInternal.IsUserAuthenticated)
		{
			throw new UnauthorizedAccessException();
		}
		SPImportContext.Current.Status = SPDeploymentStatus.Started;
		SPImportContext.Current.IsRunning = true;
		SPImportContext.Current.RetainObjectIdentity = Settings.RetainObjectIdentity;
		Settings.Validate();
		base.Site = new SPSite(Settings.SiteUrl);
		if (base.Site.ReadOnly || base.Site.WriteLocked)
		{
			throw new SPException(SPResource.GetString("CannotImportToLockedSite"));
		}
		m_sqlSession = base.Site.CreatePersistentSqlSession();
		base.DataFileManager = new ImportDataFileManager(Settings);
		base.DataFileManager.Initialize();
		((ImportDataFileManager)base.DataFileManager).GetDataFile += VerifyManifestFileForRetry;
		ObjectManager = new ImportObjectManager(this, base.Site, Settings, m_sqlSession, base.DataFileManager as ImportDataFileManager, new ViewFormsList(base.DataFileManager.DataFilePath));
		XmlFormatter xmlFormatter = ObjectManager.XmlFormatter;
		if (xmlFormatter != null)
		{
			xmlFormatter.BeforeDeserialize += UpdateCheckpointObjectForRetry;
			xmlFormatter.BeforeDeserialize += CancelDeletedMigrationJob;
			xmlFormatter.BeforeDeserialize += CancelMigrationJobWithTooManyFailures;
			xmlFormatter.BeforeDeserialize += LogJobProgress;
		}
		if (Settings.InRetryMode)
		{
			Settings.LastObjectRetryCount++;
			Settings.TotalJobRetryCount++;
			SaveCheckpointObjectInfo();
			Settings.Logger.RealTimeLogger.TotalRetryCount = Settings.TotalJobRetryCount;
			string text = string.Format(CultureInfo.InvariantCulture, "Migration job {0} was stopped previously due to system error. Retrying migration job with the following info: last object in process {1}, last object retry count {2}, total job retry count {3}, last manifest file {4}, last manifest content MD5 {5}", Settings.JobId, Settings.LastObjectId, Settings.LastObjectRetryCount, Settings.TotalJobRetryCount, Settings.LastManifestFileName, Settings.LastManifestContentMD5);
			ULS.SendTraceTag(7628487u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, text);
			Settings.Logger.RealTimeLogger.LogJobError(DeploymentLogSeverity.Important.ToString(), new Dictionary<RealTimerLoggerErrorField, string> { 
			{
				RealTimerLoggerErrorField.Message,
				text
			} });
		}
	}

	private void EnsureVersion()
	{
		XmlReader xmlReader = null;
		using Stream stream = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.SystemDataFileName);
		if (stream == null)
		{
			return;
		}
		using (xmlReader = CreateXmlReader(stream, "urn:deployment-systemdata-schema", "DeploymentSystemData.xsd", Settings.UseConstrainedXSDValidation))
		{
			xmlReader.Read();
			xmlReader.ReadToNextSibling("SystemData");
			xmlReader.ReadToDescendant("SchemaVersion");
			m_schemaVersion.Deserialize(xmlReader);
		}
	}

	private void VerifyRequirements()
	{
		ImportRequirementsManager importRequirementsManager = new ImportRequirementsManager((ImportDataFileManager)base.DataFileManager, base.Site);
		importRequirementsManager.DeserializeAndValidate();
		int count = importRequirementsManager.Warnings.Count;
		for (int i = 0; i < count; i++)
		{
			Settings.Logger.Log(DeploymentLogSeverity.Warning, null, importRequirementsManager.Warnings[i], i + 1 == count);
		}
	}

	internal static XmlReader CreateXmlReader(Stream fs, string schemaNamespace, string schemaFile, bool constrainedXSDValidation)
	{
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.IgnoreWhitespace = true;
		xmlReaderSettings.ValidationType = ValidationType.Schema;
		xmlReaderSettings.XmlResolver = null;
		xmlReaderSettings.CheckCharacters = false;
		if (!string.IsNullOrEmpty(schemaFile))
		{
			xmlReaderSettings.Schemas.Add(schemaNamespace, PathToSchema(schemaFile, constrainedXSDValidation));
		}
		return XmlReader.Create(fs, xmlReaderSettings, (XmlParserContext)null);
	}

	private void DeserializeExportSettings()
	{
		XmlReader xmlReader = null;
		using Stream fs = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.ExportSettingsFileName);
		using (xmlReader = CreateXmlReader(fs, "urn:deployment-exportsettings-schema", "DeploymentExportSettings.xsd", Settings.UseConstrainedXSDValidation))
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(SPExportSettings), "urn:deployment-exportsettings-schema");
			m_exportSettings = (SPExportSettings)xmlSerializer.Deserialize(xmlReader);
			ObjectManager.ExportSettings = m_exportSettings;
		}
	}

	private void DeserializeSystemData()
	{
		XmlReader xmlReader = null;
		using Stream stream = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.SystemDataFileName);
		if (stream == null)
		{
			return;
		}
		using (xmlReader = CreateXmlReader(stream, "urn:deployment-systemdata-schema", "DeploymentSystemData.xsd", Settings.UseConstrainedXSDValidation))
		{
			xmlReader.Read();
			xmlReader.ReadToNextSibling("SystemData");
			xmlReader.ReadToDescendant("SchemaVersion");
			m_schemaVersion.Deserialize(xmlReader);
			ObjectManager.DefaultDictionarySize = m_schemaVersion.ObjectsProcessed / 2;
			m_totalExpectedSPObjects = m_schemaVersion.ObjectsProcessed;
			xmlReader.ReadToDescendant("ManifestFile");
			while (xmlReader.Name == "ManifestFile")
			{
				string attribute = xmlReader.GetAttribute("Name");
				base.DataFileManager.ManifestFiles.Add(attribute);
				xmlReader.Read();
			}
			xmlReader.Read();
			xmlReader.ReadToDescendant("SystemObject");
			while (xmlReader.Name == "SystemObject")
			{
				DeploymentObject deploymentObject = new DeploymentObject();
				deploymentObject.Id = new Guid(xmlReader.GetAttribute("Id"));
				deploymentObject.ObjectType = (SPObjectType)Enum.Parse(typeof(SPObjectType), xmlReader.GetAttribute("Type"));
				deploymentObject.Url = xmlReader.GetAttribute("Url");
				ObjectManager.SystemObjectMap.Add(deploymentObject.Id, deploymentObject);
				xmlReader.Read();
			}
			xmlReader.Read();
			xmlReader.ReadToDescendant("List");
			while (xmlReader.Name == "List")
			{
				ObjectManager.RootWebOnlyList.Add(new Guid(xmlReader.GetAttribute("Id")), value: true);
				xmlReader.Read();
			}
		}
	}

	private SPImportObjectCollection DeserializeRootObjectMap()
	{
		SPImportObjectCollection sPImportObjectCollection = new SPImportObjectCollection();
		if (Settings.RetainObjectIdentity)
		{
			return sPImportObjectCollection;
		}
		XmlReader xmlReader = null;
		using Stream fs = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.RootObjectMapFileName);
		using (xmlReader = CreateXmlReader(fs, "urn:deployment-rootobjectmap-schema", "DeploymentRootObjectMap.xsd", Settings.UseConstrainedXSDValidation))
		{
			xmlReader.Read();
			xmlReader.ReadToNextSibling("RootObjects");
			xmlReader.ReadToDescendant("RootObject");
			while (xmlReader.Name == "RootObject")
			{
				Guid guid = new Guid(xmlReader.GetAttribute("Id"));
				string attribute = xmlReader.GetAttribute("Url");
				SPDeploymentObjectType objectType = (SPDeploymentObjectType)Enum.Parse(typeof(SPDeploymentObjectType), xmlReader.GetAttribute("Type"));
				Guid parentId = new Guid(xmlReader.GetAttribute("ParentId"));
				string attribute2 = xmlReader.GetAttribute("WebUrl");
				string targetParentUrl = GetTargetParentUrl(attribute, (SPObjectType)objectType, attribute2);
				bool isDependency = bool.Parse(xmlReader.GetAttribute("IsDependency"));
				SPImportObject sPImportObject = new SPImportObject(guid, objectType, parentId, attribute, targetParentUrl, null, isDependency);
				ObjectManager.RootObjectMap.Add(guid, sPImportObject);
				sPImportObjectCollection.Add(sPImportObject);
				xmlReader.Read();
			}
			return sPImportObjectCollection;
		}
	}

	private void DeserializeUserGroupMap()
	{
		XmlReader xmlReader = null;
		SPSite site = base.Site;
		ImportStreamingContext context = ObjectManager.Context;
		using Stream stream = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.UserGroupMapFileName);
		if (stream == null)
		{
			return;
		}
		using (xmlReader = CreateXmlReader(stream, "urn:deployment-usergroupmap-schema", "DeploymentUserGroupMap.xsd", Settings.UseConstrainedXSDValidation))
		{
			xmlReader.Read();
			xmlReader.ReadToNextSibling("UserGroupMap");
			if (!ObjectManager.IsFinalGroupFixup)
			{
				xmlReader.ReadToDescendant("Users");
				UsersImport usersImport = new UsersImport(context, site, null, xmlReader, 100);
				usersImport.Run();
			}
			else
			{
				xmlReader.ReadToDescendant("Groups");
			}
			GroupsImport groupsImport = new GroupsImport(context, site, null, xmlReader, 1);
			groupsImport.Run();
		}
	}

	private void DeserializeLookupListMap()
	{
		XmlReader xmlReader = null;
		string contentMD = string.Empty;
		using Stream stream = base.DataFileManager.FileStreamFromDataFile(base.DataFileManager.LookupListMapFileName, out contentMD, logIfNotExist: false);
		if (stream == null)
		{
			return;
		}
		using (xmlReader = CreateXmlReader(stream, "urn:deployment-lookuplistmap-schema", "DeploymentLookupListMap.xsd", Settings.UseConstrainedXSDValidation))
		{
			xmlReader.Read();
			xmlReader.ReadToNextSibling("LookupLists");
			xmlReader.ReadToDescendant("LookupList");
			while (xmlReader.NodeType != XmlNodeType.EndElement && xmlReader.Name == "LookupList")
			{
				bool includedInPackage = bool.Parse(xmlReader.GetAttribute("Included"));
				Guid guid = new Guid(xmlReader.GetAttribute("Id"));
				string attribute = xmlReader.GetAttribute("Url");
				DeploymentLookupList deploymentLookupList = new DeploymentLookupList(guid, attribute, includedInPackage);
				ObjectManager.LookupListMap.Add(guid, deploymentLookupList);
				xmlReader.ReadToDescendant("LookupItem");
				while (xmlReader.Name == "LookupItem")
				{
					int num = int.Parse(xmlReader.GetAttribute("Id"), CultureInfo.InvariantCulture);
					DeploymentLookupItem deploymentLookupItem = new DeploymentLookupItem(num);
					deploymentLookupItem.IncludedInPackage = bool.Parse(xmlReader.GetAttribute("Included"));
					deploymentLookupItem.DocId = new Guid(xmlReader.GetAttribute("DocId"));
					deploymentLookupItem.Url = xmlReader.GetAttribute("Url");
					deploymentLookupList.Items.Add(num, deploymentLookupItem);
					xmlReader.ReadToNextSibling("LookupItem");
				}
				if (xmlReader.NodeType == XmlNodeType.EndElement)
				{
					xmlReader.Read();
				}
				if (xmlReader.NodeType == XmlNodeType.EndElement && xmlReader.Name == "LookupList")
				{
					xmlReader.ReadToNextSibling("LookupList");
				}
			}
		}
	}

	private string GetTargetParentUrl(string objectUrl, SPObjectType objectType, string objectWebUrl)
	{
		string text = string.Empty;
		string text2 = null;
		if (!string.IsNullOrEmpty(Settings.WebUrl))
		{
			if (objectType == SPObjectType.Web)
			{
				return Settings.WebUrl;
			}
			string childUrl = SPUtility.ConvertToServiceRelUrl(objectUrl, objectWebUrl);
			text2 = ObjectManager.CombineUrl(Settings.WebUrl, childUrl);
		}
		else
		{
			string serverRelUrlFromFullUrl = SPUtilityInternal.GetServerRelUrlFromFullUrl(m_exportSettings.SiteUrl);
			string childUrl2 = SPUtility.ConvertToServiceRelUrl(objectUrl, serverRelUrlFromFullUrl);
			text2 = ObjectManager.CombineUrl(base.Site.ServerRelativeUrl, childUrl2);
		}
		if (text2 != null)
		{
			Regex regex = new Regex("^(?<1>.*)/(?<2>[^/]*)$");
			text = regex.Match(text2).Groups[1].ToString();
			if (!text.EndsWith("/"))
			{
				text += "/";
			}
		}
		return text;
	}

	private static string PathToSchema(string fileName, bool constrainedXSDValidation)
	{
		string strSubdir = (constrainedXSDValidation ? "template\\xml\\MigrationPipe" : "template\\xml");
		string versionedGenericSetupPath = SPUtility.GetVersionedGenericSetupPath(strSubdir, 15);
		if (versionedGenericSetupPath[versionedGenericSetupPath.Length - 1] == '\\')
		{
			return versionedGenericSetupPath + fileName;
		}
		return versionedGenericSetupPath + "\\" + fileName;
	}

	private void DeserializeObjects()
	{
		XmlReaderAndStream xmlReaderAndStream = null;
		SPObjectType sPObjectType = SPObjectType.Min;
		try
		{
			if (base.DataFileManager.ManifestFiles.Count == 0)
			{
			}
			while ((xmlReaderAndStream = GetNextManifestFile(xmlReaderAndStream)) != null)
			{
				XmlReader xmlReader = xmlReaderAndStream.XmlReader;
				while (!xmlReader.EOF && xmlReader.SchemaInfo.SchemaType.Name == "SPGenericObject" && xmlReader.NodeType == XmlNodeType.Element)
				{
					DeploymentObject deploymentObject = ObjectManager.ProcessObject(xmlReader);
					base.ObjectsProcessed++;
					if (deploymentObject != null && deploymentObject.ObjectType == SPObjectType.Feature)
					{
						base.ObjectsProcessed--;
					}
					if (this.ObjectImported != null)
					{
						OnObjectImported(deploymentObject);
						if (deploymentObject.ObjectType == SPObjectType.Web)
						{
							ObjectManager.SetCurrentWeb(null);
						}
					}
					if (sPObjectType == SPObjectType.List && deploymentObject.ObjectType != SPObjectType.List)
					{
						try
						{
							ObjectManager.FixBrokenLookups();
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1718907959u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Error fixing broken lookups: {0}", new object[1] { ex.Message }));
						}
					}
					sPObjectType = deploymentObject.ObjectType;
					switch (deploymentObject.ObjectType)
					{
					case SPObjectType.Min:
					case SPObjectType.ListItem:
					case SPObjectType.DocLibFolder:
					case SPObjectType.DocLibFile:
					case SPObjectType.Feature:
						CheckCancel();
						break;
					}
					if (!(xmlReader.SchemaInfo.SchemaType.Name == "SPGenericObject") || xmlReader.NodeType != XmlNodeType.Element)
					{
						xmlReader.ReadToNextSibling("SPObject");
					}
				}
			}
			Log(DeploymentLogSeverity.Verbose, "Performing final fixups.");
			SPImportContext.Current.Status = SPDeploymentStatus.FinalFixup;
			ObjectManager.IsFinalFixup = true;
			ObjectManager.ApplyPendingFieldUpdates();
			ObjectManager.ResolveUsersAndGroups();
			ObjectManager.ImportWebStructure();
			ObjectManager.FixToBeDeletedLookups();
			ObjectManager.FixBrokenLookups();
			ObjectManager.FixBrokenLinks();
			ObjectManager.FixBrokenRelatedItems();
			ObjectManager.FixBrokenListModifiedTime();
		}
		finally
		{
			if (ObjectManager != null && ObjectManager.CurrentWeb != null)
			{
				ObjectManager.CurrentWeb.Close();
				ObjectManager.SetCurrentWeb(null);
			}
			xmlReaderAndStream?.Close();
		}
	}

	private XmlReaderAndStream GetNextManifestFile(XmlReaderAndStream reader)
	{
		if (reader != null)
		{
			reader.Close();
			reader = null;
		}
		Stream nextManifestStream = base.DataFileManager.GetNextManifestStream();
		if (nextManifestStream != null)
		{
			reader = new XmlReaderAndStream();
			reader.Stream = nextManifestStream;
			XmlReader xmlReader = (reader.XmlReader = CreateXmlReader(nextManifestStream, "urn:deployment-manifest-schema", "DeploymentManifest.xsd", Settings.UseConstrainedXSDValidation));
			xmlReader.MoveToContent();
			xmlReader.ReadToDescendant("SPObject");
		}
		return reader;
	}

	private void OnUncompressing()
	{
		if (this.Uncompressing != null)
		{
			SPImportContext.Current.Status = SPDeploymentStatus.Uncompressing;
			SPDeploymentEventArgs e = new SPDeploymentEventArgs(SPDeploymentStatus.Uncompressing, base.ObjectsProcessed, base.ObjectsTotal, base.DataFileManager.DataFilePath);
			this.Uncompressing(this, e);
		}
	}

	internal void OnObjectImported(DeploymentObject importedObject)
	{
		if (this.ObjectImported != null && importedObject != null && importedObject.SPObject != null)
		{
			SPDeploymentObjectType sPDeploymentObjectType = GetSPDeploymentObjectType(importedObject.SPObject);
			if (sPDeploymentObjectType != SPDeploymentObjectType.Invalid)
			{
				SPObjectImportedEventArgs e = new SPObjectImportedEventArgs(sPDeploymentObjectType, importedObject, GetTargetUrlAndIdFromSPObject);
				this.ObjectImported(this, e);
			}
		}
	}

	private static SPDeploymentObjectType GetSPDeploymentObjectType(object importedObject)
	{
		SPDeploymentObjectType result = SPDeploymentObjectType.Invalid;
		if (importedObject is SPWeb)
		{
			result = SPDeploymentObjectType.Web;
		}
		else if (importedObject is SPList)
		{
			result = SPDeploymentObjectType.List;
		}
		else if (importedObject is SPListItem)
		{
			result = SPDeploymentObjectType.ListItem;
		}
		else if (importedObject is SPFolder)
		{
			result = SPDeploymentObjectType.Folder;
		}
		else if (importedObject is SPFile)
		{
			result = SPDeploymentObjectType.File;
		}
		return result;
	}

	private static void GetTargetUrlAndIdFromSPObject(DeploymentObject deployObject, out string targetUrl, out Guid targetId)
	{
		targetUrl = null;
		targetId = Guid.Empty;
		if (deployObject.SPObject != null)
		{
			if (deployObject.SPObject is SPWeb)
			{
				targetUrl = ((SPWeb)deployObject.SPObject).ServerRelativeUrl;
				targetId = ((SPWeb)deployObject.SPObject).ID;
			}
			else if (deployObject.SPObject is SPList)
			{
				targetUrl = ((SPList)deployObject.SPObject).RootFolder.ServerRelativeUrl;
				targetId = ((SPList)deployObject.SPObject).ID;
			}
			else if (deployObject.SPObject is SPListItem)
			{
				targetUrl = (string)((SPListItem)deployObject.SPObject).GetValue("FileRef");
				targetId = ((SPListItem)deployObject.SPObject).UniqueId;
			}
			else if (deployObject.SPObject is SPFolder)
			{
				targetUrl = ((SPFolder)deployObject.SPObject).ServerRelativeUrl;
				targetId = ((SPFolder)deployObject.SPObject).UniqueId;
			}
			else if (deployObject.SPObject is SPFile)
			{
				targetUrl = ((SPFile)deployObject.SPObject).ServerRelativeUrl;
				targetId = ((SPFile)deployObject.SPObject).UniqueId;
			}
		}
	}

	private void VerifyManifestFileForRetry(object sender, SPDeploymentGetDataFileEventArgs e)
	{
		if (Settings.MigrationJobWorkItem == null)
		{
			return;
		}
		if (Settings.InRetryMode)
		{
			if (string.Compare(e.fileName, Settings.LastManifestFileName, StringComparison.OrdinalIgnoreCase) == 0 && string.Compare(e.fileContentMD5, Settings.LastManifestContentMD5, StringComparison.Ordinal) != 0)
			{
				string output = string.Format(CultureInfo.InvariantCulture, "Cancel retrying manifest file {0} due to the downloaded manifest content MD5 {1} is different from the value saved by previous job execution which is {2}.", new object[3] { e.fileName, e.fileContentMD5, Settings.LastManifestContentMD5 });
				ULS.SendTraceTag(7628488u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, output);
				Log(DeploymentLogSeverity.FatalError, SPResource.GetString("ManifestFileChangedSinceLastRun", e.fileName, Settings.JobId));
				Cancel();
				CheckCancel();
			}
		}
		else
		{
			Settings.LastManifestFileName = e.fileName;
			Settings.LastManifestContentMD5 = e.fileContentMD5;
		}
	}

	private void UpdateCheckpointObjectForRetry(object sender, SPObjectBeforeDeserializeEventArgs e)
	{
		if (Settings.MigrationJobWorkItem == null)
		{
			return;
		}
		if (Settings.InRetryMode)
		{
			if (Settings.LastObjectId != e.currentObjectId)
			{
				Settings.UpdateVersions = SPUpdateVersions.Ignore;
			}
			else
			{
				Settings.UpdateVersions = SPUpdateVersions.Overwrite;
				Settings.InRetryMode = false;
				m_reachedRetryObject = true;
				ULS.SendTraceTag(7628489u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Reached the last saved checkpoint object {0}. Reset UpdateVersions to OVERWRITE mode.", Settings.LastObjectId);
			}
		}
		else
		{
			if (Settings.LastObjectRetryCount != 0)
			{
				Settings.LastObjectRetryCount = 0;
			}
			Settings.LastObjectId = e.currentObjectId;
		}
		if (ShouldUpdateCheckpoint())
		{
			SaveCheckpointObjectInfo();
			ULS.SendTraceTag(7628490u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Checkpoint update: latest object in process is {0} in manifest file {1}. Object retry count {2}. Total job retry count {3}.", Settings.LastObjectId, Settings.LastManifestFileName, Settings.LastObjectRetryCount, Settings.TotalJobRetryCount);
			m_lastCheckpointUpdateTime = DateTime.Now;
			if (m_initialCheckpointUpdateTime == DateTime.MinValue)
			{
				m_initialCheckpointUpdateTime = m_lastCheckpointUpdateTime;
			}
		}
		else
		{
			ULS.SendTraceTag(7628491u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Skip saving checkpoint for object {0}.", e.currentObjectId);
		}
	}

	private void CancelDeletedMigrationJob(object sender, SPObjectBeforeDeserializeEventArgs e)
	{
		if (!Settings.IsMigrationJob)
		{
			return;
		}
		try
		{
			if (!(m_lastCheckJobExistenceTime == DateTime.MinValue) && m_lastCheckJobExistenceTime.AddSeconds(Settings.CheckpointUpdateIntervalInSec).CompareTo(DateTime.Now) > 0)
			{
				return;
			}
			m_lastCheckJobExistenceTime = DateTime.Now;
			using SPSite sPSite = new SPSite(Settings.SiteId);
			SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(sPSite.ContentDatabase, sPSite.RootWeb, null, SPMigrationJobDefinition.MigrationWorkItemType, Guid.Empty);
			sPWorkItemCollection.GetWorkItem(Settings.JobId, out var _, out var rowCount, out var _);
			if (rowCount == 0)
			{
				ULS.SendTraceTag(7628492u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Migration job {0} could not be found in DB. Cancelling the job now.", Settings.JobId);
				Log(DeploymentLogSeverity.Error, SPResource.GetString("MigrationJobNotExist", Settings.JobId));
				Cancel();
				CheckCancel();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7628493u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Failed to check migration job existence in order to cancel deleted migration job workitem. Error: {0}", ex.Message);
			if (MarketplaceUtilities.IsCriticalException(ex))
			{
				throw;
			}
		}
	}

	private void CancelMigrationJobWithTooManyFailures(object sender, SPObjectBeforeDeserializeEventArgs e)
	{
		if (Settings.IsMigrationJob && Settings.Logger.Statistics.Errors >= 100)
		{
			ULS.SendTraceTag(7628494u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "Migration job exceeds the maximum allowable errors {0}. Cancelling the job now.", Settings.Logger.Statistics.Errors);
			Log(DeploymentLogSeverity.Error, SPResource.GetString("MigrationJobExceedsErrorThreshold", Settings.JobId));
			Cancel();
			CheckCancel();
		}
	}

	private void LogJobProgress(object sender, SPObjectBeforeDeserializeEventArgs e)
	{
		Settings.Logger.RealTimeLogger.LogJobProgress(Settings.Logger.Statistics.FilesCreated, Settings.Logger.Statistics.ByteProcessed, base.ObjectsProcessed, Settings.Logger.Statistics.Errors, Settings.Logger.Statistics.Warnings, e.currentObjectId.ToString(), m_totalExpectedSPObjects);
	}

	private bool ShouldUpdateCheckpoint()
	{
		if (Settings.InRetryMode && !m_reachedRetryObject)
		{
			return false;
		}
		if (m_reachedRetryObject && (m_initialCheckpointUpdateTime == DateTime.MinValue || m_initialCheckpointUpdateTime.AddSeconds(Settings.CheckpointUpdateIntervalInSec).CompareTo(DateTime.Now) >= 0))
		{
			return true;
		}
		if (!(m_lastCheckpointUpdateTime == DateTime.MinValue) && m_lastCheckpointUpdateTime.AddSeconds(Settings.CheckpointUpdateIntervalInSec).CompareTo(DateTime.Now) > 0)
		{
			return false;
		}
		return true;
	}

	private void SaveCheckpointObjectInfo()
	{
		try
		{
			if (Settings.MigrationJobWorkItem == null)
			{
				return;
			}
			SPWorkItem migrationJobWorkItem = Settings.MigrationJobWorkItem;
			SPMigrationWorkItemPayload sPMigrationWorkItemPayload;
			using (MemoryStream serializationStream = new MemoryStream(migrationJobWorkItem.BinaryPayload))
			{
				sPMigrationWorkItemPayload = new BinaryFormatter().Deserialize(serializationStream) as SPMigrationWorkItemPayload;
			}
			if (sPMigrationWorkItemPayload != null)
			{
				SPMigrationWorkItemPayload sPMigrationWorkItemPayload2 = new SPMigrationWorkItemPayload();
				sPMigrationWorkItemPayload2.azureContainerSourceUri = sPMigrationWorkItemPayload.azureContainerSourceUri;
				sPMigrationWorkItemPayload2.azureContainerManifestUri = sPMigrationWorkItemPayload.azureContainerManifestUri;
				sPMigrationWorkItemPayload2.azureQueueReportUri = sPMigrationWorkItemPayload.azureQueueReportUri;
				sPMigrationWorkItemPayload2.siteUrl = sPMigrationWorkItemPayload.siteUrl;
				sPMigrationWorkItemPayload2.jobId = sPMigrationWorkItemPayload.jobId;
				sPMigrationWorkItemPayload2.lastManifestContentMD5 = Settings.LastManifestContentMD5;
				sPMigrationWorkItemPayload2.lastManifestFilename = Settings.LastManifestFileName;
				sPMigrationWorkItemPayload2.lastObjectId = Settings.LastObjectId;
				sPMigrationWorkItemPayload2.totalJobRetryCount = Settings.TotalJobRetryCount;
				sPMigrationWorkItemPayload2.totalLastObjectRetryCount = Settings.LastObjectRetryCount;
				sPMigrationWorkItemPayload2.lastProcessingHeartBeat = DateTime.UtcNow;
				SPMigrationWorkItemPayload graph = sPMigrationWorkItemPayload2;
				using (MemoryStream memoryStream = new MemoryStream())
				{
					new BinaryFormatter().Serialize(memoryStream, graph);
					migrationJobWorkItem.BinaryPayload = memoryStream.ToArray();
				}
				migrationJobWorkItem.Update();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7628495u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, "Failed to update migration job binary payload information while saving checkpoint information. Error: {0}", ex.Message);
			if (MarketplaceUtilities.IsCriticalException(ex))
			{
				throw;
			}
		}
	}
}
