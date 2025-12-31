using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.SharePoint.ClientExtensions.Publishing;

internal static class ChangeDetector
{
	private class EntityInfo
	{
		private string entityNamespace;

		private string entityName;

		private string version;

		public string EntityNamespace => entityNamespace;

		public string EntityName => entityName;

		public string Version => version;

		public EntityInfo(string entityNamespace, string entityName, string version)
		{
			this.entityNamespace = entityNamespace;
			this.entityName = entityName;
			this.version = version;
		}

		public override bool Equals(object obj)
		{
			if (obj is EntityInfo entityInfo && EntityNamespace == entityInfo.EntityNamespace && EntityName == entityInfo.EntityName && Version == entityInfo.Version)
			{
				return true;
			}
			return false;
		}

		public override int GetHashCode()
		{
			StringBuilder stringBuilder = new StringBuilder();
			string[] array = new string[3] { EntityNamespace, EntityName, Version };
			for (int i = 0; i < array.Length; i++)
			{
				if (array[i] != null)
				{
					stringBuilder.Append(array[i].Length);
					stringBuilder.Append(':');
					stringBuilder.Append(array[i]);
					stringBuilder.Append(':');
				}
			}
			return stringBuilder.ToString()?.GetHashCode() ?? 0;
		}
	}

	private const string itemFolderName = "/Item";

	private const string formFolderName = "/Item/Form";

	private const string listsFolderName = "/Lists";

	private const string defaultFormName = "/Item/template.xsn";

	private static readonly DateTime InitialPublishTime = new DateTime(1900, 1, 1);

	private static readonly string[] excludedFileNames = new string[1] { "aspx" };

	internal static PackageInfo GetChanges(SPWeb web, SPList list, Version clientVersion, LogPublishingProgress logPublishing)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (list.DataSource == null || string.IsNullOrEmpty(list.DataSource.GetProperty("Entity")))
		{
			throw new PublishException(Resources.ResourceManager.GetString("PublishingInvalidVirtualList"));
		}
		PackageInfo packageInfo = ProvisionPublishFolders(web, list, list.Title, clientVersion, logPublishing);
		if (string.IsNullOrEmpty(packageInfo.Url))
		{
			throw new PublishException(string.Format(CultureInfo.CurrentUICulture, string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("PublishingPublishFailed"))));
		}
		return packageInfo;
	}

	private static PackageInfo ProvisionPublishFolders(SPWeb web, SPList list, string solutionName, Version clientVersion, LogPublishingProgress logPublishing)
	{
		string text = string.Empty;
		ChangeType changeType = ChangeType.None;
		bool flag = false;
		PublishInformation publishInformation = null;
		SPFolder solutionFolder = null;
		SPFolder solutionFolder2 = null;
		SPFolder solutionFolder3 = null;
		Version version = null;
		DateTime lastPublishTime = InitialPublishTime;
		DateTime utcNow = DateTime.UtcNow;
		string newLobSystemTimeStampsHash = string.Empty;
		bool selfSigned = false;
		string text2 = list.ID.ToString();
		string deploymentManifestFileName = string.Format(CultureInfo.InvariantCulture, "{0}.{1}", new object[2] { text2, "vsto" });
		if (!GetSimpleSolutionFolder(list.RootFolder, clientVersion, out solutionFolder))
		{
			publishInformation = GetPublishInformation(solutionFolder, deploymentManifestFileName);
			if (publishInformation != null && !GetSolutionFolder(solutionFolder, publishInformation.SolutionVersionFolderName, out solutionFolder2))
			{
				flag = true;
				text = publishInformation.DeploymentUrl;
			}
		}
		if (!flag)
		{
			version = new Version("1.0.0.0");
		}
		else
		{
			Version version2 = new Version(publishInformation.Version);
			lastPublishTime = publishInformation.PublishTime;
			selfSigned = publishInformation.SelfSigned;
			version = new Version(version2.Major, version2.Minor, version2.Build, version2.Revision + 1);
		}
		List<Entity> currentAllEntities = new List<Entity>();
		utcNow = DateTime.UtcNow;
		if (!flag)
		{
			changeType = ChangeType.VirtualListView | ChangeType.VirtualListFile | ChangeType.Model;
		}
		else
		{
			changeType |= DetectListChanges(list, changeType, lastPublishTime);
			changeType |= DetectModelChanges(list, changeType, solutionFolder2, publishInformation.LobSystemHash, out newLobSystemTimeStampsHash, out currentAllEntities);
		}
		string packageId;
		if (changeType != ChangeType.None)
		{
			try
			{
				GetSolutionFolder(solutionFolder, Guid.NewGuid().ToString(), out solutionFolder3);
				GetListFilesChanges(list, solutionFolder3);
				GetListViewsChanges(list, solutionFolder3);
				GetModelChanges(web, list, solutionFolder3, currentAllEntities, clientVersion);
				Mage mage = new Mage(solutionFolder, solutionFolder3, clientVersion);
				mage.VstaManifest.EntryPointsCollection.Add(Publisher.GetDummyAddInEntryPoints(clientVersion));
				PostActionData postActionData = new PostActionData(text2);
				postActionData.IsSolution = true;
				postActionData.IsSimpleSolution = true;
				PostAction postAction = new PostAction(Publisher.GetEntryPointForPostAction(PostActionType.Soltuion, clientVersion), postActionData.ToXml());
				mage.VstaManifest.PostActions.Add(postAction);
				OfficeAddIn addIn = new OfficeAddIn(Constants.OfficeApplicationNames[0], "OutlookAddIn1", "OutlookAddIn1", "OutlookAddIn1", 2);
				mage.VstaManifest.Customizations.Add(new OfficeApplicationManifest(addIn));
				mage.ApplicationName = solutionName;
				mage.ApplicationId = text2;
				mage.Version = version;
				logPublishing?.Invoke(LoggingCategory.Informational, Resources.ResourceManager.GetString("PublishingRegularProgress"));
				string etagMatch = publishInformation?.eTag;
				bool isDeploymentManifestFileSaved;
				SPFile sPFile = mage.GenerateManifests(etagMatch, out isDeploymentManifestFileSaved);
				text = SPUrlUtility.CombineUrl(sPFile.Web.Url, sPFile.Url);
				if (isDeploymentManifestFileSaved)
				{
					selfSigned = mage.UseSelfCertificate;
					packageId = solutionFolder3.Name;
					SetPublishInformation(solutionFolder, new PublishInformation(solutionFolder3.Name, version.ToString(), utcNow, sPFile.ETag, newLobSystemTimeStampsHash, text, selfSigned));
					CleanUpFolder(solutionFolder2);
				}
				else
				{
					CleanUpFolder(solutionFolder3);
					publishInformation = GetPublishInformation(solutionFolder, deploymentManifestFileName);
					packageId = ((publishInformation == null) ? string.Empty : publishInformation.SolutionVersionFolderName);
				}
			}
			catch (Exception ex)
			{
				CleanUpFolder(solutionFolder3);
				logPublishing?.Invoke(LoggingCategory.FatalError, string.Format(CultureInfo.CurrentUICulture, Resources.ResourceManager.GetString("PublishingPublishFailedWithReason"), new object[2] { solutionName, ex.Message }));
				throw;
			}
		}
		else
		{
			packageId = publishInformation.SolutionVersionFolderName;
			SetPublishInformation(solutionFolder, new PublishInformation(publishInformation.SolutionVersionFolderName, publishInformation.Version, utcNow, publishInformation.eTag, publishInformation.LobSystemHash, text, selfSigned));
		}
		return new PackageInfo(new Uri(text), packageId, selfSigned);
	}

	private static bool GetSolutionFolder(SPFolder parentFolder, string folderName, out SPFolder solutionFolder)
	{
		bool result = false;
		try
		{
			solutionFolder = parentFolder.SubFolders[folderName];
		}
		catch (ArgumentException)
		{
			solutionFolder = parentFolder.SubFolders.Add(folderName);
			result = true;
		}
		if (solutionFolder != null)
		{
			SetFolderProperty(solutionFolder, "DontSaveInTemplate", true);
			solutionFolder.Update();
		}
		return result;
	}

	private static bool GetSimpleSolutionFolder(SPFolder parentFolder, Version clientVersion, out SPFolder solutionFolder)
	{
		bool flag = false;
		flag = GetSolutionFolder(parentFolder, "ClientSolution", out solutionFolder);
		LobiClientInfo officeClientInfo = LobiClientUtility.GetOfficeClientInfo(clientVersion);
		if (!LobiClientUtility.IsOfficeClientVersion14(officeClientInfo))
		{
			string folderName = officeClientInfo.OfficeAssemblyVersion.Major.ToString(NumberFormatInfo.InvariantInfo);
			flag = GetSolutionFolder(solutionFolder, folderName, out solutionFolder);
		}
		return flag;
	}

	private static object GetFolderProperty(SPFolder solutionFolder, string propertyKey)
	{
		object result = null;
		if (solutionFolder.Properties.ContainsKey(propertyKey))
		{
			result = solutionFolder.Properties[propertyKey];
		}
		return result;
	}

	private static void SetFolderProperty(SPFolder solutionFolder, string propertyKey, object value)
	{
		if (solutionFolder.Properties.ContainsKey(propertyKey))
		{
			solutionFolder.Properties[propertyKey] = value;
		}
		else
		{
			solutionFolder.Properties.Add(propertyKey, value);
		}
	}

	private static PublishInformation GetPublishInformation(SPFolder solutionFolder, string deploymentManifestFileName)
	{
		string empty = string.Empty;
		object obj = null;
		DateTime newPublishTime = InitialPublishTime;
		string empty2 = string.Empty;
		string empty3 = string.Empty;
		string empty4 = string.Empty;
		string empty5 = string.Empty;
		bool selfSigned = false;
		if (solutionFolder == null || string.IsNullOrEmpty(deploymentManifestFileName))
		{
			return null;
		}
		SPFile fileFromFolder = GetFileFromFolder(solutionFolder, deploymentManifestFileName);
		if (fileFromFolder != null)
		{
			empty = SPUrlUtility.CombineUrl(new Uri(fileFromFolder.Web.Url).AbsoluteUri, fileFromFolder.Url);
			empty3 = GetFolderProperty(solutionFolder, "Client_CurrentVersionFolder") as string;
			empty2 = GetFolderProperty(solutionFolder, "Client_PublishedVersion") as string;
			empty4 = GetFolderProperty(solutionFolder, "Client_ManifestEtag") as string;
			empty5 = GetFolderProperty(solutionFolder, "Client_LobSystemHash") as string;
			obj = GetFolderProperty(solutionFolder, "Client_PublishedTime");
			if (obj != null)
			{
				try
				{
					newPublishTime = Convert.ToDateTime(obj, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
					newPublishTime = InitialPublishTime;
				}
			}
			object folderProperty = GetFolderProperty(solutionFolder, "Client_SelfSignedFlag");
			if (folderProperty != null)
			{
				try
				{
					selfSigned = Convert.ToBoolean(folderProperty, CultureInfo.InvariantCulture);
				}
				catch (FormatException)
				{
					selfSigned = false;
				}
			}
			if (string.IsNullOrEmpty(empty3) || string.IsNullOrEmpty(empty2))
			{
				return null;
			}
			return new PublishInformation(empty3, empty2, newPublishTime, empty4, empty5, empty, selfSigned);
		}
		return null;
	}

	private static void SetPublishInformation(SPFolder folder, PublishInformation info)
	{
		if (folder == null)
		{
			throw new ArgumentNullException("folder");
		}
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		SetFolderProperty(folder, "Client_CurrentVersionFolder", info.SolutionVersionFolderName);
		SetFolderProperty(folder, "Client_PublishedVersion", info.Version);
		SetFolderProperty(folder, "Client_PublishedTime", info.PublishTime);
		SetFolderProperty(folder, "Client_ManifestEtag", info.eTag);
		SetFolderProperty(folder, "Client_LobSystemHash", info.LobSystemHash);
		SetFolderProperty(folder, "Client_SelfSignedFlag", info.SelfSigned);
		SetFolderProperty(folder, "DontSaveInTemplate", true);
		folder.Update();
	}

	private static ChangeType DetectListChanges(SPList list, ChangeType changes, DateTime lastPublishTime)
	{
		ChangeType changeType = changes;
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Publishing.DetectListChanges"))
		{
			if ((changeType & ChangeType.VirtualListView) != ChangeType.VirtualListView && (changeType & ChangeType.VirtualListFile) != ChangeType.VirtualListFile)
			{
				SPChangeToken changeToken = new SPChangeToken(SPChangeCollection.CollectionScope.List, list.ID, lastPublishTime);
				SPChangeCollection changes2;
				try
				{
					changes2 = list.GetChanges(changeToken);
				}
				catch (SPException)
				{
					changeType = changeType | ChangeType.VirtualListFile | ChangeType.VirtualListView;
					return changeType;
				}
				List<Guid> list2 = new List<Guid>();
				if (changes2.Count > 0)
				{
					list2 = GetRelevantFiles(list);
					foreach (SPChange item in changes2)
					{
						if (item is SPChangeView)
						{
							changeType |= ChangeType.VirtualListView;
						}
						if (item is SPChangeFile sPChangeFile && list2.Contains(sPChangeFile.UniqueId))
						{
							changeType |= ChangeType.VirtualListFile;
						}
						if ((changeType & ChangeType.VirtualListView) == ChangeType.VirtualListView && (changeType & ChangeType.VirtualListFile) == ChangeType.VirtualListFile)
						{
							break;
						}
					}
				}
			}
		}
		return changeType;
	}

	private static ChangeType DetectModelChanges(SPList entityList, ChangeType changes, SPFolder prevSolutionVersionFolder, string currentLobSystemTimeStampsHash, out string newLobSystemTimeStampsHash, out List<Entity> currentAllEntities)
	{
		ChangeType changeType = changes;
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Publishing.DetectModelChanges"))
		{
			currentAllEntities = GetAllEntities(entityList);
			newLobSystemTimeStampsHash = GetAllEntitiesLobSystemModifiedTimeStampHash(currentAllEntities);
			if (prevSolutionVersionFolder == null)
			{
				changeType = ChangeType.Model;
			}
			if ((changeType & ChangeType.Model) != ChangeType.Model)
			{
				SPFile sPFile = null;
				sPFile = GetFileFromFolder(prevSolutionVersionFolder, string.Format(CultureInfo.InvariantCulture, "{0}.{1}", new object[2] { "metadata.xml", "deploy" }));
				if (sPFile != null)
				{
					List<EntityInfo> entities = RetrieveEntitiesInfo(sPFile.OpenBinaryStream());
					foreach (Entity currentAllEntity in currentAllEntities)
					{
						if (!FindEntity(currentAllEntity, entities))
						{
							changeType |= ChangeType.Model;
							break;
						}
					}
				}
				else
				{
					changeType |= ChangeType.Model;
				}
			}
			if ((changeType & ChangeType.Model) != ChangeType.Model && string.Compare(newLobSystemTimeStampsHash, currentLobSystemTimeStampsHash, StringComparison.Ordinal) != 0)
			{
				changeType |= ChangeType.Model;
			}
		}
		return changeType;
	}

	private static List<Guid> GetRelevantFiles(SPList list)
	{
		List<Guid> list2 = new List<Guid>();
		if (list == null)
		{
			return list2;
		}
		SPFolder folder = list.ParentWeb.GetFolder(SPUrlUtility.CombineUrl(list.RootFolder.Url, "/Item"));
		foreach (SPFile file in folder.Files)
		{
			list2.Add(file.UniqueId);
		}
		SPFolder folder2 = list.ParentWeb.GetFolder(SPUrlUtility.CombineUrl(list.RootFolder.Url, "/Item/Form"));
		foreach (SPFile file2 in folder2.Files)
		{
			list2.Add(file2.UniqueId);
		}
		return list2;
	}

	private static void CleanUpFolder(SPFolder folder)
	{
		folder?.Delete();
	}

	private static void GetListFilesChanges(SPList list, SPFolder solutionVersionFolder)
	{
		Collection<string> collection = new Collection<string>();
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Publishing.GetListFileChanges"))
		{
			foreach (string blockedFileExtension in list.ParentWeb.Site.WebApplication.BlockedFileExtensions)
			{
				collection.Add(blockedFileExtension);
			}
			string[] array = excludedFileNames;
			foreach (string item in array)
			{
				collection.Add(item);
			}
			SPFolder folder = list.ParentWeb.GetFolder(SPUrlUtility.CombineUrl(list.RootFolder.Url, "/Item/Form"));
			Publisher.CopyFiles(folder, solutionVersionFolder, collection);
			SPFolder folder2 = list.ParentWeb.GetFolder(SPUrlUtility.CombineUrl(list.RootFolder.Url, "/Item"));
			Publisher.CopyFiles(folder2, solutionVersionFolder, collection);
		}
	}

	private static void GetListViewsChanges(SPList list, SPFolder solutionVersionFolder)
	{
		foreach (SPView view in list.Views)
		{
			SPFile sPFile = solutionVersionFolder.Files.Add(string.Format(CultureInfo.InvariantCulture, "{0}.xml{1}", new object[2]
			{
				view.ID.ToString(),
				".deploy"
			}), Encoding.UTF8.GetBytes(view.SchemaXml), overwrite: true);
			if (sPFile != null)
			{
				MageUtil.SetDontSaveInTemplateFlag(sPFile);
			}
		}
	}

	private static void GetModelChanges(SPWeb web, SPList entityList, SPFolder solutionVersionFolder, List<Entity> currentAllEntities, Version clientVersion)
	{
		using (new SPMonitoredScope("Microsoft.Office.SharePoint.ClientExtensions.Publishing.GetModelChanges"))
		{
			if (currentAllEntities.Count <= 0)
			{
				currentAllEntities = GetAllEntities(entityList);
			}
			List<SPList> list = new List<SPList>();
			list.Add(entityList);
			if (LobiClientUtility.IsOfficeClientVersion14(LobiClientUtility.GetOfficeClientInfo(clientVersion)))
			{
				foreach (Entity currentAllEntity in currentAllEntities)
				{
					if (currentAllEntity.LobSystem.SystemType == SystemType.OData)
					{
						throw new PublishException(Resources.ResourceManager.GetString("ExternalListNotOfflineableClientErrorText"));
					}
				}
			}
			EntityTransmogrifier.Transform(web, currentAllEntities, solutionVersionFolder, clientVersion);
			GetVirtuaListEntityInformation(entityList, solutionVersionFolder);
		}
	}

	private static SPFile GetFileFromFolder(SPFolder folder, string fileName)
	{
		SPFile result = null;
		foreach (SPFile file in folder.Files)
		{
			if (file.Name.Equals(fileName))
			{
				result = file;
				break;
			}
		}
		return result;
	}

	private static void GetRelatedEntities(TypeDescriptor td, ref Dictionary<uint, Entity> entityTable)
	{
		if (td.IdentifierReference != null)
		{
			Identifier identifier = td.IdentifierReference.TryGetIdentifier();
			if (identifier != null && !entityTable.ContainsKey(identifier.Entity.Id))
			{
				entityTable.Add(identifier.Entity.Id, identifier.Entity);
			}
		}
		if (td.AssociationReference != null && td.AssociationReference.EntityReference != null)
		{
			Entity entity = td.AssociationReference.EntityReference.TryGetEntity();
			if (!entityTable.ContainsKey(entity.Id))
			{
				entityTable.Add(entity.Id, entity);
			}
		}
		foreach (TypeDescriptor childTypeDescriptor in td.ChildTypeDescriptors)
		{
			GetRelatedEntities(childTypeDescriptor, ref entityTable);
		}
	}

	private static List<Entity> GetAllEntities(SPList entityList)
	{
		SPSite site = entityList.ParentWeb.Site;
		SPServiceContext context = SPServiceContext.GetContext(site);
		AdministrationMetadataCatalog administrationMetadataCatalog = BdcServiceApplicationHelper.GetAdministrationMetadataCatalog(context);
		Entity entity = administrationMetadataCatalog.GetEntity(entityList.DataSource.GetProperty("EntityNamespace"), entityList.DataSource.GetProperty("Entity"));
		List<Entity> list = new List<Entity>();
		Dictionary<uint, Entity> entityTable = new Dictionary<uint, Entity>();
		entityTable.Add(entity.Id, entity);
		foreach (MethodInstance methodInstance in entity.MethodInstances)
		{
			if (methodInstance.HasReturnTypeDescriptor)
			{
				TypeDescriptor returnTypeDescriptor = methodInstance.ReturnTypeDescriptor;
				GetRelatedEntities(returnTypeDescriptor, ref entityTable);
			}
		}
		list.AddRange(entityTable.Values);
		return list;
	}

	private static string GetAllEntitiesLobSystemModifiedTimeStampHash(List<Entity> entities)
	{
		string empty = string.Empty;
		SortedList<string, string> sortedList = new SortedList<string, string>();
		foreach (Entity entity in entities)
		{
			sortedList.Add(entity.Namespace + entity.Name, GetEntityLobSystemModifiedTimeStamp(entity.LobSystem).ToString());
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (KeyValuePair<string, string> item in sortedList)
		{
			stringBuilder.Append(item.Value);
		}
		return GetTimeStampsHash(stringBuilder.ToString());
	}

	private static string GetTimeStampsHash(string allTimeStamps)
	{
		string empty = string.Empty;
		using SHA1CryptoServiceProvider sHA1CryptoServiceProvider = new SHA1CryptoServiceProvider();
		byte[] bytes = Encoding.UTF8.GetBytes(allTimeStamps);
		sHA1CryptoServiceProvider.ComputeHash(bytes);
		byte[] hash = sHA1CryptoServiceProvider.Hash;
		sHA1CryptoServiceProvider.Clear();
		return BitConverter.ToString(hash);
	}

	private static DateTime GetEntityLobSystemModifiedTimeStamp(LobSystem lobsystem)
	{
		DateTime result = DateTime.MinValue;
		if (lobsystem != null)
		{
			IEnumerator<Property> enumerator = lobsystem.Properties.GetEnumerator("_BCS_Config");
			while (enumerator.MoveNext())
			{
				if (enumerator.Current.Name == "LastModifiedTimestamp")
				{
					object value = enumerator.Current.Value;
					if (value is DateTime)
					{
						result = (DateTime)enumerator.Current.Value;
					}
					break;
				}
			}
		}
		return result;
	}

	private static bool FindEntity(Entity entity, List<EntityInfo> entities)
	{
		EntityInfo obj = new EntityInfo(entity.Namespace, entity.Name, entity.Version.ToString());
		foreach (EntityInfo entity2 in entities)
		{
			if (entity2.Equals(obj))
			{
				return true;
			}
		}
		return false;
	}

	private static List<EntityInfo> RetrieveEntitiesInfo(Stream modelFileStream)
	{
		List<EntityInfo> list = new List<EntityInfo>();
		using XmlReader xmlReader = XmlReader.Create(modelFileStream);
		xmlReader.MoveToContent();
		XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xmlReader.NameTable);
		xmlNamespaceManager.AddNamespace(string.Empty, "http://schemas.microsoft.com/windows/2007/BusinessDataCatalog");
		while (!xmlReader.EOF)
		{
			if (xmlReader.ReadToFollowing("Entity"))
			{
				xmlReader.MoveToAttribute("Namespace");
				string value = xmlReader.Value;
				xmlReader.MoveToAttribute("Name");
				string value2 = xmlReader.Value;
				xmlReader.MoveToAttribute("Version");
				string value3 = xmlReader.Value;
				list.Add(new EntityInfo(value, value2, value3));
			}
			xmlReader.Read();
		}
		return list;
	}

	private static void GetVirtuaListEntityInformation(SPList theVirtualList, SPFolder solutionVersionFolder)
	{
		using MemoryStream memoryStream = new MemoryStream();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.CloseOutput = false;
		xmlWriterSettings.ConformanceLevel = ConformanceLevel.Document;
		xmlWriterSettings.Encoding = Encoding.UTF8;
		xmlWriterSettings.OmitXmlDeclaration = false;
		using XmlWriter xmlWriter = XmlWriter.Create(memoryStream, xmlWriterSettings);
		xmlWriter.WriteStartDocument();
		xmlWriter.WriteStartElement("List", "http://schemas.microsoft.com/office/2006/03/OfficeBusinessApplication");
		xmlWriter.WriteAttributeString("Title", theVirtualList.Title);
		xmlWriter.WriteAttributeString("SiteId", theVirtualList.ParentWeb.ID.ToString());
		xmlWriter.WriteAttributeString("SiteTitle", theVirtualList.ParentWeb.Title);
		xmlWriter.WriteStartElement("Entity");
		xmlWriter.WriteAttributeString("LobSystemInstance", theVirtualList.DataSource.GetProperty("LobSystemInstance"));
		xmlWriter.WriteAttributeString("EntityNamespace", theVirtualList.DataSource.GetProperty("EntityNamespace"));
		xmlWriter.WriteAttributeString("EntityName", theVirtualList.DataSource.GetProperty("Entity"));
		xmlWriter.WriteAttributeString("SpecificFinder", theVirtualList.DataSource.GetProperty("SpecificFinder"));
		xmlWriter.WriteAttributeString("DefaultViewId", GetDefaultViewIDForSPList(theVirtualList));
		xmlWriter.WriteEndElement();
		xmlWriter.WriteStartElement("Views");
		foreach (SPView view in theVirtualList.Views)
		{
			if (!view.Hidden)
			{
				xmlWriter.WriteStartElement("View");
				xmlWriter.WriteAttributeString("Id", view.ID.ToString());
				xmlWriter.WriteAttributeString("DisplayName", view.Title);
				xmlWriter.WriteEndElement();
			}
		}
		xmlWriter.WriteEndElement();
		string[] defaultFormViews = GetDefaultFormViews(theVirtualList);
		if (defaultFormViews != null)
		{
			xmlWriter.WriteStartElement("Form");
			xmlWriter.WriteAttributeString("CreateView", defaultFormViews[0]);
			xmlWriter.WriteAttributeString("DisplayView", defaultFormViews[1]);
			xmlWriter.WriteAttributeString("EditView", defaultFormViews[2]);
			xmlWriter.WriteEndElement();
		}
		xmlWriter.WriteEndElement();
		xmlWriter.WriteEndDocument();
		if (memoryStream.CanSeek)
		{
			memoryStream.Seek(0L, SeekOrigin.Begin);
		}
		xmlWriter.Flush();
		memoryStream.Flush();
		SPFile sPFile = solutionVersionFolder.Files.Add("ExternalListManifest.xml.deploy", memoryStream, overwrite: true);
		if (sPFile != null)
		{
			MageUtil.SetDontSaveInTemplateFlag(sPFile);
		}
	}

	private static string[] GetDefaultFormViews(SPList list)
	{
		Assembly assembly = Assembly.Load("Microsoft.Office.InfoPath.Server, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c");
		Type type = assembly.GetType("Microsoft.Office.InfoPath.Server.Controls.WebUI.BrowserFormWebPart");
		PropertyInfo property = type.GetProperty("FormLocation");
		PropertyInfo property2 = type.GetProperty("DefaultView");
		string[] array = new string[3]
		{
			string.Empty,
			string.Empty,
			string.Empty
		};
		string[] array2 = new string[3] { list.DefaultNewFormUrl, list.DefaultDisplayFormUrl, list.DefaultEditFormUrl };
		string baseUrlPath = SPUrlUtility.CombineUrl(list.ParentWebUrl, "/Lists");
		string uriString = SPUrlUtility.CombineUrl(SPUrlUtility.CombineUrl(baseUrlPath, list.RootFolder.Name), "/Item/template.xsn");
		for (int i = 0; i < array.Length; i++)
		{
			if (array2[i] != null)
			{
				SPFile file = list.ParentWeb.GetFile(array2[i]);
				SPLimitedWebPartManager limitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
				foreach (Microsoft.SharePoint.WebPartPages.WebPart webPart in limitedWebPartManager.WebParts)
				{
					if (webPart.GetType().Equals(type))
					{
						string uriString2 = property.GetValue(webPart, null) as string;
						if (Uri.Compare(new Uri(uriString2, UriKind.Relative), new Uri(uriString, UriKind.Relative), UriComponents.PathAndQuery, UriFormat.UriEscaped, StringComparison.OrdinalIgnoreCase) == 0)
						{
							array[i] = property2.GetValue(webPart, null) as string;
							break;
						}
					}
				}
			}
			if (array[i] == null)
			{
				array[i] = string.Empty;
			}
		}
		return array;
	}

	private static string GetDefaultViewIDForSPList(SPList virtualList)
	{
		SPView sPView = null;
		if (virtualList.DefaultView != null)
		{
			sPView = virtualList.DefaultView;
		}
		else if (virtualList.Views.Count > 0)
		{
			sPView = virtualList.Views[0];
		}
		if (sPView == null)
		{
			throw new PublishException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("PublishingNoViewDefinedForVirtualList"), new object[1] { virtualList.Title }));
		}
		return sPView.ID.ToString();
	}
}
