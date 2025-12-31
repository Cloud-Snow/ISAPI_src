using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal class HubSharedContentTypeManager
{
	private TaxonomySession session;

	private SPWeb hubWeb;

	private SPSite hubSite;

	private Dictionary<SPContentTypeId, DateTime> sharedContentTypeIdList;

	private List<MetadataWebServiceApplicationProxy> relevantProxyList;

	private string temporaryLocation;

	private SPList packageList;

	private List<MetadataWebServiceApplicationProxy> RelevantProxyList
	{
		get
		{
			if (relevantProxyList == null)
			{
				relevantProxyList = new List<MetadataWebServiceApplicationProxy>();
				SPWebApplication webApplication = HubSite.WebApplication;
				foreach (SPServiceApplicationProxy proxy in webApplication.ServiceApplicationProxyGroup.Proxies)
				{
					MetadataWebServiceApplicationProxy metadataWebServiceApplicationProxy = proxy as MetadataWebServiceApplicationProxy;
					if (IsRelevantProxy(metadataWebServiceApplicationProxy))
					{
						relevantProxyList.Add(metadataWebServiceApplicationProxy);
					}
				}
				if (relevantProxyList.Count == 0)
				{
					ULS.SendTraceTag(1647406961u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "No proxy associated with the site {0} recognizes the site as a hub site", hubWeb.Url);
				}
			}
			return relevantProxyList;
		}
	}

	private Dictionary<SPContentTypeId, DateTime> SharedContentTypeIdList
	{
		get
		{
			if (sharedContentTypeIdList == null)
			{
				sharedContentTypeIdList = GetSharedContentTypeIds();
			}
			return sharedContentTypeIdList;
		}
	}

	private string TemporaryLocation
	{
		get
		{
			if (string.IsNullOrEmpty(temporaryLocation))
			{
				temporaryLocation = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
			}
			return temporaryLocation;
		}
	}

	private SPList PackageList
	{
		get
		{
			if (packageList == null)
			{
				packageList = HubConstants.GetPackageList(hubWeb);
			}
			return packageList;
		}
	}

	private SPSite HubSite => hubSite;

	internal HubSharedContentTypeManager(SPWeb rootWeb)
	{
		ULS.ShipAssertTag(947482932u, ULSCat.msoulscat_OSRV_Taxonomy, rootWeb != null);
		hubWeb = rootWeb;
		hubSite = rootWeb.Site;
		session = new TaxonomySession(hubSite);
	}

	internal void ProcessContentTypeChange(SPChangeContentType contentTypeChange)
	{
		if (contentTypeChange != null && IsSharedContentType(contentTypeChange.Id) && contentTypeChange.ChangeType == SPChangeType.Delete)
		{
			UnpublishContentType(contentTypeChange.Id, null);
		}
	}

	internal bool IsSharedContentType(SPContentTypeId contentTypeId)
	{
		return SharedContentTypeIdList.ContainsKey(contentTypeId);
	}

	internal DateTime GetLastPublishedDate(SPContentTypeId contentTypeId)
	{
		DateTime result = DateTime.MinValue;
		if (SharedContentTypeIdList.ContainsKey(contentTypeId))
		{
			result = SharedContentTypeIdList[contentTypeId];
		}
		return result;
	}

	internal Dictionary<MetadataWebServiceApplicationProxy, bool> PublishContentTypes(List<SPContentType> contentTypeList)
	{
		PublishingContext publishingContext = new PublishingContext();
		if (contentTypeList.Count == 0)
		{
			return publishingContext.Result;
		}
		SPContentType sPContentType = contentTypeList[0];
		try
		{
			EnsureTemporaryFolder();
			foreach (MetadataWebServiceApplicationProxy relevantProxy in RelevantProxyList)
			{
				TermStore termStore = session.GetTermStore(relevantProxy);
				if (termStore == null)
				{
					HubTimerJobDefinition.AddLogItem(hubWeb, relevantProxy.Name, Guid.Empty, string.Empty, "", sPContentType.Name, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.Publishing), Resources.GetString("ErrorTermStoreNotFound"), DateTime.Now.ToLocalTime());
					ULS.SendTraceTag(1647406947u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "Metadata web service application proxy {0} is not in a working state. Skip it.", relevantProxy.Name);
					publishingContext.Result[relevantProxy] = false;
					continue;
				}
				Guid id = termStore.Id;
				ULS.SendTraceTag(1647406948u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Publishing to term store {0}", id.ToString());
				string serviceApplicationName = id.ToString();
				try
				{
					serviceApplicationName = relevantProxy.ServiceApplicationName;
					foreach (SPContentType contentType in contentTypeList)
					{
						if (!publishingContext.ContainsModifiedPackage(contentType.Id, termStore.Id))
						{
							PublishContentTypeCore(publishingContext, contentType, termStore, relevantProxy, serviceApplicationName);
							continue;
						}
						ULS.SendTraceTag(1668965428u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Skipped term store {0} for content type {1} because it has been processed already.", termStore.Id.ToString(), contentType.Name);
					}
					publishingContext.Result[relevantProxy] = true;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1718235765u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Content type publish failed with exception. Proxy {0}. Content type {1}. {2}.", relevantProxy.Name, sPContentType.Name, ex.ToString());
					HubTimerJobDefinition.AddLogItem(hubWeb, relevantProxy.Name, termStore.Id, serviceApplicationName, "", sPContentType.Name, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.Publishing), ex.Message, DateTime.Now.ToLocalTime());
					publishingContext.Result[relevantProxy] = false;
				}
			}
		}
		finally
		{
			CleanUpTemporaryFolder();
		}
		ULS.SendTraceTag(1647406953u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "PublishContentType ends for content type list");
		return publishingContext.Result;
	}

	internal Dictionary<MetadataWebServiceApplicationProxy, bool> UnpublishContentType(SPContentTypeId contentTypeId, string contentTypeName)
	{
		ULS.SendTraceTag(1647406954u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "UnpublishContentType starts for content type {0}", contentTypeId.ToString());
		List<Guid> list = new List<Guid>();
		string packageId = contentTypeId.ToString();
		Dictionary<MetadataWebServiceApplicationProxy, bool> dictionary = new Dictionary<MetadataWebServiceApplicationProxy, bool>();
		foreach (MetadataWebServiceApplicationProxy relevantProxy in RelevantProxyList)
		{
			TermStore termStore = session.GetTermStore(relevantProxy);
			if (termStore == null)
			{
				string text = contentTypeName;
				if (string.IsNullOrEmpty(text))
				{
					text = contentTypeId.ToString();
				}
				HubTimerJobDefinition.AddLogItem(hubWeb, relevantProxy.Name, Guid.Empty, string.Empty, "", text, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.Unpublishing), Resources.GetString("ErrorTermStoreNotFound"), DateTime.Now.ToLocalTime());
				ULS.SendTraceTag(1647406955u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Monitorable, "Metadata web service application proxy {0} is not in a working state. Skip it.", relevantProxy.Name);
				dictionary[relevantProxy] = false;
				continue;
			}
			Guid id = termStore.Id;
			ULS.SendTraceTag(1647406956u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Unpublishing content type to term store {0}", id.ToString());
			if (!list.Contains(id))
			{
				string serviceApplicationName = id.ToString();
				try
				{
					list.Add(id);
					string serviceApplicationName2 = relevantProxy.ServiceApplicationName;
					serviceApplicationName = serviceApplicationName2;
					Guid partitionId = termStore.PartitionId;
					relevantProxy.UnpublishPackage(partitionId, packageId, HubConstants.TypeIdContentType);
					ULS.SendTraceTag(1647406957u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Unpublished the content type on term store {0}", id.ToString());
					UpdatePackageList(id, serviceApplicationName2, packageId, HubConstants.TypeIdContentType, isPublished: false);
					dictionary[relevantProxy] = true;
					Audit(relevantProxy, contentTypeId, isPublishing: false);
					ULS.SendTraceTag(1647406958u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updated the package list");
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1667773814u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to unpublish content type {0} for proxy {1}: {2}", contentTypeId.ToString(), relevantProxy.Name, ex.ToString());
					dictionary[relevantProxy] = false;
					HubTimerJobDefinition.AddLogItem(hubWeb, relevantProxy.Name, id, serviceApplicationName, hubWeb.Url, contentTypeId.ToString(), null, SyndicationUtility.GetReadableStatus(SyndicationStatus.Unpublishing), ex.Message, DateTime.Now.ToLocalTime());
				}
			}
			else
			{
				ULS.SendTraceTag(1647406959u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Skipped term store {0} because it has been processed", id.ToString());
			}
		}
		ULS.SendTraceTag(1647406960u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "UnpublishContentType ends for content type {0}", contentTypeId.ToString());
		return dictionary;
	}

	private void EnsureTemporaryFolder()
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(TemporaryLocation);
		CleanUpTemporaryFolder();
		directoryInfo.Create();
	}

	private void CleanUpTemporaryFolder()
	{
		DirectoryInfo directoryInfo = new DirectoryInfo(TemporaryLocation);
		if (directoryInfo.Exists)
		{
			directoryInfo.Delete(recursive: true);
		}
	}

	private void PublishContentTypeCore(PublishingContext publishingContext, SPContentType contentType, TermStore store, MetadataWebServiceApplicationProxy proxy, string serviceApplicationName)
	{
		Guid partitionId = store.PartitionId;
		string packageId = contentType.Id.ToString();
		string text = null;
		if (publishingContext.ExportedPackages.ContainsKey(contentType.Id))
		{
			text = publishingContext.ExportedPackages[contentType.Id];
		}
		if (string.IsNullOrEmpty(text))
		{
			text = ExportContentType(proxy, contentType);
			publishingContext.ExportedPackages[contentType.Id] = text;
			ULS.SendTraceTag(1647406946u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Content type {0} has been exported to a local path {1}", contentType.Name, text);
		}
		else
		{
			ULS.SendTraceTag(1668965429u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Content type {0} is using a previously exported package for proxy {1}.", contentType.Name, proxy.Name);
		}
		string text2 = ModifyPackageForUpload(text, store.Id, partitionId, packageId, HubConstants.TypeIdContentType);
		ULS.SendTraceTag(1647406949u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Prepared the content type package.");
		publishingContext.SetModifiedPackage(store.Id, contentType.Id, text2);
		proxy.PublishPackage(text2);
		ULS.SendTraceTag(1668965430u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Published to term store {0}", store.Id.ToString());
		UpdatePackageList(store.Id, serviceApplicationName, packageId, HubConstants.TypeIdContentType, isPublished: true);
		Audit(proxy, contentType.Id, isPublishing: true);
		ULS.SendTraceTag(1647406951u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Updated the package list");
	}

	private void Audit(MetadataWebServiceApplicationProxy proxy, SPContentTypeId contentTypeId, bool isPublishing)
	{
		StringBuilder stringBuilder = new StringBuilder();
		Uri uri = new Uri(HubSite.Url);
		stringBuilder.AppendFormat("<ContentTypeHub Uri=\"{0}\">", uri.AbsoluteUri);
		stringBuilder.AppendFormat("<Proxy>{0}</Proxy>", proxy.Name);
		stringBuilder.AppendFormat("<ContentType Id='{0}' Publishing='{1}' />", contentTypeId.ToString(), XmlConvert.ToString(isPublishing));
		stringBuilder.Append("</ContentTypeHub>");
		string eventName = (isPublishing ? Resources.GetString("AuditEventNamePublishContentType") : Resources.GetString("AuditEventNameUnpublishContentType"));
		HubSite.Audit.WriteAuditEvent(eventName, Resources.GetString("AuditEventSourceHub"), stringBuilder.ToString());
	}

	private string ExportContentType(MetadataWebServiceApplicationProxy proxy, SPContentType contentType)
	{
		ExportHelper exportHelper = new ExportHelper(proxy, hubWeb.Site, TemporaryLocation);
		return exportHelper.Export(contentType);
	}

	private void UpdatePackageList(Guid storeId, string serviceApplicationName, string packageId, Guid typeId, bool isPublished)
	{
		int num = DeletePackageListItemIfExisting(storeId, packageId);
		if (isPublished || num != 0)
		{
			SPListItem sPListItem = PackageList.AddItem();
			sPListItem[HubConstants.FieldIdStoreId] = storeId.ToString();
			sPListItem[HubConstants.FieldIdStoreName] = serviceApplicationName;
			sPListItem[HubConstants.FieldIdPackageId] = packageId;
			sPListItem[HubConstants.FieldIdPackageType] = typeId.ToString();
			sPListItem[HubConstants.FieldIdUnpublished] = !isPublished;
			sPListItem.Update();
		}
	}

	private int DeletePackageListItemIfExisting(Guid storeId, string packageId)
	{
		int count = 0;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<Where><Eq>");
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<FieldRef ID=\"{0}\" />", new object[1] { HubConstants.FieldIdPackageId.ToString() });
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Value Type=\"Text\">{0}</Value>", new object[1] { packageId });
		stringBuilder.Append("</Eq></Where>");
		stringBuilder.Append(ContentIterator.ItemEnumerationOrderByNVPField);
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = stringBuilder.ToString();
		sPQuery.RowLimit = 200u;
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(PackageList, sPQuery, checked(delegate(SPListItem item)
		{
			string text = (string)item[HubConstants.FieldIdStoreId];
			if (!string.IsNullOrEmpty(text))
			{
				Guid guid = Guid.Empty;
				try
				{
					guid = new Guid(text);
				}
				catch (FormatException)
				{
					ULS.SendTraceTag(1634022710u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Package list contains a list item {0} that has an invalid service application Id", item.ID);
				}
				if (guid == storeId)
				{
					item.Delete();
					count++;
				}
			}
		}), (SPListItem item, Exception e) => true);
		return count;
	}

	private Dictionary<SPContentTypeId, DateTime> GetSharedContentTypeIds()
	{
		SPList sPList = HubConstants.GetPackageList(hubWeb);
		if (sPList == null)
		{
			throw new InvalidOperationException();
		}
		ContentIterator contentIterator = new ContentIterator();
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = ContentIterator.ItemEnumerationOrderByID;
		sPQuery.RowLimit = 200u;
		Dictionary<SPContentTypeId, DateTime> contentTypeIdList = new Dictionary<SPContentTypeId, DateTime>();
		contentIterator.ProcessListItems(sPList, sPQuery, fIterateInReverseOrder: false, delegate(SPListItem item)
		{
			if (item[HubConstants.FieldIdPackageType] != null && item[HubConstants.FieldIdUnpublished] != null)
			{
				string g = (string)item[HubConstants.FieldIdPackageType];
				bool flag = (bool)item[HubConstants.FieldIdUnpublished];
				Guid empty = Guid.Empty;
				try
				{
					empty = new Guid(g);
				}
				catch (FormatException)
				{
					empty = Guid.Empty;
				}
				if (empty == HubConstants.TypeIdContentType && !flag)
				{
					string text = (string)item[HubConstants.FieldIdPackageId];
					if (!string.IsNullOrEmpty(text))
					{
						try
						{
							SPContentTypeId key = new SPContentTypeId(text);
							string s = (string)item[SPBuiltInFieldId.Last_x0020_Modified];
							if (!DateTime.TryParse(s, out var result))
							{
								result = DateTime.MinValue;
							}
							if (!contentTypeIdList.ContainsKey(key) || contentTypeIdList[key] < result)
							{
								contentTypeIdList[key] = result;
							}
							return;
						}
						catch (ArgumentException)
						{
							ULS.SendTraceTag(1630562100u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Skip item {0} in the package list because its package Id is not a valid content type id", item.ID);
							return;
						}
					}
					ULS.SendTraceTag(1630562101u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Skip item {0} in the package list because it has empty package Id.", item.ID);
				}
			}
			else
			{
				ULS.SendTraceTag(1634022711u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Invalid list item in the packages list. Item Id: {0}", item.ID);
			}
		}, (SPListItem item, Exception e) => true);
		return contentTypeIdList;
	}

	private static string ModifyPackageForUpload(string filePath, Guid storeId, Guid rawPartitionId, string packageId, Guid typeId)
	{
		string modifiedFilePath = GetModifiedFilePath(filePath, storeId);
		byte[] array = WriteHeader(rawPartitionId, packageId, typeId);
		int num = 0;
		using FileStream fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read);
		using FileStream fileStream2 = new FileStream(modifiedFilePath, FileMode.CreateNew, FileAccess.Write);
		fileStream2.Write(array, 0, array.Length);
		byte[] array2 = new byte[4096];
		while ((num = fileStream.Read(array2, 0, array2.Length)) > 0)
		{
			fileStream2.Write(array2, 0, num);
		}
		return modifiedFilePath;
	}

	private static string GetModifiedFilePath(string filePath, Guid storeId)
	{
		FileInfo fileInfo = new FileInfo(filePath);
		string directoryName = fileInfo.DirectoryName;
		string name = fileInfo.Name;
		return Path.Combine(directoryName, storeId.ToString("N") + name);
	}

	private static byte[] WriteHeader(Guid rawPartitionId, string packageId, Guid typeId)
	{
		byte[] bytes = Encoding.ASCII.GetBytes(packageId);
		checked
		{
			byte[] array = new byte[32 + bytes.Length + 1];
			int num = 0;
			Array.Copy(rawPartitionId.ToByteArray(), 0, array, num, 16);
			num += 16;
			Array.Copy(bytes, 0, array, num, bytes.Length);
			num += bytes.Length;
			array[num++] = 32;
			Array.Copy(typeId.ToByteArray(), 0, array, num, 16);
			return array;
		}
	}

	private bool IsRelevantProxy(MetadataWebServiceApplicationProxy metadataProxy)
	{
		bool result = false;
		if (metadataProxy != null && metadataProxy.Status == SPObjectStatus.Online)
		{
			try
			{
				Guid rawPartitionId = metadataProxy.GetRawPartitionId(HubSite);
				Uri contentTypeSyndicationHub = metadataProxy.GetContentTypeSyndicationHub(rawPartitionId);
				Uri targetUri = new Uri(hubWeb.Url);
				if (contentTypeSyndicationHub != null && SyndicationUtility.IsHubSite(contentTypeSyndicationHub, targetUri))
				{
					if (HubSite.SiteSubscription != null && !metadataProxy.GetIsServiceApplicationPartitioned())
					{
						result = false;
						ULS.SendTraceTag(1664641633u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "A site {0} in a subscription cannot be used as a hub for non-partitioned service application {1}", contentTypeSyndicationHub, metadataProxy.Name);
						HubTimerJobDefinition.AddLogItem(hubWeb, metadataProxy.Name, Guid.Empty, string.Empty, hubWeb.Url, string.Empty, null, SyndicationUtility.GetReadableStatus(SyndicationStatus.None), Resources.GetString("ErrorIncompatibleHub"), DateTime.Now.ToLocalTime());
					}
					else
					{
						result = true;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1667773815u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to get term store {0}", ex.ToString());
			}
		}
		return result;
	}
}
