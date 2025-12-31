using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.VideoSets;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.ReliabilityMonitoring;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object on a SharePoint Server publishing site.</summary>
[ClientCallableType(ServerTypeId = "E32A87F7-B866-407D-971D-027ED940D50F", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
public class DocumentSet
{
	private const uint s_MAXITEMSTOSYNC = 10u;

	private const int BYTES_PER_MB = 1048576;

	private const int BYTES_PER_GB = 1073741824;

	private const long MAXPACKAGESIZE = 2147483648L;

	private const long MAXSPOPACKAGESIZE = 52428800L;

	private const string strFolderProp_LastModifiedSFs = "LastModifiedSFs";

	private const string strFolderProp_LastModifiedACTs = "LastModifiedACTs";

	private const string strFolderProp_LastModifiedDDs = "LastModifiedDDs";

	private const string OfficialFileLinkOverlay = "linkoverlay.gif";

	private const string LgOfficialFileLinkOverlay = "lg_linkoverlay.png";

	internal const string LinkStub = "linkstub.aspx";

	internal const string strDocSetProp_LastRefresh = "docset_LastRefresh";

	internal const string strDocSetProp_SkipProvision = "docset_SkipProvision";

	internal const string strDocSetProp_ProgId = "HTML_x0020_File_x0020_Type";

	private const string strRootFolderProp_EventReceiversProvisioned = "EventReceiversProvisioned";

	private const string relationship_DocSet_Properties = "http://microsoft.com/docset/MainProperties";

	private const string relationship_DocSet_File = "http://microsoft.com/docset/File";

	private const string relationship_DocSet_Folder = "http://microsoft.com/docset/Folder";

	private const string relationship_DocSet_FileNameMapping = "http://microsoft.com/docset/FileNameMapping";

	private const string relationship_DocSet_File_Properties = "http://microsoft.com/docset/FileProperties";

	internal const string KeepDocIdForItems = "_dlc_KeepDocIdForItems";

	private const string nsShadowLink = "http://schemas.microsoft.com/office/documentsets/shadowlink";

	private const string nsShadowBackLink = "http://schemas.microsoft.com/office/documentsets/shadowbacklink";

	private const string attrShadowID = "ShadowID";

	private const string attrDocSetID = "DocSetID";

	private SPFolder m_folder;

	private SPListItem m_item;

	private DocumentSetVersionCollection m_snapshotCollection;

	private DocumentSetTemplate m_docsetTemplate;

	internal static string ProgressHtml = "<span id=\"lroProgressText\"></span><br /><br />";

	private static string[] _charsDecoded = new string[4] { "[", "]", "^", "`" };

	private static string[] _charsEncoded = new string[4] { "%5B", "%5D", "%5E", "%60" };

	private static string[] _charsOverDecoded = new string[1] { "'" };

	private static string[] _charsOverEncoded = new string[1] { "%27" };

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPFolder" /> object that contains this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPFolder" /> object that contains this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public SPFolder Folder => m_folder;

	/// <summary>Gets a <see cref="T:Microsoft.SharePoint.SPListItem" /> object that is associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that is associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets" /> object.</returns>
	public SPListItem Item
	{
		get
		{
			if (m_item == null)
			{
				m_item = m_folder.Item;
			}
			return m_item;
		}
	}

	/// <summary>Gets the parent list of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The parent list of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public SPList ParentList => Item.ParentList;

	/// <summary>Gets the parent folder of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The parent folder of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public SPFolder ParentFolder => m_folder.ParentFolder;

	/// <summary>Gets the content type for the document set.</summary>
	/// <returns>The content type for the document set.</returns>
	public SPContentType ContentType => Item.ContentType;

	/// <summary>Gets the content type template associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The content type template associated with this <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public DocumentSetTemplate ContentTypeTemplate
	{
		get
		{
			if (m_docsetTemplate == null)
			{
				m_docsetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(ContentType);
			}
			return m_docsetTemplate;
		}
	}

	/// <summary>Gets the URL of the Welcome page for the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The URL of the Welcome page for the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public virtual string WelcomePageUrl => GetWelcomePageUrl();

	/// <summary>Gets the version collection of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The version collection of the <see cref="P:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public DocumentSetVersionCollection VersionCollection
	{
		get
		{
			if (m_snapshotCollection == null)
			{
				m_snapshotCollection = new DocumentSetVersionCollection(m_folder);
			}
			return m_snapshotCollection;
		}
	}

	internal string SubmissionServerRelativeUrl => Folder.ServerRelativeUrl + ".zip";

	private Uri SubmissionUrl => new Uri(SPUrlUtility.CombineUrl(Folder.ParentWeb.Url, SubmissionServerRelativeUrl), UriKind.Absolute);

	/// <summary>Gets the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object from a specified <see cref="T:Microsoft.SharePoint.SPFolder" /> object.</summary>
	/// <returns>The 
	/// <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	/// <param name="folder">The folder from which to retrieve the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" />.</param>
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static DocumentSet GetDocumentSet([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPFolder folder)
	{
		return new DocumentSet(folder);
	}

	internal static DocumentSet GetDocumentSet(SPFolder folder, SPListItem item)
	{
		DocumentSet documentSet = null;
		if (item != null && item.ContentTypeId.IsChildOf(DlcContentTypeIds.VideoSet))
		{
			return VideoSet.GetVideoSet(folder, item);
		}
		return new DocumentSet(folder, item);
	}

	protected DocumentSet(SPFolder folder)
	{
		m_folder = folder;
	}

	protected DocumentSet(SPFolder folder, SPListItem item)
	{
		m_folder = folder;
		m_item = item;
	}

	internal string GetWelcomePageUrl(string rootFolderUrl = null)
	{
		string welcomePageName = DocumentSetTemplate.GetWelcomePageName(Item.ContentTypeId);
		if (string.IsNullOrWhiteSpace(rootFolderUrl))
		{
			rootFolderUrl = Folder.ServerRelativeUrl;
		}
		string url = ContentType.ResourceFolder.Url;
		StringBuilder stringBuilder = new StringBuilder(ParentList.ParentWeb.Url);
		if (stringBuilder[stringBuilder.Length - 1] != '/')
		{
			stringBuilder.Append("/");
		}
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "{0}/{1}?ID={2}&FolderCTID={3}&List={4}&RootFolder={5}&RecSrc={6}", url, welcomePageName, Item.ID, Item.ContentTypeId.ToString(), ParentList.ID.ToString(), SPHttpUtility.UrlKeyValueEncode(rootFolderUrl), SPHttpUtility.UrlKeyValueEncode(Folder.ServerRelativeUrl));
		return stringBuilder.ToString();
	}

	internal static bool ProvisionListForDocSet(SPList list, DocumentSetTemplate docSetTemplate)
	{
		SPContentTypeCollection contentTypes = list.ContentTypes;
		SPFolder rootFolder = list.RootFolder;
		AllowedContentTypeCollection allowedContentTypes = docSetTemplate.AllowedContentTypes;
		bool flag = true;
		try
		{
			string text = (string)rootFolder.Properties["LastModifiedACTs_" + docSetTemplate.m_ct.Id.ToString()];
			if (!string.IsNullOrEmpty(text))
			{
				DateTime dateTime = DateTime.Parse(text, CultureInfo.InvariantCulture);
				if (allowedContentTypes.LastModified < dateTime)
				{
					flag = false;
				}
			}
		}
		catch (FormatException)
		{
			flag = true;
		}
		if (flag)
		{
			try
			{
				List<SPContentType> list2 = null;
				bool flag2 = false;
				foreach (SPContentTypeId item in allowedContentTypes)
				{
					bool flag3 = false;
					foreach (SPContentType item2 in contentTypes)
					{
						if (item2.Id.Parent == item)
						{
							flag3 = true;
							break;
						}
					}
					if (!flag3)
					{
						if (list2 == null)
						{
							list2 = new List<SPContentType>(rootFolder.ContentTypeOrder);
						}
						SPContentType contentType = list.ParentWeb.AvailableContentTypes[item];
						contentTypes.Add(contentType);
						flag2 = true;
					}
				}
				if (flag2)
				{
					list = list.ParentWeb.Lists[list.ID];
					rootFolder = list.RootFolder;
					rootFolder.UniqueContentTypeOrder = list2;
					rootFolder.Update();
					list = list.ParentWeb.Lists[list.ID];
				}
				rootFolder.Properties["LastModifiedACTs_" + docSetTemplate.m_ct.Id.ToString()] = DateTime.UtcNow.ToString(CultureInfo.InvariantCulture);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(964126310u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionListForDocSet ProvisionAllowedContentTypes for list {0} ({1}): throws exception: {2}. Stacktrace: {3}.", list.RootFolder.Url, list.ID.ToString(), ex2.Message, ex2.StackTrace);
				throw;
			}
		}
		flag |= ProvisionEventReceivers(list);
		flag |= ProvisionSharedFields(list, docSetTemplate);
		if (flag)
		{
			rootFolder.Update();
		}
		return flag;
	}

	internal bool NeedsRefresh()
	{
		AllowedContentTypeCollection allowedContentTypes = ContentTypeTemplate.AllowedContentTypes;
		bool result = true;
		try
		{
			string text = (string)Item.Properties["docset_LastRefresh"];
			if (!string.IsNullOrEmpty(text))
			{
				DateTime dateTime = DateTime.Parse(text, CultureInfo.InvariantCulture);
				if (allowedContentTypes.LastModified < dateTime)
				{
					result = false;
				}
			}
		}
		catch (FormatException)
		{
			result = true;
		}
		return result;
	}

	internal void RefreshInstance()
	{
		Provision(bProvisionDefaultContent: false, null);
	}

	internal static void ProvisionCTEventReceivers(SPContentType contentType)
	{
		try
		{
			if (contentType == null)
			{
				return;
			}
			bool flag = false;
			SPEventReceiverDefinition sPEventReceiverDefinition = null;
			SPEventReceiverDefinition sPEventReceiverDefinition2 = null;
			SPEventReceiverDefinitionCollection eventReceivers = contentType.EventReceivers;
			while (eventReceivers == null)
			{
				if (contentType.Parent != null)
				{
					contentType = contentType.Parent;
					eventReceivers = contentType.EventReceivers;
					continue;
				}
				return;
			}
			SPWeb parentWeb = contentType.ParentWeb;
			contentType = parentWeb.ContentTypes[contentType.Id];
			sPEventReceiverDefinition = CommonUtility.GetEventHandler(contentType.EventReceivers, "DocumentSet ItemUpdated", SPEventReceiverType.ItemUpdated);
			sPEventReceiverDefinition2 = CommonUtility.GetEventHandler(contentType.EventReceivers, "DocumentSet ItemAdded", SPEventReceiverType.ItemAdded);
			if (sPEventReceiverDefinition == null)
			{
				CommonUtility.AddEventHandler(contentType, "DocumentSet ItemUpdated", typeof(DocumentSetEventReceiver), SPEventReceiverType.ItemUpdated, 100, SPEventReceiverSynchronization.Synchronous);
				flag = true;
			}
			if (sPEventReceiverDefinition2 == null)
			{
				CommonUtility.AddEventHandler(contentType, "DocumentSet ItemAdded", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemAdded, 100, SPEventReceiverSynchronization.Synchronous);
				flag = true;
			}
			if (flag)
			{
				contentType.UpdateIncludingSealedAndReadOnly(updateChildren: true);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2103203u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionCTEventReceivers ProvisionEventReceivers for ct {0} ({1}): throws exception: {2}. Stacktrace: {3}.", contentType.Name, contentType.Id.ToString(), ex.Message, ex.StackTrace);
			throw;
		}
	}

	internal static bool ProvisionEventReceivers(SPList list)
	{
		bool flag = true;
		try
		{
			string value = (string)list.RootFolder.Properties["EventReceiversProvisioned"];
			if (!string.IsNullOrEmpty(value))
			{
				bool flag2 = bool.Parse(value);
				flag = !flag2;
			}
			SPEventReceiverDefinition eventHandler = CommonUtility.GetEventHandler(list.EventReceivers, "DocSetItemsEventReceiver ItemAdding", SPEventReceiverType.ItemAdding);
			if (eventHandler != null)
			{
				flag = false;
			}
		}
		catch (FormatException)
		{
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(845379939u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionEventReceivers for list {0} ({1}): start", list.RootFolder.Url, list.ID.ToString());
			try
			{
				bool flag3 = false;
				SPList list2 = null;
				if (EcmCommonUrls.TryGetList(list.ParentWeb, EcmCommonUrls.Id.DropOffZone, out list2) && list2 != null && list2.ID == list.ID)
				{
					flag3 = true;
				}
				if (!flag3)
				{
					CommonUtility.AddEventHandler(list, "DocSetItemsEventReceiver ItemAdding", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemAdding, 100);
					CommonUtility.AddEventHandler(list, "DocSetItemsEventReceiver ItemUpdating", typeof(DocumentSetItemsEventReceiver), SPEventReceiverType.ItemUpdating, 100);
				}
				list.RootFolder.Properties["EventReceiversProvisioned"] = bool.TrueString;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(845379940u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionEventReceivers for list {0} ({1}): throws exception: {2}. Stacktrace: {3}.", list.RootFolder.Url, list.ID.ToString(), ex2.Message, ex2.StackTrace);
				throw;
			}
			ULS.SendTraceTag(845379941u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionEventReceivers for list {0} ({1}): end", list.RootFolder.Url, list.ID.ToString());
		}
		return flag;
	}

	internal static bool ProvisionSharedFields(SPList list, DocumentSetTemplate docSetTemplate)
	{
		SharedFieldCollection sharedFields = docSetTemplate.SharedFields;
		bool flag = true;
		try
		{
			string text = (string)list.RootFolder.Properties["LastModifiedSFs_" + docSetTemplate.m_ct.Id.ToString()];
			if (!string.IsNullOrEmpty(text))
			{
				DateTime dateTime = DateTime.Parse(text, CultureInfo.InvariantCulture);
				if (sharedFields.LastModified < dateTime)
				{
					flag = false;
				}
			}
		}
		catch (FormatException)
		{
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(845379942u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionSharedFields for list {0} ({1}): start", list.RootFolder.Url, list.ID.ToString());
			try
			{
				SPContentTypeCollection contentTypes = list.ContentTypes;
				AllowedContentTypeCollection allowedContentTypes = docSetTemplate.AllowedContentTypes;
				foreach (SPContentTypeId item in allowedContentTypes)
				{
					SPContentType sPContentType = null;
					foreach (SPContentType item2 in contentTypes)
					{
						if (item2.Id.Parent == item)
						{
							sPContentType = item2;
							break;
						}
					}
					if (sPContentType != null)
					{
						bool flag2 = false;
						foreach (SPField item3 in sharedFields)
						{
							SPFieldLink sPFieldLink = null;
							try
							{
								sPFieldLink = sPContentType.FieldLinks[item3.Id];
							}
							catch
							{
								sPFieldLink = null;
							}
							if (sPFieldLink == null)
							{
								sPFieldLink = new SPFieldLink(item3);
								sPContentType.FieldLinks.Add(sPFieldLink);
								flag2 = true;
								sPFieldLink = sPContentType.FieldLinks[item3.Id];
							}
							if (!sPFieldLink.ReadOnly && !sPFieldLink.ShowInDisplayForm)
							{
								sPFieldLink.ShowInDisplayForm = true;
								flag2 = true;
							}
						}
						if (!flag2)
						{
							continue;
						}
						bool readOnly = sPContentType.ReadOnly;
						try
						{
							if (readOnly)
							{
								sPContentType.ReadOnly = false;
							}
							sPContentType.Update(updateChildren: false);
						}
						finally
						{
							if (readOnly)
							{
								sPContentType.ReadOnly = true;
								sPContentType.Update(updateChildren: false);
							}
						}
						ULS.SendTraceTag(845379943u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionSharedFields for list {0} ({1}): content type ({2}) update", list.RootFolder.Url, list.ID.ToString(), sPContentType.Name);
					}
					else
					{
						ULS.SendTraceTag(845379944u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionSharedFields for list {0} ({1}): expected content type ({2}) not found on the list", list.RootFolder.Url, list.ID.ToString(), item.ToString());
					}
				}
				list.RootFolder.Properties["LastModifiedSFs_" + docSetTemplate.m_ct.Id.ToString()] = DateTime.UtcNow.ToString(CultureInfo.InvariantCulture);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(845379945u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionSharedFields for list {0} ({1}): throws exception: {2}. Stacktrace: {3}.", list.RootFolder.Url, list.ID.ToString(), ex2.Message, ex2.StackTrace);
				throw;
			}
			ULS.SendTraceTag(845379946u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionSharedFields for list {0} ({1}): end", list.RootFolder.Url, list.ID.ToString());
		}
		return flag;
	}

	internal static void UpdateProgressText(SPLongOperationState state, string statusText)
	{
		string status = "<script>\r\n                                    lroMarkerSpan = document.getElementById('lroProgressText');\r\n                                    if (lroMarkerSpan != null)\r\n                                    {\r\n                                        lroProgressSpan = lroMarkerSpan.parentNode;\r\n                                        if (lroProgressSpan != null)\r\n                                        {\r\n                                            lroProgressSpan.innerHTML = '" + SPEncode.ScriptEncode(ProgressHtml + statusText) + "';\r\n                                        }\r\n                                    }\r\n                        </script>";
		state.Status = status;
	}

	internal static bool ShouldSkipWorkItemTimerJob(SPWeb web, int timeToWaitInMinutes)
	{
		bool result = false;
		if (web != null)
		{
			TimeSpan timeSpan = DateTime.UtcNow - web.Created;
			result = !web.Provisioned || timeSpan.TotalMinutes < (double)timeToWaitInMinutes;
		}
		return result;
	}

	private void ProvisionDefaultDocuments(SPLongOperationState longOperationState)
	{
		using (new SPMonitoredScope("DocumentSet: ProvisionDefaultDocuments", 2147483647u, new SPSqlQueryCounter()))
		{
			ULS.SendTraceTag(845379947u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionDefaultDocuments for docset {0}: start", m_folder.Url);
			try
			{
				DefaultDocumentCollection defaultDocuments = ContentTypeTemplate.DefaultDocuments;
				SharedFieldCollection sharedFields = ContentTypeTemplate.SharedFields;
				SPListItem item = Item;
				bool addSetName = defaultDocuments.AddSetName;
				SPFolder resourceFolder = ContentType.ResourceFolder;
				int num = 0;
				foreach (DefaultDocument item3 in defaultDocuments)
				{
					using (new SPMonitoredScope("DocumentSet: ProvisionDocument - " + item3.Name, 2147483647u, new SPSqlQueryCounter()))
					{
						num++;
						ULS.SendTraceTag(845379948u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionDefaultDocuments for docset {0}: provision doc {1}", m_folder.Url, item3.Name);
						SPFile sPFile = null;
						try
						{
							sPFile = ContentIterator.GetFileInFolder(resourceFolder, item3.Name);
						}
						catch (ArgumentOutOfRangeException innerException)
						{
							throw new ArgumentOutOfRangeException(string.Format(CultureInfo.CurrentUICulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetDefaultContentFileNotFound, CultureInfo.CurrentUICulture), new object[1] { item3.Name }), innerException);
						}
						catch
						{
							throw;
						}
						string text = (addSetName ? (Folder.Name + " - ") : string.Empty) + item3.Name;
						string statusText = string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetCreateProgress_ProvisioningFile, CultureInfo.CurrentUICulture), new object[3]
						{
							text,
							num.ToString(CultureInfo.InvariantCulture),
							defaultDocuments.Count
						});
						if (longOperationState != null)
						{
							UpdateProgressText(longOperationState, statusText);
						}
						string[] array = item3.Path.Split('/');
						SPFolder sPFolder = m_folder;
						string[] array2 = array;
						foreach (string text2 in array2)
						{
							if (!string.IsNullOrEmpty(text2))
							{
								SPFolder sPFolder2 = null;
								try
								{
									sPFolder2 = sPFolder.SubFolders[sPFolder.Url + "/" + text2];
								}
								catch (ArgumentException)
								{
									sPFolder2 = sPFolder.SubFolders.Add(text2);
									sPFolder2.Update();
								}
								sPFolder = sPFolder.SubFolders[sPFolder.Url + "/" + text2];
							}
						}
						SPFile sPFile2 = sPFolder.Files.Add(text, sPFile.OpenBinary());
						if (sPFile2 != null && sPFile2.CheckOutType != SPFile.SPCheckOutType.None)
						{
							sPFile2.CheckIn(string.Empty, SPCheckinType.MinorCheckIn);
						}
						SPListItem item2 = sPFile2.Item;
						foreach (SPField item4 in sharedFields)
						{
							CopyFieldValue(item2, item, item4);
						}
						item2[SPBuiltInFieldId.Title] = text;
						item2.Properties["_docset_NoMedatataSyncRequired"] = bool.TrueString;
						item2[SPBuiltInFieldId.ContentTypeId] = ParentList.ContentTypes.BestMatch(item3.ContentTypeId);
						item2.SystemUpdate();
					}
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(845379949u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionDefaultDocuments for docset {0}: throws exception: {1}. Stacktrace: {2}.", m_folder.Url, ex2.Message, ex2.StackTrace);
				throw;
			}
			ULS.SendTraceTag(845379950u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionDefaultDocuments for docset {0}: end", m_folder.Url);
		}
	}

	internal static void CopyFieldValue(SPListItem destinationItem, SPListItem sourceItem, SPField field)
	{
		SetFieldValue(destinationItem, sourceItem[field.Id], field);
	}

	internal static void SetFieldValue(SPListItem item, object fieldValue, SPField field)
	{
		if (field.FieldValueType == typeof(TaxonomyFieldValue) || field.FieldValueType == typeof(TaxonomyFieldValueCollection))
		{
			if (field is TaxonomyField taxonomyField)
			{
				if (fieldValue is TaxonomyFieldValue taxValue)
				{
					taxonomyField.SetFieldValue(item, taxValue);
					return;
				}
				if (fieldValue is TaxonomyFieldValueCollection taxValueCollection)
				{
					taxonomyField.SetFieldValue(item, taxValueCollection);
					return;
				}
				item[taxonomyField.InternalName] = taxonomyField.GetValidatedString(fieldValue);
				item[item.Fields[taxonomyField.TextField].InternalName] = null;
			}
		}
		else
		{
			item[field.Id] = fieldValue;
		}
	}

	internal static string GetUnescapedInternalName(string internalName)
	{
		Regex regex = new Regex("_x([A-Fa-f0-9]{4}|[A-Fa-f0-9]{8})_");
		MatchCollection matchCollection = regex.Matches(internalName);
		foreach (Match item in matchCollection)
		{
			if (item.Success)
			{
				try
				{
					string newValue = char.ConvertFromUtf32(int.Parse(item.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture));
					internalName = internalName.Replace(item.Groups[0].Value, newValue);
				}
				catch (ArgumentOutOfRangeException)
				{
				}
			}
		}
		return internalName;
	}

	internal void ProvisionAllowedContentTypes()
	{
		if (ContentTypeTemplate == null)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionAllowedContentTypes: content type template is null");
		}
		AllowedContentTypeCollection allowedContentTypes = ContentTypeTemplate.AllowedContentTypes;
		SPList parentList = ParentList;
		if (parentList == null || parentList.RootFolder == null)
		{
			ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionAllowedContentTypes: list or root folder is null");
		}
		ULS.SendTraceTag(845379951u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionAllowedContentTypes for list {0} ({1}): start", parentList.RootFolder.Url, parentList.ID.ToString());
		try
		{
			SPContentTypeCollection contentTypes = parentList.ContentTypes;
			List<SPContentType> list = new List<SPContentType>();
			foreach (SPContentTypeId item in allowedContentTypes)
			{
				foreach (SPContentType item2 in contentTypes)
				{
					if (item2.Id.Parent == item)
					{
						list.Add(item2);
						break;
					}
				}
			}
			if (list.Count > 0)
			{
				m_folder.UniqueContentTypeOrder = list;
			}
			else
			{
				List<SPContentType> list2 = new List<SPContentType>(parentList.RootFolder.ContentTypeOrder);
				foreach (SPContentType item3 in list2)
				{
					if (!item3.Id.IsChildOf(DlcContentTypeIds.DocumentSet))
					{
						list.Add(item3);
					}
				}
				if (list.Count > 0)
				{
					m_folder.UniqueContentTypeOrder = list;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(845379952u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ProvisionAllowedContentTypes for list {0} ({1}): throws exception: {2}. Stacktrace: {3}.", parentList.RootFolder.Url, parentList.ID.ToString(), ex.Message, ex.StackTrace);
			throw;
		}
		ULS.SendTraceTag(845379953u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet ProvisionAllowedContentTypes for list {0} ({1}): end", parentList.RootFolder.Url, parentList.ID.ToString());
	}

	internal void SyncMetadata()
	{
		if (m_folder == null)
		{
			ULS.SendTraceTag(2372123u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadata failed because folder is null");
			return;
		}
		ULS.SendTraceTag(845379954u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadata for {0}: start", m_folder.Url);
		try
		{
			SharedFieldCollection sharedFields = ContentTypeTemplate.SharedFields;
			if (sharedFields.Count <= 0)
			{
				return;
			}
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = ContentIterator.ItemEnumerationOrderByPath;
			sPQuery.Folder = m_folder;
			sPQuery.RowLimit = 12u;
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			SPListItemCollection items = ParentList.GetItems(sPQuery);
			if ((long)items.Count < 10L)
			{
				SyncMetadataFromFolder(sharedFields, m_folder, items);
				return;
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPWeb parentWeb = m_folder.ParentWeb;
				SPSite sPSite = new SPSite(parentWeb.Site.ID);
				ULS.SendTraceTag(845379955u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadata for {0}: add work item", m_folder.Url);
				sPSite.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocumentSetMetadataSyncJobDefinition.DocumentSetMetadataSyncWorkItemGuid, parentWeb.ID, ParentList.ID, Item.ID, fSetWebId: false, Guid.Empty, Guid.Empty, parentWeb.CurrentUser.ID, null, m_folder.Url, Guid.Empty);
				sPSite.Close();
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(845379956u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet SyncMetadata for {0} : throws exception: {1}. Stacktrace: {2}.", m_folder.Url, ex.Message, ex.StackTrace);
			throw;
		}
	}

	private static void SyncMetadataFromFolder(SharedFieldCollection fields, SPFolder folder, SPListItemCollection items)
	{
		using (Microsoft.SharePoint.Publishing.ReliabilityMonitoring.SPReliabilityMonitor sPReliabilityMonitor = new Microsoft.SharePoint.Publishing.ReliabilityMonitoring.SPReliabilityMonitor("DocumentSet.SyncMetadataFromFolder", TaggingUtilities.ReserveTag(5619874u), TaggingUtilities.ReserveTag(5619875u), TaggingUtilities.ReserveTag(5619904u)))
		{
			try
			{
				SPListItem item = folder.Item;
				ULS.SendTraceTag(845379957u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadataFromFolder for {0}: start", folder.Url);
				foreach (SPListItem item2 in items)
				{
					if (ShouldSkipItem(item2))
					{
						continue;
					}
					try
					{
						SPListItem itemByIdAllFields = item2.ParentList.GetItemByIdAllFields(item2.ID);
						bool flag = false;
						foreach (SPField field in fields)
						{
							if (itemByIdAllFields[field.Id] != null || item[field.Id] != null)
							{
								flag = true;
							}
							CopyFieldValue(itemByIdAllFields, item, field);
						}
						if (flag)
						{
							itemByIdAllFields.Properties["_docset_NoMedatataSyncRequired"] = bool.TrueString;
							itemByIdAllFields.SystemUpdate();
							ULS.SendTraceTag(1717729848u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadataFromFolder: item {0} updated", item2.Name);
						}
					}
					catch
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5619905u), "Null Parent Folder");
						ULS.SendTraceTag(1717729849u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet SyncMetadataFromFolder: item {0} failed to update", item2.Name);
					}
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
				ULS.SendTraceTag(845379958u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet SyncMetadataFromFolder for {0} : throws exception: {1}. Stacktrace: {2}.", folder.Url, ex.Message, ex.StackTrace);
				throw;
			}
			sPReliabilityMonitor.Success();
		}
		ULS.SendTraceTag(845379959u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadataFromFolder for {0}: end", folder.Url);
	}

	internal static void SyncMetadataCore(DocumentSet docset)
	{
		SPContentType contentType = docset.Item.ContentType;
		ULS.SendTraceTag(845379960u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet SyncMetadataCore for {0}: start", docset.Folder.Url);
		try
		{
			DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(contentType);
			SharedFieldCollection sharedFields = documentSetTemplate.SharedFields;
			if (sharedFields.Count > 0)
			{
				SPListItem item = docset.Item;
				SPFolder docsetFolder = docset.Folder;
				SPList parentList = item.ParentList;
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessListItems(parentList, ContentIterator.ItemEnumerationOrderByPath, 200u, fRecursive: true, docsetFolder, delegate(SPListItemCollection items)
				{
					SyncMetadataFromFolder(sharedFields, docsetFolder, items);
				}, null);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(845379961u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet SyncMetadataCore for {0} : throws exception: {1}. Stacktrace: {2}.", docset.Folder.Url, ex.Message, ex.StackTrace);
			throw;
		}
	}

	internal static bool ShouldSkipItem(string itemFileName)
	{
		bool result = false;
		int num = itemFileName.LastIndexOf('.');
		if (num >= 0)
		{
			switch (itemFileName.Substring(num))
			{
			case ".one":
			case ".onetoc":
			case ".onetoc2":
			case ".onebin":
			case ".onetemp":
			case ".onecache":
			case ".onesrvcache":
				result = true;
				break;
			default:
				result = false;
				break;
			}
		}
		return result;
	}

	internal static bool ShouldSkipItem(SPListItem item)
	{
		bool flag = false;
		if (SPBuiltInContentTypeId.Folder.IsParentOf(item.ContentTypeId))
		{
			return true;
		}
		return ShouldSkipItem(item.File.Name);
	}

	/// <summary>Places the default documents in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" />.</summary>
	public void Provision()
	{
		Provision(bProvisionDefaultContent: true);
	}

	/// <summary>Places the default documents in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" />.</summary>
	/// <param name="bProvisionDefaultContent">true to provision default content; otherwise, false.</param>
	public void Provision(bool bProvisionDefaultContent)
	{
		Provision(bProvisionDefaultContent, null);
	}

	private void Provision(bool bProvisionDefaultContent, SPLongOperationState longOperationState)
	{
		ULS.SendTraceTag(845379962u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet Provision for {0}: start", m_folder.Url);
		SPWeb web = m_folder.ParentWeb;
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(web.Site.ID);
				using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
				if (web.ValidateFormDigest())
				{
					sPSite.AllowUnsafeUpdates = true;
					sPWeb.AllowUnsafeUpdates = true;
				}
				SPList sPList = sPWeb.Lists[ParentList.ID];
				SPContentType contentType = sPList.ContentTypes[ContentType.Id];
				ProvisionListForDocSet(sPList, ContentTypeTemplate);
				ProvisionCTEventReceivers(contentType);
			});
			web = web.Site.OpenWeb(web.ID);
			m_item = null;
			m_folder = web.GetFolder(m_folder.Url);
			ProvisionAllowedContentTypes();
			m_folder.Properties["docset_LastRefresh"] = DateTime.UtcNow.ToString(CultureInfo.InvariantCulture);
			m_folder.Update();
		}
		if (bProvisionDefaultContent)
		{
			ProvisionDefaultDocuments(longOperationState);
		}
		ULS.SendTraceTag(845380144u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet Provision for {0}: end", m_folder.Url);
		web.Close();
	}

	public static DocumentSet FindParentDocumentSet(SPListItem item)
	{
		while (item != null && !item.ContentTypeId.IsChildOf(DocumentSetTemplate.Id))
		{
			string url = item.Url;
			int num = url.LastIndexOf('/');
			if (num <= 0)
			{
				item = null;
				continue;
			}
			string strUrl = url.Substring(0, num);
			item = item.ParentList.ParentWeb.GetFolder(strUrl).Item;
		}
		if (item != null)
		{
			return new DocumentSet(item.Folder);
		}
		return null;
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The new 
	/// <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	/// <param name="parentFolder">The folder that contains the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="name">The name of the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="ctid">The content type identifier on which to base the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="properties">The properties of the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	public static DocumentSet Create(SPFolder parentFolder, string name, SPContentTypeId ctid, Hashtable properties)
	{
		return Create(parentFolder, name, ctid, properties, bProvisionDefaultContent: true, null);
	}

	[ClientCallableExceptionConstraint(FixedId = "InvalidOperationException", ErrorType = typeof(InvalidOperationException), Condition = "Cannot create document set because another file or folder with this name already exists.")]
	[ClientCallableMethod(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static string Create([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPFolder parentFolder, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)] string name, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPContentTypeId ctid)
	{
		DocumentSet documentSet = Create(parentFolder, name, ctid, null, bProvisionDefaultContent: true, null);
		return documentSet.ParentList.ParentWeb.Site.MakeFullUrl(documentSet.Folder.ServerRelativeUrl);
	}

	/// <summary>Creates a new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>
	/// The new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	/// <param name="parentFolder">The folder that contains the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="name">The name of the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="ctid">The content type identifier on which to base the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="properties">The properties of the new <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	/// <param name="bProvisionDefaultContent">true to provision the default content for the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object; otherwise, false.</param>
	public static DocumentSet Create(SPFolder parentFolder, string name, SPContentTypeId ctid, Hashtable properties, bool bProvisionDefaultContent)
	{
		return Create(parentFolder, name, ctid, properties, bProvisionDefaultContent, null, null);
	}

	public static DocumentSet Create(SPFolder parentFolder, string name, SPContentTypeId ctid, Hashtable properties, bool bProvisionDefaultContent, SPUser user)
	{
		return Create(parentFolder, name, ctid, properties, bProvisionDefaultContent, user, null);
	}

	internal static DocumentSet Create(SPFolder parentFolder, string name, SPContentTypeId ctid, Hashtable properties, bool bProvisionDefaultContent, SPUser user, SPLongOperationState longOperationState)
	{
		using Microsoft.SharePoint.Publishing.ReliabilityMonitoring.SPReliabilityMonitor sPReliabilityMonitor = new Microsoft.SharePoint.Publishing.ReliabilityMonitoring.SPReliabilityMonitor("DocumentSet.Create", TaggingUtilities.ReserveTag(5619906u), TaggingUtilities.ReserveTag(5619907u), TaggingUtilities.ReserveTag(5619908u));
		if (parentFolder == null)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5619909u), "Null Parent Folder");
			throw new ArgumentNullException("parentFolder");
		}
		DocumentSet documentSet = null;
		using (new SPMonitoredScope("DocumentSet: Creating " + name + " ( " + parentFolder.ServerRelativeUrl + " )", 2147483647u, new SPSqlQueryCounter()))
		{
			ULS.SendTraceTag(845380145u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet Create {0} in {1}: start", parentFolder.Url, name);
			if (SPFolderHierarchy.GetSubFolder(parentFolder, name, fEnsure: false) != null)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5619910u), "Folder Not Found");
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetException_DocWithSameName, CultureInfo.CurrentUICulture), new object[1] { name }));
			}
			try
			{
				string statusText = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetCreateProgress_Create, CultureInfo.CurrentUICulture);
				if (longOperationState != null)
				{
					longOperationState.Status = string.Empty;
					UpdateProgressText(longOperationState, statusText);
				}
				SPListItem sPListItem = CreateListItem(parentFolder, name, properties);
				sPListItem[SPBuiltInFieldId.ContentTypeId] = ctid;
				sPListItem.Properties["docset_SkipProvision"] = bool.TrueString;
				sPListItem.SortType = SPFileSystemObjectType.File;
				if (user != null)
				{
					sPListItem["Author"] = user;
					sPListItem["Editor"] = user;
				}
				sPListItem.Update();
				documentSet = GetDocumentSet(sPListItem.Folder, sPListItem);
				documentSet.Provision(bProvisionDefaultContent, longOperationState);
				statusText = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetCreateProgress_Redirecting, CultureInfo.CurrentUICulture);
				if (longOperationState != null)
				{
					UpdateProgressText(longOperationState, statusText);
				}
			}
			catch (Exception ex)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex);
				ULS.SendTraceTag(8271062u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet Create {0} in {1} : throws exception: {2}. Stacktrace: {3}.", parentFolder.Url, name, ex.Message, ex.StackTrace);
				if (ex.GetType() == typeof(SPListDataValidationException))
				{
					SPListDataValidationException ex2 = ex as SPListDataValidationException;
					StringBuilder stringBuilder = new StringBuilder();
					if (ex2.ItemFailure != null)
					{
						stringBuilder.AppendLine(ex2.ItemFailure.Message);
					}
					if (ex2.FieldFailures != null)
					{
						foreach (SPListDataValidationException.SPFailure fieldFailure in ex2.FieldFailures)
						{
							stringBuilder.AppendLine(fieldFailure.Message);
						}
					}
					string text = SPEncode.UrlEncode(stringBuilder.ToString());
					string text2 = null;
					if (text.Length > 1500)
					{
						text2 = text.Substring(0, 1500);
						text2 = HttpUtility.UrlDecode(text2);
					}
					else
					{
						text2 = stringBuilder.ToString();
					}
					throw new Exception(text2);
				}
				ULS.SendTraceTag(8271062u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet Create {0} in {1} : throws exception: {2}. Stacktrace: {3}.", parentFolder.Url, name, ex.Message, ex.StackTrace);
				throw;
			}
		}
		sPReliabilityMonitor.Success();
		return documentSet;
	}

	private static SPListItem CreateListItem(SPFolder parentFolder, string name, Hashtable properties)
	{
		SPList list = parentFolder.ParentWeb.GetList(parentFolder.ServerRelativeUrl);
		SPListItem sPListItem = list.AddItem(parentFolder.ServerRelativeUrl, SPFileSystemObjectType.Folder, name);
		if (list.Fields != null)
		{
			foreach (SPField field in list.Fields)
			{
				string staticName = field.StaticName;
				if (properties != null && properties.ContainsKey(staticName))
				{
					object obj = properties[staticName];
					if (obj is TaxonomyFieldValue || obj is TaxonomyFieldValueCollection)
					{
						SetFieldValue(sPListItem, obj, field);
					}
					else if (field.Type == SPFieldType.DateTime && obj is string)
					{
						string s = obj as string;
						if (DateTime.TryParse(s, list.ParentWeb.Locale, DateTimeStyles.AssumeLocal, out var result))
						{
							sPListItem[field.Id] = result;
						}
						else
						{
							sPListItem[field.Id] = obj;
						}
					}
					else
					{
						sPListItem[field.Id] = obj;
					}
				}
				else
				{
					if (!(field.FieldValueType == typeof(TaxonomyFieldValue)) && !(field.FieldValueType == typeof(TaxonomyFieldValueCollection)))
					{
						continue;
					}
					try
					{
						if (field.DefaultValueTyped != null)
						{
							SetFieldValue(sPListItem, field.DefaultValueTyped, field);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(8271063u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "CreateListItem can't set default value: throws exception: {0}. Stacktrace: {1}.", ex.Message, ex.StackTrace);
					}
				}
			}
		}
		return sPListItem;
	}

	private static string MetroEncode(string urlToEncode)
	{
		string text = SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: false, encodeUnicodeCharacters: true);
		for (int i = 0; i < _charsOverEncoded.Length; i++)
		{
			text = text.Replace(_charsOverEncoded[i], _charsOverDecoded[i]);
		}
		for (int j = 0; j < _charsDecoded.Length; j++)
		{
			text = text.Replace(_charsDecoded[j], _charsEncoded[j]);
		}
		return text;
	}

	private static string MetroDecode(string urlToDecode)
	{
		return SPHttpUtility.UrlPathDecode(urlToDecode, allowHashParameter: false);
	}

	private static string AddFileNameToMapping(XmlDocument xmldocMapping, string fileName)
	{
		string text = "__File__" + fileName.GetHashCode();
		XmlElement xmlElement = xmldocMapping.CreateElement(text);
		xmldocMapping.DocumentElement.AppendChild(xmlElement);
		XmlAttribute xmlAttribute = xmldocMapping.CreateAttribute("originalFileName");
		xmlElement.Attributes.Append(xmlAttribute);
		xmlAttribute.Value = fileName;
		return text;
	}

	private static string GetOriginalNameFromMapping(XmlDocument xmldocMapping, string mappedName)
	{
		XmlNodeList elementsByTagName = xmldocMapping.GetElementsByTagName(mappedName);
		if (elementsByTagName.Count > 0)
		{
			return elementsByTagName[0].Attributes["originalFileName"].Value;
		}
		return null;
	}

	/// <summary>Packages and exports a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>An array that contains a <see cref="T:System.IO.Packaging.Package" /> representation of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	public byte[] Export()
	{
		SPUser nonElevatedUser = Item.Web.CurrentUser;
		byte[] bytes = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using MemoryStream memoryStream = new MemoryStream();
			using Package package = Package.Open(memoryStream, FileMode.OpenOrCreate);
			ExportInternal(package, 0u, nonElevatedUser);
			bytes = new byte[memoryStream.Length];
			memoryStream.Position = 0L;
			memoryStream.Read(bytes, 0, (int)memoryStream.Length);
		});
		return bytes;
	}

	[ClientCallableMethod(Name = "ExportDocumentSet", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public Stream ExportDocumentSet()
	{
		Stream stream = ExportInternal(0u);
		stream.Seek(0L, SeekOrigin.Begin);
		return stream;
	}

	/// <summary>Packages and exports a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <param name="stream">The stream into which the method writes a <see cref="T:System.IO.Packaging.Package" /> representation of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.
	/// </param>
	public void Export(Stream stream)
	{
		Export(stream, 0u);
	}

	public void Export(Stream stream, uint maxMBDocSet)
	{
		if (stream == null)
		{
			throw new ArgumentNullException("stream");
		}
		using MemoryStream memoryStream = ExportInternal(maxMBDocSet);
		stream.Write(memoryStream.GetBuffer(), 0, (int)memoryStream.Length);
	}

	internal MemoryStream ExportInternal(uint maxMBDocSet)
	{
		MemoryStream memoryStream = new MemoryStream();
		try
		{
			using Package package = Package.Open(memoryStream, FileMode.OpenOrCreate);
			ExportInternal(package, maxMBDocSet, Item.Web.CurrentUser);
			return memoryStream;
		}
		catch (Exception)
		{
			memoryStream.Dispose();
			memoryStream = null;
			throw;
		}
	}

	private static long GetMaxPackageSize(uint maxMBDocSet)
	{
		SPFarm local = SPFarm.Local;
		bool flag = false;
		if (local != null && local.FeatureDefinitions[DlcFeatureIds.SPOMarker] != null)
		{
			ULS.SendTraceTag(2623244u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "Running in SPO, setting max export size to 50mb");
			flag = true;
		}
		if (flag)
		{
			return 52428800L;
		}
		if (maxMBDocSet != 0 && (long)maxMBDocSet <= 2048L)
		{
			return maxMBDocSet * 1048576;
		}
		return 2147483648L;
	}

	private void ExportInternal(Package package, uint maxMBDocSet, SPUser nonElevatedUser)
	{
		using (new SPMonitoredScope("DocumentSet: Export " + Item.Url, 2147483647u, new SPSqlQueryCounter()))
		{
			long maxPackageSize = GetMaxPackageSize(maxMBDocSet);
			try
			{
				PackagePart packagePart = package.CreatePart(new Uri("/Resources/Properties.xml", UriKind.Relative), "text/xml");
				package.CreateRelationship(packagePart.Uri, TargetMode.Internal, "http://microsoft.com/docset/MainProperties");
				UTF8Encoding encoding = new UTF8Encoding();
				CommonUtility.EnsureSiteUsers(Item);
				byte[] bytes = encoding.GetBytes(ExportProperties(Item));
				packagePart.GetStream().Write(bytes, 0, bytes.Length);
				long packageSize = 0L;
				XmlDocument xmldocMapping = null;
				using (SPSite sPSite = new SPSite(Item.Web.Site.ID))
				{
					SPWeb sPWeb = sPSite.OpenWeb(Item.Web.ID);
					SPListItem itemById = sPWeb.Lists[ParentList.ID].GetItemById(Item.ID);
					ContentIterator contentIterator = new ContentIterator();
					contentIterator.ProcessItemsInFolder(itemById.ParentList, itemById.Folder, fRecursive: true, fIncludeFolderItems: true, delegate(SPListItem item)
					{
						if (!item.DoesUserHavePermissions(nonElevatedUser, SPBasePermissions.ViewListItems))
						{
							throw new UnauthorizedAccessException();
						}
						if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder))
						{
							ExportProcessFolder(item.Folder, ref package, ref xmldocMapping, encoding);
						}
						else
						{
							ExportProcessItem(item, ref packageSize, ref package, maxPackageSize, ref xmldocMapping, encoding);
						}
					}, null);
				}
				if (xmldocMapping != null)
				{
					PackagePart packagePart2 = package.CreatePart(new Uri("/Resources/FileNameMapping.xml", UriKind.Relative), "text/xml");
					package.CreateRelationship(packagePart2.Uri, TargetMode.Internal, "http://microsoft.com/docset/FileNameMapping");
					byte[] bytes2 = encoding.GetBytes(xmldocMapping.OuterXml);
					packagePart2.GetStream().Write(bytes2, 0, bytes2.Length);
				}
				package.Flush();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(943092322u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet Export for {0} : throws exception: {1}. Stacktrace: {2}.", Folder.Url, ex.Message, ex.StackTrace);
				throw;
			}
		}
	}

	private string GetPathAndSaveFolders(SPFolder currentFolder, SPFolder docsetFolder, ref Package package, UTF8Encoding encoding)
	{
		SPListItem item = currentFolder.Item;
		string text = string.Empty;
		if (currentFolder.ServerRelativeUrl != docsetFolder.ServerRelativeUrl)
		{
			text = GetPathAndSaveFolders(currentFolder.ParentFolder, docsetFolder, ref package, encoding) + currentFolder.Name + "/";
			string uriString = MetroEncode("/FolderProps/" + text + "_Properties.xml");
			Uri uri = new Uri(uriString, UriKind.Relative);
			if (!package.PartExists(uri))
			{
				PackagePart packagePart = package.CreatePart(uri, "text/xml");
				byte[] bytes = encoding.GetBytes(ExportProperties(item));
				packagePart.GetStream().Write(bytes, 0, bytes.Length);
				package.CreateRelationship(uri, TargetMode.Internal, "http://microsoft.com/docset/Folder");
			}
		}
		return text;
	}

	private void ExportProcessFolder(SPFolder folder, ref Package package, ref XmlDocument xmldocMapping, UTF8Encoding encoding)
	{
		GetPathAndSaveFolders(folder, Folder, ref package, encoding);
	}

	private void ExportProcessItem(SPListItem item, ref long packageSize, ref Package package, long maxPackageSizeInBytes, ref XmlDocument xmldocMapping, UTF8Encoding encoding)
	{
		SPFile file = item.File;
		if (file == null)
		{
			return;
		}
		byte[] array = file.OpenBinary(SPOpenBinaryOptions.Unprotected);
		packageSize += array.Length;
		if (packageSize > maxPackageSizeInBytes)
		{
			throw new DocSetTooBigForExportException(string.Empty);
		}
		string text = "";
		SPFolder parentFolder = file.ParentFolder;
		text = GetPathAndSaveFolders(parentFolder, Folder, ref package, encoding);
		string text2 = MetroEncode(text + file.Name);
		if (text2.Length > 200)
		{
			if (xmldocMapping == null)
			{
				xmldocMapping = new XmlDocument();
				CommonUtility.LoadXmlString(xmldocMapping, "<Files />");
			}
			text2 = AddFileNameToMapping(xmldocMapping, file.Name);
		}
		PackagePart packagePart = package.CreatePart(new Uri("/" + text2, UriKind.Relative), "application/octet-stream");
		packagePart.GetStream().Write(array, 0, array.Length);
		package.CreateRelationship(packagePart.Uri, TargetMode.Internal, "http://microsoft.com/docset/File");
		PackagePart packagePart2 = package.CreatePart(new Uri("/Resources/" + text2 + "_Properties.xml", UriKind.Relative), "text/xml");
		packagePart.CreateRelationship(packagePart2.Uri, TargetMode.Internal, "http://microsoft.com/docset/FileProperties");
		byte[] bytes = encoding.GetBytes(ExportProperties(item));
		packagePart2.GetStream().Write(bytes, 0, bytes.Length);
	}

	private static string ExportProperties(SPListItem item)
	{
		item = item.ParentList.GetItemByIdAllFields(item.ID);
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, "<Properties />");
		XmlElement xmlElement = xmlDocument.CreateElement("ContentType");
		xmlDocument.DocumentElement.AppendChild(xmlElement);
		xmlElement.InnerText = item.ContentTypeId.ToString();
		XmlElement xmlElement2 = xmlDocument.CreateElement("ContentTypeName");
		xmlDocument.DocumentElement.AppendChild(xmlElement2);
		xmlElement2.InnerText = item.ContentType.Name;
		SPFieldCollection fields = item.Fields;
		for (int i = 0; i < fields.Count; i++)
		{
			XmlElement xmlElement3 = xmlDocument.CreateElement("Property");
			XmlElement xmlElement4 = xmlDocument.CreateElement("Name");
			xmlElement3.AppendChild(xmlElement4);
			xmlElement4.InnerText = fields[i].InternalName;
			XmlElement xmlElement5 = xmlDocument.CreateElement("Value");
			xmlElement3.AppendChild(xmlElement5);
			xmlElement5.InnerText = string.Empty;
			try
			{
				SPField sPField = fields[i];
				if (item[sPField.Id] != null)
				{
					if (sPField.FieldValueType == typeof(DateTime))
					{
						xmlElement5.InnerText = SPUtility.CreateISO8601DateTimeFromSystemDateTime(DateTime.SpecifyKind((DateTime)item[sPField.Id], DateTimeKind.Local).ToUniversalTime());
					}
					else if (sPField.Type == SPFieldType.User)
					{
						xmlElement5.InnerText = CommonUtility.GetUserFieldValueByLoginName(sPField, item, dropSharePointGroups: true);
					}
					else
					{
						xmlElement5.InnerText = sPField.GetValidatedString(item[sPField.Id]);
					}
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1668966708u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "DocumentSet ExportProperties for {0} throws exception: {1}. Stacktrace: {2}.", item.Url, ex.Message, ex.StackTrace);
			}
			XmlElement xmlElement6 = xmlDocument.CreateElement("Type");
			xmlElement3.AppendChild(xmlElement6);
			xmlElement6.InnerText = fields[i].TypeAsString;
			xmlDocument.DocumentElement.AppendChild(xmlElement3);
		}
		return xmlDocument.OuterXml;
	}

	internal static SPContentTypeId ContentTypeMatch(SPContentTypeCollection col, string name, SPContentTypeId ctId)
	{
		SPContentTypeId sPContentTypeId = SPContentTypeId.Empty;
		if (!string.IsNullOrEmpty(name) && col[name] != null)
		{
			sPContentTypeId = col[name].Id;
		}
		if (sPContentTypeId == SPContentTypeId.Empty)
		{
			sPContentTypeId = col.BestMatch(ctId);
		}
		return sPContentTypeId;
	}

	/// <summary>Imports a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</summary>
	/// <returns>The new 
	/// <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</returns>
	/// <param name="archiveBytes">An array that contains a <see cref="T:System.IO.Packaging.Package" /> representation of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object to be imported.</param>
	/// <param name="archiveName">The name of the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object to be created.</param>
	/// <param name="parentFolder">The name of the folder in which to place the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object.</param>
	public static DocumentSet Import(byte[] archiveData, string archiveName, SPFolder parentFolder)
	{
		return Import(archiveData, archiveName, parentFolder, SPBuiltInContentTypeId.System, null, null);
	}

	public static DocumentSet Import(byte[] archiveData, string archiveName, SPFolder parentFolder, SPContentTypeId docsetContentTypeId, Hashtable properties, SPUser user)
	{
		using MemoryStream archiveStream = new MemoryStream(archiveData);
		return Import(archiveStream, archiveName, parentFolder, docsetContentTypeId, properties, user);
	}

	public static DocumentSet Import(byte[] archiveData, string archiveName, SPFolder parentFolder, SPContentTypeId docsetContentTypeId, SPUser user)
	{
		return Import(archiveData, archiveName, parentFolder, docsetContentTypeId, null, user);
	}

	[ClientCallableMethod(Name = "ImportDocumentSet", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public static DocumentSet Import([ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] Stream archiveStream, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)] string archiveName, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPFolder parentFolder, [ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)] SPContentTypeId docsetContentTypeId)
	{
		return Import(archiveStream, archiveName, parentFolder, docsetContentTypeId, null, null, routing: false);
	}

	public static DocumentSet Import(Stream archiveStream, string archiveName, SPFolder parentFolder, SPContentTypeId docsetContentTypeId, Hashtable properties, SPUser user)
	{
		return Import(archiveStream, archiveName, parentFolder, docsetContentTypeId, properties, user, routing: true);
	}

	private static DocumentSet Import(Stream archiveStream, string archiveName, SPFolder parentFolder, SPContentTypeId docsetContentTypeId, Hashtable properties, SPUser user, bool routing)
	{
		if (archiveStream == null)
		{
			throw new ArgumentNullException("archiveStream");
		}
		using (new SPMonitoredScope("DocumentSet: Import " + archiveName + " ( " + parentFolder.ServerRelativeUrl + " )", 2147483647u, new SPSqlQueryCounter()))
		{
			DocumentSet documentSet = null;
			SPChunkedStream sPChunkedStream = null;
			if (!archiveStream.CanSeek)
			{
				sPChunkedStream = new SPChunkedStream();
				archiveStream.CopyTo(sPChunkedStream);
				sPChunkedStream.Seek(0L, SeekOrigin.Begin);
				archiveStream = sPChunkedStream;
			}
			using (Package package = Package.Open(archiveStream, FileMode.Open))
			{
				PackageRelationshipCollection relationshipsByType = package.GetRelationshipsByType("http://microsoft.com/docset/MainProperties");
				PackagePart packagePart = null;
				using (IEnumerator<PackageRelationship> enumerator = relationshipsByType.GetEnumerator())
				{
					if (enumerator.MoveNext())
					{
						PackageRelationship current = enumerator.Current;
						packagePart = package.GetPart(current.TargetUri);
					}
				}
				if (packagePart == null)
				{
					throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetException_Import_BadPackage, CultureInfo.CurrentUICulture));
				}
				XmlDocument xmlDocument = new XmlDocument();
				CommonUtility.LoadXmlStream(xmlDocument, packagePart.GetStream());
				XmlNodeList elementsByTagName = xmlDocument.GetElementsByTagName("ContentType");
				if (elementsByTagName.Count <= 0)
				{
					throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetException_Import_BadPackage, CultureInfo.CurrentUICulture));
				}
				string innerText = elementsByTagName[0].InnerText;
				SPContentTypeId sPContentTypeId = new SPContentTypeId(innerText);
				SPList sPList = parentFolder.ParentWeb.Lists[parentFolder.ParentListId];
				SPContentTypeId ctid = sPList.ContentTypes.BestMatch((docsetContentTypeId == SPBuiltInContentTypeId.System) ? sPContentTypeId : docsetContentTypeId);
				if (!ctid.IsChildOf(DlcContentTypeIds.DocumentSet))
				{
					return null;
				}
				XmlDocument xmlDocument2 = null;
				PackageRelationshipCollection relationshipsByType2 = package.GetRelationshipsByType("http://microsoft.com/docset/FileNameMapping");
				foreach (PackageRelationship item2 in relationshipsByType2)
				{
					PackagePart part = package.GetPart(item2.TargetUri);
					if (part == null)
					{
						throw new InvalidOperationException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetException_Import_BadPackage, CultureInfo.CurrentUICulture));
					}
					xmlDocument2 = new XmlDocument();
					CommonUtility.LoadXmlStream(xmlDocument2, part.GetStream());
				}
				try
				{
					documentSet = Create(parentFolder, archiveName, ctid, properties, bProvisionDefaultContent: false, user);
					sPList = documentSet.ParentList;
					ImportProperties(documentSet.Folder.Item, xmlDocument, properties, bKeepDocId: false, parentFolder.ParentWeb.Site.WebApplication.UseClaimsAuthentication);
					using (EventReceiverUtility.GetDisabledEventFiringScope())
					{
						if (user != null)
						{
							documentSet.Folder.Item["Editor"] = user;
						}
						try
						{
							documentSet.Folder.Item.Update();
						}
						catch (SPException ex)
						{
							if (ex.ErrorCode == -2130575276)
							{
								string empty = string.Empty;
								string text = documentSet.Folder.ParentWeb.Site.MakeFullUrl(SPUrlUtility.CombineUrl(documentSet.Folder.ServerRelativeUrl, archiveName));
								ULS.SendMappedEventTag(1735157049u, ULSEvent.eventDlcPolUserFieldResolveFailed_ss, empty, text);
							}
							throw;
						}
					}
					documentSet = GetDocumentSet(sPList.ParentWeb.GetFolder(documentSet.Folder.Url));
					bool bKeepDocId = false;
					if (properties != null && properties["_dlc_KeepDocIdForItems"] is string && properties["_dlc_KeepDocIdForItems"] as string == bool.TrueString)
					{
						bKeepDocId = true;
					}
					PackageRelationshipCollection relationshipsByType3 = package.GetRelationshipsByType("http://microsoft.com/docset/Folder");
					foreach (PackageRelationship item3 in relationshipsByType3)
					{
						using (new SPMonitoredScope("DocumentSet: Import Docset Folder " + item3.TargetUri.ToString(), 2147483647u, new SPSqlQueryCounter()))
						{
							PackagePart part2 = package.GetPart(item3.TargetUri);
							string text2 = MetroDecode(item3.TargetUri.ToString());
							string[] array = text2.Split('/');
							string text3 = documentSet.Folder.ServerRelativeUrl;
							if (array.Length > 3)
							{
								for (int i = 2; i < array.Length - 2; i++)
								{
									text3 = text3 + "/" + array[i];
								}
							}
							string leafName = array[array.Length - 2];
							SPListItem sPListItem = sPList.AddItem(text3, SPFileSystemObjectType.Folder, leafName);
							XmlDocument xmlDocument3 = new XmlDocument();
							CommonUtility.LoadXmlStream(xmlDocument3, part2.GetStream());
							ImportProperties(sPListItem, xmlDocument3, null, bKeepDocId, parentFolder.ParentWeb.Site.WebApplication.UseClaimsAuthentication);
							sPListItem.Update();
						}
					}
					documentSet = GetDocumentSet(sPList.ParentWeb.GetFolder(documentSet.Folder.Url));
					PackageRelationshipCollection relationshipsByType4 = package.GetRelationshipsByType("http://microsoft.com/docset/File");
					foreach (PackageRelationship item4 in relationshipsByType4)
					{
						using (new SPMonitoredScope("DocumentSet: Import DocSet File " + item4.TargetUri.ToString(), 2147483647u, new SPSqlQueryCounter()))
						{
							PackagePart part3 = package.GetPart(item4.TargetUri);
							string text4 = item4.TargetUri.ToString();
							string[] array2 = text4.Split('/');
							text4 = text4.Substring(text4.LastIndexOf('/') + 1, text4.Length - text4.LastIndexOf('/') - 1);
							string text5 = null;
							if (xmlDocument2 != null)
							{
								text5 = GetOriginalNameFromMapping(xmlDocument2, text4);
							}
							text4 = (string.IsNullOrEmpty(text5) ? MetroDecode(text4) : text5);
							PackageRelationshipCollection relationshipsByType5 = part3.GetRelationshipsByType("http://microsoft.com/docset/FileProperties");
							using IEnumerator<PackageRelationship> enumerator2 = relationshipsByType5.GetEnumerator();
							if (!enumerator2.MoveNext())
							{
								continue;
							}
							PackageRelationship current5 = enumerator2.Current;
							PackagePart part4 = package.GetPart(current5.TargetUri);
							XmlDocument xmlDocument4 = new XmlDocument();
							CommonUtility.LoadXmlStream(xmlDocument4, part4.GetStream());
							Hashtable hashtable = new Hashtable();
							XmlNodeList elementsByTagName2 = xmlDocument4.GetElementsByTagName("ContentType");
							if (elementsByTagName.Count > 0)
							{
								string innerText2 = elementsByTagName2[0].InnerText;
								SPContentTypeId contentTypeId = new SPContentTypeId(innerText2);
								hashtable["ContentTypeId"] = sPList.ContentTypes.BestMatch(contentTypeId).ToString();
							}
							SPFile sPFile;
							using (EventReceiverUtility.GetDisabledEventFiringScope())
							{
								SPFolder sPFolder = documentSet.Folder;
								string text6 = string.Empty;
								for (int j = 0; j < array2.Length - 1; j++)
								{
									string text7 = array2[j];
									if (string.IsNullOrEmpty(text7))
									{
										continue;
									}
									try
									{
										text6 += UrlUtility.EnsureTrailingSlash(text7);
										sPFolder = sPFolder.SubFolders[text7];
									}
									catch (ArgumentException)
									{
										string leafName2 = MetroDecode(text7);
										SPListItem sPListItem2 = sPList.AddItem(sPFolder.ServerRelativeUrl, SPFileSystemObjectType.Folder, leafName2);
										Uri uri = new Uri("/FolderProps/" + text6.Replace('/', '_') + "_Properties.xml", UriKind.Relative);
										if (package.PartExists(uri))
										{
											PackagePart part5 = package.GetPart(uri);
											XmlDocument xmlDocument5 = new XmlDocument();
											CommonUtility.LoadXmlStream(xmlDocument5, part5.GetStream());
											ImportProperties(sPListItem2, xmlDocument5, null, bKeepDocId, parentFolder.ParentWeb.Site.WebApplication.UseClaimsAuthentication);
										}
										else
										{
											ULS.SendTraceTag(562070u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet ImportDocset Part for folder doesn't exist: {0}", uri.ToString());
										}
										sPListItem2.Update();
										sPFolder = sPListItem2.Folder;
										documentSet = GetDocumentSet(sPList.ParentWeb.GetFolder(documentSet.Folder.Url));
									}
								}
								sPFile = ((!routing) ? sPFolder.Files.Add(text4, part3.GetStream(), hashtable, overwrite: true) : sPFolder.Files.Add(text4, part3.GetStream(), hashtable, user ?? SPContext.Current.Web.CurrentUser, user ?? SPContext.Current.Web.CurrentUser, DateTime.UtcNow, DateTime.UtcNow, null, overwrite: true));
							}
							if (sPFile == null || sPFile.Item == null)
							{
								continue;
							}
							SPListItem item = sPFile.Item;
							try
							{
								ImportProperties(item, xmlDocument4, null, bKeepDocId, parentFolder.ParentWeb.Site.WebApplication.UseClaimsAuthentication);
								item.SystemUpdate();
							}
							catch (SPException ex3)
							{
								if (ex3.ErrorCode == -2130575276)
								{
									string empty2 = string.Empty;
									string text8 = item.Web.Site.MakeFullUrl(SPUrlUtility.CombineUrl(sPFile.ParentFolder.ServerRelativeUrl, text4));
									ULS.SendMappedEventTag(1735157296u, ULSEvent.eventDlcPolUserFieldResolveFailed_ss, empty2, text8);
								}
								throw;
							}
						}
					}
					if (documentSet.Item.ProgId.Equals("Sharepoint.VideoSet", StringComparison.Ordinal))
					{
						VideoSet videoSet = VideoSet.GetVideoSet(documentSet.Folder);
						videoSet.FixUp();
					}
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(943092323u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet Import for {0} in folder {1} throws exception: {2}. Stacktrace: {3}.", archiveName, parentFolder, ex4.Message, ex4.StackTrace);
					documentSet?.Item.Delete();
					ULS.SendTraceTag(943092324u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet Import. Succsessfully cleaned up after previous exception.");
					throw;
				}
			}
			return documentSet;
		}
	}

	private static void ImportProperties(SPListItem item, XmlDocument xmlDoc, Hashtable properties, bool bKeepDocId, bool isDestWebAppClaims)
	{
		XmlNodeList elementsByTagName = xmlDoc.GetElementsByTagName("Property");
		XmlNodeList elementsByTagName2 = xmlDoc.GetElementsByTagName("ContentType");
		XmlNodeList elementsByTagName3 = xmlDoc.GetElementsByTagName("ContentTypeName");
		SPContentTypeId sPContentTypeId = SPContentTypeId.Empty;
		SPContentTypeId id = SPContentTypeId.Empty;
		string text = null;
		if (elementsByTagName2 != null && elementsByTagName2.Count > 0)
		{
			sPContentTypeId = new SPContentTypeId(elementsByTagName2[0].InnerText);
		}
		if (elementsByTagName3 != null && elementsByTagName3.Count > 0)
		{
			text = elementsByTagName3[0].InnerText;
		}
		if (sPContentTypeId != SPContentTypeId.Empty && !string.IsNullOrEmpty(text))
		{
			id = ContentTypeMatch(item.ParentList.ContentTypes, text, sPContentTypeId);
			item[SPBuiltInFieldId.ContentTypeId] = ContentTypeMatch(item.ParentList.ContentTypes, text, sPContentTypeId);
		}
		SPFieldCollection fields = item.ContentType.Fields;
		fields = ((properties == null) ? item.ParentList.ContentTypes[id].Fields : item.ContentType.Fields);
		foreach (XmlNode item2 in elementsByTagName)
		{
			XmlNode xmlNode2 = item2.SelectSingleNode("./Name");
			XmlNode xmlNode3 = item2.SelectSingleNode("./Value");
			XmlNode xmlNode4 = item2.SelectSingleNode("./Type");
			string innerText = xmlNode2.InnerText;
			switch (innerText)
			{
			case "HTML_x0020_File_x0020_Type":
				item["HTML_x0020_File_x0020_Type"] = xmlNode3.InnerText;
				break;
			case "ContentTypeId":
			case "FileLeafRef":
			case "SelectFilename":
			case "_dlc_DocIdUrl":
			case "FolderChildCount":
			case "ItemChildCount":
			case "Author":
			case "Editor":
			case "Created":
			case "Modified":
				continue;
			}
			if (bKeepDocId || !(innerText == "_dlc_DocId"))
			{
				SPField sPField = null;
				try
				{
					sPField = fields.GetFieldByInternalName(innerText);
				}
				catch (ArgumentException)
				{
					continue;
				}
				string innerText2 = xmlNode4.InnerText;
				string innerText3 = xmlNode3.InnerText;
				if (!string.IsNullOrEmpty(innerText3) && sPField.TypeAsString == innerText2)
				{
					CommonUtility.SetFieldValueOnItem(item, sPField, innerText3, isDestWebAppClaims);
				}
			}
		}
		if (bKeepDocId)
		{
			try
			{
				item["_dlc_DocIdPersistId"] = true;
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(1731343161u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.High, "DocumentSet Import. Field '_dlc_DocIdPersistId' not found.");
			}
			try
			{
				item["_dlc_DocIdIsMove"] = true;
			}
			catch (ArgumentException)
			{
				ULS.SendTraceTag(0u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.High, "DocumentSet Import. Field '_dlc_DocIdIsMove' not found.");
			}
		}
		else
		{
			try
			{
				DocumentIdProvider provider = DocumentId.GetProvider(item.Web);
				item["_dlc_DocId"] = provider.GenerateDocumentId(item);
			}
			catch (InvalidOperationException)
			{
			}
			catch (ArgumentException)
			{
			}
		}
		if (properties == null)
		{
			return;
		}
		foreach (SPField field in item.ContentType.Fields)
		{
			if (!(field.InternalName == "FileLeafRef") && !(field.InternalName == "ContentTypeId") && !(field.InternalName == "SelectFilename") && !(field is SPFieldLookup { IsDependentLookup: not false }))
			{
				object obj = properties[field.Id];
				if (obj != null)
				{
					item[field.Id] = obj;
				}
			}
		}
	}

	internal static Tuple<OfficialFileResult, string> PrepareForSubmission(SPOfficialFileHost targetHost)
	{
		OfficialFileResult item = OfficialFileResult.Success;
		string item2 = null;
		Uri uri = targetHost?.OfficialFileUrl;
		if (uri == null || string.IsNullOrEmpty(uri.AbsoluteUri))
		{
			item = OfficialFileResult.FileRejected;
			item2 = SPResource.GetString(CultureInfo.CurrentCulture, "OfficialFileSubmissionTargetEmpty");
		}
		return new Tuple<OfficialFileResult, string>(item, item2);
	}

	internal OfficialFileResult HandleSubmissionPostProcessing(XmlDocument xmlDataResponse, SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode submissionMode, string submitter, out string strTempAdditionalInfo)
	{
		OfficialFileResult officialFileResult = OfficialFileResult.UnknownError;
		string text = string.Empty;
		XmlNode xmlNode = xmlDataResponse.SelectSingleNode("//ResultUrl");
		if (xmlNode != null)
		{
			text = HttpUtility.HtmlDecode(xmlNode.InnerText);
		}
		XmlNode xmlNode2 = xmlDataResponse.SelectSingleNode("//ResultCode");
		switch (xmlNode2.InnerText.ToUpperInvariant())
		{
		case "SUCCESS":
			officialFileResult = OfficialFileResult.Success;
			break;
		case "MOREINFORMATION":
			text = GetDocumentUrl(text);
			officialFileResult = ((!string.IsNullOrEmpty(text)) ? OfficialFileResult.MoreInformation : OfficialFileResult.UnknownError);
			break;
		default:
			officialFileResult = OfficialFileResult.UnknownError;
			break;
		}
		SPAuditEventType eventId = (targetHost.Action.Equals(SPOfficialFileAction.Copy) ? SPAuditEventType.Copy : SPAuditEventType.Move);
		Item.Audit.WriteAuditEvent(eventId, GetSubmissionModeString(submissionMode, submitter), "<SubmitFile><DocLocation>" + text + "</DocLocation><Explanation>" + targetHost.Explanation + "</Explanation></SubmitFile>");
		strTempAdditionalInfo = "<Info>";
		if ((officialFileResult == OfficialFileResult.Success || officialFileResult == OfficialFileResult.MoreInformation) && OfficialFilePostSubmitAction(targetHost, submissionMode, submitter, text) != OfficialFileResult.Success)
		{
			string text2 = "<Error>" + (targetHost.Action.Equals(SPOfficialFileAction.Move) ? SPResource.GetString(CultureInfo.CurrentCulture, "SendToOfficialFilePostSubmissionMoveError") : SPResource.GetString(CultureInfo.CurrentCulture, "SendToOfficialFilePostSubmissionLinkError")) + "</Error>";
			ULS.SendTraceTag(2195649u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Post-submission action failed for docset {0}. Error:\n{1}", Folder.ServerRelativeUrl, text2);
			strTempAdditionalInfo += text2;
		}
		strTempAdditionalInfo = strTempAdditionalInfo + "<Url>" + HttpUtility.HtmlEncode(text) + "</Url></Info>";
		return officialFileResult;
	}

	internal Tuple<OfficialFileResult, string> HandleSubmissionError(Exception e)
	{
		OfficialFileResult item = OfficialFileResult.UnknownError;
		string item2 = null;
		if (e is DocSetTooBigForExportException)
		{
			item = OfficialFileResult.FileRejected;
			item2 = SPResource.GetString(CultureInfo.CurrentCulture, "OfficialFileSubmissionTooBig");
		}
		else if (e is UnauthorizedAccessException)
		{
			item = OfficialFileResult.FileDeleteAccessDenied;
			item2 = SPResource.GetString(CultureInfo.CurrentCulture, "RequestAccessMessage1");
		}
		else
		{
			ULS.SendTraceTag(1344268u, ULSCat.msoulscat_DLC_Routing, ULSTraceLevel.Unexpected, "Submission failed for docset {0}. Exception:\n{1}", Folder.ServerRelativeUrl, e.ToString());
		}
		return new Tuple<OfficialFileResult, string>(item, item2);
	}

	/// <summary>Sends the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> object to a records repository.</summary>
	/// <returns>A 
	/// <see cref="T:Microsoft.SharePoint.OfficialFileResult" /> object.</returns>
	/// <param name="strRecordSeries">The content type of the file created at the target</param>
	/// <param name="strAdditionalInfo">A reference to a string where supplemental information from the operation will be placed. See Remarks.</param>
	/// <param name="targetHost">An object that represents the external connection to a record center to receive the files.</param>
	/// <param name="submitter">The e-mail address of the submitter.</param>
	/// <param name="submissionMode">One of the enumeration values that specifies the mode that was used to submit the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSet" /> file.</param>
	public OfficialFileResult SendToOfficialFile(string strRecordSeries, out string strAdditionalInfo, SPOfficialFileHost targetHost, string submitter, SPOfficialFileSubmissionMode submissionMode)
	{
		using (new SPMonitoredScope("DocumentSet: SendToOfficialFile " + Item.Url, 2147483647u, new SPSqlQueryCounter()))
		{
			return SendToOfficialFile(targetHost, submissionMode, submitter, strRecordSeries, null, out strAdditionalInfo);
		}
	}

	internal OfficialFileResult SendToOfficialFile(SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode submissionMode, string submitter, string strRecordSeries, List<RecordsRepositoryProperty> rgofp, out string strAdditionalInfo)
	{
		SPWeb parentWeb = Folder.ParentWeb;
		Uri submissionUrl = SubmissionUrl;
		Tuple<OfficialFileResult, string> tuple = PrepareForSubmission(targetHost);
		OfficialFileResult officialFileResult = tuple.Item1;
		strAdditionalInfo = tuple.Item2;
		if (officialFileResult == OfficialFileResult.Success)
		{
			try
			{
				if (rgofp == null)
				{
					rgofp = RgofpFromListItem(Item, targetHost.Action);
				}
				OfficialFileResult tempResult = OfficialFileResult.UnknownError;
				string strTempAdditionalInfo = string.Empty;
				officialFileResult = SPFile.SendToOfficialFile(parentWeb, submissionUrl, Export(), rgofp?.ToArray(), strRecordSeries, targetHost.OfficialFileUrl, submitter, submissionMode, delegate(XmlDocument xmlDataResponse)
				{
					tempResult = HandleSubmissionPostProcessing(xmlDataResponse, targetHost, submissionMode, submitter, out strTempAdditionalInfo);
				}, out strAdditionalInfo);
				if (officialFileResult == OfficialFileResult.Success || officialFileResult == OfficialFileResult.MoreInformation)
				{
					officialFileResult = tempResult;
					if (!string.IsNullOrEmpty(strTempAdditionalInfo) && officialFileResult != OfficialFileResult.MoreInformation)
					{
						strAdditionalInfo = strTempAdditionalInfo;
					}
				}
			}
			catch (Exception e)
			{
				Tuple<OfficialFileResult, string> tuple2 = HandleSubmissionError(e);
				officialFileResult = tuple2.Item1;
				strAdditionalInfo = tuple2.Item2;
			}
		}
		return officialFileResult;
	}

	internal static List<RecordsRepositoryProperty> RgofpFromListItem(SPListItem item, SPOfficialFileAction action)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		List<RecordsRepositoryProperty> propertiesForSubmission = SPOfficialFileHost.GetPropertiesForSubmission(item, action, bIncludeAuditHistory: true, false);
		RecordsRepositoryProperty recordsRepositoryProperty = new RecordsRepositoryProperty();
		recordsRepositoryProperty.Name = "_ecm_IsDocSet";
		recordsRepositoryProperty.Value = "true";
		recordsRepositoryProperty.Type = "OfficialFileCustomType";
		recordsRepositoryProperty.Other = "";
		propertiesForSubmission.Add(recordsRepositoryProperty);
		return propertiesForSubmission;
	}

	private OfficialFileResult OfficialFilePostSubmitAction(SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode sMode, string userName, string documentUrl)
	{
		return targetHost.Action switch
		{
			SPOfficialFileAction.Move => OfficialFilePostSubmitMoveAction(), 
			SPOfficialFileAction.Link => OfficialFilePostSubmitLinkAction(targetHost, sMode, userName, documentUrl), 
			_ => OfficialFileResult.Success, 
		};
	}

	private OfficialFileResult OfficialFilePostSubmitMoveAction()
	{
		OfficialFileResult result = OfficialFileResult.FileMoveFailed;
		string url = Folder.Url;
		try
		{
			Folder.Delete();
			result = OfficialFileResult.Success;
		}
		catch (Exception ex)
		{
			if (ex is SPException)
			{
				ULS.SendTraceTag(943092328u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. SPException {1} on post submit move action", url, ex.Message);
			}
			else if (ex is UnauthorizedAccessException)
			{
				result = OfficialFileResult.FileDeleteAccessDenied;
				ULS.SendTraceTag(943092329u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Access denied exception {1} on post submit move action", url, ex.Message);
			}
			else
			{
				ULS.SendTraceTag(943092330u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Unknown Exception {1} on post submit move action", url, ex.Message);
			}
		}
		return result;
	}

	private OfficialFileResult OfficialFilePostSubmitLinkAction(SPOfficialFileHost targetHost, SPOfficialFileSubmissionMode sMode, string userName, string documentUrl)
	{
		OfficialFileResult result = OfficialFileResult.ReplaceLinkFailed;
		string url = Folder.Url;
		if (string.IsNullOrEmpty(documentUrl))
		{
			ULS.SendTraceTag(943092333u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Stub could not be generated during 'move and link' action", url);
			return result;
		}
		string title = ParentList.Title;
		try
		{
			string text = GenerateStubFileContent(ParentList.ParentWeb, title, url, documentUrl, targetHost.Explanation, DateTime.Now.ToString(CultureInfo.CurrentCulture), sMode, userName);
			if (string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(943092334u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Stub could not be generated for static url {1} during 'move and link' action", url, documentUrl);
				return result;
			}
			try
			{
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessItemsInFolder(Item.ParentList, Folder, fRecursive: false, fIncludeFolderItems: false, fIterateInReverseOrder: true, delegate(SPListItem item)
				{
					item.Delete();
				}, null);
				Item.IconOverlay = "linkoverlay.gif";
				Item.Properties[CommonUtility.StubPropertyKey] = bool.TrueString;
				Item.Update();
				SPFileCollectionAddParameters sPFileCollectionAddParameters = new SPFileCollectionAddParameters();
				sPFileCollectionAddParameters.RequireWebFilePermissions = false;
				Folder.Files.Add("linkstub.aspx", Encoding.UTF8.GetBytes(text), sPFileCollectionAddParameters);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(943092335u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Stub could not be generated during 'move and link' action because of exception {1}", url, ex.Message);
			}
			result = OfficialFileResult.Success;
			ULS.SendTraceTag(943092336u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet {0} was successfully submitted and then replaced with a stub", url);
		}
		catch (Exception ex2)
		{
			result = OfficialFileResult.ReplaceLinkFailed;
			if (ex2 is SPException)
			{
				ULS.SendTraceTag(943092337u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. SPException {1} on post submit 'move and link' action", url, ex2.Message);
			}
			else if (ex2 is UnauthorizedAccessException)
			{
				result = OfficialFileResult.FileDeleteAccessDenied;
				ULS.SendTraceTag(943092338u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Access denied exception {1} on post submit 'move and link' action", url, ex2.Message);
			}
			else
			{
				ULS.SendTraceTag(943092339u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocumentSet {0} was successfully submitted. Unknown Exception {1} on post submit 'move and link' action", url, ex2.Message);
			}
		}
		return result;
	}

	private static string GetSubmissionModeString(SPOfficialFileSubmissionMode sMode, string userName)
	{
		return sMode switch
		{
			SPOfficialFileSubmissionMode.ExpirationPolicy => SPUtility.GetLocalizedString("$Resources:core,OfficialFile_SubmissionModePolicy;", "core", (uint)Thread.CurrentThread.CurrentUICulture.LCID), 
			SPOfficialFileSubmissionMode.Workflow => SPUtility.GetLocalizedString("$Resources:core,OfficialFile_SubmissionModeWorkflow;", "core", (uint)Thread.CurrentThread.CurrentUICulture.LCID), 
			SPOfficialFileSubmissionMode.Manual => string.Format(Thread.CurrentThread.CurrentUICulture, SPUtility.GetLocalizedString("$Resources:core,OfficialFile_SubmissionModeManual;", "core", (uint)Thread.CurrentThread.CurrentUICulture.LCID), new object[1] { userName }), 
			_ => string.Empty, 
		};
	}

	internal static SPContentType GetShadowFromDocSetContentType(SPWeb web, SPContentType ctDocSet)
	{
		string text = ctDocSet.XmlDocuments["http://schemas.microsoft.com/office/documentsets/shadowlink" + ctDocSet.Id.ToString()];
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, text);
		XmlElement documentElement = xmlDocument.DocumentElement;
		string value = documentElement.Attributes["ShadowID"].Value;
		SPContentType sPContentType = null;
		return web.AvailableContentTypes[new SPContentTypeId(value)];
	}

	internal static bool IsShadowContentType(SPContentType ct)
	{
		string value = ct.XmlDocuments["http://schemas.microsoft.com/office/documentsets/shadowbacklink"];
		if (string.IsNullOrEmpty(value))
		{
			return false;
		}
		return true;
	}

	internal static SPContentType GetDocSetContentTypeFromShadow(SPWeb web, SPContentType ctShadow)
	{
		string text = ctShadow.XmlDocuments["http://schemas.microsoft.com/office/documentsets/shadowbacklink"];
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, text);
		XmlElement documentElement = xmlDocument.DocumentElement;
		string value = documentElement.Attributes["DocSetID"].Value;
		SPContentType sPContentType = null;
		return web.AvailableContentTypes[new SPContentTypeId(value)];
	}

	internal static SPContentType CreateDocSetShadowContentType(SPWeb web, SPContentType ctDocSet)
	{
		SPContentType parentContentType = web.AvailableContentTypes[SPBuiltInContentTypeId.Document];
		ctDocSet = web.AvailableContentTypes[ctDocSet.Id];
		ctDocSet = ctDocSet.ParentWeb.ContentTypes[ctDocSet.Id];
		SPContentType sPContentType = null;
		string name = string.Format(web.Locale, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetShadow_Name, web.Locale), new object[1] { ctDocSet.Name });
		sPContentType = web.ContentTypes[name];
		if (sPContentType == null)
		{
			sPContentType = web.ContentTypes.Add(new SPContentType(parentContentType, web.ContentTypes, name));
			sPContentType.Group = "_Hidden";
		}
		SyncShadowContentType(ctDocSet, sPContentType);
		string strXml = string.Concat("<sl:ShadowLink xmlns:sl='http://schemas.microsoft.com/office/documentsets/shadowlink", ctDocSet.Id.ToString(), "' ShadowID='", sPContentType.Id, "' />");
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, strXml);
		bool readOnly = ctDocSet.ReadOnly;
		try
		{
			if (readOnly)
			{
				ctDocSet.ReadOnly = false;
			}
			ctDocSet.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/shadowlink" + ctDocSet.Id.ToString());
			ctDocSet.XmlDocuments.Add(xmlDocument);
			ctDocSet.Update(updateChildren: false);
		}
		finally
		{
			if (readOnly)
			{
				ctDocSet.ReadOnly = true;
				ctDocSet.Update(updateChildren: false);
			}
		}
		strXml = string.Concat("<sl:ShadowBackLink xmlns:sl='http://schemas.microsoft.com/office/documentsets/shadowbacklink' DocSetID='", ctDocSet.Id, "' />");
		xmlDocument = new XmlDocument();
		CommonUtility.LoadXmlString(xmlDocument, strXml);
		sPContentType.XmlDocuments.Delete("http://schemas.microsoft.com/office/documentsets/shadowbacklink");
		sPContentType.XmlDocuments.Add(xmlDocument);
		sPContentType.Description = string.Format(web.Locale, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSetShadow_Description, web.Locale), new object[1] { ctDocSet.Name });
		sPContentType.Update();
		return sPContentType;
	}

	internal static void SyncShadowContentType(SPContentType source, SPContentType target)
	{
		bool flag = false;
		foreach (SPField field in source.Fields)
		{
			if (field.ReadOnlyField)
			{
				continue;
			}
			SPFieldLink sPFieldLink = null;
			sPFieldLink = target.FieldLinks[field.Id];
			if (sPFieldLink == null)
			{
				sPFieldLink = new SPFieldLink(field);
				target.FieldLinks.Add(sPFieldLink);
				flag = true;
				ULS.SendTraceTag(1717776432u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet RecordCenter ContentType sync. FieldLink {0} added to Content Type {1} on the DropOff list of web {2}", field.InternalName, target.Name, target.ParentWeb.Url);
				continue;
			}
			if (field.Required != sPFieldLink.Required)
			{
				sPFieldLink.Required = field.Required;
				flag = true;
			}
			if (field.Hidden != sPFieldLink.Hidden)
			{
				sPFieldLink.Hidden = field.Hidden;
				flag = true;
			}
		}
		foreach (SPField field2 in target.Fields)
		{
			if (!field2.ReadOnlyField)
			{
				SPFieldLink sPFieldLink2 = null;
				sPFieldLink2 = source.FieldLinks[field2.Id];
				if (sPFieldLink2 == null)
				{
					target.FieldLinks.Delete(field2.Id);
					flag = true;
					ULS.SendTraceTag(1717776433u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet RecordCenter ContentType sync. FieldLink {0} removed from Content Type {1} on the DropOff list of web {2}", field2.InternalName, target.Name, target.ParentWeb.Url);
				}
			}
		}
		if (flag)
		{
			target.Update(updateChildren: true);
			ULS.SendTraceTag(1667970417u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSet RecordCenter ContentType sync. Content Type {0} from the DropOff list of web {1} was updated", target.Name, target.ParentWeb.Url);
		}
	}

	private static string GenerateStubFileContent(SPWeb web, string listname, string fileName, string documentUrl, string moveExplanation, string moveDate, SPOfficialFileSubmissionMode submissionMode, string userName)
	{
		Uri result = null;
		if (string.IsNullOrEmpty(documentUrl))
		{
			return string.Empty;
		}
		if (!Uri.TryCreate(documentUrl, UriKind.RelativeOrAbsolute, out result))
		{
			ULS.SendTraceTag(943092340u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "Incorrect Static url {0} on post submit 'move and link' action", documentUrl);
			return string.Empty;
		}
		string submissionModeString = GetSubmissionModeString(submissionMode, userName);
		string format = "<%@ Page Language=\"C#\" MasterPageFile=\"~masterurl/default.master\" %>\r\n                            <%@ Register TagPrefix=\"wssuc\" TagName=\"InputFormSection\" src=\"~/_controltemplates{7}/InputFormSection.ascx\" %>\r\n                            <%@ Register TagPrefix=\"wssuc\" TagName=\"InputFormControl\" src=\"~/_controltemplates{7}/InputFormControl.ascx\" %>\r\n                            <%@ Register TagPrefix=\"wssuc\" TagName=\"ButtonSection\" src=\"~/_controltemplates{7}/ButtonSection.ascx\" %>                            \r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderPageImage\" runat=\"server\">\r\n                                <IMG SRC=\"/_layouts{7}/images/blank.gif\" width=1 height=1 alt=\"\">\r\n                            </asp:Content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderLeftNavBar\" runat=\"server\"/>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderPageTitle\" runat=\"server\">{0}-{1}</asp:Content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderPageTitleInTitleArea\" runat=\"server\">{0}:{1}</asp:Content>\r\n                            <asp:content contentplaceholderid=\"PlaceHolderMain\" runat=\"server\">\r\n                                <table>\r\n                                  <tr>\r\n                                    <td><img src=\"/_layouts{7}/images/{2}\" alt=\"\"/></td><td align=\"center\" valign=\"middle\"><h3 class=\"ms-standardheader\"><asp:Literal Text=\"<%$Resources:wss,OfficialFile_StubHeader%>\" runat=server/></h3></td>\r\n                                  </tr>\r\n                                </table>\r\n                                <table width=\"100%\" class=\"propertysheet\" cellspacing=\"0\" cellpadding=\"0\" border=\"0\"> \r\n                                    <wssuc:InputFormSection runat=\"server\"\r\n                                        Title=\"<%$Resources:wss,OfficialFile_StubFieldLocation%>\">\r\n                                        <Template_InputFormControls>\r\n                                            <tr><td valign=\"middle\"><a href=\"{3}\">{3}</a></td></tr>\r\n                                        </Template_InputFormControls>\r\n                                    </wssuc:InputFormSection>\r\n                                    <wssuc:InputFormSection runat=\"server\"\r\n                                        Title=\"<%$Resources:wss,OfficialFile_StubFieldReason%>\" >            \r\n                                        <Template_InputFormControls>\r\n                                            <tr><td valign=\"middle\">{4}</td></tr>\r\n                                        </Template_InputFormControls>\r\n                                    </wssuc:InputFormSection>\r\n                                    <wssuc:InputFormSection runat=\"server\"\r\n                                        Title=\"<%$Resources:wss,OfficialFile_StubFieldMoveDate%>\" >\r\n                                        <Template_InputFormControls>\r\n                                            <tr><td valign=\"middle\">{5}</td></tr>\r\n                                        </Template_InputFormControls>\r\n                                    </wssuc:InputFormSection>\r\n                                    <wssuc:InputFormSection runat=\"server\"\r\n                                        Title=\"<%$Resources:wss,OfficialFile_StubFieldMoveInitiator%>\" >\r\n                                        <Template_InputFormControls>\r\n                                            <tr><td valign=\"middle\">{6}</td></tr>\r\n                                        </Template_InputFormControls>\r\n                                    </wssuc:InputFormSection>        \r\n                                </TABLE>\r\n                            </asp:content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderTitleLeftBorder\" runat=\"server\">\r\n                            <table cellpadding=0 height=100% width=100% cellspacing=0>\r\n                             <tr><td class=\"ms-areaseparatorleft\"><IMG SRC=\"/_layouts{7}/images/blank.gif\" width=1 height=1 alt=\"\"></td></tr>\r\n                            </table>\r\n                            </asp:Content><asp:Content ContentPlaceHolderId=\"PlaceHolderBodyAreaClass\" runat=\"server\">\r\n                            <style type=\"text/css\">\r\n                            .ms-bodyareaframe {{\r\n                                padding: 8px;\r\n                                border: none;\r\n                            }}\r\n                            </style>\r\n                            </asp:Content>                            \r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderBodyLeftBorder\" runat=\"server\">\r\n                            <div class='ms-areaseparatorleft'><IMG SRC=\"/_layouts{7}/images/blank.gif\" width=8 height=100% alt=\"\"></div>\r\n                            </asp:Content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderTitleRightMargin\" runat=\"server\">\r\n                            <div class='ms-areaseparatorright'><IMG SRC=\"/_layouts{7}/images/blank.gif\" width=8 height=100% alt=\"\"></div>\r\n                            </asp:Content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderBodyRightMargin\" runat=\"server\">\r\n                            <div class='ms-areaseparatorright'><IMG SRC=\"/_layouts{7}/images/blank.gif\" width=8 height=100% alt=\"\"></div>\r\n                            </asp:Content>\r\n                            <asp:Content ContentPlaceHolderId=\"PlaceHolderTitleAreaSeparator\" runat=\"server\"/> ";
		object[] args = new object[8]
		{
			listname,
			fileName,
			"lg_linkoverlay.png",
			result.AbsoluteUri,
			SPHttpUtility.HtmlEncode(moveExplanation),
			moveDate,
			SPHttpUtility.HtmlEncode(submissionModeString),
			(web.Site.CompatibilityLevel >= 15) ? ("/" + web.Site.CompatibilityLevel.ToString(CultureInfo.InvariantCulture)) : string.Empty
		};
		return string.Format(CultureInfo.InvariantCulture, format, args);
	}

	private static string GetDocumentUrl(string resultUrl)
	{
		string result = resultUrl;
		if (string.IsNullOrEmpty(resultUrl))
		{
			return result;
		}
		if (!Uri.TryCreate(resultUrl, UriKind.Absolute, out var result2))
		{
			return result;
		}
		string query = result2.Query;
		NameValueCollection nameValueCollection = HttpUtility.ParseQueryString(query);
		string text = nameValueCollection.Get("Lnk");
		if (string.IsNullOrEmpty(text))
		{
			nameValueCollection.Get("Fnl");
		}
		if (!string.IsNullOrEmpty(text) && Uri.TryCreate(text, UriKind.Absolute, out result2))
		{
			result = result2.AbsoluteUri;
		}
		return result;
	}
}
