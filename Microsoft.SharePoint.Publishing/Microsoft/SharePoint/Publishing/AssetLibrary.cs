using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class AssetLibrary
{
	private static class LegacyImagesLibraryFieldNames
	{
		public const string Thumbnail = "ImageThumbnailDisplay";

		public const string ImageWidth = "ImageWidth";

		public const string ImageHeight = "ImageHeight";

		public const string ImageDimension = "ImageSize";
	}

	private const int AssetLibraryThumbnailSize = 128;

	private const int AssetLibraryWebPreviewWidth = 320;

	private const int AssetLibraryWebPreviewHeight = 320;

	private static Hashtable upgradeFieldMappings;

	private static Hashtable office15NewFields;

	private static string privateLockObject = "";

	private static Hashtable UpgradeFieldMapping
	{
		get
		{
			if (upgradeFieldMappings == null)
			{
				lock (privateLockObject)
				{
					if (upgradeFieldMappings == null)
					{
						Hashtable hashtable = new Hashtable(StringComparer.OrdinalIgnoreCase);
						string[] array = new string[4] { "ImageThumbnailDisplay", "ImageWidth", "ImageHeight", "ImageSize" };
						string[] array2 = new string[4] { "ThumbnailOnForm", "ImageWidth", "ImageHeight", "ImageSize" };
						ULS.ShipAssertTag(963865721u, ULSCat.msoulscat_CMS_AssetLibrary, array.Length == array2.Length);
						for (int i = 0; i < array.Length; i = checked(i + 1))
						{
							hashtable.Add(array[i], array2[i]);
						}
						upgradeFieldMappings = hashtable;
					}
				}
			}
			return upgradeFieldMappings;
		}
	}

	private static Hashtable Office15NewFields
	{
		get
		{
			if (office15NewFields == null)
			{
				Hashtable hashtable = new Hashtable(StringComparer.OrdinalIgnoreCase);
				hashtable.Add("VideoSetUserOverrideEncoding", string.Empty);
				hashtable.Add("VideoSetDefaultEncoding", string.Empty);
				hashtable.Add("VideoSetExternalLink", string.Empty);
				hashtable.Add("VideoSetShowDownloadLink", string.Empty);
				hashtable.Add("VideoSetShowEmbedLink", string.Empty);
				hashtable.Add("VideoSetRenditionsInfo", string.Empty);
				hashtable.Add("PeopleInMedia", string.Empty);
				office15NewFields = hashtable;
			}
			return office15NewFields;
		}
	}

	internal static void UpgradeDocumentLibrary(SPDocumentLibrary docLib, bool addViews, bool accessFileStreams, SPLog log)
	{
		if (accessFileStreams && docLib.ItemCount == 0)
		{
			accessFileStreams = false;
		}
		if (!docLib.ThumbnailsEnabled)
		{
			docLib.ThumbnailsEnabled = true;
			docLib.Update();
		}
		bool flag = false;
		if (docLib.ThumbnailSize != 128 || docLib.WebImageWidth != 320 || docLib.WebImageHeight != 320)
		{
			docLib.ThumbnailSize = 128;
			docLib.WebImageWidth = 320;
			docLib.WebImageHeight = 320;
			flag = true;
		}
		Dictionary<Guid, List<KeyValuePair<int, string>>> legacyViewInfo = GetLegacyViewInfo(docLib, log);
		TryDeleteField(log, docLib, FieldId.Legacy.Thumbnail);
		TryDeleteField(log, docLib, FieldId.Legacy.ImageWidth);
		TryDeleteField(log, docLib, FieldId.Legacy.ImageHeight);
		TryDeleteField(log, docLib, FieldId.Legacy.ImageDimension);
		TryDeleteFieldIfInternalNameDifferent(log, docLib, SPBuiltInFieldId.ImageWidth, WssFieldInternalName.ImageWidth);
		TryDeleteFieldIfInternalNameDifferent(log, docLib, SPBuiltInFieldId.ImageHeight, WssFieldInternalName.ImageHeight);
		TryDeleteFieldIfInternalNameDifferent(log, docLib, SPBuiltInFieldId.ImageSize, WssFieldInternalName.ImageSize);
		if (!docLib.ContentTypesEnabled)
		{
			docLib.ContentTypesEnabled = true;
			flag = true;
		}
		SPContentType listContentType = null;
		SPContentType listContentType2 = null;
		SPContentType listContentType3 = null;
		flag |= TryAddContentTypeToList(log, docLib, ContentTypeId.Image, out listContentType);
		flag |= TryAddContentTypeToList(log, docLib, ContentTypeId.Audio, out listContentType2);
		flag |= TryAddContentTypeToList(log, docLib, ContentTypeId.Video, out listContentType3);
		if (listContentType == null || listContentType2 == null || listContentType3 == null)
		{
			SPException ex = new SPException(Resources.GetFormattedString("ErrorFailedToSetImageOrAssetContentTypeOnList", docLib.RootFolder.Url));
			LogError(log, "Failed to set content types on list {0}", ex, docLib.RootFolder.Url);
			throw ex;
		}
		checked
		{
			for (int i = 0; i < docLib.Views.Count; i++)
			{
				SPView sPView = docLib.Views[i];
				bool flag2 = false;
				SPFile file = docLib.ParentWeb.GetFile(sPView.Url);
				if (file.CheckOutType != SPFile.SPCheckOutType.None)
				{
					LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Skipping adding O14 fields to view '{0}' on doclib '{1}' because view file is checked out.", sPView.Title, docLib.Title);
					continue;
				}
				List<KeyValuePair<int, string>> value = null;
				string text = string.Empty;
				if (legacyViewInfo.TryGetValue(sPView.ID, out value))
				{
					foreach (KeyValuePair<int, string> item in value)
					{
						string text2 = UpgradeFieldMapping[item.Value] as string;
						if (!sPView.ViewFields.Exists(text2))
						{
							LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Adding field '{0}' to view '{1}' at position '{2}' on doclib '{3}' to replace obsolete O12 field '{4}'", text2, sPView.Title, item.Key, docLib.Title, item.Value);
							sPView.ViewFields.Add(text2);
							sPView.ViewFields.MoveFieldTo(text2, item.Key);
							flag2 = true;
							text = text + text2 + ", ";
						}
						else
						{
							LogWarning(log, "AssetLibrary.UpgradeDocumentLibrary: Skipping adding of field '{0}' to view '{1}' at position '{2}' on doclib '{3}' to replace obsolete O12 field '{4}' since the O14 field is already present.  This must be a re-upgrade after upgrade of this site/web failed.", text2, sPView.Title, item.Key, docLib.Title, item.Value);
						}
					}
				}
				if (!flag2)
				{
					continue;
				}
				try
				{
					sPView.Update();
				}
				catch (SPException ex2)
				{
					if (ex2.ErrorCode == -2147024738)
					{
						LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Unable to add O14 fields to view '{0}' on doclib '{1}' because view is referenced by ListViewWebPart on a page file in a library that requires check out which is unnecessarily expensive during upgrade. If you require these new fields ({2}) you can update the view manually.", sPView.Title, docLib.Title, (text.Length > 2) ? text.Substring(0, text.Length - 2) : text);
						continue;
					}
					throw;
				}
				flag = true;
			}
			if (addViews && AddNewViews(docLib, log))
			{
				flag = true;
			}
			if (flag)
			{
				docLib.Update();
			}
			if (accessFileStreams)
			{
				SPManager.AddUpgradeWorkItem(docLib.ParentWeb, typeof(AssetLibraryThumbnailGenerationWorkItem).AssemblyQualifiedName, docLib.ID.ToString());
			}
		}
	}

	internal static bool IsO14AssetLibraryView(SPView view)
	{
		bool result = false;
		if (view.XslLink != null)
		{
			result = view.XslLink.Equals("assetpicker.xsl", StringComparison.OrdinalIgnoreCase);
		}
		return result;
	}

	internal static Dictionary<Guid, List<KeyValuePair<int, string>>> GetLegacyViewInfo(SPDocumentLibrary docLib, SPLog log)
	{
		Dictionary<Guid, List<KeyValuePair<int, string>>> dictionary = new Dictionary<Guid, List<KeyValuePair<int, string>>>(docLib.Views.Count);
		foreach (SPView view in docLib.Views)
		{
			if (IsO14AssetLibraryView(view))
			{
				continue;
			}
			List<KeyValuePair<int, string>> list = null;
			try
			{
				for (int i = 0; i < view.ViewFields.Count; i = checked(i + 1))
				{
					switch (view.ViewFields[i])
					{
					case "ImageThumbnailDisplay":
					case "ImageWidth":
					case "ImageHeight":
					case "ImageSize":
						LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Found O12 view with name '{0}' on doclib '{1}' which contains obsolete O12 field '{2}'", view.Title, docLib.Title, view.ViewFields[i]);
						if (list == null)
						{
							list = new List<KeyValuePair<int, string>>(4);
						}
						list.Add(new KeyValuePair<int, string>(i, view.ViewFields[i]));
						break;
					}
				}
			}
			catch (SPException ex)
			{
				LogWarning(log, "AssetLibrary.UpgradeDocumentLibrary: Skipping getting legacy fields for view '{0}' on doclib '{1}' due to the following exception: {2}.\nThis view may not be usable after upgrade.", view.Title, docLib.Title, ex.ToString());
				continue;
			}
			if (list != null && list.Count > 0)
			{
				dictionary.Add(view.ID, list);
			}
		}
		return dictionary;
	}

	internal static bool AddNewViews(SPDocumentLibrary docLib, SPLog log)
	{
		if (docLib == null)
		{
			ArgumentNullException ex = new ArgumentNullException("docLib");
			LogError(log, "No Document Library was returned", ex);
			throw ex;
		}
		bool flag = false;
		StringCollection stringCollection = new StringCollection();
		LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Views");
		foreach (SPView view in docLib.Views)
		{
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving View: {0}", view.Title);
			if (IsO14AssetLibraryView(view))
			{
				LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Found new View: {0}", view.Title);
				stringCollection.Add(view.Title);
			}
		}
		LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Asset Library Feature");
		XmlNode schemaViews = GetSchemaViews(log);
		bool bPaged = true;
		bool bMakeViewDefault = false;
		foreach (XmlNode childNode in schemaViews.ChildNodes)
		{
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving View Name");
			if (childNode.Attributes["DisplayName"] == null)
			{
				ArgumentNullException ex2 = new ArgumentNullException("DisplayName");
				LogError(log, "Could not retrieve display name, {0}", ex2, childNode.OuterXml);
				throw ex2;
			}
			string value = childNode.Attributes["DisplayName"].Value;
			string localizedString = SPUtility.GetLocalizedString(value, null, docLib.ParentWeb.Language);
			bool flag2 = false;
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: View {0} found", localizedString);
			StringEnumerator enumerator3 = stringCollection.GetEnumerator();
			try
			{
				while (enumerator3.MoveNext())
				{
					string current = enumerator3.Current;
					if (current.StartsWith(localizedString, StringComparison.Ordinal))
					{
						flag2 = true;
						LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Found existing view with name '{0}' on doclib '{1}', skipping adding of O14 view '{2}'", current, docLib.Title, localizedString);
						break;
					}
				}
			}
			finally
			{
				if (enumerator3 is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
			if (flag2)
			{
				LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: View already exists");
				continue;
			}
			localizedString = GetRevisedViewName(log, docLib.Views, localizedString);
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Revised View Name {0}", localizedString);
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving ViewFileds");
			StringCollection stringCollection2 = new StringCollection();
			XmlNodeList xmlNodeList = childNode.SelectNodes("child::ViewFields/FieldRef");
			foreach (XmlNode item in xmlNodeList)
			{
				if (item.Attributes["Name"] == null)
				{
					ArgumentNullException ex3 = new ArgumentNullException("Name");
					LogError(log, "Could not retrieve name, {0}", ex3, item.OuterXml);
					throw ex3;
				}
				string value2 = item.Attributes["Name"].Value;
				if (!Office15NewFields.Contains(value2) && docLib.Fields.ContainsFieldWithStaticName(value2))
				{
					stringCollection2.Add(value2);
				}
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Row Limit");
			uint iRowLimit = 20u;
			string value3 = RetrieveInnerXml(childNode, "child::RowLimit");
			if (!string.IsNullOrEmpty(value3))
			{
				iRowLimit = Convert.ToUInt32(value3, CultureInfo.InvariantCulture);
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Query");
			string strQuery = RetrieveInnerXml(childNode, "child::Query");
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Adding New View");
			SPView sPView2 = docLib.Views.Add(localizedString, stringCollection2, strQuery, iRowLimit, bPaged, bMakeViewDefault);
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving XslLink");
			string text = RetrieveInnerXml(childNode, "child::XslLink");
			if (!string.IsNullOrEmpty(text))
			{
				sPView2.XslLink = text;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving View Style");
			string value4 = string.Empty;
			int num = 0;
			XmlNode xmlNode3 = childNode.SelectSingleNode("child::ViewStyle");
			if (xmlNode3 != null && xmlNode3.Attributes["ID"] != null)
			{
				value4 = xmlNode3.Attributes["ID"].Value;
				num = Convert.ToInt32(value4, CultureInfo.InvariantCulture);
			}
			if (!string.IsNullOrEmpty(value4))
			{
				SPViewStyleCollection viewStyles = docLib.ParentWeb.ViewStyles;
				try
				{
					sPView2.ApplyStyle(viewStyles[num]);
				}
				catch (ArgumentOutOfRangeException e)
				{
					LogError(log, "Could not find view style ID on parent web: {0}", e, num);
				}
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Toolbar");
			string text2 = RetrieveInnerXml(childNode, "child::Toolbar");
			if (!string.IsNullOrEmpty(text2))
			{
				sPView2.Toolbar = text2;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Parameter Bindings");
			string text3 = RetrieveInnerXml(childNode, "child::ParameterBindings");
			if (!string.IsNullOrEmpty(text3))
			{
				sPView2.ParameterBindings = text3;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Parameter Body");
			string text4 = RetrieveInnerXml(childNode, "child::ViewBody");
			if (!string.IsNullOrEmpty(text4))
			{
				sPView2.ViewBody = text4;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Parameter Header");
			string text5 = RetrieveInnerXml(childNode, "child::ViewHeader");
			if (!string.IsNullOrEmpty(text5))
			{
				sPView2.ViewHeader = text5;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Empty View");
			string text6 = RetrieveInnerXml(childNode, "child::ViewEmpty");
			if (!string.IsNullOrEmpty(text6))
			{
				sPView2.ViewEmpty = text6;
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving attribute Hidden");
			if (childNode.Attributes["Hidden"] != null)
			{
				sPView2.Hidden = bool.Parse(childNode.Attributes["Hidden"].Value);
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Saving View");
			flag = true;
			sPView2.Update();
			if (childNode.Attributes["DefaultView"] != null && bool.Parse(childNode.Attributes["DefaultView"].Value))
			{
				int result = -1;
				LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Base View ID");
				if (childNode.Attributes["BaseViewID"] == null || !int.TryParse(childNode.Attributes["BaseViewID"].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out result))
				{
					ArgumentNullException ex4 = new ArgumentNullException("BaseViewID");
					LogError(log, "Could not retrieve base view id, {0}", ex4, childNode.OuterXml);
					throw ex4;
				}
				string value5 = null;
				LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving view Url to get web part manager");
				if (childNode.Attributes["Url"] != null)
				{
					value5 = childNode.Attributes["Url"].Value;
				}
				if (string.IsNullOrEmpty(value5))
				{
					ArgumentNullException ex5 = new ArgumentNullException("Url");
					LogError(log, "Could not retrieve url [necessary for setting base view id], {0}", ex5, childNode.OuterXml);
					throw ex5;
				}
				SPFile file = docLib.ParentWeb.GetFile(sPView2.Url);
				if (file != null)
				{
					using SPLimitedWebPartManager sPLimitedWebPartManager = file.GetLimitedWebPartManager(PersonalizationScope.Shared);
					if (sPLimitedWebPartManager.WebParts[sPView2.ID] is XsltListViewWebPart xsltListViewWebPart)
					{
						((IListWebPart)xsltListViewWebPart).ViewId = result;
						sPLimitedWebPartManager.SaveChanges(xsltListViewWebPart);
					}
				}
			}
			LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Upgraded {0} by adding new view: '{1}'", docLib.Title, localizedString);
		}
		if (!flag)
		{
			LogWarning(log, "AssetLibrary.UpgradeDocumentLibrary: Did not upgrade {0} with new views as expected.", docLib.Title);
		}
		return flag;
	}

	private static string RetrieveInnerXml(XmlNode node, string spec)
	{
		XmlNode xmlNode = node.SelectSingleNode(spec);
		if (xmlNode != null)
		{
			return xmlNode.InnerXml;
		}
		return string.Empty;
	}

	internal static void AccessAllFileStreams(SPLog log, SPDocumentLibrary docLib, string userName)
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(docLib.ParentWeb.Site.ID);
				using SPWeb sPWeb = sPSite.OpenWeb(docLib.ParentWeb.ID);
				SPDocumentLibrary list = sPWeb.Lists[docLib.ID] as SPDocumentLibrary;
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessListItems(list, delegate(SPListItem item)
				{
					try
					{
						SPFile file = item.File;
						if (file != null && file.Exists)
						{
							LogInfo(log, "Forcing reparse of file {0}", file.Url);
							using Stream stream = file.OpenBinaryStream();
							stream.ReadByte();
							return;
						}
						LogInfo(log, "Item {0} had no file, skipping reparse", item.Url);
					}
					catch (Exception e)
					{
						LogWarning(log, "Failed to force parse of list item {0}.  Manually perform a check-out/check-in to cause the document to be reparsed.", e, item.Url);
					}
				}, (SPListItem file, Exception e) => true);
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6369439u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "AssetLibrary.AccessAllFileStreams(): exception while retrieving all asset library items: '{0}'", ex.ToString());
		}
	}

	private static void TryDeleteField(SPLog log, SPList list, Guid fieldId)
	{
		LogInfo(log, "Begin Delete field {0}", fieldId);
		SPField sPField;
		try
		{
			sPField = list.Fields[fieldId];
		}
		catch (Exception)
		{
			sPField = null;
			LogInfo(log, "Field not found. fieldId: {0}", fieldId);
		}
		if (sPField != null)
		{
			try
			{
				if (sPField.ReadOnlyField)
				{
					sPField.ReadOnlyField = false;
					sPField.Update();
					sPField = list.Fields[fieldId];
				}
				sPField.Delete();
			}
			catch (SPException e)
			{
				LogError(log, "Delete field FAILED. fieldId: {0}", e, fieldId);
			}
		}
		LogInfo(log, "End Delete field {0}", fieldId);
	}

	private static void TryDeleteFieldIfInternalNameDifferent(SPLog log, SPList list, Guid fieldId, string internalFieldName)
	{
		LogInfo(log, "Begin Delete field if internal name different {0} - {1}", fieldId, internalFieldName);
		SPField sPField;
		try
		{
			sPField = list.Fields[fieldId];
		}
		catch (Exception)
		{
			sPField = null;
			LogInfo(log, "Field not found. fieldId: {0}", fieldId);
		}
		if (sPField != null)
		{
			if (sPField.InternalName != internalFieldName)
			{
				LogInfo(log, "field {0} found and internal name {1} != {2}, deleting", fieldId, sPField.InternalName, internalFieldName);
				try
				{
					if (sPField.ReadOnlyField)
					{
						sPField.ReadOnlyField = false;
						sPField.Update();
						sPField = list.Fields[fieldId];
					}
					sPField.Delete();
				}
				catch (SPException e)
				{
					LogError(log, "Delete field FAILED. fieldId: {0}", e, fieldId);
				}
			}
			else
			{
				LogInfo(log, "field {0} found and internal name {1} == {2}, not deleting", fieldId, sPField.InternalName, internalFieldName);
			}
		}
		LogInfo(log, "End Delete field if internal name different {0} - {1}", fieldId, internalFieldName);
	}

	private static bool TryAddContentTypeToList(SPLog log, SPList list, SPContentTypeId contentTypeId, out SPContentType listContentType)
	{
		bool result = false;
		listContentType = null;
		LogInfo(log, "Begin: Add Content Type {0} to list {1} ({2}).", contentTypeId, list.Title, list.ID);
		SPContentType sPContentType = TryGetContentType(log, list.ParentWeb.Site.RootWeb.AvailableContentTypes, contentTypeId);
		if (sPContentType != null)
		{
			LogInfo(log, "Found Content Type {0}.", contentTypeId);
			listContentType = CommonUtilities.FindContentTypeOnList(list.ContentTypes, contentTypeId);
			if (listContentType == null)
			{
				listContentType = list.ContentTypes.Add(sPContentType);
				result = true;
			}
			else
			{
				LogInfo(log, "Content Type {0} is already on list {1} ({2}).", contentTypeId, list.Title, list.ID);
			}
		}
		else
		{
			LogWarning(log, "Could not find Content Type {0}.", contentTypeId);
		}
		LogInfo(log, "End: Add Content Type {0} to list {1} ({2}).", contentTypeId, list.Title, list.ID);
		return result;
	}

	private static SPContentType TryGetContentType(SPLog log, SPContentTypeCollection contentTypes, SPContentTypeId contentTypeId)
	{
		SPContentType sPContentType = null;
		try
		{
			sPContentType = contentTypes[contentTypeId];
		}
		catch (Exception e)
		{
			sPContentType = null;
			LogWarning(log, "Couldn't get contentType with Id '{0}'", e, contentTypeId);
		}
		return sPContentType;
	}

	private static string GetRevisedViewName(SPLog log, SPViewCollection views, string viewName)
	{
		StringCollection stringCollection = new StringCollection();
		bool flag = false;
		foreach (SPView view in views)
		{
			stringCollection.Add(view.Title);
			if (view.Title.Equals(viewName, StringComparison.Ordinal))
			{
				flag = true;
			}
		}
		if (!flag)
		{
			return viewName;
		}
		for (int i = 1; i < 51; i = checked(i + 1))
		{
			string text = viewName + i.ToString(CultureInfo.InvariantCulture);
			if (!stringCollection.Contains(text))
			{
				return text;
			}
		}
		ArgumentException ex = new ArgumentException(Resources.GetString("ErrorFailedToFindUniqueViewName"));
		LogError(log, "AssetLibrary.GetRevisedName - {0}", ex, Resources.GetString("ErrorFailedToFindUniqueViewName"));
		throw ex;
	}

	internal static XmlNode GetSchemaViews(SPLog log)
	{
		SPFarm local = SPFarm.Local;
		SPFeatureDefinition sPFeatureDefinition = local.FeatureDefinitions[FeatureIds.AssetLibrary];
		if (null == sPFeatureDefinition)
		{
			ArgumentException ex = new ArgumentException(Resources.GetString("ErrorFailedToFindAssetLibraryFeature"));
			LogError(log, "Could not find Asset Library Feature with Id: {0}", ex, FeatureIds.AssetLibrary.ToString());
			throw ex;
		}
		LogInfo(log, "AssetLibrary.UpgradeDocumentLibrary: Retrieving Asset Library Schema");
		string text = sPFeatureDefinition.RootDirectory + "\\AssetLibrary\\Schema.xml";
		XmlNode views = GetViews(log, text);
		if (views == null)
		{
			ArgumentNullException ex2 = new ArgumentNullException("assetLibViews");
			LogError(log, "Could not retrieve views {0}", ex2, text);
			throw ex2;
		}
		return views;
	}

	private static XmlNode GetViews(SPLog log, string pathToSchema)
	{
		XmlDocument xmlDocument = new XmlDocument();
		try
		{
			using XmlTextReader xmlTextReader = new XmlTextReader(pathToSchema);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		catch (IOException e)
		{
			LogError(log, "Encountered error while opening Asset Library Schema.xml at '{0}'.", e, pathToSchema);
			throw;
		}
		catch (UnauthorizedAccessException e2)
		{
			LogError(log, "Encountered error while opening Asset Library Schema.xml at '{0}'.", e2, pathToSchema);
			throw;
		}
		catch (NotSupportedException e3)
		{
			LogError(log, "Encountered error while opening Asset Library Schema.xml at '{0}'.", e3, pathToSchema);
			throw;
		}
		catch (SecurityException e4)
		{
			LogError(log, "Encountered error while opening Asset Library Schema.xml at '{0}'.", e4, pathToSchema);
			throw;
		}
		catch (ArgumentException e5)
		{
			LogError(log, "Encountered error while opening Asset Library Schema.xml at '{0}'.", e5, pathToSchema);
			throw;
		}
		XmlNode documentElement = xmlDocument.DocumentElement;
		return documentElement.SelectSingleNode("descendant::Views");
	}

	private static void LogInfo(SPLog log, string format, params object[] args)
	{
		if (log != null)
		{
			log.Info(format, args);
		}
		else
		{
			ULS.SendTraceTag(2020568688u, ULSCat.msoulscat_CMS_AssetLibrary, ULSTraceLevel.Verbose, format, args);
		}
	}

	private static void LogWarning(SPLog log, string format, params object[] args)
	{
		if (log != null)
		{
			log.Warning(format, args);
		}
		else
		{
			ULS.SendTraceTag(2020568690u, ULSCat.msoulscat_CMS_AssetLibrary, ULSTraceLevel.Medium, format, args);
		}
	}

	private static void LogWarning(SPLog log, string format, Exception e, params object[] args)
	{
		if (log != null)
		{
			log.Warning(format, e, args);
		}
		else
		{
			ULS.SendTraceTag(2020568691u, ULSCat.msoulscat_CMS_AssetLibrary, ULSTraceLevel.Medium, format + " Exception: " + e.ToString(), args);
		}
	}

	private static void LogError(SPLog log, string format, Exception e, params object[] args)
	{
		if (log != null)
		{
			log.Error(format, e, args);
			throw e;
		}
		ULS.SendExceptionTag(2020568692u, ULSCat.msoulscat_CMS_AssetLibrary, e);
		throw e;
	}
}
