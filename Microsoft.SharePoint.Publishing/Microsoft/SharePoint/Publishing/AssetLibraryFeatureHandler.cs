using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

internal sealed class AssetLibraryFeatureHandler : SPFeatureReceiver
{
	internal struct FieldRef
	{
		private bool isExplicit;

		private bool calloutMenu;

		internal bool IsExplicit => isExplicit;

		internal bool CalloutMenu => calloutMenu;

		public FieldRef(bool isExplicit, bool calloutMenu)
		{
			this.isExplicit = isExplicit;
			this.calloutMenu = calloutMenu;
		}
	}

	private const string VideoAndRichMedia = "VideoAndRichMedia";

	private const string BaseViewIDThumbnails = "40";

	private const string GenericHelpAction = "If you require these changes you can update the view programatically.";

	private const string ToolbarTypeAttributeName = "Type";

	private const string UpdateVideoContentTypeName = "UpdateVideoContentTypeName";

	private const string LogFieldSeparatorToken = ", ";

	private SPLog log;

	private SPContentType webVideoSetCT;

	private SPContentType webVideoCT;

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNullOrEmptyString(upgradeActionName, "upgradeActionName");
		log = SPLog.GetInstance(typeof(AssetLibraryFeatureHandler));
		log.Info("AssetLibraryFeatureUpgrade: start");
		SPSite site = properties.Feature.Parent as SPSite;
		if (site == null)
		{
			log.Info("AssetLibraryFeatureUpgrade: early return since the site is null.");
			return;
		}
		SPWeb rootWeb = site.RootWeb;
		switch (upgradeActionName)
		{
		case "VideoAndRichMedia":
			log.Info("AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia: start");
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
			{
				UpdateVideoRenditionContentTypeName(rootWeb);
				if (site.Features[FeatureIds.VideoAndRichMedia] == null)
				{
					log.Info("Try to activate the Video and Rich Media feature.");
					site.Features.Add(FeatureIds.VideoAndRichMedia);
					log.Info("Successfully activated the Video and Rich Media feature.");
				}
				else
				{
					log.Info("No need to activate the Video and Rich Media feature since it is already activated.");
				}
				FindWebVideoSetCT(rootWeb);
				if (webVideoSetCT != null)
				{
					SPWebCollection allWebs = site.AllWebs;
					for (int i = 0; i < allWebs.Count; i = checked(i + 1))
					{
						using SPWeb web = allWebs[i];
						UpgradeWeb(web);
					}
				}
			});
			log.Info("AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia: end");
			break;
		case "UpdateVideoContentTypeName":
			log.Info("AssetLibraryFeatureUpgrade::CustomUpgradeAction::UpdateVideoContentTypeName: start");
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
			{
				UpdateVideoRenditionContentTypeName(rootWeb);
			});
			log.Info("AssetLibraryFeatureUpgrade::CustomUpgradeAction::UpdateVideoContentTypeName: end");
			break;
		}
		log.Info("AssetLibraryFeatureUpgrade: end");
	}

	private void FindWebVideoSetCT(SPWeb rootWeb)
	{
		if (rootWeb != null)
		{
			webVideoSetCT = rootWeb.ContentTypes[MediaConstants.VideoSetContentTypeId];
			if (webVideoSetCT != null)
			{
				log.Info("Find web video set content type.");
			}
			else
			{
				log.Error("Expect to find web video set content type but cannot find it!");
			}
		}
	}

	private void FindWebVideoRenditionCT(SPWeb web)
	{
		if (web != null)
		{
			if (web.IsRootWeb)
			{
				webVideoCT = web.ContentTypes[ContentTypeId.Video];
			}
			else
			{
				webVideoCT = web.AvailableContentTypes[ContentTypeId.Video];
			}
		}
	}

	private void UpdateVideoRenditionContentTypeName(SPWeb rootWeb)
	{
		CmsSecurityUtilities.RunWithWebCulture(rootWeb, delegate
		{
			FindWebVideoRenditionCT(rootWeb);
			if (webVideoCT != null)
			{
				log.Info("Find web video rendition content type.");
				try
				{
					webVideoCT.Name = "$Resources:cmscore,contenttype_video_name_15;";
					webVideoCT.Update(updateChildren: true, throwOnSealedOrReadOnly: false);
					log.Info("The name of the web video rendition content type: " + webVideoCT.Name);
					return;
				}
				catch (SPException ex)
				{
					log.Info("Expect to get the SPException about duplicate content type name. The actucal message is:" + ex.Message);
					return;
				}
			}
			log.Warning("Expected to find web video rendition content type but cannot find it. Skipping UpdateVideoRenditionContentTypeName action.");
		});
	}

	private void UpgradeWeb(SPWeb web)
	{
		if (web == null)
		{
			return;
		}
		log.Info("ENTER -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia:::Upgrade(SPWeb): " + web.Url);
		ContentIterator contentIterator = new ContentIterator();
		FindWebVideoRenditionCT(web);
		if (webVideoCT == null)
		{
			log.Info("Cannot find the web video rendition content type on the web: " + web.Url);
		}
		contentIterator.ProcessLists(web.GetListsOfType(SPBaseType.DocumentLibrary), delegate(SPList list)
		{
			if (list.BaseTemplate == (SPListTemplateType)851)
			{
				UpgradeAssetLibrary(list, web);
			}
		}, delegate(SPList list, Exception e)
		{
			log.Warning("AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::Upgrade(SPWeb) catch an exception on list " + list.Title, e);
			return false;
		});
		log.Info("EXIT -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia:::Upgrade(SPWeb): " + web.Url);
	}

	private void UpgradeAssetLibrary(SPList list, SPWeb web)
	{
		if (list != null)
		{
			log.Info("ENTER -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeAssetLibrary(SPList list): " + list.Title);
			using (SPWeb sPWeb = web.Site.OpenWeb(web.ID))
			{
				SPList list2 = sPWeb.Lists[list.ID];
				EnsureVideoRenditionContentTypeNameOnList(list2);
				AddVideoSetCTIntoAssetLibrary(list2);
				RemoveVideoRenditionCTFromNewItemDropDown(list2);
				UpgradeThumbnailView(list2);
			}
			using (SPWeb sPWeb2 = web.Site.OpenWeb(web.ID))
			{
				SPList list3 = sPWeb2.Lists[list.ID];
				UpdateImageUrl(list3);
			}
			log.Info("EXIT -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeAssetLibrary(SPList list): " + list.Title);
		}
	}

	private void EnsureVideoRenditionContentTypeNameOnList(SPList list)
	{
		if (list == null || webVideoCT == null)
		{
			return;
		}
		CmsSecurityUtilities.RunWithWebCulture(list.ParentWeb, delegate
		{
			SPContentType listContentTypeFromWebContentTypeOnList = GetListContentTypeFromWebContentTypeOnList(list, webVideoCT);
			if (listContentTypeFromWebContentTypeOnList != null)
			{
				log.Info("The name of the web video rendition content type: " + webVideoCT.Name);
				log.Info("The name of the list video rendition content type: " + listContentTypeFromWebContentTypeOnList.Name);
				listContentTypeFromWebContentTypeOnList.Name = webVideoCT.Name;
				listContentTypeFromWebContentTypeOnList.Update();
				log.Info("Successfully update the video rendition content type on the list: " + list.Title);
			}
			else
			{
				log.Info("Cannot find the list video rendition content type on the list: " + list.Title);
			}
		});
	}

	private void AddVideoSetCTIntoAssetLibrary(SPList list)
	{
		if (list != null && webVideoSetCT != null)
		{
			SPContentType listContentTypeFromWebContentTypeOnList = GetListContentTypeFromWebContentTypeOnList(list, webVideoSetCT);
			if (listContentTypeFromWebContentTypeOnList == null)
			{
				list.ContentTypes.Add(webVideoSetCT);
				log.Info("Successfully add the video set content type into the list: " + list.Title);
			}
			else
			{
				log.Info("No need to add the video set content type into the list: " + list.Title);
			}
		}
	}

	private static SPContentType GetListContentTypeFromWebContentTypeOnList(SPList list, SPContentType webCT)
	{
		SPContentType result = null;
		if (list != null && webCT != null)
		{
			foreach (SPContentType contentType in list.ContentTypes)
			{
				if (contentType.Parent.Id.Equals(webCT.Id))
				{
					result = contentType;
					break;
				}
			}
		}
		return result;
	}

	private void RemoveVideoRenditionCTFromNewItemDropDown(SPList list)
	{
		if (list == null || webVideoSetCT == null || list.RootFolder == null)
		{
			return;
		}
		SPFolder rootFolder = list.RootFolder;
		IList<SPContentType> contentTypeOrder = rootFolder.ContentTypeOrder;
		IList<SPContentType> list2 = new List<SPContentType>();
		bool flag = false;
		bool flag2 = false;
		foreach (SPContentType item in contentTypeOrder)
		{
			if (!item.Parent.Id.Equals(ContentTypeId.Video))
			{
				list2.Add(item);
			}
			else
			{
				flag = true;
				log.Info("Find the video rendition content type and remove it from new item drop down.");
			}
			if (item.Parent.Id.Equals(MediaConstants.VideoSetContentTypeId))
			{
				flag2 = true;
			}
		}
		if (!flag2)
		{
			SPContentType listContentTypeFromWebContentTypeOnList = GetListContentTypeFromWebContentTypeOnList(list, webVideoSetCT);
			if (listContentTypeFromWebContentTypeOnList != null)
			{
				list2.Add(listContentTypeFromWebContentTypeOnList);
				flag = true;
			}
		}
		if (flag && list2.Count > 0)
		{
			rootFolder.UniqueContentTypeOrder = list2;
			rootFolder.Update();
		}
	}

	private void UpgradeThumbnailView(SPList list)
	{
		if (list == null || webVideoSetCT == null)
		{
			return;
		}
		log.Info("ENTER -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeThumbnailView(SPList list): " + list.Title);
		SPView thumbnailsView = null;
		foreach (SPView view in list.Views)
		{
			if (!view.Hidden && view.BaseViewID.Equals("40", StringComparison.OrdinalIgnoreCase))
			{
				thumbnailsView = view;
				break;
			}
		}
		if (thumbnailsView == null)
		{
			log.Info("Unable to find thumbnails view on the list: " + list.Title);
			return;
		}
		XmlNode schemaViews = AssetLibrary.GetSchemaViews(log);
		XmlNode xmlNode = schemaViews.SelectSingleNode("child::View[@BaseViewID='40']");
		if (xmlNode == null)
		{
			ArgumentNullException ex = new ArgumentNullException("thumbnailsSchema");
			log.Error("Could not retrieve Thumbnails view with BaseViewID {0} from schema", ex, "40");
			throw ex;
		}
		Dictionary<string, FieldRef> viewFieldRefs = GetViewFieldRefs(xmlNode);
		bool flag = AddNewFieldsIntoThumbnailsView(list, ref thumbnailsView, viewFieldRefs);
		if (!flag)
		{
			log.Info("EXIT -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeThumbnailView(SPList list): " + list.Title);
			return;
		}
		flag |= UpdateViewSchemaManually(list, ref thumbnailsView, xmlNode, viewFieldRefs);
		if (!flag)
		{
			log.Info("EXIT -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeThumbnailView(SPList list): " + list.Title);
			return;
		}
		if (flag | UpdateViewObjectModelProperties(list, ref thumbnailsView, xmlNode))
		{
			log.Info("Successfully upgraded Thumbnails view in list {0}", list.Title);
		}
		log.Info("EXIT -- AssetLibraryFeatureUpgrade::CustomUpgradeAction::VideoAndRichMedia::UpgradeThumbnailView(SPList list): " + list.Title);
	}

	private bool TryUpdateView(SPList list, ref SPView view, string viewActionToLog, string helpActionToLog)
	{
		try
		{
			view.Update();
			view = list.Views[view.ID];
			return true;
		}
		catch (SPException ex)
		{
			log.Warning("Failed to {0} to the view '{1}' on the list '{2}' due to SPException {3}. {4}", viewActionToLog, view.Title, list.Title, ex.ToString(), helpActionToLog);
			ULS.SendExceptionTag(2744348u, ULSCat.msoulscat_CMS_AssetLibrary, ex, "Failed to {0} to the view '{1}' on the list '{2}'. {3}", viewActionToLog, view.Title, list.Title, helpActionToLog);
			return false;
		}
	}

	private bool AddNewFieldsIntoThumbnailsView(SPList list, ref SPView thumbnailsView, Dictionary<string, FieldRef> viewFields)
	{
		bool flag = false;
		string text = string.Empty;
		string text2 = string.Empty;
		foreach (string key in viewFields.Keys)
		{
			if (!thumbnailsView.ViewFields.Exists(key))
			{
				if (list.Fields.ContainsFieldWithStaticName(key))
				{
					thumbnailsView.ViewFields.Add(key);
					flag = true;
					text = text + key + ", ";
				}
				else
				{
					text2 = text2 + key + ", ";
				}
			}
		}
		checked
		{
			if (flag)
			{
				if (!string.IsNullOrEmpty(text2))
				{
					log.Warning("Unable to add Office 15 fields to the view '{0}' on the list '{1}' because they are missing on the list and adding them is unnecessarily expensive during upgrade. {2}", thumbnailsView.Title, list.Title, string.Format(CultureInfo.InvariantCulture, "If you require these new fields ({0}) you can update the view manually after adding the fields to the list.", new object[1] { (text2.Length > ", ".Length) ? text2.Substring(0, text2.Length - ", ".Length) : text2 }));
				}
				string helpActionToLog = string.Format(CultureInfo.InvariantCulture, "If you require these new fields ({0}) you can update the view manually.", new object[1] { (text.Length > ", ".Length) ? text.Substring(0, text.Length - ", ".Length) : text });
				return TryUpdateView(list, ref thumbnailsView, "add Office 15 fields", helpActionToLog);
			}
			return true;
		}
	}

	private bool UpdateViewSchemaManually(SPList list, ref SPView thumbnailsView, XmlNode thumbnailsSchema, Dictionary<string, FieldRef> viewFields)
	{
		bool flag = false;
		string text = null;
		List<string> list2 = new List<string>();
		foreach (string key in viewFields.Keys)
		{
			FieldRef fieldRef = viewFields[key];
			if (fieldRef.IsExplicit && !thumbnailsView.ViewFields.Explicit(key))
			{
				list2.Add(key);
			}
			if (fieldRef.CalloutMenu)
			{
				text = key;
			}
		}
		flag |= list2.Count > 0 || !string.IsNullOrEmpty(text);
		bool flag2 = false;
		XmlNode xmlNode = thumbnailsSchema.SelectSingleNode("child::Toolbar");
		XmlAttribute xmlAttribute = null;
		if (xmlNode != null)
		{
			xmlAttribute = xmlNode.Attributes["Type"];
			flag2 = xmlAttribute != null && !string.IsNullOrEmpty(xmlAttribute.Value);
		}
		if (flag || flag2)
		{
			XmlDocument updatedViewSchema = GetUpdatedViewSchema(thumbnailsView, list2, text, flag2 ? xmlAttribute.Value : null);
			thumbnailsView.SetViewXml(updatedViewSchema.OuterXml);
			string formattedLogStatement = GetFormattedLogStatement((list2.Count > 0) ? string.Format(CultureInfo.InvariantCulture, "set field references '{0}' as explicit", new object[1] { list2.Aggregate(string.Empty, (string fields, string next) => fields + ", " + next).Substring(1) }) : null, (!string.IsNullOrEmpty(text)) ? string.Format(CultureInfo.InvariantCulture, "set field '{0}' as associated with the callout menu", new object[1] { text }) : null, flag2 ? string.Format(CultureInfo.InvariantCulture, "udpate the toolbar type to '{0}'", new object[1] { xmlAttribute.Value }) : null);
			return TryUpdateView(list, ref thumbnailsView, formattedLogStatement, "If you require these changes you can update the view programatically.");
		}
		return true;
	}

	private XmlDocument GetUpdatedViewSchema(SPView thumbnailsView, IEnumerable<string> fieldsToSetAsExplicit, string fieldToSetCalloutMenu, string toolbarType)
	{
		XmlDocument xmlDocument = new XmlDocument();
		CommonUtilities.LoadXmlString(xmlDocument, thumbnailsView.GetViewXml());
		foreach (string item in fieldsToSetAsExplicit)
		{
			if (xmlDocument.SelectSingleNode("descendant::FieldRef[@Name='" + item + "']") is XmlElement xmlElement)
			{
				xmlElement.SetAttribute("Explicit", "TRUE");
				log.Info("Setting View FieldRef '{0}' to {1}", item, xmlElement.OuterXml);
			}
		}
		if (!string.IsNullOrEmpty(fieldToSetCalloutMenu) && xmlDocument.SelectSingleNode("descendant::FieldRef[@Name='" + fieldToSetCalloutMenu + "']") is XmlElement xmlElement2)
		{
			xmlElement2.SetAttribute("CalloutMenu", "TRUE");
			log.Info("Setting View FieldRef '{0}' to {1}", fieldToSetCalloutMenu, xmlElement2.OuterXml);
		}
		if (!string.IsNullOrEmpty(toolbarType))
		{
			XmlElement xmlElement3 = xmlDocument.SelectSingleNode("descendant::Toolbar") as XmlElement;
			if (xmlElement3 == null)
			{
				xmlElement3 = xmlDocument.CreateElement("Toolbar");
				xmlDocument.DocumentElement.AppendChild(xmlElement3);
			}
			xmlElement3.SetAttribute("Type", toolbarType);
			log.Info("Setting View Toolbar Type to '{0}'", toolbarType);
		}
		if (xmlDocument.SelectSingleNode("descendant::ViewStyle") is XmlElement { ParentNode: not null } xmlElement4)
		{
			xmlElement4.ParentNode.RemoveChild(xmlElement4);
		}
		return xmlDocument;
	}

	private bool UpdateViewObjectModelProperties(SPList list, ref SPView thumbnailsView, XmlNode thumbnailsSchema)
	{
		bool flag = false;
		XmlNode xmlNode = thumbnailsSchema.SelectSingleNode("child::JSLink");
		bool flag2 = xmlNode != null && !string.IsNullOrEmpty(xmlNode.Value) && !string.Equals(xmlNode.Value, thumbnailsView.JSLink, StringComparison.OrdinalIgnoreCase);
		flag = flag || flag2;
		if (flag2)
		{
			thumbnailsView.JSLink = xmlNode.Value;
			log.Info("Setting View JSLink to '{0}'", thumbnailsView.JSLink);
		}
		XmlNode xmlNode2 = thumbnailsSchema.SelectSingleNode("child::ParameterBindings");
		bool flag3 = xmlNode2 != null && !string.IsNullOrEmpty(xmlNode2.InnerXml) && !string.Equals(xmlNode2.InnerXml, thumbnailsView.ParameterBindings, StringComparison.OrdinalIgnoreCase);
		flag = flag || flag3;
		if (flag3)
		{
			thumbnailsView.ParameterBindings = xmlNode2.InnerXml;
			log.Info("Setting View ParameterBindings to '{0}'", thumbnailsView.ParameterBindings);
		}
		if (flag)
		{
			string formattedLogStatement = GetFormattedLogStatement(flag2 ? string.Format(CultureInfo.InvariantCulture, "set JSLink to '{0}'", new object[1] { thumbnailsView.JSLink }) : null, flag3 ? string.Format(CultureInfo.InvariantCulture, "set ParameterBindings to '{0}'", new object[1] { thumbnailsView.ParameterBindings }) : null);
			return TryUpdateView(list, ref thumbnailsView, formattedLogStatement, "If you require these changes you can update the view programatically.");
		}
		return true;
	}

	private static string GetFormattedLogStatement(params object[] args)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (object obj in args)
		{
			string value = obj as string;
			if (!string.IsNullOrEmpty(value))
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append(value);
			}
		}
		return stringBuilder.ToString();
	}

	private Dictionary<string, FieldRef> GetViewFieldRefs(XmlNode viewSchemaNode)
	{
		Dictionary<string, FieldRef> dictionary = new Dictionary<string, FieldRef>();
		XmlNodeList xmlNodeList = viewSchemaNode.SelectNodes("child::ViewFields/FieldRef");
		foreach (XmlNode item in xmlNodeList)
		{
			if (item.Attributes["Name"] == null)
			{
				ArgumentNullException ex = new ArgumentNullException("Name");
				log.Error("Could not retrieve name, {0}", ex, item.OuterXml);
				throw ex;
			}
			string value = item.Attributes["Name"].Value;
			bool fieldRefAttributeBooleanValue = GetFieldRefAttributeBooleanValue(item, "Explicit");
			bool fieldRefAttributeBooleanValue2 = GetFieldRefAttributeBooleanValue(item, "CalloutMenu");
			FieldRef value2 = new FieldRef(fieldRefAttributeBooleanValue, fieldRefAttributeBooleanValue2);
			dictionary.Add(value, value2);
		}
		return dictionary;
	}

	private bool GetFieldRefAttributeBooleanValue(XmlNode field, string attributeName)
	{
		bool result = false;
		if (field.Attributes[attributeName] != null && !string.IsNullOrEmpty(field.Attributes[attributeName].Value) && !bool.TryParse(field.Attributes[attributeName].Value, out result))
		{
			ArgumentNullException ex = new ArgumentNullException(attributeName);
			log.Error("Could not parse {0} value to a boolean, {1}", ex, attributeName, field.OuterXml);
			throw ex;
		}
		return result;
	}

	private void UpdateImageUrl(SPList list)
	{
		string text = SPUrlUtility.CombineUrl(CommonUtilities.EnsureUrlStartsWithSlash(SPUtility.ContextLayoutsFolder), "images/ital.png");
		if (!list.ImageUrl.EndsWith(text, StringComparison.OrdinalIgnoreCase))
		{
			try
			{
				list.ImageUrl = text;
				list.Update();
			}
			catch (SPException ex)
			{
				log.Warning("Failed to update Image URL for list {0} due to {1}:", list.Title, ex.Message);
			}
		}
	}
}
