using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing;

internal class CachedList : CachedObject, ICachedList, ICachedObject, IDisposable, ICacheAble
{
	private SPListTemplateType listTemplateType;

	private string rootFolderUrl;

	private string metadataNavSettingsXml;

	private bool recordsAllowManualDeclareSetting;

	private bool recordsAutoDeclareSetting;

	private bool recordsUseListSetting;

	private string newFormUrl = string.Empty;

	private string editFormUrl = string.Empty;

	private string displayFormUrl = string.Empty;

	private SPBaseType listBaseType;

	private string defaultViewUrl;

	private Dictionary<Guid, string> viewQueries;

	private Dictionary<Guid, CachedUserResource> mdnFieldNames;

	private Guid listGuid;

	private bool enableFolderCreation;

	private bool allowDeletion;

	private int workflowAssociationsCount;

	private bool isWorkflowAssociationsCountValid;

	private bool forceCheckout;

	public bool AllowDeletion => allowDeletion;

	public int WorkflowAssociationsCount
	{
		get
		{
			if (!isWorkflowAssociationsCountValid)
			{
				PopulateWorkflowAssociationsCount();
			}
			return workflowAssociationsCount;
		}
	}

	public bool ForceCheckout => forceCheckout;

	public Guid ListID => listGuid;

	public bool EnableFolderCreation => enableFolderCreation;

	public SPListTemplateType ListTemplateType => listTemplateType;

	public string RootFolderUrl => rootFolderUrl;

	public bool RecordsAllowManualDeclareSetting => recordsAllowManualDeclareSetting;

	public bool RecordsAutoDeclareSetting => recordsAutoDeclareSetting;

	public bool RecordsUseListSetting => recordsUseListSetting;

	public string NewFormUrl => newFormUrl;

	public string EditFormUrl => editFormUrl;

	public string DisplayFormUrl => displayFormUrl;

	public SPBaseType BaseType => listBaseType;

	public string DefaultViewUrl => defaultViewUrl;

	public CachedList(SPList list, ICachedObjectFactory factory)
		: base(factory, list.Lists.Web, NodeTypes.List, CachedObjectFactory.GenerateCachedListId(list), CachedAreaUtils.GetAreaId(list.Lists.Web), new CachedUserResource(list.TitleResource, list.ParentWeb.UICulture, string.Empty), list.DefaultViewUrl, new CachedUserResource(list.DescriptionResource, list.ParentWeb.Locale, string.Empty))
	{
		using (new SPMonitoredScope("ICachedList:" + list.Title, 10u, new SPSqlQueryCounter()))
		{
			createdDate = list.Created;
			lastModifiedDate = list.LastItemModifiedDate;
			uniqueId = list.ID;
			scopeId = list.RoleAssignments.Id;
			listTemplateType = list.BaseTemplate;
			AdjustEstimatedSize(listTemplateType);
			rootFolderUrl = list.RootFolder.ServerRelativeUrl;
			AdjustEstimatedSize(rootFolderUrl);
			Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
			foreach (SPView view in list.Views)
			{
				try
				{
					dictionary.Add(view.ID, view.Url);
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(6369611u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.High, "Invalid View Url found in list {0}. Skipping this view: {1}", list.Title, ex.Message);
				}
			}
			mdnFieldNames = new Dictionary<Guid, CachedUserResource>();
			AdjustEstimatedSize(50L, updateCacheTotal: false);
			Guid defaultViewId = Guid.Empty;
			if (list.DefaultView != null)
			{
				defaultViewId = list.DefaultView.ID;
			}
			metadataNavSettingsXml = GetMetadataNavSettingsXmlCacheRes(list, mdnFieldNames, dictionary, defaultViewId);
			AdjustEstimatedSize(metadataNavSettingsXml);
			foreach (KeyValuePair<Guid, CachedUserResource> mdnFieldName in mdnFieldNames)
			{
				AdjustEstimatedSize(mdnFieldName.Value.EstimatedSize, updateCacheTotal: false);
				AdjustEstimatedSize(Marshal.SizeOf(typeof(Guid)), updateCacheTotal: false);
			}
			AdjustEstimatedSize(checked(mdnFieldNames.Count * 30), updateCacheTotal: false);
			recordsAllowManualDeclareSetting = GetBoolListProperty(list, "ecm_AllowManualDeclaration");
			AdjustEstimatedSize(recordsAllowManualDeclareSetting);
			recordsAutoDeclareSetting = GetBoolListProperty(list, "ecm_AutoDeclareRecords");
			AdjustEstimatedSize(recordsAutoDeclareSetting);
			recordsUseListSetting = GetBoolListProperty(list, "ecm_IPRListUseListSpecific");
			AdjustEstimatedSize(recordsUseListSetting);
			enableFolderCreation = list.EnableFolderCreation;
			AdjustEstimatedSize(enableFolderCreation);
			allowDeletion = list.AllowDeletion;
			AdjustEstimatedSize(allowDeletion);
			forceCheckout = list.ForceCheckout;
			AdjustEstimatedSize(forceCheckout);
			try
			{
				SPFormCollection forms = list.Forms;
				if (forms != null)
				{
					foreach (SPForm item in forms)
					{
						try
						{
							switch (item.Type)
							{
							case PAGETYPE.PAGE_NEWFORM:
								newFormUrl = item.Url;
								break;
							case PAGETYPE.PAGE_EDITFORM:
								editFormUrl = item.Url;
								break;
							case PAGETYPE.PAGE_DISPLAYFORM:
								displayFormUrl = item.Url;
								break;
							case PAGETYPE.PAGE_DISPLAYFORMDIALOG:
							case PAGETYPE.PAGE_EDITFORMDIALOG:
								break;
							}
						}
						catch (ArgumentException)
						{
						}
					}
				}
			}
			catch (SPException)
			{
			}
			AdjustEstimatedSize(newFormUrl);
			AdjustEstimatedSize(editFormUrl);
			AdjustEstimatedSize(displayFormUrl);
			listBaseType = list.BaseType;
			defaultViewUrl = list.DefaultViewUrl;
			AdjustEstimatedSize(listBaseType);
			listGuid = list.ID;
			viewQueries = new Dictionary<Guid, string>();
			foreach (SPView view2 in list.Views)
			{
				try
				{
					viewQueries.Add(view2.ID, view2.Query);
				}
				catch (ArgumentException)
				{
				}
			}
			listGuid = list.ID;
		}
	}

	private static bool GetBoolListProperty(SPList sourceList, string propName)
	{
		bool result = false;
		if (sourceList != null && sourceList.RootFolder != null && sourceList.RootFolder.Properties != null)
		{
			Hashtable properties = sourceList.RootFolder.Properties;
			object obj = properties[propName];
			if (obj != null)
			{
				result = obj.ToString().Equals(bool.TrueString, StringComparison.OrdinalIgnoreCase);
			}
		}
		return result;
	}

	internal static string GetMetadataNavSettingsXmlNoCache(SPList sourceList)
	{
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		foreach (SPView view in sourceList.Views)
		{
			dictionary.Add(view.ID, view.Url);
		}
		Guid defaultViewId = Guid.Empty;
		if (sourceList.DefaultView != null)
		{
			defaultViewId = sourceList.DefaultView.ID;
		}
		return GetMetadataNavSettingsXmlCacheRes(sourceList, null, dictionary, defaultViewId);
	}

	internal static string GetMetadataNavSettingsXmlCacheRes(SPList sourceList, Dictionary<Guid, CachedUserResource> resCache, Dictionary<Guid, string> listViewsData, Guid defaultViewId)
	{
		SPFolder rootFolder = sourceList.RootFolder;
		string text = rootFolder.Properties["client_MOSS_MetadataNavigationSettings"] as string;
		if (string.IsNullOrEmpty(text))
		{
			return string.Empty;
		}
		ULS.SendTraceTag(6369612u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "<!-- Raw MDN and PLV settings from DB before field and views cleanup -->{0}", text);
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		foreach (XmlNode item in xmlDocument.SelectNodes("//MetadataField"))
		{
			try
			{
				Guid guid = new Guid(item.Attributes["FieldID"].Value);
				SPField sPField = sourceList.Fields[(guid == SPBuiltInFieldId.ContentTypeId) ? SPBuiltInFieldId.ContentType : guid];
				if (resCache != null)
				{
					if (!resCache.ContainsKey(guid))
					{
						CachedUserResource value = new CachedUserResource(sPField.TitleResource, sourceList.ParentWeb.UICulture, sPField.Title);
						resCache.Add(guid, value);
					}
				}
				else
				{
					((XmlElement)item).SetAttribute("CachedDisplayName", sPField.Title);
				}
			}
			catch (ArgumentException)
			{
				XmlNode parentNode = item.ParentNode;
				parentNode.RemoveChild(item);
			}
		}
		ReconcileViewSettingsWithListViews(xmlDocument, listViewsData, defaultViewId);
		ULS.SendTraceTag(6369613u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "<!-- Reconciled and fixed up MDN and PLV settings cached after field and views cleanup -->{0}", xmlDocument.OuterXml);
		return xmlDocument.OuterXml;
	}

	private static void ReconcileViewSettingsWithListViews(XmlDocument xmlDoc, Dictionary<Guid, string> listViewsData, Guid defaultViewId)
	{
		foreach (XmlNode item in xmlDoc.SelectNodes("//ViewSettings"))
		{
			bool flag = false;
			bool flag2 = false;
			bool flag3 = false;
			XmlNode xmlNode2 = null;
			if (item.ParentNode != null && item.ParentNode.ParentNode is XmlDocument)
			{
				xmlNode2 = item;
				flag = true;
			}
			foreach (XmlNode item2 in item.SelectNodes("View"))
			{
				Guid guidValue = Guid.Empty;
				int intValue = int.MinValue;
				if (TryGetGuidFromXmlNode(item2, "ViewId", out guidValue) && TryGetIntFromXmlNode(item2, "Index", out intValue) && listViewsData.ContainsKey(guidValue))
				{
					if (flag && guidValue == defaultViewId)
					{
						item2.Attributes["Index"].Value = "0";
						flag2 = true;
						flag3 = true;
					}
					else if (flag && intValue >= 0)
					{
						item2.Attributes["Index"].Value = checked(intValue + 1).ToString(CultureInfo.InvariantCulture);
						flag2 = true;
					}
					else if (!flag && intValue >= 0)
					{
						flag2 = true;
					}
					item2.Attributes["CachedUrl"].Value = listViewsData[guidValue];
				}
				else
				{
					item.RemoveChild(item2);
				}
			}
			if (flag && xmlNode2 != null && !flag3 && listViewsData.ContainsKey(defaultViewId))
			{
				XmlElement xmlElement = xmlDoc.CreateElement("View");
				xmlElement.SetAttribute("ViewId", defaultViewId.ToString());
				xmlElement.SetAttribute("CachedName", "Default");
				xmlElement.SetAttribute("Index", "0");
				xmlElement.SetAttribute("CachedUrl", listViewsData[defaultViewId]);
				xmlNode2.AppendChild(xmlElement);
				flag2 = true;
			}
			if (!flag2)
			{
				item.ParentNode.RemoveChild(item);
			}
		}
	}

	private static bool TryGetGuidFromXmlNode(XmlNode node, string propName, out Guid guidValue)
	{
		guidValue = Guid.Empty;
		if (node != null && node.Attributes[propName] != null)
		{
			try
			{
				guidValue = new Guid(node.Attributes[propName].Value);
				return true;
			}
			catch (FormatException)
			{
			}
		}
		return false;
	}

	private static bool TryGetIntFromXmlNode(XmlNode node, string propName, out int intValue)
	{
		intValue = int.MinValue;
		if (node != null && node.Attributes[propName] != null)
		{
			return int.TryParse(node.Attributes[propName].Value, out intValue);
		}
		return false;
	}

	public string GetMetadataNavSettingsXml()
	{
		if (string.IsNullOrEmpty(metadataNavSettingsXml))
		{
			return string.Empty;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(metadataNavSettingsXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		foreach (XmlNode item in xmlDocument.SelectNodes("//MetadataField"))
		{
			Guid key = new Guid(item.Attributes["FieldID"].Value);
			if (mdnFieldNames.ContainsKey(key))
			{
				CachedUserResource cachedUserResource = mdnFieldNames[key];
				((XmlElement)item).SetAttribute("CachedDisplayName", cachedUserResource.Resource);
			}
			else
			{
				XmlNode parentNode = item.ParentNode;
				parentNode.RemoveChild(item);
			}
		}
		return xmlDocument.OuterXml;
	}

	public string GetQueryForView(Guid guid)
	{
		string value = null;
		if (!viewQueries.TryGetValue(guid, out value))
		{
			value = null;
		}
		return value;
	}

	private void PopulateWorkflowAssociationsCount()
	{
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPList sPList = null;
		try
		{
			sPSite = base.ObjectFactory.SuperUserSite;
			sPWeb = CachedArea.GetIdentityWeb(base.WebId, sPSite, isSuperUser: true);
			sPList = sPWeb.Lists[ListID];
			PopulateWorkflowAssociationsCount(sPList);
		}
		finally
		{
			if (sPWeb != null)
			{
				CachedObjectFactoryUtils.DisposeOfWebIfNecessary(sPWeb);
			}
			if (sPSite != null)
			{
				CachedObjectFactoryUtils.DisposeOfContextSiteIfNecessary(sPSite);
			}
		}
	}

	private void PopulateWorkflowAssociationsCount(SPList list)
	{
		lock (objectLock)
		{
			workflowAssociationsCount = list.WorkflowAssociations.Count;
			isWorkflowAssociationsCountValid = true;
		}
	}

	public override PortalSiteMapNode CreateSiteMapNode(PortalSiteMapProvider provider, PortalWebSiteMapNode webNode)
	{
		return new PortalListSiteMapNode(webNode, this);
	}
}
