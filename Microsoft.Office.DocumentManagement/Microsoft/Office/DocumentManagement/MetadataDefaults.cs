using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.UI;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement;

/// <summary>Provides services that manage location-based metadata defaults.</summary>
public class MetadataDefaults
{
	internal const string DefaultMetadataDefaultsString = "<MetadataDefaults />";

	internal const string MetadataDefaultsFileName = "client_LocationBasedDefaults.html";

	internal const string XmlElementLocation = "a";

	internal const string XmlElementMetadataDefaults = "MetadataDefaults";

	internal const string XmlElementDefaultValue = "DefaultValue";

	internal const string XmlAttributeUrl = "href";

	internal const string XmlAttributeFieldName = "FieldName";

	internal const string MetadataDefaultsKey = "client_LocationBasedMetadataDefaults";

	internal const string SingleFolderXPathQuery = "/MetadataDefaults/a[@href='{0}']";

	internal const string SingleFieldXPathQuery = "/MetadataDefaults/a[@href='{0}']/DefaultValue[@FieldName='{1}']";

	internal const string SingleFieldAtFolderXPathQuery = "./DefaultValue[@FieldName='{0}']";

	internal const string DefaultsFileListProperty = "client_LocationBasedMetadataDefaults_file";

	private SPList currentList;

	private SPFile defaultsDataFile;

	private SPWeb currentWeb;

	private string listUrl;

	private bool dirtyXml;

	private bool emptyAtInit;

	private XmlDocument defaultsXmlDoc;

	private SPList CurrentList
	{
		get
		{
			if (currentList != null)
			{
				return currentList;
			}
			currentList = currentWeb.GetList(listUrl);
			return currentList;
		}
	}

	internal XmlDocument DefaultsXml
	{
		get
		{
			if (defaultsXmlDoc == null)
			{
				RefreshDataFile();
			}
			return defaultsXmlDoc;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataDefaults" /> object.</summary>
	/// <param name="list"></param>
	public MetadataDefaults(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_ListNull, CultureInfo.CurrentCulture));
		}
		currentList = list;
		listUrl = currentList.RootFolder.ServerRelativeUrl;
		currentWeb = list.ParentWeb;
		emptyAtInit = !DefaultsXml.DocumentElement.HasChildNodes;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataDefaults" /> object.</summary>
	/// <param name="listPath"></param>
	/// <param name="currentWeb"></param>
	public MetadataDefaults(string listPath, SPWeb currentWeb)
	{
		if (string.IsNullOrEmpty(listPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		listUrl = listPath;
		this.currentWeb = currentWeb;
	}

	/// <summary>Gets default metadata from the target folder.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.Pair" />
	/// .</returns>
	/// <param name="folder"></param>
	public Pair[] GetDefaultMetadata(SPFolder folder)
	{
		if (folder == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FolderNull, CultureInfo.CurrentCulture));
		}
		return GetDefaultMetadata(folder.ServerRelativeUrl);
	}

	private XmlNode SelectSingleFolderNode(string folderPath)
	{
		return DefaultsXml.DocumentElement.SelectSingleNode(string.Format(CultureInfo.InvariantCulture, "/MetadataDefaults/a[@href='{0}']", new object[1] { SPHttpUtility.UrlPathEncode(folderPath, allowHashParameter: false) }));
	}

	private XmlNode SelectSingleFieldDefaultNode(string folderPath, string fieldName)
	{
		return DefaultsXml.DocumentElement.SelectSingleNode(string.Format(CultureInfo.InvariantCulture, "/MetadataDefaults/a[@href='{0}']/DefaultValue[@FieldName='{1}']", new object[2]
		{
			SPHttpUtility.UrlPathEncode(folderPath, allowHashParameter: false),
			fieldName
		}));
	}

	/// <summary>Gets default metadata based on the path to the target folder.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Web.UI.Pair" />
	/// .</returns>
	/// <param name="folderPath"></param>
	public Pair[] GetDefaultMetadata(string folderPath)
	{
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		XmlNode xmlNode = SelectSingleFolderNode(folderPath);
		if (xmlNode == null)
		{
			return new Pair[0];
		}
		XmlNodeList childNodes = xmlNode.ChildNodes;
		Pair[] array = new Pair[childNodes.Count];
		int num = 0;
		for (int i = 0; i < childNodes.Count; i++)
		{
			XmlNode xmlNode2 = childNodes[i];
			XmlAttribute xmlAttribute = xmlNode2.Attributes["FieldName"];
			XmlNode firstChild = xmlNode2.FirstChild;
			if (xmlAttribute == null || firstChild == null)
			{
				ULS.SendTraceTag(1667381362u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Child node {0} of folder {1} has either no FieldName attribute or no value.", i, folderPath);
			}
			else
			{
				array[i] = new Pair(childNodes[i].Attributes["FieldName"].Value, childNodes[i].FirstChild.Value);
				num++;
			}
		}
		if (num < array.Length)
		{
			Array.Resize(ref array, num);
		}
		return array;
	}

	internal bool HasFieldDefaults(string folderPath)
	{
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentNullException("folderPath");
		}
		string text = folderPath;
		string value = listUrl.Substring(0, listUrl.LastIndexOf('/'));
		do
		{
			XmlNode xmlNode = SelectSingleFolderNode(text);
			if (xmlNode != null && xmlNode.ChildNodes.Count > 0)
			{
				return true;
			}
			text = text.Substring(0, text.LastIndexOf('/'));
		}
		while (!text.Equals(value));
		return false;
	}

	/// <summary>Gets the default value of a field based on the name of the target folder and a target field name.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="folder"></param>
	/// <param name="fieldName"></param>
	public string GetFieldDefault(SPFolder folder, string fieldName)
	{
		if (folder == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FolderNull, CultureInfo.CurrentCulture));
		}
		return GetFieldDefault(folder.ServerRelativeUrl, fieldName);
	}

	/// <summary>Gets the default value for a field based on the path to the target folder and the name of the target field.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	/// <param name="folderPath"></param>
	/// <param name="fieldName"></param>
	public string GetFieldDefault(string folderPath, string fieldName)
	{
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		if (string.IsNullOrEmpty(fieldName))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FieldNameInvalid, CultureInfo.CurrentCulture));
		}
		XmlNode xmlNode = SelectSingleFieldDefaultNode(folderPath, fieldName);
		if (xmlNode != null)
		{
			if (xmlNode.FirstChild == null)
			{
				throw new InvalidDataException();
			}
			return xmlNode.FirstChild.Value;
		}
		return null;
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folder"></param>
	/// <param name="fieldName"></param>
	public bool RemoveFieldDefault(SPFolder folder, string fieldName)
	{
		if (folder == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FolderNull, CultureInfo.CurrentCulture));
		}
		return RemoveFieldDefault(folder.ServerRelativeUrl, fieldName);
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folderPath"></param>
	/// <param name="fieldName"></param>
	public bool RemoveFieldDefault(string folderPath, string fieldName)
	{
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		if (string.IsNullOrEmpty(fieldName))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FieldNameInvalid, CultureInfo.CurrentCulture));
		}
		XmlNode xmlNode = SelectSingleFolderNode(folderPath);
		if (xmlNode == null)
		{
			return false;
		}
		XmlNode xmlNode2 = xmlNode.SelectSingleNode(string.Format(CultureInfo.InvariantCulture, "./DefaultValue[@FieldName='{0}']", new object[1] { fieldName }));
		if (xmlNode2 == null)
		{
			return false;
		}
		xmlNode.RemoveChild(xmlNode2);
		if (!xmlNode.HasChildNodes)
		{
			DefaultsXml.DocumentElement.RemoveChild(xmlNode);
		}
		dirtyXml = true;
		return true;
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folder"></param>
	public bool RemoveAllFieldDefaults(SPFolder folder)
	{
		if (folder == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FolderNull, CultureInfo.CurrentCulture));
		}
		return RemoveAllFieldDefaults(folder.ServerRelativeUrl);
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folderPath"></param>
	public bool RemoveAllFieldDefaults(string folderPath)
	{
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		XmlNode xmlNode = SelectSingleFolderNode(folderPath);
		if (xmlNode == null)
		{
			return false;
		}
		DefaultsXml.DocumentElement.RemoveChild(xmlNode);
		dirtyXml = true;
		return true;
	}

	public void RemoveAllDefaults()
	{
		DefaultsXml.DocumentElement.RemoveAll();
		dirtyXml = true;
	}

	/// <summary>Sets the default value for a field based on the name of the target folder, the name of the target field, and a value provided by the user.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folder"></param>
	/// <param name="fieldName"></param>
	/// <param name="value"></param>
	public bool SetFieldDefault(SPFolder folder, string fieldName, string value)
	{
		if (folder == null)
		{
			throw new ArgumentNullException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_ListNull, CultureInfo.CurrentCulture));
		}
		return SetFieldDefault(folder.ServerRelativeUrl, fieldName, value);
	}

	/// <summary>Sets the default field value based on the path to the target folder, the name of the target field, and a value provided by the user.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="folderPath"></param>
	/// <param name="fieldName"></param>
	/// <param name="value"></param>
	public bool SetFieldDefault(string folderPath, string fieldName, string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_NoValue, CultureInfo.CurrentCulture));
		}
		if (string.IsNullOrEmpty(folderPath))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_URLInvalid, CultureInfo.CurrentCulture));
		}
		if (string.IsNullOrEmpty(fieldName))
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_FieldNameInvalid, CultureInfo.CurrentCulture));
		}
		XmlNode xmlNode = SelectSingleFolderNode(folderPath);
		if (xmlNode == null)
		{
			xmlNode = DefaultsXml.CreateNode("element", "a", string.Empty);
			XmlAttribute xmlAttribute = DefaultsXml.CreateAttribute("href");
			xmlAttribute.Value = SPHttpUtility.UrlPathEncode(folderPath.ToString(), allowHashParameter: false);
			xmlNode.Attributes.Append(xmlAttribute);
			DefaultsXml.DocumentElement.AppendChild(xmlNode);
		}
		XmlNode xmlNode2 = xmlNode.SelectSingleNode(string.Format(CultureInfo.InvariantCulture, "./DefaultValue[@FieldName='{0}']", new object[1] { fieldName }));
		if (xmlNode2 != null)
		{
			xmlNode2.FirstChild.Value = value;
			dirtyXml = true;
			return true;
		}
		if (CurrentList.Fields.GetFieldByInternalName(fieldName) == null)
		{
			return false;
		}
		XmlElement newChild = DefaultsXml.CreateElement("DefaultValue");
		XmlText newChild2 = DefaultsXml.CreateTextNode(value);
		XmlAttribute xmlAttribute2 = DefaultsXml.CreateAttribute("FieldName");
		xmlAttribute2.Value = fieldName;
		xmlNode.AppendChild(newChild);
		xmlNode.LastChild.AppendChild(newChild2);
		xmlNode.LastChild.Attributes.Append(xmlAttribute2);
		dirtyXml = true;
		return true;
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	/// <param name="item"></param>
	public bool ApplyDefaults(SPListItem item)
	{
		return ApplyDefaults(item, null);
	}

	internal bool ApplyDefaults(SPListItem item, SPFieldCollection fields)
	{
		if (item == null || item.Url == null)
		{
			return false;
		}
		SPFolder folder = currentWeb.GetFolder(SPUtility.GetUrlDirectory(item.Url));
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		string text = folder.ServerRelativeUrl;
		string value = listUrl.Substring(0, listUrl.LastIndexOf('/'));
		do
		{
			Pair[] defaultMetadata = GetDefaultMetadata(text);
			Pair[] array = defaultMetadata;
			foreach (Pair pair in array)
			{
				if (!dictionary.ContainsKey(pair.First.ToString()))
				{
					dictionary.Add(pair.First.ToString(), (string)pair.Second);
				}
			}
			text = text.Substring(0, text.LastIndexOf('/'));
		}
		while (!text.Equals(value));
		if (fields == null)
		{
			fields = CurrentList.Fields;
		}
		foreach (KeyValuePair<string, string> item2 in dictionary)
		{
			try
			{
				string key = item2.Key;
				SPField fieldByInternalName = fields.GetFieldByInternalName(key);
				Guid id = fieldByInternalName.Id;
				object itemValue = item[id];
				object defaultValueTyped = fieldByInternalName.DefaultValueTyped;
				if (IsItemValueNull(itemValue, fieldByInternalName) || (defaultValueTyped != null && IsValueEqualToListDefault(itemValue, defaultValueTyped, fieldByInternalName)))
				{
					CommonUtility.SetFieldValueOnItem(item, fieldByInternalName, item2.Value);
				}
			}
			catch
			{
				ULS.SendTraceTag(1731277420u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Medium, "Exception encountered when trying to apply default value \"{0}\" from location {1} on field \"{2}\"", item2.Value, item.Url, item2.Key);
			}
		}
		return dictionary.Count > 0;
	}

	/// <summary>Updates the list of metadata defaults associated with the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataDefaults" /> type.</summary>
	public void Update()
	{
		if (!dirtyXml)
		{
			return;
		}
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		byte[] bytes = uTF8Encoding.GetBytes(DefaultsXml.OuterXml);
		if (defaultsDataFile == null)
		{
			if (!SPFolderHierarchy.TryGetFolderByUrl(CurrentList.ParentWeb, SPUrlUtility.CombineUrl(listUrl, "Forms"), fCheckIfExists: true, out var folder))
			{
				throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataDefaults_NoFormsFolder, CultureInfo.CurrentCulture));
			}
			defaultsDataFile = folder.Files.Add("client_LocationBasedDefaults.html", bytes);
		}
		else
		{
			defaultsDataFile.SaveBinary(bytes);
		}
		if (DefaultsXml.DocumentElement.HasChildNodes)
		{
			if (emptyAtInit)
			{
				CommonUtility.AddEventHandler(CurrentList, "LocationBasedMetadataDefaultsReceiver ItemAdded", typeof(LocationBasedMetadataDefaultsReceiver), SPEventReceiverType.ItemAdded, 1000, SPEventReceiverSynchronization.Synchronous);
				CurrentList.RootFolder.Properties["client_LocationBasedMetadataDefaults_file"] = defaultsDataFile.ServerRelativeUrl;
				CurrentList.RootFolder.Update();
			}
		}
		else if (!emptyAtInit)
		{
			CommonUtility.RemoveEventHandler(CurrentList, "LocationBasedMetadataDefaultsReceiver ItemAdded", SPEventReceiverType.ItemAdded);
			CurrentList.RootFolder.Properties.Remove("client_LocationBasedMetadataDefaults_file");
			CurrentList.RootFolder.Update();
		}
	}

	private void RefreshDataFile()
	{
		defaultsDataFile = currentWeb.GetFile(SPUrlUtility.CombineUrl(listUrl, "Forms/client_LocationBasedDefaults.html"));
		if (defaultsDataFile != null && defaultsDataFile.Exists)
		{
			UTF8Encoding uTF8Encoding = new UTF8Encoding();
			string text = uTF8Encoding.GetString(defaultsDataFile.OpenBinary());
			defaultsXmlDoc = new XmlDocument();
			try
			{
				CommonUtility.LoadXmlString(defaultsXmlDoc, text);
			}
			catch (XmlException)
			{
				Match match = Regex.Match(text, "< *?MetadataDefaults ?>.*?</ *?MetadataDefaults *?>", RegexOptions.Singleline);
				if (!match.Success)
				{
					match = Regex.Match(text, "< *?MetadataDefaults *?/>", RegexOptions.Singleline);
				}
				if (match.Success)
				{
					CommonUtility.LoadXmlString(defaultsXmlDoc, match.ToString());
				}
			}
		}
		if (defaultsXmlDoc == null)
		{
			defaultsXmlDoc = new XmlDocument();
			CommonUtility.LoadXmlString(defaultsXmlDoc, "<MetadataDefaults />");
		}
	}

	private static bool IsValueEqualToListDefault(object itemValue, object listDefault, SPField field)
	{
		switch (field.TypeAsString)
		{
		case "MultiChoice":
			return field.GetFieldValue(itemValue.ToString()).ToString().Equals(field.GetFieldValue(listDefault.ToString()).ToString(), StringComparison.Ordinal);
		case "TaxonomyFieldType":
		case "TaxonomyFieldTypeMulti":
			return itemValue.ToString().Equals(listDefault.ToString().ToString(), StringComparison.OrdinalIgnoreCase);
		default:
			return itemValue.ToString().Equals(listDefault.ToString().ToString(), StringComparison.Ordinal);
		}
	}

	private static bool IsItemValueNull(object itemValue, SPField field)
	{
		if (itemValue == null)
		{
			return true;
		}
		if (field.TypeAsString == "TaxonomyFieldTypeMulti")
		{
			return ((TaxonomyFieldValueCollection)itemValue).Count <= 0;
		}
		return false;
	}
}
