using System;
using System.Globalization;
using System.Xml;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

/// <summary>Represents an item that is associated with a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" /> object.</summary>
public abstract class MetadataNavigationItem
{
	internal const string SpecialTreeFieldFolders = "Folders";

	internal const string SpecialTypeNameTaxonomyField = "TaxonomyFieldType";

	internal const string SpecialTypeNameTaxonomyFieldMulti = "TaxonomyFieldTypeMulti";

	internal const string SpecialTypeNameUserMulti = "UserMulti";

	internal const string XmlElementNameFolderHierarchy = "FolderHierarchy";

	internal const string XmlElementNameViewSettings = "ViewSettings";

	internal const string XmlElementNameView = "View";

	internal const string XmlElementNameMetadataField = "MetadataField";

	internal const string XmlAttributeNameFieldId = "FieldID";

	internal const string XmlAttributeNameFieldType = "FieldType";

	internal const string XmlAttributeNameCachedName = "CachedName";

	internal const string XmlAttributeNameCachedUrl = "CachedUrl";

	internal const string XmlAttributeNameViewId = "ViewId";

	internal const string XmlAttributeNameCachedDisplayName = "CachedDisplayName";

	internal const string XmlAttributeNameViewIndex = "Index";

	internal const string XmlAttributeNameDefaultViewId = "DefaultViewId";

	internal const string XmlAttributeNameUniqueNodeId = "UniqueNodeId";

	internal const string XmlAttributeNameFolderId = "FolderId";

	internal const string XmlAttributeNameHideFoldersNode = "HideFoldersNode";

	internal static readonly SPFieldType SpecialTypeContentType = SPFieldType.ContentTypeId;

	internal static readonly SPFieldType SpecialTypeFolder = SPFieldType.Guid;

	internal static readonly Guid SpecialFieldIdFolder = SPBuiltInFieldId.ParentFolderId;

	internal static readonly Guid SpecialFieldIdContentType = SPBuiltInFieldId.ContentTypeId;

	private XmlNode dataXmlNode;

	internal ViewSettingsCollection configuredViews;

	private Guid fieldId;

	private SPFieldType fieldType;

	private string fieldTypeAsString;

	private string fieldTitle = string.Empty;

	private string fieldDisplayName = string.Empty;

	internal ViewSettingsCollection ConfiguredViews => configuredViews;

	internal abstract SupportedFieldsLookup SupportedFields { get; }

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsContentTypeField => FieldId == SpecialFieldIdContentType;

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsTaxonomyField
	{
		get
		{
			if (!string.Equals("TaxonomyFieldType", FieldTypeAsString))
			{
				return string.Equals("TaxonomyFieldTypeMulti", FieldTypeAsString);
			}
			return true;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsMultiValueLookup => IsMultiValueLookupFieldTypeString(FieldTypeAsString);

	/// <summary>The identification number of this field.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Guid" />
	/// .</returns>
	public Guid FieldId => fieldId;

	/// <summary>The <see cref="T:Microsoft.SharePoint.SPFieldType" /> associated with the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationItem" /> object.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPFieldType" />
	/// .</returns>
	public SPFieldType FieldType => fieldType;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string FieldTypeAsString => fieldTypeAsString;

	/// <summary>The title of the current field that labels the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationItem" /> object.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string FieldTitle => fieldTitle;

	/// <summary>The field display name.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string FieldDisplayName
	{
		get
		{
			if (!string.IsNullOrEmpty(fieldDisplayName))
			{
				return fieldDisplayName;
			}
			return FieldTitle;
		}
	}

	internal bool IsSupportedType => SupportedFields.IsSupported(this);

	internal bool IsHiddenFoldersNode { get; set; }

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationItem" /> object.</summary>
	public MetadataNavigationItem()
	{
	}

	internal MetadataNavigationItem(XmlNode xmlNode)
	{
		CommonUtilities.ConfirmNotNull(xmlNode, "xmlNode");
		PopulateFromXmlNode(xmlNode);
	}

	internal virtual void EnsureXmlNode(XmlNode parentNode, XmlDocument parentDocument)
	{
		parentNode.AppendChild(dataXmlNode);
	}

	internal void PopulateFromXmlNode(XmlNode xmlNodeData)
	{
		dataXmlNode = xmlNodeData;
		if ("MetadataField" == dataXmlNode.Name)
		{
			fieldId = new Guid(dataXmlNode.Attributes["FieldID"].Value);
			fieldTitle = dataXmlNode.Attributes["CachedName"].Value;
			fieldDisplayName = dataXmlNode.Attributes["CachedDisplayName"].Value;
			fieldTypeAsString = dataXmlNode.Attributes["FieldType"].Value;
			fieldType = GetFieldType(fieldTypeAsString);
		}
		else if ("FolderHierarchy" == dataXmlNode.Name)
		{
			InitializeForFolder();
			if (dataXmlNode.Attributes["CachedDisplayName"] != null && string.IsNullOrEmpty(dataXmlNode.Attributes["CachedDisplayName"].Value))
			{
				fieldDisplayName = dataXmlNode.Attributes["CachedDisplayName"].Value;
			}
			XmlAttribute xmlAttribute = dataXmlNode.Attributes["HideFoldersNode"];
			bool result = false;
			if (xmlAttribute == null || !bool.TryParse(xmlAttribute.Value, out result))
			{
				IsHiddenFoldersNode = false;
			}
			else
			{
				IsHiddenFoldersNode = result;
			}
		}
		configuredViews = ReadViewsXmlStatic(this, dataXmlNode);
	}

	internal static bool IsMultiValueLookupFieldTypeString(string fieldTypeAsString)
	{
		if (!string.Equals("UserMulti", fieldTypeAsString))
		{
			return string.Equals("TaxonomyFieldTypeMulti", fieldTypeAsString);
		}
		return true;
	}

	internal void VerifyIsSupportedType()
	{
		if (!IsSupportedType)
		{
			string message = string.Format(CultureInfo.CurrentUICulture, DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataNav_FieldTypeNotSupportedError, CultureInfo.CurrentUICulture), new object[3]
			{
				GetType().Name,
				FieldTypeAsString,
				FieldId.ToString()
			});
			throw new NotSupportedException(message);
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationItem" /> object.</summary>
	/// <param name="metaDataField"></param>
	protected MetadataNavigationItem(SPField metaDataField)
	{
		CommonUtilities.ConfirmNotNull(metaDataField, "metaDataField");
		if (SpecialFieldIdFolder == metaDataField.Id)
		{
			InitializeForFolder();
		}
		else
		{
			InitializeFromSPField(metaDataField);
		}
	}

	internal void InitializeForContentType(string displayName)
	{
		fieldId = SpecialFieldIdContentType;
		fieldTitle = SPFieldType.ContentTypeId.ToString();
		fieldDisplayName = displayName;
		fieldTypeAsString = Enum.GetName(typeof(SPFieldType), SPFieldType.ContentTypeId);
		fieldType = SPFieldType.ContentTypeId;
	}

	internal void InitializeForFolder()
	{
		fieldId = SpecialFieldIdFolder;
		fieldTitle = "Folders";
		fieldDisplayName = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.MetadataNav_FoldersTreeLabel, CultureInfo.CurrentUICulture);
		fieldTypeAsString = Enum.GetName(typeof(SPFieldType), SPFieldType.Guid);
		fieldType = SPFieldType.Guid;
	}

	internal void InitializeFromSPField(SPField metaDataField)
	{
		CommonUtilities.ConfirmNotNull(metaDataField, "metaDataField");
		if (SPBuiltInFieldId.ContentTypeId == metaDataField.Id)
		{
			SPField sPField = metaDataField.ParentList.Fields[SPBuiltInFieldId.ContentType];
			InitializeForContentType(sPField.Title);
			return;
		}
		if (SpecialFieldIdFolder == metaDataField.Id)
		{
			InitializeForFolder();
			return;
		}
		fieldType = metaDataField.Type;
		fieldId = metaDataField.Id;
		fieldTypeAsString = metaDataField.TypeAsString;
		fieldTitle = metaDataField.InternalName;
		fieldDisplayName = metaDataField.Title;
		if (metaDataField is TaxonomyField { IsKeyword: not false })
		{
			fieldDisplayName = DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.KeyFiltersKeywordsCatchAll_AllTags, CultureInfo.CurrentUICulture);
		}
	}

	internal static SPFieldType GetFieldType(string typeString)
	{
		if (string.IsNullOrEmpty(typeString))
		{
			return SPFieldType.Invalid;
		}
		if (string.Equals("UserMulti", typeString))
		{
			return SPFieldType.User;
		}
		if (string.Equals("TaxonomyFieldType", typeString))
		{
			return SPFieldType.Invalid;
		}
		if (string.Equals("TaxonomyFieldTypeMulti", typeString))
		{
			return SPFieldType.Invalid;
		}
		try
		{
			return (SPFieldType)Enum.Parse(typeof(SPFieldType), typeString, ignoreCase: true);
		}
		catch (ArgumentException)
		{
			return SPFieldType.Invalid;
		}
	}

	internal SPField TryGetFieldObject(SPWeb web, Guid listId)
	{
		SPList list = null;
		if (CommonUtilities.TryGetListByID(web, listId, attemptCleanup: false, out list))
		{
			return TryGetFieldObject(list.Fields);
		}
		return null;
	}

	internal SPField TryGetFieldObject(SPFieldCollection sourceFieldCollection)
	{
		return CommonUtilities.TryGetField(sourceFieldCollection, fieldId);
	}

	internal static void WriteViewsXmlStatic(ViewSettingsCollection configuredViews, XmlWriter xmlWriter)
	{
		if (configuredViews == null)
		{
			return;
		}
		foreach (NodeViewSettings configuredView in configuredViews)
		{
			if (configuredView.Count != 0)
			{
				xmlWriter.WriteStartElement("ViewSettings");
				xmlWriter.WriteAttributeString("UniqueNodeId", configuredView.UniqueNodeId);
				if (configuredView.FolderId != 0)
				{
					xmlWriter.WriteAttributeString("FolderId", configuredView.FolderId.ToString(CultureInfo.InvariantCulture));
				}
				MetadataNavigationSettings.WriteStorageXml(configuredView, xmlWriter);
				xmlWriter.WriteEndElement();
			}
		}
	}

	internal static ViewSettingsCollection ReadViewsXmlStatic(MetadataNavigationItem mni, XmlNode node)
	{
		string xpath = "ViewSettings";
		ViewSettingsCollection viewSettingsCollection = new ViewSettingsCollection(mni);
		XmlNodeList xmlNodeList = node.SelectNodes(xpath);
		if (xmlNodeList != null)
		{
			foreach (XmlNode item in xmlNodeList)
			{
				XmlAttributeCollection attributes = item.Attributes;
				int result = 0;
				XmlAttribute xmlAttribute = attributes["FolderId"];
				if (xmlAttribute != null)
				{
					int.TryParse(xmlAttribute.Value, out result);
				}
				XmlAttribute xmlAttribute2 = attributes["UniqueNodeId"];
				if (xmlAttribute2 == null)
				{
					continue;
				}
				NodeViewSettings nodeViewSettings = new NodeViewSettings(viewSettingsCollection, xmlAttribute2.Value, result);
				foreach (XmlNode childNode in item.ChildNodes)
				{
					try
					{
						nodeViewSettings.Add(new ConfiguredView(childNode));
					}
					catch (ArgumentOutOfRangeException)
					{
					}
				}
				viewSettingsCollection.Add(nodeViewSettings);
			}
		}
		return viewSettingsCollection;
	}

	internal void WriteViewsXml(XmlWriter xmlWriter)
	{
		WriteViewsXmlStatic(ConfiguredViews, xmlWriter);
	}

	internal virtual void WriteStorageXml(XmlWriter xmlWriter)
	{
		xmlWriter.WriteStartElement("MetadataField");
		xmlWriter.WriteAttributeString("FieldID", FieldId.ToString(null, CultureInfo.InvariantCulture));
		xmlWriter.WriteAttributeString("FieldType", FieldTypeAsString);
		xmlWriter.WriteAttributeString("CachedName", FieldTitle);
		xmlWriter.WriteAttributeString("CachedDisplayName", FieldDisplayName);
		WriteViewsXml(xmlWriter);
		xmlWriter.WriteEndElement();
	}

	internal bool TryUpdateToMatchFieldObject(SPFieldCollection fields)
	{
		if (SpecialFieldIdFolder == FieldId || SpecialFieldIdContentType == FieldId)
		{
			return false;
		}
		SPField sPField = TryGetFieldObject(fields);
		if (sPField != null)
		{
			UpdateToMatchSPField(sPField);
			return true;
		}
		return false;
	}

	internal void UpdateToMatchSPField(SPField matchingField)
	{
		InitializeFromSPField(matchingField);
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string ToString()
	{
		return FieldTitle;
	}
}
