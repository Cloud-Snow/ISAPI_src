using System.Globalization;
using System.Xml;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

/// <summary>Represents a hierarchy of <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationItem" /> objects.</summary>
public sealed class MetadataNavigationHierarchy : MetadataNavigationItem
{
	private SupportedFieldsLookup supportedFields;

	internal override SupportedFieldsLookup SupportedFields
	{
		get
		{
			if (supportedFields == null)
			{
				supportedFields = GetSupportedFieldsLookup();
			}
			return supportedFields;
		}
	}

	/// <summary>Represents whether the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" />object is a hierarchy of <see cref="T:Microsoft.SharePoint.SPFolder" /> objects.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool IsFolderHierarchy => base.FieldId == MetadataNavigationItem.SpecialFieldIdFolder;

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigation.Hierarchy" /> object.</summary>
	public MetadataNavigationHierarchy()
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" /> object.</summary>
	/// <param name="hierarchyField"></param>
	public MetadataNavigationHierarchy(SPField hierarchyField)
		: base(hierarchyField)
	{
	}

	internal MetadataNavigationHierarchy(XmlNode xmlNode)
		: base(xmlNode)
	{
	}

	internal static SupportedFieldsLookup GetSupportedFieldsLookup()
	{
		SupportedFieldsLookup supportedFieldsLookup = new SupportedFieldsLookup();
		supportedFieldsLookup.Add(SPFieldType.Choice);
		supportedFieldsLookup.Add(MetadataNavigationItem.SpecialFieldIdContentType);
		supportedFieldsLookup.Add(MetadataNavigationItem.SpecialFieldIdFolder);
		supportedFieldsLookup.Add("TaxonomyFieldType");
		supportedFieldsLookup.Add("TaxonomyFieldTypeMulti");
		supportedFieldsLookup.SupportsKeywordFields = false;
		return supportedFieldsLookup;
	}

	/// <summary>Creates a hierarchy of folders for the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" /> objects.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" />
	/// .</returns>
	public static MetadataNavigationHierarchy CreateFolderHierarchy()
	{
		MetadataNavigationHierarchy metadataNavigationHierarchy = new MetadataNavigationHierarchy();
		metadataNavigationHierarchy.InitializeForFolder();
		return metadataNavigationHierarchy;
	}

	/// <summary>Creates a hierarchy of <see cref="T:Microsoft.SharePoint.SPContentType" /> objects for the current <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" /> object.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationHierarchy" />
	/// .</returns>
	public static MetadataNavigationHierarchy CreateContentTypeHierarchy()
	{
		MetadataNavigationHierarchy metadataNavigationHierarchy = new MetadataNavigationHierarchy();
		metadataNavigationHierarchy.InitializeForContentType(string.Empty);
		return metadataNavigationHierarchy;
	}

	internal override void WriteStorageXml(XmlWriter xmlWriter)
	{
		if (IsFolderHierarchy)
		{
			xmlWriter.WriteStartElement("FolderHierarchy");
			xmlWriter.WriteAttributeString("HideFoldersNode", base.IsHiddenFoldersNode.ToString(CultureInfo.InvariantCulture));
			WriteViewsXml(xmlWriter);
			xmlWriter.WriteEndElement();
		}
		else
		{
			base.WriteStorageXml(xmlWriter);
		}
	}
}
