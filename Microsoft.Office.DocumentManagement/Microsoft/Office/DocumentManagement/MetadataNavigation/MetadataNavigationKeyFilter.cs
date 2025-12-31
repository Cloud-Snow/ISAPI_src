using System.Xml;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

/// <summary>Represents a key filter in metadata navigation and filtering.</summary>
public sealed class MetadataNavigationKeyFilter : MetadataNavigationItem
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

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationKeyFilter" /> object.</summary>
	public MetadataNavigationKeyFilter()
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationKeyFilter" /> object.</summary>
	/// <param name="hierarchyField"></param>
	public MetadataNavigationKeyFilter(SPField hierarchyField)
		: base(hierarchyField)
	{
	}

	internal MetadataNavigationKeyFilter(XmlNode xmlNode)
		: base(xmlNode)
	{
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.DocumentManagement.MetadataNavigation.MetadataNavigationKeyFilter" />
	/// .</returns>
	public static MetadataNavigationKeyFilter CreateContentTypeKeyFilter()
	{
		MetadataNavigationKeyFilter metadataNavigationKeyFilter = new MetadataNavigationKeyFilter();
		metadataNavigationKeyFilter.InitializeForContentType(string.Empty);
		return metadataNavigationKeyFilter;
	}

	internal static SupportedFieldsLookup GetSupportedFieldsLookup()
	{
		SupportedFieldsLookup supportedFieldsLookup = new SupportedFieldsLookup();
		supportedFieldsLookup.Add(SPFieldType.Choice);
		supportedFieldsLookup.Add(SPFieldType.MultiChoice);
		supportedFieldsLookup.Add(SPFieldType.User);
		supportedFieldsLookup.Add(SPFieldType.Currency);
		supportedFieldsLookup.Add(SPFieldType.Number);
		supportedFieldsLookup.Add(SPFieldType.Integer);
		supportedFieldsLookup.Add(SPFieldType.DateTime);
		supportedFieldsLookup.Add(SPFieldType.Boolean);
		supportedFieldsLookup.Add(MetadataNavigationItem.SpecialFieldIdContentType);
		supportedFieldsLookup.Add("TaxonomyFieldType");
		supportedFieldsLookup.Add("TaxonomyFieldTypeMulti");
		supportedFieldsLookup.SupportsKeywordFields = true;
		return supportedFieldsLookup;
	}

	internal static SupportedFieldsLookup GetSingleIndexedFieldsLookup()
	{
		SupportedFieldsLookup supportedFieldsLookup = new SupportedFieldsLookup();
		supportedFieldsLookup.Add(SPFieldType.User);
		supportedFieldsLookup.Add(SPFieldType.Currency);
		supportedFieldsLookup.Add(SPFieldType.Number);
		supportedFieldsLookup.Add(SPFieldType.Integer);
		supportedFieldsLookup.Add(SPFieldType.DateTime);
		supportedFieldsLookup.Add("TaxonomyFieldType");
		supportedFieldsLookup.Add("TaxonomyFieldTypeMulti");
		supportedFieldsLookup.SupportsKeywordFields = true;
		return supportedFieldsLookup;
	}
}
