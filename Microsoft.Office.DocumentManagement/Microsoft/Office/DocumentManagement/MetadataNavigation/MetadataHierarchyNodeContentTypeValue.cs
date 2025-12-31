using System;
using System.Globalization;
using System.Web.UI;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.MetadataNavigation;

internal class MetadataHierarchyNodeContentTypeValue : MetadataHierarchyNode, IHierarchyData, ISPHierarchyData
{
	private SPContentTypeId contentTypeIdValue;

	public override object UniqueNodeId => contentTypeIdValue.ToString();

	public override bool HasChildren => false;

	protected override string AdditionalQueryString => AppendChildQueryStringSegment(string.Format(CultureInfo.CurrentCulture, "TreeField={0}&TreeValue={1}", new object[2]
	{
		SPHttpUtility.UrlKeyValueEncode(myhierarchy.FieldTitle),
		SPHttpUtility.UrlKeyValueEncode(contentTypeIdValue.ToString())
	}));

	internal MetadataHierarchyNodeContentTypeValue()
	{
	}

	internal MetadataHierarchyNodeContentTypeValue(Guid webId, Guid listId, MetadataNavigationHierarchy hierarchy, SPContentTypeId contentTypeId, string contentTypeTitle)
	{
		parentNode = null;
		myhierarchy = hierarchy;
		mylocalds = null;
		contentTypeIdValue = contentTypeId;
		mylocalname = contentTypeTitle;
		mylocaltype = "ContentTypeNode";
		mylocallistId = listId;
		mylocalwebId = webId;
		mylocalpath = string.Concat("30:", mylocaltype, ":", mylocalwebId, ":", mylocallistId, ":", hierarchy.FieldId, ":", contentTypeIdValue.ToString());
		mylocalchildren = new MetadataHierarchyNodes();
	}
}
