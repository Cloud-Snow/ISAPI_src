using System.Collections.Generic;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.Upgrade;

internal class ContentTypeRelationships
{
	private class Node
	{
		private SPContentType contentType;

		private List<SPContentType> children;

		public List<SPContentType> Children => children;

		public SPContentType ContentType => contentType;

		public Node(SPContentType contentType)
		{
			this.contentType = contentType;
			children = new List<SPContentType>();
		}

		public void AddChild(SPContentType child)
		{
			children.Add(child);
		}
	}

	private Dictionary<SPContentTypeId, Node> contentTypesDict;

	public ContentTypeRelationships(SPContentTypeCollection contentTypes)
	{
		contentTypesDict = new Dictionary<SPContentTypeId, Node>(contentTypes.Count);
		foreach (SPContentType contentType in contentTypes)
		{
			contentTypesDict.Add(contentType.Id, new Node(contentType));
		}
		foreach (SPContentType contentType2 in contentTypes)
		{
			SPContentType parent = contentType2.Parent;
			if (parent != null)
			{
				Node node = contentTypesDict[parent.Id];
				node.AddChild(contentType2);
			}
		}
	}

	public List<SPContentType> GetDirectDerivedTypes(SPContentTypeId contentTypeId)
	{
		return contentTypesDict[contentTypeId].Children;
	}

	public List<SPContentType> GetAllDerivedTypes(SPContentTypeId contentTypeId)
	{
		List<SPContentType> directDerivedTypes = GetDirectDerivedTypes(contentTypeId);
		List<SPContentType> list = new List<SPContentType>();
		list.AddRange(directDerivedTypes);
		foreach (SPContentType item in directDerivedTypes)
		{
			list.AddRange(GetDirectDerivedTypes(item.Id));
		}
		return list;
	}

	internal void Print()
	{
		foreach (KeyValuePair<SPContentTypeId, Node> item in contentTypesDict)
		{
			Node value = item.Value;
			ULS.SendTraceTag(913846389u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentType: {0} id = {1}", value.ContentType.Name, value.ContentType.Id.ToString());
			foreach (SPContentType child in value.Children)
			{
				value = item.Value;
				ULS.SendTraceTag(913846390u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "\t\tContentType: {0} id = {1}", child.Name, child.Id.ToString());
			}
		}
	}
}
