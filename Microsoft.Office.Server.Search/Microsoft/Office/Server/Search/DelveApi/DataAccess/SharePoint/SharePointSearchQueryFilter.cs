using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes;
using Microsoft.Office.Server.Search.DelveApi.Utils;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint;

internal sealed class SharePointSearchQueryFilter
{
	private const string FailingFilter = "Size:int(-1)";

	private const bool UseFql = true;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration flightConfiguration;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform platform;

	public SharePointSearchQueryFilter(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.FlightConfiguration flightConfiguration, Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform platform)
	{
		this.flightConfiguration = flightConfiguration;
		this.platform = platform;
	}

	public string GetFilter(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes = null, bool isGraphQuery = false)
	{
		StringBuilder stringBuilder = new StringBuilder("and(not(HideFromDelve:true), not(OnHold:true)");
		if (platform.IsWebClient() && flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebFallbackCards))
		{
			if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebContentTypeFilter) && excludedItemTypes != null && excludedItemTypes.Contains(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Unknown))
			{
				string text = CreateItemTypeInclusionFilter(excludedItemTypes, isGraphQuery);
				stringBuilder.AppendFormat(", {0}", text);
				if (!text.Equals("Size:int(-1)"))
				{
					string text2 = CreateItemTypeExclusionFilter(excludedItemTypes, isGraphQuery);
					if (!string.IsNullOrWhiteSpace(text2))
					{
						stringBuilder.AppendFormat(", not({0})", text2);
					}
				}
			}
			else
			{
				stringBuilder.Append(", not(Title:or(OneNote_DeletedPages, OneNote_RecycleBin)), not(ContentClass:or(STS_ListItem_Categories*, STS_ListItem_852*, STS_List_DocumentLibrary*, STS_ListItem_GenericList*, STS_ListItem_544*, STS_ListItem_Tasks*, STS_Document*, STS_Site*)), not(SecondaryFileExtension:onetoc2), not(IsOneNotePage:true), not(IsInRecycleBin:true), not(ContentType:Folder), not(FileExtension:url)");
				if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebContentTypeFilter) && excludedItemTypes != null && excludedItemTypes.Any())
				{
					string text3 = CreateItemTypeExclusionFilter(excludedItemTypes, isGraphQuery);
					if (!string.IsNullOrWhiteSpace(text3))
					{
						stringBuilder.AppendFormat(", not({0})", text3);
					}
				}
			}
			if (platform == Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.DelveWebTNarrow || !flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebVideoCards))
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, ", not(ContentTypeId:{0}*)", new object[1] { "0x010100F3754F12A9B6490D9622A01FE9D8F012" });
			}
			if (!flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebStoryCards))
			{
				stringBuilder.AppendFormat(CultureInfo.InvariantCulture, ", not(ContentTypeId:{0}*)", new object[1] { "0x010100DA3A7E6E3DB34DFF8FDEDE1F4EBAF95D" });
			}
			if (!flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebExternalContent))
			{
				stringBuilder.Append(", not(ContentClass:ExternalLink*)");
			}
		}
		else
		{
			string text4 = "FileExtension:or(doc, docx, ppt, pptx, xls, xlsx, pdf)";
			string text5 = string.Empty;
			string text6 = string.Empty;
			string text7 = string.Empty;
			if (platform.IsWebClient())
			{
				if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebStoryCards))
				{
					text5 = string.Format(CultureInfo.InvariantCulture, ", ContentTypeId:{0}*", new object[1] { "0x010100DA3A7E6E3DB34DFF8FDEDE1F4EBAF95D" });
				}
				if (platform != Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.DelveWebTNarrow && flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebVideoCards))
				{
					text6 = string.Format(CultureInfo.InvariantCulture, ", ContentTypeId:{0}*", new object[1] { "0x010100F3754F12A9B6490D9622A01FE9D8F012" });
				}
				if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebExternalContent))
				{
					text7 = ", contentclass:ExternalLink*";
				}
			}
			if (!string.IsNullOrEmpty(text5) || !string.IsNullOrEmpty(text6) || !string.IsNullOrEmpty(text7))
			{
				stringBuilder.AppendFormat(", or({0}{1}{2}{3})", text4, text5, text6, text7);
			}
			else
			{
				stringBuilder.AppendFormat(", {0}", text4);
			}
		}
		stringBuilder.Append(")");
		return stringBuilder.ToString();
	}

	private string CreateItemTypeInclusionFilter(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes, bool isGraphQuery)
	{
		IEnumerable<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> enumerable = Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GetAllItemTypes();
		if (excludedItemTypes != null)
		{
			enumerable = enumerable.Except(excludedItemTypes);
		}
		string text = CreateItemTypeFilter(enumerable.ToList(), isGraphQuery);
		if (string.IsNullOrEmpty(text))
		{
			text = "Size:int(-1)";
		}
		return text;
	}

	private string CreateItemTypeExclusionFilter(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> excludedItemTypes, bool isGraphQuery)
	{
		return CreateItemTypeFilter(excludedItemTypes, isGraphQuery);
	}

	private string CreateItemTypeFilter(IList<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> itemTypes, bool isGraphQuery)
	{
		List<Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType> list = itemTypes.Distinct().ToList();
		List<string> list2 = new List<string>();
		List<string> list3 = new List<string>();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType item in list)
		{
			if (!isGraphQuery || (isGraphQuery && Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GraphSupportedFileTypes.Contains(item)))
			{
				list2.AddRange(Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GetContentClassesForItemType(item));
				list3.AddRange(Microsoft.Office.Server.Search.DelveApi.Utils.ContentItemTypeHelper.GetFileExtensionsForItemType(item));
			}
		}
		IList<string> list4 = new List<string>();
		if (list2.Any())
		{
			string text = (text = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateQueryTextForManagedProperty("ContentClass", list2, "or", useFql: true));
			if (!string.IsNullOrEmpty(text))
			{
				list4.Add(text);
			}
		}
		if (list3.Any())
		{
			string text2 = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateQueryTextForManagedProperty("FileExtension", list3, "or", useFql: true);
			if (!string.IsNullOrEmpty(text2))
			{
				list4.Add(text2);
			}
			text2 = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateQueryTextForManagedProperty("SecondaryFileExtension", list3, "or", useFql: true);
			if (!string.IsNullOrEmpty(text2))
			{
				list4.Add(text2);
			}
			text2 = Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.SharePointSearchQuery.CreateQueryTextForManagedProperty("FileType", list3, "or", useFql: true);
			if (!string.IsNullOrEmpty(text2))
			{
				list4.Add(text2);
			}
		}
		if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebStoryCards) && itemTypes.Contains(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Story))
		{
			list4.Add(string.Format(CultureInfo.InvariantCulture, "ContentTypeId:{0}*", new object[1] { "0x010100DA3A7E6E3DB34DFF8FDEDE1F4EBAF95D" }));
		}
		if (platform != Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ClientPlatform.DelveWebTNarrow && flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebVideoCards) && itemTypes.Contains(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.Video))
		{
			list4.Add(string.Format(CultureInfo.InvariantCulture, "ContentTypeId:{0}*", new object[1] { "0x010100F3754F12A9B6490D9622A01FE9D8F012" }));
		}
		if (flightConfiguration.IsFlightEnabled(ExpFeatureId.PulseWebExternalContent) && itemTypes.Contains(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.ContentItemType.ExternalContent))
		{
			list4.Add("ContentClass:ExternalLink*");
		}
		if (list4.Count == 0)
		{
			return string.Empty;
		}
		if (list4.Count == 1)
		{
			return list4.First();
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("or(");
		for (int i = 0; i < list4.Count; i++)
		{
			if (i > 0)
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append(list4[i]);
		}
		stringBuilder.Append(")");
		return stringBuilder.ToString();
	}
}
