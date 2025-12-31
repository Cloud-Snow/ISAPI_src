using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "CDC", Namespace = "http://Microsoft/Office/Server/SPMicrofeedContentDataCollection")]
[KnownType(typeof(Microsoft.Office.Server.Microfeed.SPMicrofeedContentData))]
internal sealed class SPMicrofeedContentDataCollection : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataObject_value;

	[DataMember(Name = "a", Order = 1)]
	internal List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> ContentDataCollection { get; set; }

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataObject_value;
		}
		set
		{
			extensionDataObject_value = value;
		}
	}

	internal SPMicrofeedContentDataCollection()
	{
		ContentDataCollection = new List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData>();
	}

	internal void SetContentUri(string contentUri)
	{
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list = ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item) => item.DataType == Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.ContentUri);
		if (list.Count > 0)
		{
			ULS.SendTraceTag(1451234u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "MicroBlogPost.SetContentUri - There is already {0} ContentUri, trying to add another one : {1}", list[0].StringValue, contentUri);
			throw new MicrofeedException(SPMicrofeedStatusCode.Only_One_ContentUri_Allowed_Per_Post);
		}
		ContentDataCollection.Add(new Microsoft.Office.Server.Microfeed.SPMicrofeedContentData(contentUri));
	}

	internal void UpdateContentUri(string contentUri)
	{
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list = ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item) => item.DataType == Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.ContentUri);
		if (list.Count == 1)
		{
			list[0].StringValue = contentUri;
		}
	}

	internal void AddContentData(SPMicrofeedDataLink dataLink)
	{
		ContentDataCollection.Add(new Microsoft.Office.Server.Microfeed.SPMicrofeedContentData(dataLink));
	}

	internal void Clear()
	{
		ContentDataCollection.Clear();
	}

	internal List<string> AccountNames()
	{
		List<string> list = new List<string>();
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list2 = ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item) => item.DataLinkType == SPMicrofeedDataLinkTypes.User);
		if (list2 != null)
		{
			foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item in list2)
			{
				if (!string.IsNullOrWhiteSpace(item.AccountName))
				{
					list.Add(item.AccountName);
				}
			}
		}
		return list;
	}

	internal List<string> MicroFeedUserEntityUniqueIds()
	{
		List<string> list = new List<string>();
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list2 = ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData sPMicrofeedContentData) => sPMicrofeedContentData.DataLinkType == SPMicrofeedDataLinkTypes.User);
		if (list2 != null)
		{
			string text = 1.ToString("D", CultureInfo.InvariantCulture);
			foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item2 in list2)
			{
				string item = text + '.' + MBUtilities.CreateUniqueID(item2.UniqueId);
				list.Add(item);
			}
		}
		return list;
	}

	internal List<SPMicrofeedDataLink> DataLinks()
	{
		List<SPMicrofeedDataLink> list = new List<SPMicrofeedDataLink>();
		foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item in ContentDataCollection)
		{
			if (item.DataType == Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.DataLink)
			{
				SPMicrofeedDataLink sPMicrofeedDataLink = new SPMicrofeedDataLink(item.PlaceHolderName, item.UniqueId, item.Name, item.StringValue, item.DataLinkType);
				sPMicrofeedDataLink.AccountName = item.AccountName;
				list.Add(sPMicrofeedDataLink);
			}
		}
		return list;
	}

	internal List<SPMicrofeedDataLink> TagDataLinks()
	{
		List<SPMicrofeedDataLink> list = new List<SPMicrofeedDataLink>();
		List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> list2 = ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData sPMicrofeedContentData) => sPMicrofeedContentData.DataLinkType == SPMicrofeedDataLinkTypes.Tag);
		foreach (Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item2 in list2)
		{
			SPMicrofeedDataLink item = new SPMicrofeedDataLink(item2.PlaceHolderName, item2.UniqueId, item2.Name, item2.StringValue, item2.DataLinkType);
			list.Add(item);
		}
		return list;
	}

	internal List<Microsoft.Office.Server.Microfeed.SPMicrofeedContentData> TrimmableContentData()
	{
		return ContentDataCollection.FindAll((Microsoft.Office.Server.Microfeed.SPMicrofeedContentData item) => item.DataType == Microsoft.Office.Server.Microfeed.SPMicrofeedContentDataTypes.ContentUri);
	}
}
