using System;
using System.Linq;
using Microsoft.Data.OData;

namespace Microsoft.SharePoint.Client.Rest;

internal class ODataWriterWrapper : RESTfulODataWriter
{
	private ODataWriter m_writer;

	private ProxyContext m_proxyContext;

	internal override object UnderlyingODataWriter => m_writer;

	public ODataWriterWrapper(ODataWriter writer, ProxyContext proxyContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		m_writer = writer;
		m_proxyContext = proxyContext;
	}

	internal override void Flush()
	{
		m_writer.Flush();
	}

	internal override void WriteEnd()
	{
		m_writer.WriteEnd();
	}

	internal override void WriteStart(RESTfulODataEntry entry)
	{
		ODataEntry oDataEntry = new ODataEntry();
		if (entry.Id != null)
		{
			oDataEntry.Id = entry.Id.OriginalString;
		}
		oDataEntry.ETag = entry.ETag;
		oDataEntry.EditLink = entry.EditLink;
		oDataEntry.TypeName = entry.TypeName;
		if (ODataMetadataHelper.ShouldAddTypeNameAnnotation(m_proxyContext.MetadataLevel))
		{
			oDataEntry.SetAnnotation(new SerializationTypeNameAnnotation
			{
				TypeName = entry.TypeName
			});
		}
		if (entry.Properties != null)
		{
			oDataEntry.Properties = entry.Properties.Select((RESTfulODataProperty p) => new ODataProperty
			{
				Name = p.Name,
				Value = ODataSerializeUtility.ToODataValue(p.Value, m_proxyContext)
			});
		}
		if (entry.SerializationInfo != null)
		{
			ODataFeedAndEntrySerializationInfo oDataFeedAndEntrySerializationInfo = new ODataFeedAndEntrySerializationInfo();
			oDataFeedAndEntrySerializationInfo.EntitySetElementTypeName = entry.SerializationInfo.NavigationSourceEntityTypeName;
			oDataFeedAndEntrySerializationInfo.EntitySetName = entry.SerializationInfo.NavigationSourceName;
			oDataFeedAndEntrySerializationInfo.ExpectedTypeName = entry.SerializationInfo.ExpectedTypeName;
			oDataEntry.SetSerializationInfo(oDataFeedAndEntrySerializationInfo);
		}
		m_writer.WriteStart(oDataEntry);
	}

	internal override void WriteStart(RESTfulODataFeed feed)
	{
		ODataFeed oDataFeed = new ODataFeed();
		if (feed.Id != null)
		{
			oDataFeed.Id = feed.Id.OriginalString;
		}
		if (feed.NextPageLink != null)
		{
			oDataFeed.NextPageLink = feed.NextPageLink;
		}
		oDataFeed.Count = feed.Count;
		if (feed.SerializationInfo != null)
		{
			ODataFeedAndEntrySerializationInfo oDataFeedAndEntrySerializationInfo = new ODataFeedAndEntrySerializationInfo();
			oDataFeedAndEntrySerializationInfo.EntitySetElementTypeName = feed.SerializationInfo.NavigationSourceEntityTypeName;
			oDataFeedAndEntrySerializationInfo.EntitySetName = feed.SerializationInfo.NavigationSourceName;
			oDataFeedAndEntrySerializationInfo.ExpectedTypeName = feed.SerializationInfo.ExpectedTypeName;
			oDataFeed.SetSerializationInfo(oDataFeedAndEntrySerializationInfo);
		}
		m_writer.WriteStart(oDataFeed);
	}

	internal override void WriteStart(RESTfulODataNavigationLink navigationLink)
	{
		ODataNavigationLink oDataNavigationLink = new ODataNavigationLink();
		oDataNavigationLink.Name = navigationLink.Name;
		oDataNavigationLink.IsCollection = navigationLink.IsCollection;
		oDataNavigationLink.Url = navigationLink.Url;
		if (ODataMetadataHelper.IsJsonLight(m_proxyContext.MetadataLevel))
		{
			oDataNavigationLink.AssociationLinkUrl = null;
		}
		m_writer.WriteStart(oDataNavigationLink);
	}
}
