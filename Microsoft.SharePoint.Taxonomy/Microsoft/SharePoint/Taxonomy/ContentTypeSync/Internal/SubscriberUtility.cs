using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal static class SubscriberUtility
{
	private const string XmlDocumentFormat = "<SharedContentType xmlns=\"Microsoft.SharePoint.Taxonomy.ContentTypeSync\" SourceId=\"{0}\" ContentTypeId=\"{1}\" PreviousValue=\"{2}\" />";

	internal const string XmlDocumentNamespaceUri = "Microsoft.SharePoint.Taxonomy.ContentTypeSync";

	private const string XmlAttributeSourceId = "SourceId";

	private const string XmlAttributeContentTypeId = "ContentTypeId";

	private const string XmlAttributePreviousValue = "PreviousValue";

	internal const string LogListUrl = "ContentTypeSyncLog";

	internal static SPList GetLogList(SPWeb rootWeb)
	{
		return SyndicationUtility.GetLogList(rootWeb, isApplicationLog: false);
	}

	internal static void RemoveLogList(SPWeb rootWeb)
	{
		SyndicationUtility.RemoveList(rootWeb, "ContentTypeSyncLog");
	}

	internal static void GetSharedInfo(SPContentType contentType, out Guid termStoreId, out bool previousValue)
	{
		string text = contentType.XmlDocuments["Microsoft.SharePoint.Taxonomy.ContentTypeSync"];
		termStoreId = Guid.Empty;
		previousValue = false;
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlAttribute xmlAttribute = xmlDocument.DocumentElement.Attributes["ContentTypeId"];
		XmlAttribute xmlAttribute2 = xmlDocument.DocumentElement.Attributes["SourceId"];
		XmlAttribute xmlAttribute3 = xmlDocument.DocumentElement.Attributes["PreviousValue"];
		bool flag = false;
		if (xmlAttribute != null)
		{
			try
			{
				flag = new SPContentTypeId(xmlAttribute.Value).Equals(contentType.Id);
			}
			catch (ArgumentException)
			{
				flag = false;
			}
		}
		if (!flag || xmlAttribute2 == null)
		{
			return;
		}
		try
		{
			termStoreId = new Guid(xmlAttribute2.Value);
			if (xmlAttribute3 != null)
			{
				previousValue = Convert.ToBoolean(xmlAttribute3.Value, CultureInfo.InvariantCulture);
			}
		}
		catch (FormatException)
		{
			ULS.SendTraceTag(963535202u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Invalid XmlDocument found in content type {0} on Site {1}", contentType.Name, contentType.ParentWeb.Url);
		}
	}

	internal static string CreateXmlDocument(Guid termStoreId, string contentTypeId, bool previousValue)
	{
		string s = string.Format(CultureInfo.InvariantCulture, "<SharedContentType xmlns=\"Microsoft.SharePoint.Taxonomy.ContentTypeSync\" SourceId=\"{0}\" ContentTypeId=\"{1}\" PreviousValue=\"{2}\" />", new object[3]
		{
			termStoreId.ToString(),
			contentTypeId,
			XmlConvert.ToString(previousValue)
		});
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		byte[] bytes = uTF8Encoding.GetBytes(s);
		return Convert.ToBase64String(bytes);
	}
}
