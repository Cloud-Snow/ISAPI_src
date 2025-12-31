using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal static class RcaUtilities
{
	internal enum PagificationState
	{
		NotAnRcaPage,
		SynchronizedWithSource,
		HandEdited
	}

	private enum ConverterType
	{
		Custom,
		DocX,
		DocM,
		Xml,
		Infopath
	}

	private enum SqmFlags
	{
		StripStyles = 4,
		IsUpdate = 8,
		DoesInherit = 0x10
	}

	private struct ConverterMapEntry
	{
		public Guid tid;

		public ConverterType type;

		public ConverterMapEntry(string id, ConverterType t)
		{
			tid = new Guid(id);
			type = t;
		}
	}

	internal const string SrcDocLibAttributeName = "SourceDocLibUrl";

	internal const string AllocLimitHintAttributeName = "AllocationLimitHint";

	internal const string RcaConfigInformationRootElementName = "RcaTransformation";

	internal const string ConverterSettingsElementName = "ConverterSettings";

	internal const string TransformationContextElementName = "TransformationContext";

	internal const string FilePlaceHolderElementName = "FilePlaceHolder";

	internal const string FileReferenceUrlElementName = "Url";

	internal const string PropertyNameRcaConverterLog = "ConversionLog";

	internal const string PropertyNameRcaPostProcessError = "RcaPostProcessError";

	internal const int ConversionStatePollingInterval = 5000;

	private static readonly ConverterMapEntry[] converterMap = new ConverterMapEntry[4]
	{
		new ConverterMapEntry("6dfdc5b4-2a28-4a06-b0c6-ad3901e3a807", ConverterType.DocX),
		new ConverterMapEntry("888d770d-d3e9-4d60-8267-3c05ab059ef5", ConverterType.DocM),
		new ConverterMapEntry("853d58f5-13c3-46f8-8b81-3ca4abcad7b3", ConverterType.Infopath),
		new ConverterMapEntry("2798ee32-2961-4232-97dd-1a76b9aa6c6f", ConverterType.Xml)
	};

	internal static string ResolveFileReferences(string converterSpecificSettings)
	{
		if (string.IsNullOrEmpty(converterSpecificSettings))
		{
			return string.Empty;
		}
		string result = converterSpecificSettings;
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(converterSpecificSettings)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			string text = "FilePlaceHolder";
			XmlNodeList xmlNodeList = xmlDocument.SelectNodes("//" + text);
			foreach (XmlNode item in xmlNodeList)
			{
				XmlAttribute xmlAttribute = item.Attributes["Url"];
				string text2 = string.Empty;
				if (xmlAttribute != null && xmlAttribute.Value != null)
				{
					text2 = xmlAttribute.Value;
				}
				if (string.IsNullOrEmpty(text2))
				{
					continue;
				}
				try
				{
					using SPSite sPSite = new SPSite(text2);
					using SPWeb sPWeb = sPSite.OpenWeb();
					SPFile file = sPWeb.GetFile(text2);
					if (file == null)
					{
						throw new DocumentToPublishingPageConversionException(Resources.GetFormattedString("ErrorResolvingFilePlaceHolderReference", text2));
					}
					byte[] inArray = file.OpenBinary();
					item.InnerXml = Convert.ToBase64String(inArray);
				}
				catch (SPException ex)
				{
					ULS.SendTraceTag(913322553u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "exception {0} trying to resolve the converters file references from XML: {1}", ex.Message, converterSpecificSettings);
				}
				catch (UriFormatException)
				{
					ULS.SendTraceTag(926248811u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "URI format exception trying to resolve the converters file reference: {0}", text2);
					throw new DocumentToPublishingPageConversionException(Resources.GetFormattedString("ErrorResolvingFilePlaceHolderReference", text2));
				}
				catch (FileNotFoundException)
				{
					ULS.SendTraceTag(926248812u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "file not found trying to resolve the converters file reference: {0}", text2);
					throw new DocumentToPublishingPageConversionException(Resources.GetFormattedString("ErrorResolvingFilePlaceHolderReference", text2));
				}
			}
			result = xmlDocument.OuterXml;
		}
		catch (XmlException ex4)
		{
			ULS.SendTraceTag(913322593u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "exception {0} trying to resolve the converters file references from XML: {1}", ex4.Message, converterSpecificSettings);
		}
		return result;
	}

	internal static ulong GetMaxFileByteLen(SPSite site, Guid transformerId)
	{
		SPDocumentConverter converter = site.WebApplication.DocumentConverters.GetConverter(transformerId);
		int maxFileSize = converter.MaxFileSize;
		if (maxFileSize == SPDocumentConverter.NoFileSizeLimit || maxFileSize < 0)
		{
			return 0uL;
		}
		return checked((ulong)maxFileSize * 1024);
	}

	internal static string GetFullConverterSettingsXmlString(string srcDocLibUrl, string converterSpecificSettings, string transformationContext, SPSite site, Guid transformerId)
	{
		ulong maxFileByteLen = GetMaxFileByteLen(site, transformerId);
		StringWriter stringWriter = new StringWriter(new StringBuilder(), CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
		xmlTextWriter.WriteStartElement("RcaTransformation");
		xmlTextWriter.WriteStartElement("ConverterSettings");
		xmlTextWriter.WriteAttributeString("SourceDocLibUrl", srcDocLibUrl);
		if (maxFileByteLen != 0)
		{
			xmlTextWriter.WriteAttributeString("AllocationLimitHint", maxFileByteLen.ToString(CultureInfo.InvariantCulture));
		}
		xmlTextWriter.WriteRaw(ResolveFileReferences(converterSpecificSettings));
		xmlTextWriter.WriteFullEndElement();
		xmlTextWriter.WriteStartElement("TransformationContext");
		xmlTextWriter.WriteRaw(transformationContext);
		xmlTextWriter.WriteFullEndElement();
		xmlTextWriter.WriteFullEndElement();
		return stringWriter.GetStringBuilder().ToString();
	}

	internal static string ExtractRcaContextFromConverterSettings(string settings)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(settings)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNodeList xmlNodeList = xmlDocument.SelectNodes("//TransformationContext");
		string result = string.Empty;
		if (xmlNodeList.Count == 1)
		{
			result = xmlNodeList[0].InnerXml;
		}
		return result;
	}

	public static PageLayout GetLayoutFromWeb(SPWeb web, uint layoutId)
	{
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(web);
		PageLayout[] availablePageLayouts = publishingWeb.GetAvailablePageLayouts();
		PageLayout[] array = availablePageLayouts;
		foreach (PageLayout pageLayout in array)
		{
			if (pageLayout.baseListItem.ID == layoutId)
			{
				return pageLayout;
			}
		}
		return null;
	}

	public static SPContentType GetContentTypeTemplateFromFile(SPFile file, SPWeb web)
	{
		SPListItem item = file.Item;
		string name = item[SPBuiltInFieldId.ContentType] as string;
		SPContentType sPContentType = web.AvailableContentTypes[name];
		if (sPContentType == null)
		{
			sPContentType = item.ContentType.Parent;
		}
		return sPContentType;
	}

	public static bool IsTransformerInstalled(SPSite site, Guid transformerId)
	{
		SPWebApplication webApplication = site.WebApplication;
		return webApplication.DocumentConverters.GetConverter(transformerId) != null;
	}

	public static SPContentType FindContentTypeFromWeb(SPWeb web, string ctid)
	{
		SPContentTypeId id = new SPContentTypeId(ctid);
		SPWeb sPWeb = web;
		SPContentType sPContentType = null;
		while (sPWeb != null && sPContentType == null)
		{
			sPContentType = sPWeb.ContentTypes[id];
			sPWeb = sPWeb.ParentWeb;
		}
		return sPContentType;
	}

	internal static void WriteLinkDataToSourceFile(SPFile srcFile, CrossSiteIdentifier pageId, bool versioningEnabled, string pageUrl)
	{
		try
		{
			bool flag = false;
			if (srcFile.Item.Properties != null)
			{
				if (versioningEnabled && srcFile.CheckOutType == SPFile.SPCheckOutType.None)
				{
					srcFile.CheckOut();
					flag = true;
				}
				srcFile.Item.Properties["RcaPageId"] = pageId.ToString();
				srcFile.Item.Update();
				if (flag)
				{
					srcFile.CheckIn(Resources.GetFormattedString("CreatePageFromDocSourceFileCheckinComment", pageUrl));
				}
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(913322594u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "error setting RCA properties on source document {0}, exception {1}", srcFile.Item.Url, ex.Message);
			ULSEvent.eventCmsRcaCannotSetRcaPropertiesOnSourceDocument_ss.Send(srcFile.Item.Url, ex.ToString());
		}
	}

	internal static PublishingPage GetPreviousRcaPageFromFile(SPFile file, SPUserToken currentUserToken, SPUrlZone zone, out SPSite pageSite, out SPWeb pageWeb)
	{
		PublishingPage publishingPage = null;
		CrossSiteIdentifier crossSiteIdentifier = new CrossSiteIdentifier();
		pageSite = null;
		pageWeb = null;
		try
		{
			if (crossSiteIdentifier.InitializeFromPropertiesOfItem(file.Item, "RcaPageId"))
			{
				if (currentUserToken != null)
				{
					pageSite = new SPSite(crossSiteIdentifier.SiteId, zone, currentUserToken);
				}
				else
				{
					pageSite = new SPSite(crossSiteIdentifier.SiteId, zone);
				}
				if (pageSite != null)
				{
					pageWeb = pageSite.OpenWeb(crossSiteIdentifier.WebId);
					if (pageWeb != null)
					{
						PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(pageWeb);
						publishingPage = publishingWeb.GetPublishingPage(crossSiteIdentifier.ItemId);
					}
				}
			}
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(913322595u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "can't find previously converted page with page ID {0}, exception {1} - might be that this document has stale custom properties", crossSiteIdentifier.ToString(), ex.Message);
		}
		catch (ArgumentException)
		{
		}
		finally
		{
			if (publishingPage == null)
			{
				if (pageWeb != null)
				{
					pageWeb.Close();
					pageWeb = null;
				}
				if (pageSite != null)
				{
					pageSite.Close();
					pageWeb = null;
				}
			}
		}
		return publishingPage;
	}

	internal static PagificationState GetPagificationState(SPListItem page)
	{
		int num = 0;
		object obj = page.Properties["RcaPageState"];
		if (obj != null)
		{
			return (PagificationState)checked((int)Convert.ToUInt32(obj, CultureInfo.InvariantCulture));
		}
		return PagificationState.NotAnRcaPage;
	}

	internal static void SetPagificationState(SPListItem page, PagificationState state)
	{
		page.Properties["RcaPageState"] = (int)state;
	}

	internal static string ConvertPlainTextToHtml(string plaintext)
	{
		StringBuilder stringBuilder = new StringBuilder(checked(plaintext.Length * 2));
		StringReader stringReader = new StringReader(plaintext);
		string text = null;
		do
		{
			text = stringReader.ReadLine();
			if (!string.IsNullOrEmpty(text))
			{
				stringBuilder.Append(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(text));
				stringBuilder.Append("<br>");
			}
		}
		while (!string.IsNullOrEmpty(text));
		return stringBuilder.ToString();
	}

	internal static SPFileConversionResult DoSyncConversionWithAsyncRetry(SPFile fileToConvert, Guid transformerId, string converterConfig, PageConversionPriority priority)
	{
		SPFileConversionResult sPFileConversionResult = SPFileConversionResult.Failure;
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		Guid workItemId = Guid.Empty;
		if (priority == PageConversionPriority.Immediately)
		{
			sPFileConversionResult = fileToConvert.Convert(transformerId, string.Empty, converterConfig, executingAssembly.FullName, "Microsoft.SharePoint.Publishing.Internal.TransformDoneHandler", 1, string.Empty, sendACopy: false, synchronous: true, out workItemId);
			if (sPFileConversionResult == SPFileConversionResult.BackendUnavailable)
			{
				ULSEvent.eventCmsRcaSyncConversionFailedForLackOfLaunchers.Send();
				if (priority == PageConversionPriority.Immediately)
				{
					priority = PageConversionPriority.High;
				}
				sPFileConversionResult = DoAsyncConversion(fileToConvert, transformerId, converterConfig, priority);
			}
		}
		else
		{
			sPFileConversionResult = DoAsyncConversion(fileToConvert, transformerId, converterConfig, priority);
		}
		return sPFileConversionResult;
	}

	internal static SPFileConversionResult DoAsyncConversion(SPFile fileToConvert, Guid transformerId, string converterConfig, PageConversionPriority priority)
	{
		SPFileConversionResult sPFileConversionResult = SPFileConversionResult.Failure;
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		Guid workItemId = Guid.Empty;
		checked
		{
			sPFileConversionResult = fileToConvert.Convert(transformerId, string.Empty, converterConfig, executingAssembly.FullName, "Microsoft.SharePoint.Publishing.Internal.TransformDoneHandler", (byte)priority, string.Empty, sendACopy: false, synchronous: false, out workItemId);
			if (sPFileConversionResult == SPFileConversionResult.Success)
			{
				int num = 0;
				int conversionStatePollingInterval = GetConversionStatePollingInterval(priority);
				SPFileConversionState conversionState = fileToConvert.GetConversionState(transformerId, workItemId);
				while (true)
				{
					switch (conversionState)
					{
					case SPFileConversionState.Pending:
						goto IL_004b;
					default:
						sPFileConversionResult = SPFileConversionResult.Failure;
						ULS.SendTraceTag(913322597u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "async conversion ended with state {0}", conversionState.ToString());
						break;
					case SPFileConversionState.Available:
						break;
					}
					break;
					IL_004b:
					Thread.Sleep(conversionStatePollingInterval);
					num += conversionStatePollingInterval;
					conversionState = fileToConvert.GetConversionState(transformerId, workItemId);
				}
			}
			return sPFileConversionResult;
		}
	}

	internal static int GetConversionStatePollingInterval(PageConversionPriority priority)
	{
		int result = 5000;
		if (priority != PageConversionPriority.Immediately)
		{
			result = 20000;
		}
		return result;
	}

	internal static string GetAbsoluteUrlOfFile(SPFile file)
	{
		return CommonUtilities.ConcatUrls(file.ParentFolder.ParentWeb.Url, file.Url);
	}

	internal static RcaContentTypeProperties GetEffectiveRcaProperties(SPContentType ct, Guid tid)
	{
		string converterGuid = tid.ToString();
		RcaContentTypeProperties rcaContentTypeProperties = new RcaContentTypeProperties(ct, converterGuid);
		if (rcaContentTypeProperties.InheritSettingsFromParent)
		{
			for (SPContentType sPContentType = ct.Parent; sPContentType != null; sPContentType = ((!(sPContentType.Parent.Id != sPContentType.Id)) ? null : sPContentType.Parent))
			{
				rcaContentTypeProperties = new RcaContentTypeProperties(sPContentType, converterGuid);
				if (!rcaContentTypeProperties.InheritSettingsFromParent)
				{
					break;
				}
			}
		}
		return rcaContentTypeProperties;
	}

	internal static void CheckAndThrowConversionFailureException(SPFileConversionResult result, string errorString, string resultString, PublishingPage page)
	{
		switch (result)
		{
		case SPFileConversionResult.NotAvailable:
			ULS.SendTraceTag(947288432u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "conversion failed because document conversion is disabled");
			throw new DocumentToPublishingPageConversionException(Resources.GetString("ErrorRcaConversionDisabled"));
		case SPFileConversionResult.Pending:
			ULS.SendTraceTag(946235757u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "conversion failed because the document is currently being converted");
			throw new DocumentToPublishingPageConversionException(Resources.GetString("ErrorRcaConversionPending"));
		case SPFileConversionResult.Blocked:
			ULS.SendTraceTag(946235758u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "conversion failed because the document conversion is blocked");
			throw new DocumentToPublishingPageConversionException(Resources.GetString("ErrorRcaConversionBlocked"));
		}
		if (!string.IsNullOrEmpty(errorString))
		{
			ULS.SendTraceTag(946235759u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "UpdateContentFromSourceDocument: encountered conversion error: {0}", errorString);
			throw new DocumentToPublishingPageConversionException(Resources.GetFormattedString("ErrorPagificationFailedWithErrorDescription", errorString));
		}
		if (!string.IsNullOrEmpty(resultString))
		{
			ULS.SendTraceTag(946235760u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "UpdateContentFromSourceDocument: encountered conversion warnings: {0}", resultString);
			throw new DocumentToPublishingPageConversionException(Resources.GetString("ErrorPagificationMitigatedSuccess"), resultString, page);
		}
		if (result != SPFileConversionResult.Success)
		{
			ULS.SendTraceTag(946235761u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "conversion failed with result code {0}", result);
			throw new DocumentToPublishingPageConversionException(Resources.GetString("ErrorPagificationFailed"));
		}
	}

	internal static void LogToSqm(Guid tid, PageConversionPriority priority, RcaContentTypeProperties prop, bool isUpdate)
	{
		ConverterType converterType = ConverterType.Custom;
		ConverterMapEntry[] array = converterMap;
		for (int i = 0; i < array.Length; i++)
		{
			ConverterMapEntry converterMapEntry = array[i];
			Guid tid2 = converterMapEntry.tid;
			if (tid2.Equals(tid))
			{
				converterType = converterMapEntry.type;
				break;
			}
		}
		checked
		{
			uint num = (uint)priority;
			if (string.IsNullOrEmpty(prop.SelectedStylesField) || string.CompareOrdinal(prop.SelectedStylesField, Guid.Empty.ToString()) == 0)
			{
				num |= 4;
			}
			if (isUpdate)
			{
				num |= 8;
			}
			if (prop.InheritSettingsFromParent)
			{
				num |= 0x10;
			}
			SQM.AddTo3WideStream(SQMDP.DATAID_CMSDOCCONVERSIONSSTREAM, (uint)converterType, num, 0u);
		}
	}
}
