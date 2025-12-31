using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.HtmlTrans;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TransformDoneHandler : ISPConversionProcessor
{
	public const string TransformDoneHandlerClassName = "Microsoft.SharePoint.Publishing.Internal.TransformDoneHandler";

	private static Regex headRe = new Regex("<head>(.*)</head>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	private static Regex styleRe = new Regex("(<style>.*</style>)", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	private static Regex bodyRe = new Regex("<body[^>]*>(.*)</body>", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.Singleline);

	internal static string PreparePostProcessing(Guid htmlLayoutBodyFieldId, Guid htmlLayoutStylesFieldId, Guid siteId, Guid webId, string pageUrl, bool isUpdate)
	{
		TransformationStateStore o = new TransformationStateStore(htmlLayoutBodyFieldId, htmlLayoutStylesFieldId, siteId, webId, pageUrl, isUpdate);
		StringWriter stringWriter = null;
		XmlWriter xmlWriter = null;
		try
		{
			stringWriter = new StringWriter(new StringBuilder(), CultureInfo.InvariantCulture);
			XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
			xmlWriterSettings.OmitXmlDeclaration = true;
			xmlWriter = XmlWriter.Create(stringWriter, xmlWriterSettings);
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(TransformationStateStore));
			xmlSerializer.Serialize(xmlWriter, o);
			return stringWriter.GetStringBuilder().ToString();
		}
		finally
		{
			xmlWriter?.Close();
			stringWriter?.Close();
		}
	}

	private static void InjectTransformedHtmlIntoField(byte[] input, SPListItem pageToUpdate, Guid bodyFieldId, Guid stylesFieldId)
	{
		using MemoryStream stream = new MemoryStream(input);
		using StreamReader streamReader = new StreamReader(stream);
		string text = streamReader.ReadToEnd();
		string text2 = string.Empty;
		Match match = headRe.Match(text);
		if (match.Success)
		{
			string value = match.Groups[1].Value;
			text = headRe.Replace(text, "");
			Match match2 = styleRe.Match(value);
			StringBuilder stringBuilder = new StringBuilder(value.Length);
			while (match2.Success)
			{
				stringBuilder.Append(match2.Groups[1].Value);
				match2 = match2.NextMatch();
			}
			if (stringBuilder.Length > 0)
			{
				text2 = stringBuilder.ToString();
			}
		}
		Match match3 = bodyRe.Match(text);
		if (match3.Success)
		{
			text = match3.Groups[1].Value;
		}
		pageToUpdate[bodyFieldId] = text;
		if (stylesFieldId != Guid.Empty && !string.IsNullOrEmpty(text2))
		{
			try
			{
				pageToUpdate[stylesFieldId] = text2;
				return;
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(913322548u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "exception {0} trying to write the styles extracted from the <head> tag: {1}\n\nto the field {2} of the page", ex.Message, text2, stylesFieldId);
				return;
			}
		}
	}

	byte[] ISPConversionProcessor.PreProcess(SPExecutingConversionRequest etr, byte[] bitsIn)
	{
		return bitsIn;
	}

	private static SPSite GetSite(string accountName, Guid siteId)
	{
		using SPSite sPSite = new SPSite(siteId);
		SPUser sPUser = sPSite.RootWeb.SiteUsers[accountName];
		return new SPSite(sPSite.Url, sPUser.UserToken);
	}

	void ISPConversionProcessor.PostProcess(SPExecutingConversionRequest etr, CreateDCInfo cdti, out bool runDefaultPostProcessing)
	{
		runDefaultPostProcessing = false;
		string text = RcaUtilities.ExtractRcaContextFromConverterSettings(etr.ConfigInfo);
		if (!string.IsNullOrEmpty(text))
		{
			TransformationStateStore transformationStateStore = CommonUtilities.DeserializeObjectFromXml<TransformationStateStore>(text);
			if (transformationStateStore != null)
			{
				using (SPSite sPSite = GetSite(etr.AccountName, transformationStateStore.PageSiteId))
				{
					using SPWeb sPWeb = sPSite.OpenWeb(transformationStateStore.PageWebId);
					SPListItem listItem = sPWeb.GetListItem(CommonUtilities.ConcatUrls(sPWeb.Url, transformationStateStore.PageUrl));
					if (cdti.ce == CreationErrorType.CE_NONE)
					{
						try
						{
							InjectTransformedHtmlIntoField(cdti.rgbMainFile, listItem, transformationStateStore.LayoutBodyFieldId, transformationStateStore.LayoutStylesFieldId);
						}
						catch (SPException ex)
						{
							ULS.SendTraceTag(929460067u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "exception {0} in the callback handler trying to update the HTML, callstack: {1}", ex.Message, ex.StackTrace);
							ULSEvent.eventCmsRcaExceptionWhileInjecting_s.Send(ex.ToString());
							listItem.Properties["RcaPostProcessError"] = ex.Message;
							listItem.Update();
							throw;
						}
						RcaUtilities.SetPagificationState(listItem, RcaUtilities.PagificationState.SynchronizedWithSource);
						if (!transformationStateStore.IsUpdate)
						{
							listItem.Properties["RcaContentField"] = transformationStateStore.LayoutBodyFieldId.ToString();
							listItem.Properties["RcaStylesField"] = transformationStateStore.LayoutStylesFieldId.ToString();
							listItem.Properties["RcaTransformerId"] = etr.ConverterId.ToString();
						}
						if (!string.IsNullOrEmpty(cdti.ErrorString))
						{
							listItem.Properties["ConversionLog"] = RcaUtilities.ConvertPlainTextToHtml(cdti.ErrorString);
							ULSEvent.eventCmsRcaConversionWarnings_ss.Send(listItem.Url, cdti.ErrorString);
						}
						if (listItem.Properties["RcaPostProcessError"] != null)
						{
							listItem.Properties.Remove("RcaPostProcessError");
						}
						listItem.Update();
					}
					else
					{
						string text2 = Resources.GetFormattedString("CreatePageFromDocDlcError", cdti.ce.ToString());
						ULS.SendTraceTag(943289954u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "error code {0} from the document conversions framework in the callback handler", cdti.ce.ToString());
						listItem.Properties["RcaPostProcessError"] = text2;
						listItem.Update();
						if (cdti.ce != CreationErrorType.CE_BACKENDUNAVAILABLE)
						{
							ULSEvent.eventCmsRcaDlcError_s.Send(cdti.ce.ToString());
							switch (cdti.ce)
							{
							case CreationErrorType.CE_ALREADYRUNNING:
								text2 = Resources.GetString("ErrorRcaConversionPending");
								break;
							case CreationErrorType.CE_OTHER_BLOCKLIST:
								text2 = Resources.GetString("ErrorRcaConversionConverterFailure");
								if (!string.IsNullOrEmpty(cdti.ErrorString))
								{
									ULSEvent.eventCmsRcaConversionWarnings_ss.Send(listItem.Url, cdti.ErrorString);
								}
								break;
							}
							throw new DocumentToPublishingPageConversionException(text2);
						}
					}
					return;
				}
			}
			ULS.SendTraceTag(913322551u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "error restoring the callback context object from XML {0}", text);
		}
		else
		{
			ULS.SendTraceTag(913322552u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "error extracting the callback context XML from converter config {0}", etr.ConfigInfo);
		}
	}
}
