using System;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Xml;
using System.Xml.Xsl;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.Server.Search.EmailDigest.Common;

[DataContract]
internal class EmailXsltBase : Microsoft.Office.Server.Search.EmailDigest.Common.IEmailXslt
{
	private static XslCompiledTransform xsltTransform;

	private string ULSPrefix;

	private string XsltFileName;

	private string Xslt { get; set; }

	public EmailXsltBase(string xsltFileName, string ULSPrefix)
	{
		XsltFileName = xsltFileName;
		this.ULSPrefix = ULSPrefix;
	}

	public string GetHtml(Stream xmlStream)
	{
		ReadXsltFromAssembly();
		XslCompiledTransform compiledTransform = GetCompiledTransform(Xslt);
		XsltArgumentList arguments = new XsltArgumentList();
		using SPChunkedStream sPChunkedStream = new SPChunkedStream();
		compiledTransform.Transform(XmlReader.Create(xmlStream), arguments, sPChunkedStream);
		sPChunkedStream.Position = 0L;
		ULS.SendTraceTag(7644042u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, ULSPrefix + "HTML stream length: {0}", sPChunkedStream.Length);
		using StreamReader streamReader = new StreamReader(sPChunkedStream);
		string text = streamReader.ReadToEnd();
		ULS.SendTraceTag(7644043u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, ULSPrefix + "HTML length: {0}", text.Length);
		return text;
	}

	private void ReadXsltFromAssembly()
	{
		ULS.SendTraceTag(7644044u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, ULSPrefix + "Starting to Reading the xslt : {0}", XsltFileName);
		using Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(XsltFileName);
		if (stream != null)
		{
			using (StreamReader streamReader = new StreamReader(stream))
			{
				Xslt = streamReader.ReadToEnd();
				ULS.SendTraceTag(7644045u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, ULSPrefix + "Read the xslt : {0}", XsltFileName);
				return;
			}
		}
		ULS.SendTraceTag(7644046u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ULSPrefix + "Couldn't read the xslt : {0}", XsltFileName);
	}

	private XslCompiledTransform GetCompiledTransform(string xslt)
	{
		if (xsltTransform != null)
		{
			return xsltTransform;
		}
		XslCompiledTransform xslCompiledTransform = new XslCompiledTransform();
		try
		{
			xslCompiledTransform.Load(new XmlTextReader(new StringReader(xslt))
			{
				DtdProcessing = DtdProcessing.Ignore,
				XmlResolver = null
			}, new XsltSettings(), null);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7644047u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, ULSPrefix + "Exception loading xslt transform: {0}. {1}", ex, ex.Message);
			throw;
		}
		xsltTransform = xslCompiledTransform;
		return xslCompiledTransform;
	}
}
