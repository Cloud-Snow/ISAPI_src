using System;
using System.IO;
using System.Runtime.Serialization;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Microfeed;

internal static class DcsString<T>
{
	internal static string ToDcsString(T inputObj)
	{
		try
		{
			XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
			xmlWriterSettings.OmitXmlDeclaration = true;
			xmlWriterSettings.NamespaceHandling = NamespaceHandling.OmitDuplicates;
			XmlWriterSettings settings = xmlWriterSettings;
			StringBuilder stringBuilder = new StringBuilder();
			using XmlWriter xmlWriter = XmlWriter.Create(stringBuilder, settings);
			DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(T));
			dataContractSerializer.WriteObject(xmlWriter, inputObj);
			xmlWriter.Flush();
			return stringBuilder.ToString();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2171349u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "DcsString.ToDcsString {0}", ex.ToString());
			return null;
		}
	}

	internal static T FromDcsString(string inputStr)
	{
		try
		{
			if (!string.IsNullOrWhiteSpace(inputStr))
			{
				using (XmlReader reader = XmlReader.Create(new StringReader(inputStr)))
				{
					DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(T));
					return (T)dataContractSerializer.ReadObject(reader);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2171350u, ULSCat.msoulscat_SPS_Microfeeds, ULSTraceLevel.Unexpected, "DcsString.FromDcsString {0}", ex.ToString());
		}
		return default(T);
	}
}
