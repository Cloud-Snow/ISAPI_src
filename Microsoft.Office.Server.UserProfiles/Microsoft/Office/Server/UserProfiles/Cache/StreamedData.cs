using System;
using System.IO;
using System.Runtime.Serialization;
using System.ServiceModel;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles.Cache;

[DataContract]
internal sealed class StreamedData<T>
{
	[DataMember]
	public MemoryStream DataStream { get; set; }

	public StreamedData(T data)
	{
		try
		{
			DataStream = Serialize(data);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1702115433u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "StreamedData.StreamedData Exception: {0}", ex);
			Microsoft.Office.Server.UserProfiles.Cache.UnknownFault detail = new Microsoft.Office.Server.UserProfiles.Cache.UnknownFault(StringResourceManager.GetString("Exception_UserProfile_cs51"));
			throw new FaultException<Microsoft.Office.Server.UserProfiles.Cache.UnknownFault>(detail);
		}
	}

	private static MemoryStream Serialize(T data)
	{
		MemoryStream memoryStream = new MemoryStream();
		XmlTextWriter xmlTextWriter = new XmlTextWriter(memoryStream, Encoding.UTF8);
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(T));
		dataContractSerializer.WriteObject(xmlTextWriter, data);
		xmlTextWriter.Flush();
		memoryStream.Position = 0L;
		return memoryStream;
	}

	public T Deserialize()
	{
		if (DataStream == null)
		{
			return default(T);
		}
		XmlReader reader = XmlReader.Create(DataStream);
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(T));
		return (T)dataContractSerializer.ReadObject(reader);
	}
}
