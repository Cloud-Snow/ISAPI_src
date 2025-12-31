using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using Microsoft.Ceres.ContentEngine.Services.ContentPush;
using Microsoft.Ceres.ContentEngine.Services.ContentPush.Manager;

namespace Microsoft.Office.Server.Search.Analytics.ContentPushStore;

internal static class DbSerializer
{
	private const int GuidByteLength = 16;

	internal static byte[] Serialize(ProcessingDocument doc)
	{
		MemoryStream memoryStream = new MemoryStream();
		BinaryWriter binaryWriter = new BinaryWriter(memoryStream);
		byte[] buffer = doc.ExternalId.Tenant.ToByteArray();
		binaryWriter.Write(buffer);
		binaryWriter.Write(doc.ExternalId.Identifier);
		binaryWriter.Write(doc.InternalId);
		binaryWriter.Write((int)doc.Operation);
		using (MemoryStream memoryStream2 = new MemoryStream())
		{
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			binaryFormatter.Serialize(memoryStream2, doc.Values);
			byte[] array = memoryStream2.ToArray();
			binaryWriter.Write(array.Length);
			binaryWriter.Write(array);
		}
		return memoryStream.ToArray();
	}

	internal static ProcessingDocument Deserialize(Stream stream)
	{
		BinaryReader binaryReader = new BinaryReader(stream);
		Document document = new Document();
		Guid tenantId = new Guid(binaryReader.ReadBytes(16));
		string externalId = binaryReader.ReadString();
		document.Key = new ExternalKey(tenantId, externalId);
		long id = binaryReader.ReadInt64();
		Operation operation = (Operation)binaryReader.ReadInt32();
		document.Operation = operation;
		int count = binaryReader.ReadInt32();
		byte[] buffer = binaryReader.ReadBytes(count);
		using (MemoryStream serializationStream = new MemoryStream(buffer, writable: false))
		{
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			IDictionary<string, object> values = (IDictionary<string, object>)binaryFormatter.Deserialize(serializationStream);
			document.Values = values;
		}
		return new ProcessingDocument(id, document);
	}
}
