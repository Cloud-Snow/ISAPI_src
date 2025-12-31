using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using Microsoft.Office.Audit.Common;

namespace Microsoft.Office.Audit.Schema;

public class RecordSerializer : DisposableBase, IRecordSerializer
{
	private static readonly string CurrentProcessId;

	private static readonly string CurrentApplicationName;

	private static readonly DataContractJsonSerializerSettings dataContractJsonSerializerSettings;

	private readonly IRecordTypeResolver typeResolver;

	private readonly MemoryStream memoryStream;

	private readonly StreamWriter streamWriter;

	private readonly StreamReader streamReader;

	private readonly Dictionary<Type, DataContractJsonSerializer> serializers = new Dictionary<Type, DataContractJsonSerializer>(3);

	private readonly HMACSHA1 hmac;

	static RecordSerializer()
	{
		dataContractJsonSerializerSettings = new DataContractJsonSerializerSettings
		{
			IgnoreExtensionDataObject = false,
			MaxItemsInObjectGraph = 1000,
			EmitTypeInformation = EmitTypeInformation.Never,
			DateTimeFormat = new DateTimeFormat("s")
			{
				DateTimeStyles = (DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeUniversal)
			}
		};
		using Process process = Process.GetCurrentProcess();
		CurrentProcessId = process.Id.ToString(CultureInfo.InvariantCulture);
		CurrentApplicationName = ((process.StartInfo != null && process.StartInfo.EnvironmentVariables != null && process.StartInfo.EnvironmentVariables.ContainsKey("APP_POOL_ID")) ? string.Join("_", process.ProcessName, process.StartInfo.EnvironmentVariables["APP_POOL_ID"]) : process.ProcessName).ToLowerInvariant();
	}

	public RecordSerializer()
		: this(DefaultRecordTypeResolver.Instance)
	{
	}

	public RecordSerializer(IRecordTypeResolver typeResolver)
	{
		this.typeResolver = typeResolver;
		using DisposeGuard disposeGuard = default(DisposeGuard);
		byte[] key = new byte[64]
		{
			54, 80, 158, 10, 8, 176, 126, 23, 80, 252,
			214, 160, 152, 109, 250, 3, 144, 155, 7, 2,
			158, 134, 9, 50, 225, 209, 142, 23, 13, 7,
			49, 121, 59, 203, 47, 178, 33, 215, 93, 55,
			84, 55, 87, 229, 95, 154, 106, 126, 102, 71,
			56, 97, 49, 24, 185, 255, 16, 64, 186, 223,
			117, 203, 118, 96
		};
		hmac = new HMACSHA1(key, useManagedSha1: true);
		disposeGuard.Add(hmac);
		memoryStream = new MemoryStream();
		disposeGuard.Add(memoryStream);
		streamWriter = new StreamWriter(memoryStream);
		disposeGuard.Add(streamWriter);
		streamReader = new StreamReader(memoryStream);
		disposeGuard.Add(streamReader);
		disposeGuard.Success();
	}

	public string Write(BaseAuditRecord record)
	{
		record.Validate();
		DataContractJsonSerializer serializer = GetSerializer(record.GetType());
		streamReader.DiscardBufferedData();
		memoryStream.Seek(0L, SeekOrigin.Begin);
		memoryStream.SetLength(0L);
		serializer.WriteObject(memoryStream, record);
		memoryStream.Flush();
		memoryStream.Seek(0L, SeekOrigin.Begin);
		return streamReader.ReadToEnd();
	}

	public TObject Read<TObject>(string json)
	{
		DataContractJsonSerializer serializer = GetSerializer(typeof(TObject));
		return (TObject)Read(json, serializer);
	}

	public BaseAuditRecord Read(string json, AuditLogRecordType recordType)
	{
		DataContractJsonSerializer serializer = GetSerializer(recordType);
		return (BaseAuditRecord)Read(json, serializer);
	}

	protected override void InternalDispose(bool calledFromDispose)
	{
		if (calledFromDispose)
		{
			if (hmac != null)
			{
				hmac.Dispose();
			}
			if (streamReader != null)
			{
				streamReader.Dispose();
			}
			if (streamWriter != null)
			{
				streamWriter.Dispose();
			}
			if (memoryStream != null)
			{
				memoryStream.Dispose();
			}
		}
	}

	private object Read(string json, DataContractJsonSerializer serializer)
	{
		streamReader.DiscardBufferedData();
		memoryStream.Seek(0L, SeekOrigin.Begin);
		memoryStream.SetLength(0L);
		streamWriter.Write(json);
		streamWriter.Flush();
		memoryStream.Seek(0L, SeekOrigin.Begin);
		return serializer.ReadObject(memoryStream);
	}

	private DataContractJsonSerializer GetSerializer(Type recordType)
	{
		if (!serializers.TryGetValue(recordType, out var value))
		{
			value = new DataContractJsonSerializer(recordType, dataContractJsonSerializerSettings);
			serializers.Add(recordType, value);
		}
		return value;
	}

	private DataContractJsonSerializer GetSerializer(AuditLogRecordType recordTypeId)
	{
		Type auditRecordType = typeResolver.GetAuditRecordType(recordTypeId);
		return GetSerializer(auditRecordType);
	}
}
