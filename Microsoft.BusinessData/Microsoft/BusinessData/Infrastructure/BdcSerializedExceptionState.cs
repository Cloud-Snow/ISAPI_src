using System;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;

namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents the Business Data Catalog run-time exceptions that are thrown, including run-time exceptions for metadata.</summary>
[DataContract]
public class BdcSerializedExceptionState
{
	[DataMember]
	internal byte[] SerializedException;

	/// <summary>Converts a <see cref="T:Microsoft.BusinessData.Infrastructure.BdcException" /> object to a <see cref="T:Microsoft.BusinessData.Infrastructure.BdcSerializedExceptionState" /> object that can be transmitted over a Windows Communication Foundation (WCF) connection.</summary>
	/// <param name="exception">The Business Data Catalog exception.</param>
	public static BdcSerializedExceptionState GetState(BdcException exception)
	{
		if (exception == null)
		{
			throw new ArgumentNullException("exception");
		}
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		BdcSerializedExceptionState bdcSerializedExceptionState = new BdcSerializedExceptionState();
		using MemoryStream memoryStream = new MemoryStream();
		binaryFormatter.Serialize(memoryStream, exception);
		bdcSerializedExceptionState.SerializedException = memoryStream.GetBuffer();
		return bdcSerializedExceptionState;
	}

	/// <summary>Throws the exception again.</summary>
	public void Rethrow()
	{
		if (SerializedException == null)
		{
			throw new InvalidOperationException();
		}
		BinaryFormatter binaryFormatter = new BinaryFormatter();
		BdcException ex;
		using (MemoryStream memoryStream = new MemoryStream())
		{
			byte[] serializedException = SerializedException;
			memoryStream.Write(serializedException, 0, serializedException.Length);
			memoryStream.Seek(0L, SeekOrigin.Begin);
			ex = binaryFormatter.Deserialize(memoryStream) as BdcException;
		}
		throw ex;
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public BdcSerializedExceptionState()
	{
	}
}
