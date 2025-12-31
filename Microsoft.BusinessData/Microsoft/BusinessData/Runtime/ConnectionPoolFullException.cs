using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when a connection cannot be obtained because the connection pool is full.</summary>
[DataContract]
[Serializable]
public class ConnectionPoolFullException : RuntimeException
{
	private ILobSystemInstance systeminstance;

	private int PoolSize = -1;

	/// <summary>Constructs a new instance of the class.</summary>
	public ConnectionPoolFullException()
	{
	}

	/// <summary>Constructs a new instance of the class by using the message string parameter.</summary>
	/// <param name="message">The message string.</param>
	public ConnectionPoolFullException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public ConnectionPoolFullException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by setting the value of the Lob system instance and the pool size  mentioned in the parameter passed to the constructor.</summary>
	/// <param name="instance">The Lob system instance.</param>
	/// <param name="poolsize">The pool size.</param>
	public ConnectionPoolFullException(ILobSystemInstance instance, int poolsize)
	{
		systeminstance = instance;
		PoolSize = poolsize;
	}

	/// <summary>Constructs a new instance of the class by using the pool size mentioned in the parameter passed to the constructor.</summary>
	/// <param name="poolsize">The pool size.</param>
	public ConnectionPoolFullException(int poolsize)
	{
		PoolSize = poolsize;
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected ConnectionPoolFullException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			PoolSize = info.GetInt32("connectionPoolPoolSizeId");
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221262;
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("connectionPoolPoolSizeId", PoolSize);
	}

	/// <summary>Converts the exception object to a string.</summary>
	/// <returns>The string that represents exception object.</returns>
	public override string ToString()
	{
		if (systeminstance == null)
		{
			return string.Format(CultureInfo.CurrentCulture, "{0} PoolSize={1}", new object[2] { base.Message, PoolSize });
		}
		return string.Format(CultureInfo.CurrentCulture, "{0} System={1}(id={2}) PoolSize={3}", base.Message, systeminstance.Name, systeminstance.Id, PoolSize);
	}
}
