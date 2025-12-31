using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an exception thrown when BulkSpecificFinder returns fewer items than requested.</summary>
[DataContract]
[Serializable]
public class PartialBulkReadException : RuntimeException
{
	private ICollection<Identity> requested;

	private ICollection<Identity> received;

	/// <summary>Gets a list of Requested identities.</summary>
	/// <returns>The list of Requested identities.</returns>
	public IList<Identity> RequestedIdentities => new List<Identity>(requested);

	/// <summary>Gets a list of received identities.</summary>
	/// <returns>The list of received identities.</returns>
	public IList<Identity> ReceivedIdentities => new List<Identity>(received);

	/// <summary>Constructs a new instance of the class.</summary>
	public PartialBulkReadException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public PartialBulkReadException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public PartialBulkReadException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected PartialBulkReadException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		received = new List<Identity>();
		requested = new List<Identity>();
		if (info != null)
		{
			int @int = info.GetInt32("requestCount");
			for (int i = 0; i < @int; i++)
			{
				requested.Add(Identity.Deserialize(info.GetString(string.Format(CultureInfo.InvariantCulture, "inidentity{0}", new object[1] { i }))));
			}
			@int = info.GetInt32("receiveCount");
			for (int j = 0; j < @int; j++)
			{
				received.Add(Identity.Deserialize(info.GetString(string.Format(CultureInfo.InvariantCulture, "outidentity{0}", new object[1] { j }))));
			}
		}
	}

	/// <summary>Constructs a new instance of the class by using a message, the inner exception, and received and requested identities.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="requested">The requested identity collection, which represents the identities that are read.</param>
	/// <param name="received">The received identity collection, which represents the identities returned by the external system.</param>
	public PartialBulkReadException(string message, Exception inner, ICollection<Identity> requested, ICollection<Identity> received)
		: base(message, inner)
	{
		this.requested = requested;
		this.received = received;
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221269;
	}

	/// <summary>Gets object data.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info == null)
		{
			return;
		}
		info.AddValue("requestCount", requested.Count);
		int num = 0;
		foreach (Identity item in requested)
		{
			info.AddValue(string.Format(CultureInfo.InvariantCulture, "inidentity{0}", new object[1] { num }), item.Serialize());
			num++;
		}
		info.AddValue("receiveCount", received.Count);
		num = 0;
		foreach (Identity item2 in received)
		{
			info.AddValue(string.Format(CultureInfo.InvariantCulture, "outidentity{0}", new object[1] { num }), item2.Serialize());
			num++;
		}
	}
}
