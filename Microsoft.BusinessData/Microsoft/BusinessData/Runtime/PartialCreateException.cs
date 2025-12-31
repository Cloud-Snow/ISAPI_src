using System;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Represents an exception thrown when a CreateWithFields operation needs to execute both Create and UpdateMethodInstances, and execution of UpdateMehtodInstance has failed.</summary>
[DataContract]
[Serializable]
public class PartialCreateException : RuntimeException
{
	private Identity identity;

	/// <summary>Gets the runtime identity.</summary>
	/// <returns>The runtime identity.</returns>
	public Identity Identity => identity;

	/// <summary>Constructs a new instance of the class.</summary>
	public PartialCreateException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public PartialCreateException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public PartialCreateException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected PartialCreateException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			string text = info.GetString("identity");
			if (!string.IsNullOrEmpty(text))
			{
				identity = Identity.Deserialize(text);
			}
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221268;
	}

	/// <summary>Constructs a new instance of the class by using a message, the inner exception, and the runtime identity.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="identity">The runtime identity.</param>
	public PartialCreateException(string message, Exception inner, Identity identity)
		: base(message, inner)
	{
		this.identity = identity;
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			if (Identity != null)
			{
				info.AddValue("identity", Identity.Serialize());
			}
			else
			{
				info.AddValue("identity", null);
			}
		}
	}
}
