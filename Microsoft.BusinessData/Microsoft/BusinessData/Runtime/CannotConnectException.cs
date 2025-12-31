using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when the Business Data Connectivity (BDC) service cannot successfully make a connection to the back-end business application.</summary>
[DataContract]
[Serializable]
public class CannotConnectException : RuntimeException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public CannotConnectException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public CannotConnectException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public CannotConnectException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected CannotConnectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221261;
	}

	/// <summary>Converts the exception object to a string.</summary>
	/// <returns>The exception object to a string.</returns>
	public override string ToString()
	{
		string text = Message + ((base.InnerException != null) ? (" (" + base.InnerException.Message + ")\n") : "\n");
		text = text + "\nStack Trace: " + StackTrace + "\n";
		if (base.InnerException != null)
		{
			text += "\n------------------------\n";
			text += "Inner Exception: \n";
			text = text + base.InnerException.ToString() + "\n";
		}
		return text;
	}
}
