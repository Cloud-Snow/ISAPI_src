using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the exception that is thrown when the number of metadata objects of a particular type that are loaded into the cache exceeds a predefined limit, or if the number of metadata objects related to another metadata object exceeds a predefined limit.</summary>
[DataContract]
[Serializable]
public class ExceededMetadataObjectLimitException : MetadataException
{
	[DataMember]
	private int limit;

	/// <summary>Gets or sets the numerical limit that was exceeded.</summary>
	/// <returns>The numerical value of the limit.</returns>
	public int Limit
	{
		get
		{
			return limit;
		}
		set
		{
			limit = value;
		}
	}

	/// <summary>Gets the exception message.</summary>
	/// <returns>The exception message.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.ExceededMetadataObjectLimitException), new object[1] { text });
			}
			return base.Message;
		}
	}

	/// <summary>Initializes a new instance of the class.</summary>
	public ExceededMetadataObjectLimitException()
	{
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with the metadata object .NET Framework Type and the numerical limit that was exceeded.</summary>
	/// <param name="metadataObjectType">The type of metadata object involved in the limit violation.</param>
	/// <param name="limit">The numerical value of the limit.</param>
	/// <param name="exh">The exception helper that assists in the localization of the error message.</param>
	public ExceededMetadataObjectLimitException(Type metadataObjectType, int limit, IExceptionHelper exh)
		: base(metadataObjectType, exh)
	{
		this.limit = limit;
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The message that describes the error.</param>
	public ExceededMetadataObjectLimitException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message, the metadata object .NET Framework Type, and the numerical limit that was exceeded.</summary>
	/// <param name="message">The message that describes the error.</param>
	/// <param name="metadataObjectType">The type of metadata object involved in the limit violation.</param>
	/// <param name="limit">The numerical value of the limit.</param>
	/// <param name="exh">The exception helper that helps localization of the error message.</param>
	public ExceededMetadataObjectLimitException(string message, Type metadataObjectType, int limit, IExceptionHelper exh)
		: base(message, metadataObjectType, exh)
	{
		this.limit = limit;
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The message that describes the error.</param>
	/// <param name="inner">The exception that is the cause of the current exception.</param>
	public ExceededMetadataObjectLimitException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message, a reference to the inner exception that caused this exception, the metadata object .NET Framework Type, and the numerical limit that was exceeded.</summary>
	/// <param name="message">The message that describes the error.</param>
	/// <param name="inner">The exception that is the cause of the current exception.</param>
	/// <param name="metadataObjectType">The type of metadata object involved in the limit violation.</param>
	/// <param name="limit">The numerical value of the limit.</param>
	/// <param name="exh">The exception helper that assists in the localization of the error message.</param>
	public ExceededMetadataObjectLimitException(string message, Exception inner, Type metadataObjectType, int limit, IExceptionHelper exh)
		: base(message, inner, metadataObjectType, exh)
	{
		this.limit = limit;
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with serialized data. </summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains textual information about the source or destination.</param>
	protected ExceededMetadataObjectLimitException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			limit = info.GetInt32("exceededMetadataObjectLimitId");
		}
		if (GetType().Equals(typeof(ExceededMetadataObjectLimitException)))
		{
			LogEvent();
		}
	}

	/// <summary>Gets the object data by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains textual information about the source or destination.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("exceededMetadataObjectLimitId", limit);
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221259;
	}

	/// <summary>Creates and returns a string representation of the current exception object.</summary>
	/// <returns>The string representation of the current exception object.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text2 = "<unknown>";
			string text3 = text + " exceeded an internal limit of '" + text2 + "'";
			text3 = text3 + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text3 += "\n------------------------\n";
				text3 += "Inner Exception: \n";
				text3 = text3 + base.InnerException.ToString() + "\n";
			}
			return text3;
		}
		return base.ToString();
	}
}
