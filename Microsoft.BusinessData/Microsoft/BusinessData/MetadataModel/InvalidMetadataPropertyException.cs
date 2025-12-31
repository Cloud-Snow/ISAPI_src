using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the exception that is thrown if a metadata property is not valid.</summary>
[DataContract]
[Serializable]
public class InvalidMetadataPropertyException : MetadataException
{
	[DataMember]
	private string invalidPropertyName = "";

	[DataMember]
	private string metadataObjectName = "";

	/// <summary>Represents the name of the property that is not valid.</summary>
	/// <returns>The name of the property that is not valid.</returns>
	public string InvalidPropertyName
	{
		get
		{
			if (string.IsNullOrEmpty(invalidPropertyName) && ExceptionHelper != null)
			{
				invalidPropertyName = ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral);
			}
			return invalidPropertyName;
		}
		set
		{
			invalidPropertyName = value;
		}
	}

	/// <summary>Gets or sets the name of the metadata object that contains the property that is not valid.</summary>
	/// <returns>The name of the metadata object.</returns>
	public string MetadataObjectName
	{
		get
		{
			if (string.IsNullOrEmpty(metadataObjectName) && ExceptionHelper != null)
			{
				metadataObjectName = ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral);
			}
			return metadataObjectName;
		}
		set
		{
			metadataObjectName = value;
		}
	}

	/// <summary>Gets the exception message string.</summary>
	/// <returns>The exception message.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.InvalidMetadataObjectPropertyException), new object[3] { MetadataObjectName, text, InvalidPropertyName });
			}
			return base.Message;
		}
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public InvalidMetadataPropertyException()
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using the metadata object type and an exception helper.</summary>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataPropertyException(Type metadataObjectType, IExceptionHelper exh)
		: base(metadataObjectType, exh)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using the property name that is not valid, a metadata object name, a metadata object type, and an exception helper.</summary>
	/// <param name="invalidPropertyName">The property name that is not valid.</param>
	/// <param name="metadataObjectName">The metadata object name.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataPropertyException(string invalidPropertyName, string metadataObjectName, Type metadataObjectType, IExceptionHelper exh)
		: base(metadataObjectType, exh)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public InvalidMetadataPropertyException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message, a property name that is not valid, a metadata object name, a metadata object type, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="invalidPropertyName">The property name that is not valid.</param>
	/// <param name="metadataObjectName">The metadata object name.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataPropertyException(string message, string invalidPropertyName, string metadataObjectName, Type metadataObjectType, IExceptionHelper exh)
		: base(message, metadataObjectType, exh)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public InvalidMetadataPropertyException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message, an inner exception, a property name that is not valid, a metadata object name, a metadata object type, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="invalidPropertyName">The property name that is not valid.</param>
	/// <param name="metadataObjectName">The metadata object name.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataPropertyException(string message, Exception inner, string invalidPropertyName, string metadataObjectName, Type metadataObjectType, IExceptionHelper exh)
		: base(message, inner, metadataObjectType, exh)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The serialization context.</param>
	protected InvalidMetadataPropertyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			invalidPropertyName = info.GetString("invalidPropertyName");
			metadataObjectName = info.GetString("metadataObjectName");
		}
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Retrieves object serialization and streaming data.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("invalidPropertyName", invalidPropertyName);
			info.AddValue("metadataObjectName", metadataObjectName);
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221255;
	}

	/// <summary>Converts the object to a string.</summary>
	/// <returns>The object as a string.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage && ExceptionHelper != null)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
			string text2 = string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.InvalidMetadataObjectPropertyException), new object[3] { MetadataObjectName, text, InvalidPropertyName });
			text2 = text2 + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text2 += "\n------------------------\n";
				text2 += "Inner Exception: \n";
				text2 = text2 + base.InnerException.ToString() + "\n";
			}
			return text2;
		}
		return base.ToString();
	}
}
