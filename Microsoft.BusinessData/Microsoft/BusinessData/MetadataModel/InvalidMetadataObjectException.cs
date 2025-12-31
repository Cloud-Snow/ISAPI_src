using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the exception that is thrown if the metadata object you are trying to access or create is not valid.</summary>
[Serializable]
public class InvalidMetadataObjectException : MetadataException
{
	private string invalidFieldName = "";

	private IMetadataObject invalidMetadataObject;

	/// <summary>Represents the field that is not valid.</summary>
	/// <returns>The field name string that is not valid.</returns>
	public string InvalidFieldName
	{
		get
		{
			if (string.IsNullOrEmpty(invalidFieldName) && ExceptionHelper != null)
			{
				invalidFieldName = ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral);
			}
			return invalidFieldName;
		}
		set
		{
			invalidFieldName = value;
		}
	}

	/// <summary>Represents the metadata object that is not valid.</summary>
	/// <returns>The metadata object.</returns>
	public IMetadataObject InvalidMetadataObject
	{
		get
		{
			return invalidMetadataObject;
		}
		set
		{
			invalidMetadataObject = value;
		}
	}

	/// <summary>Represents the exception message.</summary>
	/// <returns>The message string.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				string text = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral));
				string text2 = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Name.ToString(CultureInfo.InvariantCulture) : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral));
				string text3 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.InvalidMetadataObjectException), text3, text2, text, InvalidFieldName);
			}
			return base.Message;
		}
	}

	/// <summary>Constructs a new instance of the class.</summary>
	public InvalidMetadataObjectException()
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using a metadata object, a field name, and an exception helper.</summary>
	/// <param name="metadataObject">The metadata object that is not valid.</param>
	/// <param name="fieldName">The field name that is not valid.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataObjectException(IMetadataObject metadataObject, string fieldName, IExceptionHelper exh)
		: base(null, exh)
	{
		Initialize(metadataObject, fieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message string.</summary>
	/// <param name="message">The message string.</param>
	public InvalidMetadataObjectException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using a message, a metadata object, a field name, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="metadataObject">The metadata object.</param>
	/// <param name="fieldName">The field name that is not valid.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataObjectException(string message, IMetadataObject metadataObject, string fieldName, IExceptionHelper exh)
		: base(message, null, exh)
	{
		Initialize(metadataObject, fieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public InvalidMetadataObjectException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using a message, the inner exception, the metadata object that is not valid, the field name that is not valid, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="invalidMetadataObject">The metadata object that is not valid.</param>
	/// <param name="invalidFieldName">The field name that is not valid.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public InvalidMetadataObjectException(string message, Exception inner, IMetadataObject invalidMetadataObject, string invalidFieldName, IExceptionHelper exh)
		: base(message, inner, null, exh)
	{
		Initialize(invalidMetadataObject, invalidFieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected InvalidMetadataObjectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			invalidFieldName = info.GetString("invalidMetadataInvalidFieldId");
		}
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Returns the object serialization and streaming data.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("invalidMetadataInvalidFieldId", invalidFieldName);
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221254;
	}

	/// <summary>Converts the exception object to a string.</summary>
	/// <returns>A string representing the object.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : "<unknown>");
			string text2 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text3 = "The " + text2 + " with Id '" + text + "' has an invalid value in Field '" + InvalidFieldName + "'.";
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

	/// <summary>Initializes the exception object.</summary>
	/// <param name="metadataObject">The metadata object.</param>
	/// <param name="fieldName">The field name.</param>
	protected void Initialize(IMetadataObject metadataObject, string fieldName)
	{
		if (metadataObject != null)
		{
			base.MetadataObjectType = metadataObject.GetType();
			InvalidMetadataObject = metadataObject;
		}
		if (!string.IsNullOrEmpty(fieldName))
		{
			InvalidFieldName = fieldName;
		}
	}
}
