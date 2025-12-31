using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents a base exception class that is thrown when the runtime engine encounters miscellaneous issues with Business Connectivity Services (BCS) metadata.</summary>
[Serializable]
public class MetadataException : BdcException
{
	private Type metadataObjectType;

	/// <summary>Gets or sets the type of the metadata object that caused the exception.</summary>
	/// <returns>The metadata object that caused the exception.</returns>
	public Type MetadataObjectType
	{
		get
		{
			return metadataObjectType;
		}
		set
		{
			metadataObjectType = value;
		}
	}

	/// <summary>Represents the error message.</summary>
	/// <returns>The error message.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.GenericMetadataObjectException), new object[2]
				{
					base.Message,
					(metadataObjectType.Name != null) ? metadataObjectType.Name : ""
				});
			}
			return base.Message;
		}
	}

	/// <summary>Initializes a new instance of the class.</summary>
	public MetadataException()
	{
		metadataObjectType = null;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with the metadata object type and an exception helper.</summary>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataException(Type metadataObjectType, IExceptionHelper exh)
		: base(exh)
	{
		this.metadataObjectType = metadataObjectType;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public MetadataException(string message)
		: base(message)
	{
		metadataObjectType = null;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message, metadata object type, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataException(string message, Type metadataObjectType, IExceptionHelper exh)
		: base(message, exh)
	{
		this.metadataObjectType = metadataObjectType;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public MetadataException(string message, Exception inner)
		: base(message, inner)
	{
		metadataObjectType = null;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message, the inner exception, the metadataObjectType object, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataException(string message, Exception inner, Type metadataObjectType, IExceptionHelper exh)
		: base(message, inner, exh)
	{
		this.metadataObjectType = metadataObjectType;
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected MetadataException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			metadataObjectType = (Type)info.GetValue("metadataObjectTypeId", typeof(Type));
		}
		if (GetType().Equals(typeof(MetadataException)))
		{
			LogEvent();
		}
	}

	/// <summary>Serializes the information about the metadata object that caused the exception.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("metadataObjectTypeId", metadataObjectType);
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221253;
	}

	/// <summary>Converts the exception object to a string.</summary>
	/// <returns>The exception object string.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = Message + "\n(Exception thrown by MetadataObject of Type '" + metadataObjectType.Name + "')";
			text = text + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text += "\n------------------------\n";
				text += "Inner Exception: \n";
				text = text + base.InnerException.ToString() + "\n";
			}
			return text;
		}
		return base.ToString();
	}

	internal void LogEvent()
	{
		if (ExceptionHelper != null)
		{
			ExceptionHelper.LogEvent(Message);
		}
	}
}
