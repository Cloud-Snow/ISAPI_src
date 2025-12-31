using System;
using System.Runtime.Serialization;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Specifies the exception that is thrown when a particular metadata object instance does not have an expected property.</summary>
[DataContract]
[Serializable]
public class MissingMetadataPropertyException : MetadataException
{
	/// <summary>Constructs a new instance of the class.</summary>
	public MissingMetadataPropertyException()
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with the metadata object type and an exception helper.</summary>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MissingMetadataPropertyException(Type metadataObjectType, IExceptionHelper exh)
		: base(metadataObjectType, exh)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public MissingMetadataPropertyException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message, the metadata object type, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MissingMetadataPropertyException(string message, Type metadataObjectType, IExceptionHelper exh)
		: base(message, metadataObjectType, exh)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public MissingMetadataPropertyException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message, the inner exception, the metadata object type, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MissingMetadataPropertyException(string message, Exception inner, Type metadataObjectType, IExceptionHelper exh)
		: base(message, inner, metadataObjectType, exh)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected MissingMetadataPropertyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221257;
	}
}
