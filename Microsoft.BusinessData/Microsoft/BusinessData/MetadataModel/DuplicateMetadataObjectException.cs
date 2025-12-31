using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents an exception that is thrown when one or more metadata objects have field values that are equal in a context where this is not allowed.</summary>
[DataContract]
[Serializable]
public class DuplicateMetadataObjectException : InvalidMetadataObjectException
{
	/// <summary>Retrieves the message of the exception.</summary>
	/// <returns>The message string.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral));
				string text2 = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Name.ToString(CultureInfo.InvariantCulture) : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral));
				string text3 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.DuplicateMetadataObjectException), text3, text2, text, base.InvalidFieldName);
			}
			return base.Message;
		}
	}

	/// <summary>Initializes a new instance of the class.</summary>
	public DuplicateMetadataObjectException()
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class, which contains a reference to the metadata object that is causing the problem because it is a duplicate.</summary>
	/// <param name="duplicateMetadataObject">The duplicate metadata object.</param>
	/// <param name="duplicateFieldName">The field name on the metadata object that contains the duplicate value.</param>
	/// <param name="exh">The exception helper that assists in localization of the error message.</param>
	public DuplicateMetadataObjectException(IMetadataObject duplicateMetadataObject, string duplicateFieldName, IExceptionHelper exh)
		: base(duplicateMetadataObject, duplicateFieldName, exh)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The message string that describes the error.</param>
	public DuplicateMetadataObjectException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message, the duplicate metadata object instance, and the name of the field that contains the duplicate.</summary>
	/// <param name="message">The message string that describes the error.</param>
	/// <param name="duplicateMetadataObject">The duplicate metadata object.</param>
	/// <param name="duplicateFieldName">The field name on the metadata object that contains the duplicate value.</param>
	/// <param name="exh">The exception helper that assists in localization of the error message.</param>
	public DuplicateMetadataObjectException(string message, IMetadataObject duplicateMetadataObject, string duplicateFieldName, IExceptionHelper exh)
		: base(message, duplicateMetadataObject, duplicateFieldName, exh)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="message">The message string that describes the error.</param>
	/// <param name="inner">The exception that is the cause of the current exception.</param>
	public DuplicateMetadataObjectException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a specified error message, a reference to the inner exception that caused this exception, the duplicate metadata object instance, and the name of the field that contains the duplicate.</summary>
	/// <param name="message">The message string that describes the error.</param>
	/// <param name="inner">The exception that is the cause of the current exception.</param>
	/// <param name="duplicateMetadataObject">The duplicate metadata object.</param>
	/// <param name="duplicateFieldName">The field name on the metadata object that contains the duplicate value.</param>
	/// <param name="exh">The exception helper that assists in localization of the error message.</param>
	public DuplicateMetadataObjectException(string message, Exception inner, IMetadataObject duplicateMetadataObject, string duplicateFieldName, IExceptionHelper exh)
		: base(message, inner, duplicateMetadataObject, duplicateFieldName, exh)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with serialized data. </summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains textual information about the source or destination.</param>
	protected DuplicateMetadataObjectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221258;
	}

	/// <summary>Creates and returns a string representation of the current exception.</summary>
	/// <returns>A string that represents the current exception.</returns>
	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : "<unknown>");
			string text2 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text3 = "The " + text2 + " with Id '" + text + "' has a value in Field '" + base.InvalidFieldName + "' that is duplicated.";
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
