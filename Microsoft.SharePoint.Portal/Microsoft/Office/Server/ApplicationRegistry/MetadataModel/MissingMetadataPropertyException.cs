using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>This exception is thrown if a metadata object definition is missing a required property.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MissingMetadataPropertyException : MetadataException
{
	public MissingMetadataPropertyException()
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="metadataObjectType"></param>
	public MissingMetadataPropertyException(Type metadataObjectType)
		: base(metadataObjectType)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	public MissingMetadataPropertyException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="metadataObjectType"></param>
	public MissingMetadataPropertyException(string message, Type metadataObjectType)
		: base(message, metadataObjectType)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public MissingMetadataPropertyException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="metadataObjectType"></param>
	public MissingMetadataPropertyException(string message, Exception inner, Type metadataObjectType)
		: base(message, inner, metadataObjectType)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected MissingMetadataPropertyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (GetType().Equals(typeof(MissingMetadataPropertyException)))
		{
			LogEvent();
		}
	}
}
