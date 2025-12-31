using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class ExceptionHelper : IExceptionHelper, ISerializable
{
	private static IExceptionHelper instance = new ExceptionHelper();

	public static IExceptionHelper Instance => instance;

	private ExceptionHelper()
	{
	}

	internal ExceptionHelper(SerializationInfo info, StreamingContext context)
	{
	}

	public string GetLocalizedMessage(StandardExceptionMessageTags tag)
	{
		return tag switch
		{
			StandardExceptionMessageTags.BdcException => Resources.ResourceManager.GetString("ApplicationRegistry_BdcException_GenericError"), 
			StandardExceptionMessageTags.GenericMetadataObjectException => Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_DefaultMessage"), 
			StandardExceptionMessageTags.InvalidMetadataObjectException => Resources.ResourceManager.GetString("ApplicationRegistry_InvalidMetadataObjectException_DefaultMessage"), 
			StandardExceptionMessageTags.DuplicateMetadataObjectException => Resources.ResourceManager.GetString("ApplicationRegistry_DuplicateMetadataObjectException_DefaultMessage"), 
			StandardExceptionMessageTags.ExceededMetadataObjectLimitException => Resources.ResourceManager.GetString("ApplicationRegistry_ExceededMetadataObjectLimitException_DefaultMessage"), 
			StandardExceptionMessageTags.InvalidMetadataObjectPropertyException => Resources.ResourceManager.GetString("ApplicationRegistry_InvalidMetadataPropertyException_DefaultMessage"), 
			StandardExceptionMessageTags.MetadataObjectNotFoundException => Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectNotFoundException_DefaultMessage"), 
			StandardExceptionMessageTags.AccessDeniedException => Resources.ResourceManager.GetString("ApplicationRegistry_AccessDeniedException_Message"), 
			StandardExceptionMessageTags.UnknownLiteral => Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), 
			StandardExceptionMessageTags.MetadataObjectLiteral => Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_MetadataObject"), 
			_ => null, 
		};
	}

	public void LogEvent(string message)
	{
	}

	public void TraceMessage(string traceMessage)
	{
	}

	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public void GetObjectData(SerializationInfo info, StreamingContext context)
	{
	}
}
