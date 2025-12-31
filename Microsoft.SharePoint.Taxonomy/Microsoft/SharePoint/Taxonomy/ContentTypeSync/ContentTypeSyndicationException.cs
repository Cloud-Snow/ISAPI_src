using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync;

/// <summary>Represents an exception that occurs during content type syndication.</summary>
[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentTypeSyndicationException : Exception
{
	private SyndicationStatus errorStatus;

	internal SyndicationStatus ErrorStatus => errorStatus;

	internal ContentTypeSyndicationException(SyndicationStatus status, string message)
		: base(message)
	{
		errorStatus = status;
	}

	public ContentTypeSyndicationException()
	{
	}

	/// <param name="message"></param>
	public ContentTypeSyndicationException(string message)
		: base(message)
	{
	}

	/// <param name="message"></param>
	/// <param name="innerException"></param>
	public ContentTypeSyndicationException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private ContentTypeSyndicationException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.LinkDemand, Flags = SecurityPermissionFlag.SerializationFormatter)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		CommonUtilities.ConfirmNotNull(info, "info");
		info.AddValue("SyndicationStatus", errorStatus);
		base.GetObjectData(info, context);
	}
}
