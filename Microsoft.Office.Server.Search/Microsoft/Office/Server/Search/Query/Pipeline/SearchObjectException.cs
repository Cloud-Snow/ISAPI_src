using System;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Query.Pipeline;

[Serializable]
public abstract class SearchObjectException : Exception, ISerializable
{
	public override string Message => Microsoft.Office.Server.Search.StringResourceManager.GetString(ErrorMessageId);

	private Microsoft.Office.Server.Search.LocStringId ErrorMessageId { get; set; }

	internal SearchObjectException(Microsoft.Office.Server.Search.LocStringId messageId)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(messageId))
	{
		ErrorMessageId = messageId;
	}

	protected SearchObjectException(SerializationInfo info, StreamingContext context)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		string text = info.GetString("ErrorMessageId");
		if (Enum.TryParse<Microsoft.Office.Server.Search.LocStringId>(text, out var result))
		{
			ErrorMessageId = result;
			return;
		}
		ULS.SendTraceTag(922529u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchObjectException was deserialized with an invalid ErrorMessageId ({0})", text);
	}

	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.AddValue("ErrorMessageId", ErrorMessageId.ToString());
	}
}
