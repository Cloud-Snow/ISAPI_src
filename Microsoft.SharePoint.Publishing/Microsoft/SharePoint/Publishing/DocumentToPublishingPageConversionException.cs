using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the exception that is thrown when documents are being converted to publishing pages and errors occur during the conversion process.</summary>
[Obsolete("This class is obsolete - use the specialized Office services instead for conversions", false)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DocumentToPublishingPageConversionException : Exception
{
	private const string SerializeNameResult = "transformResult";

	private const string SerializeNameWarnings = "transformWarnings";

	private SPFileConversionResult result;

	private string transformerWarnings;

	private PublishingPage newPage;

	/// <summary>Gets the result code of a transform error.</summary>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public SPFileConversionResult TransformResultCode => result;

	/// <summary>Gets an HTML-encoded string, with warnings, that has been returned from the transformer.</summary>
	/// <returns>An HTML-encoded string.</returns>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public string TransformWarnings => transformerWarnings;

	/// <summary>Gets a page that has been created because the conversion completed with warnings.</summary>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public PublishingPage TransformedPage => newPage;

	/// <summary>Serializes the specified object.</summary>
	/// <param name="info">The data needed to serialize or deserialize an object.</param>
	/// <param name="context">The source and destination of the serialized stream, and an additional caller-defined context.</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		CommonUtilities.ConfirmNotNull(info, "info");
		info.AddValue("transformResult", checked((uint)result));
		info.AddValue("transformWarnings", transformerWarnings);
		base.GetObjectData(info, context);
	}

	private DocumentToPublishingPageConversionException(SerializationInfo si, StreamingContext sc)
		: base(si, sc)
	{
		result = (SPFileConversionResult)checked((int)si.GetUInt32("transformResult"));
		transformerWarnings = si.GetString("transformResult");
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.DocumentToPublishingPageConversionException" /> object.</summary>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public DocumentToPublishingPageConversionException()
	{
		result = SPFileConversionResult.NotAvailable;
	}

	/// <summary>Wraps an exception message and another message.</summary>
	/// <param name="s">The exception message</param>
	/// <param name="e">The inner exception</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public DocumentToPublishingPageConversionException(string s, Exception e)
		: base(s, e)
	{
		result = SPFileConversionResult.NotAvailable;
	}

	/// <summary>Gets the constructor that conveys an error message.</summary>
	/// <param name="s">The error message.</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public DocumentToPublishingPageConversionException(string s)
		: base(s)
	{
		result = SPFileConversionResult.NotAvailable;
	}

	/// <summary>Conveys a message about a conversion failure that resulted from a failure in the document conversion framework.</summary>
	/// <param name="s">The exception message.</param>
	/// <param name="result">The result that was returned.</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public DocumentToPublishingPageConversionException(string s, SPFileConversionResult result)
		: base(s)
	{
		this.result = result;
	}

	/// <summary>Conveys an exception message that relates that the conversion has completed, with warnings, and the publishing page was created.</summary>
	/// <param name="s">The exception message.</param>
	/// <param name="warnings">The HTML-encoded string from the document converter.</param>
	/// <param name="page">The page that is created.</param>
	[Obsolete("This member is obsolete - use the specialized Office services instead for conversions", false)]
	public DocumentToPublishingPageConversionException(string s, string warnings, PublishingPage page)
		: base(s)
	{
		result = SPFileConversionResult.Success;
		transformerWarnings = warnings;
		newPage = page;
	}
}
