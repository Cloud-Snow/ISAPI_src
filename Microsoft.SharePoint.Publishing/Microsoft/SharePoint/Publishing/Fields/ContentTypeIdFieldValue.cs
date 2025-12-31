using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents the field value class for a <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldType" /> object.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentTypeIdFieldValue : SPFieldMultiColumnValue
{
	private const int NumberOfFields = 2;

	/// <summary>Returns true if the field value is empty.</summary>
	/// <returns>A bool indicating whether the value is empty.</returns>
	public bool IsEmpty => string.IsNullOrEmpty(base[1]);

	/// <summary>Returns the ID corresponding to this instance.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> structure.</returns>
	public SPContentTypeId Id => new SPContentTypeId(base[1]);

	internal string StoredName => base[0];

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> class.</summary>
	public ContentTypeIdFieldValue()
		: base(2)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> class.</summary>
	/// <param name="value">Initialization value.</param>
	public ContentTypeIdFieldValue(string value)
		: base(value)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Fields.ContentTypeIdFieldValue" /> class.</summary>
	/// <param name="contentType">Initialization value.</param>
	public ContentTypeIdFieldValue(SPContentType contentType)
		: base(2)
	{
		CommonUtilities.ConfirmNotNull(contentType, "contentType");
		base[1] = contentType.Id.ToString();
		base[0] = contentType.Name;
	}
}
