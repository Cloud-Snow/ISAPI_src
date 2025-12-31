using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>This interface is used for exposing settings of document converters to the user.</summary>
[Obsolete("This interface is obsolete - use the specialized Office services instead for conversions", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IDocumentConverterControl
{
	/// <summary>Gets or sets the content type of the source document for the document converter control.</summary>
	/// <returns>The content type of the source document for the document converter control.</returns>
	SPContentType ContentType { get; set; }

	/// <summary>Gets a value that determines whether this document converter requires configuration.</summary>
	/// <returns>A Boolean value that represents whether this document converter requires configuration.</returns>
	bool RequiresConfiguration { get; }

	/// <summary>Gets or sets the document converter settings as an XML string.</summary>
	/// <returns>An XML string that represents the document converter settings.</returns>
	string ConverterSettings { get; set; }

	/// <summary>Gets the name of the section on the page in which this document converter control displays.</summary>
	/// <returns>Name of the section on the page in which this document converter control displays.</returns>
	string SectionDisplayTitle { get; }
}
