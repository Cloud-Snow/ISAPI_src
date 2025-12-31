using System;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Audiences to which the contents of a given AuthoringContainer can be exposed.</summary>
[Flags]
public enum AuthoringContainerDisplays : long
{
	/// <summary>Display the contents of the container only to authors of the Web site.</summary>
	AuthorsOnly = 0L,
	/// <summary>Display the contents of the container only to readers of the Web site.</summary>
	ReadersOnly = 1L
}
