namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents an enumeration of possible types for the display of items in an activity feed.</summary>
public enum ContentType
{
	/// <summary>Specifies that the activity feed item should be returned as plain text, without any tagging or encoding.</summary>
	PlainText,
	/// <summary>Specifies that the activity feed item should be HTML-encoded and, if necessary, tagged with the appropriate HTML tags (such as for hyperlinks and ordered lists).</summary>
	Html
}
