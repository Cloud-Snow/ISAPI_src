using System;
using System.Collections.Specialized;

namespace Microsoft.SharePoint;

/// <summary>A structure containing a light weight SPAlert object and information needed to generate an alert message.</summary>
public struct SPAlertHandlerParams
{
	/// <summary>A light weight SPAlert object. </summary>
	public SPAlert a;

	/// <summary>Guid representing the ID of the site.</summary>
	public Guid siteId;

	/// <summary>Guid representing the ID of the Web site.</summary>
	public Guid webId;

	/// <summary>String representing the URL of the Web site.</summary>
	public string siteUrl;

	/// <summary>A string representing the Web Url.</summary>
	public string webUrl;

	/// <summary>Event data xml for the alert notification.</summary>
	public SPAlertEventData[] eventData;

	/// <summary>The string representing the handlerProperties as set in &lt;NotificationHandlerProperties&gt;.</summary>
	public string handlerProperties;

	/// <summary>String representing the HTML email body.</summary>
	public string body;

	/// <summary>Includes other email properties such as "from", "To", "reply-to", "Subject" (can be accessed using headers ["Subject"]).</summary>
	public StringDictionary headers;
}
