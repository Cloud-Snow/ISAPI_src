using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the status of trapping an event.</summary>
[SubsetCallableType]
public enum SPEventReceiverStatus
{
	/// <summary>The event is allowed to continue.</summary>
	Continue,
	/// <summary>The event is cancelled but no error message is displayed.</summary>
	CancelNoError,
	/// <summary>The event is cancelled and an error message is displayed.</summary>
	CancelWithError,
	[Obsolete("Default list forms are committed through asynchronous XmlHttpRequests, so redirect urls specified in this way aren't followed by default.  In order to force a list form to follow a cancelation redirect url, set the list form web part's CSRRenderMode property to CSRRenderMode.ServerRender")]
	[SubsetCallableIncludeObsoleteMember]
	CancelWithRedirectUrl
}
