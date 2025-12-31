using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Provides information about the person making one of the requests defined by the <see cref="T:Microsoft.SharePoint.EmailIntegration.IEmailHelperService" /> interface and his or her reasons for the request. </summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RequestInfo
{
	private string mstrRequestingUserEmail;

	private string mstrJustification;

	private Guid mRequestId;

	/// <summary>Gets or sets the e-mail address of the requestor.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the e-mail address of the requestor.</returns>
	public string RequestorEmail
	{
		get
		{
			return mstrRequestingUserEmail;
		}
		set
		{
			mstrRequestingUserEmail = value;
		}
	}

	/// <summary>Gets or sets the requestor's reasons for making the request.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the requestor's justification for his or her request.</returns>
	public string Justification
	{
		get
		{
			return mstrJustification;
		}
		set
		{
			mstrJustification = value;
		}
	}

	/// <summary>Reserved for future use. Do not use.</summary>
	public Guid RequestId
	{
		get
		{
			return mRequestId;
		}
		set
		{
			mRequestId = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestInfo" /> class. </summary>
	public RequestInfo()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestInfo" /> class that uses the specified requestor's e-mail address, justification, and ID. </summary>
	/// <param name="RequestorEmail">The e-mail address of the requestor.</param>
	/// <param name="BJustification">The requestor's reasons for making the request.</param>
	/// <param name="Id">A unique ID for the request.</param>
	public RequestInfo(string RequestorEmail, string BJustification, Guid Id)
	{
		this.RequestorEmail = RequestorEmail;
		Justification = BJustification;
		RequestId = Id;
	}
}
