using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Provides an informational response to programmatic requests for certain management operations for e-mail distribution groups.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RequestResponse
{
	private int RequestID;

	private string CommentText;

	private RequestStatus Status;

	private string _Alias;

	/// <summary>Gets or sets an ID number for the request.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents an ID number for the request. </returns>
	public int JobID
	{
		get
		{
			return RequestID;
		}
		set
		{
			RequestID = value;
		}
	}

	/// <summary>Gets or sets a comment about the request.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents a comment about the request. </returns>
	public string Comment
	{
		get
		{
			return CommentText;
		}
		set
		{
			CommentText = value;
		}
	}

	/// <summary>Gets or sets the current status of a request.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestStatus" /> that represents the status of a request. </returns>
	public RequestStatus JobStatus
	{
		get
		{
			return Status;
		}
		set
		{
			Status = value;
		}
	}

	/// <summary>Gets or sets the e-mail alias of the user or distribution group that the request is about.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the alias of a user or distribution group.</returns>
	public string Alias
	{
		get
		{
			return _Alias;
		}
		set
		{
			_Alias = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> class. </summary>
	public RequestResponse()
	{
		JobID = 0;
		Comment = null;
		JobStatus = RequestStatus.InternalError;
		_Alias = string.Empty;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.EmailIntegration.RequestResponse" /> class by using the specified ID of the request, a comment about the request, the status of the request, and the e-mail alias of the user or distribution group that the request is about. </summary>
	/// <param name="Id">The ID of the job; that is, the request.</param>
	/// <param name="ModComment">A comment about the request.</param>
	/// <param name="CurrentStatus">The current status of the request.</param>
	/// <param name="Alias">The e-mail alias of the user or distribution group that the request concerns.</param>
	public RequestResponse(int Id, string ModComment, RequestStatus CurrentStatus, string Alias)
	{
		JobID = Id;
		Comment = ModComment;
		JobStatus = CurrentStatus;
		_Alias = Alias;
	}
}
