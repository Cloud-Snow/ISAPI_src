using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains a set of properties that are logged as analysis data whenever a <see cref="T:Microsoft.Office.Server.SocialData.SocialRating" /> is set.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FeedbackData
{
	private string browserSessionId = string.Empty;

	private object customData;

	private Guid feedbackAnswerId = Guid.Empty;

	private int feedbackAnswerNumericEquivalent;

	private string feedbackAnswerText = string.Empty;

	private string feedbackControlCulture = string.Empty;

	private Guid feedbackIdentifier = Guid.Empty;

	private Guid feedbackQuestionId = Guid.Empty;

	private string feedbackQuestionText = string.Empty;

	private bool isUserSatisfactionAnswer;

	private Guid queryId = Guid.Empty;

	private string ratedAssetId = string.Empty;

	private string ratedAssetTitle = string.Empty;

	private byte sampleRate;

	private Guid ratedAssetWebId = Guid.Empty;

	private Guid siteId = Guid.Empty;

	private string userId = string.Empty;

	private string userDepartment = string.Empty;

	private string userTitle = string.Empty;

	private string userVerbatim = string.Empty;

	public string BrowserSessionId
	{
		get
		{
			return browserSessionId;
		}
		set
		{
			browserSessionId = value;
		}
	}

	public object CustomData
	{
		get
		{
			return customData;
		}
		set
		{
			customData = value;
		}
	}

	public Guid FeedbackAnswerId
	{
		get
		{
			return feedbackAnswerId;
		}
		set
		{
			feedbackAnswerId = value;
		}
	}

	public int FeedbackAnswerNumericEquivalent
	{
		get
		{
			return feedbackAnswerNumericEquivalent;
		}
		set
		{
			feedbackAnswerNumericEquivalent = value;
		}
	}

	public string FeedbackAnswerText
	{
		get
		{
			return feedbackAnswerText;
		}
		set
		{
			feedbackAnswerText = value;
		}
	}

	public string FeedbackControlCulture
	{
		get
		{
			return feedbackControlCulture;
		}
		set
		{
			feedbackControlCulture = value;
		}
	}

	public Guid FeedbackIdentifier
	{
		get
		{
			return feedbackIdentifier;
		}
		set
		{
			feedbackIdentifier = value;
		}
	}

	public Guid FeedbackQuestionId
	{
		get
		{
			return feedbackQuestionId;
		}
		set
		{
			feedbackQuestionId = value;
		}
	}

	public string FeedbackQuestionText
	{
		get
		{
			return feedbackQuestionText;
		}
		set
		{
			feedbackQuestionText = value;
		}
	}

	public bool IsUserSatisfactionAnswer
	{
		get
		{
			return isUserSatisfactionAnswer;
		}
		set
		{
			isUserSatisfactionAnswer = value;
		}
	}

	public Guid QueryId
	{
		get
		{
			return queryId;
		}
		set
		{
			queryId = value;
		}
	}

	public string RatedAssetId
	{
		get
		{
			return ratedAssetId;
		}
		set
		{
			ratedAssetId = value;
		}
	}

	public string RatedAssetTitle
	{
		get
		{
			return ratedAssetTitle;
		}
		set
		{
			ratedAssetTitle = value;
		}
	}

	public byte SampleRate
	{
		get
		{
			return sampleRate;
		}
		set
		{
			sampleRate = value;
		}
	}

	public Guid RatedAssetWebId
	{
		get
		{
			return ratedAssetWebId;
		}
		set
		{
			ratedAssetWebId = value;
		}
	}

	public Guid SiteId
	{
		get
		{
			return siteId;
		}
		set
		{
			siteId = value;
		}
	}

	public string UserId
	{
		get
		{
			return userId;
		}
		set
		{
			userId = value;
		}
	}

	public string UserDepartment
	{
		get
		{
			return userDepartment;
		}
		set
		{
			userDepartment = value;
		}
	}

	public string UserTitle
	{
		get
		{
			return userTitle;
		}
		set
		{
			userTitle = value;
		}
	}

	public string UserVerbatim
	{
		get
		{
			return userVerbatim;
		}
		set
		{
			userVerbatim = value;
		}
	}

	public FeedbackData()
	{
	}
}
