using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities;
using Microsoft.Office.Server.Search.DelveApi.REST;
using Newtonsoft.Json;

namespace Microsoft.Office.Server.Search.DelveApi.DataModel;

[DataContract]
internal class User : IVersionable<Microsoft.Office.Server.Search.DelveApi.DataModel.User>
{
	private ulong actorId;

	private string id;

	private List<string> extraEmails;

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string Id
	{
		get
		{
			return id;
		}
		set
		{
			id = value;
			actorId = ulong.Parse(value, CultureInfo.InvariantCulture);
		}
	}

	[DataMember]
	public string FullName { get; set; }

	[DataMember]
	public string Email { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public virtual string OfficeLocation { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string JobTitle { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string ProfileImageAddress { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public double? SocialWeight { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string WorkPhone { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string SipAddress { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public string AccountName { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public Microsoft.Office.Server.Search.DelveApi.DataModel.UserActivity RecentActivity { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> Managers { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> Directs { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> Peers { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> WorkingWith { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> CommonColleagues { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.User> RelatedPeople { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.Board> Boards { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> DelveInfeed { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> DelveModified { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> DelveTrending { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<Microsoft.Office.Server.Search.DelveApi.DataModel.ContentItem> DelveRelated { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public bool HasOptedOut { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public virtual string Department { get; set; }

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public IList<string> ExtraEmails
	{
		get
		{
			if (extraEmails != null)
			{
				return extraEmails;
			}
			if (string.IsNullOrEmpty(WorkEmail))
			{
				return null;
			}
			List<string> list = new List<string>();
			list.Add(WorkEmail);
			return list;
		}
	}

	[DataMember]
	[JsonProperty(DefaultValueHandling = DefaultValueHandling.Ignore)]
	public Guid AadObjectId { get; set; }

	internal ulong ActorId
	{
		get
		{
			return actorId;
		}
		set
		{
			actorId = value;
			id = value.ToString(CultureInfo.InvariantCulture);
		}
	}

	internal bool IsMe { get; set; }

	internal int SortRank { get; set; }

	internal string WorkEmail { get; set; }

	public User()
	{
	}

	public User(Microsoft.Office.Server.Search.DelveApi.DataModel.User user)
	{
		CopyFrom(user);
	}

	public User(Microsoft.Office.Server.Search.DelveApi.DataModel.InternalTypes.AadGraphEntities.AadGraphUser aadGraphUser)
	{
		FullName = aadGraphUser.DisplayName;
		Email = aadGraphUser.Mail;
		AadObjectId = aadGraphUser.ObjectId;
	}

	protected void CopyFrom(Microsoft.Office.Server.Search.DelveApi.DataModel.User user)
	{
		Id = user.Id;
		HasOptedOut = user.HasOptedOut;
		FullName = user.FullName;
		Email = user.Email;
		OfficeLocation = user.OfficeLocation;
		Department = user.Department;
		JobTitle = user.JobTitle;
		ProfileImageAddress = user.ProfileImageAddress;
		SocialWeight = user.SocialWeight;
		RecentActivity = user.RecentActivity;
		SortRank = user.SortRank;
		WorkEmail = user.WorkEmail;
		AadObjectId = user.AadObjectId;
		WorkPhone = user.WorkPhone;
		SipAddress = user.SipAddress;
		AccountName = user.AccountName;
		if (user.extraEmails != null)
		{
			extraEmails = new List<string>(user.extraEmails);
		}
		Directs = ((user.Directs == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.Directs));
		CommonColleagues = ((user.CommonColleagues == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.CommonColleagues));
		WorkingWith = ((user.WorkingWith == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.WorkingWith));
		Peers = ((user.Peers == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.Peers));
		Managers = ((user.Managers == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.Managers));
		RelatedPeople = ((user.RelatedPeople == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.User>(user.RelatedPeople));
		Boards = ((user.Boards == null) ? null : new List<Microsoft.Office.Server.Search.DelveApi.DataModel.Board>(user.Boards));
	}

	public Microsoft.Office.Server.Search.DelveApi.DataModel.User ToVersion(int version)
	{
		if (version == 1)
		{
			return this;
		}
		throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.UnsupportedVersionRequested, "Unsupported version requested.", HttpStatusCode.NotAcceptable);
	}

	public void AddExtraEmail(string email)
	{
		if (extraEmails == null)
		{
			extraEmails = new List<string>();
		}
		extraEmails.Add(email);
	}
}
