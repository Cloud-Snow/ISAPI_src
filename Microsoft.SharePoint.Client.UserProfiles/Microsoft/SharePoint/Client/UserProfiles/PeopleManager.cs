using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.PeopleManager", ServerTypeId = "{cf560d69-0fdb-4489-a216-b6b47adf8ef8}")]
public class PeopleManager : ClientObject
{
	[Remote]
	public string EditProfileLink
	{
		get
		{
			CheckUninitializedProperty("EditProfileLink");
			return (string)base.ObjectData.Properties["EditProfileLink"];
		}
	}

	[Remote]
	public bool IsMyPeopleListPublic
	{
		get
		{
			CheckUninitializedProperty("IsMyPeopleListPublic");
			return (bool)base.ObjectData.Properties["IsMyPeopleListPublic"];
		}
	}

	public PeopleManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{cf560d69-0fdb-4489-a216-b6b47adf8ef8}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PeopleManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "EditProfileLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EditProfileLink"] = reader.ReadString();
			break;
		case "IsMyPeopleListPublic":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsMyPeopleListPublic"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}

	[Remote]
	public ClientArrayResult<string> GetFollowedTags(int cTagsToFetch)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetFollowedTags", new object[1] { cTagsToFetch });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}

	[Remote]
	public static HashTagCollection GetTrendingTags(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new HashTagCollection(context, new ObjectPathStaticMethod(context, "{cf560d69-0fdb-4489-a216-b6b47adf8ef8}", "GetTrendingTags", null));
	}

	[Remote]
	public PersonProperties GetMyProperties()
	{
		ClientRuntimeContext context = base.Context;
		return new PersonProperties(context, new ObjectPathMethod(context, base.Path, "GetMyProperties", null));
	}

	[Remote]
	public PersonProperties GetPropertiesFor(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		return new PersonProperties(context, new ObjectPathMethod(context, base.Path, "GetPropertiesFor", new object[1] { accountName }));
	}

	[Remote]
	public ClientResult<string> GetUserProfilePropertyFor(string accountName, string propertyName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUserProfilePropertyFor", new object[2] { accountName, propertyName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public IEnumerable<string> GetUserProfilePropertiesFor(UserProfilePropertiesForUser propertiesForUser)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUserProfilePropertiesFor", new object[1] { propertiesForUser });
		context.AddQuery(clientAction);
		IEnumerable<string> enumerable = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>((IList<string>)enumerable));
		return enumerable;
	}

	[Remote]
	public ClientObjectList<PersonProperties> GetMySuggestions()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<PersonProperties>(context, new ObjectPathMethod(context, base.Path, "GetMySuggestions", null));
	}

	[Remote]
	public void HideSuggestion(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "HideSuggestion", new object[1] { accountName });
		context.AddQuery(query);
	}

	[Remote]
	public void Follow(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Follow", new object[1] { accountName });
		context.AddQuery(query);
	}

	[Remote]
	public void StopFollowing(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "StopFollowing", new object[1] { accountName });
		context.AddQuery(query);
	}

	[Remote]
	public void FollowTag(Guid value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "FollowTag", new object[1] { value });
		context.AddQuery(query);
	}

	[Remote]
	public void StopFollowingTag(Guid value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "StopFollowingTag", new object[1] { value });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> AmIFollowing(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AmIFollowing", new object[1] { accountName });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<bool> IsFollowing(ClientRuntimeContext context, string possibleFollowerAccountName, string possibleFolloweeAccountName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{cf560d69-0fdb-4489-a216-b6b47adf8ef8}", "IsFollowing", new object[2] { possibleFollowerAccountName, possibleFolloweeAccountName });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientObjectList<PersonProperties> GetPeopleFollowedByMe()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<PersonProperties>(context, new ObjectPathMethod(context, base.Path, "GetPeopleFollowedByMe", null));
	}

	[Remote]
	public ClientObjectList<PersonProperties> GetPeopleFollowedBy(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<PersonProperties>(context, new ObjectPathMethod(context, base.Path, "GetPeopleFollowedBy", new object[1] { accountName }));
	}

	[Remote]
	public ClientObjectList<PersonProperties> GetMyFollowers()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<PersonProperties>(context, new ObjectPathMethod(context, base.Path, "GetMyFollowers", null));
	}

	[Remote]
	public ClientObjectList<PersonProperties> GetFollowersFor(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<PersonProperties>(context, new ObjectPathMethod(context, base.Path, "GetFollowersFor", new object[1] { accountName }));
	}

	[Remote]
	public ClientResult<bool> AmIFollowedBy(string accountName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "AmIFollowedBy", new object[1] { accountName });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SetSingleValueProfileProperty(string accountName, string propertyName, string propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetSingleValueProfileProperty", new object[3] { accountName, propertyName, propertyValue });
		context.AddQuery(query);
	}

	[Remote]
	public void SetMultiValuedProfileProperty(string accountName, string propertyName, IList<string> propertyValues)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetMultiValuedProfileProperty", new object[3] { accountName, propertyName, propertyValues });
		context.AddQuery(query);
	}

	[Remote]
	public void SetMyProfilePicture(Stream picture)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetMyProfilePicture", new object[1] { picture });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> GetDefaultDocumentLibrary(string accountName, bool createSiteIfNotExists, PersonalSiteCreationPriority siteCreationPriority)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDefaultDocumentLibrary", new object[3] { accountName, createSiteIfNotExists, siteCreationPriority });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
