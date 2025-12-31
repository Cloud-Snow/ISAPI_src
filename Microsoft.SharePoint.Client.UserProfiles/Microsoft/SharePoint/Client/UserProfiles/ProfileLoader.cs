using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.ProfileLoader", ServerTypeId = "{9c42543a-91b3-4902-b2fe-14ccdefb6e2b}")]
public class ProfileLoader : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProfileLoader(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public UserProfile GetUserProfile()
	{
		ClientRuntimeContext context = base.Context;
		return new UserProfile(context, new ObjectPathMethod(context, base.Path, "GetUserProfile", null));
	}

	[Remote]
	public static ProfileLoader GetProfileLoader(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ProfileLoader(context, new ObjectPathStaticMethod(context, "{9c42543a-91b3-4902-b2fe-14ccdefb6e2b}", "GetProfileLoader", null));
	}

	[Remote]
	public IEnumerable<string> CreatePersonalSiteEnqueueBulk(string[] emailIDs)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && emailIDs != null && emailIDs.Length > 200)
		{
			throw ClientUtility.CreateArgumentException("emailIDs");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "CreatePersonalSiteEnqueueBulk", new object[1] { emailIDs });
		context.AddQuery(clientAction);
		IEnumerable<string> enumerable = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>((IList<string>)enumerable));
		return enumerable;
	}

	[Remote]
	public static UserProfile GetOwnerUserProfile(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new UserProfile(context, new ObjectPathStaticMethod(context, "{9c42543a-91b3-4902-b2fe-14ccdefb6e2b}", "GetOwnerUserProfile", null));
	}
}
