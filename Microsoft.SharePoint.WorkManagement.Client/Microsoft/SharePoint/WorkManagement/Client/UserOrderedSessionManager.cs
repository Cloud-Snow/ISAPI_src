using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.UserOrderedSessionManager", ServerTypeId = "{d82117fb-e4aa-4ab8-b590-cb2be4b2f078}")]
public class UserOrderedSessionManager : ClientObject
{
	public UserOrderedSessionManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{d82117fb-e4aa-4ab8-b590-cb2be4b2f078}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserOrderedSessionManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public LocationOrientedUserOrderedSession CreateLocationOrientedSession()
	{
		ClientRuntimeContext context = base.Context;
		return new LocationOrientedUserOrderedSession(context, new ObjectPathMethod(context, base.Path, "CreateLocationOrientedSession", null));
	}

	[Remote]
	public UserOrderedSession CreateSession()
	{
		ClientRuntimeContext context = base.Context;
		return new UserOrderedSession(context, new ObjectPathMethod(context, base.Path, "CreateSession", null));
	}
}
