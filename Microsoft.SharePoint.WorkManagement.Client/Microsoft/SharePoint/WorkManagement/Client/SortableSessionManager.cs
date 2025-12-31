using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.SortableSessionManager", ServerTypeId = "{924b1779-998e-4c60-a291-78edebc3c202}")]
public class SortableSessionManager : ClientObject
{
	public SortableSessionManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{924b1779-998e-4c60-a291-78edebc3c202}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SortableSessionManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public LocationOrientedSortableSession CreateLocationOrientedSession()
	{
		ClientRuntimeContext context = base.Context;
		return new LocationOrientedSortableSession(context, new ObjectPathMethod(context, base.Path, "CreateLocationOrientedSession", null));
	}

	[Remote]
	public SortableSession CreateSession()
	{
		ClientRuntimeContext context = base.Context;
		return new SortableSession(context, new ObjectPathMethod(context, base.Path, "CreateSession", null));
	}
}
