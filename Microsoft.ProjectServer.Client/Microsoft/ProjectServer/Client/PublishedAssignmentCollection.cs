using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Represents a collection of published assignments.</summary>
[ScriptType("PS.PublishedAssignmentCollection", ServerTypeId = "{aadc0700-8e4a-4e01-a294-169ebf725997}")]
public class PublishedAssignmentCollection : ClientObjectCollection<PublishedAssignment>
{
	/// <summary>Creates an instance of the PublishedAssignmentCollection class.</summary>
	/// <param name="context">The client run-time context for using remote objects.</param>
	/// <param name="objectPath">The path of the object in the client context.</param>
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedAssignmentCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	/// <summary>Returns the published assignment that is specified by the <see cref="P:Microsoft.ProjectServer.Client.Assignment.Id" /> value.</summary>
	/// <returns>The published assignment.</returns>
	/// <param name="objectId">The string representation of the assignment GUID.</param>
	[Remote]
	public PublishedAssignment GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, PublishedAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, PublishedAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<string, PublishedAssignment>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		PublishedAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new PublishedAssignment(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public PublishedAssignment GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, PublishedAssignment> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, PublishedAssignment>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, PublishedAssignment>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		PublishedAssignment value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new PublishedAssignment(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}
}
