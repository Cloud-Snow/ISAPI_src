using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.MetadataModel.Constants;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SharedService;

[DataContract(Name = "LobSystemStruct", Namespace = "Microsoft.SharePoint.BusinessData")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LobSystemStruct : MetadataObjectStruct, IParseContextLobSystem, IParseContextMetadataObject
{
	[DataMember]
	private SystemType systemType;

	public SystemType SystemType
	{
		get
		{
			return systemType;
		}
		set
		{
			systemType = value;
		}
	}

	internal override MetadataObjectAccessor Accessor => LobSystemAccessor.Value;

	internal LobSystemStruct()
	{
		SystemType = SystemType.Database;
	}

	public LobSystemStruct(Microsoft.SharePoint.BusinessData.Administration.LobSystem lobSystem)
		: base(lobSystem)
	{
		if (lobSystem == null)
		{
			throw new ArgumentNullException("lobSystem");
		}
		SystemType = lobSystem.SystemType;
	}

	public LobSystemStruct(uint id, string name, bool isCached, int version, SystemType systemType, Guid partitionId)
		: base(id, name, isCached, version, partitionId)
	{
		SystemType = systemType;
	}

	internal override bool TypeMatches(MetadataObjectConstants.MetadataObjectType type)
	{
		return type == MetadataObjectConstants.MetadataObjectType.LobSystem;
	}

	internal override void ResolveParentInternal(DbSessionWrapper dbSessionWrapper)
	{
	}
}
