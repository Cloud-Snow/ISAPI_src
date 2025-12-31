using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Administration;
using Microsoft.SharePoint.BusinessData.MetadataModel.Constants;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.SharedService;

[DataContract(Name = "ParameterStruct", Namespace = "Microsoft.SharePoint.BusinessData")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ParameterStruct : MetadataObjectStruct
{
	[DataMember]
	private byte ordinalNumber;

	[DataMember]
	private DirectionType direction;

	[DataMember]
	private uint methodId;

	[DataMember]
	private uint rootTypeDescriptorId;

	public byte OrdinalNumber
	{
		get
		{
			return ordinalNumber;
		}
		set
		{
			ordinalNumber = value;
		}
	}

	public DirectionType Direction
	{
		get
		{
			return direction;
		}
		set
		{
			direction = value;
		}
	}

	public uint MethodId
	{
		get
		{
			return methodId;
		}
		set
		{
			methodId = value;
		}
	}

	public uint RootTypeDescriptorId
	{
		get
		{
			return rootTypeDescriptorId;
		}
		set
		{
			rootTypeDescriptorId = value;
		}
	}

	internal override MetadataObjectAccessor Accessor => ParameterAccessor.Value;

	internal ParameterStruct()
	{
		Direction = DirectionType.In;
	}

	public ParameterStruct(Parameter parameter)
		: base(parameter)
	{
		if (parameter == null)
		{
			throw new ArgumentNullException("parameter");
		}
		OrdinalNumber = parameter.OrdinalNumber;
		Direction = parameter.Direction;
		MethodId = parameter.Method.Id;
		Microsoft.SharePoint.BusinessData.Administration.TypeDescriptor rootTypeDescriptor = parameter.RootTypeDescriptor;
		if (rootTypeDescriptor != null)
		{
			RootTypeDescriptorId = rootTypeDescriptor.Id;
		}
		else
		{
			RootTypeDescriptorId = 0u;
		}
	}

	public ParameterStruct(uint id, string name, bool isCached, int version, byte ordinalNumber, DirectionType direction, uint methodId, uint rootTypeDescriptorId, Guid partitionId)
		: base(id, name, isCached, version, partitionId)
	{
		OrdinalNumber = ordinalNumber;
		Direction = direction;
		MethodId = methodId;
		RootTypeDescriptorId = rootTypeDescriptorId;
	}

	internal override bool TypeMatches(MetadataObjectConstants.MetadataObjectType type)
	{
		return type == MetadataObjectConstants.MetadataObjectType.Parameter;
	}

	internal override void ResolveParentInternal(DbSessionWrapper dbSessionWrapper)
	{
		ParameterStruct parameterStruct = (ParameterStruct)ParameterAccessor.Value.GetMetadataObjectById(base.Id, base.PartitionId, dbSessionWrapper);
		methodId = parameterStruct.methodId;
	}
}
