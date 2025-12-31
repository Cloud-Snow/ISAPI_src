using System;
using System.Runtime.Serialization;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Describes flags for a type descriptor, such as whether the type descriptor is read-only, or whether the type descriptor is used as a field in a creator view.</summary>
[DataContract]
[Flags]
public enum TypeDescriptorFlags : short
{
	/// <summary>Specifies that there are no flags for the type descriptor. (=0x0)</summary>
	[EnumMember]
	None = 0,
	/// <summary>Determines whether this TypeDescriptor is used as a field in a creator view. (=0x1)</summary>
	[EnumMember]
	CreatorField = 1,
	/// <summary>Determines whether this TypeDescriptor object is used as an updatable field in a related SpecificFinder view. (=0x2)</summary>
	[EnumMember]
	UpdaterField = 2,
	/// <summary>Determines whether this TypeDescriptor object is used as a field in a related SpecificFinder object view for update purposes, where the expected value of the field is the original value just before the update is applied. (=0x4)</summary>
	[EnumMember]
	PreUpdaterField = 4,
	/// <summary>Specifies an output parameter's TypeDescriptor object to denote that the child represents a structure in which this TypeDescriptor is a collection. This field is unset on an input parameter's TypeDescriptor to construct an initialized list of input values through default values specified for each child TypeDescriptor. (=0x8)</summary>
	[EnumMember]
	IsCollection = 8,
	/// <summary>Denotes whether the element that corresponds to the TypeDescriptor object can be altered during an update operation. (=0x1)</summary>
	[EnumMember]
	ReadOnly = 0x10,
	/// <summary>Denotes whether the element corresponding to the TypeDescriptor object is used in computing the hash value that represents whether or not there are changes to the EntityInstance. (=0x20)</summary>
	[EnumMember]
	Significant = 0x20,
	[EnumMember]
	IsSortInput = 0x40
}
