using System.Runtime.Serialization;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the type of a <see cref="T:Microsoft.Office.Server.ApplicationRegistry.MetadataModel.MethodInstance" /> object.</summary>
[DataContract]
public enum MethodInstanceType
{
	/// <summary>Specifies MethodInstance objects of the type Finder that find one or more instances of an entity in a line-of-business system. These instances typically support filters to define the subset of instances to return. (=(byte)1)</summary>
	[EnumMember]
	Finder = 1,
	/// <summary>Specifies MethodInstance objects of the type SpecificFinder thatfind a single instance of an entity, given its primary identifiers. (=(byte)2)</summary>
	[EnumMember]
	SpecificFinder = 2,
	/// <summary>Specifies MethodInstance objects of type GenericInvoker that execute arbitrary bits of business logic on an entity. (=(byte)4)</summary>
	[EnumMember]
	GenericInvoker = 4,
	/// <summary>Enumerates all existing identities of an entity by returning EntityInstance with only an identity and the LastModifiedDate fields. (=(byte)5)</summary>
	[EnumMember]
	IdEnumerator = 5,
	/// <summary>Specifies a method that returns a scalar such as an Int, String, or other primitive type. This method tells the Business Data Catalog not to wrap the return value as an EntityInstance object. (=(byte)6)</summary>
	[EnumMember]
	Scalar = 6,
	/// <summary>Specifies a method that returns an array of access rights for the current user for an array of instances of an entity that is passed in as input. Each element of the array corresponds to the current user's rights for the corresponding EntityInstance object in the input. (=(byte) 7)</summary>
	[EnumMember]
	AccessChecker = 7,
	/// <summary>Creates an instance of the entity. (=(byte)8)</summary>
	[EnumMember]
	Creator = 8,
	/// <summary>Updates the entity instance. (=(byte)9)</summary>
	[EnumMember]
	Updater = 9,
	/// <summary>Deletes the entity instance. (=(byte)10)</summary>
	[EnumMember]
	Deleter = 10,
	/// <summary>Enumerates identities of entity instance that are changed, based on specified criteria. (=(byte)11)</summary>
	[EnumMember]
	ChangedIdEnumerator = 11,
	/// <summary>Enumerates identities of entity instances which are deleted, based on specified criteria. (=(byte)12)</summary>
	[EnumMember]
	DeletedIdEnumerator = 12,
	/// <summary>Finds associated entity instances. (=(byte)13)</summary>
	[EnumMember]
	AssociationNavigator = 13,
	/// <summary>Associates two entity instances. (=(byte)14)</summary>
	[EnumMember]
	Associator = 14,
	/// <summary>Removes the association between two entity instances. (=(byte)15)</summary>
	[EnumMember]
	Disassociator = 15,
	/// <summary>Executes an operation that returns a stream. (=(byte)16)</summary>
	[EnumMember]
	StreamAccessor = 16,
	/// <summary>Fetches a binary security descriptor for an instance of an entity. (=(byte)17)</summary>
	[EnumMember]
	BinarySecurityDescriptorAccessor = 17,
	/// <summary>Specifies MethodInstance objects of type BulkSpecificFinder that find multiple instances of an entity at one time, given their primary identifiers. (=(byte)20)</summary>
	[EnumMember]
	BulkSpecificFinder = 20,
	/// <summary>Represents a stereotype that returns the sets of identity values of all participants of the association, given one of the participants of the association. (=(byte)22)</summary>
	[EnumMember]
	BulkAssociatedIdEnumerator = 22,
	/// <summary>Specifies MethodInstance objects of type BulkAssociationNavigator that find destinations of an association for given sources. This field expects a set of source entity primary identifier(s). (=(byte)23)</summary>
	[EnumMember]
	BulkAssociationNavigator = 23,
	/// <summary>Enumerates all given identities of an entity by returning EntityInstance objects that have only an identifier and the LastModifiedDate fields. (=(byte)24)</summary>
	[EnumMember]
	BulkIdEnumerator = 24,
	[EnumMember]
	EventSubscriber = 25,
	[EnumMember]
	EventUnsubscriber = 26
}
