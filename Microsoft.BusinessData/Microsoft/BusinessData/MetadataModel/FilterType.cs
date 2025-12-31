using System.Runtime.Serialization;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the enumeration that identifies the type of the filter descriptor.</summary>
[DataContract]
public enum FilterType
{
	/// <summary>The back-end system uses the value of this filter to limit the returned items to the result of a comparison (=1).</summary>
	[EnumMember]
	Comparison = 1,
	/// <summary>The value of the filter will be used to identify the last item obtained by the caller in an enumeration (=3).</summary>
	[EnumMember]
	LastId = 3,
	/// <summary>The back-end system uses the value of this filter to limit the returned items (=4).</summary>
	[EnumMember]
	Limit = 4,
	/// <summary>The value of the filter will be used to specify the number of the page that is requested (=5).</summary>
	[EnumMember]
	PageNumber = 5,
	/// <summary>The value of the filter will be used to pass SSO password (=6).</summary>
	[EnumMember]
	Password = 6,
	/// <summary>The value of the filter will be used to pass SSO ticket (=8).</summary>
	[EnumMember]
	SsoTicket = 8,
	/// <summary>The value of the filter will be used to send time information (=9).</summary>
	[EnumMember]
	Timestamp = 9,
	/// <summary>The value of the filter will be used to pass identity of the current user (=10).</summary>
	[EnumMember]
	UserContext = 10,
	/// <summary>The value of the filter will be used to send a single sign-on (SSO) username (=11).</summary>
	[EnumMember]
	Username = 11,
	[EnumMember]
	UserProfile = 12,
	/// <summary>The back-end system uses the value of this filter to limit the returned items to the result of a comparison based on a wildcarded string (=13).</summary>
	[EnumMember]
	Wildcard = 13,
	/// <summary>The value of the filter will be sent to back-end. The semantics in which the value will be used by the back-end are unknown (=14).</summary>
	[EnumMember]
	Input = 14,
	/// <summary>The value of this filter will represent a result returned by the back-end after execution. The semantics of this value are unknown (=15).</summary>
	[EnumMember]
	Output = 15,
	/// <summary>The value of this filter is sent to back-end and the value will represent a result returned by the back-end after execution. The semantics of this value are unknown (=16).</summary>
	[EnumMember]
	InputOutput = 16,
	/// <summary>The value of the filter will be used to set and get anchor values when the back-end supports batching (=17).</summary>
	[EnumMember]
	Batching = 17,
	/// <summary>The value of the filter will be used to identify when there is no more data in a batching function (=18).</summary>
	[EnumMember]
	BatchingTermination = 18,
	/// <summary>The value of the filter that will be used to send callers locale to the back-end (=19).</summary>
	[EnumMember]
	UserCulture = 19,
	[EnumMember]
	ActivityId = 20,
	[EnumMember]
	Sorting = 21
}
