namespace Microsoft.Office.Server.Audience;

/// <summary>Specifies the operations that can be performed on an audience that has more than one rule.</summary>
public enum AudienceGroupOperation
{
	/// <summary>Indicates a NOGROUP operation on the rules. There is only one rule for this audience.</summary>
	AUDIENCE_NOGROUP_OPERATION,
	/// <summary>Indicates an OR operation on the rules.</summary>
	AUDIENCE_OR_OPERATION,
	/// <summary>Indicates an AND operation on the rules.</summary>
	AUDIENCE_AND_OPERATION,
	/// <summary>Indicates an MIX operation on the rules, which means there are both AND and OR operations.</summary>
	AUDIENCE_MIX_OPERATION
}
