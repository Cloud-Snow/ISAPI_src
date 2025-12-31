namespace Microsoft.BusinessData.SystemSpecific;

/// <summary>Defines the scope of the throttling.</summary>
public enum ThrottleScope
{
	/// <summary>Global. (=0)</summary>
	Global,
	/// <summary>A database system type. (=1)</summary>
	Database,
	/// <summary>Web service system type. (=2)</summary>
	WebService,
	/// <summary>Windows Communication Foundation (WCF) system type. (=3)</summary>
	Wcf,
	/// <summary>A custom system type. (=4)</summary>
	Custom,
	OData
}
