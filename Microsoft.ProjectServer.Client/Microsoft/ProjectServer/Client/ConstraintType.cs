namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the constraint type for a task.</summary>
public enum ConstraintType
{
	/// <summary>Value=-1. The task constraint type is not specified. This constant is used in place of a DBNull value.</summary>
	NotSpecified,
	/// <summary>Value=0. As soon as possible (ASAP). This is the default value.</summary>
	AsSoonAsPossible,
	/// <summary>Value=1. As late as possible (ALAP).</summary>
	AsLateAsPossible,
	/// <summary>Value=2. Must start on (MSO).</summary>
	MustStartOn,
	/// <summary>Value=3. Must finish on (MFO).</summary>
	MustFinishOn,
	/// <summary>Value=4. Start no earlier than (SNET).</summary>
	StartNoEarlierThan,
	/// <summary>Value=5. Start no later than (SNLT).</summary>
	StartNoLaterThan,
	/// <summary>Value=6. Finish no earlier than (FNET).</summary>
	FinishNoEarlierThan,
	/// <summary>Value=7. Finish no later than (FNLT).</summary>
	FinishNoLaterThan
}
