namespace Microsoft.ProjectServer.Client;

/// <summary>Specifies the mask sequence, which is the type of data for a lookup table.</summary>
public enum LookupTableMaskSequence
{
	/// <summary>Value=0. Number data expressed as a string.</summary>
	NUMBER_TEXT,
	/// <summary>Value=1. Uppercase character data.</summary>
	UPPERCASE,
	/// <summary>Value=2. Lowercase character data.</summary>
	LOWERCASE,
	/// <summary>Value=3. Mixed uppercase and lowercase character data.</summary>
	CHARACTERS,
	/// <summary>Value=4. Date data.</summary>
	DATE,
	/// <summary>Value=5. Cost data.</summary>
	COST,
	/// <summary>Value=6. Duration data.</summary>
	DURATION,
	/// <summary>Value=7. Decimal number data.</summary>
	NUMBER_DECIMAL,
	/// <summary>Value=8. Flag data (yes/no values).</summary>
	FLAG
}
