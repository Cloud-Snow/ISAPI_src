using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Flags a misspelled or repeated word.</summary>
public struct FlaggedWord
{
	/// <summary>Gets the misspelled word.</summary>
	public string word;

	/// <summary>Gets the type of the error: either a misspelling or a repeated word.</summary>
	public SpellingErrorType type;

	/// <summary>Identifies the location in the input where the word begins.</summary>
	public int offset;

	internal FlaggedWord(string chunk, SpellChecker.NativeMethods.STextRange range, SpellingErrorType errorType)
	{
		word = new string(chunk.ToCharArray(range.Start, range.Length));
		type = errorType;
		offset = range.Start;
	}

	internal FlaggedWord(SpellerInputBuffer inputBuffer, SpellingErrorType errorType)
	{
		checked
		{
			word = inputBuffer.pwsz.Substring((int)inputBuffer.ichStart, (int)inputBuffer.CchUse);
			offset = (int)inputBuffer.ichStart;
			type = errorType;
		}
	}
}
