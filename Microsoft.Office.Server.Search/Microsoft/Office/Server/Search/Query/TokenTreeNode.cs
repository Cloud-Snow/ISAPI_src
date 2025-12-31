using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Query;

internal class TokenTreeNode
{
	public enum TokenTypes
	{
		Word,
		CompoundWord,
		AltWord,
		Segment,
		InflectionalForm
	}

	private Dictionary<string, Microsoft.Office.Server.Search.Query.TokenTreeNode> _forms;

	public string Token { get; private set; }

	public int Position { get; private set; }

	public int Length { get; private set; }

	public TokenTypes TokenType { get; private set; }

	public int SrcPos { get; private set; }

	public int SrcLen { get; private set; }

	public List<Microsoft.Office.Server.Search.Query.TokenTreeNode> Segments { get; private set; }

	public IEnumerable<Microsoft.Office.Server.Search.Query.TokenTreeNode> Forms
	{
		get
		{
			if (_forms != null)
			{
				return _forms.Values;
			}
			return null;
		}
	}

	public Microsoft.Office.Server.Search.Query.TokenTreeNode Clone()
	{
		Microsoft.Office.Server.Search.Query.TokenTreeNode tokenTreeNode = new Microsoft.Office.Server.Search.Query.TokenTreeNode(Token, Position, Length, SrcPos, SrcLen, TokenType);
		if (Segments != null)
		{
			tokenTreeNode.Segments = new List<Microsoft.Office.Server.Search.Query.TokenTreeNode>();
			foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode segment in Segments)
			{
				Microsoft.Office.Server.Search.Query.TokenTreeNode item = segment.Clone();
				tokenTreeNode.Segments.Add(item);
			}
		}
		if (Forms != null)
		{
			tokenTreeNode._forms = new Dictionary<string, Microsoft.Office.Server.Search.Query.TokenTreeNode>();
			foreach (KeyValuePair<string, Microsoft.Office.Server.Search.Query.TokenTreeNode> form in _forms)
			{
				Microsoft.Office.Server.Search.Query.TokenTreeNode value = form.Value.Clone();
				tokenTreeNode._forms.Add(form.Key, value);
			}
		}
		return tokenTreeNode;
	}

	public TokenTreeNode(string token, int position, int length, int srcPos, int srcLen, TokenTypes tokenType)
	{
		Token = token;
		Position = position;
		TokenType = tokenType;
		Segments = null;
		Length = length;
		SrcPos = srcPos;
		SrcLen = srcLen;
		_forms = null;
	}

	public Microsoft.Office.Server.Search.Query.TokenTreeNode AddSegment(string segment, int segmentPosition, int srcPos, int srcLen)
	{
		if (Segments == null)
		{
			Segments = new List<Microsoft.Office.Server.Search.Query.TokenTreeNode>();
		}
		Microsoft.Office.Server.Search.Query.TokenTreeNode tokenTreeNode = new Microsoft.Office.Server.Search.Query.TokenTreeNode(segment, segmentPosition, 1, srcPos, srcLen, TokenTypes.Segment);
		Segments.Add(tokenTreeNode);
		Length = Segments.Count;
		return tokenTreeNode;
	}

	public Microsoft.Office.Server.Search.Query.TokenTreeNode AddForm(string form, bool fOriginalForm, int srcPos, int srcLen, TokenTypes tokenType)
	{
		if (form == Token)
		{
			return null;
		}
		if (_forms == null)
		{
			_forms = new Dictionary<string, Microsoft.Office.Server.Search.Query.TokenTreeNode>();
		}
		if (_forms.ContainsKey(form))
		{
			return null;
		}
		if (fOriginalForm)
		{
			string token = form;
			form = Token;
			Token = token;
		}
		Microsoft.Office.Server.Search.Query.TokenTreeNode tokenTreeNode = new Microsoft.Office.Server.Search.Query.TokenTreeNode(form, Position, Length, (srcPos == 0) ? SrcPos : srcPos, (srcLen == 0) ? SrcLen : srcLen, tokenType);
		_forms.Add(form, tokenTreeNode);
		return tokenTreeNode;
	}
}
