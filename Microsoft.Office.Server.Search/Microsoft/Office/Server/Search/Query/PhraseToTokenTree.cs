using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Ceres.Common.Utils.SeekableTextReader;
using Microsoft.Ceres.NlpBase.WordBreaker;

namespace Microsoft.Office.Server.Search.Query;

internal class PhraseToTokenTree
{
	public enum TraversalContinuation
	{
		ContinueAll,
		StopForms,
		StopSegments,
		StopFormsAndSegments
	}

	public delegate TraversalContinuation OnTokenNode(Microsoft.Office.Server.Search.Query.TokenTreeNode tokenNode);

	private StemmerContext stmContext;

	private string wbLanguage;

	private StemmerType stemmerType;

	public List<Microsoft.Office.Server.Search.Query.TokenTreeNode> Tokens { get; private set; }

	public int Length { get; private set; }

	private void AddStemmedForms(Microsoft.Office.Server.Search.Query.TokenTreeNode node)
	{
		using SeekableStringReader reader = new SeekableStringReader(node.Token);
		foreach (string item in StemmerService.Instance.Stem(stmContext, reader, wbLanguage, stemmerType))
		{
			node.AddForm(item.ToUpperInvariant(), fOriginalForm: false, 0, 0, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.InflectionalForm);
		}
	}

	public void ForEachNode(bool fIncludeInflections, OnTokenNode onNodeFunction)
	{
		TraverseTokenList(Tokens, fIncludeInflections, onNodeFunction);
	}

	private void TraverseTokenList(IEnumerable<Microsoft.Office.Server.Search.Query.TokenTreeNode> tokens, bool fIncludeInflections, OnTokenNode onNodeFunction)
	{
		foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode token in tokens)
		{
			if (fIncludeInflections || token.TokenType != Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.InflectionalForm)
			{
				bool flag = true;
				bool flag2 = true;
				switch (onNodeFunction(token))
				{
				case TraversalContinuation.StopForms:
					flag = false;
					break;
				case TraversalContinuation.StopSegments:
					flag2 = false;
					break;
				case TraversalContinuation.StopFormsAndSegments:
					flag = (flag2 = false);
					break;
				}
				if ((token.TokenType == Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.AltWord || token.TokenType == Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.InflectionalForm) && !flag)
				{
					break;
				}
				if (token.Forms != null && flag)
				{
					TraverseTokenList(token.Forms, fIncludeInflections, onNodeFunction);
				}
				if (token.Segments != null && flag2)
				{
					TraverseTokenList(token.Segments, fIncludeInflections, onNodeFunction);
				}
			}
		}
	}

	public Microsoft.Office.Server.Search.Query.PhraseToTokenTree Clone()
	{
		Microsoft.Office.Server.Search.Query.PhraseToTokenTree phraseToTokenTree = new Microsoft.Office.Server.Search.Query.PhraseToTokenTree();
		phraseToTokenTree.stmContext = stmContext;
		phraseToTokenTree.stemmerType = stemmerType;
		phraseToTokenTree.wbLanguage = wbLanguage;
		phraseToTokenTree.Tokens = new List<Microsoft.Office.Server.Search.Query.TokenTreeNode>();
		foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode token in Tokens)
		{
			Microsoft.Office.Server.Search.Query.TokenTreeNode item = token.Clone();
			phraseToTokenTree.Tokens.Add(item);
		}
		return phraseToTokenTree;
	}

	private PhraseToTokenTree()
	{
	}

	public void AddToken(string tokenText)
	{
		Microsoft.Office.Server.Search.Query.TokenTreeNode item = new Microsoft.Office.Server.Search.Query.TokenTreeNode(tokenText, Length + 1, 1, 0, 0, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.Word);
		Tokens.Add(item);
		Length++;
	}

	public PhraseToTokenTree(WordBreakerContext wbContext, StemmerContext stmContext, string wbLanguage, string phrase, bool fStemming, StemmerType stemmerType)
	{
		Microsoft.Office.Server.Search.Query.BufferAllTokensWordBreakerConsumer bufferAllTokensWordBreakerConsumer = new Microsoft.Office.Server.Search.Query.BufferAllTokensWordBreakerConsumer();
		WordBreakerService.Instance.Tokenize(wbContext, new StringReader(phrase), wbLanguage, bufferAllTokensWordBreakerConsumer);
		this.stmContext = stmContext;
		this.wbLanguage = wbLanguage;
		this.stemmerType = stemmerType;
		WordBreakerOutput[] tokenArray = bufferAllTokensWordBreakerConsumer.TokenArray;
		Tokens = new List<Microsoft.Office.Server.Search.Query.TokenTreeNode>();
		int num = 1;
		Microsoft.Office.Server.Search.Query.TokenTreeNode tokenTreeNode = null;
		int num2 = 0;
		while (num2 < tokenArray.Length)
		{
			WordBreakerOutput wordBreakerOutput = tokenArray[num2];
			string text = phrase.Substring(wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start);
			string text2 = (wordBreakerOutput.OutputForm ?? text).ToUpperInvariant();
			bool fOriginalForm = text2 == text;
			if (wordBreakerOutput.WordBreakerOutputType == WordBreakerOutputType.AlternativeWord && WordBreakerUtils.GetTokenType(wordBreakerOutput.TypeMask) == WordBreakerUtils.TokenType.Phrase)
			{
				Microsoft.Office.Server.Search.Query.TokenTreeNode tokenTreeNode2 = new Microsoft.Office.Server.Search.Query.TokenTreeNode(text2, num, 1, wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.CompoundWord);
				Tokens.Add(tokenTreeNode2);
				new List<Microsoft.Office.Server.Search.Query.TokenTreeNode>();
				int i;
				for (i = num2 + 1; i < tokenArray.Length; i++)
				{
					WordBreakerOutput wordBreakerOutput2 = tokenArray[i];
					if (wordBreakerOutput2.WordBreakerOutputType != WordBreakerOutputType.Word || WordBreakerUtils.GetTokenType(wordBreakerOutput2.TypeMask) != WordBreakerUtils.TokenType.Segment)
					{
						break;
					}
					string segment = (wordBreakerOutput2.OutputForm ?? phrase.Substring(wordBreakerOutput2.Start, wordBreakerOutput2.End - wordBreakerOutput2.Start)).ToUpperInvariant();
					tokenTreeNode2.AddSegment(segment, num, wordBreakerOutput2.Start, wordBreakerOutput2.End - wordBreakerOutput2.Start);
					num++;
				}
				num2 = i;
			}
			else if (wordBreakerOutput.WordBreakerOutputType == WordBreakerOutputType.AlternativeWord)
			{
				if (tokenTreeNode == null)
				{
					tokenTreeNode = new Microsoft.Office.Server.Search.Query.TokenTreeNode(text2, num, 1, wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.Word);
					Tokens.Add(tokenTreeNode);
				}
				else
				{
					tokenTreeNode.AddForm(text2, fOriginalForm, wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.AltWord);
				}
				num2++;
			}
			else if (wordBreakerOutput.WordBreakerOutputType == WordBreakerOutputType.Word)
			{
				if (tokenTreeNode != null)
				{
					tokenTreeNode.AddForm(text2, fOriginalForm, wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.AltWord);
					tokenTreeNode = null;
				}
				else
				{
					Microsoft.Office.Server.Search.Query.TokenTreeNode item = new Microsoft.Office.Server.Search.Query.TokenTreeNode(text2, num, 1, wordBreakerOutput.Start, wordBreakerOutput.End - wordBreakerOutput.Start, Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.Word);
					Tokens.Add(item);
				}
				num2++;
				num++;
			}
		}
		Length = num - 1;
		if (!fStemming)
		{
			return;
		}
		if (this.stmContext == null)
		{
			throw new ArgumentNullException("stmContext");
		}
		foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode token in Tokens)
		{
			if (token.TokenType == Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.CompoundWord && token.Segments != null)
			{
				foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode segment2 in token.Segments)
				{
					AddStemmedForms(segment2);
				}
			}
			else if (token.TokenType == Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.Word && token.Forms != null)
			{
				foreach (Microsoft.Office.Server.Search.Query.TokenTreeNode form in token.Forms)
				{
					if (form.TokenType == Microsoft.Office.Server.Search.Query.TokenTreeNode.TokenTypes.AltWord)
					{
						AddStemmedForms(form);
					}
				}
			}
			AddStemmedForms(token);
		}
	}
}
