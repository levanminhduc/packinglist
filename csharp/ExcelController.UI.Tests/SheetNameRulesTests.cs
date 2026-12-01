using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class SheetNameRulesTests
{
    private static readonly string[] Existing = { "GOC", "6012 (2)" };

    [Fact]
    public void AcceptsAnOrdinaryName()
    {
        Assert.Null(SheetNameRules.Validate("6012 (3)", Existing));
    }

    [Fact]
    public void AcceptsANameOfExactly31Characters()
    {
        var name = new string('A', 31);

        Assert.Null(SheetNameRules.Validate(name, Existing));
    }

    [Fact]
    public void RejectsANameOf32Characters()
    {
        var error = SheetNameRules.Validate(new string('A', 32), Existing);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    public void RejectsAnEmptyOrBlankName(string name)
    {
        var error = SheetNameRules.Validate(name, Existing);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Theory]
    [InlineData("a:b")]
    [InlineData("a\\b")]
    [InlineData("a/b")]
    [InlineData("a?b")]
    [InlineData("a*b")]
    [InlineData("a[b")]
    [InlineData("a]b")]
    public void RejectsEachForbiddenCharacter(string name)
    {
        var error = SheetNameRules.Validate(name, Existing);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Theory]
    [InlineData("'abc")]
    [InlineData("abc'")]
    public void RejectsAnApostropheAtEitherEnd(string name)
    {
        var error = SheetNameRules.Validate(name, Existing);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public void AcceptsAnApostropheInTheMiddle()
    {
        Assert.Null(SheetNameRules.Validate("a'b", Existing));
    }

    [Theory]
    [InlineData("GOC")]
    [InlineData("goc")]
    [InlineData("6012 (2)")]
    public void RejectsADuplicateIgnoringCase(string name)
    {
        var error = SheetNameRules.Validate(name, Existing);

        Assert.False(string.IsNullOrWhiteSpace(error));
    }

    [Fact]
    public void AcceptsAnyNameWhenNothingExistsYet()
    {
        Assert.Null(SheetNameRules.Validate("GOC", Array.Empty<string>()));
    }
}
