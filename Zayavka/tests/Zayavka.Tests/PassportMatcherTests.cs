using Zayavka.Domain;

namespace Zayavka.Tests;

/// <summary>
/// Тесты сопоставления паспортов оборудования с обозначением из заявки
/// (<see cref="PassportMatcher"/>); эта же логика используется окном
/// «Оборудование по цеху» (колонка «Паспорт»).
/// </summary>
public sealed class PassportMatcherTests
{
    private static PassportRecord Passport(string name) =>
        new() { Name = name, Path = name };

    private static IReadOnlyList<PassportRecord> List(params string[] names) =>
        names.Select(Passport).ToList();

    [Fact]
    public void FindByEquipment_ExactMatchPreferredOverSubstring()
    {
        var passports = List("1КЭН-1", "1КЭН-10");

        var matches = PassportMatcher.FindByEquipment(passports, "1КЭН-1");

        var match = Assert.Single(matches);
        Assert.Equal("1КЭН-1", match.Name);
    }

    [Fact]
    public void FindByEquipment_IgnoresPassportPrefix_WhenComparing()
    {
        var passports = List("Паспорт на 1КЭН-2", "Паспорт 2НАС-1");

        var matches = PassportMatcher.FindByEquipment(passports, "1КЭН-2");

        var match = Assert.Single(matches);
        Assert.Equal("Паспорт на 1КЭН-2", match.Name);
    }

    [Fact]
    public void FindByEquipment_PartialMatch_BothDirections()
    {
        var passports = List("1КЭН", "Паспорт НАСОС-ЦТП");

        // Имя паспорта «1КЭН» содержится в обозначении «1КЭН-3».
        Assert.Single(PassportMatcher.FindByEquipment(passports, "1КЭН-3"));

        // Нормализованные имена совпадают точно («Паспорт » отброшен).
        Assert.Single(PassportMatcher.FindByEquipment(passports, "Паспорт на НАСОС-ЦТП"));
    }

    [Fact]
    public void FindByEquipment_NoMatch_ReturnsEmpty()
    {
        var passports = List("1МНР-1", "2НАС-1");

        Assert.Empty(PassportMatcher.FindByEquipment(passports, "9XXX-9"));
    }

    [Fact]
    public void FindByEquipment_StrictMode_RequiresExactMatchOnly()
    {
        var passports = List("1КЭН", "2НАС-1", "Паспорт на 1КЭН-3");

        // Частичное совпадение («1КЭН» входит в «1КЭН-3») в строгом режиме игнорируется,
        // точное — после среза префикса «Паспорт на » находится.
        var matches = PassportMatcher.FindByEquipment(passports, "1КЭН-3", allowPartialMatch: false);

        var match = Assert.Single(matches);
        Assert.Equal("Паспорт на 1КЭН-3", match.Name);
    }

    [Fact]
    public void FindByEquipment_StrictMode_SubstringOrSimilarNamesDoNotMatch()
    {
        var passports = List("1КЭН", "1КЭН-3 соседний", "2НАС-1");

        Assert.Empty(PassportMatcher.FindByEquipment(passports, "1КЭН-3", allowPartialMatch: false));
    }

    [Fact]
    public void FindByEquipment_EmptyListOrDescriptor_ReturnsEmpty()
    {
        Assert.Empty(PassportMatcher.FindByEquipment(List("1КЭН-1"), string.Empty));
        Assert.Empty(PassportMatcher.FindByEquipment(Array.Empty<PassportRecord>(), "1КЭН-1"));
    }
}
