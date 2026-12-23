Attribute VB_Name = "CB_TestText"
Option Explicit

Private Sub Person(ByVal text As String, ByVal want As String)
    Dim p As TMMap
    Set p = CB_Text.SplitPerson(text)
    CB_T.EqNote p.GetText("Prefix") & "/" & p.GetText("FirstName") & "/" & p.GetText("LastName"), want, text
End Sub

Public Sub Run()
    Dim c As Collection
    CB_T.Start "NormalName"
    CB_T.Eq CB_Text.NormalName("The Example League, Inc."), "example league"
    CB_T.Eq CB_Text.NormalName("Example League"), "example league"
    CB_T.Eq CB_Text.NormalName("Smith & Co."), "smith"
    CB_T.Eq CB_Text.NormalName("Smith & Jones LLP"), "smith and jones"
    CB_T.Eq CB_Text.NormalName("The Company"), "company"
    CB_T.Eq CB_Text.NormalName("The"), "the"
    CB_T.Eq CB_Text.NormalName("U.S. Women's Caf" & ChrW$(233)), "us womens cafe"
    CB_T.Eq CB_Text.NormalName("Women" & ChrW$(8217) & "s Law" & ChrW$(8212) & "Project"), "womens law project"
    CB_T.Eq CB_Text.NormalName("  "), ""

    CB_T.Start "Similarity"
    CB_T.Truth CB_Text.Similarity("Example Rights League", "Example Rights Leage") >= 80, "one letter missing"
    CB_T.Truth CB_Text.Similarity("Center for Law", "Institute for Peace") < 80, "different"
    CB_T.Eq CB_Text.Similarity("League of Example Rights", "Example Rights League of"), 100
    CB_T.Eq CB_Text.Similarity("", "x"), 0

    CB_T.Start "SplitPerson"
    Person "Prof. Dee van Lane", "Prof./Dee/van Lane"
    Person "Lane, Dee", "/Dee/Lane"
    Person "Cher", "/Cher/"
    Person "Ann B. Poe, Esq.", "/Ann B./Poe"
    Person "Bo Roe, Jr.", "/Bo/Roe Jr."
    Person "Ann Poe, Ph.D., J.D.", "/Ann/Poe"
    Person "Dean", "/Dean/"
    Person "", "//"
    CB_T.Eq CB_Text.NormalPerson("Prof. Dee Lane"), CB_Text.NormalPerson("Dee Lane")

    CB_T.Start "Emails"
    Set c = CB_Text.EmailsIn("Bo Roe <Bo@example.org>; cy@example.org.")
    CB_T.Eq c.Count, 2
    CB_T.Eq c.Item(1), "bo@example.org"
    CB_T.Eq c.Item(2), "cy@example.org"
    CB_T.Eq CB_Text.EmailsIn("mailto:a@b.org a@b.org, not an email @x x@y").Count, 1
    CB_T.Eq CB_Text.EmailDomain("Ann@Example.org"), "example.org"
    CB_T.Eq CB_Text.SiteDomain("https://www.example.org/about?x=1"), "example.org"
    CB_T.Eq CB_Text.SiteDomain("none"), ""
End Sub
