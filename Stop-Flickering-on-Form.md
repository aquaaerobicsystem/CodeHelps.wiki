Place below code anywhere on form.vb to stop flickering scrolling and objects.

` Protected Overrides ReadOnly Property CreateParams() As CreateParams`
        `Get`
            `Dim cp = MyBase.CreateParams`
            `cp.ExStyle = cp.ExStyle Or &H2000000`
            `' Turn on WS_EX_COMPOSITED`
            `Return cp`
        `End Get`
    `End Property`