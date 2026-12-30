<%@ Page Language="VB"
    AutoEventWireup="false"
    CodeFile="login.aspx.vb"
    Inherits="_Default"
    ValidateRequest="true" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml" lang="en">
<head id="Head1" runat="server">
    <meta charset="utf-8" />
    <meta http-equiv="X-UA-Compatible" content="IE=edge" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />

    <meta name="title"
        content="Royal Jordanian Transportation Management System" />

    <meta name="description"
        content="Royal Jordanian Transportation Management System" />

    <title>Royal Jordanian TMS</title>

    <link rel="shortcut icon"
        href="https://www.rj.com/images/favicon.ico" />

    <style type="text/css">
        :root {
            --rj-charcoal: #282a2f;
            --rj-charcoal-2: #34373d;
            --rj-burgundy: #7a1424;
            --rj-red: #c8202f;
            --rj-gold: #b9975b;
            --rj-gold-light: #d8bf8b;
            --rj-cream: #f7f3ec;
            --rj-white: #ffffff;
            --rj-text: #20242a;
            --rj-muted: #7b8088;
            --rj-border: #d8d1c6;
        }

        html,
        body {
            width: 100%;
            height: 100%;
            margin: 0;
            padding: 0;
        }

        body {
            overflow: hidden;
            background: #191b1f;
            color: var(--rj-text);
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
        }

        * {
            box-sizing: border-box;
        }

        .page {
            position: fixed;
            inset: 0;
            display: flex;
            align-items: center;
            justify-content: center;
            padding: 24px;
            overflow: hidden;
            isolation: isolate;
        }

        .page-background {
            position: absolute;
            inset: 0;
            z-index: -4;
            background:
                url("Images/rj_login_aircraft.jpg")
                center center / cover
                no-repeat;
            transform: scale(1.035);
        }

        .page-overlay {
            position: absolute;
            inset: 0;
            z-index: -3;
            background:
                linear-gradient(
                    105deg,
                    rgba(22, 24, 29, .94) 0%,
                    rgba(28, 30, 35, .83) 48%,
                    rgba(92, 12, 26, .68) 100%
                );
        }

        .page-glow {
            position: absolute;
            inset: 0;
            z-index: -2;
            background:
                radial-gradient(
                    circle at 18% 18%,
                    rgba(255,255,255,.10),
                    transparent 28%
                ),
                radial-gradient(
                    circle at 82% 80%,
                    rgba(185,151,91,.10),
                    transparent 30%
                );
        }

        .rj-stripe {
            position: absolute;
            right: -120px;
            bottom: 58px;
            left: -120px;
            z-index: -1;
            height: 7px;
            transform: rotate(-1.4deg);
            background:
                linear-gradient(
                    90deg,
                    transparent 0%,
                    var(--rj-red) 15%,
                    var(--rj-gold) 31%,
                    var(--rj-gold) 69%,
                    var(--rj-red) 85%,
                    transparent 100%
                );
            box-shadow: 0 0 22px rgba(185,151,91,.28);
        }

        .login-shell {
            width: 1060px;
            max-width: 100%;
            min-height: 600px;
            display: grid;
            grid-template-columns: 1.16fr .84fr;
            overflow: hidden;
            border: 1px solid rgba(255,255,255,.24);
            border-radius: 26px;
            background: rgba(255,255,255,.98);
            box-shadow: 0 34px 88px rgba(0,0,0,.42);
        }

        .brand-panel {
            position: relative;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            min-height: 600px;
            padding: 46px 50px 42px;
            overflow: hidden;
            background:
                linear-gradient(
                    148deg,
                    rgba(40,42,47,.99),
                    rgba(51,54,61,.965)
                );
            color: #ffffff;
        }

        .brand-panel::before {
            content: "";
            position: absolute;
            width: 360px;
            height: 360px;
            top: -210px;
            left: -170px;
            border: 1px solid rgba(216,191,139,.17);
            border-radius: 50%;
        }

        .brand-panel::after {
            content: "";
            position: absolute;
            width: 280px;
            height: 280px;
            right: -145px;
            bottom: -145px;
            border-radius: 50%;
            background: rgba(185,151,91,.08);
        }

        .brand-content,
        .brand-footer {
            position: relative;
            z-index: 2;
        }

        .official-brand {
            display: flex;
            align-items: center;
            gap: 17px;
            margin-bottom: 50px;
        }

        .official-logo-box {
            width: 76px;
            height: 76px;
            display: flex;
            align-items: center;
            justify-content: center;
            flex: 0 0 76px;
            overflow: hidden;
            border: 1px solid rgba(216,191,139,.42);
            border-radius: 18px;
            background:
                linear-gradient(
                    145deg,
                    rgba(185,151,91,.14),
                    rgba(255,255,255,.04)
                );
        }

        .official-logo {
            display: block;
            width: 66px;
            height: 66px;
            object-fit: contain;
        }

        .official-wordmark {
            min-width: 0;
        }

        .official-wordmark-en {
            display: block;
            color: var(--rj-gold-light);
            font-family: Georgia, "Times New Roman", serif;
            font-size: 24px;
            font-weight: 700;
            letter-spacing: 1px;
            white-space: nowrap;
        }

        .official-wordmark-ar {
            display: block;
            margin-top: 4px;
            color: rgba(255,255,255,.76);
            font-size: 16px;
            direction: rtl;
            text-align: left;
        }

        .brand-heading {
            max-width: 520px;
            margin: 0 0 13px;
            font-size: 42px;
            line-height: 1.12;
            font-weight: 850;
            letter-spacing: -.6px;
        }

        .brand-subheading {
            margin: 0 0 24px;
            color: var(--rj-gold-light);
            font-size: 21px;
            font-weight: 650;
        }

        .brand-description {
            max-width: 500px;
            margin: 0;
            color: rgba(255,255,255,.76);
            font-size: 14px;
            line-height: 1.9;
        }

        .operation-grid {
            display: grid;
            grid-template-columns: repeat(4, minmax(0, 1fr));
            gap: 9px;
            margin-top: 30px;
        }

        .operation-item {
            min-height: 78px;
            padding: 12px 9px;
            border: 1px solid rgba(255,255,255,.10);
            border-radius: 12px;
            background: rgba(255,255,255,.045);
            color: rgba(255,255,255,.72);
            font-size: 10px;
            line-height: 1.4;
            text-align: center;
        }

        .operation-icon {
            display: block;
            margin-bottom: 7px;
            color: var(--rj-gold-light);
            font-size: 19px;
        }

        .operation-title {
            display: block;
            margin-bottom: 3px;
            color: #ffffff;
            font-size: 11px;
            font-weight: 750;
        }

        .brand-footer {
            display: flex;
            justify-content: space-between;
            gap: 18px;
            color: rgba(255,255,255,.56);
            font-size: 12px;
            line-height: 1.65;
        }

        .system-code {
            align-self: flex-end;
            color: var(--rj-gold);
            font-weight: 800;
            letter-spacing: 1.6px;
        }

        .login-panel {
            display: flex;
            align-items: center;
            min-height: 600px;
            padding: 50px 46px;
            background:
                linear-gradient(
                    180deg,
                    rgba(255,255,255,.995),
                    rgba(247,243,236,.99)
                );
        }

        .login-form {
            width: 100%;
        }

        .secure-label {
            display: inline-flex;
            align-items: center;
            gap: 9px;
            margin-bottom: 18px;
            color: var(--rj-red);
            font-size: 11px;
            font-weight: 800;
            letter-spacing: 1.45px;
            text-transform: uppercase;
        }

        .secure-label::before {
            content: "";
            width: 29px;
            height: 2px;
            background: var(--rj-gold);
        }

        .login-title {
            margin: 0 0 8px;
            color: var(--rj-charcoal);
            font-size: 30px;
            font-weight: 850;
        }

        .login-subtitle {
            margin: 0 0 31px;
            color: var(--rj-muted);
            font-size: 13px;
            line-height: 1.65;
        }

        .field {
            margin-bottom: 18px;
        }

        .field-label {
            display: block;
            margin-bottom: 7px;
            color: #494d53;
            font-size: 12px;
            font-weight: 750;
        }

        .input-wrap {
            position: relative;
        }

        .input-icon {
            position: absolute;
            top: 50%;
            left: 14px;
            width: 20px;
            transform: translateY(-50%);
            color: #8c9097;
            font-size: 16px;
            text-align: center;
            pointer-events: none;
        }

        .login-input {
            width: 100% !important;
            height: 49px;
            padding: 8px 44px 8px 45px;
            border: 1px solid var(--rj-border);
            border-radius: 11px;
            background: #ffffff;
            color: #1f252b;
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
            font-size: 14px;
            transition:
                border-color .16s ease,
                box-shadow .16s ease,
                background .16s ease;
        }

        .login-input:focus {
            outline: none;
            border-color: var(--rj-gold);
            background: #ffffff;
            box-shadow: 0 0 0 3px rgba(185,151,91,.15);
        }

        .password-toggle {
            position: absolute;
            top: 50%;
            right: 9px;
            width: 32px;
            height: 32px;
            padding: 0;
            transform: translateY(-50%);
            border: 0;
            border-radius: 8px;
            background: transparent;
            color: #8c9097;
            font-size: 15px;
            cursor: pointer;
        }

        .password-toggle:hover {
            background: #f0ece5;
            color: var(--rj-charcoal);
        }

        .caps-warning {
            display: none;
            margin-top: 6px;
            color: #a05e00;
            font-size: 11px;
        }

        .message {
            display: block;
            min-height: 18px;
            margin: 0 0 15px;
            color: #a81927;
            font-size: 12px;
            line-height: 1.5;
        }

        .message:empty {
            display: none;
        }

        .hidden-submit {
            display: none !important;
        }

        .login-button {
            position: relative;
            width: 100%;
            height: 50px;
            margin-top: 22px;
            overflow: hidden;
            border: 0;
            border-radius: 11px;
            background:
                linear-gradient(
                    135deg,
                    var(--rj-charcoal),
                    var(--rj-charcoal-2)
                );
            color: #ffffff;
            font-family: "Segoe UI", Tahoma, Arial, sans-serif;
            font-size: 14px;
            font-weight: 800;
            cursor: pointer;
            box-shadow: 0 10px 23px rgba(40,42,47,.24);
            transition:
                transform .12s ease,
                box-shadow .12s ease;
        }

        .login-button::before {
            content: "";
            position: absolute;
            top: 0;
            bottom: 0;
            left: 0;
            width: 6px;
            background:
                linear-gradient(
                    180deg,
                    var(--rj-red),
                    var(--rj-gold)
                );
        }

        .login-button:hover {
            transform: translateY(-1px);
            box-shadow: 0 13px 28px rgba(40,42,47,.30);
        }

        .login-button:active {
            transform: translateY(0);
        }

        .login-button-icon {
            margin-right: 7px;
            color: var(--rj-gold-light);
        }

        .security-note {
            margin-top: 21px;
            padding-top: 17px;
            border-top: 1px solid #e4ded5;
            color: #888c92;
            font-size: 11px;
            line-height: 1.7;
            text-align: center;
        }

        .version {
            display: block;
            margin-top: 6px;
            color: #a49a8c;
            font-size: 10px;
            letter-spacing: .7px;
        }

        @media (max-width: 860px) {
            body {
                overflow-y: auto;
            }

            .page {
                position: relative;
                min-height: 100vh;
                padding: 14px;
            }

            .login-shell {
                grid-template-columns: 1fr;
                min-height: 0;
            }

            .brand-panel {
                min-height: 340px;
                padding: 31px;
            }

            .official-brand {
                margin-bottom: 25px;
            }

            .brand-heading {
                font-size: 31px;
            }

            .operation-grid {
                display: none;
            }

            .brand-footer {
                margin-top: 28px;
            }

            .login-panel {
                min-height: 0;
                padding: 37px 29px;
            }
        }

        @media (max-width: 500px) {
            .page {
                padding: 8px;
            }

            .login-shell {
                border-radius: 17px;
            }

            .brand-panel,
            .login-panel {
                padding-left: 22px;
                padding-right: 22px;
            }

            .official-logo-box {
                width: 62px;
                height: 62px;
                flex-basis: 62px;
            }

            .official-logo {
                width: 54px;
                height: 54px;
            }

            .official-wordmark-en {
                font-size: 18px;
            }

            .official-wordmark-ar {
                font-size: 13px;
            }
        }
    </style>
</head>

<body>
<form id="form1" runat="server" autocomplete="off">

    <div class="page">

        <div class="page-background" aria-hidden="true"></div>
        <div class="page-overlay" aria-hidden="true"></div>
        <div class="page-glow" aria-hidden="true"></div>
        <div class="rj-stripe" aria-hidden="true"></div>

        <main class="login-shell">

            <section class="brand-panel">
                <div class="brand-content">

                    <div class="official-brand">

                        <div class="official-logo-box">
                            <img
                                src="https://www.rj.com/Images/RJ-logo.png"
                                alt="Royal Jordanian"
                                class="official-logo" />
                        </div>

                        <div class="official-wordmark">
                            <span class="official-wordmark-en">
                                ROYAL JORDANIAN
                            </span>

                            <span class="official-wordmark-en">
                              الملكية الأردنية
                            </span>
                        </div>

                    </div>

                    <h1 class="brand-heading">
                        Transportation Management System
                    </h1>

                    <h2 class="brand-subheading">
                        Airport Services Operations
                    </h2>

                    <p class="brand-description">
                        Centralized operational access for transportation rosters,
                        crew movements, buses, drivers, movement orders, live location
                        services, and daily control-room activities.
                    </p>

                    <div class="operation-grid">

                        <div class="operation-item">
                            <span class="operation-icon">&#9992;</span>
                            <span class="operation-title">Roster</span>
                            Crew operations
                        </div>

                        <div class="operation-item">
                            <span class="operation-icon">&#128652;</span>
                            <span class="operation-title">Fleet</span>
                            Bus assignments
                        </div>

                        <div class="operation-item">
                            <span class="operation-icon">&#128205;</span>
                            <span class="operation-title">GPS</span>
                            Live locations
                        </div>

                        <div class="operation-item">
                            <span class="operation-icon">&#128203;</span>
                            <span class="operation-title">Orders</span>
                            Daily movements
                        </div>

                    </div>

                </div>

                <div class="brand-footer">
                    <div>
                        Royal Jordanian<br />
                        Airport Services · Transportation Section
                    </div>

                    <div class="system-code">
                        TMS
                    </div>
                </div>
            </section>

            <section class="login-panel">
                <div class="login-form">

                    <div class="secure-label">
                        Secure staff access
                    </div>

                    <h2 class="login-title">
                        Welcome back
                    </h2>

                    <p class="login-subtitle">
                        Enter your Royal Jordanian TMS credentials to continue.
                    </p>

                    <div class="field">
                        <label class="field-label"
                            for="<%= TextBox1.ClientID %>">
                            Username
                        </label>

                        <div class="input-wrap">
                            <span class="input-icon">&#128100;</span>

                            <asp:TextBox ID="TextBox1"
                                runat="server"
                                CssClass="login-input"
                                Width="100%"
                                MaxLength="100"
                                autocomplete="username"
                                placeholder="Enter your username">
                            </asp:TextBox>
                        </div>
                    </div>

                    <div class="field">
                        <label class="field-label"
                            for="<%= TextBox2.ClientID %>">
                            Password
                        </label>

                        <div class="input-wrap">
                            <span class="input-icon">&#128274;</span>

                            <asp:TextBox ID="TextBox2"
                                runat="server"
                                CssClass="login-input"
                                TextMode="Password"
                                Width="100%"
                                MaxLength="50"
                                autocomplete="current-password"
                                placeholder="Enter your password"
                                onkeydown="return loginPasswordKeyDown(event);"
                                onkeyup="showCapsLockWarning(event);">
                            </asp:TextBox>

                            <button type="button"
                                class="password-toggle"
                                title="Show or hide password"
                                onclick="return togglePassword();">
                                &#128065;
                            </button>
                        </div>

                        <div id="capsWarning"
                            class="caps-warning">
                            Caps Lock is on.
                        </div>
                    </div>

                    <asp:Label ID="Label1"
                        runat="server"
                        CssClass="message"
                        Text="">
                    </asp:Label>

                    <asp:ImageButton ID="ImageButton1"
                        runat="server"
                        CssClass="hidden-submit"
                        ImageUrl="~/ess_submitx.gif"
                        AlternateText="Sign in" />

                    <button type="button"
                        class="login-button"
                        onclick="return submitTmsLogin();">
                        <span class="login-button-icon">&#9992;</span>
                        Sign in to TMS
                    </button>

                    <div class="security-note">
                        Authorized Royal Jordanian personnel only.<br />
                        Access may be logged for operational and security purposes.

                        <span class="version">
                            ROYAL JORDANIAN Â· AIRPORT SERVICES
                        </span>
                    </div>

                </div>
            </section>

        </main>

    </div>

</form>

<script type="text/javascript">
    function togglePassword() {
        var passwordBox =
            document.getElementById(
                "<%= TextBox2.ClientID %>"
            );

        if (!passwordBox) {
            return false;
        }

        passwordBox.type =
            passwordBox.type === "password"
                ? "text"
                : "password";

        passwordBox.focus();

        return false;
    }

    function submitTmsLogin() {
        __doPostBack(
            "<%= ImageButton1.UniqueID %>",
            ""
        );

        return false;
    }

    function loginPasswordKeyDown(eventObject) {
        eventObject =
            eventObject ||
            window.event;

        var keyCode =
            eventObject.keyCode ||
            eventObject.which;

        if (keyCode === 13) {
            if (eventObject.preventDefault) {
                eventObject.preventDefault();
            }

            eventObject.returnValue = false;

            return submitTmsLogin();
        }

        return true;
    }

    function showCapsLockWarning(eventObject) {
        eventObject =
            eventObject ||
            window.event;

        var warning =
            document.getElementById(
                "capsWarning"
            );

        if (!warning) {
            return;
        }

        var capsLockOn = false;

        if (eventObject.getModifierState) {
            capsLockOn =
                eventObject.getModifierState(
                    "CapsLock"
                );
        }

        warning.style.display =
            capsLockOn
                ? "block"
                : "none";
    }

    function focusLoginControl() {
        var usernameBox =
            document.getElementById(
                "<%= TextBox1.ClientID %>"
            );

        var passwordBox =
            document.getElementById(
                "<%= TextBox2.ClientID %>"
            );

        if (
            usernameBox &&
            String(usernameBox.value || "")
                .replace(/^\s+|\s+$/g, "") === ""
        ) {
            usernameBox.focus();
        } else if (passwordBox) {
            passwordBox.focus();
        }
    }

    if (window.addEventListener) {
        window.addEventListener(
            "load",
            focusLoginControl,
            false
        );
    } else if (window.attachEvent) {
        window.attachEvent(
            "onload",
            focusLoginControl
        );
    }
</script>

</body>
</html>
