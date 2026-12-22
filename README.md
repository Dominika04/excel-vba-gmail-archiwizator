# Gmail Exporter for Excel (VBA)

Narzędzie wbudowane w Microsoft Excel (VBA), które pobiera wiadomości z konta Gmail przez **Gmail API v1**, zapisuje je w sformatowanej tabeli w arkuszu `Gmail` oraz archiwizuje dozwolone załączniki w lokalnych podfolderach na dysku.

## Podgląd

![Podgląd aplikacji Gmail Exporter](assets/zrzut.png)

## Główne funkcje

- **Pobieranie wiadomości z Gmail API v1**: pobiera do 20 najnowszych wiadomości ze skrzynki odbiorczej z ostatnich 7 dni (`in:inbox newer_than:7d`) i zapisuje je w 9 kolumnach (`Data`, `Nadawca`, `Temat`, `Tresc`, `Zalaczniki`, `Folder`, `ID Gmail`, `Status`, `Kategoria AI`).
- **Brak duplikatów**: sprawdza unikalne `ID Gmail` w kolumnie `G` — kolejne uruchomienia dopisują wyłącznie nowe wiadomości.
- **Dekodowanie treści (MIME / Base64 / UTF-8)**: wyciąga czystą treść tekstową (`text/plain`) z zachowaniem polskich znaków (w razie braku używa skrótu `snippet`).
- **Archiwizacja załączników**: pobiera wyłącznie bezpieczne formaty biurowe (`.pdf`, `.doc`, `.docx`, `.xls`, `.xlsx`, `.csv`) do podfolderów w `Gmail_Zalaczniki/` i tworzy klikalne hiperłącza w kolumnie `Folder`.
- **Czytelny interfejs w Excelu**: natywna niebieska tabela Excela (`ListObject`) od wiersza 5, zamrożony górny panel (wiersze 1–5) z trzema przyciskami:
  - **Pobierz maile** — pobiera nowe wiadomości i automatycznie formatuje tabelę,
  - **Wyczyść** — czyści dane w arkuszu,
  - **Rozwiń/zwiń treść maili** — przełącza widok między pełną treścią (`AutoFit`) a kompaktową wysokością wierszy.
- **Zabezpieczenia**: ochrona przed wstrzyknięciem formuł (`Formula Injection`), oczyszczanie nazw plików z niedozwolonych znaków Windows, obsługa konfliktów nazw oraz izolacja błędów pojedynczych wiadomości.

## Wymagania

- System **Microsoft Windows** oraz desktopowy **Microsoft Excel** z włączoną obsługą makr (`.xlsm`).
- Dostęp do internetu (połączenia HTTPS do `gmail.googleapis.com` i `developers.google.com`).
- Moduł `JsonConverter.bas` (biblioteka [VBA-JSON](https://github.com/VBA-tools/VBA-JSON)) zaimportowany w projekcie VBA.
- Włączona referencja **Microsoft Scripting Runtime** (`scrrun.dll`) w edytorze VBA (`Tools → References`).

## Jak uruchomić

### 1. Wygeneruj tymczasowy token dostępu (Access Token)

Aplikacja korzysta z tymczasowego tokenu OAuth 2.0 (ważnego ok. 60 minut), dzięki czemu nie wymaga zapisywania hasła w kodzie:

1. Otwórz [Google OAuth 2.0 Playground z zakresem `gmail.readonly`](https://developers.google.com/oauthplayground/#step1&scopes=https%3A%2F%2Fwww.googleapis.com%2Fauth%2Fgmail.readonly).
2. W panelu **Step 1: Select & authorize APIs** upewnij się, że wpisany jest zakres `https://www.googleapis.com/auth/gmail.readonly` i kliknij **Authorize APIs**.
3. Zaloguj się na własne konto Google i zatwierdź uprawnienie tylko do odczytu wiadomości.
4. W sekcji **Step 2: Exchange authorization code for tokens** kliknij **Exchange authorization code for tokens**.
5. Skopiuj wartość z pola **Access token**.

### 2. Pobierz wiadomości w Excelu

1. Otwórz skoroszyt `email.xlsm` zapisany lokalnie na dysku i włącz obsługę makr.
2. W arkuszu `Gmail` kliknij przycisk **Pobierz maile**.
3. Wklej skopiowany `Access token` i kliknij **OK**.
4. Po zakończeniu pobierania tabela sformatuje się automatycznie, a załączniki zapiszą się w folderze `Gmail_Zalaczniki` obok pliku `email.xlsm`.

## Bezpieczeństwo

- Repozytorium nie zawiera żadnych haseł, tokenów ani prywatnych wiadomości.
- Token OAuth 2.0 jest przechowywany wyłącznie w pamięci operacyjnej na czas trwania jednego pobrania i czyszczony natychmiast po zakończeniu procedury.
