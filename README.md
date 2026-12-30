# Kansai

Ferramenta portátil de código aberto (MIT) para suporte técnico em campo em máquinas Windows: inventário rápido, limpeza preventiva, gerenciamento de Wi-Fi, conferência de planilhas `.xlsx`, geração de Ordens de Serviço (`.docx`) e automação de manutenção.

## Recursos principais
- **Inventário portátil** via pendrive (`CSV` + sincronização com planilha oficial `.xlsx`, incluindo coluna de conferência `KANSAI`).
- **Verificação rápida** com atalhos (`Enter`, `F`, `T`, `W`, `D`, `I`, `X`, `Ctrl+F`) e modo pontual *Apenas Cadastrar*.
- **Manutenção preventiva** inteligente (limpeza quando espaço livre em `C:\` está abaixo do limite configurado, remoção de perfis antigos, ajustes de Wi-Fi, alerta de eMMC secundário).
- **Relatórios e O.S.** com busca, filtro por status, edição em lote, botão **Este PC**, exportação organizada em `.zip` (`csv/`, `base/`, `conferencia/`, `os/`) e geração de O.S. minimalista em `.docx`.
- **100% Open Source & Privacidade:** sem ativação, sem telemetria e sem senhas embutidas no código ou no executável.

## Como compilar
Requer Windows com **.NET Framework 4.8** (`csc.exe`).

```powershell
powershell -ExecutionPolicy Bypass -File .\compilar.ps1
```

O executável será gerado em `dist\Kansai.exe` (build limpo e não ofuscado).

## Apoie o projeto
Se o Kansai facilita seu trabalho em campo, você pode apoiar o projeto pelo botão **♥ Apoie este projeto** dentro do aplicativo (Pix ou [GitHub Sponsors](https://github.com/sponsors/obemfica)).

## Code Signing Policy
Free code signing provided by [SignPath.io](https://signpath.io/), certificate by [SignPath Foundation](https://signpath.org/).

## Licença
Distribuído sob a licença **MIT**. Veja [LICENSE](LICENSE).
