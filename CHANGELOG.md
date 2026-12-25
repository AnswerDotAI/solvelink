# Release notes

<!-- do not remove -->

## 0.0.16

### Bug Fixes

- Stop Word replacements at the end of the selected range ([#17](https://github.com/AnswerDotAI/solvelink/pull/17)), thanks to [@jph00](https://github.com/jph00)


## 0.0.15

### Bug Fixes

- Cancel bridge probes when connection setup ends ([#16](https://github.com/AnswerDotAI/solvelink/pull/16)), thanks to [@jph00](https://github.com/jph00)


## 0.0.14

### Bug Fixes

- Accept explicit http+unix:// and unix: URLs in Channel ([#14](https://github.com/AnswerDotAI/solvelink/pull/14)), thanks to [@jph00](https://github.com/jph00)


## 0.0.13

### New Features

- Add Unix domain socket support to Channel ([#13](https://github.com/AnswerDotAI/solvelink/pull/13)), thanks to [@jph00](https://github.com/jph00)


## 0.0.12

### New Features

- Add Word helpers (`word_read`/add/fmt/replace/comment) and composable AppleScript builders (`as_str`, `word_scope`, `word_font`, `word_span`) ([#12](https://github.com/AnswerDotAI/solvelink/issues/12))


## 0.0.11

### New Features

- Add AppleScript vocabulary helpers, solvelink.skill, and solvelink.wordskill ([#11](https://github.com/AnswerDotAI/solvelink/pull/11)), thanks to [@jph00](https://github.com/jph00)


## 0.0.10

### New Features

- Rename solvecdp to solvelink, add macOS AppleScript bridge helpers, and switch to fastship-docs ([#10](https://github.com/AnswerDotAI/solvelink/pull/10)), thanks to [@jph00](https://github.com/jph00)


## 0.0.9

### New Features

- Switch Channel relay to rustygate /api/wsx with bearer auth and add osa/aosa AppleScript helpers for solvebridge ([#9](https://github.com/AnswerDotAI/solvecdp/issues/9))


## 0.0.8

### New Features

- Send `AAI_USER_KEY` as X-Api-Token header in Channel.connect ([#8](https://github.com/AnswerDotAI/solvecdp/issues/8))


## 0.0.7

### New Features

- Add standalone Channel class for /wsx relay messaging, dropping dialoghelper dependency ([#7](https://github.com/AnswerDotAI/solvecdp/issues/7))
- Require dialoghelper>=0.2.45 for solveit-chrome extension ping check ([#6](https://github.com/AnswerDotAI/solvecdp/issues/6))


## 0.0.6

### New Features

- Rebase JsCDP onto fastcdp.ext, replacing bespoke CDP code with inherited ExtCDP over solveit wsx channel ([#5](https://github.com/AnswerDotAI/solvecdp/issues/5))


## 0.0.5

### Bugs Squashed

- Check `js_status` ([#1](https://github.com/AnswerDotAI/solvecdp/issues/1))


## 0.0.4

- init release
