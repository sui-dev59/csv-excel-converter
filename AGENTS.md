# AGENTS.md

## Git Identity

このリポジトリで使用するGitユーザー情報：

- user.name: sui-dev59
- user.email: 365862866+sui-dev59@users.noreply.github.com

作業開始時およびコミット直前に、以下を実行すること。

```sh
git config --local user.name "sui-dev59"
git config --local user.email "365862866+sui-dev59@users.noreply.github.com"

git var GIT_AUTHOR_IDENT
git var GIT_COMMITTER_IDENT
```

## Git Rules

- Author と Committer が指定値に一致することを確認する。
- 一致しない場合はコミットしない。
- コミット後は `git log -1 --format=fuller` で確認する。
- 指定値と異なるコミットは push しない。
- グローバルの Git 設定は変更しない。
- main への直接 push や無断マージは禁止する。
- 報告は原則日本語で行う。
