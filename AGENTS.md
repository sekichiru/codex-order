# Review / Refactor guidelines (VBA)

- 外部仕様（出力・例外・シート更新結果）を変えない。挙動変更は別PR。
- Public API（入口）は増やさない。必要ならFacadeに寄せる。
- Select/Activateは禁止（やむを得ない場合は理由コメント）。
- Excel I/O とロジックを分離する。
- 変更は小さなコミット単位に分割する。