# 05 次ホップの使われ方（判断の核）

案1・案2のどちらがよいかは、**次ホップの情報を読み書きしている箇所の数と性質**で決まる。
ここで洗い出した一覧が、06 の比較の根拠になる。

## 洗い出しのコマンド

```sh
# 次ホップそのもの
grep -rn "rt_gateway" sys/
# ゲートウェイ経路のキャッシュ
grep -rn "rt_gwroute" sys/
# 近隣情報
grep -rn "rt_llinfo" sys/
# 経路のキャッシュを持っている箇所
grep -rn "ro_rt" sys/
# ゲートウェイ経路の判定
grep -rn "RTF_GATEWAY" sys/
# RPL から経路表への呼び出し
grep -rn "rtrequest\|rtalloc\|rt_setgate" <RPL のソース>
```

## 一覧

「案1の影響」：rtentry に副ルートを追加したとき、修正が必要か
「案2の影響」：rt_gateway を書き換えたとき、修正や確認が必要か

| No | ファイル:関数 | 参照するフィールド | 読/書 | 案1の影響 | 案2の影響 | 備考 |
|---|---|---|---|---|---|---|
| 1 | net/route.c:rt_setgate | rt_gateway、rt_gwroute | 書 | | | 要確認 |
| 2 | netinet6/nd6.c:nd6_output | rt_gwroute、rt_llinfo | 読 | | | 要確認 |
| 3 | net/rtsock.c:route_output | rt_gateway | 読・書 | | | RTM_GET / RTM_CHANGE |
| 4 | netinet6/ip6_forward.c:ip6_forward | ro_rt | 読 | | | 要確認 |
| 5 | netinet6/ip6_output.c:ip6_output | ro_rt、rt_gateway | 読 | | | 要確認 |
| 6 | （RPL） | | | | | |
| … | | | | | | |

## 集計

| 区分 | 箇所数 |
|---|---|
| rt_gateway を読む | |
| rt_gateway を書く | |
| rt_gwroute を使う | |
| ro_rt でキャッシュする | |
| RPL から経路表を呼ぶ | |

## 気づいた点（記入）

- 
