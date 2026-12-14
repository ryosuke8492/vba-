# 03 関数一覧

関数名は記憶にもとづく候補。`grep -rn "関数名" sys/` で実在と定義場所を確認すること。

「次ホップ」列：**読** = rt_gateway 等を参照する、**書** = 変更する、— = 関与しない

## radix ツリー（net/radix.c）

| 関数 | 役割 | 次ホップ | RPL から呼ぶ | 確認 |
|---|---|---|---|---|
| rn_match | 最長一致で経路を検索 | — | | 要確認 |
| rn_addroute | ノードを追加 | — | | 要確認 |
| rn_delete | ノードを削除 | — | | 要確認 |
| rn_walktree | ツリーを全走査 | — | | 要確認 |

## 経路表（net/route.c）

| 関数 | 役割 | 次ホップ | RPL から呼ぶ | 確認 |
|---|---|---|---|---|
| rtalloc | struct route に経路をキャッシュ | 読 | | 要確認 |
| rtalloc1 | 経路を検索（クローン経路なら複製） | 読 | | 要確認 |
| rtfree | 参照を解放 | — | | 要確認 |
| rtrequest | 経路の追加・削除（RTM_ADD / RTM_DELETE / RTM_RESOLVE） | 書 | | 要確認 |
| rtrequest1 | rtrequest の本体（rt_addrinfo を受け取る） | 書 | | 要確認 |
| rt_setgate | rt_gateway を設定し、rt_gwroute を作り直す | **書** | | 要確認 |
| rtredirect | ICMP リダイレクトによる経路の変更 | 書 | | 要確認 |
| rtinit | インターフェースアドレスの経路を登録 | 書 | | 要確認 |
| rt_timer_add など | 経路のタイマー（PMTU など） | — | | 要確認 |

## ルーティングソケット（net/rtsock.c）

| 関数 | 役割 | 次ホップ | RPL から呼ぶ | 確認 |
|---|---|---|---|---|
| route_output | ユーザ空間からの経路要求（RTM_ADD / CHANGE / GET） | 読・書 | | 要確認 |
| rt_missmsg | 経路イベントの通知 | 読 | | 要確認 |
| rt_newaddrmsg | アドレス追加・削除の通知 | — | | 要確認 |

## IPv6 転送・送信（netinet6/）

| 関数 | ファイル | 役割 | 次ホップ | 確認 |
|---|---|---|---|---|
| ip6_forward | ip6_forward.c | 転送時に経路を引き、送信する | 読 | 要確認 |
| ip6_output | ip6_output.c | 送信時に経路を引き、送信する | 読 | 要確認 |

## 近隣探索（netinet6/nd6.c）

| 関数 | 役割 | 次ホップ | 確認 |
|---|---|---|---|
| nd6_output | 次ホップのリンク層アドレスを解決して送信 | 読（rt_gwroute / rt_llinfo） | 要確認 |
| nd6_rtrequest | 経路の追加・削除時に llinfo を作成・解放 | 書（rt_llinfo） | 要確認 |
| nd6_lookup | 近隣キャッシュを検索（経路表を引く） | 読 | 要確認 |
| nd6_cache_lladdr | 受信した ND からリンク層アドレスを記録 | 書（rt_llinfo） | 要確認 |
| nd6_free | 近隣エントリの削除 | 書 | 要確認 |

## RPL（独自）

`grep -n "rtrequest\|rtalloc\|rt_setgate\|rt_gateway" <RPL のソース>` で洗い出す。

| 関数 | ファイル | 役割 | 呼んでいる経路表の関数 | 次ホップ |
|---|---|---|---|---|
| （記入） | | | | |
