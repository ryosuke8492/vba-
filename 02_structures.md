# 02 構造体

フィールド名は NetBSD 3.1.1 の一般的な構成にもとづく。必ず実ソースのヘッダで確認すること。

## struct rtentry（net/route.h）

> 作成済みの資料があれば、ここにリンクするか内容を移す。

次ホップに関係するフィールドだけを抜き出す。

| フィールド | 型 | 用途 | 次ホップとの関係 | 確認 |
|---|---|---|---|---|
| rt_nodes[2] | struct radix_node | radix ツリーのノード（キーとマスク） | — | 要確認 |
| rt_gateway | struct sockaddr * | ゲートウェイ経路では次ホップのアドレス、直結経路ではリンク層アドレス | **次ホップそのもの** | 要確認 |
| rt_flags | int | RTF_UP、RTF_GATEWAY、RTF_HOST、RTF_CLONING、RTF_LLINFO など | ゲートウェイ経路かどうかを判定 | 要確認 |
| rt_refcnt | long | 参照カウント | 書き換え時の安全性に関係 | 要確認 |
| rt_ifp | struct ifnet * | 出力インターフェース | 次ホップの出口 | 要確認 |
| rt_ifa | struct ifaddr * | 送信元アドレスの決定に使う | 間接的 | 要確認 |
| rt_gwroute | struct rtentry * | ゲートウェイ経路のとき、次ホップへのホスト経路をキャッシュ | **次ホップを変えたら作り直しが必要** | 要確認 |
| rt_llinfo | caddr_t | リンク層の情報（IPv6 では llinfo_nd6） | 次ホップの近隣情報 | 要確認 |
| rt_rmx | struct rt_metrics | MTU、有効期限など | 経路ごとの MTU | 要確認 |
| rt_parent | struct rtentry * | クローン元の経路 | クローン経路で使用 | 要確認 |

## struct radix_node（net/radix.h）

> 作成済みの資料があれば、ここにリンクするか内容を移す。

## struct route / struct route_in6

送信処理や PCB が、rtentry へのポインタをキャッシュするための構造体。
**次ホップを書き換えても、ここに古い rtentry が残り続けないか**が確認点になる。

| フィールド | 型 | 用途 | 確認 |
|---|---|---|---|
| ro_rt | struct rtentry * | キャッシュした経路 | 要確認 |
| ro_dst | struct sockaddr / sockaddr_in6 | 検索した宛先 | 要確認 |

キャッシュを持っている箇所（記入）：

| 箇所 | 変数 | 備考 |
|---|---|---|
| ip6_forward | ip6_forward_rt（要確認） | 転送用のキャッシュ |
| in6pcb | in6p_route（要確認） | ソケットごとのキャッシュ |
| RPL | （記入） | |

## struct llinfo_nd6（netinet6/nd6.h）

3.1.1 では、近隣キャッシュの情報が rtentry の rt_llinfo にぶら下がる。

| フィールド | 用途 | 確認 |
|---|---|---|
| ln_rt | 対応する rtentry | 要確認 |
| ln_state | 近隣の状態（INCOMPLETE / REACHABLE / STALE / DELAY / PROBE） | 要確認 |
| ln_hold | アドレス解決待ちのパケット | 要確認 |
| ln_asked | NS の送信回数 | 要確認 |
| ln_expire | タイマーの満了時刻 | 要確認 |
| ln_router | 相手がルータかどうか（IsRouter） | 要確認 |

## RPL 独自の構造体（記入）

| 構造体 | 用途 | 次ホップとの関係 |
|---|---|---|
| （親候補） | | |
| （DODAG 情報） | | |
| （下り経路） | | |
