# 01 アーキテクチャ

## 全体構成

```mermaid
flowchart TB
    subgraph User["ユーザ空間"]
        RT_CMD["route(8) / netstat(1)"]
    end

    subgraph Kernel["カーネル"]
        RPL["RPL モジュール（独自）<br/>DIO / DAO / 親選択"]
        RTSOCK["ルーティングソケット<br/>net/rtsock.c"]
        ROUTE["経路表<br/>net/route.c"]
        RADIX["radix ツリー<br/>net/radix.c"]
        FWD["IPv6 転送・送信<br/>ip6_forward / ip6_output"]
        ND["近隣探索（ND）<br/>netinet6/nd6.c"]
        IF["インターフェース / ドライバ<br/>if_output"]
    end

    RT_CMD -->|RTM_ADD / RTM_DELETE| RTSOCK
    RTSOCK -->|rtrequest| ROUTE
    RPL -->|rtrequest / rt_setgate（要確認）| ROUTE
    ROUTE -->|rn_addroute / rn_match| RADIX
    ROUTE -->|ifa_rtrequest → nd6_rtrequest| ND
    FWD -->|rtalloc / rtalloc1| ROUTE
    FWD -->|nd6_output| ND
    ND -->|rt_gateway / rt_llinfo 参照| ROUTE
    ND --> IF
    RPL -.->|DIO / DAO の送受信| FWD
```

## 層ごとの役割

| 層 | 主なファイル | 役割 | 次ホップとの関係 |
|---|---|---|---|
| RPL | （記入） | 親の選択、経路の登録・更新 | 次ホップを**決める** |
| 経路表 | net/route.c | rtentry の管理、検索、追加・削除 | 次ホップを**保持する**（rt_gateway） |
| radix | net/radix.c | 最長一致検索 | 次ホップは持たない |
| 転送・送信 | netinet6/ip6_forward.c、ip6_output.c | 経路を引いて送信先を決める | 次ホップを**読む** |
| 近隣探索 | netinet6/nd6.c | 次ホップのリンク層アドレスを解決 | 次ホップを**読む**、llinfo を保持 |
| ルーティングソケット | net/rtsock.c | ユーザ空間との経路のやり取り | 次ホップを**読む・書く**（RTM_GET / RTM_CHANGE） |

## RPL モジュール内部（記入）

```mermaid
flowchart LR
    DIO_RX["DIO 受信"] --> PARENT["親候補の更新<br/>（ランク・メトリック）"]
    PARENT --> SELECT["優先親の選択"]
    SELECT --> RTUPD["経路の登録・更新"]
    DAO_RX["DAO 受信"] --> DOWN["下り経路の登録"]
    DOWN --> RTUPD
```

- 親候補（親集合）の持ち方：（記入：構造体名、上限数）
- 優先親の選択条件：（記入：目的関数 OF0 / MRHOF など）
- 経路の登録関数：（記入）
