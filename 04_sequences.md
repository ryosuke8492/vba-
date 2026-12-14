# 04 シーケンス図

関数名は記憶にもとづく候補。実ソースで確認しながら図を直すこと。

## 1. RPL が経路を追加する

```mermaid
sequenceDiagram
    participant RPL as RPL モジュール
    participant RT as route.c
    participant RN as radix.c
    participant ND as nd6.c

    RPL->>RT: rtrequest(RTM_ADD, dst, gateway, mask, RTF_GATEWAY)
    RT->>RN: rn_addroute
    RN-->>RT: radix_node
    RT->>RT: rt_setgate（rt_gateway 設定、rt_gwroute 作成）
    RT->>ND: ifa_rtrequest → nd6_rtrequest(RTM_ADD)
    ND-->>RT: （直結経路なら llinfo を作成）
    RT-->>RPL: rtentry
```

確認点：
- RPL は rtrequest を直接呼ぶか、別の関数を経由するか
- 戻り値の rtentry の参照カウントを誰が解放しているか

## 2. 転送時の経路検索

```mermaid
sequenceDiagram
    participant FWD as ip6_forward
    participant RT as route.c
    participant RN as radix.c

    FWD->>FWD: キャッシュ（ip6_forward_rt）を確認
    opt キャッシュが無効
        FWD->>RT: rtalloc(ro)
        RT->>RT: rtalloc1(dst, report=1)
        RT->>RN: rn_match(dst)
        RN-->>RT: rtentry
        opt RTF_CLONING の経路
            RT->>RT: rtrequest(RTM_RESOLVE) でホスト経路を複製
        end
        RT-->>FWD: ro->ro_rt
    end
    FWD->>FWD: ip6_output へ
```

## 3. 次ホップのリンク層アドレス解決

```mermaid
sequenceDiagram
    participant OUT as ip6_output
    participant ND as nd6_output
    participant RT as route.c
    participant IF as if_output

    OUT->>ND: nd6_output(ifp, m, dst, rt)
    opt RTF_GATEWAY の経路
        ND->>ND: rt->rt_gwroute を確認
        opt rt_gwroute が無効
            ND->>RT: rtalloc1(rt->rt_gateway)
            RT-->>ND: 次ホップのホスト経路
        end
    end
    ND->>ND: rt_llinfo（llinfo_nd6）の状態を確認
    alt INCOMPLETE
        ND->>ND: ln_hold に保留、NS 送信
    else 解決済み
        ND->>IF: if_output
    end
```

確認点：
- ゲートウェイ経路で、rt_gwroute をどこで作り、どこで無効にしているか
- 次ホップを書き換えたとき、rt_gwroute が古いまま使われないか

## 4. 経路の変更・削除と解放

```mermaid
sequenceDiagram
    participant RPL as RPL モジュール
    participant RT as route.c
    participant RN as radix.c
    participant ND as nd6.c

    alt 次ホップの変更
        RPL->>RT: rt_setgate(rt, dst, new_gateway)（要確認）
        RT->>RT: rt_gwroute を解放して作り直す
    else 経路の削除
        RPL->>RT: rtrequest(RTM_DELETE)
        RT->>RN: rn_delete
        RT->>ND: nd6_rtrequest(RTM_DELETE)
        RT->>RT: 参照が残っていれば rtfree まで保持
    end
```

## 5. RPL の親切り替え（現行の動き、記入）

```mermaid
sequenceDiagram
    participant TRG as きっかけ（DIO 途絶 / NUD 失敗など）
    participant RPL as RPL モジュール
    participant RT as route.c

    TRG->>RPL: （記入）
    RPL->>RPL: 優先親を再選択
    RPL->>RT: （記入：経路の更新方法）
```
