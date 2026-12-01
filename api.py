def fetch_pocket_records(
    start_date=None,
    end_date=None,
    target_order_no=None,
    target_publisher=FIXED_PUBLISHER,
    target_nouku=None,
    date_field="field-52",
    debug=False,
):
    url = f"{POCKET_BASE_URL}/api/apps/{APP_ID}/records"
    headers = {"X-At-Pocket-API-Key": POCKET_API_KEY, "Accept": "application/json"}

    query_parts = []
    if target_order_no:
        query_parts.append(f'field-2 = "{target_order_no}"')
    else:
        if start_date and end_date and date_field in ["field-1", "field-52"]:
            start_str = start_date.strftime("%Y-%m-%d")
            end_str = end_date.strftime("%Y-%m-%d")
            query_parts.append(f'{date_field} >= "{start_str}" and {date_field} <= "{end_str}"')
        if target_publisher:
            query_parts.append(f'field-8 = "{target_publisher}"')
        if target_nouku and target_nouku != "すべて":
            query_parts.append(f'field-102 = "{target_nouku}"')

    query_str = " and ".join(query_parts)

    parsed_records = []
    limit = 500
    offset = 0
    raw_total_fetched = 0

    try:
        while True:
            params = {"limit": limit, "offset": offset}
            if query_str:
                params["query"] = query_str

            response = requests.get(url, headers=headers, params=params, timeout=20)

            # query付きで400/422等になる場合は原因を明示（安易に無条件全件へ落とさない）
            if response.status_code != 200:
                st.error(f"❌ APIエラー (ステータスコード {response.status_code}): query={query_str} / {response.text}")
                break

            result = response.json()
            raw_items = result.get("records", result.get("Data", result.get("Records", [])))
            if not isinstance(raw_items, list) or len(raw_items) == 0:
                break

            raw_total_fetched += len(raw_items)

            for item in raw_items:
                if not isinstance(item, dict):
                    continue
                rec_body = item.get("record", {})
                if not isinstance(rec_body, dict):
                    rec_body = {}

                merged_body = {**item, **rec_body}
                merged_body["_recordId"] = str(
                    item.get("Id", item.get("recordId", item.get("ResultId", rec_body.get("Id", ""))))
                )

                # 納期範囲の念押しチェック（文字列形式ゆれ対策）
                if not target_order_no and start_date and end_date and date_field in ["field-1", "field-52"]:
                    d_val = parse_date_safe(merged_body.get(date_field))
                    if d_val is None or not (start_date <= d_val <= end_date):
                        continue

                if target_publisher and str(merged_body.get("field-8", "")).strip() != target_publisher:
                    continue

                if target_nouku and target_nouku != "すべて":
                    if str(merged_body.get("field-102", "")).strip() != target_nouku:
                        continue

                parsed_records.append(merged_body)

            # 取得件数が limit 未満なら最終ページ
            if len(raw_items) < limit:
                break
            offset += limit

        if debug:
            st.caption(f"🔎 query=`{query_str}` | API生取得件数={raw_total_fetched}件 | 抽出後={len(parsed_records)}件")

        return parsed_records

    except Exception as e:
        st.error(f"🚨 通信例外エラー: {e}")

    return []