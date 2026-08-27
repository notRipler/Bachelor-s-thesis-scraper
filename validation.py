def validate_scrape(expected_count, dataframe):
    print("=" * 60)
    print("SCRAPE VALIDATION")
    print("=" * 60)

    print(f"Portal count:       {expected_count}")
    print(f"Scraped count:      {len(dataframe)}")
    assert len(dataframe) == expected_count, "COUNT MISMATCH!"

    duplicates = dataframe[dataframe["number"].duplicated(keep=False)]
    print(f"Duplicate numbers:  {len(duplicates)}")
    assert len(duplicates) == 0, "DUPLICATE TOPIC NUMBERS FOUND!"

    empty_topics = dataframe[dataframe["raw_topic"].astype(str).str.strip() == ""]
    print(f"Empty topics:       {len(empty_topics)}")
    assert len(empty_topics) == 0, "EMPTY TOPICS FOUND!"

    if "Description" in dataframe.columns:
        empty_descriptions = dataframe[
            dataframe["Description"].astype(str).str.strip().isin(["", "nan", "None"])
        ]
        print(f"Empty descriptions: {len(empty_descriptions)}")
    else:
        print("Descriptions not scraped yet.")

    print("=" * 60)
    print("VALIDATION PASSED")
