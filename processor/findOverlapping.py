def findOverlapping(data):
    print("inside findoverlap func")
    if data:
        print("there is some datas")
    for car in data:
        final_sc = car.get("todays_trips",[])
        print("len of todays_trips -> ",len(final_sc))
        last_ntt = car.get("free_after")
        reg_num = car.get("registration_num")
        for trip in final_sc:
            trip_start_time = trip.get("actual_start_time_unix")
            if trip_start_time <= last_ntt:
                trip_id = trip.get("trip_id","")
                print('found one overlap in ',reg_num, "trip id -> ",trip_id)
            last_ntt = trip.get("end_time_unix")

