import datetime
import logging
import azure.functions as func
from walkscore_processor import main as run_walkscore_process

app = func.FunctionApp()

# @app.function_name(name="WalkScoreTimer")
# @app.timer_trigger(
#     schedule="0 */5 * * * *",
#     arg_name="mytimer",
#     run_on_startup=False
# )
@app.function_name(name="WalkScoreTimer")
@app.timer_trigger(
    schedule="0 0 0 1 1,4,7,10 *",
    arg_name="mytimer",
    run_on_startup=False,
    use_monitor=True
)
def walkscore_timer(mytimer: func.TimerRequest) -> None:
    utc_timestamp = datetime.datetime.now(
        datetime.timezone.utc
    ).isoformat()

    if mytimer.past_due:
        logging.warning("Walk Score timer trigger is past due.")

    logging.info(
        "Walk Score timer started at %s",
        utc_timestamp
    )

    try:
        result = run_walkscore_process()
        logging.info(
            "Walk Score processing completed. Result: %s",
            result
        )

    except Exception:
        logging.exception(
            "Walk Score processing failed."
        )
        raise
