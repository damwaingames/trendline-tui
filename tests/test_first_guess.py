"""When the formula's first guess at TDEE stops being used."""

from datetime import date, timedelta

import pytest
from factories import days_ago, person

from trendline.entries import Food, WeighIn
from trendline.profile import Profile
from trendline.store import Store
from trendline.week import past_week

GUESS = Profile(
    phase="maintenance", height_cm=170, age=40, activity=1.9, formula="midway"
)


@pytest.fixture
def log(data_dir):
    def log(days, food_before=0):
        """Weigh-ins and food on each of some days up to today, and food before them."""
        weights, calories = person(1, tdee=2500, days=days)
        later = date.today() - max(weights)
        before = [min(weights) - timedelta(days=n + 1) for n in range(food_before)]
        calories |= dict.fromkeys(before, 2000)
        with Store(data_dir) as store:
            store.save_profile(GUESS)
            store.save(
                *(WeighIn(date=on + later, weight_kg=weights[on]) for on in weights)
            )
            store.save(*(Food(date=on + later, kcal=calories[on]) for on in calories))

    return log


@pytest.mark.parametrize(
    ("days", "food_before", "used"),
    [
        # Food on the day of the last weigh-in, which is today, never counts.
        pytest.param(56, 0, True, id="55 days"),
        pytest.param(57, 0, False, id="56 days"),
        pytest.param(56, 9, True, id="55 days, and more before the first weigh-in"),
    ],
)
def test_the_first_guess_stops_after_56_days_of_food(run, log, days, food_before, used):
    log(days, food_before)
    with_guess = run("trend").output

    run("profile", "--formula", "none")

    assert (run("trend").output != with_guess) is used


def test_an_earlier_week_only_counts_the_food_logged_by_then(run, log, data_dir):
    log(100)

    def tdee(start):
        with Store(data_dir) as store:
            return past_week(store.read(), start).history[-1].tdee

    early, late = days_ago(60), days_ago(20)
    with_guess = tdee(early), tdee(late)

    run("profile", "--formula", "none")

    assert tdee(early) != with_guess[0]
    assert tdee(late) == with_guess[1]


def test_the_question_about_an_unlikely_weigh_in_stops_using_the_guess(run, log):
    log(57)

    def question():
        result = run("log", "weight", "60", answers="n\n")
        assert "your trend expected" in result.output
        return result.output

    with_guess = question()

    run("profile", "--formula", "none")

    assert question() == with_guess


def test_a_guess_too_far_out_only_matters_while_it_would_be_used(run, log):
    """Activity has no limit of its own, so the guess can be past what can be used."""
    log(57)
    before = run("trend").output

    assert run("profile", "--activity", "5000").exit_code == 0

    assert run("trend").output == before
