from .cli import main

# The guard matters: worker processes re-import this module
if __name__ == "__main__":
    main()
